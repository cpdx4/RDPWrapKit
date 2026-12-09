# Read-only preflight embedded in the elevated installer and uninstaller.
param([Parameter(Mandatory)][string]$Image, [Parameter(Mandatory)][string]$ServiceName, [switch]$RootOnly)
$ErrorActionPreference = 'Stop'
trap { [Console]::Error.WriteLine(($_.Exception.Message + [Environment]::NewLine + $_.ScriptStackTrace)); exit 1 }
Add-Type -TypeDefinition @'
using System;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Win32.SafeHandles;

public static class CoordinatorPreflight {
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
    static extern SafeFileHandle CreateFile(string name, uint access, uint share, IntPtr sa, uint mode, uint flags, IntPtr template);
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
    static extern uint GetFinalPathNameByHandle(SafeFileHandle file, StringBuilder name, uint size, uint flags);
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
    static extern uint GetFullPathName(string path, uint size, StringBuilder buffer, IntPtr part);
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode)]
    public static extern uint GetDriveType(string root);
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
    static extern uint QueryDosDevice(string name, StringBuilder target, uint size);
    [DllImport("userenv.dll", CharSet=CharSet.Unicode, SetLastError=true)]
    static extern bool ExpandEnvironmentStringsForUser(IntPtr token, string input, StringBuilder output, uint size);
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
    static extern uint GetFileAttributes(string path);
    [DllImport("kernel32.dll", SetLastError=true)]
    static extern bool DeviceIoControl(SafeFileHandle file, uint control, IntPtr input, int inputSize,
        byte[] output, int outputSize, out int returned, IntPtr overlapped);
    [StructLayout(LayoutKind.Sequential)]
    struct FileId { public long Volume, Low, High; }
    [DllImport("kernel32.dll", SetLastError=true)]
    static extern bool GetFileInformationByHandleEx(SafeFileHandle file, int infoClass, out FileId id, int size);
    [DllImport("kernel32.dll", EntryPoint="GetFileInformationByHandleEx", SetLastError=true)]
    static extern bool GetCaseInfo(SafeFileHandle file, int infoClass, out int flags, int size);
    [DllImport("advapi32.dll", CharSet=CharSet.Unicode)]
    static extern uint GetNamedSecurityInfo(string name, int kind, uint flags, out IntPtr owner, out IntPtr group,
        out IntPtr dacl, out IntPtr sacl, out IntPtr descriptor);
    [DllImport("advapi32.dll")] static extern uint GetSecurityDescriptorLength(IntPtr sd);
    [DllImport("kernel32.dll")] static extern IntPtr LocalFree(IntPtr memory);

    public static RawSecurityDescriptor Security(string name, int kind) {
        IntPtr owner, group, dacl, sacl, sd;
        uint code = GetNamedSecurityInfo(name, kind, 5, out owner, out group, out dacl, out sacl, out sd);
        if (kind == 2 && code == 1060) return null; // service is absent
        if (kind == 4 && (code == 2 || code == 3)) return null; // key is absent
        if (code != 0) throw new Win32Exception((int)code, "Cannot verify permissions on " + name + ": " + new Win32Exception((int)code).Message);
        try {
            byte[] bytes = new byte[GetSecurityDescriptorLength(sd)];
            Marshal.Copy(sd, bytes, 0, bytes.Length);
            return new RawSecurityDescriptor(bytes, 0);
        } finally { LocalFree(sd); }
    }

    public sealed class ImageIdentity {
        public string PathName, Id, Missing;
        public bool Exists, CaseSensitive;
    }
    public static string DosName(string name) {
        var output = new StringBuilder(32768);
        return QueryDosDevice(name, output, (uint)output.Capacity) == 0 ? null : output.ToString();
    }
    public static string ExpandSystem(string input) {
        if (input.IndexOf('%') < 0) return input;
        var output = new StringBuilder(32768);
        if (!ExpandEnvironmentStringsForUser(IntPtr.Zero, input, output, (uint)output.Capacity))
            throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot expand service environment");
        return output.ToString();
    }
    static string FullName(string path) {
        var buffer = new StringBuilder(32768);
        uint size = GetFullPathName(path, (uint)buffer.Capacity, buffer, IntPtr.Zero);
        if (size == 0 || size >= buffer.Capacity) throw new IOException("Cannot normalize " + path);
        return buffer.ToString();
    }
    static int RootLength(string path) { return path.StartsWith(@"\\?\") ? path.IndexOf('\\', 4) + 1 : 3; }

    // Read a link itself before following it. Its substitute name goes back
    // through local volume/share classification, including links to UNC paths.
    public static string Redirect(string path) {
        path = FullName(path);
        int next = RootLength(path);
        while (next < path.Length) {
            int end = path.IndexOf('\\', next);
            if (end < 0) end = path.Length;
            string prefix = path.Substring(0, end);
            uint attributes = GetFileAttributes(prefix);
            if (attributes == UInt32.MaxValue) {
                int code = Marshal.GetLastWin32Error();
                if (code == 2 || code == 3) return null;
                throw new Win32Exception(code, "Cannot inspect " + prefix);
            }
            if ((attributes & 1024) != 0) {
                using (var handle = CreateFile(prefix, 0, 7, IntPtr.Zero, 3, 0x02200000, IntPtr.Zero)) {
                    byte[] data = new byte[16384];
                    int returned;
                    if (handle.IsInvalid || !DeviceIoControl(handle, 0x900A8, IntPtr.Zero, 0, data, data.Length, out returned, IntPtr.Zero))
                        throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot inspect reparse point " + prefix);
                    uint tag = BitConverter.ToUInt32(data, 0);
                    if ((tag & 0x20000000) != 0) {
                        if (tag != 0xA0000003 && tag != 0xA000000C) throw new IOException("Unresolved local reparse point: " + prefix);
                        int start = (tag == 0xA0000003 ? 16 : 20) + BitConverter.ToUInt16(data, 8);
                        int count = BitConverter.ToUInt16(data, 10);
                        if (start + count > returned) throw new IOException("Invalid reparse point: " + prefix);
                        string target = Encoding.Unicode.GetString(data, start, count);
                        if (tag == 0xA000000C && (BitConverter.ToUInt32(data, 16) & 1) != 0)
                            target = path.Substring(0, next) + target;
                        return end == path.Length ? target : target.TrimEnd('\\') + path.Substring(end);
                    }
                }
            }
            next = end + 1;
        }
        return null;
    }
    static readonly Regex ShortName = new Regex(@"^[^.\\ ]{1,6}~[0-9]{1,6}(?:\.[^.\\ ]{1,3})?$", RegexOptions.CultureInvariant);
    public static bool Collision(ImageIdentity expected, ImageIdentity other) {
        if (expected.Exists && other.Exists) return expected.Id == other.Id;
        if (expected.Exists != other.Exists) {
            if (!expected.Exists || other.Missing.LastIndexOf('\\') != 0 || !ShortName.IsMatch(other.Missing.Substring(1))) return false;
            string parent = expected.PathName.Substring(0, expected.PathName.LastIndexOf('\\'));
            return Identify(parent).Id == other.Id; // replacement can assign a new short name
        }
        if (expected.Id != other.Id) return false; // IDs of the nearest existing directories
        string[] a = expected.Missing.Split('\\'), b = other.Missing.Split('\\');
        if (a.Length != b.Length) return false;
        var comparison = expected.CaseSensitive ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        for (int i = 0; i < a.Length; i++)
            if (!String.Equals(a[i], b[i], comparison) && !ShortName.IsMatch(b[i])) return false;
        return true;
    }
    // Resolve a missing leaf through its first existing ancestor, including
    // junctions and short directory names. File IDs also recognize hard links.
    public static ImageIdentity Identify(string path) {
        string current = FullName(path), suffix = "";
        int rootLength = RootLength(current);
        while (current != null) {
            using (var handle = CreateFile(current, 0, 7, IntPtr.Zero, 3, 0x02000000, IntPtr.Zero)) {
                if (!handle.IsInvalid) {
                    var final = new StringBuilder(32768);
                    uint len = GetFinalPathNameByHandle(handle, final, (uint)final.Capacity, 1);
                    if (len == 0 || len >= final.Capacity) throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot resolve " + current);
                    var result = new ImageIdentity { PathName = final.ToString().TrimEnd('\\') + suffix, Missing = suffix, Exists = suffix.Length == 0 };
                    FileId id;
                    if (!GetFileInformationByHandleEx(handle, 18, out id, Marshal.SizeOf(typeof(FileId))))
                        throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot identify " + current);
                    result.Id = id.Volume + "/" + id.Low + "/" + id.High;
                    int flags;
                    if (!result.Exists && GetCaseInfo(handle, 23, out flags, 4)) result.CaseSensitive = (flags & 1) != 0;
                    return result;
                }
                int error = Marshal.GetLastWin32Error();
                if (error != 2 && error != 3) throw new Win32Exception(error, "Cannot resolve " + current + ": " + new Win32Exception(error).Message);
            }
            if (current.Length <= rootLength) break;
            int slash = current.LastIndexOf('\\');
            suffix = current.Substring(slash) + suffix;
            current = current.Substring(0, Math.Max(rootLength, slash));
        }
        throw new IOException("Cannot identify the local volume for " + path);
    }
}
'@

function Check-Permissions($Path, $Kind, [int64]$Mask, [switch]$CurrentOnly) {
    $sd = [CoordinatorPreflight]::Security($Path, $Kind)
    if ($null -eq $sd -and $Kind -in 2,4) { return }
    $trusted = @('S-1-5-18','S-1-5-32-544','S-1-5-80-956008885-3418522649-1831038044-1853292631-2271478464')
    if ($null -eq $sd.DiscretionaryAcl -or $sd.Owner.Value -notin $trusted) {
        throw "Unsafe permissions on $Path. Set a trusted administrator or system owner and restrict its write access."
    }
    foreach ($ace in $sd.DiscretionaryAcl) {
        if ($ace.AceQualifier -ne 'AccessAllowed' -or $ace.SecurityIdentifier.Value -in $trusted) { continue }
        $inheritOnly = $ace.AceFlags.HasFlag([Security.AccessControl.AceFlags]::InheritOnly)
        if ($inheritOnly -and ($CurrentOnly -or $ace.SecurityIdentifier.Value -eq 'S-1-3-0')) { continue }
        if ($ace.AccessMask -band $Mask) { throw "Unsafe permissions on $Path. Remove the untrusted write grant for $($ace.SecurityIdentifier) before retrying." }
    }
}

function Get-CoordinatorNamespace {
    $space = [pscustomobject]@{ Volumes=@{}; Drives=@{}; Shares=@{}; Hosts=@{}; SystemRoot=[CoordinatorPreflight]::ExpandSystem('%SystemRoot%') }
    foreach ($volume in Get-CimInstance Win32_Volume -Property DeviceID,DriveType) {
        if ($volume.DriveType -notin 2,3,5,6) { continue }
        $guid = $volume.DeviceID.TrimEnd('\')
        $device = [CoordinatorPreflight]::DosName($guid.Substring(4))
        if ($device) { $space.Volumes[$device] = $guid }
    }
    foreach ($share in Get-CimInstance Win32_Share -Property Name,Path,Type) {
        if ($share.Path -and ($share.Type -band 65535) -eq 0) { $space.Shares[$share.Name] = $share.Path }
    }
    $net = [Net.NetworkInformation.IPGlobalProperties]::GetIPGlobalProperties()
    foreach ($localName in 'localhost', '.', $net.HostName, ($net.HostName + '.' + $net.DomainName)) { $space.Hosts[$localName.TrimEnd('.')] = $true }
    foreach ($nic in [Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces()) {
        foreach ($address in $nic.GetIPProperties().UnicastAddresses) { $space.Hosts[$address.Address.ToString()] = $true }
    }
    return $space
}

# Reduce names to a verified local volume. Device and share lookup uses local
# metadata only. An ambiguous hostname may still name a local published share.
function Resolve-CoordinatorReference([string]$Reference, [bool]$Driver, $Space) {
    $path = [CoordinatorPreflight]::ExpandSystem($Reference)
    $ambiguous = ''
    if ($path -match '%[^%]+%') { throw "Unresolved machine environment variable in service image $Reference" }
    $literal = $false
    for ($depth = 0; $depth -lt 32; $depth++) {
        $namespace = $path -match '^(?:\\\\[?.]\\|\\(?:\?\?|Global\?\?|DosDevices)\\)'
        if ($namespace) {
            $path = $path.Substring($Matches[0].Length)
            $literal = $true
            if ($path -match '^UNC\\') { $path = '\\' + $path.Substring(4) }
            elseif ($path -match '^GLOBALROOT\\') { $path = $path.Substring(10) }
        }
        if ($path -match '^\\Device\\(?:Mup|LanmanRedirector)\\(?:;[^\\]+\\)?(.+)$') { $path = '\\' + $Matches[1] }
        if ($path -match '^\\\\([^\\]+)\\([^\\]+)(\\.*)?$') {
            $server, $share, $tail = $Matches[1].TrimEnd('.'), $Matches[2], $Matches[3]
            if (!$Space.Shares.ContainsKey($share)) { return }
            if (!$Space.Hosts.ContainsKey($server)) {
                $address = $null
                if ([Net.IPAddress]::TryParse($server, [ref]$address)) {
                    if (![Net.IPAddress]::IsLoopback($address) -and !$Space.Hosts.ContainsKey($address.ToString())) { return }
                } else { $ambiguous = "ambiguous hostname '$server' and local share '$share'" }
            }
            $path = $Space.Shares[$share].TrimEnd('\') + $tail
            continue
        }
        if ($path -match '^\\Device\\[^\\]+') {
            $device = $Matches[0]
            if (!$Space.Volumes.ContainsKey($device)) { throw "Unresolved device image $Reference. Identify its backing volume before retrying." }
            $path = $Space.Volumes[$device].Substring(4) + $path.Substring($device.Length)
            $namespace = $true
        }
        if ($namespace -and $path -match '^Volume\{[0-9a-f-]{36}\}\\') {
            $local = '\\?\' + $path
            if ([CoordinatorPreflight]::GetDriveType('\\?\' + $Matches[0]) -notin 2,3,5,6) { throw "Unresolved local volume in $Reference" }
            $rootSize = 4 + $Matches[0].Length
        } elseif ($path -match '^([A-Za-z]:)[\\/]') {
            $drive = $Matches[1]
            if ($Space.Drives.ContainsKey($drive)) { $path = $Space.Drives[$drive] + $path.Substring(2); continue }
            $device = [CoordinatorPreflight]::DosName($drive)
            if (!$device) { throw "Unresolved drive $drive in service image $Reference" }
            if (!$Space.Volumes.ContainsKey($device)) {
                $Space.Drives[$drive] = $device
                $path = $device + $path.Substring(2)
                continue
            }
            $local = if ($literal) { '\\?\' + $path } else { $path }
            $rootSize = if ($literal) { 7 } else { 3 }
        } elseif ($namespace) {
            $parts = $path -split '\\',2
            if ($parts.Count -lt 2) { return } # object itself, without a child image
            $target = [CoordinatorPreflight]::DosName($parts[0])
            if (!$target) { throw "Unresolved DOS device in service image $Reference" }
            $path = $target + '\' + $parts[1]
            continue
        } elseif ($path -match '^\\SystemRoot\\') {
            $path = $Space.SystemRoot + $path.Substring(11)
            continue
        } elseif ($path -match '^\\') {
            $path = $Space.SystemRoot.Substring(0,2) + $path
            continue
        } elseif ($Driver) {
            $path = if ($path -match '[\\/]') { $Space.SystemRoot + '\' + $path } else { $Space.SystemRoot + '\System32\drivers\' + $path }
            continue
        } else { throw "Unresolved relative service image $Reference. Configure an absolute local image." }

        if ($local.Substring($rootSize) -match '[<>"|?*]') { return }
        $stream = $local.IndexOf(':', $rootSize)
        if ($stream -ge 0) { $local = $local.Substring(0, $stream) } # replacing a file also replaces its streams
        $redirect = [CoordinatorPreflight]::Redirect($local)
        if ($redirect) { $path = $redirect; continue }
        return [pscustomobject]@{ Path=$local; Ambiguous=$ambiguous }
    }
    throw "Unresolved or cyclic service image $Reference"
}

function Check-CoordinatorReference($Reference, $Name, $Driver, $Destination, $Space) {
    $resolved = Resolve-CoordinatorReference $Reference $Driver $Space
    if (!$resolved) { return $false }
    $identity = [CoordinatorPreflight]::Identify($resolved.Path)
    if ([CoordinatorPreflight]::Collision($Destination, $identity)) {
        $why = $resolved.Ambiguous
        if (!$identity.Exists) { $why += ' Possible destination or future short name.' }
        throw "A foreign service may use the coordinator image through $Reference. Check $Name before retrying. $why"
    }
    return $identity.Exists
}

if ($MyInvocation.InvocationName -eq '.') { return }
$programFiles = $env:ProgramW6432
if (!$programFiles) { $programFiles = [Environment]::GetFolderPath('ProgramFiles') }
if ($RootOnly) {
    if ([IO.File]::GetAttributes($programFiles) -band [IO.FileAttributes]::ReparsePoint) { throw "Unsafe Program Files reparse point: $programFiles" }
    Check-Permissions $programFiles 1 0x500D0156
    for ($parent = [IO.Directory]::GetParent($programFiles); $parent; $parent = $parent.Parent) {
        Check-Permissions $parent.FullName 1 0x500D0040 -CurrentOnly
    }
    return
}
$directory = Split-Path $Image
$config = Join-Path $directory 'coordinator.json'
foreach ($path in @($Image, $config, $directory, (Split-Path $directory), $programFiles) | Select-Object -Unique) {
    try { $attributes = [IO.File]::GetAttributes($path) }
    catch [IO.FileNotFoundException] { continue }
    catch [IO.DirectoryNotFoundException] { continue }
    if ($attributes -band [IO.FileAttributes]::ReparsePoint) {
        throw "Unsafe coordinator destination $path is a reparse point. Restore a protected Program Files directory."
    }
    Check-Permissions $path 1 0x500D0156 # file/dir writes, delete, change ACL/owner, generic write/all
}
Check-Permissions $ServiceName 2 0x500D0002 # service change-config, delete, change ACL/owner, generic write/all
Check-Permissions "MACHINE\SYSTEM\CurrentControlSet\Services\$ServiceName" 4 0x500D0026 # set value, create subkey/link, delete, ACL/owner, generic write/all

$destination = [CoordinatorPreflight]::Identify($Image)
$space = Get-CoordinatorNamespace
$services = foreach ($class in 'Win32_Service', 'Win32_SystemDriver') {
    Get-CimInstance $class -Property Name,PathName -Filter "Name <> '$ServiceName'"
}
foreach ($service in $services) {
    $command = [CoordinatorPreflight]::ExpandSystem(([string]$service.PathName).Trim())
    if (!$command) { continue }
    $driver = $service.CimClass.CimClassName -eq 'Win32_SystemDriver'
    if ($command.StartsWith('"')) {
        $end = $command.IndexOf('"', 1)
        if ($end -lt 1) { continue }
        $candidates = @($command.Substring(1, $end - 1))
    } else {
        # CreateProcess tries successive whitespace boundaries for an unquoted image.
        $candidates = @(foreach ($match in [regex]::Matches($command, '\s+|$')) { $command.Substring(0, $match.Index) })
    }
    foreach ($candidate in $candidates) {
        $imageName = $candidate
        if (($imageName -split '[\\/]')[-1] -notmatch '\.') { $imageName += '.exe' }
        if (Check-CoordinatorReference $imageName $service.Name $driver $destination $space) { break }
    }
}
