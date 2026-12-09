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
    [StructLayout(LayoutKind.Sequential)]
    struct UnicodeString { public ushort Length, MaximumLength; public IntPtr Buffer; }
    [StructLayout(LayoutKind.Sequential)]
    struct ObjectAttributes {
        public int Length; public IntPtr Root, Name; public uint Flags; public IntPtr Security, QualityOfService;
    }
    [StructLayout(LayoutKind.Sequential)]
    struct IoStatus { public IntPtr Status, Information; }
    [DllImport("ntdll.dll")]
    static extern int NtOpenFile(out SafeFileHandle file, uint access, ref ObjectAttributes attributes,
        out IoStatus status, uint share, uint options);
    [DllImport("ntdll.dll")]
    static extern int NtOpenSymbolicLinkObject(out SafeFileHandle link, uint access, ref ObjectAttributes attributes);
    [DllImport("ntdll.dll")]
    static extern int NtQuerySymbolicLinkObject(SafeFileHandle link, ref UnicodeString target, IntPtr returnedLength);
    [DllImport("ntdll.dll")]
    static extern int RtlNtStatusToDosError(int status);
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
    static extern uint GetFullPathName(string path, uint size, StringBuilder buffer, IntPtr part);
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
    static extern uint QueryDosDevice(string name, StringBuilder target, uint size);
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
    static extern IntPtr FindFirstVolume(StringBuilder volume, int size);
    [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)]
    static extern bool FindNextVolume(IntPtr search, StringBuilder volume, int size);
    [DllImport("kernel32.dll")]
    static extern bool FindVolumeClose(IntPtr search);
    [DllImport("userenv.dll", CharSet=CharSet.Unicode, SetLastError=true)]
    static extern bool ExpandEnvironmentStringsForUser(IntPtr token, string input, StringBuilder output, uint size);
    [DllImport("kernel32.dll", SetLastError=true)]
    static extern bool DeviceIoControl(SafeFileHandle file, uint control, IntPtr input, int inputSize,
        byte[] output, int outputSize, out int returned, IntPtr overlapped);
    [StructLayout(LayoutKind.Sequential)]
    struct FileId { public long Volume, Low, High; }
    [StructLayout(LayoutKind.Explicit, Size=52)]
    struct LegacyFileInfo { // BY_HANDLE_FILE_INFORMATION
        [FieldOffset(28)] public uint Volume;
        [FieldOffset(44)] public uint IndexHigh;
        [FieldOffset(48)] public uint IndexLow;
    }
    [StructLayout(LayoutKind.Sequential)]
    struct AttributeTag { public uint Attributes, Tag; }
    [DllImport("kernel32.dll", SetLastError=true)]
    static extern bool GetFileInformationByHandleEx(SafeFileHandle file, int infoClass, out FileId id, int size);
    [DllImport("kernel32.dll", SetLastError=true)]
    static extern bool GetFileInformationByHandle(SafeFileHandle file, out LegacyFileInfo info);
    [DllImport("kernel32.dll", EntryPoint="GetFileInformationByHandleEx", SetLastError=true)]
    static extern bool GetCaseInfo(SafeFileHandle file, int infoClass, out int flags, int size);
    [DllImport("kernel32.dll", EntryPoint="GetFileInformationByHandleEx", SetLastError=true)]
    static extern bool GetAttributeTag(SafeFileHandle file, int infoClass, out AttributeTag info, int size);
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
        public string PathName, Id, ParentId, Missing, Redirect;
        public bool Exists, CaseSensitive, IsDirectory;
    }
    public static string DosName(string name) {
        var output = new StringBuilder(32768);
        return QueryDosDevice(name, output, (uint)output.Capacity) == 0 ? null : output.ToString();
    }
    public static string[] LocalVolumes() {
        var names = new System.Collections.Generic.List<string>();
        var name = new StringBuilder(128); // A volume GUID path has a fixed length.
        IntPtr search = FindFirstVolume(name, name.Capacity);
        if (search == new IntPtr(-1)) throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot enumerate local volumes");
        try {
            do { names.Add(name.ToString()); } while (FindNextVolume(search, name, name.Capacity));
            int error = Marshal.GetLastWin32Error();
            if (error != 18) throw new Win32Exception(error, "Cannot enumerate local volumes");
            return names.ToArray();
        } finally { FindVolumeClose(search); }
    }
    // Only the local volume root is opened by absolute file name. Each subsequent
    // open has exactly one component relative to a directory handle we already hold.
    static int OpenObject(string name, SafeFileHandle parent, bool symbolicLink, out SafeFileHandle handle) {
        if (name.Length > 32766) throw new IOException("Service image path is too long");
        if (parent != null && (name.Length == 0 || name == "." || name == ".." || name.IndexOfAny(new[]{'\\','/',':','\0'}) >= 0))
            throw new IOException("Unsupported service image component " + name);
        var chars = GCHandle.Alloc(name, GCHandleType.Pinned);
        try {
            ushort length = (ushort)(name.Length * 2);
            var counted = GCHandle.Alloc(new UnicodeString { Length = length, MaximumLength = length,
                Buffer = chars.AddrOfPinnedObject() }, GCHandleType.Pinned);
            try {
                var attributes = new ObjectAttributes { Length = Marshal.SizeOf(typeof(ObjectAttributes)),
                    Root = parent == null ? IntPtr.Zero : parent.DangerousGetHandle(),
                    Name = counted.AddrOfPinnedObject(), Flags = 0x40 }; // OBJ_CASE_INSENSITIVE
                if (symbolicLink) return NtOpenSymbolicLinkObject(out handle, 1, ref attributes);
                IoStatus io;
                // FILE_READ_ATTRIBUTES | SYNCHRONIZE, share all, OPEN_REPARSE_POINT | SYNCHRONOUS_IO_NONALERT
                return NtOpenFile(out handle, 0x100080, ref attributes, out io, 7, 0x200020);
            } finally { counted.Free(); }
        } finally { chars.Free(); GC.KeepAlive(parent); }
    }
    static Win32Exception NativeError(int status, string path) {
        int code = RtlNtStatusToDosError(status);
        return new Win32Exception(code, "Cannot inspect " + path + ": " + new Win32Exception(code).Message);
    }
    public static string GlobalDosName(string name) {
        string path = @"\GLOBAL??\" + name;
        SafeFileHandle link;
        int status = OpenObject(path, null, true, out link);
        using (link) {
            if (status < 0) {
                int code = RtlNtStatusToDosError(status);
                if (code == 2 || code == 3) return null;
                throw NativeError(status, path);
            }
            var target = new UnicodeString { MaximumLength = 65534, Buffer = Marshal.AllocHGlobal(65534) };
            try {
                status = NtQuerySymbolicLinkObject(link, ref target, IntPtr.Zero);
                if (status < 0) throw NativeError(status, path);
                return Marshal.PtrToStringUni(target.Buffer, target.Length / 2);
            } finally { Marshal.FreeHGlobal(target.Buffer); }
        }
    }
    public static string ExpandSystem(string input) {
        if (input.IndexOf('%') < 0) return input;
        var output = new StringBuilder(32768);
        if (!ExpandEnvironmentStringsForUser(IntPtr.Zero, input, output, (uint)output.Capacity))
            throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot expand service environment");
        return output.ToString();
    }
    public static string FullName(string path) {
        var buffer = new StringBuilder(32768);
        uint size = GetFullPathName(path, (uint)buffer.Capacity, buffer, IntPtr.Zero);
        if (size == 0 || size >= buffer.Capacity) throw new IOException("Cannot normalize " + path);
        return buffer.ToString();
    }
    static string Substitute(SafeFileHandle file, string path, string suffix) {
        byte[] data = new byte[16384];
        int returned;
        if (!DeviceIoControl(file, 0x900A8, IntPtr.Zero, 0, data, data.Length, out returned, IntPtr.Zero))
            throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot read reparse point " + path);
        uint tag = BitConverter.ToUInt32(data, 0);
        if (tag != 0xA0000003 && tag != 0xA000000C) throw new IOException("Unsupported reparse point " + path);
        int header = tag == 0xA0000003 ? 16 : 20;
        int start = header + BitConverter.ToUInt16(data, 8), count = BitConverter.ToUInt16(data, 10);
        if (returned < header || count == 0 || count % 2 != 0 || start + count > returned)
            throw new IOException("Invalid reparse point " + path);
        if (tag == 0xA000000C && (BitConverter.ToUInt32(data, 16) & 1) != 0)
            throw new IOException("Cannot establish an absolute target for relative reparse point " + path);
        return Encoding.Unicode.GetString(data, start, count).TrimEnd('\\') + suffix;
    }
    static readonly Regex ShortName = new Regex(@"^[^.\\ ]{1,6}~[0-9]{1,6}(?:\.[^.\\ ]{1,3})?$", RegexOptions.CultureInvariant);
    public static bool Collision(ImageIdentity expected, ImageIdentity other) {
        if (expected.Exists && other.Exists) return expected.Id == other.Id;
        if (expected.Exists != other.Exists) {
            if (!expected.Exists || other.Missing.LastIndexOf('\\') != 0 || !ShortName.IsMatch(other.Missing.Substring(1))) return false;
            return expected.ParentId == other.Id; // replacement can assign a new short name
        }
        if (expected.Id != other.Id) return false; // IDs of the nearest existing directories
        string[] a = expected.Missing.Split('\\'), b = other.Missing.Split('\\');
        if (a.Length != b.Length) return false;
        var comparison = expected.CaseSensitive ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        for (int i = 0; i < a.Length; i++)
            if (!String.Equals(a[i], b[i], comparison) && !ShortName.IsMatch(b[i])) return false;
        return true;
    }
    static string FileIdentity(SafeFileHandle file, string path) {
        if (Environment.OSVersion.Version < new Version(6, 2)) {
            LegacyFileInfo info;
            if (!GetFileInformationByHandle(file, out info)) throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot identify " + path);
            if ((info.IndexHigh | info.IndexLow) == 0) throw new IOException("No file ID available for " + path);
            return info.Volume + "/" + info.IndexHigh + "/" + info.IndexLow;
        }
        FileId id;
        if (!GetFileInformationByHandleEx(file, 18, out id, Marshal.SizeOf(typeof(FileId))))
            throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot identify " + path);
        return id.Volume + "/" + id.Low + "/" + id.High;
    }
    // The first missing component leaves us holding its parent. An existing link
    // gives us its substitute name through that same handle. Neither the link nor
    // a previously inspected parent is reopened by pathname.
    public static ImageIdentity Inspect(string device, string tail) {
        if (!Regex.IsMatch(device, @"^\\Device\\[^\\/:]+$", RegexOptions.IgnoreCase) ||
            !tail.StartsWith(@"\") || tail.Contains("/") || Regex.IsMatch(tail, @"(?:^|\\)\.{1,2}(?:\\|$)|\\\\"))
            throw new IOException("Unsupported local image path " + device + tail);
        string path = device + tail.TrimEnd('\\'), current = device, parentId = null;
        SafeFileHandle handle;
        int status = OpenObject(device + @"\", null, false, out handle);
        try {
            if (status < 0) throw NativeError(status, device);
            while (true) {
                AttributeTag info;
                if (!GetAttributeTag(handle, 9, out info, Marshal.SizeOf(typeof(AttributeTag))))
                    throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot inspect attributes on " + current);
                string suffix = path.Substring(current.Length);
                if ((info.Tag & 0x20000000) != 0)
                    return new ImageIdentity { Redirect = Substitute(handle, current, suffix) };
                bool directory = (info.Attributes & 16) != 0;
                if (suffix.Length > 0 && directory) {
                    int end = path.IndexOf('\\', current.Length + 1);
                    if (end < 0) end = path.Length;
                    string component = path.Substring(current.Length + 1, end - current.Length - 1);
                    if (end == path.Length) parentId = FileIdentity(handle, current);
                    SafeFileHandle child;
                    status = OpenObject(component, handle, false, out child);
                    if (status >= 0) {
                        handle.Dispose();
                        handle = child;
                        current = path.Substring(0, end);
                        continue;
                    }
                    if (child != null) child.Dispose();
                    int code = RtlNtStatusToDosError(status);
                    if (code != 2 && code != 3) throw NativeError(status, path.Substring(0, end));
                }
                var result = new ImageIdentity { PathName = path, Missing = suffix, Exists = suffix.Length == 0,
                    IsDirectory = directory, Id = FileIdentity(handle, current), ParentId = parentId };
                int flags;
                if (!result.Exists && GetCaseInfo(handle, 23, out flags, 4)) result.CaseSensitive = (flags & 1) != 0;
                return result;
            }
        } finally { if (handle != null) handle.Dispose(); }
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

function Get-CoordinatorNamespace([switch]$VolumesOnly) {
    $space = [pscustomobject]@{ Volumes=@{}; Drives=@{}; Shares=@{}; Hosts=@{}; SystemRoot=[CoordinatorPreflight]::ExpandSystem('%SystemRoot%') }
    foreach ($volume in [CoordinatorPreflight]::LocalVolumes()) {
        $guid = $volume.TrimEnd('\')
        $volumeName = $guid.Substring(4)
        $device = [CoordinatorPreflight]::GlobalDosName($volumeName)
        if ($device -match '^\\Device\\[^\\/]+$') {
            $space.Volumes[$device] = $guid
            $space.Drives[$volumeName] = $device
        }
    }
    if ($VolumesOnly) { return $space }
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

# Expand ordinary names in their original volume or UNC share before replacing
# the root. Literal namespaces and reparse substitutes retain their components.
function Resolve-CoordinatorReference([string]$Reference, [bool]$Driver, $Space) {
    $path = [CoordinatorPreflight]::ExpandSystem($Reference)
    $ambiguous = ''
    if ($path -match '%[^%]+%') { throw "Unresolved machine environment variable in service image $Reference" }
    $literal = $false
    for ($depth = 0; $depth -lt 32; $depth++) {
        $prefix = '^(?:\\\\[?.]\\|\\(?:\?\?|Global\?\?|DosDevices)\\)'
        if ($path.Contains('/')) {
            $ordinary = $path.Replace('/', '\')
            if ($literal -or $ordinary -match $prefix -or $ordinary -match '^\\Device\\') {
                throw "Unsupported separator in literal service image $Reference"
            }
            $path = $ordinary
        }
        if ($path.StartsWith('\\.\')) { $path = [CoordinatorPreflight]::FullName($path) }
        $namespace = $path -match $prefix
        if ($namespace) {
            $path = $path.Substring($Matches[0].Length)
            $literal = $true
            if ($path -match '^UNC\\') { $path = '\\' + $path.Substring(4) }
            elseif ($path -match '^GLOBALROOT\\') {
                $path = $path.Substring(10)
                if ($path -notmatch '^\\Device\\') { throw "Unsupported global object in service image $Reference" }
            }
        } elseif (!$literal -and ($path.StartsWith('\\') -or $path -match '^[A-Z]:\\')) {
            $path = [CoordinatorPreflight]::FullName($path)
            if ($path -match $prefix) { throw "Unsupported DOS device in service image $Reference" }
        }
        if ($path -match '^\\Device\\(?:Mup|LanmanRedirector)\\(?:;[^\\]+\\)?(.+)$') {
            $path = '\\' + $Matches[1]
            $literal = $true
        }
        if ($path -match '^\\\\([^\\]+)\\([^\\]+)(\\.*)?$') {
            $server, $share, $tail = $Matches[1].TrimEnd('.'), $Matches[2], $Matches[3]
            if ($literal -and $tail -match '(?:^|\\)\.{1,2}(?:\\|$)|\\\\') { throw "Unsupported literal UNC components in $Reference" }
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
        if ($path.StartsWith('\\')) { throw "Unsupported UNC image $Reference" }
        if ($path -match '^(\\Device\\[^\\]+)(\\.*)?$') {
            $device, $tail = $Matches[1], $Matches[2]
            if (!$Space.Volumes.ContainsKey($device)) { throw "Unresolved device image $Reference. Identify its backing volume before retrying." }
        } elseif ($namespace -and $path -match '^(Volume\{[0-9a-f-]{36}\})(\\.*)?$') {
            $volume, $tail = $Matches[1], $Matches[2]
            $device = $Space.Drives[$volume]
            if (!$device) { throw "Unresolved local volume in $Reference" }
        } elseif ($path -match '^([A-Z]:)(\\.*)$') {
            $drive, $tail = $Matches[1], $Matches[2]
            if (!$Space.Drives.ContainsKey($drive)) { $Space.Drives[$drive] = [CoordinatorPreflight]::GlobalDosName($drive) }
            $device = $Space.Drives[$drive]
            if (!$device) { throw "Unresolved drive $drive in the system namespace for service image $Reference" }
            if (!$Space.Volumes.ContainsKey($device)) {
                if ($device -notmatch '^(?:\\Device\\|\\(?:\?\?|Global\?\?)\\|\\\\)') { throw "Unsupported drive backing for $Reference" }
                $path = $device.TrimEnd('\') + $tail
                $literal = $true
                continue
            }
        } elseif ($namespace) {
            throw "Unsupported DOS device in service image $Reference. Configure a system-visible volume path."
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

        if (!$tail) { $tail = '\' }
        if ($tail -match '[<>"|?*]') {
            if ($literal) { throw "Unsupported literal image component in $Reference" }
            return
        }
        $stream = $tail.IndexOf(':')
        if ($stream -ge 0) { $tail = $tail.Substring(0, $stream) } # replacing a file also replaces its streams
        $identity = [CoordinatorPreflight]::Inspect($device, $tail)
        if ($identity.Redirect) {
            $path = $identity.Redirect
            if ($path -notmatch $prefix -and $path -notmatch '^(?:\\Device\\|\\\\)') { throw "Unsupported reparse target in $Reference" }
            $literal = $true
            continue
        }
        return [pscustomobject]@{ Path=$path; Identity=$identity; Ambiguous=$ambiguous }
    }
    throw "Unresolved or cyclic service image $Reference"
}

function Check-CoordinatorReference($Reference, $Name, $Driver, $Destination, $Space) {
    $resolved = Resolve-CoordinatorReference $Reference $Driver $Space
    if (!$resolved) { return $false }
    $identity = $resolved.Identity
    if ([CoordinatorPreflight]::Collision($Destination, $identity)) {
        $why = $resolved.Ambiguous
        if (!$identity.Exists) { $why += ' Possible destination or future short name.' }
        throw "A foreign service may use the coordinator image through $Reference. Check $Name before retrying. $why"
    }
    return $identity.Exists -and !$identity.IsDirectory
}

function Check-CoordinatorRegistration($Name, [string]$Command, [bool]$Driver, $Destination, $Space) {
    try {
        $command = [CoordinatorPreflight]::ExpandSystem($Command.Trim())
        if (!$command) { return }
        if ($command.StartsWith('"')) {
            $end = $command.IndexOf('"', 1)
            if ($end -lt 1 -or ($Driver -and $end -ne $command.Length - 1)) { throw 'Unresolved quoted image path.' }
            $candidates = @($command.Substring(1, $end - 1))
        } elseif ($Driver) {
            $candidates = @($command)
        } else {
            $candidates = @(foreach ($match in [regex]::Matches($command, '\s+|$')) { $command.Substring(0, $match.Index) })
        }
        foreach ($candidate in $candidates) {
            $found = Check-CoordinatorReference $candidate $Name $Driver $Destination $Space
            if (!$Driver -and ($candidate -split '[\\/]')[-1] -notmatch '\.') {
                # A service can run an exact extensionless file or an .exe candidate.
                $withExtension = Check-CoordinatorReference ($candidate + '.exe') $Name $false $Destination $Space
                $found = $found -or $withExtension
            }
            if ($found) { break }
        }
    } catch { throw "Check the image location of registration '$Name' before retrying. $($_.Exception.Message)" }
}

if ($MyInvocation.InvocationName -eq '.') { return }
# Inno passes <commonpf64>\<product>\Coordinator\Coordinator.exe in both modes.
$directory = [IO.Path]::GetDirectoryName($Image)
$product = [IO.Path]::GetDirectoryName($directory)
$programFiles = [IO.Path]::GetDirectoryName($product)
if ($programFiles -notmatch '^([A-Z]:)\\') { throw "Unsupported Program Files root $programFiles" }
$drive = $Matches[1]
$space = Get-CoordinatorNamespace -VolumesOnly:$RootOnly
$backing = [CoordinatorPreflight]::GlobalDosName($drive)
if (!$backing -or $backing -ne [CoordinatorPreflight]::DosName($drive) -or !$space.Volumes.ContainsKey($backing)) {
    throw "Cannot verify the installer and system use the same local Program Files drive $drive."
}
$ancestors = @()
for ($parent = [IO.Directory]::GetParent($programFiles); $parent; $parent = $parent.Parent) {
    $ancestors = @($parent.FullName) + $ancestors
}
# The lock-time pass also precedes Inno's file-existence checks during legacy removal.
# Validate each containing directory before inspecting anything below it.
$config = [IO.Path]::Combine($directory, 'coordinator.json')
$paths = $ancestors + @($programFiles, $product, $directory, $Image, $config)
foreach ($path in $paths | Select-Object -Unique) {
    try { $attributes = [IO.File]::GetAttributes($path) }
    catch [IO.FileNotFoundException], [IO.DirectoryNotFoundException] {
        if ($path -eq $programFiles -or $path -in $ancestors) { throw }
        continue
    }
    if ($attributes -band [IO.FileAttributes]::ReparsePoint) {
        throw "Unsafe coordinator destination $path is a reparse point. Restore a protected Program Files directory."
    }
    if ($path -in $ancestors) { Check-Permissions $path 1 0x500D0040 -CurrentOnly }
    else { Check-Permissions $path 1 0x500D0156 } # file/dir writes, delete, change ACL/owner, generic write/all
}
if ($RootOnly) { return }
# The CLR reads this optional file before service code runs. Setup ships none.
$sidecar = "$Image.config"
try {
    $null = [IO.File]::GetAttributes($sidecar)
    throw "Unapproved CLR configuration at $sidecar. Move it out of the coordinator directory before retrying."
} catch [IO.FileNotFoundException], [IO.DirectoryNotFoundException] { }
Check-Permissions $ServiceName 2 0x500D0002 # service change-config, delete, change ACL/owner, generic write/all
Check-Permissions "MACHINE\SYSTEM\CurrentControlSet\Services\$ServiceName" 4 0x500D0026 # set value, create subkey/link, delete, ACL/owner, generic write/all

$destination = (Resolve-CoordinatorReference $Image $false $space).Identity
$services = foreach ($class in 'Win32_Service', 'Win32_SystemDriver') {
    Get-CimInstance $class -Property Name,PathName -Filter "Name <> '$ServiceName'"
}
foreach ($service in $services) {
    $driver = $service.CimClass.CimClassName -eq 'Win32_SystemDriver'
    Check-CoordinatorRegistration $service.Name $service.PathName $driver $destination $space
}
