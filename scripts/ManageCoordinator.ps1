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
    [StructLayout(LayoutKind.Sequential)]
    struct FileId { public long Volume, Low, High; }
    [DllImport("kernel32.dll", SetLastError=true)]
    static extern bool GetFileInformationByHandleEx(SafeFileHandle file, int infoClass, out FileId id, int size);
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
        public string PathName, Id;
        public bool Exists;
    }
    // Resolve a missing leaf through its first existing ancestor, including
    // junctions and short directory names. File IDs also recognize hard links.
    public static ImageIdentity Identify(string path) {
        var absolute = new StringBuilder(32768);
        uint size = GetFullPathName(path, (uint)absolute.Capacity, absolute, IntPtr.Zero);
        if (size == 0 || size >= absolute.Capacity) throw new IOException("Cannot normalize " + path);
        string current = absolute.ToString(), suffix = "";
        int rootLength = current.StartsWith(@"\\?\Volume{", StringComparison.OrdinalIgnoreCase) ? current.IndexOf('\\', 4) + 1 : 3;
        while (current != null) {
            using (var handle = CreateFile(current, 0, 7, IntPtr.Zero, 3, 0x02000000, IntPtr.Zero)) {
                if (!handle.IsInvalid) {
                    var final = new StringBuilder(32768);
                    uint len = GetFinalPathNameByHandle(handle, final, (uint)final.Capacity, 1);
                    if (len == 0 || len >= final.Capacity) throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot resolve " + current);
                    var result = new ImageIdentity { PathName = final.ToString().TrimEnd('\\') + suffix, Exists = suffix.Length == 0 };
                    if (result.Exists) {
                        FileId id;
                        if (!GetFileInformationByHandleEx(handle, 18, out id, Marshal.SizeOf(typeof(FileId))))
                            throw new Win32Exception(Marshal.GetLastWin32Error(), "Cannot identify " + current);
                        result.Id = id.Volume + "/" + id.Low + "/" + id.High;
                    }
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
$services = foreach ($class in 'Win32_Service', 'Win32_SystemDriver') {
    Get-CimInstance $class -Property Name,PathName -Filter "Name <> '$ServiceName'"
}
foreach ($service in $services) {
    $command = [Environment]::ExpandEnvironmentVariables(([string]$service.PathName).Trim())
    if ($command.StartsWith('"')) {
        $end = $command.IndexOf('"', 1)
        if ($end -lt 1) { continue }
        $candidates = @($command.Substring(1, $end - 1))
    } else {
        # CreateProcess tries successive whitespace boundaries for an unquoted image.
        $candidates = @(foreach ($match in [regex]::Matches($command, '\s+|$')) { $command.Substring(0, $match.Index) })
    }
    foreach ($candidate in $candidates) {
        $local = $candidate -replace '^(?:\\\\\?\\|\\\?\?\\)(?=[A-Za-z]:)', ''
        $local = $local -replace '^\\SystemRoot\\', ($env:SystemRoot + '\')
        $local = $local -replace '^\\\?\?\\(?=Volume\{)', '\\?\'
        if ($local -notmatch '^(?:[A-Za-z]:[\\/]|\\\\\?\\Volume\{[0-9a-f-]{36}\}\\)') { continue }
        $driveRoot = $Matches[0]
        if ($local.Substring($driveRoot.Length) -match '[:<>"|?*]') { continue }
        if ([CoordinatorPreflight]::GetDriveType($driveRoot) -notin 2,3,5,6) { continue }
        if (($local -split '[\\/]')[-1] -notmatch '\.') { $local += '.exe' }
        $identity = [CoordinatorPreflight]::Identify($local)
        if ($destination.PathName -eq $identity.PathName -or ($destination.Id -and $destination.Id -eq $identity.Id)) {
            throw "A foreign service uses $Image through $local. Check $($service.Name) before retrying."
        }
        if ($identity.Exists) { break }
    }
}
