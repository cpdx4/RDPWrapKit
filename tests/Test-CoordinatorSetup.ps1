# Run elevated on a disposable Windows desktop after building the fixture.
param([Parameter(Mandatory)] [string] $Setup)
$ErrorActionPreference = 'Stop'
$name = 'RDPWrapKitLaunchCoordinator'
$otherName = 'RDPWrapKitCoordinatorFixtureForeign'
$root = Join-Path $env:ProgramFiles 'RDPWrapKit Coordinator Fixture'
$dir = Join-Path $root 'Coordinator'
$app = Join-Path $env:TEMP ("Coordinator product {0} {1}" -f [char]0x3a9, $PID)
$exe = Join-Path $dir 'Coordinator.exe'
$json = Join-Path $dir 'coordinator.json'
$product = Join-Path $app 'product-fixture.txt'
$uninstaller = Join-Path $app 'unins000.exe'
$command = '"{0}" service' -f $exe
$lock = Join-Path $env:ProgramFiles 'RDPWrapKitLaunchCoordinator.lock'
$localService = New-Object PSCredential('NT AUTHORITY\LocalService', (New-Object Security.SecureString))
$passed = 0

function Check([bool] $ok, [string] $description) {
    if (!$ok) { throw $description }
    $script:passed++
    Write-Host "PASS $description"
}
function Registration {
    Get-CimInstance Win32_Service -Filter "Name='$name'"
}
function NativeSC([string[]] $options) {
    $output = & "$env:SystemRoot\System32\sc.exe" @options
    if ($LASTEXITCODE) { throw "sc $options returned $LASTEXITCODE. $output" }
    $output
}
function Run([string] $program, [string[]] $options = @(), [switch] $Failure) {
    $log = [IO.Path]::GetTempFileName()
    try {
        $arguments = @('/VERYSILENT', '/SUPPRESSMSGBOXES', '/NORESTART', ('/LOG="{0}"' -f $log))
        if ($program -eq $Setup) { $arguments += ('/DIR="{0}"' -f $app) }
        $process = Start-Process $program -ArgumentList ($arguments + $options) -Wait -PassThru
        if (($process.ExitCode -ne 0) -ne $Failure.IsPresent) {
            Get-Content -LiteralPath $log | Out-Host
            throw "$program $options exited with $($process.ExitCode)"
        }
        if ($Failure) { Get-Content -LiteralPath $log -Raw }
    } finally { Remove-Item -LiteralPath $log -Force }
}
function Cancel-Uninstall {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class UninstallDialog {
    [DllImport("user32.dll", CharSet=CharSet.Unicode)]
    public static extern IntPtr FindWindow(string type, string title);
    [DllImport("user32.dll")] public static extern IntPtr GetDlgItem(IntPtr dialog, int id);
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr window, int message, IntPtr w, IntPtr l);
}
'@
    $process = Start-Process $uninstaller -PassThru
    try {
        $deadline = [DateTime]::UtcNow.AddSeconds(30)
        do {
            $dialog = [UninstallDialog]::FindWindow('#32770', 'RDPWrapKit Coordinator Fixture Uninstall')
            $no = [UninstallDialog]::GetDlgItem($dialog, 7)
            if ($no -ne [IntPtr]::Zero) { break }
            Start-Sleep -Milliseconds 100
        } while ([DateTime]::UtcNow -lt $deadline)
        if ($no -eq [IntPtr]::Zero) { throw 'Could not locate the fixture uninstall confirmation.' }
        if (![UninstallDialog]::PostMessage($dialog, 0x111, [IntPtr]7, $no)) { throw 'Could not select No.' }
        if (!$process.WaitForExit(30000)) { throw 'Uninstaller did not exit after cancellation.' }
    } finally { $process.Dispose() }
}

if ((Registration) -or (Get-Service $otherName -ErrorAction SilentlyContinue) -or (Test-Path $root) -or (Test-Path $app) -or (Test-Path $lock)) { throw 'Fixture requires a clean host.' }
try {
    foreach ($mode in 1, 2, 4, 5, 6) {
        Run $Setup @("/Mode=$mode", '/COORDINATOR=1', '/SCMOffline=1')
        Check (!(Test-Path $dir) -and !(Registration)) "maintenance mode $mode skips payload and service"
    }
    [IO.File]::WriteAllText($lock, 'existing administrator file')
    try {
        $log = Run $Setup @('/Mode=3', '/SCMOffline=1') -Failure
        Check ($log -match 'existing lock file' -and [IO.File]::ReadAllText($lock) -ceq 'existing administrator file') 'legacy removal preserves a pre-existing lock filename and its contents'
    } finally { Remove-Item $lock }
    Run $Setup @('/Mode=3', '/SCMOffline=1')
    Run $uninstaller '/SCMOffline=1'
    Check (!(Test-Path $uninstaller)) 'both legacy removals succeed with an unavailable service manager'

    foreach ($subflow in 'accounts','shortcuts') {
        Run $Setup "/InstallSubflow=$subflow"
        Check ((Test-Path $exe) -and (Test-Path $json) -and !(Test-Path $product) -and !(Registration)) "$subflow-only Install installs payload without TermWrap or service opt-in"
        Run $uninstaller
    }
    Run $Setup '/COORDINATOR=0'
    Check ((Test-Path $exe) -and (Test-Path $json) -and !(Registration) -and !(Test-Path "$app\Coordinator.exe")) 'ordinary Install packages fixed-path files without enabling the service'
    foreach ($path in $dir, $exe, $json) {
        $acl = Get-Acl -LiteralPath $path
        $writeMask = [Security.AccessControl.FileSystemRights]::Write -bor [Security.AccessControl.FileSystemRights]::Delete -bor [Security.AccessControl.FileSystemRights]::ChangePermissions
        $grants = $acl.GetAccessRules($true, $true, [Security.Principal.SecurityIdentifier]) | Where-Object {
            $_.IdentityReference.Value -in 'S-1-1-0','S-1-5-11','S-1-5-32-545','S-1-5-4' -and
            $_.AccessControlType -eq 'Allow' -and ($_.FileSystemRights -band $writeMask)
        }
        Check (!$grants) "ordinary users have no write grant on $path"
    }

    [IO.File]::WriteAllText($exe, 'distinct payload used by foreign registration')
    $hash = (Get-FileHash $exe).Hash
    $saved = Join-Path $root 'saved fixture payload'
    Move-Item $dir $saved
    (New-Service -Name $otherName -BinaryPathName ('"{0}\COORDI~1\COORDI~1.EXE" service' -f $root) -StartupType Manual).Dispose()
    try {
        $log = Run $Setup -Failure
        Check ($log -match 'short name' -and !(Test-Path $dir)) 'possible future short names for both missing directory and image prevent first copy'
    } finally {
        $null = NativeSC @('delete', $otherName)
        Move-Item $saved $dir
    }
    # Exercise the production classifier with local share and drive metadata.
    # Synthetic names avoid creating shares, connecting a drive or loading a driver.
    & {
        . "$PSScriptRoot\..\scripts\ManageCoordinator.ps1" -Image $exe -ServiceName $name
        $space = Get-CoordinatorNamespace
        $space.Shares['fixture-share'] = $dir
        $space.Drives['J:'] = '\\localhost\fixture-share'
        $destination = (Resolve-CoordinatorReference $exe $false $space).Identity
        $volumePath = (Get-Volume -DriveLetter $exe[0]).Path
        $device = [CoordinatorPreflight]::DosName($volumePath.Substring(4).TrimEnd('\'))
        $ntImage = $device + $exe.Substring(2)
        foreach ($reference in @(
            '\\localhost\fixture-share\Coordinator.exe', '\\?\UNC\localhost\fixture-share\Coordinator.exe',
            '\\localhost\fixture-share\..\Coordinator.exe', '\\localhost\fixture-share/Coordinator.exe',
            ('\\.\' + $exe + '.'), '\\.\UNC\localhost\fixture-share\Coordinator.exe.',
            '\??\UNC\localhost\fixture-share\Coordinator.exe', 'J:\Coordinator.exe',
            ('\\.\' + $volumePath.Substring(4) + $exe.Substring(3)),
            ('\\?\GLOBALROOT' + $ntImage), $ntImage, ('\DosDevices\' + $exe)
        )) {
            $reason = ''
            try { Check-CoordinatorReference $reference 'fixture' $true $destination $space } catch { $reason = $_.Exception.Message }
            Check ($reason -match 'foreign service') "local reference resolves to protected file: $reference"
        }
        $reason = ''
        try { Check-CoordinatorReference '\\unknown-host.invalid\fixture-share\Coordinator.exe' 'fixture' $false $destination $space } catch { $reason = $_.Exception.Message }
        Check ($reason -match 'ambiguous' -and $reason -match 'fixture-share') 'inconclusive hostname with colliding local share fails without resolving the remote hostname'
        Check-CoordinatorReference '\\unknown-host.invalid\fixture-share\distinct.exe' 'fixture' $false $destination $space
        Check $true 'clearly distinct UNC file passes using only local share metadata'
        $expected = Join-Path $env:SystemRoot 'System32\drivers\example.sys'
        $resolved = Resolve-CoordinatorReference 'System32\drivers\example.sys' $true $space
        Check ($resolved.Path -eq $expected) 'relative driver image resolves from the Windows directory'
        Check ([CoordinatorPreflight]::ExpandSystem('%SystemRoot%\System32') -eq "$env:SystemRoot\System32") 'service variables expand in the system environment'
        $different = (Resolve-CoordinatorReference $json $false $space).Identity
        $different.PathName = $destination.PathName.ToLowerInvariant()
        Check (![CoordinatorPreflight]::Collision($destination, $different)) 'distinct existing file IDs prevail over case-folded matching names'
        function RegistrationError($imageCommand, [bool]$driver) {
            try { Check-CoordinatorRegistration $otherName $imageCommand $driver $destination $space }
            catch { return $_.Exception.Message }
        }
        $prefix = Join-Path $root 'fixture-driver'
        $driverImage = "$prefix full.sys"
        $extensionless = Join-Path $root 'fixture-module'
        $null = New-Item -ItemType HardLink -Path $driverImage -Target $exe
        $null = New-Item -ItemType HardLink -Path $extensionless -Target $exe
        try {
            [IO.File]::WriteAllText("$prefix.exe", 'unrelated earlier command prefix')
            [IO.File]::WriteAllText("$extensionless.exe", 'unrelated sibling')
            $reason = RegistrationError $driverImage $true
            Check ($reason -match 'foreign service' -and $reason.Contains($otherName)) 'driver uses its entire unquoted filename despite an existing executable at an earlier space'
            $reason = RegistrationError ('"{0}" argument' -f $extensionless) $false
            Check ($reason -match 'foreign service' -and $reason.Contains($otherName)) 'service checks the exact extensionless image even when its .exe sibling exists'
            Remove-Item -LiteralPath $extensionless
            [IO.File]::WriteAllText($extensionless, 'separate extensionless file')
            $reason = RegistrationError ($extensionless + ' --format %RDPWRAPKIT_FIXTURE_UNDEFINED%') $false
            Check (!$reason) 'selection of an unrelated extensionless file and its .exe sibling ends the image scan before service arguments'
        } finally { Remove-Item -LiteralPath $driverImage, $extensionless, "$prefix.exe", "$extensionless.exe" }
        foreach ($reference in '%RDPWRAPKIT_FIXTURE_UNDEFINED%\image.exe', '\\.\RdpWrapKitFixtureDevice') {
            $reason = RegistrationError $reference $false
            Check ($reason -match 'unresolved|unsupported' -and $reason.Contains($otherName)) "unresolved image identifies the registration to inspect: $reference"
        }
        $letter = 90..68 | ForEach-Object { '{0}:' -f [char]$_ } | Where-Object { ![CoordinatorPreflight]::DosName($_) } | Select-Object -First 1
        if (!$letter) { throw 'Fixture needs one unused local drive letter.' }
        & "$env:SystemRoot\System32\subst.exe" $letter $root
        if ($LASTEXITCODE) { throw "Cannot create the fixture's logon-local mapping for $letter" }
        try {
            $reason = RegistrationError "$letter\Coordinator.exe" $false
            Check ($reason -match 'unresolved drive' -and $reason.Contains($otherName)) 'an installer-logon-only drive cannot establish a distinct service image'
            $space.Drives[$letter] = $device + $dir.Substring(2)
            $reason = RegistrationError "$letter\Coordinator.exe" $false
            Check ($reason -match 'foreign service' -and $reason.Contains($otherName)) 'service follows system-visible backing metadata when the installer drive maps elsewhere'
        } finally {
            & "$env:SystemRoot\System32\subst.exe" $letter /D
            if ($LASTEXITCODE) { throw "Cannot remove the fixture mapping for $letter" }
        }
        $changing = Join-Path $root 'changing fixture directory'
        $probe = Join-Path $changing 'Coordinator.exe'
        $null = [IO.Directory]::CreateDirectory($changing)
        try {
            [IO.File]::WriteAllText($probe, 'separate local file')
            $initial = (Resolve-CoordinatorReference $probe $false $space).Identity
            Check ($initial.Exists -and $initial.Id -ne $destination.Id) 'ordinary component initially leads to a distinct local file'
            [IO.File]::Delete($probe)
            [IO.Directory]::Delete($changing)
            $null = New-Item -ItemType Junction -Path $changing -Target $dir
            $observation = [CoordinatorPreflight]::Inspect($device, $probe.Substring(2))
            Check ($observation.Redirect -and !$observation.Id) 'a new intermediate junction interrupts the native identity open and returns its substitute name'
            $reason = RegistrationError ('"{0}"' -f $probe) $false
            Check ($reason -match 'foreign service') 'the separately classified junction target identifies the registered image'
        } finally {
            if ([IO.Directory]::Exists($changing)) {
                if (!([IO.File]::GetAttributes($changing) -band [IO.FileAttributes]::ReparsePoint)) { [IO.File]::Delete($probe) }
                [IO.Directory]::Delete($changing)
            }
        }
    }
    $originalProgramFiles = $env:ProgramW6432
    try {
        $env:ProgramW6432 = Join-Path $root 'unrelated environment override'
        & "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "$PSScriptRoot\..\scripts\ManageCoordinator.ps1" -Image $exe -ServiceName $name -RootOnly
        Check ($LASTEXITCODE -eq 0) 'destination ancestors come from the installer image despite an unrelated ProgramW6432 environment value'
    } finally { $env:ProgramW6432 = $originalProgramFiles }
    $foreignTree = Join-Path $root 'linked fixture data'
    $null = [IO.Directory]::CreateDirectory($foreignTree)
    [IO.File]::WriteAllText("$foreignTree\coordinator.json", 'unrelated content')
    Move-Item $dir $saved
    try {
        $null = New-Item -ItemType Junction -Path "$foreignTree\Coordinator.exe" -Target $saved
        $null = New-Item -ItemType Junction -Path $dir -Target $foreignTree
        $parentError = "Unsafe coordinator destination $dir is a reparse point"
        foreach ($program in $Setup, $uninstaller) {
            $log = Run $program -Failure
            Check ($log.Contains($parentError) -and [IO.File]::ReadAllText("$foreignTree\coordinator.json") -ceq 'unrelated content') "destination parent is rejected before its linked child is inspected by $program"
        }
    } finally {
        if ([IO.Directory]::Exists($dir)) { [IO.Directory]::Delete($dir) }
        if ([IO.Directory]::Exists("$foreignTree\Coordinator.exe")) { [IO.Directory]::Delete("$foreignTree\Coordinator.exe") }
        Remove-Item -LiteralPath $foreignTree -Recurse
        Move-Item $saved $dir
    }
    $aliasDir = Join-Path $root 'aliased directory'
    $null = New-Item -ItemType Junction -Path $aliasDir -Target $dir
    try {
        Move-Item $exe "$exe.saved"
        (New-Service -Name $otherName -BinaryPathName ('"{0}\.\Coordinator.exe" service' -f $aliasDir) -StartupType Manual).Dispose()
        try {
            $log = Run $Setup -Failure
            Check ($log -match 'foreign service' -and !(Test-Path $exe)) 'a foreign alias of a missing destination refuses first copy'
            Move-Item "$exe.saved" $exe
            $log = Run $Setup '/Mode=3' -Failure
            Check ($log -match 'foreign service' -and (Get-FileHash $exe).Hash -eq $hash) 'a foreign directory alias of the existing image refuses wizard removal'
        } finally { $null = NativeSC @('delete', $otherName) }
    } finally { [IO.Directory]::Delete($aliasDir) }
    $volume = (Get-Volume -DriveLetter $exe[0]).Path
    if ($volume -notlike '\\?\Volume*') { throw "Cannot identify fixture volume: $volume" }
    $volumeImage = $volume + $exe.Substring(3)
    (New-Service -Name $otherName -BinaryPathName ('"{0}" service' -f $volumeImage) -StartupType Manual).Dispose()
    try {
        $log = Run $Setup -Failure
        Check ($log -match 'foreign service' -and (Get-FileHash $exe).Hash -eq $hash) 'local volume GUID image of separately named registration prevents replacement'
        Move-Item $exe "$exe.saved"
        try {
            $log = Run $Setup -Failure
            Check ($log -match 'foreign service' -and !(Test-Path $exe)) 'local volume GUID image with missing leaf prevents first copy'
        } finally { Move-Item "$exe.saved" $exe }
    } finally { $null = NativeSC @('delete', $otherName) }
    $hardlink = Join-Path $root 'independent-name.exe'
    $null = New-Item -ItemType HardLink -Path $hardlink -Target $exe
    (New-Service -Name $otherName -BinaryPathName ('"{0}" service' -f $hardlink) -StartupType Manual).Dispose()
    try {
        $log = Run $uninstaller -Failure
        Check ($log -match 'foreign service' -and (Get-FileHash $exe).Hash -eq $hash) 'foreign hardlink with a different basename refuses standard removal'
    } finally {
        $null = NativeSC @('delete', $otherName)
        Remove-Item $hardlink
    }
    (New-Service -Name $otherName -BinaryPathName $command -StartupType Manual).Dispose()
    try {
        $log = Run $Setup '/COORDINATOR=1' -Failure
        $removeLog = Run $uninstaller -Failure
        Check ($log -match 'foreign service' -and $removeLog -match 'foreign service' -and
            (Get-Service $otherName) -and !(Registration) -and (Get-FileHash $exe).Hash -eq $hash) 'a separately named service using the protected image prevents replacement and removal'
    } finally { $null = NativeSC @('delete', $otherName) }
    foreach ($foreign in 'account', 'path', 'type', 'arguments') {
        $parameters = @{Name=$name; BinaryPathName=$command; StartupType='Manual'}
        if ($foreign -ne 'account') { $parameters.Credential = $localService }
        if ($foreign -eq 'path') { $parameters.BinaryPathName = '"{0}\System32\cmd.exe" service' -f $env:SystemRoot }
        if ($foreign -eq 'arguments') { $parameters.BinaryPathName += ' extra' }
        (New-Service @parameters).Dispose()
        if ($foreign -eq 'type') { $null = NativeSC @('config', $name, 'type=', 'share') }
        $before = Registration
        foreach ($action in 'repair', 'wizard', 'standard') {
            $log = switch ($action) {
                repair   { Run $Setup '/COORDINATOR=1' -Failure }
                wizard   { Run $Setup '/Mode=3' -Failure }
                standard { Run $uninstaller -Failure }
            }
            $after = Registration
            Check ($log -match 'foreign service' -and $after.PathName -ceq $before.PathName -and
                $after.StartName -ceq $before.StartName -and $after.ServiceType -ceq $before.ServiceType -and
                (Test-Path $product) -and (Get-FileHash $exe).Hash -eq $hash) "$action preserves foreign $foreign registration and payload"
        }
        $null = NativeSC @('delete', $name)
    }
    $sidecar = "$exe.config"
    [IO.File]::WriteAllText($sidecar, '<configuration/>')
    try {
        $log = Run $Setup '/COORDINATOR=1' -Failure
        Check ($log.Contains($sidecar) -and !(Registration) -and (Get-FileHash $exe).Hash -eq $hash) 'first opt-in refuses an unapproved CLR sidecar even with inherited protected permissions'
    } finally { Remove-Item -LiteralPath $sidecar }
    Run $Setup '/COORDINATOR=1'
    $owned = Registration
    Check ($owned.StartName -eq 'NT AUTHORITY\LocalService' -and $owned.PathName -ceq $command -and
        $owned.ServiceType -eq 'Own Process' -and $owned.StartMode -eq 'Auto' -and $owned.State -eq 'Running') 'explicit opt-in starts a real own-process LocalService registration'
    # Exercise an untrusted write grant without assigning any real account a new right.
    $untrusted = [Security.Principal.SecurityIdentifier]'S-1-5-21-42424242-31415926-27182818-998877'
    [IO.File]::WriteAllText($sidecar, '<configuration/>')
    try {
        $acl = Get-Acl $sidecar
        $acl.AddAccessRule((New-Object Security.AccessControl.FileSystemAccessRule($untrusted, 'Modify', 'Allow')))
        Set-Acl $sidecar $acl
        foreach ($action in 'repair', 'wizard', 'standard') {
            $log = switch ($action) {
                repair   { Run $Setup '/COORDINATOR=1' -Failure }
                wizard   { Run $Setup '/Mode=3' -Failure }
                standard { Run $uninstaller -Failure }
            }
            Check ($log.Contains($sidecar) -and (Registration).ProcessId -eq $owned.ProcessId -and
                [IO.File]::ReadAllText($sidecar) -ceq '<configuration/>') "$action rejects an independently writable CLR sidecar before stopping the service"
        }
    } finally { Remove-Item -LiteralPath $sidecar }
    foreach ($path in $root, $dir, $json, $exe) {
        $acl = Get-Acl $path
        $original = $acl.Sddl
        $acl.AddAccessRule((New-Object Security.AccessControl.FileSystemAccessRule($untrusted, 'Modify', 'Allow')))
        Set-Acl $path $acl
        try {
            $log = Run $Setup -Failure
            Check ($log -match 'unsafe permissions' -and (Registration).ProcessId -eq $owned.ProcessId) "untrusted write grant on $path is rejected before stopping or copying"
        } finally {
            $acl.SetSecurityDescriptorSddlForm($original)
            Set-Acl $path $acl
        }
    }
    $sddl = (NativeSC @('sdshow', $name) | Where-Object { $_ -match '^D:' }).Trim()
    $null = NativeSC @('sdset', $name, $sddl.Insert(2, "(A;;DC;;;$untrusted)"))
    try {
        $log = Run $Setup -Failure
        Check ($log -match 'unsafe permissions' -and (Registration).ProcessId -eq $owned.ProcessId) 'untrusted service change-config grant refuses active repair'
    } finally { $null = NativeSC @('sdset', $name, $sddl) }
    $key = "HKLM:\SYSTEM\CurrentControlSet\Services\$name"
    $keyAcl = Get-Acl $key
    $original = $keyAcl.Sddl
    $keyAcl.AddAccessRule((New-Object Security.AccessControl.RegistryAccessRule($untrusted, 'SetValue', 'Allow')))
    Set-Acl $key $keyAcl
    try {
        $log = Run $Setup -Failure
        Check ($log -match 'unsafe permissions' -and (Registration).ProcessId -eq $owned.ProcessId) 'untrusted write access to stored service definition refuses active repair'
    } finally {
        $keyAcl.SetSecurityDescriptorSddlForm($original)
        Set-Acl $key $keyAcl
    }
    Cancel-Uninstall
    Check ((Registration).ProcessId -eq $owned.ProcessId -and (Test-Path $product) -and (Test-Path $exe)) 'declining the standard uninstall confirmation leaves the running service intact'
    foreach ($mode in 1, 2, 4, 5, 6) {
        Run $Setup @("/Mode=$mode", '/COORDINATOR=1', '/SCMOffline=1')
        Check ((Registration).ProcessId -eq $owned.ProcessId) "maintenance mode $mode leaves an active service running"
    }
    $config = '{"maxCpuPercent":93,"minAvailableMiB":789,"minAvailablePercent":12,"startupSpacingSeconds":4}'
    [IO.File]::WriteAllText($json, $config)
    Set-Service $name -StartupType Manual
    Run $Setup
    $repair = Registration
    Check ($repair.State -eq 'Running' -and $repair.ProcessId -ne $owned.ProcessId -and $repair.StartMode -eq 'Manual' -and
        [IO.File]::ReadAllText($json) -ceq $config) 'active repair replaces the stopped image, restarts, and preserves manual registration and configuration'
    Stop-Service $name
    Set-Service $name -StartupType Disabled
    $sddl = (NativeSC @('sdshow', $name) | Where-Object { $_ -match '^D:' }).Trim()
    $null = NativeSC @('sdset', $name, $sddl.Insert(2, '(D;;RPWP;;;BA)'))
    try {
        Run $Setup '/COORDINATOR=1'
        Check ((Registration).StartMode -eq 'Disabled' -and (Registration).State -eq 'Stopped') 'disabled repair needs neither start nor stop access'
    } finally { $null = NativeSC @('sdset', $name, $sddl) }
    $disabled = Registration
    Check ($disabled.StartMode -eq 'Disabled' -and $disabled.State -eq 'Stopped' -and
        [IO.File]::ReadAllText($json) -ceq $config) 'repair preserves disabled state and edited configuration even with opt-in switch'
    $barrier = Join-Path $app 'repair-barrier'
    $repairProcess = Start-Process $Setup -ArgumentList ('/VERYSILENT /SUPPRESSMSGBOXES /NORESTART /DIR="{0}" /Barrier="{1}"' -f $app,$barrier) -PassThru
    try {
        $deadline = [DateTime]::UtcNow.AddSeconds(45)
        while (!(Test-Path "$barrier.ready") -and [DateTime]::UtcNow -lt $deadline) { Start-Sleep -Milliseconds 100 }
        if (!(Test-Path "$barrier.ready")) { throw 'Repair did not reach its pre-copy barrier.' }
        $log = Run $Setup @('/Mode=3', ('/DIR="{0}-other"' -f $app)) -Failure
        $standardLog = Run $uninstaller -Failure
        Check ($log -match 'another coordinator' -and $standardLog -match 'another coordinator' -and
            (Registration).StartMode -eq 'Disabled' -and (Test-Path $exe)) 'wizard from another product DIR and standard uninstall cannot race repair'
        $null = NativeSC @('delete', $name)
    } finally { [IO.File]::WriteAllText("$barrier.continue", '') }
    Check ($repairProcess.WaitForExit(60000) -and $repairProcess.ExitCode -ne 0 -and !(Registration)) 'switch-free repair refuses to recreate externally removed disabled registration'
    Run $Setup '/COORDINATOR=1'
    Set-Service $name -StartupType Automatic
    [IO.File]::WriteAllText($json, '{}')
    $log = Run $Setup -Failure
    Check ($log -match '(?i)(win32|sc\.exe)' -and $log -match 'coordinator\.json' -and [IO.File]::ReadAllText($json) -eq '{}') 'start failure reports a native diagnostic and preserves invalid operator configuration for repair'
    [IO.File]::WriteAllText($json, $config)
    Run $Setup

    # Deny DELETE to administrators on this test registration, retaining WRITE_DAC for restoration.
    $sddl = (NativeSC @('sdshow', $name) | Where-Object { $_ -match '^D:' }).Trim()
    if (!$sddl.StartsWith('D:(')) { throw "Unexpected fixture service DACL: $sddl" }
    $null = NativeSC @('sdset', $name, $sddl.Insert(2, '(D;;SD;;;BA)'))
    try {
        foreach ($action in 'wizard', 'standard') {
            $log = if ($action -eq 'wizard') { Run $Setup '/Mode=3' -Failure } else { Run $uninstaller -Failure }
            Check ($log -match '(?i)access is denied' -and (Registration).State -eq 'Running' -and (Test-Path $product) -and
                (Test-Path $exe) -and (Test-Path $json)) "$action aborts on native removal failure before deleting product or payload"
        }
    } finally { $null = NativeSC @('sdset', $name, $sddl) }

    $servicePid = (Registration).ProcessId
    $acl = Get-Acl $json
    $original = $acl.Sddl
    $administrators = [Security.Principal.SecurityIdentifier]'S-1-5-32-544'
    (Get-Item $json).IsReadOnly = $true
    try {
        $acl.AddAccessRule((New-Object Security.AccessControl.FileSystemAccessRule($administrators, 'WriteAttributes', 'Deny')))
        Set-Acl $json $acl
        foreach ($action in 'wizard', 'standard') {
            $log = if ($action -eq 'wizard') { Run $Setup '/Mode=3' -Failure } else { Run $uninstaller -Failure }
            Check ($log -match 'Check read-only payload' -and $log.Contains($json) -and $log -match 'Win32 error 5' -and
                (Registration).ProcessId -eq $servicePid -and (Test-Path $exe) -and (Test-Path $product) -and
                (Get-Item $json).IsReadOnly -and [IO.File]::ReadAllText($json) -ceq $config) "$action checks attribute-write access before stopping the service"
        }
    } finally {
        $acl.SetSecurityDescriptorSddlForm($original)
        Set-Acl $json $acl
        (Get-Item $json).IsReadOnly = $false
    }

    $alias = Join-Path $root 'independent configuration.json'
    $null = New-Item -ItemType HardLink -Path $alias -Target $json
    try {
        (Get-Item $json).IsReadOnly = $true
        foreach ($action in 'wizard', 'standard') {
            $log = if ($action -eq 'wizard') { Run $Setup '/Mode=3' -Failure } else { Run $uninstaller -Failure }
            Check ($log -match 'hard link' -and $log.Contains($json) -and (Registration).ProcessId -eq $servicePid -and
                (Test-Path $product) -and (Test-Path $exe) -and (Get-Item $alias).IsReadOnly -and
                [IO.File]::ReadAllText($alias) -ceq $config) "$action preserves the running service and unowned read-only hard link"
        }
    } finally {
        (Get-Item $alias).IsReadOnly = $false
        Remove-Item -LiteralPath $alias
    }

    [IO.File]::WriteAllText($json, $config.Replace('"startupSpacingSeconds":4','"startupSpacingSeconds":3600'))
    Restart-Service $name
    $target = Join-Path $app 'pending.cmd'
    [IO.File]::WriteAllText($target, ('@echo dispatched>"{0}"' -f "$app\dispatched"))
    $client = Start-Process $exe -ArgumentList ('launch -- "{0}"' -f $target) -PassThru
    $deadline = [DateTime]::UtcNow.AddSeconds(10)
    do {
        $status = & $exe status
        if ($status -match 'queue depth 1\b') { break }
        Start-Sleep -Milliseconds 100
    } while ([DateTime]::UtcNow -lt $deadline)
    Check ([bool]($status -match 'queue depth 1\b')) 'interactive launcher is queued before removal'
    (Get-Item $json).IsReadOnly = $true
    $lease = [IO.File]::Open($exe, 'Open', 'Read', 'Read')
    try {
        $remove = Start-Process $Setup -ArgumentList ('/VERYSILENT /SUPPRESSMSGBOXES /NORESTART /Mode=3 /DIR="{0}"' -f $app) -PassThru
        $deadline = [DateTime]::UtcNow.AddSeconds(35)
        while ((Registration) -and [DateTime]::UtcNow -lt $deadline) { Start-Sleep -Milliseconds 100 }
        Check (!(Registration) -and (Test-Path $exe)) 'removal waits for a transient image lock after deleting registration'
    } finally { $lease.Dispose() }
    Check ($remove.WaitForExit(60000) -and $remove.ExitCode -eq 0 -and $client.WaitForExit(10000) -and
        $client.ExitCode -ne 0 -and !(Test-Path "$app\dispatched")) 'queued client exits without dispatch and removal completes after the lock clears'
    Check (!(Registration) -and !(Test-Path $exe) -and !(Test-Path $json) -and !(Test-Path $product)) 'wizard removes active service and read-only configuration after a custom DIR install'
    Run $Setup '/COORDINATOR=1'
    (Get-Item $exe).IsReadOnly = $true
    (Get-Item $json).IsReadOnly = $true
    Run $uninstaller
    Check (!(Registration) -and !(Test-Path $exe) -and !(Test-Path $json) -and !(Test-Path $uninstaller)) 'standard uninstall removes active service, read-only image and read-only configuration'
    Run $Setup '/COORDINATOR=1'
    Stop-Service $name
    $sddl = (NativeSC @('sdshow', $name) | Where-Object { $_ -match '^D:' }).Trim()
    $null = NativeSC @('sdset', $name, $sddl.Insert(2, '(D;;WP;;;BA)'))
    try {
        Run $uninstaller
        Check (!(Registration) -and !(Test-Path $exe)) 'stopped registration with DELETE granted can be removed without STOP'
    } finally { if (Registration) { $null = NativeSC @('sdset', $name, $sddl) } }
} finally {
    if (Registration) {
        Stop-Service $name -ErrorAction SilentlyContinue
        $null = NativeSC @('delete', $name)
    }
    if (Test-Path $uninstaller) { Run $uninstaller }
    foreach ($path in $app, $root) {
        if (Test-Path $path) { Remove-Item -LiteralPath $path -Recurse -Force }
    }
}
Write-Host "$passed installer lifecycle checks passed."
