# Run in an elevated Windows PowerShell on a disposable Windows test machine.
$ErrorActionPreference = 'Stop'
$root = (Get-Item $PSScriptRoot).Parent.Parent.FullName
& "$root\scripts\build_coordinator.ps1"
$name = 'RDPWrapKitLaunchCoordinator'
if (Get-Service -Name $name -ErrorAction SilentlyContinue) { throw "Service $name already exists." }
$install = Join-Path $env:ProgramFiles "Coordinator test $PID"
$work = Join-Path $env:TEMP "Coordinator client $PID"
$testTask = "RDPWrapKitCoordinatorTest-$PID"
$exe = Join-Path $install 'Coordinator.exe'
$created = $false
$scheduled = $false
$csc = "$env:SystemRoot\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$sources = @(Get-ChildItem "$root\scripts\Coordinator\*.cs" | ForEach-Object FullName)

function Assert($condition, $description) {
    if (!$condition) { throw $description }
    Write-Host "PASS $description"
}

try {
    $null = New-Item -ItemType Directory -Path $install, $work
    $userSid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    & icacls.exe $work /grant "*$($userSid):(OI)(CI)M"
    if ($LASTEXITCODE) { throw 'Could not grant the interactive test SID receipt access.' }
    Copy-Item "$root\output\Coordinator.exe", "$root\output\coordinator.json" $install
    foreach ($suite in 'CoreTests','NativeTests') {
        $testSources = @("$PSScriptRoot\$suite.cs")
        if ($suite -eq 'NativeTests') { $testSources += "$PSScriptRoot\RestrictedClient.cs" }
        & $csc /nologo /langversion:5 /warnaserror+ /reference:System.ServiceProcess.dll "/main:$suite" "/out:$install\$suite.exe" @sources @testSources
        if ($LASTEXITCODE) { throw "$suite compilation failed." }
        if ($suite -eq 'NativeTests') {
            & $csc /nologo /langversion:5 /warnaserror+ /target:winexe /reference:System.ServiceProcess.dll /main:NativeTests "/out:$install\WindowedRecorder.exe" @sources @testSources
            if ($LASTEXITCODE) { throw 'Windowed recorder compilation failed.' }
        }
    }
    & "$install\CoreTests.exe" "$install\coordinator.json"
    if ($LASTEXITCODE) { throw 'Portable tests failed.' }

    $account = New-Object PSCredential('NT AUTHORITY\LocalService', (New-Object Security.SecureString))
    $null = New-Service -Name $name -BinaryPathName ('"{0}" service' -f $exe) -Credential $account -StartupType Manual
    $created = $true
    $service = Get-CimInstance Win32_Service -Filter "Name='$name'"
    Assert ($service.StartName -eq 'NT AUTHORITY\LocalService' -and $service.ServiceType -eq 'Own Process') 'real own-process LocalService registration'

    # A pre-existing pipe must prevent startup, even when its owner can impersonate the expected frame format.
    $occupied = New-Object System.IO.Pipes.NamedPipeServerStream('RDPWrapKit.LaunchCoordinator.v1')
    try {
        $refused = $false
        try { Start-Service $name } catch { $refused = $true }
        Assert $refused 'occupied pipe name prevents service startup'
    } finally { $occupied.Dispose() }
    Set-Content "$install\coordinator.json" '{}' -Encoding ASCII
    $refused = $false
    try { Start-Service $name } catch { $refused = $true }
    Assert $refused 'invalid configuration prevents startup'
    # Broad machine-independent CI thresholds, with the production fixed TTL/streak.
    Set-Content "$install\coordinator.json" '{"maxCpuPercent":100,"minAvailableMiB":1,"minAvailablePercent":1,"startupSpacingSeconds":0}' -Encoding ASCII
    Start-Service $name
    Start-Sleep -Seconds 2
    $interactive = (Get-Process -Id $PID).SessionId -gt 0
    if ($interactive) {
        & $exe status
        Assert ($LASTEXITCODE -eq 0) 'public status CLI'
        & "$install\NativeTests.exe" probe
        Assert ($LASTEXITCODE -eq 0) 'interactive native checks'

        & "$install\NativeTests.exe" dispatch "$work\arguments.txt"
        Assert ($LASTEXITCODE -eq 0) 'coordinated executable preserves caller, argv and working directory'
        Start-Sleep -Seconds 5
        & "$install\NativeTests.exe" restricted "$work\filtered.txt"
        if ($LASTEXITCODE) {
            Get-ChildItem -LiteralPath $work | Select-Object Name,Length | Out-Host
            Get-WinEvent -FilterHashtable @{ LogName = 'Application'; Id = 1000,1001,1026; StartTime = (Get-Date).AddMinutes(-3) } -ErrorAction SilentlyContinue |
                Where-Object Message -Match 'NativeTests\.exe' | Select-Object -First 4 -ExpandProperty Message | Out-Host
            throw 'Filtered client or recorder failed.'
        }
        Assert ($LASTEXITCODE -eq 0 -and (Get-Content "$work\filtered.txt")[-1] -eq 'False') 'restricted interactive client and target lack effective administrator membership'
        Start-Sleep -Seconds 5

        $shell = New-Object -ComObject WScript.Shell
        $shortcut = $shell.CreateShortcut("$work\configured.lnk")
        $shortcut.TargetPath = "$install\NativeTests.exe"
        $shortcut.Arguments = 'record "' + "$work\shortcut.txt" + '" linked'
        $shortcut.WorkingDirectory = $work
        $shortcut.Save()
        & $exe launch -- "$work\configured.lnk"
        Assert ($LASTEXITCODE -eq 0) 'coordinated shortcut accepted'
        for ($i = 0; $i -lt 50 -and !(Test-Path "$work\shortcut.txt"); $i++) { Start-Sleep -Milliseconds 100 }
        $record = Get-Content "$work\shortcut.txt"
        Write-Host "Shortcut configured directory '$work'; recorded '$($record[2])'; argument '$($record[3])'."
        Assert ((Test-Path -LiteralPath (Join-Path $record[2] 'configured.lnk')) -and $record[3] -eq 'linked') 'shortcut preserves configured directory and arguments'
        Start-Sleep -Seconds 5

        $batch = Join-Path $work 'start.cmd'
        Set-Content "$work\alias-target.txt" '@echo off' -Encoding ASCII
        $aliasFile = Join-Path $work 'alias.cmd'
        $null = New-Item -ItemType SymbolicLink -Path $aliasFile -Target "$work\alias-target.txt"
        & "$install\NativeTests.exe" alias $aliasFile
        Assert ($LASTEXITCODE -eq 0) 'local command alias retains its extension'
        $targetDirectory = New-Item -ItemType Directory -Path "$work\batch target"
        $batchTarget = Join-Path $targetDirectory.FullName 'entry.cmd'
        Set-Content $batchTarget @('@echo %cd%>"batch.partial"','@echo %~f0>>"batch.partial"','@move /y "batch.partial" "batch.txt" >nul') -Encoding ASCII
        $null = New-Item -ItemType SymbolicLink -Path $batch -Target $batchTarget
        $null = Start-Process -FilePath $batch -WorkingDirectory $work -Wait -PassThru
        $direct = Get-Content "$work\batch.txt"
        Move-Item "$work\batch.txt" "$work\direct-batch.txt"
        & $exe launch -- $batch
        Assert ($LASTEXITCODE -eq 0) 'coordinated batch accepted'
        for ($i = 0; $i -lt 50 -and !(Test-Path "$work\batch.txt"); $i++) { Start-Sleep -Milliseconds 100 }
        $batchRecord = Get-Content "$work\batch.txt"
        Assert (Test-Path -LiteralPath (Join-Path $batchRecord[0] 'configured.lnk')) 'batch runs in containing directory'
        Assert ([IO.Path]::GetFullPath($batchRecord[1]) -eq [IO.Path]::GetFullPath($direct[1])) 'batch alias observes same launch path as direct shell dispatch'
        Start-Sleep -Seconds 5
        & "$install\NativeTests.exe" queued-file "$work\moving.exe"
        Assert ($LASTEXITCODE -eq 0) 'changed target fails closed before dispatch'
    } else {
        Write-Host 'Runner session zero. Interactive dispatch and shortcut tests unavailable.'
    }

    # An independent LocalService client must pass the owner/PID check, but cannot enqueue from session zero.
    & icacls.exe $work /grant '*S-1-5-19:(OI)(CI)M'
    if ($LASTEXITCODE) { throw 'Could not grant LocalService access to test log.' }
    $log = Join-Path $work 'native.log'
    $action = New-ScheduledTaskAction -Execute "$install\NativeTests.exe" -Argument ('probe "' + $log + '"')
    $null = Register-ScheduledTask -TaskName $testTask -Action $action -User 'NT AUTHORITY\LOCAL SERVICE'
    $scheduled = $true
    Start-ScheduledTask $testTask
    $until = (Get-Date).AddSeconds(90)
    do { Start-Sleep -Seconds 1; $state = (Get-ScheduledTask $testTask).State }
    until (($state -ne 'Running' -and (Test-Path $log)) -or (Get-Date) -gt $until)
    if (Test-Path $log) { Get-Content $log }
    $result = (Get-ScheduledTaskInfo $testTask).LastTaskResult
    Assert ($state -ne 'Running' -and $result -eq 0 -and (Test-Path $log)) "session-zero native checks (exit $result)"

    Stop-Service $name
    Assert ((Get-Service $name).Status -eq 'Stopped') 'real service stop'
} finally {
    if ($scheduled) { Unregister-ScheduledTask $testTask -Confirm:$false }
    if ($created) {
        Stop-Service $name -ErrorAction SilentlyContinue
        & sc.exe delete $name
        if ($LASTEXITCODE) { throw 'Could not remove test service.' }
    }
    Remove-Item $work,$install -Recurse -Force -ErrorAction SilentlyContinue
}
