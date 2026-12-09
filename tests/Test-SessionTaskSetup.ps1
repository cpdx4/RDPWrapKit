# Run elevated on a disposable Windows machine after compiling SessionTaskSetup.iss.
param([Parameter(Mandatory)] [string] $Setup)
$ErrorActionPreference = 'Stop'
$taskName = 'RDPWrapKit Session Optimization Test'
$directory = Join-Path $env:ProgramFiles $taskName
$payload = Join-Path $directory 'Optimize-RdpSession.ps1'
$uninstaller = Join-Path $directory 'unins000.exe'
$offline = '/SchedulerOffline=1'
$service = New-Object -ComObject Schedule.Service
$service.Connect()
$root = $service.GetFolder('\')
$passed = 0

function Find-Task {
    try { $root.GetTask($taskName) } catch {
        if ($_.Exception.GetBaseException().HResult -ne -2147024894) { throw }
    }
}
function Check([bool] $Condition, [string] $Name) {
    if (-not $Condition) { throw $Name }
    $script:passed++
    Write-Output "PASS $Name"
}
function Run-Setup([string] $Exe, [string[]] $Options = @(), [switch] $ExpectFailure, [switch] $CaptureLog) {
    $log = [IO.Path]::GetTempFileName()
    try {
        $options = @('/VERYSILENT', '/SUPPRESSMSGBOXES', '/NORESTART', ('/LOG="{0}"' -f $log)) + $Options
        $process = Start-Process -FilePath $Exe -ArgumentList $options -Wait -PassThru
        if (($process.ExitCode -ne 0) -ne $ExpectFailure.IsPresent) {
            Get-Content -LiteralPath $log
            throw "$Exe exited with $($process.ExitCode)"
        }
        if ($CaptureLog) { Get-Content -LiteralPath $log -Raw }
    } finally { Remove-Item -LiteralPath $log -Force -ErrorAction SilentlyContinue }
}
if ((Find-Task) -or (Test-Path -LiteralPath $directory)) { throw 'Test installation already exists.' }
try {
    $registrationFailure = Run-Setup $Setup '/RegistrationError=1' -ExpectFailure -CaptureLog
    $registrationPattern = 'Registration exception: schtasks\.exe returned -?[1-9]\d*\r?\n(?:[ \t]*\r?\n)*[ \t]+\S'
    Check ($registrationFailure -match $registrationPattern) 'registration exception includes the native diagnostic and exit code'
    foreach ($mode in 1, 2, 4, 5, 6, 3) {
        Run-Setup $Setup "/Mode=$mode"
        Check (-not (Find-Task) -and -not (Test-Path -LiteralPath $payload)) "mode $mode skips the hook"
    }
    Run-Setup $Setup @('/Mode=3', $offline)
    Check (-not (Find-Task)) 'wizard can remove a legacy installation without Task Scheduler'
    Run-Setup $uninstaller $offline
    Check (-not (Find-Task)) 'maintenance-only uninstaller succeeds without Task Scheduler'
    Run-Setup $Setup
    $task = Find-Task
    Check (($null -ne $task) -and (Test-Path -LiteralPath $payload)) 'Setup installs task and script'
    $definition = $task.Definition
    $logon = $definition.Triggers.Item(1)
    $connect = $definition.Triggers.Item(2)
    Check ($definition.Triggers.Count -eq 2 -and $logon.Type -eq 9 -and -not $logon.UserId -and
        $connect.Type -eq 11 -and $connect.StateChange -eq 3 -and -not $connect.UserId) 'any logon and remote connect'
    $group = $definition.Principal.GroupId
    if ($group -notlike 'S-1-*') {
        $group = (New-Object Security.Principal.NTAccount($group)).Translate([Security.Principal.SecurityIdentifier]).Value
    }
    Check ($group -eq 'S-1-5-4' -and $definition.Principal.LogonType -eq 4 -and $definition.Principal.RunLevel -eq 0) 'least privilege with the interactive group'
    Check ($definition.Settings.MultipleInstances -eq 0 -and -not $definition.Settings.DisallowStartIfOnBatteries -and
        -not $definition.Settings.StopIfGoingOnBatteries) 'concurrent users and battery operation'
    $action = $definition.Actions.Item(1)
    Check ($action.Path -eq "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" -and
        $action.Arguments -like '*-NoProfile*' -and $action.Arguments -like '*-NonInteractive*' -and
        $action.Arguments -like '*-WindowStyle Hidden*' -and $action.Arguments.EndsWith('-File "' + $payload + '"')) 'protected PowerShell and quoted payload'
    $task.Enabled = $false
    Run-Setup $Setup
    Check (-not (Find-Task).Enabled) 'repair preserves machine-wide disable'
    Run-Setup $Setup @('/Mode=3', $offline) -ExpectFailure
    Check ((Find-Task) -and (Test-Path -LiteralPath $payload)) 'wizard stops with the owned task and script intact'
    Run-Setup $uninstaller $offline -ExpectFailure
    Check ((Find-Task) -and (Test-Path -LiteralPath $payload)) 'standard uninstall stops with the owned task and script intact'
    Remove-Item -LiteralPath $payload
    Run-Setup $Setup @('/Mode=3', $offline) -ExpectFailure
    Check ([bool](Find-Task)) 'an owned task still protects removal after manual deletion of the script'
    Run-Setup $Setup
    Run-Setup $Setup '/Mode=3'
    Check (-not (Find-Task) -and -not (Test-Path -LiteralPath $payload)) 'wizard uninstall removes task and script'
    Run-Setup $Setup
    Run-Setup $uninstaller
    Check (-not (Find-Task) -and -not (Test-Path -LiteralPath $payload)) 'standard uninstall removes task and script'
} finally {
    if (Find-Task) { $root.DeleteTask($taskName, 0) }
    if (Test-Path -LiteralPath $uninstaller) { Run-Setup $uninstaller }
}
Write-Output "$passed installer lifecycle tests passed."
