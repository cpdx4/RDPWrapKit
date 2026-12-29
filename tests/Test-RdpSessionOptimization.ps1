# Run with Windows PowerShell 5.1 or PowerShell 7. The Windows smoke check sends real notifications.
$ErrorActionPreference = 'Stop'
$payload = Join-Path (Split-Path $PSScriptRoot) 'scripts/Optimize-RdpSession.ps1'
if (-not (Test-Path -LiteralPath $payload)) { throw 'The session optimization payload is missing.' }
. $payload
$null = Get-RdpSessionApi # Compile the real interop declarations, including ANIMATIONINFO.

class SimulatedSession {
    static [int] $Protocol
    static [int] $Bytes
    static [bool] $QuerySucceeded
    static [bool] $NullBuffer
    static [int] $FailedAction
    static [int] $FailedNotification
    static [string[]] $Calls

    static [bool] WTSQuerySessionInformationW([IntPtr] $server, [int] $session, [int] $field, [ref] $buffer, [ref] $bytes) {
        [SimulatedSession]::Calls += "query $server $session $field"
        $bytes.Value = [SimulatedSession]::Bytes
        if (-not [SimulatedSession]::NullBuffer) {
            $buffer.Value = [Runtime.InteropServices.Marshal]::AllocHGlobal(2)
            [Runtime.InteropServices.Marshal]::WriteInt16($buffer.Value, [SimulatedSession]::Protocol)
        }
        return [SimulatedSession]::QuerySucceeded
    }

    static [void] WTSFreeMemory([IntPtr] $buffer) {
        [SimulatedSession]::Calls += 'free'
        [Runtime.InteropServices.Marshal]::FreeHGlobal($buffer)
    }

    static [bool] SystemParametersInfoW([int] $action, [int] $size, [IntPtr] $value, [int] $flags) {
        [SimulatedSession]::Calls += "effect $action $size $value $flags"
        return $action -ne [SimulatedSession]::FailedAction
    }

    static [bool] SystemParametersInfoW([int] $action, [int] $size, [ref] $info, [int] $flags) {
        [SimulatedSession]::Calls += "effect $action $size $($info.Value.cbSize) $($info.Value.iMinAnimate) $flags"
        return $action -ne [SimulatedSession]::FailedAction
    }

    static [bool] SendNotifyMessageW([IntPtr] $window, [int] $message, [IntPtr] $action, [IntPtr] $data) {
        [SimulatedSession]::Calls += "notify $window $message $action $data"
        return $action.ToInt32() -ne [SimulatedSession]::FailedNotification
    }
}

function Get-RdpSessionApi { [SimulatedSession] }

$passed = 0
function Test-Session([string] $Name, [string[]] $Expected, [bool] $ShouldFail = $false) {
    [SimulatedSession]::Calls = @()
    $failure = $null
    try { Invoke-RdpSessionOptimization } catch { $failure = $_ }
    if (($null -ne $failure) -ne $ShouldFail -or
        ([SimulatedSession]::Calls -join ', ') -ne ($Expected -join ', ')) {
        throw "$Name - expected [$Expected], received [$([SimulatedSession]::Calls)], error [$failure]"
    }
    $script:passed++
    Write-Output "PASS $Name"
}

$oldLocalAppData = $env:LOCALAPPDATA
$profile = Join-Path ([IO.Path]::GetTempPath()) ([guid]::NewGuid().ToString())
try {
    $env:LOCALAPPDATA = $profile
    $normal = @('query 0 -1 16', 'free')
    # SPI_SETCLIENTAREAANIMATION(FALSE), SPI_SETANIMATION(sizeof(ANIMATIONINFO), {8, 0}).
    # Both flags arguments must be zero so neither preference is written to the profile.
    $client = 'effect 4163 0 0 0'
    $window = 'effect 73 8 8 0 0'
    $notifyClient = 'notify 65535 26 4163 0'
    $notifyWindow = 'notify 65535 26 73 0'
    $tuned = $normal + @($client, $notifyClient, $window, $notifyWindow)
    [SimulatedSession]::Bytes = 2
    [SimulatedSession]::QuerySucceeded = $true
    [SimulatedSession]::Protocol = 0
    Test-Session 'console' $normal
    [SimulatedSession]::Protocol = 1
    Test-Session 'other protocol' $normal
    [SimulatedSession]::Protocol = 2
    Test-Session 'RDP logon' $tuned
    Test-Session 'RDP reconnect reapplies the same values' $tuned
    [SimulatedSession]::Bytes = 1
    Test-Session 'truncated protocol buffer' $normal $true
    [SimulatedSession]::Bytes = 2
    [SimulatedSession]::NullBuffer = $true
    Test-Session 'missing protocol buffer' @('query 0 -1 16') $true
    [SimulatedSession]::QuerySucceeded = $false
    Test-Session 'failed protocol query' @('query 0 -1 16') $true
    [SimulatedSession]::QuerySucceeded = $true
    [SimulatedSession]::NullBuffer = $false
    [SimulatedSession]::FailedAction = 4163
    Test-Session 'failed client setter only skips its notification' ($normal + @($client, $window, $notifyWindow)) $true
    [SimulatedSession]::FailedAction = 73
    Test-Session 'failed window setter only skips its notification' ($normal + @($client, $notifyClient, $window)) $true
    [SimulatedSession]::FailedAction = 0
    foreach ($action in 4163, 73) {
        [SimulatedSession]::FailedNotification = $action
        Test-Session "notification failure for action $action" $tuned $true
    }
    [SimulatedSession]::FailedNotification = 0

    $directory = New-Item -ItemType Directory -Path (Join-Path $profile 'RDPWrapKit') -Force
    $null = New-Item -ItemType File -Path (Join-Path $directory.FullName 'disable-session-optimization')
    Test-Session 'current user opted out' @()
    & (Get-Process -Id $PID).Path -NoProfile -NonInteractive -ExecutionPolicy RemoteSigned -File $payload
    if ($LASTEXITCODE -ne 0) { throw 'Opted-out action returned a failure exit code.' }
    $passed++
    Write-Output 'PASS opted-out PowerShell file entry point'
    $env:LOCALAPPDATA = Join-Path $profile 'other-user'
    Test-Session 'another interactive user still receives tuning' $tuned

    if ($env:OS -eq 'Windows_NT') {
        foreach ($action in 4163, 73) {
            if (-not [RdpWrapKit.SessionApi]::SendNotifyMessageW([IntPtr]65535, 26, [IntPtr]$action, [IntPtr]::Zero)) {
                throw "Windows rejected WM_SETTINGCHANGE for action $action."
            }
            $passed++
            Write-Output "PASS native Windows notification for action $action"
        }
    }
} finally {
    $env:LOCALAPPDATA = $oldLocalAppData
    if (Test-Path -LiteralPath $profile) { Remove-Item -LiteralPath $profile -Recurse -Force }
}
Write-Output "$passed session optimization tests passed."
