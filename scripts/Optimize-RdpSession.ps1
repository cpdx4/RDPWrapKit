# Windows PowerShell 5.1. Runs in the interactive user's own session.
function Get-RdpSessionApi {
    if (-not ('RdpWrapKit.SessionApi' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;

namespace RdpWrapKit {
    [StructLayout(LayoutKind.Sequential)]
    public struct AnimationInfo {
        public uint cbSize;
        public int iMinAnimate;
    }

    public static class SessionApi {
        [DllImport("wtsapi32.dll", ExactSpelling = true, SetLastError = true)]
        public static extern bool WTSQuerySessionInformationW(IntPtr server, int session,
            int infoClass, out IntPtr buffer, out int bytes);

        [DllImport("wtsapi32.dll", ExactSpelling = true)]
        public static extern void WTSFreeMemory(IntPtr buffer);

        [DllImport("user32.dll", ExactSpelling = true, SetLastError = true)]
        public static extern bool SystemParametersInfoW(uint action, uint size, IntPtr value, uint flags);

        [DllImport("user32.dll", ExactSpelling = true, SetLastError = true)]
        public static extern bool SystemParametersInfoW(uint action, uint size, ref AnimationInfo value, uint flags);

        [DllImport("user32.dll", ExactSpelling = true, SetLastError = true)]
        public static extern bool SendNotifyMessageW(IntPtr window, uint message, IntPtr wParam, IntPtr lParam);
    }
}
'@ -ErrorAction Stop
    }
    [RdpWrapKit.SessionApi]
}

function Invoke-RdpSessionOptimization {
    $ErrorActionPreference = 'Stop'
    $optOut = Join-Path $env:LOCALAPPDATA 'RDPWrapKit/disable-session-optimization'
    if (Test-Path -LiteralPath $optOut) { return }

    $api = Get-RdpSessionApi
    $buffer = [IntPtr]::Zero
    $bytes = 0
    try {
        # WTS_CURRENT_SERVER_HANDLE, WTS_CURRENT_SESSION, WTSClientProtocolType.
        if (-not $api::WTSQuerySessionInformationW([IntPtr]::Zero, -1, 16, [ref]$buffer, [ref]$bytes)) {
            throw "WTSClientProtocolType query failed (Win32 $([Runtime.InteropServices.Marshal]::GetLastWin32Error()))."
        }
        if ($buffer -eq [IntPtr]::Zero -or $bytes -lt 2) { throw 'Missing WTSClientProtocolType value.' }
        if ([Runtime.InteropServices.Marshal]::ReadInt16($buffer) -ne 2) { return }
    } finally {
        if ($buffer -ne [IntPtr]::Zero) { $api::WTSFreeMemory($buffer) }
    }

    # Apply both settings with zero profile flags, even if one effect is unavailable.
    $broadcast = [IntPtr]0xffff # HWND_BROADCAST
    $settingChange = 0x001A # WM_SETTINGCHANGE
    $setClientAnimation = 0x1043 # SPI_SETCLIENTAREAANIMATION
    $setWindowAnimation = 0x0049 # SPI_SETANIMATION
    $clientAnimation = $api::SystemParametersInfoW($setClientAnimation, 0, [IntPtr]::Zero, 0)
    if ($clientAnimation) {
        $clientAnimation = $api::SendNotifyMessageW($broadcast, $settingChange, [IntPtr]$setClientAnimation, [IntPtr]::Zero)
    }
    $info = New-Object RdpWrapKit.AnimationInfo
    $info.cbSize = [Runtime.InteropServices.Marshal]::SizeOf($info)
    $info.iMinAnimate = 0
    $windowAnimation = $api::SystemParametersInfoW($setWindowAnimation, $info.cbSize, [ref]$info, 0)
    if ($windowAnimation) {
        $windowAnimation = $api::SendNotifyMessageW($broadcast, $settingChange, [IntPtr]$setWindowAnimation, [IntPtr]::Zero)
    }
    if (-not ($clientAnimation -and $windowAnimation)) {
        throw "Could not apply and announce all RDP session effects (client area=$clientAnimation, minimize/maximize=$windowAnimation)."
    }
}

if ($MyInvocation.InvocationName -ne '.') { Invoke-RdpSessionOptimization }
