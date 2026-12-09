# Automatic RDP session optimization

Setup installs the **RDPWrapKit Session Optimization** task for new and existing accounts. It runs when a user signs in or reconnects over Remote Desktop. The script checks the protocol of its own session and exits on a local console. Multiple users can run it at the same time. [Windows session protocol query](https://learn.microsoft.com/en-us/windows/win32/api/wtsapi32/nf-wtsapi32-wtsquerysessioninformationw)

In an RDP session the script disables two Windows effects for the current desktop.

- Client-area animations in applications that honor the Windows animation preference.
- Window minimize and maximize animations.

This can reduce transient frames while a macro waits for a window to settle. The effect depends on the application. An app's rendering, image matching and frame rate can be measured with your usual macro in the same scene before and after enabling the task.

The script leaves the shortcut's display and experience choices intact, including resolution, color depth, font smoothing, menu animation and full-window dragging. Windows keeps the two changes in memory. A tuned desktop transferred to the local console can keep these settings until sign-out. [Windows animation preferences](https://learn.microsoft.com/en-us/windows/win32/api/winuser/nf-winuser-systemparametersinfow)

## Turn it off

To opt out for your account, run these commands in PowerShell while signed in as that user.

```powershell
$directory = New-Item -ItemType Directory -Force -Path "$env:LOCALAPPDATA\RDPWrapKit"
New-Item -ItemType File -Force -Path (Join-Path $directory.FullName 'disable-session-optimization')
```

Sign out and sign back in to restore your saved Windows preferences. Delete the marker file and reconnect to re-enable tuning.

To turn it off for every user, open Task Scheduler as an administrator, select **Task Scheduler Library → RDPWrapKit Session Optimization**, and choose **Disable**. **Enable** restores it. Rerunning Setup preserves the task's disabled state. The wizard's Uninstall option and the Windows uninstaller both remove the task and script.

## Check a session

The task runs Windows PowerShell with the interactive user's ordinary permissions. The script is installed in the RDPWrapKit folder under 64-bit Program Files. It uses a process-scoped RemoteSigned execution policy. Group Policy and application control can still prevent execution.

In Task Scheduler, check **Last Run Time** after signing in or reconnecting. **Last Run Result** is zero after successful tuning, a console skip or a user opt-out. A failed protocol query or setting produces a nonzero result. To see the error in the affected desktop, run the task's script from PowerShell.

```powershell
powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File "$env:ProgramW6432\RDPWrapKit\Optimize-RdpSession.ps1"
```

On a multi-user host, check both RDP desktops separately. Verify a fresh sign-in and a disconnect/reconnect with a second account still signed in. A new console sign-in should retain its saved animation preferences.
