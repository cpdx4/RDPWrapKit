# Shared launch coordinator

## Operator guide

Run the downloaded installer from PowerShell on the host, accept its usual administrator prompt and choose **Install**. The switch starts an automatic LocalService service shared by all local sessions.

```powershell
.\RDPWrapKit-Setup.exe /COORDINATOR=1
```

An ordinary Install also places the launcher and default configuration under the 64-bit Program Files directory. Enabling the service later takes another Install with the switch. Account and shortcut creation within Install support the coordinator. Maintenance modes skip it. Use 64-bit PowerShell for the examples below. Elevate it for service administration. Run launches in the user's ordinary RDP session.

```powershell
$directory = Join-Path $env:ProgramFiles 'RDPWrapKit\Coordinator'
$launcher = Join-Path $directory 'Coordinator.exe'
& $launcher status
& $launcher launch -- 'C:\Macros\Start Natro.lnk'
```

Replace the sample target with an existing absolute local file. To save a launcher shortcut, choose **New → Shortcut** on the desktop and enter the following target, substituting your actual paths. An existing application shortcut retains its own arguments and working directory. Use the existing normal shortcut whenever you want a direct launch.

```text
"C:\Program Files\RDPWrapKit\Coordinator\Coordinator.exe" launch --show-errors -- "C:\Macros\Start Natro.lnk"
```

The launcher prints its queue position and reason while waiting. Ctrl+C cancels the wait. With `--show-errors`, a launch error stays on the desktop until you dismiss it. Scripts can omit the flag to receive errors on stderr and a nonzero exit code without waiting for a click. Shell acceptance means Windows accepted one dispatch request. Confirm in the application that the macro started. The coordinator cannot observe later starts inside the GUI. Direct game launches and a macro's internal restarts bypass CPU/RAM admission.

### Configure, disable or restore the service

Administrators can edit `coordinator.json` alongside the executable. Supply all four integer settings. The CPU threshold is exclusive. Both memory thresholds are inclusive.

| Setting | Allowed values | Default |
| --- | --- | --- |
| `maxCpuPercent` | 1–100 | 80 |
| `minAvailableMiB` | 1–2147483647 | 2048 |
| `minAvailablePercent` | 1–100 | 15 |
| `startupSpacingSeconds` | 0–3600 | 30 |

```powershell
$service = 'RDPWrapKitLaunchCoordinator'
$config = Join-Path $env:ProgramFiles 'RDPWrapKit\Coordinator\coordinator.json'
notepad.exe $config
# Save the file in Notepad before running the next command.
Restart-Service -Name $service
```

A restart discards queued requests, reapplies the startup hold and collects fresh samples. Targets already launched keep running. An invalid configuration prevents startup. Run the status command for the configuration path and validation error, correct the file and start the service.

To disable coordinated launches across accounts, run these commands in elevated PowerShell:

```powershell
$service = 'RDPWrapKitLaunchCoordinator'
Set-Service -Name $service -StartupType Disabled
Stop-Service -Name $service
```

To restore automatic startup and resume coordinated launches:

```powershell
$service = 'RDPWrapKitLaunchCoordinator'
Set-Service -Name $service -StartupType Automatic
Start-Service -Name $service
```

Repair with **Install** preserves the configuration and service startup type, including Disabled. Setup verifies the destination directories before inspecting their contents. It stops at a redirected directory or if an existing payload, its directory or the service definition grants untrusted write access. Restore a protected local directory and trusted permissions, then rerun Setup. Both the wizard's **Uninstall** action and Windows' standard RDPWrapKit uninstaller remove the owned service and its fixed-path files. Save a copy of the configuration before uninstalling if you want to reuse it.

If Setup reports an unexpected `Coordinator.exe.config`, move that file out of the coordinator directory before retrying. This release ships no CLR configuration file. Both uninstallers can remove a read-only coordinator executable or JSON configuration. If a read-only file has another hard link, uninstall stops before removing the service so you can inspect the links and preserve the shared file.

Setup checks other service and driver images against the coordinator using system-wide drive mappings and local volume and share information. It reads each file or directory through an open handle and checks a link's target before following it. An unavailable system drive, an unsupported device or relative link, an ambiguous hostname, or a possible future short name can prevent verification. Setup names the registration and stops before changing the payload. Inspect its image path and configure an absolute, system-visible location before retrying.

Building and running the coordinator service and launcher requires .NET Framework 4.5 or later. The build uses the Framework C# 5 compiler. The installer preflight requires Windows PowerShell 3.0 or later with CIM cmdlets and .NET Framework 4 or later. The automated installer suite runs on Windows Server 2022. Stock Windows 7 installations have not been tested.

## Purpose and boundaries

RDPWrapKit can coordinate user-selected application launches across accounts using one host monitor. A queued launcher waits for CPU and physical-memory headroom, then issues one target dispatch from the requesting user's session and token. Existing Roblox and macro processes remain unchanged. The coordinator does not pool Roblox engines, rewrite Natro, intercept input, capture screens, change display settings, lower priorities, cap FPS or memory, stop applications, or disable other services.

This feature controls admission through its launcher only. Direct launches and game restarts inside an existing macro bypass it. Opening Natro's GUI through the launcher does not coordinate pressing Start later. CPU/RAM admission is not GPU monitoring, resource isolation, or a guarantee of additional session capacity or macro compatibility.

## Architecture

One own-process Windows service, `RDPWrapKitLaunchCoordinator`, runs as `NT AUTHORITY\LocalService`. One .NET Framework executable provides `service`, `status`, and `launch` modes. Ordinary users cannot change its binary, configuration or service definition. No network listener, stored account password, privileged command execution or permanent per-session agent is needed. The launcher waits in the caller's session and exits after dispatch.

The service samples host CPU and available physical memory every two seconds. It maintains a bounded FIFO queue and grants one launch permit at a time under a single lock. Status includes CPU percentage, available and total RAM, sample age, queue depth and admission reason. Waiting launchers display their own queue position and reason without exposing other users' identities or commands.

CPU/RAM thresholds and startup spacing are configurable by an administrator in the protected coordinator directory. Other protocol bounds below are fixed:

- CPU usage must be below 80 percent.
- Available RAM must meet both 2048 MiB and 15 percent of physical memory.
- Three consecutive healthy samples are required. A telemetry gap longer than six seconds resets the streak.
- Default startup spacing is 30 seconds, with a fixed five-second permit lifetime. The conservative hold lasts through permit expiry plus the spacing interval, even if acknowledgment is lost. A configuration update cannot extend the fixed permit lifetime.
- At most 32 clients can wait; one outstanding launch per account SID and session ID. Status requests must remain usable when the launch queue is full.
- Missing, stale (older than six seconds), invalid or unsupported telemetry holds launches. A multi-processor-group machine must not be presented with misleading CPU coverage from `GetSystemTimes`.

These are conservative starting defaults, not measured optimal settings. Invalid configuration produces an actionable error rather than silently relaxing admission. Service restart applies the full initial hold and waits for fresh healthy samples. Queued tickets are not persisted or replayed.

## Authenticated local communication

Use a versioned local named pipe with bounded frames and deadlines. Create the first instance with `FILE_FLAG_FIRST_PIPE_INSTANCE`, reject remote clients on every instance, and keep a service-owned instance open while running. Pipe owner is LocalService. Grant clients only the specific data/read-control/synchronize rights they need, not generic write or permission to create pipe instances.

Before trusting the pipe, the launcher checks its owner and matches its server PID against the running own-process service in SCM. It connects with identification-only impersonation and noninheritable handles. The service obtains the authenticated caller's SID and token session ID after a bounded handshake; it never trusts identity fields supplied in a request. Bind the queue ticket to that connection. Remote, anonymous and service-session launch requests are rejected. No target paths or arguments are sent to the service.

Client cancellation, timeout and lost connections remove pending tickets. Grants carry an expiry based on the machine monotonic clock. A launcher checks expiry immediately before one dispatch attempt. It never automatically retries a possibly dispatched launch. Connection failure or ambiguous dispatch produces a visible error. The original uncoordinated shortcut remains an explicit user-controlled alternative.

## User launch contract

`Coordinator.exe status` reports shared telemetry and service health without changing applications.

`Coordinator.exe launch [--show-errors] -- <absolute-local-target> [arguments...]` waits for a permit and dispatches the requested executable, `.bat`, `.cmd`, `.lnk` or associated `.ahk` from the caller's existing token and session. Extra arguments are supported only for executable targets using standard Windows argv parsing; preserve empty arguments, spaces, quotes and trailing backslashes. Reject extra arguments to shell/batch/association targets before enqueue because their interpreters can expand or discard them. For a normal target use its containing directory; preserve a shortcut's preconfigured arguments, working directory and normal shell behavior. Users needing arguments for a batch/association target can use a preconfigured shortcut.

Do not add a `runas` verb or request elevation. If the target itself requests elevation through its existing manifest or shortcut, Windows controls that elevation and the resulting child identity. The coordinator does not promise that an elevated child retains the launcher's token. Report cancellation/failure without retrying. Target dispatch must never come from the service account.

The launcher does not move focus, manipulate windows, synthesize input, or change the target's environment beyond the documented working directory. Shell dispatch acceptance is not proof that the macro initialized or completed. Help and errors must explain that distinction. Users can create an ordinary Windows shortcut targeting this command; no wizard or macro source changes are required.

## Installer lifecycle

Package the executable and default configuration under the fixed protected path `{commonpf64}\RDPWrapKit\Coordinator`. Preserve existing configuration during repair. Install payloads in all Install subflows, including account/shortcut creation on an existing installation, and not in maintenance-only modes.

The host service is opt-in through the installer command-line switch `/COORDINATOR=1`. Existing opted-in installations are repaired without needing to repeat the switch. Preserve a disabled service on repair. Before replacing the payload verify existing service ownership: own-process type, exact protected executable and service-mode argument, and LocalService account. A same-name or same-path service under another account is foreign. Stop and wait for an owned running service before replacing its binary. Do not overwrite or delete an unrelated service. Report failures and leave working applications alone.

Both wizard uninstall and standard uninstall stop and remove the owned service before deleting its executable. The wizard performs coordinator removal before stopping TermService and must remove the fixed-path payload even after a custom installation directory. Standard uninstall performs removal at `usUninstall`, after confirmation and before file deletion. A legacy installation without this feature must remain removable when the service manager is unavailable. Failed required service removal must abort before destructive product cleanup or payload deletion. Pending launch clients receive a failure; already launched targets remain running.

## Verification and release claims

Portable deterministic tests cover CPU calculation, policy boundaries, sample freshness, FIFO, simultaneous enqueue, cancellation, queue bounds, grant expiry, lost acknowledgment and restart hold. Test argument preservation independently.

Windows tests exercise real service registration as LocalService, status, pipe ACL and server identity checks, bounded malformed/stalled clients, and user-context dispatch when an interactive test session is available. An isolated Inno fixture includes the production lifecycle module to verify install/maintenance/repair/disabled state/custom paths/both removals without changing TermService or user accounts.

Live acceptance on a Windows RDP host must compare uncoordinated and coordinated launches with Natro and each other claimed-compatible macro: hotkeys, image detection, gathering/movement, hive conversion, minimized RDP and reconnect with concurrent accounts. Report Windows CI and simulated checks separately from live RDP tests. Do not claim performance gains or live macro compatibility without measurements.

## Alternatives considered

A coordinator per session duplicates monitoring and cannot serialize host-wide admissions. A SYSTEM task adds unnecessary privilege. A shared game or macro engine requires changes outside this first feature. The chosen LocalService coordinator grants permits only; the existing user launches their own application.
