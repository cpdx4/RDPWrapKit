<div align="center">

# RDPWrapKit

### Setting up local RDP is painful. I'm a dad who created this all-in-one installer that *even an 8-year-old can use.*

[![Download RDPWrapKit](https://img.shields.io/badge/Download-RDPWrapKit-blue?style=for-the-badge)](https://github.com/cpdx4/RDPWrapKit/releases/latest/download/RDPWrapKit-Setup.exe)

**Antivirus note:**<br>Small open source projects often trigger antivirus warnings due to low download counts. These typically resolve as adoption increases. You can verify safety via the [VirusTotal analysis](https://www.virustotal.com/gui/file/3047cbadfdf35da043125baed7a0700f02140e51115cc9c8a709bd0b04601ff5?nocache=1), review the [source code](https://github.com/cpdx4/RDPWrapKit/blob/main/RDPWrapKit.iss) directly, or report specific alerts as [issues](https://github.com/cpdx4/RDPWrapKit/issues).

</div>

---

## No more Guesswork

Everything bundled into one setup with no manual steps, no headaches.

| | |
|---|---|
| ✅ **Local RDP for everyone** — What used to take 60 minutes **now takes 60 seconds** | ✅ **Seamless Updates** — Stays up to date automatically, no file editing needed (even after Windows Updates) · [Powered by TermWrap](https://github.com/llccd/TermWrap) |
| ✅ **User Creation** — Optionally add user accounts during setup for instant RDP access | ✅ **Fewer Headaches** — Proactively identifies and auto-fixes common RDP misconfigurations |
| ✅ **Quick Desktop Access** — Creates ready-to-use RDP shortcuts on your desktop automatically | ✅ **Fully Transparent** — Open-source Inno Setup code is public. See exactly what it does |

---

## 60-second installation

| Step 1: Setup Options | Step 2: Create RDP User |
|---|---|
| <img src="docs/installer-images/Step1.png" alt="Setup Options" width="300" /> | <img src="docs/installer-images/Step2.png" alt="Create RDP User" width="300" /> |
| Choose the defaults (Install and Create RDP shortcuts) for new installs | Create a dedicated RDP user account during installation |

| Step 3: Shortcut Settings | Step 4: Installation Complete |
|---|---|
| <img src="docs/installer-images/Step3.png" alt="Shortcut Settings" width="300" /> | <img src="docs/installer-images/Step4.png" alt="Installation Complete" width="300" /> |
| Configure your RDP shortcut settings | Installation is complete. Restart if prompted |

| Step 5: Desktop Shortcuts |
|---|
| <img src="docs/installer-images/Step5.png" alt="Desktop Shortcuts" width="300" /> |
| Ready-to-use RDP shortcuts appear on your desktop after setup |

---

## Quick Start

Three simple steps to a working local RDP setup.

**01 — Download RDPWrapKit**

[⬇ Download RDPWrapKit-Setup.exe](https://github.com/cpdx4/RDPWrapKit/releases/latest/download/RDPWrapKit-Setup.exe)

> Your browser or antivirus might require an allow action. It is virus-free.

**02 — Run the Installer**

Run setup and choose **Typical Setup** for new installs.

> This installs TermWrap, creates users, and configures everything. Restart your PC if prompted.

**03 — Connect**

Open the new desktop RDP shortcut to begin using RDP.

> Re-run Setup if you need to make changes to your shortcuts.

---

## Support / Contact

> There is no implied warranty and unexpected results might occur.

Have a question, found a bug, or want to request an enhancement? Open an [issue](https://github.com/cpdx4/RDPWrapKit/issues) on this repository.

---

## Credits

- RDPWrapKit builds on the fantastic work of [TermWrap](https://github.com/llccd/TermWrap), which was inspired by [RDPWrapper](https://github.com/stascorp/rdpwrap/releases)
- Bee Swarm Simulator communities: [BSGH](https://discord.gg/bsgh) and [BSS Grinders](https://discord.gg/K5U3RdGXh6)

---

## Build from Source

> Advanced — not required for most people.

**01 — Install Inno Setup and download the source**

Install [Inno Setup](https://github.com/jrsoftware/issrc/releases) and download the [Source Code](https://github.com/cpdx4/RDPWrapKit/archive/refs/heads/main.zip).

**02 — Open and Compile**

Open `RDPWrapKit.iss` in the Inno Setup Compiler, then press `F9` or use the Compile button.

> The generated installer will appear in the `output/` folder.

---

## Testing switches

The installer accepts one testing parameter:

```
RDPWrapKit-Setup.exe /SimulateHomeEdition=Yes
```

It makes a Pro/Enterprise machine take the **Windows Home** paths, which is the only way to
exercise the Home RDP authorisation without a Home VM: the edition answers "Home", and the
built-in `Remote Desktop Users` group (`S-1-5-32-555`) is treated as absent, so the installer
creates its own `RDPWrapKit RDP Users` group, grants the Remote Desktop logon right to that
group's own SID, and adds the group to the RDP-Tcp listener's security descriptor so the
listener itself admits it (TermService is restarted for that). `=1` and `=true` are accepted too.

What it does **not** do: nothing on the machine is faked. The real edition, the real built-in
group and the real policy are untouched — the installer merely stops using the built-in group
for the accounts it authorises, and the Home-only system files (the UmWrap/EndpWrap redirection
DLLs) stay tied to the real edition so a Pro machine never receives them. Every log line
affected is prefixed `SIMULATION:`.
