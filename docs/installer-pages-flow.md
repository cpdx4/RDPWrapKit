# RDPWrapKit Installer — User Flow & Install Modes

## Installer Page Flow (Mermaid Diagram)

Below is a detailed flowchart of the RDPWrapKit installer wizard pages and user navigation, covering all install modes and decision points.

```mermaid
flowchart TD
	Options[Setup Options Page]
	UserPage[Create Users Page]
	ExistingShortcuts[Select Existing Users Page]
	EditShortcuts[Edit Existing Shortcut Settings Page]
	ShortcutSettings[Shortcut Settings Page]
	EditSystem[Edit System-wide Settings Page]
	QuickFixes[Quick Fixes Page]
	ShowRDPInfo[Show RDP Info Page]
	RemoveUsers[Remove Users Page]
	RemoveUsersConfirm[Remove Users Confirm Page]
	Installing[Installing Page]
	Finish[Finish Page]

	%% INSTALL MODE — Path A: Install TermWrap only
	Options -->|"Install<br/>Install TermWrap ✓<br/>Create RDP shortcuts ✗"| Installing

	%% INSTALL MODE — Path B: Install + Create new users
	Options -->|"Install<br/>Create RDP shortcuts ✓<br/>Create new users"| UserPage
	UserPage --> ShortcutSettings

	%% INSTALL MODE — Path C: Install + Use existing users
	Options -->|"Install<br/>Create RDP shortcuts ✓<br/>Use existing users"| ExistingShortcuts
	ExistingShortcuts --> ShortcutSettings

	%% EDIT EXISTING SHORTCUTS MODE
	Options -->|"Edit existing<br/>shortcut settings"| EditShortcuts
	EditShortcuts --> ShortcutSettings

	%% EDIT SYSTEM-WIDE SETTINGS MODE
	Options -->|"Edit System-wide<br/>settings"| EditSystem

	%% QUICK FIXES MODE
	Options -->|"Quick Fixes"| QuickFixes
	QuickFixes --> Installing

	%% SHOW RDP INFO MODE
	Options -->|"Show RDP Info"| ShowRDPInfo
	ShowRDPInfo --> Finish
	ShowRDPInfo -.->|Back| Options

	%% REMOVE USERS MODE
	Options -->|"Remove user accounts"| RemoveUsers
	RemoveUsers --> RemoveUsersConfirm
	RemoveUsersConfirm --> Installing

	%% UNINSTALL MODE
	Options -->|"Uninstall (keeps users)"| Installing

	%% CONVERGENCE POINTS
	ShortcutSettings --> Installing
	EditSystem --> Installing
	QuickFixes --> Installing
	RemoveUsersConfirm --> Installing
	Installing --> Finish
```

### Page Descriptions

- **Install Options**: Grouped into three titled sections — **Setup** (the Install mode plus its Install TermWrap / Create RDP shortcuts sub-options), **Settings and troubleshooting** (Edit existing shortcut settings, Edit System-wide RDP settings, Show RDP Info, Quick Fixes) and **Cleanup** (Remove user accounts, Uninstall). The sections are visual grouping only: every radio remains parented to the page surface, so mutual exclusivity, tab order and all seven mode behaviours are unchanged.
- **Create Users Page**: Add new local users and set passwords for RDP access (shown only when Install + Create RDP shortcuts + Create new users is selected).
- **Select Existing Users Page**: Pre-populated list of local users with password fields; user selects which to generate shortcuts for (shown only when Install + Create RDP shortcuts + Use existing users is selected).
- **Edit Existing Shortcut Settings Page**: List of .rdp files on the Desktop; user selects one to modify or delete (shown only in Edit existing shortcut settings mode).
- **Shortcut Settings Page**: Configure RDP session options (resolution, full screen, audio, clipboard, etc.) for shortcuts being created or edited.
- **Edit System-wide Settings Page**: Change RDP port, enable/disable RDP, show users on login screen, prevent duplicate sessions, etc. (shown only in system settings mode).
- **Show RDP Info Page**: Read-only status page (System Status rows plus the RemoteFX / startup Group Policy settings). The **Windows Version** row reads `Windows 11 Pro 24H2 (10.0.26100.2314) [en-CA]`: the friendly product name (registry `ProductName` with the Windows 11 build fix applied, since that value still says "Windows 10" on Windows 11), the `DisplayVersion`, the build with UBR, and the OS **install/display language** in brackets — the tag a repair install needs, because `setup.exe` compares the ISO language against the installed system language, not against the user's regional format (the helper reports that separately as `UserLang`, and falls back to the raw language id such as `0x0409` when the id cannot be mapped to a BCP-47 name). Values are rendered bold so the page survives being screenshotted and re-compressed in a support thread.
- **Installing**: Shows progress indicators and step-by-step status of each operation.
- **Finish Page**: Summary of completed actions and links. A persistent **Show Install Log** link is available in the lower-left corner of the wizard footer on every page, so it never overlaps the Back / Next / Cancel buttons. When the run created at least one new Desktop shortcut (new users with shortcuts, or shortcuts created for existing users), the page also shows the reference screenshot `docs/installer-images/DesktopShortcut.png` so the user knows what to look for on the Desktop, and the word **shortcut** in the closing sentence is itself a clickable link that reveals the first created shortcut in Explorer with the file selected (the same `/select` reveal behaviour as **Show Install Log**).

---

## Install Mode Architecture

The installer has **seven top-level modes**, selected via radio buttons on the Options page. The Install mode is further controlled by two boolean flags and one integer enum:

| Mode Constant | Flags | Description | Pages Shown |
|---|---|---|---|
| **`installModeInstall`** | `DoInstallTermWrap=T, DoCreateRdpShortcuts=F` | **Path A**: Install TermWrap only | Options → Installing → Finish |
| | `DoCreateRdpShortcuts=T, CreateUserMode=createUserModeNew` | **Path B**: Create new users + shortcuts (TermWrap optional) | Options → UserPage → ShortcutSettings → Installing → Finish |
| | `DoCreateRdpShortcuts=T, CreateUserMode=createUserModeExisting` | **Path C**: Use existing users + shortcuts (TermWrap optional) | Options → ExistingUsers → ShortcutSettings → Installing → Finish |
| **`installModeEditShortcuts`** | — | Edit, modify, or remove existing .rdp shortcuts | Options → EditShortcuts → ShortcutSettings → Installing → Finish |
| **`installModeEditSystemwideSettings`** | — | Change RDP port, enable/disable RDP, login display, etc. | Options → EditSystemwideSettings → Installing → Finish |
| **`installModeShowRDPInfo`** | — | Display-only page with current RDP status and RemoteFX settings | Options → ShowRDPInfo → Finish |
| **`installModeQuickFixes`** | — | Targeted troubleshooting repairs (e.g. restart RDP, Low FPS and Lag) | Options → QuickFixes → Installing → Finish |
| **`installModeRemoveUsers`** | — | Deletes selected local user accounts (destructive) | Options → RemoveUsers → Confirm → Installing → Finish |
| **`installModeUninstall`** | — | Removes TermWrap components and shortcuts; user accounts are kept | Options → Installing → Finish |

### Key Variables

| Variable | Type | Values |
|---|---|---|
| `SelectedInstallMode` | `Integer` | `installModeInstall`, `installModeEditShortcuts`, `installModeEditSystemwideSettings`, `installModeUninstall` |
| `DoInstallTermWrap` | `Boolean` | `True` = install TermWrap binaries; `False` = skip |
| `DoCreateRdpShortcuts` | `Boolean` | `True` = create .rdp shortcut files; `False` = skip |
| `CreateUserMode` | `Integer` | `createUserModeNew` (0) = create new accounts; `createUserModeExisting` (1) = use existing accounts |

`CreateUserMode` is only meaningful when `DoCreateRdpShortcuts = True`.

---

## Options Page: Mode Selection Flow

1. **Options Page**: The first page. It shows the RDPWrapKit logo plus a single-line credit, then the user selects the desired mode via radio buttons laid out in three titled section cards (**Setup**, **Settings and troubleshooting**, **Cleanup**). The first radio is captioned **"Install RDPWrapKit on this PC"** and owns the Install sub-options.
   - If **"Install"** is selected, two sub-options become enabled:
     - `chkInstallTermWrap` (default: checked) — Install TermWrap binaries → sets `DoInstallTermWrap`
     - `chkCreateRdpShortcuts` — **"Create RDP shortcuts"** (default: checked) → sets `DoCreateRdpShortcuts`
     - Both sub-options stay visible but greyed out whenever the Install mode is not selected.
     - Once **"Create RDP shortcuts"** is checked, the user-source radios are enabled:
       - `rbCreateUsers` — **"Create new users"** (default) → sets `CreateUserMode = createUserModeNew`
       - `rbUseExistingUsers` — **"Use existing users"** → sets `CreateUserMode = createUserModeExisting`
       - Auto-detection: if a Desktop `.lnk` targets `rdp.exe`, "Use existing users" is pre-selected on first display and its sub-note appears under the radio row.
2. **Mode-Specific Pages**: Based on selections, relevant pages are shown or skipped.
3. **Installing Page**: All flows converge here to execute the selected operations.
4. **Finish Page**: Final summary. The **Show Install Log** link remains available from every wizard page (anchored in the lower-left corner of the wizard footer).

### Options Page Navigation Logic (Internal Decision Tree)

When the user clicks Next on the Options page, the installer evaluates selections in this order:

```
1. Is "Uninstall (keeps users)" selected?
   └─ YES: SelectedInstallMode = installModeUninstall

2. Is "Edit System-wide settings" selected?
   └─ YES: SelectedInstallMode = installModeEditSystemwideSettings
           DoEditSystemWideSettings = True

3. Is "Edit existing shortcut settings" selected?
   └─ YES: SelectedInstallMode = installModeEditShortcuts
           (loads .rdp file list from Desktop)

4. Otherwise "Install" is selected:
   └─ SelectedInstallMode = installModeInstall
      DoInstallTermWrap    = chkInstallTermWrap.Checked
      DoCreateRdpShortcuts = chkCreateRdpShortcuts.Checked
      If DoCreateRdpShortcuts:
        ├─ rbCreateUsers selected     → CreateUserMode = createUserModeNew
        └─ rbUseExistingUsers selected → CreateUserMode = createUserModeExisting
      Validation: At least one of DoInstallTermWrap or DoCreateRdpShortcuts must be True.
      Validation: When DoInstallTermWrap is True, the Remote Desktop service (TermService)
                  must be installed (IsTermServiceInstalled). Otherwise the install is
                  stopped with a critical message that tells the user to re-run Setup and
                  use Quick Fixes > "Restore deleted Remote Desktop Service" to reinstall
                  the missing RDP service.
```

**Note:** All Install sub-flows share `installModeInstall`. Behavior is driven entirely by `DoInstallTermWrap`, `DoCreateRdpShortcuts`, and `CreateUserMode`.

---

## Detailed Installation Flows by Mode

### Mode: Install (`installModeInstall`) — Three Sub-paths

**Purpose**: Installation of TermWrap and/or RDP shortcut management.

`DoInstallTermWrap` and `DoCreateRdpShortcuts` can be combined in any way (except both False, which is rejected with a validation error). This gives three meaningful sub-paths:

#### Path A: Install TermWrap ONLY

```
Options → Installing → Finish
```

**Options page selections**:
- `chkInstallTermWrap` ✓ checked
- `chkCreateRdpShortcuts` ✗ unchecked

**Installation Steps**:
1. Check MSTSC version
2. Install MSTSC (if needed)
3. Stop RDP service
4. Install VC++ Redistributable (if needed)
5. Install TermWrap components
6. Configure RDP service
7. Start RDP service
8. Pre-trust RDP certificate for current user
9. Verify RDP is listening

---

#### Path B: Install + Create RDP shortcuts + Create new users

```
Options → UserPage → ShortcutSettings → Installing → Finish
```

**Options page selections**:
- `chkCreateRdpShortcuts` ✓ checked
- `rbCreateUsers` selected

**User Actions**:
1. Add one or more new local user accounts with passwords
2. Configure RDP shortcut settings (resolution, display mode, audio, clipboard)

**Installation Steps** (when `DoInstallTermWrap = True`):
1. Check/Install MSTSC
2. Stop RDP service
3. Install VC++ Redistributable (if needed)
4. Install TermWrap components
5. Configure RDP service
6. Create each new user account with specified password
7. Generate RDP shortcuts with configured settings
8. Start RDP service
9. Pre-trust RDP certificate for current user
10. Verify RDP is listening

When `DoInstallTermWrap = False`, steps 1–5 and 8–10 are skipped; only user creation and shortcut generation occur.

---

#### Path C: Install + Create RDP shortcuts + Use existing users

```
Options → ExistingUsers → ShortcutSettings → Installing → Finish
```

**Options page selections**:
- `chkCreateRdpShortcuts` ✓ checked
- `rbUseExistingUsers` selected

**User Actions**:
1. Select existing local users (checkboxes, with password validation)
2. Configure RDP shortcut settings (resolution, display mode, audio, clipboard)

**Installation Steps** (when `DoInstallTermWrap = True`):
1. Check/Install MSTSC
2. Stop RDP service
3. Install VC++ Redistributable (if needed)
4. Install TermWrap components
5. Configure RDP service
6. Generate RDP shortcuts for selected existing users
7. Start RDP service
8. Pre-trust RDP certificate for current user
9. Verify RDP is listening

When `DoInstallTermWrap = False`, steps 1–5 and 7–9 are skipped; only shortcut generation and pre-trust occur. This is the lightweight path for adding shortcuts to an already-configured machine.

---

### Mode: Edit existing shortcut settings (`installModeEditShortcuts`)

**Purpose**: Modify settings of an existing .rdp shortcut file, or open it in the full Remote Desktop Connection editor.

```
Options → EditShortcuts → ShortcutSettings → Installing → Finish
```

**User Actions**:
1. Select an existing .rdp shortcut file from the list (paginated if many)
2. Modify RDP settings (resolution, full screen, audio, clipboard, etc.)
3. Optionally check "Show more options" to open the file in `mstsc /edit` for full editing

**Installation Steps**:
1. Write updated shortcut settings to the selected .rdp file
2. If "Show more options" was checked: open the .rdp file in `mstsc /edit` for further editing (user must click Save on the General tab)

---

### Mode: Edit System-wide settings (`installModeEditSystemwideSettings`)

**Purpose**: Modify system-level RDP configuration without affecting user accounts or shortcut files.

```
Options → EditSystemwideSettings → Installing → Finish
```

**User Actions**:
1. View current Windows version and RDP status
2. Enable/Disable RDP (if not a domain controller)
3. Set RDP port number (default: 3389)
4. Show users on login screen (yes/no)
5. Prevent duplicate RDP sessions per user (yes/no)
6. Optionally restart RDP service after applying changes

**Installation Steps**:
1. Apply registry changes for any modified settings (Enable RDP, Show Users, Prevent Duplicate, Port Number)
2. Restart RDP service (if user opted in)

---

### Mode: Uninstall (keeps users) (`installModeUninstall`)

**Purpose**: Remove TermWrap components and generated shortcuts. Local user accounts are preserved.

```
Options → Installing → Finish
```

**No further user interaction** after mode selection — all steps run automatically.

**Installation Steps**:
1. Stop RDP service
2. Remove TermWrap files and folder
3. Start RDP service

---

## Page Visibility Logic (`ShouldSkipPage`)

The installer dynamically shows or skips pages based on the selected mode and flags:

| Page | Shown When | Skipped When |
|---|---|---|
| `UserPage` | `installModeInstall` AND `DoCreateRdpShortcuts = True` AND `CreateUserMode = createUserModeNew` | Any other combination |
| `Page_CreateShortcutsForExistingUsers` | `installModeInstall` AND `DoCreateRdpShortcuts = True` AND `CreateUserMode = createUserModeExisting` | Any other combination |
| `Page_ShortcutSettings` | `installModeInstall` AND `DoCreateRdpShortcuts = True`, OR `installModeEditShortcuts` | All other modes |
| `EditShortcutPage` | `installModeEditShortcuts` only | All other modes |
| `EditSystemwideSettingsPage` | `installModeEditSystemwideSettings` only | All other modes |
| `Page_ShowRDPInfo` | `installModeShowRDPInfo` only | All other modes |
| `QuickFixesPage` | `installModeQuickFixes` only | All other modes |
| `QuickFixLowFPSPage` | `installModeQuickFixes` AND the "Low FPS and Lag" fix is selected | All other combinations |
| `Page_RemoveUsers` | `installModeRemoveUsers` only | All other modes |
| `RemoveUsersConfirmPage` | `installModeRemoveUsers` only | All other modes |
| `wpSelectDir` (Inno built-in) | Never | Always skipped |
| `wpReady` (Inno built-in) | Never | Always skipped |

### Page Visibility by Path

**Path A: Install (TermWrap only)**
- UserPage → Skipped
- ExistingUsers → Skipped
- ShortcutSettings → Skipped
- EditShortcuts → Skipped
- EditSystemwideSettings → Skipped
- RemoveUsers / RemoveUsersConfirm → Skipped
- Installing → Shown ✓

**Path B: Install + Create RDP shortcuts + Create new users**
- UserPage → Shown ✓
- ExistingUsers → Skipped
- ShortcutSettings → Shown ✓
- RemoveUsers / RemoveUsersConfirm → Skipped
- Installing → Shown ✓

**Path C: Install + Create RDP shortcuts + Use existing users**
- UserPage → Skipped
- ExistingUsers → Shown ✓ (pre-populated with local accounts)
- ShortcutSettings → Shown ✓
- RemoveUsers / RemoveUsersConfirm → Skipped
- Installing → Shown ✓

**Mode: Edit existing shortcut settings**
- EditShortcuts → Shown ✓
- ShortcutSettings → Shown ✓
- RemoveUsers / RemoveUsersConfirm → Skipped
- Installing → Shown ✓

**Mode: Edit System-wide settings**
- EditSystemwideSettings → Shown ✓
- RemoveUsers / RemoveUsersConfirm → Skipped
- Installing → Shown ✓

**Mode: Remove user accounts**
- RemoveUsers → Shown ✓
- RemoveUsersConfirm → Shown ✓
- All other option pages → Skipped
- Installing → Shown ✓

**Mode: Uninstall (keeps users)**
- RemoveUsers / RemoveUsersConfirm → Skipped
- Installing → Shown ✓

---

## Notes

- All flows end with the **Finish Page**.
- The installer uses progressive step indicators on the Installing page to show real-time operation progress.
- Directory selection (`wpSelectDir`) and Ready (`wpReady`) pages are always hidden.
- Page skipping is calculated dynamically via `ShouldSkipPage` based on the current variable state.
- The **Shortcut Settings page** is reused across multiple Install sub-paths and the Edit Shortcuts mode.
- **Uninstall keeps local user accounts** — only TermWrap components and generated shortcuts are removed.
- In Path B and Path C, `DoInstallTermWrap` can be `False` — the user can opt to create shortcuts without installing TermWrap (useful when TermWrap is already installed and only shortcuts need updating).
