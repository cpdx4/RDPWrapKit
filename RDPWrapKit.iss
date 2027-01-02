; =========================================================================
; RDPWrapKit - Local RDP Management Suite
; =========================================================================
; 
; PURPOSE:
;   This Inno Setup installer provides a comprehensive solution for setting
;   up TermWrap on Windows systems, enabling multiple concurrent
;   Remote Desktop sessions on non-Server editions of Windows.

;
; KEY FEATURES:
;   - Automatic installation of TermWrap (llccd)
;   - VC++ Redistributable dependency management
;   - User account creation with automatic RDP shortcuts
;   - Security hardening (secure credential handling)
;   - Create Shortcuts flow for existing users and shortcuts
;   - Complete uninstallation support with registry cleanup
;
; SECURITY CONSIDERATIONS:
;   - All PowerShell commands run with ExecutionPolicy Bypass for reliability
;   - Passwords are encrypted using SecureString before writing to temp files
;   - Temporary files containing sensitive data are deleted after use
;   - Every other temporary file has its text imported into the main install log
;     by ImportAndDeleteTempFile before it is deleted, so diagnostics survive the
;     removal of Setup's {tmp} folder (pw_* and enc_* files are exempt)
;   - Admin privileges required for system modifications
;
; ARCHITECTURE:
;   - Uses centralized constants for executables, paths, and URLs
;   - Helper functions for PowerShell/CMD execution reduce code duplication
;   - Progressive UI with step-by-step feedback during installation
;   - Lazy loading of user lists to avoid blocking wizard initialization
; =========================================================================

#define APP_VERSION_STRING "0.6.7"
#define APP_VERSION_FILEINFO "0.6.7.0"

; Preprocessor captures source TermWrap.dll metadata at compile time for runtime comparison.
#define SourceTermWrapVersion GetVersionNumbersString("third_party\termwrap_release\TermWrap.dll")
#define SourceTermWrapSize FileSize("third_party\termwrap_release\TermWrap.dll")

; RdpWrapKitHelper.exe is compiled ahead-of-time from scripts\RdpWrapKitHelper.cs.
; Run build.bat before compiling this installer (it invokes csc.exe directly).
; This keeps the 19KB binary out of git while enabling a clean build.
;
; The helper does four jobs (sign / verify / list-users / protect), so it is
; named for its role rather than for one verb. The executable name is defined
; exactly once here and consumed by [Files], by the HELPER_EXE [Code] constant
; and by every runtime path - renaming it again is a one-line change.
#ifndef HELPER_EXE
  #define HELPER_EXE "RdpWrapKitHelper.exe"
#endif

[Setup]
AppName=RDPWrapKit
AppVersion={#APP_VERSION_STRING}
VersionInfoVersion={#APP_VERSION_FILEINFO}
AppPublisher=cpdx4
AppPublisherURL=https://cpdx4.github.io/RDPWrapKit/
AppSupportURL=https://github.com/cpdx4/RDPWrapKit/issues
AppUpdatesURL=https://github.com/cpdx4/RDPWrapKit/releases
AppCopyright=Copyright (C) 2024-2026 RDPWrapKit Project
DefaultDirName={commonpf64}\RDPWrapKit
OutputBaseFilename=RDPWrapKit-Setup
Compression=lzma
SolidCompression=yes
PrivilegesRequired=admin
ArchitecturesInstallIn64BitMode=x64compatible
CloseApplications=yes
RestartApplications=yes
CloseApplicationsFilter=*.exe,*.chm
WizardStyle=modern dark
SetupIconFile="assets\RDPWrapKitIcon.ico"
WizardBackImageFile="assets\RDPWrapInstallerBG.bmp"
WizardBackColor=#0b1018

[Files]
; Icon file always extracted to temp for welcome page display.
; TermWrap files only copied when DoInstallTermWrap = True (checked via ShouldInstallFiles).
; The two Windows Home extras are EXCLUDED here and installed by their own entries below, so
; a Pro/Enterprise/Server install never carries files it has no use for.
Source: "third_party\termwrap_release\*"; DestDir: "{app}"; Excludes: "UmWrap.dll,EndpWrap*.dll"; Flags: ignoreversion recursesubdirs; Check: ShouldInstallFiles
; Windows Home only (ShouldInstallHomeExtras = DoInstallTermWrap and IsHomeEdition):
;   UmWrap.dll   - becomes UmRdpService's ServiceDll (camera and USB redirection)
;   EndpWrap.dll - replaces the audio enumerator DLL (audio recording redirection)
; Both are staged in {app} next to TermWrap.dll. The System32 copies and every registry
; hook they need are applied by ApplyHomeEditionExtras, which records each change
; (and what the machine had before it) in {app}\system-changes.ini; the uninstall
; puts them back with RestoreRecordedChanges.
Source: "third_party\termwrap_release\UmWrap.dll"; DestDir: "{app}"; Flags: ignoreversion; Check: ShouldInstallHomeExtras
Source: "third_party\termwrap_release\EndpWrap.dll"; DestDir: "{app}"; Flags: ignoreversion; Check: ShouldInstallHomeExtras
Source: "output\{#HELPER_EXE}"; DestDir: "{tmp}"; Flags: ignoreversion dontcopy
Source: "assets\RDPWrapKitIcon.bmp"; DestDir: "{tmp}"; Flags: ignoreversion dontcopy
Source: "assets\rdp_edit_save.bmp"; DestDir: "{tmp}"; Flags: ignoreversion skipifsourcedoesntexist dontcopy
Source: "assets\RDPWrapInstallerBG.bmp"; DestDir: "{tmp}"; Flags: ignoreversion dontcopy
; Desktop-shortcut screenshot shown on Finish pages that report a newly created shortcut.
; Loaded through TBitmapImage.PngImage, which requires Inno Setup 6.5.2 or later.
Source: "docs\installer-images\DesktopShortcut.png"; DestDir: "{tmp}"; Flags: ignoreversion skipifsourcedoesntexist dontcopy
Source: "assets\restore_term_service.reg"; DestDir: "{tmp}"; Flags: ignoreversion skipifsourcedoesntexist dontcopy



[Registry]
; Intentionally EMPTY. fDenyTSConnections (Enable Remote Desktop) used to be set here
; with "uninsdeletevalue", which DELETED the value on uninstall instead of putting back
; what the machine had - and it fired in every mode except Edit Shortcuts, so the Show
; RDP Info and Quick Fixes modes silently enabled Remote Desktop too.
; It is now written by the Install TermWrap flow only, through RegApplyAndRecordDWord, so
; the value is recorded in {app}\system-changes.ini first and the uninstall puts the
; original back (see "Registry.TerminalServer.fDenyTSConnections" in the ssPostInstall
; branch of CurStepChanged).

[Run]
; Run section is now handled in Code section for proper sequencing

[UninstallRun]
; Registry cleanup handled via uninsdeletevalue flags and Code section.

[Code]
{ Pascal Script: installer UI, validation, and install flow. }

// Forward declarations
procedure CheckAndInstallMSTSC; forward;
procedure OnCreateRdpShortcutsClick(Sender: TObject); forward;
procedure OnPrevUsersPageClick(Sender: TObject); forward;
procedure OnNextUsersPageClick(Sender: TObject); forward;
procedure UpdateUsersPageDisplay; forward;
procedure OnPrevShortcutPageClick(Sender: TObject); forward;
procedure OnNextShortcutPageClick(Sender: TObject); forward;
procedure OnShortcutCheckBoxClick(Sender: TObject); forward;
procedure BuildEditShortcutAdvancedControls; forward;
procedure BuildCreateShortcutAdvancedControls; forward;
procedure BuildRemoveUsersControls; forward;
procedure UpdateRemoveUsersPageDisplay; forward;
procedure OnRemoveUsersPrevPageClick(Sender: TObject); forward;
procedure OnRemoveUsersNextPageClick(Sender: TObject); forward;
procedure UnSignRdpFile(const RdpPath: string); forward;
procedure UpdateShortcutPageDisplay; forward;
function IsValidPassword(const Password: string): String; forward;
procedure OpenTermWrap(Sender: TObject); forward;
function GrantRdpLogonRight(const UserName: string): Boolean; forward;
function EnsureRdpAuthorisationGroup: Boolean; forward;
function GrantRdpRightToSid(const Target, TargetDesc: string; const IsGroup: Boolean): Boolean; forward;
function HelperResolveSid(const Name: string; var SidOut, TypeOut, AccountOut: string;
  var ExistsOut: Boolean): Boolean; forward;
function RdpRightHeldBySid(const SidText: string; var HoldersText: string): Boolean; forward;
function PipeFieldValue(const Line, Key: string): string; forward;
procedure LogRdpAuthorisationSnapshot; forward;
procedure RemoveRdpAuthorisationGroup; forward;
procedure AuthoriseExistingAccount(const UserName: string); forward;
procedure EnsureInteractiveLogonGroup(const UserName: string); forward;
function GrantRdpListenerAccess(const GroupSid, GroupName: string): Boolean; forward;
function FindOutputLine(const Text, Prefix: string): string; forward;
function RunHelperCapture(const Params, Tag: string; var ExitCodeOut: Integer): string; forward;
procedure RecordRdpAuthGroupChange; forward;
function ValidateLocalCredential(const UserName, Password: string): Boolean; forward;
procedure OpenBSGH(Sender: TObject); forward;
procedure OpenBSSGrinders(Sender: TObject); forward;
procedure OnInstallModeChange(Sender: TObject); forward;
procedure OnFullScreenClick(Sender: TObject); forward;
procedure OnUseAllMonitorsClick(Sender: TObject); forward;
procedure OnResolutionChange(Sender: TObject); forward;
procedure OnPerformanceHeaderClick(Sender: TObject); forward;
procedure OnBasicHeaderClick(Sender: TObject); forward;
function IsTermWrapInstalled(): Boolean; forward;
function GetInstalledTermWrapVersion(): string; forward;
function GetInstalledTermWrapSize(): string; forward;
function BoolToStr(Value: Boolean): string; forward;
procedure EnsureUmRdpServiceAutomatic; forward;
function GetTermServiceStatus: string; forward;
function IsTermServiceInstalled: Boolean; forward;
procedure InitInstallerLog; forward;
procedure WriteInstallerLog(const Msg: string); forward;
procedure LogSectionHeader(const Title: string); forward;
procedure LogKeyValue(const KeyName, KeyValue: string); forward;
function GetLocalizedGroupName(const Sid, Fallback: string): string; forward;
procedure LogAccountEnvironment; forward;
procedure ResetAccountStageTrace; forward;
procedure DumpTextFileToLog(const HeaderText, FilePath: string); forward;
// Import a temporary file's text into the main log and then delete the file.
procedure ImportAndDeleteTempFile(const FilePath, Context: string); forward;
// Account-operation stage trace (defined with the account helpers below).
function AccountStageTracePath: string; forward;
function BuildPSStageInit(const StagePath: string): string; forward;
procedure DumpAccountStageTrace(const Context: string); forward;

// Logger architecture forward declarations
function GetThreadIdHex: string; forward;
function GetProcessIdHex: string; forward;
function LoggerRedact(const S: string): string; forward;
procedure LoggerWrite(const Level, Msg: string); forward;
function PSHost: string; forward;
procedure RegisterLoggerSecret(const Secret: string); forward;
procedure ClearLoggerSecrets; forward;
function ScrubRegisteredSecrets(const S: string): string; forward;
function GenerateRandomPassword: string; forward;
function LogCapabilityProbe: Boolean; forward;
function ValidateGroupMembershipADSI(const GroupName, UserName: string): Boolean; forward;
function UserExistsLocal(const UserName: string): Boolean; forward;
procedure DisableLocalUserAccount(const UserName: string); forward;
procedure LogInfo(const Msg: string); forward;
procedure LogDebug(const Msg: string); forward;
procedure LogWarn(const Msg: string); forward;
procedure LogError(const Msg: string); forward;
procedure LogEntry(const FuncName: string); forward;
procedure LogExit(const FuncName: string); forward;
procedure LoggerStartOp; forward;
function LoggerEndOp: Cardinal; forward;
procedure LogFileOp(const Operation, FilePath: string; const Success: Boolean; const Extra: string); forward;
procedure LogRegOp(const Operation, RegKey, RegValue: string; const Success: Boolean); forward;
procedure LogServiceOp(const Operation, ServiceName: string; const ResultCode: Integer); forward;
procedure LogSim(const ScenarioText: string); forward;
// Security-sensitive action audit trail (parseable, see implementation).
procedure LogAudit(const Category, Action, Target, AuditResult, Why: string); forward;
// Defined after the SCM helpers but needed by the polling loops inside them.
procedure SleepWithUI(Milliseconds: Integer); forward;
// The changes-file writers live below the certificate work that calls them.
procedure AddChangeComment(SL: TStringList; const Text: string); forward;
function StripBom(const S: string): string; forward;
function ChangeYesNo(const Value: Boolean): string; forward;
// CopyFlatDir is called by PreserveChangesFile, which is defined before it.
function CopyFlatDir(const SrcDir, DestDir: string): Boolean; forward;
// The recorded-write helpers are used by helpers defined above them.
function RegApplyAndRecordDWord(const Section: string; CommentLines: TStringList;
  const Root: Integer; const RootName, Key, ValueName: string;
  const NewValue: Cardinal; const Why: string): Boolean; forward;
function RegApplyAndRecordString(const Section: string; CommentLines: TStringList;
  const Root: Integer; const RootName, Key, ValueName, NewValue, Why: string): Boolean; forward;
procedure RecordCertificateChange(const Section: string; CommentLines: TStringList;
  const Subject, Thumbprint, CreatedByInstaller, AddedToTrustedRoot,
  TrustedBefore, TrustedAfter: string); forward;

// Debug-enriched command execution forward declarations
function RunCmdCapture(const CmdLine, OutTag: string): Integer; forward;
function RunNetHiddenCapture(const Params, OutTag: string): Integer; forward;
// Watchdog-based cmd wrapper. Forward declared because a few early helpers (such
// as ValidateGroupMembership) run "net localgroup" before the watchdog block is
// defined, and those calls must be bounded too.
function RunCmdCaptureText(const CmdLine, OutTag: string; TimeoutMs: Integer; var ExitCodeOut: Integer): string; forward;

var
  Page_InstallOptions: TWizardPage;
  UserPage: TInputQueryWizardPage;
  // AdvancedPage removed - single create-shortcuts page retained
  EditSystemwideSettingsPage: TWizardPage;  // Main Edit System-wide settings page
  QuickFixesPage: TWizardPage;              // Quick Fixes page
  Page_CreateShortcutsForExistingUsers: TWizardPage;  // Create RDP desktop shortcuts
  LocalUsersList: TStringList;        // login usernames
  LocalUserDisplayList: TStringList;  // display labels (email if online account, else same as username)
  // Transient centred "please wait" text shown on a wizard page while a blocking
  // account scan (GetLocalUsers) runs; freed as soon as the scan returns.
  PageWaitLabel: TLabel;
  CreateShortcutsControlsBuilt: Boolean;
  UserCheckBoxes: array of TCheckBox;
  UserPasswordEdits: array of TEdit;
  UserPasswordStatus: array of TLabel;
  // Pagination for existing user list display
  CurrentUserPage: Integer;
  Tool1PrevButton: TButton;
  Tool1NextButton: TButton;
  Tool1PageLabel: TLabel;
  UsersPerPage: Integer;
  ShortcutsList: TStringList;
  InstallLogPath: string;
  AddMoreRadio: TRadioButton;
  DoneRadio: TRadioButton;
  // "Make this account an Administrator" - deliberately UNCHECKED by default.
  // Administrators membership is not needed to connect: the account is
  // authorised by SeRemoteInteractiveLogonRight, granted to the RDP
  // authorisation group (see EnsureRdpAuthorisationGroup). This box only exists
  // for the users who really do want the account to control the whole PC.
  AdminCheckBox: TCheckBox;
  // New welcome/options controls
  rbInstall: TRadioButton;
  rbEditSystemwideSettings: TRadioButton;
  rbShowRDPInfo: TRadioButton;
  rbQuickFixes: TRadioButton;
  rbRemoveUsers: TRadioButton;
  rbUninstall: TRadioButton;
  Page_RemoveUsers: TWizardPage;
  // Remove Users page controls
  RemoveUsersUserCheckBoxes: array of TCheckBox;
  RemoveUsersUserDisplayNames: array of TLabel;
  RemoveUsersDelRegCheckBoxes: array of TCheckBox;
  RemoveUsersDelRegLabels: array of TLabel;
  RemoveUsersConfirmPage: TWizardPage;  // Confirmation page shown before deletion
  // Remove Users pagination
  RemoveUsersCurrentPage: Integer;
  RemoveUsersPerPage: Integer;
  RemoveUsersPrevButton: TButton;
  RemoveUsersNextButton: TButton;
  RemoveUsersPageLabel: TLabel;
  Page_ShowRDPInfo: TWizardPage;
  // Show RDP Info page controls
  cmbGPCompression: TComboBox;
  cmbGPImageQuality: TComboBox;
  StepShowRDPInfo: TLabel;
  chkInstallTermWrap: TCheckBox;
  chkCreateRdpShortcuts: TCheckBox;
  rbCreateUsers: TRadioButton;
  rbUseExistingUsers: TRadioButton;
  chkInstallTermWrapHint: TLabel;
  rbUseExistingUsersHint: TLabel;
  InstallOptionsAutoUserSourceApplied: Boolean;
  rbEditShortcutSettings: TRadioButton;
  CreateRdpShortcutsGroup: TPanel;
  // Setup Options page section cards. These are visual grouping backdrops only:
  // the radios stay parented to the page surface so radio exclusivity and the
  // created-order tab sequence are both preserved.
  cardSetup: TPanel;
  cardManage: TPanel;
  cardCleanup: TPanel;
  lblSetupHeader: TLabel;
  lblManageHeader: TLabel;
  lblCleanupHeader: TLabel;
  EditShortcutPage: TWizardPage;
  Page_ShortcutSettings: TWizardPage;
  Page_EditShortcutAdvanced: TWizardPage;
  DesktopRdpFiles: TStringList;
  ShortcutCheckBoxes: array of TCheckBox;
  CurrentShortcutPage: Integer;
  ShortcutsPerPage: Integer;
  ShortcutPrevButton: TButton;
  ShortcutNextButton: TButton;
  ShortcutPageLabel: TLabel;
  ShortcutHeaderLabel: TLabel;
  ShortcutEmptyLabel: TLabel;
  EditShortcutControlsBuilt: Boolean;
  EditShortcutAdvancedControlsBuilt: Boolean;
  CreateShortcutAdvancedControlsBuilt: Boolean;
  RemoveUsersControlsBuilt: Boolean;
  ShowPerformanceSettings: Boolean;
  ShowBasicSettings: Boolean;
  Page_CreateShortcutAdvanced: TWizardPage;
  CreateShortcutAdvancedLabel: TLabel;
  CreateShortcutAdvancedImage: TBitmapImage;
  SelectedShortcutIndex: Integer;
  SelectedShortcutPath: string;
  SelectedShortcutPaths: TStringList;
  FinishedExampleImage: TBitmapImage;
  FinishedShortcutImage: TBitmapImage;
  // Finish-page closing sentence whose "shortcut" word is a clickable link. The
  // summary label is plain text, so the sentence is three labels: lead-in text,
  // the link itself, and the tail (see BuildFinishShortcutLinkSentence).
  FinishedShortcutLead: TLabel;
  FinishedShortcutLink: TLabel;
  FinishedShortcutTail: TLabel;
  EditShortcutAdvancedImage: TBitmapImage;
  EditShortcutAdvancedLabel: TLabel;
  AdvancedEditShortcutPath: string;  // Set during ssPostInstall to trigger unsign→mstsc→resign for new-shortcut advanced editing
  
  // Flags derived from welcome/options controls
  DoInstallTermWrap: Boolean;
  RdpWrapperAutoupdatePresent: Boolean;  // "RDP Wrapper Autoupdate" scheduled task detected at options-page time
  DoCreateRdpShortcuts: Boolean;
  CreateUserMode: Integer;       // createUserModeNew or createUserModeExisting (only used when DoCreateRdpShortcuts = True)
  DoEditSystemWideSettings: Boolean;
  OrigEnableRDP: Boolean;
  OrigShowUsers: Boolean;
  OrigPreventDuplicate: Boolean;
  OrigDisableUdpTransport: Boolean;
  OrigRdpPort: Cardinal;
  OptionsLabel: TLabel;
  Tool1UsersHeaderLabel: TLabel;  // "Users found" header
  Tool1PasswordHeaderLabel: TLabel;  // "Password" header
  Tool1PasswordResetLink: TLabel;  // Password reset link at bottom
  // Controls for Quick Fixes page
  lblQFHeader: TLabel;
  rbQFRestartRDP: TRadioButton;
  rbQFAccountNeverExpires: TRadioButton;
  rbQFRestoreTermService: TRadioButton;
  rbQFLowFPS: TRadioButton;

  // Controls for the "Remove user accounts" page
  lblRemoveUsersHeader: TLabel;
  lblColUser: TLabel;
  lblColDelReg: TLabel;
  lblConfirmList: TLabel;
  // RemoveUsersPageScrollbar: TScrollBox;  // Placeholder for potential scrollbar control

  // Controls for the "Low FPS and Lag Troubleshooting" quick fix page
  QuickFixLowFPSPage: TWizardPage;
  LowFPSNameLabels: array of TLabel;
  LowFPSCurrentLabels: array of TLabel;
  LowFPSRecommendedLabels: array of TLabel;

  // Controls for Edit System-wide Settings page
  lblSysHeader: TLabel;
  lblWinVer: TLabel;
  lblWinVerName: TLabel;
  lblRDPService: TLabel;
  lblRDPServiceName: TLabel;
  lblWinRDPVer: TLabel;
  lblWinRDPVerName: TLabel;
  lblWrapperVer: TLabel;
  lblWrapperVerName: TLabel;
  lblListenerName: TLabel;
  lblListener: TLabel;
  lblServiceMissingHint: TLabel;  // red guidance shown when TermService is not installed
  lblTermWrapMissingHint: TLabel; // red guidance shown when TermWrap is not installed/active

  lblGenHeader: TLabel;
  chkEnableRDP: TCheckBox;
  chkShowUsers: TCheckBox;
  chkPreventDuplicate: TCheckBox;
  chkDisableUdpTransport: TCheckBox;
  lblRdpPort: TLabel;
  edtRdpPort: TEdit;
  lblPortDefault: TLabel;

  lblActionsHeader: TLabel;
  chkRestartRDP: TCheckBox;
  // Progress UI on Installing page
  StepsHeaderLabel: TLabel;
  StepDisableRdpWrapperTask: TLabel;
  StepStopSvc: TLabel;
  StepEnsureVC: TLabel;
  StepInstallTermWrap: TLabel;
  StepConfigureService: TLabel;
  StepCreateUsers: TLabel;
  StepCreateShortcuts: TLabel;
  StepPreTrust: TLabel;
  StepStartSvc: TLabel;
  StepCheckRDP: TLabel;
  StepCheckMSTSC: TLabel;
  StepInstallMSTSC: TLabel;
  StepRemoveFolder: TLabel;
  StepUninstallTermWrap: TLabel;
  StepEnableRDP: TLabel;
  StepShowUsers: TLabel;
  StepPreventDuplicate: TLabel;
  StepSetRdpPort: TLabel;
  StepRestartRDP: TLabel;
  StepQuickFixes: TLabel;
  StepAccountNeverExpires: TLabel;
  StepRemoveUsers: TLabel;
  // Show RDP Info "Windows Version" text, e.g.
  // 'Windows 11 Pro 24H2 (10.0.26100.2314) [en-CA]'. Resolved once per session:
  // the answer cannot change while Setup runs, and the page is re-entered on
  // every Back/Next, so the helper must not be respawned per visit.
  CachedWindowsVersionText: string;
  CachedWindowsVersionResolved: Boolean;
  SelectedInstallMode: Integer;  // installModeInstall, installModeEditShortcuts, installModeEditSystemwideSettings, installModeUninstall, installModeRemoveUsers
  RemoveUsersUsersList: TStringList;        // login usernames for remove-users page
  RemoveUsersUsersDisplay: TStringList;      // display labels (email if online account, else same as username)
  RemoveUsersCurrentUserName: string;        // the account the installer is running under
  RemoveUsersSelectedForDeletion: TStringList; // usernames checked for deletion
  RemoveUsersFailedDeletes: TStringList;       // "username|error" entries that failed to delete
  RemoveUsersFailureShown: Boolean;            // ensures the failure popup shows only once
  DebugMode: Boolean;    // Set to True to force VC++ download even if installed
  DoShowMstscEdit: Boolean;  // True = open mstsc /edit after writing settings (EditShortcuts path)
  // True when the Shortcut Settings page deferred the actual .rdp writes to the
  // Installing page instead of blocking the [Next] click (see ApplyEditShortcutSettings).
  EditShortcutApplyPending: Boolean;
  // Simulation marker flags (log once per run)
  SimLogNoMstscShown: Boolean;
  SimLogNoVCRedistShown: Boolean;
  SimLogNetPsShown: Boolean;
  LastLoggedPageId: Integer;
  LastLoggedPageTick: Cardinal;
  LastSuppressedPageLogs: Integer;
  PendingDebugCleanupFiles: TStringList;
  UsersList: TStringList;
  CreatedUsersList: TStringList;  // Store usernames to display on finish page
  // Full Desktop paths of the .rdp shortcuts this run actually created, in
  // creation order. The Finish page links the word "shortcut" to the FIRST one.
  CreatedShortcutPaths: TStringList;
  CurrentUserIndex: Integer;
  // Layout helpers for step labels
  StepLeftPos: Integer;
  StepTopBase: Integer;
  StepWidthVal: Integer;
  StepNextTop: Integer;
  // Localized group names (resolved at runtime)
  GroupAdministratorsName: string;
  GroupRDPUsersName: string;
  // Rich text control on finished page to show long completion messages
  FinishedText: TLabel;
  // Link to open the install log from any wizard page
  ViewLogLink: TLabel;
  // Administrator advisory page (shown when the LAUNCHING user is not an admin)
  Page_AdminWarning: TWizardPage;
  AdminWarningCloseButton: TButton;
  AdminWarningContinueButton: TButton;
  AdminWarningActive: Boolean;
  LauncherAdminChecked: Boolean;
  LauncherIsAdmin: Boolean;
  // Flag set when Smart App Control (VerifiedAndReputablePolicyState) is detected as On
  SmartAppControlIsOn: Boolean;
  // Shortcut settings controls on Create RDP User Account page
  lblShortcutSection: TLabel;
  lblScreenSize: TLabel;
  cboResolution: TComboBox;
  chkFullScreen: TCheckBox;
  chkUseAllMonitors: TCheckBox;
  chkCopyPaste: TCheckBox;
  chkSound: TCheckBox;
  lblMultiShortcutEditingNote: TLabel;
  chkShowMoreShortcutOptions: TCheckBox;
  lblCustomWidth: TLabel;
  edtCustomWidth: TEdit;
  lblCustomHeight: TLabel;
  edtCustomHeight: TEdit;
  // Experience / performance checkboxes on Shortcut Settings page
  chkExpWallpaper: TCheckBox;
  chkExpFontSmooth: TCheckBox;
  chkExpComposition: TCheckBox;
  chkExpDragContents: TCheckBox;
  chkExpMenuAnim: TCheckBox;
  chkExpVisualStyles: TCheckBox;
  PerformancePanel: TPanel;
  lblPerformanceHeader: TLabel;
  lblBasicHeader: TLabel;
  BasicPanel: TPanel;
  // New shortcut name customization
  lblShortcutName: TLabel;
  edtShortcutName: TEdit;
  lblShortcutExtension: TLabel;
  lblInstructional: TLabel;
  // Keyboard hook settings
  lblKeyboardHook: TLabel;
  cboKeyboardHook: TComboBox;
  
  // Transparent overlay for status text (replaces WizardForm.StatusLabel which can't be made transparent)
  StatusOverlay: TLabel;
  
  // Determinate progress bar tracking
  StepsTotal: Integer;
  StepsDone: Integer;
  
  // Logger state globals for performance profiling and metadata
  LoggerProcId: DWORD;
  LoggerThreadId: DWORD;
  LoggerOpStartTick: Cardinal;
  LoggerOpActive: Boolean;

  // -------------------------------------------------------------------------
  // INSTALLER LOG SECRET SCRUBBING
  // -------------------------------------------------------------------------
  // Live secrets registered here are stripped from EVERY log line by
  // LoggerWrite, so a password can never reach the install log even when a
  // child process echoes it back to us in an error message or stack trace.
  LoggerSecretList: TStringList;

  // -------------------------------------------------------------------------
  // RUNTIME CAPABILITY PROBE
  // -------------------------------------------------------------------------
  // Results of the one-shot environment probe that runs during InitializeWizard.
  // They decide which account-management strategy is safe to use on this host.
  CapabilityProbeDone: Boolean;
  // Set once an ADSI account/group script has been killed by the watchdog. Field
  // log 20261225-184105 shows every ADSI *write* script blocking for the full
  // 90s timeout while read-only ADSI probes finished in seconds, so the remaining
  // account steps then go straight to net.exe instead of each burning another
  // PS_TIMEOUT_SCRIPT. Read-only checks keep using ADSI.
  AdsiHangDetected: Boolean;
  // Set by RunPSFileTimed so a caller can tell "the script failed" apart from
  // "the script was killed at the timeout" without changing the signature.
  LastPSTimedOut: Boolean;
  PowerShellHostPath: string;        // Absolute path of the Windows PowerShell host in use
  LocalAccountsModuleAvailable: Boolean; // True when Get-LocalUser / New-LocalUser exist
  NetExeAvailable: Boolean;
  AdsiAvailable: Boolean;
  RDPGroupPresent: Boolean;          // True when a usable "Remote Desktop Users" group exists
  RDPGroupPresenceKnown: Boolean;    // False when group presence could not be determined
  // True when the group exists but NOT under the well-known SID S-1-5-32-555,
  // i.e. it was created by name on an edition without the built-in group and
  // therefore owns a machine-local SID (S-1-5-21-...). Such a group is
  // invisible to SID-only lookups and must be addressed by name
  // (field log 20261216-175950).
  RDPGroupNameOnly: Boolean;
  RDPGroupNameOnlySid: string;       // The machine-local SID of that name-only group
  // ---------------------------------------------------------------------------
  // RDP AUTHORISATION GROUP (see GROUP_RDP_AUTH)
  // ---------------------------------------------------------------------------
  // The group that carries SeRemoteInteractiveLogonRight on this machine. On an
  // edition with the built-in "Remote Desktop Users" group that group is used and
  // nothing changes; on Windows Home the installer creates GROUP_RDP_AUTH and
  // grants the right to the SID that group actually owns. Membership is what
  // authorises a remote logon, so an account no longer needs Administrators.
  RdpAuthGroupName: string;         // resolved name of the carrier group
  RdpAuthGroupSid: string;          // its real SID (S-1-5-32-555 or S-1-5-21-...)
  RdpAuthGroupIsBuiltIn: Boolean;   // True when it is the built-in alias group
  RdpAuthGroupCreatedByUs: Boolean; // True when THIS installer created the group
  RdpAuthGroupResolved: Boolean;    // True once EnsureRdpAuthorisationGroup ran
  GroupUsersName: string;          // localized BUILTIN\Users name (interactive logon)
  // The RDP-Tcp listener security descriptor work (Home path only): whether this
  // run added an ACE for the authorisation group and whether it also had to
  // create the descriptor's Security value (which the uninstall then deletes).
  RdpListenerAceAdded: Boolean;
  RdpListenerValueCreated: Boolean;
  // ---------------------------------------------------------------------------
  // WINDOWS EDITION CLASSIFICATION (Home vs Pro and above)
  // ---------------------------------------------------------------------------
  // Resolved once per run from EditionID and cached here, so every Home-only step
  // asks the same question and the log explains it only once. Home is the edition
  // that ships without the remote redirection components - and without the Remote
  // Desktop Users group and the Remote Desktop firewall rule - which is exactly
  // what the Home extras below add back.
  WindowsEditionID: string;        // raw EditionID, e.g. 'Core' or 'Professional'
  WindowsEditionIsHome: Boolean;   // True on the Home family (EditionID 'Core*'), or simulated
  WindowsEditionIsRealHome: Boolean; // The REAL answer, ignoring /SimulateHomeEdition
  WindowsEditionResolved: Boolean; // False until the first IsHomeEdition call
  // /SimulateHomeEdition=Yes - TESTING SWITCH. Makes this run take every Home
  // path on a Pro/Enterprise machine, including "the built-in Remote Desktop
  // Users group does not exist", so the RDPWrapKit RDP Users authorisation path
  // can be exercised without a Home VM. It only changes this installer's own
  // decisions; nothing on the machine is faked or hidden.
  SimulateHomeEdition: Boolean;
  SimulateHomeEditionResolved: Boolean;
  // True once UmWrap.dll has been written as UmRdpService's ServiceDll. UmRdpService
  // is stopped together with TermService at the start of an install, so it has to be
  // started again afterwards or the freshly written UmWrap hook is never loaded.
  UmWrapHooked: Boolean;
  // Outcome of the startup GitHub release check. That check runs before the logger
  // is initialized, which is why its cost was invisible in field logs; the result is
  // buffered here and written once the log file exists.
  UpdateCheckStatus: string;

  // -------------------------------------------------------------------------
  // RDP FILE SIGNING WATCHDOG STATE
  // -------------------------------------------------------------------------
  // Ensuring the signing certificate is comparatively expensive and only has to
  // happen once per installation. The result is cached so the certificate work
  // (and the cryptographic service pre-flight) never runs again for every RDP
  // shortcut that is created for every user.
  CryptServicesChecked: Boolean;      // cryptographic service pre-flight already done
  SigningCertThumbprint: string;      // thumbprint of the trusted RDP signing certificate

  // -------------------------------------------------------------------------
  // USER CREATION OUTCOME TRACKING
  // -------------------------------------------------------------------------
  // Only accounts that were verified as created AND RDP-ready are reported as
  // success on the finish page; anything else is reported as a failure with a
  // reason so the wizard can never claim success for a half-finished account.
  UserCreateFailures: TStringList;   // 'username|reason' entries
  UserCreateFailureShown: Boolean;   // ensures the failure popup shows only once
  BusyDepth: Integer;                // Reentrancy guard: non-zero when a background/install action is active
  // Reentrancy guard for CurPageChanged. The child-process watchdogs pump the
  // window message queue (WaitWithUI -> PumpMessages), so a queued Back/Next click
  // is dispatched while a page is still being populated. Without this flag that
  // click re-enters CurPageChanged and starts a second populate pass - which is
  // how two child queries ended up sharing one temp output file and aborted
  // Setup with "Cannot open file ...psout.txt ... used by another process".
  PagePopulateActive: Boolean;
  // Deferred focus request. CurPageChanged freezes the Back/Next buttons while a
  // page is being populated, so any ActiveControl assignment made from inside
  // PopulateCurrentPage must be postponed until the buttons are enabled again -
  // focusing a disabled control aborts Setup with
  // "Runtime error: Cannot focus a disabled or invisible window".
  FocusNextButtonAfterPopulate: Boolean;
  // Monotonic counter used by NextTempToken to build unique per-call temp file
  // names. Temp names used to be constants ({tmp}\psout.txt, {tmp}\psall.txt,
  // {tmp}\cmd_<tag>.log), so any overlap made two helpers fight over one file.
  TempFileSeq: Integer;
  // True while StopTermService has set the TermService start type to Disabled
  // for the duration of Setup (the pre-0.6.5 "disable + stop" behaviour). The
  // service stays Disabled until StartTermServiceEx restores Automatic, or
  // DeinitializeSetup does it when Setup ends before that point, so a
  // cancelled/failed install can never leave RDP permanently off.
  TermServiceStartTypeDisabled: Boolean;
  // True when StopTermService ended with TermService STILL RUNNING (all five
  // stop attempts failed). The field log 20261120-134424 shows why this flag
  // matters: the ServiceDll was rewritten while the OLD wrapper DLL stayed
  // loaded in svchost, StartTermServiceEx then saw "already running" and
  // skipped the restart, so the freshly configured TermWrap was never
  // activated and the machine kept running stale code. StartTermServiceEx
  // also forces a real stop/start cycle whenever TermService is running at
  // start time, whether or not this flag was set (see 20261213-232658).
  TermServiceStopIncomplete: Boolean;

const
  // -------------------------------------------------------------------------
  // SYSTEM CONSTANTS
  // -------------------------------------------------------------------------
  // Windows API return codes and limits
  NERR_Success = 0;              // Windows NetAPI success code
  MAX_SHORTCUTS = 10;            // Safety limit for RDP shortcut creation
  
  // -------------------------------------------------------------------------
  // USER INTERFACE TEXT
  // -------------------------------------------------------------------------
  // Step text constants for progress checklist - displayed during installation
  TXT_DisableRdpWrapperTask = 'Disable RDP Wrapper autoupdate task';
  TXT_StopSvc = 'Stop Remote Desktop Services';
  TXT_StartSvc = 'Start Remote Desktop Services';
  TXT_RestartSvc = 'Restart Remote Desktop Services';
  TXT_EnsureVC = 'Install VC++ Redistributable (2015-2022)';
  TXT_InstallTermWrap = 'Install TermWrap';
  TXT_ConfigureService = 'Install and configure TermWrap';
  TXT_CreateUsers = 'Create user accounts';
  TXT_CreateShortcuts = 'Create RDP shortcuts for selected users';
  TXT_PreTrust = 'Pre-trust RDP certificate for current user';
  TXT_CheckRDP = 'Verify RDP service is listening';
  TXT_CheckMSTSC = 'Check for Remote Desktop Connection';
  TXT_InstallMSTSC = 'Install Remote Desktop Connection (if missing)';
  TXT_RemoveFolder = 'Remove TermWrap folder';
  TXT_UninstallTermWrap = 'Uninstall TermWrap';
  TXT_ShowRDPInfo = 'Apply RDP settings';
  TXT_RemoveUsers = 'Remove user accounts';

  // -------------------------------------------------------------------------
  // LOW FPS AND LAG TROUBLESHOOTING QUICK FIX
  // -------------------------------------------------------------------------
  // Number of policy values reviewed/applied by the Low FPS quick fix page.
  LOWFPS_COUNT = 4;
  
  // -------------------------------------------------------------------------
  // REGISTRY PATHS
  // -------------------------------------------------------------------------
  // Windows Registry keys for Terminal Services and RDP configuration
  // IMPORTANT: These paths are system-critical and must remain accurate
  REG_TERMSERVICE_PARAMS = 'SYSTEM\CurrentControlSet\Services\TermService\Parameters';
  REG_TERMSERVICE = 'SYSTEM\CurrentControlSet\Services\TermService';
  REG_TERMINAL_SERVER = 'SYSTEM\CurrentControlSet\Control\Terminal Server';
  REG_UMRDPSERVICE = 'SYSTEM\CurrentControlSet\Services\UmRdpService';
  REG_UMRDPSERVICE_PARAMS = 'SYSTEM\CurrentControlSet\Services\UmRdpService\Parameters';
  REG_VCREDIST = 'SOFTWARE\Microsoft\VisualStudio\14.0\VC\Runtimes\x64';
  REG_SHOW_USERS = 'SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System';
  REG_RDP_TCP = 'SYSTEM\CurrentControlSet\Control\Terminal Server\WinStations\RDP-Tcp';
  REG_TS_POLICIES = 'SOFTWARE\Policies\Microsoft\Windows NT\Terminal Services';
  // ---------------------------------------------------------------------------
  // RAW REGISTRY ACCESS (only for the changes file - see RegQueryValueTypeName)
  // ---------------------------------------------------------------------------
  // Inno's Reg* helpers cannot report the TYPE of a value, and a revert has to put
  // back the type as well as the data (Windows itself stores the TermService
  // ServiceDll as REG_EXPAND_SZ). These are the Win32 HKEY values, access masks and
  // REG_* type numbers used by the four advapi32 declarations below.
  HKCR_HKEY = $80000000;
  HKCU_HKEY = $80000001;
  HKLM_HKEY = $80000002;
  HKU_HKEY  = $80000003;
  KEY_READ_ACCESS  = $00020019;
  KEY_WRITE_ACCESS = $00020006;
  REG_VALUE_TYPE_SZ        = 1;
  REG_VALUE_TYPE_EXPAND_SZ = 2;
  REG_VALUE_TYPE_DWORD     = 4;
  // ---------------------------------------------------------------------------
  // WINDOWS HOME EXTRAS (UmWrap / EndpWrap)
  // ---------------------------------------------------------------------------
  // The registry form of the three group policy settings UmWrap's USB redirection
  // needs. Names and value sets were read out of the ADMX templates (TerminalServer
  // and DeviceInstallation), so they are exactly what gpedit itself would write:
  //   AllowRemoteRPC            <- System\Device Installation\Allow remote access to
  //                                the Plug and Play interface          (Enabled = 1)
  //   fDisablePNPRedir          <- ...\Device and Resource Redirection\Do not allow
  //                                supported Plug and Play device redirection
  //                                                                     (Disabled = 0)
  //   fUsbRedirectionEnableMode <- ...\RemoteFX USB Device Redirection\Allow RDP
  //                                redirection of other supported RemoteFX USB
  //                                devices from this computer  (1 = administrators
  //                                only, 2 = administrators and users)
  // They live under SOFTWARE\Policies, so they are machine-wide: the value each one
  // held before is read, written to the changes file and put back by the uninstall.
  REG_TS_CLIENT_POLICY = 'SOFTWARE\Policies\Microsoft\Windows NT\Terminal Services\Client';
  REG_DEVICE_INSTALL_POLICY = 'SOFTWARE\Policies\Microsoft\Windows\DeviceInstall\Settings';
  // Value of fUsbRedirectionEnableMode the installer writes: administrators AND users.
  USB_REDIRECTION_MODE_ADMINS_AND_USERS = 2;
  // ---------------------------------------------------------------------------
  // THE CHANGES FILE ({app}\system-changes.ini)
  // ---------------------------------------------------------------------------
  // Every change the installer makes is written to this plain-text file, with the
  // value the machine had before and the value it was given, so a person can read
  // it and put the machine back by hand - and the uninstaller restores from it
  // instead of re-deriving fixed "stock" values. Nothing is parked in the registry:
  // apart from the hooks themselves, the machine's registry stays as it was.
  // It lives in the install folder, so it goes away with the folder. The field
  // names are spelled once, here, so the writer and the reader cannot drift apart.
  FILE_SYSTEM_CHANGES = 'system-changes.ini';
  CHANGES_BACKUP_DIR = 'backup';   // holds the bytes of replaced system files
  CHG_ROOT = 'Root';
  CHG_KEY = 'Key';
  CHG_VALUE = 'Value';
  CHG_TYPE = 'Type';
  CHG_PATH = 'Path';
  CHG_ORIGINAL = 'Original';
  CHG_ORIGINAL_BACKUP = 'OriginalBackup';
  CHG_NEW = 'New';
  CHG_NEW_SIZE = 'NewSize';
  // What the file says when there was nothing there before the install.
  CHG_ABSENT = '<absent>';
  // What the file says when a file was already on the machine: its bytes were saved
  // to the backup folder and OriginalBackup names them.
  CHG_PRESENT = 'present';
  // The registry value types a section can carry. REG_EXPAND_SZ matters: Windows
  // itself stores the TermService ServiceDll as REG_EXPAND_SZ holding
  // '%SystemRoot%\System32\termsrv.dll', so a revert has to put back the type as
  // well as the text instead of silently turning it into a plain REG_SZ.
  CHG_TYPE_SZ = 'REG_SZ';
  CHG_TYPE_EXPAND_SZ = 'REG_EXPAND_SZ';
  CHG_TYPE_DWORD = 'REG_DWORD';
  // The one place the file spells a boolean in words instead of as the value that
  // was written (the certificate section - see CHG_CREATED_BY_INSTALLER).
  CHG_YES = 'yes';
  CHG_NO = 'no';
  // [Certificate.Signing] fields: the only change in the file that is neither a
  // registry value nor a file - a certificate in two stores plus the policy value
  // that names its thumbprint.
  CHG_SUBJECT = 'Subject';
  CHG_THUMBPRINT = 'Thumbprint';
  CHG_CREATED_BY_INSTALLER = 'CreatedByInstaller';
  // [Users.RdpAuthorisationGroup]: the local group this installer created on an
  // edition that has no built-in "Remote Desktop Users" group (see GROUP_RDP_AUTH).
  // Recorded so the uninstall can take the logon right off its SID and delete the
  // group - and so a later run can tell an installer-created group apart from one
  // that was already there, which must never be deleted.
  CHG_SECTION_RDP_AUTH_GROUP = 'Users.RdpAuthorisationGroup';
  CHG_RDPAUTH_GROUP = 'GroupName';
  CHG_RDPAUTH_SID = 'GroupSid';
  CHG_RDPAUTH_CREATED = 'CreatedByInstaller';
  CHG_ADDED_TO_TRUSTED_ROOT = 'AddedToTrustedRoot';
  CHG_TRUSTED_BEFORE = 'TrustedCertThumbprintsBefore';
  CHG_TRUSTED_AFTER = 'TrustedCertThumbprintsAfter';
  // The certificate the installer creates and trusts. The subject says out loud what
  // the trust is for, so anybody who finds it in certmgr.msc knows what it is.
  CERT_SIGNING_SUBJECT = 'CN=RDPWrapKit: Only trust if connecting to 127.0.0.2';
  // The one [Certificate.*] section there is today.
  CERT_SECTION_SIGNING = 'Certificate.Signing';
  // The policy value that names trusted RDP publishers (REG_SZ, comma separated).
  REG_TS_TRUSTED_CERT = 'TrustedCertThumbprints';
  // A restore that could not put everything back copies the changes file and its
  // backup folder here (under {commonappdata}) BEFORE the install folder is removed,
  // so the "the file is kept so the rest can be restored by hand" promise survives
  // the folder delete.
  CHANGES_KEEP_BASE = 'RDPWrapKit\unrestored';
  // MoveFileExW flag: delete the file at the next boot. A DLL that a running process
  // has loaded cannot be deleted now, but its delete can be scheduled.
  MOVEFILE_DELAY_UNTIL_REBOOT = 4;
  // "Limit number of connections" (MaxInstanceCount). 1 = only one simultaneous
  // RDP connection machine-wide; 0xFFFFFFFF is the documented unlimited default on
  // the listener key and 999999 is the de-facto unlimited value the community
  // writes. It can live in either of the two keys above: REG_TS_POLICIES (GPO) or
  // REG_RDP_TCP (tsconfig.msc -> RDP-Tcp -> Network Adapter -> Maximum
  // connections), so both are normalised by EnsureUnlimitedMaxInstanceCount.
  RDP_MAX_CONNECTIONS_UNLIMITED = 999999;
  // Loopback alias used by TermWrap for local RDP sessions
  RDP_LOOPBACK_IP = '127.0.0.2';
  // What the RDP client's LocalDevices value holds once the user has ticked
  // "Don't ask me again" for that address (device/resource trust flag).
  LOCALDEVICES_TRUST_VALUE = 76;
  // Default RDP window resolution written into generated .rdp shortcut files
  DEFAULT_RDP_WIDTH  = 1366;
  DEFAULT_RDP_HEIGHT = 768;
  // User groups
  GROUP_ADMINISTRATORS = 'Administrators';
  GROUP_RDP_USERS = 'Remote Desktop Users';
  // Product-owned RDP authorisation group, used ONLY on an edition that has no
  // built-in "Remote Desktop Users" group (every Windows Home build). The name
  // is deliberately product-owned and ASCII: the built-in name must stay free so
  // an in-place upgrade to Pro can create the real built-in group without a name
  // collision, and an ASCII name needs no per-locale lookup.
  // What authorises the logon is SeRemoteInteractiveLogonRight granted to THIS
  // group's own SID - a group created by name receives a machine-local SID
  // (S-1-5-21-...), never the built-in alias S-1-5-32-555.
  GROUP_RDP_AUTH = 'RDPWrapKit RDP Users';
  GROUP_RDP_AUTH_COMMENT = 'RDPWrapKit: may connect through Remote Desktop';
  // BUILTIN\Users, by name (the SID is SID_USERS): the group every normal
  // Windows account belongs to and the one that carries SeInteractiveLogonRight.
  GROUP_USERS = 'Users';
  // NOTE: The net.exe fallback deliberately has NO hard-coded throwaway password.
  // A random per-run password is generated instead, so an interrupted or failed
  // run can never leave behind an account that has a publicly known password.
  // Well-known local group SIDs used for language-independent group resolution
  SID_ADMINISTRATORS = 'S-1-5-32-544';
  SID_RDP_USERS = 'S-1-5-32-555';
  // BUILTIN\Users. Membership matters for RDP: a NEW remote session is an
  // interactive logon, so it also needs SeInteractiveLogonRight ("Allow log on
  // locally"), which is held by Administrators and Users - NOT by Remote Desktop
  // Users and NOT by the installer's own authorisation group. An account created
  // through the WinNT/ADSI provider belongs to no group at all, so without this
  // membership a non-administrator is refused with "The connection was denied
  // because the user account is not authorized for remote login" even though
  // SeRemoteInteractiveLogonRight is granted (field log 20270101-192552).
  SID_USERS = 'S-1-5-32-545';
  // [Users.RdpAuthorisationGroup] extra fields: the ACE added to the RDP-Tcp
  // listener descriptor on the Home path, and whether the installer also created
  // that descriptor's Security value (so deleting it restores the default).
  CHG_RDPAUTH_LISTENER_ACE = 'ListenerAceAdded';
  CHG_RDPAUTH_LISTENER_VALUE = 'ListenerSecurityValueCreated';
  
  // -------------------------------------------------------------------------
  // TIMING CONSTANTS
  // -------------------------------------------------------------------------
  // Sleep durations in milliseconds - optimized for fastest reliable installation
  // These values balance responsiveness with system stabilization needs
  SLEEP_SHORT = 100;
  SLEEP_MEDIUM = 250;
  SLEEP_LONG = 500;
  SLEEP_EXTRALONG = 2000;
  // -------------------------------------------------------------------------
  // TIMEOUTS
  // -------------------------------------------------------------------------
  // HARD wall-clock limits. Child processes are launched with ewNoWait and are
  // force-killed when these limits are exceeded (see WaitForChildCompletion), so a
  // wedged PowerShell/cmd child can never freeze the wizard forever - which is
  // exactly what happened in RDPWrapKit_install_20261031-180239.log, where the
  // installer stopped inside ExecPSCaptureAll during EnsureRDPSigningCert and
  // never progressed again.
  PS_TIMEOUT_QUERY = 60000;      // GetPSOutput - short read-only PowerShell queries
  PS_TIMEOUT_SCRIPT = 90000;     // generated .ps1 helpers (account/group work)
  PS_TIMEOUT_ACCOUNT = 150000;   // account/group mutations: locale-dependent ADSI
                                 // lookups on a slow/degraded host can take far
                                 // longer than the read-only probes (field log
                                 // 20261225-184105: every write script hit 90s)
  PS_TIMEOUT_CAPTURE = 120000;   // ExecPSCaptureAll / certificate setup scripts
  PS_TIMEOUT_SIGN = 45000;       // cmd.exe + RdpWrapKitHelper.exe single-file signing
  PS_TIMEOUT_NET = 30000;        // net.exe / sc.exe / reg.exe one-shot helpers
  PS_START_TIMEOUT = 30000;      // give up when a PowerShell child never reports its PID
  PS_POLL_INTERVAL = 100;        // watchdog poll while waiting for completion
  PS_ALIVE_INTERVAL = 1000;      // fallback "is the child still alive?" interval
  PS_HEARTBEAT_INTERVAL = 10000; // log a heartbeat while a child is still running
  PS_KILL_GRACE = 5000;          // wait for a killed process tree to disappear
  PER_USER_TIMEOUT = 120000;     // 2 minutes per user (best-effort warning)
  USERS_OVERALL_TIMEOUT = 600000; // 10 minutes overall for user operations

  // Win32 constants for UI message pumping and wait synchronization
  PM_REMOVE = $0001;
  QS_ALLINPUT = $04FF;
  WM_QUIT = $0012;
  PROCESS_QUERY_LIMITED_INFORMATION = $1000;
  STILL_ACTIVE = 259;
  
  // -------------------------------------------------------------------------
  // FILES, URLS, AND NETWORK PORTS
  // -------------------------------------------------------------------------
  // Application components and external resources
  FILE_TERMWRAP = 'TermWrap.dll';
  FILE_ZYDIS = 'Zydis.dll';
  // Windows Home extras - see ApplyHomeEditionExtras.
  FILE_UMWRAP = 'UmWrap.dll';
  FILE_ENDPWRAP = 'EndpWrap.dll';
  URL_VCREDIST_X64 = 'https://aka.ms/vs/17/release/vc_redist.x64.exe';
  RDP_LISTEN_PORT = 3389;
  URL_RDP_INSTALLER = 'https://go.microsoft.com/fwlink/?linkid=2247659';
  
  // -------------------------------------------------------------------------
  // REUSABLE EXECUTABLES AND COMMAND PATTERNS
  // -------------------------------------------------------------------------
  // Centralized constants for system executables to ensure consistency
  // and enable easy updates if paths change
  EXE_CMD = 'cmd.exe';
  // The installer's own sidecar (scripts\RdpWrapKitHelper.cs): RDP file
  // signing, publisher verification, local account enumeration and DPAPI
  // secret protection. Extracted to {tmp} by InitializeWizard. Every call
  // site builds its path from this constant - never hardcode the name again.
  HELPER_EXE = '{#HELPER_EXE}';
  // NOTE: the PowerShell host path is resolved at runtime by PSHost() so that a
  // shadowing powershell.exe earlier in the search order can never be used.
  PS_ARGS_BASE = '-NoProfile -ExecutionPolicy Bypass';
  PS_ARGS_HIDDEN = PS_ARGS_BASE + ' -NonInteractive -WindowStyle Hidden';
  
  // -------------------------------------------------------------------------
  // TEMPORARY FILE PATHS
  // -------------------------------------------------------------------------
  // Pre-expanded temp paths for frequently-used temporary files
  // Using constants avoids repeated ExpandConstant() calls
  FILE_ICON_BMP = 'RDPWrapKitIcon.bmp';
  FILE_RDPEDITSAVE_BMP = 'rdp_edit_save.bmp';
  FILE_DESKTOPSHORTCUT_PNG = 'DesktopShortcut.png';
  TEMP_LOCAL_USERS = '{tmp}\\local_users.txt';
  TEMP_ICON_BMP = '{tmp}\\' + FILE_ICON_BMP;
  TEMP_RDPEDITSAVE_BMP = '{tmp}\\' + FILE_RDPEDITSAVE_BMP;
  TEMP_DESKTOPSHORTCUT_PNG = '{tmp}\\' + FILE_DESKTOPSHORTCUT_PNG;
  // Path to installer log file (auto-created in %TEMP%)
  INSTALL_LOG_PATH = '{tmp}\\RDPWrapKit_install.log';
  
  // -------------------------------------------------------------------------
  // EXTERNAL PROJECT URLS
  // -------------------------------------------------------------------------
  // Centralized URLs for attribution and user navigation
  // Update these if upstream projects change their repository locations
  URL_TERMWRAP = 'https://github.com/llccd/TermWrap';
  URL_BSGH_COMMUNITY = 'https://discord.gg/bsgh';
  URL_BSS_GRINDERS = 'https://discord.gg/K5U3RdGXh6';
  URL_PROJECT_HOME = 'https://rdpwrapkit.cpdx4.space';
  URL_BUG_REPORT = 'https://github.com/cpdx4/RDPWrapKit/issues';

  // -------------------------------------------------------------------------
  // INSTALL MODE CONSTANTS
  // -------------------------------------------------------------------------
  // Four top-level modes. The Install mode uses boolean flags (DoInstallTermWrap,
  // DoCreateRdpShortcuts) and CreateUserMode to describe what happens within it.
  installModeInstall = 0;                        // Install: TermWrap + optional shortcuts
  installModeEditShortcuts = 1;                  // Edit existing shortcut settings
  installModeEditSystemwideSettings = 2;         // Edit system-wide RDP settings
  installModeUninstall = 3;                      // Uninstall everything
  installModeShowRDPInfo = 4;               // Show RDP Info + configure RemoteFX/startup settings
  installModeQuickFixes = 5;                     // Quick Fixes page
  installModeRemoveUsers = 6;                     // Remove user accounts

  // CREATE USER MODE CONSTANTS (only relevant when DoCreateRdpShortcuts = True)
  createUserModeNew = 0;                         // Create new local user accounts
  createUserModeExisting = 1;                    // Use existing local user accounts

  // -------------------------------------------------------------------------
  // TEST SCENARIO TOGGLES (set 1 to enable, 0 to disable)
  // -------------------------------------------------------------------------
  // Use only one scenario at a time for predictable behavior.
  SIM_SCENARIO_NO_MSTSC =0;
  SIM_SCENARIO_NO_VCREDIST = 0;
  SIM_SCENARIO_NET_FAIL_POWERSHELL = 0;
  // Forces a fake "user could not be set up" failure so the Finish-page error
  // dialog (with its Install Log / Bug report links) can be tested without
  // creating or breaking any real account. Set 1 to enable, 0 to disable.
  SIM_SCENARIO_USER_CREATE_FAIL = 0;

  // Suppress duplicate CurPageChanged log blocks if the same page is raised
  // again within this short interval (UI refresh/re-entry noise).
  PAGE_LOG_DEDUPE_MS = 600;

  // Debug controls
  PRESERVE_USER_CREATE_DEBUG_LOGS = 0;
  CLEANUP_DEBUG_FILES_ON_FINISH = 0;

  // Bounds for ImportAndDeleteTempFile: how much of one temporary file is copied
  // into the main log before the file is deleted. Keeps a runaway capture from
  // flooding the log (and the wizard's Show Install Log view).
  TEMP_IMPORT_MAX_LINES = 500;
  TEMP_IMPORT_MAX_LINE_LEN = 1000;

  // Password pipeline diagnostics (temporary deep debugging)
  PASSWORD_PIPELINE_DIAG = 0;
  BUILD_FINGERPRINT = '2026-12-14-11-25-36';

// External Windows API declarations

function NetUserGetInfo(ServerName: String; UserName: String; Level: Cardinal; var BufPtr: Cardinal): Cardinal;
  external 'NetUserGetInfo@netapi32.dll stdcall';

function NetApiBufferFree(Buf: Cardinal): Cardinal;
  external 'NetApiBufferFree@netapi32.dll stdcall';

function NetUserEnum(ServerName: String; Level: Cardinal; Filter: Cardinal; var BufPtr: Cardinal; PrefMaxLen: Cardinal; var EntriesRead: Cardinal; var TotalEntries: Cardinal; var ResumeHandle: Cardinal): Cardinal;
  external 'NetUserEnum@netapi32.dll stdcall';

function LogonUser(lpUsername: string; lpDomain: string; lpPassword: string; dwLogonType, dwLogonProvider: Cardinal; var phToken: Cardinal): Boolean;
  external 'LogonUserW@advapi32.dll stdcall';

function CloseHandle(hObject: Cardinal): Boolean;
  external 'CloseHandle@kernel32.dll stdcall';

// Delayed delete, used when a Home-extras DLL is still loaded by a running process.
// lpNewFileName is declared Cardinal and always passed as 0: Pascal Script cannot
// pass NULL for a String parameter (it passes a pointer to an empty string - see the
// OpenSCManagerW note below), and NULL is what MOVEFILE_DELAY_UNTIL_REBOOT means.
function MoveFileExW(lpExistingFileName: String; lpNewFileName: Cardinal; dwFlags: Cardinal): Boolean;
  external 'MoveFileExW@kernel32.dll stdcall';

function GetTickCount: Cardinal;
  external 'GetTickCount@kernel32.dll stdcall';

function GetCurrentProcessId: DWORD;
  external 'GetCurrentProcessId@kernel32.dll stdcall';

function GetCurrentThreadId: DWORD;
  external 'GetCurrentThreadId@kernel32.dll stdcall';

// Windows SYSTEMTIME structure and GetSystemTime API for timestamps
type
  SYSTEMTIME = record
    wYear: Word;
    wMonth: Word;
    wDayOfWeek: Word;
    wDay: Word;
    wHour: Word;
    wMinute: Word;
    wSecond: Word;
    wMilliseconds: Word;
  end;

function GetSystemTime(var lpSystemTime: SYSTEMTIME): Boolean;
  external 'GetSystemTime@kernel32.dll stdcall';

function GetSysColor(nIndex: DWORD): DWORD;
  external 'GetSysColor@user32.dll stdcall';

function MessageBox(hWnd: Integer; lpText, lpCaption: String; uType: Cardinal): Integer;
  external 'MessageBoxW@user32.dll stdcall';

// Windows message buffer for PeekMessage / TranslateMessage / DispatchMessage.
//
// TWO HARD-WON RULES, do not "simplify" them:
//  1. Setup.exe is a 32-BIT process even on x64 Windows, so MSG must use 32-bit
//     fields at the x86 offsets (hwnd 0, message 4, wParam 8, lParam 12, time 16,
//     pt 20, lPrivate 28 = 28 bytes). An "Int64 x 6" buffer looks tempting for
//     64-bit MSG but mis-parses the queue on the 32-bit host: message lands in the
//     upper half of the first field, so every message reads back as 0.
//  2. The record parameters must be declared 'var' (by reference). Declaring them
//     'const'/'by value' hands USER32 the first 4 bytes of the record - i.e. the
//     window handle itself, truncated - instead of a pointer to the MSG. USER32
//     then dereferences the handle as a MSG* and dies with
//     "Access violation ... Read of address 0008087C" (handle value + 4) inside
//     DispatchMessageW. That was the startup crash on the Setup Options page.
type
  TMsgBuf = record
    hwnd: Cardinal;        // offset 0  - window that received the message
    message: Cardinal;     // offset 4  - message id (compare with WM_QUIT)
    wParam: Cardinal;      // offset 8
    lParam: Cardinal;      // offset 12
    time: Cardinal;        // offset 16
    PtX: Integer;          // offset 20 - POINT.x
    PtY: Integer;          // offset 24 - POINT.y
    lPrivate: Cardinal;    // offset 28
  end;

function PeekMessage(var lpMsg: TMsgBuf; hWnd: Cardinal; wMsgFilterMin, wMsgFilterMax, wRemoveMsg: Cardinal): Boolean;
  external 'PeekMessageW@user32.dll stdcall';

function TranslateMessage(var lpMsg: TMsgBuf): Boolean;
  external 'TranslateMessage@user32.dll stdcall';

function DispatchMessage(var lpMsg: TMsgBuf): Cardinal;
  external 'DispatchMessageW@user32.dll stdcall';

function MsgWaitForMultipleObjects(nCount: Cardinal; var pHandles: Cardinal; bWaitAll: Boolean; dwMilliseconds, dwWakeMask: Cardinal): Cardinal;
  external 'MsgWaitForMultipleObjects@user32.dll stdcall';

function OpenProcess(dwDesiredAccess: DWORD; bInheritHandle: Boolean; dwProcessId: DWORD): Cardinal;
  external 'OpenProcess@kernel32.dll stdcall';

function GetExitCodeProcess(hProcess: Cardinal; var lpExitCode: DWORD): Boolean;
  external 'GetExitCodeProcess@kernel32.dll stdcall';

// ---------------------------------------------------------------------------
// IN-PROCESS SERVICE STATE (no child process)
// ---------------------------------------------------------------------------
// Anything that runs inside a [Next]/[Back] handler must not spawn a process:
// a spawned query cost up to 3.4s in the field log of 04:00:01-04:00:05, during
// which the wizard button looked frozen. QueryServiceStatus answers the same
// question in microseconds.
const
  SC_MANAGER_CONNECT  = $0001;
  SERVICE_QUERY_STATUS = $0004;
  // Access rights, start types and control codes used by the SCM-native
  // helpers below. Kept beside the existing query right so every service
  // constant lives in one block.
  SERVICE_QUERY_CONFIG        = $0001;
  SERVICE_CHANGE_CONFIG       = $0002;
  SERVICE_START               = $0010;
  SERVICE_STOP                = $0020;
  SERVICE_NO_CHANGE           = $FFFFFFFF;
  SERVICE_AUTO_START          = $00000002;
  SERVICE_DISABLED            = $00000004;
  SERVICE_CONTROL_STOP        = $00000001;
  SVC_STATE_STOPPED      = 1;
  // Process access / Toolhelp flags used by the PID-scoped termination helpers.
  PROCESS_TERMINATE    = $0001;
  TH32CS_SNAPPROCESS   = $00000002;
  // sizeof(PROCESSENTRY32W): 9 DWORD-sized fields plus szExeFile[MAX_PATH] of
  // WCHAR (36 + 520). Spelled out because SizeOf() yields a signed value that
  // cannot be assigned to the Cardinal dwSize field directly.
  PROCESSENTRY32_SIZE  = 556;
  SVC_STATE_START_PENDING = 2;
  SVC_STATE_STOP_PENDING  = 3;
  SVC_STATE_RUNNING       = 4;
  SVC_STATE_CONT_PENDING  = 5;
  SVC_STATE_PAUSE_PENDING = 6;
  SVC_STATE_PAUSED        = 7;

type
  TServiceStatus = record
    dwServiceType: Cardinal;
    dwCurrentState: Cardinal;
    dwControlsAccepted: Cardinal;
    dwWin32ExitCode: Cardinal;
    dwServiceSpecificExitCode: Cardinal;
    dwCheckPoint: Cardinal;
    dwWaitHint: Cardinal;
  end;

// NOTE: lpMachineName/lpDatabaseName are declared as Cardinal so that 0 can be
// passed, i.e. a real NULL pointer. Pascal Script cannot pass NULL for a String
// parameter (it always passes a pointer to an empty string), and OpenSCManager
// requires NULL - not "" - to mean "local machine, SERVICES_ACTIVE_DATABASE".
function OpenSCManagerW(lpMachineName, lpDatabaseName: Cardinal; dwDesiredAccess: Cardinal): Cardinal;
  external 'OpenSCManagerW@advapi32.dll stdcall';

function OpenServiceW(hSCManager: Cardinal; lpServiceName: String; dwDesiredAccess: Cardinal): Cardinal;
  external 'OpenServiceW@advapi32.dll stdcall';

function QueryServiceStatus(hService: Cardinal; var lpServiceStatus: TServiceStatus): Boolean;
  external 'QueryServiceStatus@advapi32.dll stdcall';

function CloseServiceHandle(hSCObject: Cardinal): Boolean;
  external 'CloseServiceHandle@advapi32.dll stdcall';

// Start / stop / reconfigure a service without spawning a child process.
// Every parameter that we never populate is declared Cardinal so that 0 is
// passed as a real NULL pointer - the same constraint documented for
// OpenSCManagerW above (Pascal Script passes a pointer to an empty string for
// String parameters, which ChangeServiceConfigW would treat as "set to empty").
function StartServiceW(hService: Cardinal; dwNumServiceArgs: Cardinal; lpServiceArgVectors: Cardinal): Boolean;
  external 'StartServiceW@advapi32.dll stdcall';

function ControlService(hService: Cardinal; dwControl: Cardinal; var lpServiceStatus: TServiceStatus): Boolean;
  external 'ControlService@advapi32.dll stdcall';

function ChangeServiceConfigW(hService: Cardinal;
  dwServiceType, dwStartType, dwErrorControl: Cardinal;
  lpBinaryPathName, lpLoadOrderGroup, lpdwTagId, lpDependencies,
  lpServiceStartName, lpPassword, lpDisplayName: Cardinal): Boolean;
  external 'ChangeServiceConfigW@advapi32.dll stdcall';

// Same SCM entry point, but with the service account as a real Pascal String
// instead of a Cardinal. Pascal Script cannot pass NULL for a String parameter
// (it always passes a pointer to an empty string - see the OpenSCManagerW note
// above), so a single declaration cannot serve both callers: SvcSetStartType
// needs 0 (NULL = "leave the account alone") for lpServiceStartName, while
// setting an account needs a pointer to the actual wide-character account name.
// lpPassword stays a Cardinal and is passed as 0 (NULL = keep whatever password
// is stored) - which is correct here because the accounts this is used for
// (NT AUTHORITY\NetworkService) have no password, and a pointer to an empty
// string would be a password rewrite rather than "no change".
function ChangeServiceConfigAccountW(hService: Cardinal;
  dwServiceType, dwStartType, dwErrorControl: Cardinal;
  lpBinaryPathName, lpLoadOrderGroup, lpdwTagId, lpDependencies: Cardinal;
  lpServiceStartName: String; lpPassword, lpDisplayName: Cardinal): Boolean;
  external 'ChangeServiceConfigW@advapi32.dll stdcall';

// True when the service is installed (OpenService succeeded); StateOut receives
// dwCurrentState so callers can turn it into the familiar status text.
function WinQueryServiceState(const ServiceName: string; var StateOut: Cardinal): Boolean;
var
  SCM, Svc: Cardinal;
  St: TServiceStatus;
begin
  Result := False;
  StateOut := 0;
  SCM := OpenSCManagerW(0, 0, SC_MANAGER_CONNECT);
  if SCM = 0 then
  begin
    LogWarn('WinQueryServiceState: OpenSCManager failed for ' + ServiceName);
    exit;
  end;
  try
    Svc := OpenServiceW(SCM, ServiceName, SERVICE_QUERY_STATUS);
    if Svc = 0 then
      exit;
    try
      St.dwCurrentState := 0;
      if QueryServiceStatus(Svc, St) then
      begin
        StateOut := St.dwCurrentState;
        Result := True;
      end;
    finally
      CloseServiceHandle(Svc);
    end;
  finally
    CloseServiceHandle(SCM);
  end;
end;

// ---------------------------------------------------------------------------
// SCM-NATIVE SERVICE CONTROL
// ---------------------------------------------------------------------------
// Why this exists: stop/start of TermService is functionally required - a new
// ServiceDll only loads when the service host is recreated. ControlService /
// StartServiceW / ChangeServiceConfigW produce that state change without
// spawning any process, so a required service restart never creates an
// interpreter or shell command line (T1059.001 / T1562.001 signal).
//
// These helpers never cascade: SCM refuses to stop a service that has running
// dependents (ERROR_DEPENDENT_SERVICES_RUNNING, 1051). Callers are responsible
// for stopping UmRdpService first - see StopTermService.

// Set a service start type (SERVICE_AUTO_START / SERVICE_DISABLED). Only the
// start type is changed; every other field is SERVICE_NO_CHANGE.
function SvcSetStartType(const ServiceName: string; StartType: Cardinal): Boolean;
var
  SCM, Svc: Cardinal;
begin
  Result := False;
  SCM := OpenSCManagerW(0, 0, SC_MANAGER_CONNECT);
  if SCM = 0 then
  begin
    LogWarn('SvcSetStartType: OpenSCManager failed for ' + ServiceName);
    LogAudit('service-change', 'set-start-type', ServiceName, 'open-scm-failed', 'required-startup-type');
    exit;
  end;
  try
    Svc := OpenServiceW(SCM, ServiceName, SERVICE_CHANGE_CONFIG or SERVICE_QUERY_CONFIG or SERVICE_QUERY_STATUS);
    if Svc = 0 then
    begin
      LogWarn('SvcSetStartType: OpenService failed for ' + ServiceName);
      LogAudit('service-change', 'set-start-type', ServiceName, 'open-service-failed', 'required-startup-type');
      exit;
    end;
    try
      if not ChangeServiceConfigW(Svc, SERVICE_NO_CHANGE, StartType, SERVICE_NO_CHANGE,
        0, 0, 0, 0, 0, 0, 0) then
      begin
        LogWarn('SvcSetStartType: ChangeServiceConfig failed for ' + ServiceName);
        LogAudit('service-change', 'set-start-type', ServiceName, 'change-config-failed', 'required-startup-type');
        exit;
      end;
      Result := True;
      LogInfo('SvcSetStartType: ' + ServiceName + ' start type set to ' + IntToStr(StartType));
      LogAudit('service-change', 'set-start-type', ServiceName, 'success', 'required-startup-type');
    finally
      CloseServiceHandle(Svc);
    end;
  finally
    CloseServiceHandle(SCM);
  end;
end;

// Make sure a service is configured for automatic start, but only write the
// configuration when it is not already correct. The current start type is read
// from the service's own "Start" registry value (2 = auto start), which is
// language independent - parsing "sc.exe qc" output is not, because that output
// is localized. Rewriting an already-correct start type is a pointless
// reconfiguration of a Windows component (T1543.003 signal), so it is skipped.
function SvcEnsureAutoStart(const ServiceName: string): Boolean;
var
  StartValue: Cardinal;
begin
  StartValue := 0;
  if RegQueryDWordValue(HKLM, 'SYSTEM\CurrentControlSet\Services\' + ServiceName,
    'Start', StartValue) and (StartValue = SERVICE_AUTO_START) then
  begin
    LogDebug('SvcEnsureAutoStart: ' + ServiceName + ' is already AUTO_START, no config write');
    Result := True;
    exit;
  end;
  Result := SvcSetStartType(ServiceName, SERVICE_AUTO_START);
end;

// Make sure a service runs as the expected account, but only write the
// configuration when it is not already correct. The current account is read
// from the service's own "ObjectName" value - the same value the SCM writes when
// a service account is reconfigured - so the common case (Windows already has the
// right account) performs no reconfiguration at all. Rewriting an already-correct
// service account is the same pointless SCM write described in
// SvcEnsureAutoStart above.
//
// The change itself goes through ChangeServiceConfigW: in-process, no cmd.exe,
// no sc.exe, no redirected %TEMP% output and no exit-code marker file.
function SvcEnsureServiceAccount(const ServiceName, AccountName: string): Boolean;
var
  Current: string;
  SCM, Svc: Cardinal;
begin
  Result := False;
  Current := '';
  if RegQueryStringValue(HKLM, 'SYSTEM\CurrentControlSet\Services\' + ServiceName,
    'ObjectName', Current) then
  begin
    LogDebug('SvcEnsureServiceAccount: ' + ServiceName + ' ObjectName=' + Current);
    if CompareText(Trim(Current), AccountName) = 0 then
    begin
      LogDebug('SvcEnsureServiceAccount: ' + ServiceName + ' already runs as ' +
        AccountName + ', no config write');
      Result := True;
      exit;
    end;
  end
  else
    LogDebug('SvcEnsureServiceAccount: ' + ServiceName + ' ObjectName=<missing>');

  SCM := OpenSCManagerW(0, 0, SC_MANAGER_CONNECT);
  if SCM = 0 then
  begin
    LogWarn('SvcEnsureServiceAccount: OpenSCManager failed for ' + ServiceName);
    LogAudit('service-change', 'set-service-account', ServiceName, 'open-scm-failed', 'required-service-account');
    exit;
  end;
  try
    Svc := OpenServiceW(SCM, ServiceName, SERVICE_CHANGE_CONFIG or SERVICE_QUERY_CONFIG or SERVICE_QUERY_STATUS);
    if Svc = 0 then
    begin
      LogWarn('SvcEnsureServiceAccount: OpenService failed for ' + ServiceName);
      LogAudit('service-change', 'set-service-account', ServiceName, 'open-service-failed', 'required-service-account');
      exit;
    end;
    try
      // Only the account changes: service type, start type, error control,
      // binary path, load order group, tag id, dependencies and display name
      // are all SERVICE_NO_CHANGE / NULL and stay exactly as they are.
      if not ChangeServiceConfigAccountW(Svc, SERVICE_NO_CHANGE, SERVICE_NO_CHANGE,
        SERVICE_NO_CHANGE, 0, 0, 0, 0, AccountName, 0, 0) then
      begin
        LogWarn('SvcEnsureServiceAccount: ChangeServiceConfig failed for ' + ServiceName);
        LogAudit('service-change', 'set-service-account', ServiceName, 'change-config-failed', 'required-service-account');
        exit;
      end;
      Result := True;
      LogInfo('SvcEnsureServiceAccount: ' + ServiceName + ' account set to ' + AccountName);
      LogAudit('service-change', 'set-service-account', ServiceName, 'success', 'required-service-account');
    finally
      CloseServiceHandle(Svc);
    end;
  finally
    CloseServiceHandle(SCM);
  end;
end;

// Poll the SCM until the service reports TargetState, or give up.
function SvcWaitForState(const ServiceName: string; TargetState: Cardinal; TimeoutMs: Integer): Boolean;
var
  StartTick: Cardinal;
  State: Cardinal;
begin
  Result := False;
  StartTick := GetTickCount;
  repeat
    State := 0;
    if WinQueryServiceState(ServiceName, State) and (State = TargetState) then
    begin
      Result := True;
      exit;
    end;
    SleepWithUI(120);
  until (GetTickCount - StartTick) > Cardinal(TimeoutMs);
  LogWarn('SvcWaitForState: ' + ServiceName + ' did not reach state ' +
    IntToStr(TargetState) + ' within ' + IntToStr(TimeoutMs) + 'ms');
end;

// Ask a service to stop, then confirm it actually stopped.
// A missing service counts as success: there is nothing left to stop.
function SvcStop(const ServiceName: string; TimeoutMs: Integer): Boolean;
var
  SCM, Svc: Cardinal;
  St: TServiceStatus;
  CurrentState: Cardinal;
begin
  Result := False;
  // Already stopped is a success: ControlService would fail with error 1062
  // and the caller would needlessly retry five times.
  CurrentState := 0;
  if WinQueryServiceState(ServiceName, CurrentState) and (CurrentState = SVC_STATE_STOPPED) then
  begin
    LogDebug('SvcStop: ' + ServiceName + ' already stopped');
    Result := True;
    exit;
  end;
  SCM := OpenSCManagerW(0, 0, SC_MANAGER_CONNECT);
  if SCM = 0 then
  begin
    LogWarn('SvcStop: OpenSCManager failed for ' + ServiceName);
    LogAudit('service-change', 'stop', ServiceName, 'open-scm-failed', 'required-dll-reload');
    exit;
  end;
  try
    Svc := OpenServiceW(SCM, ServiceName, SERVICE_STOP or SERVICE_QUERY_STATUS);
    if Svc = 0 then
    begin
      LogDebug('SvcStop: OpenService failed for ' + ServiceName + ' (service absent, treating as stopped)');
      LogAudit('service-change', 'stop', ServiceName, 'absent', 'required-dll-reload');
      Result := True;
      exit;
    end;
    try
      St.dwCurrentState := 0;
      if not ControlService(Svc, SERVICE_CONTROL_STOP, St) then
      begin
        LogWarn('SvcStop: ControlService(STOP) failed for ' + ServiceName);
        LogAudit('service-change', 'stop', ServiceName, 'control-failed', 'required-dll-reload');
        exit;
      end;
    finally
      CloseServiceHandle(Svc);
    end;
  finally
    CloseServiceHandle(SCM);
  end;
  Result := SvcWaitForState(ServiceName, SVC_STATE_STOPPED, TimeoutMs);
  if Result then
    LogAudit('service-change', 'stop', ServiceName, 'stopped', 'required-dll-reload')
  else
    LogAudit('service-change', 'stop', ServiceName, 'stop-timeout', 'required-dll-reload');
end;

// Ask a service to start, then confirm it reached RUNNING.
// Already-running is success: StartServiceW would return error 1056 otherwise.
function SvcStart(const ServiceName: string; TimeoutMs: Integer): Boolean;
var
  SCM, Svc: Cardinal;
  St: TServiceStatus;
begin
  Result := False;
  St.dwCurrentState := 0;
  if WinQueryServiceState(ServiceName, St.dwCurrentState) and (St.dwCurrentState = SVC_STATE_RUNNING) then
  begin
    LogDebug('SvcStart: ' + ServiceName + ' already running');
    LogAudit('service-change', 'start', ServiceName, 'already-running', 'required-dll-reload');
    Result := True;
    exit;
  end;

  SCM := OpenSCManagerW(0, 0, SC_MANAGER_CONNECT);
  if SCM = 0 then
  begin
    LogWarn('SvcStart: OpenSCManager failed for ' + ServiceName);
    LogAudit('service-change', 'start', ServiceName, 'open-scm-failed', 'required-dll-reload');
    exit;
  end;
  try
    Svc := OpenServiceW(SCM, ServiceName, SERVICE_START or SERVICE_QUERY_STATUS);
    if Svc = 0 then
    begin
      LogWarn('SvcStart: OpenService failed for ' + ServiceName);
      LogAudit('service-change', 'start', ServiceName, 'open-service-failed', 'required-dll-reload');
      exit;
    end;
    try
      if not StartServiceW(Svc, 0, 0) then
      begin
        LogWarn('SvcStart: StartService failed for ' + ServiceName);
        LogAudit('service-change', 'start', ServiceName, 'start-call-failed', 'required-dll-reload');
        exit;
      end;
    finally
      CloseServiceHandle(Svc);
    end;
  finally
    CloseServiceHandle(SCM);
  end;
  Result := SvcWaitForState(ServiceName, SVC_STATE_RUNNING, TimeoutMs);
  if Result then
    LogAudit('service-change', 'start', ServiceName, 'running', 'required-dll-reload')
  else
    LogAudit('service-change', 'start', ServiceName, 'start-timeout', 'required-dll-reload');
end;

// ---------------------------------------------------------------------------
// SPAWN-FREE IDENTITY HELPERS
// ---------------------------------------------------------------------------
// Well-known SID to localized-name resolution and the administrator check run
// in-process, so they cost microseconds instead of a child-process spawn
// (measured at ~1s per spawn in field logs).
function ConvertStringSidToSidW(StringSid: String; var Sid: Cardinal): Boolean;
  external 'ConvertStringSidToSidW@advapi32.dll stdcall';

function LookupAccountSidW(lpSystemName: String; lpSid: Cardinal; lpName: String; var cchName: Cardinal; lpReferencedDomainName: String; var cchReferencedDomainName: Cardinal; var peUse: Cardinal): Boolean;
  external 'LookupAccountSidW@advapi32.dll stdcall';

function CheckTokenMembership(TokenHandle: Cardinal; SidToCheck: Cardinal; var IsMember: Cardinal): Boolean;
  external 'CheckTokenMembership@advapi32.dll stdcall';

function GetUserNameW(lpBuffer: String; var pcbBuffer: Cardinal): Boolean;
  external 'GetUserNameW@advapi32.dll stdcall';

function LocalFreeMem(hMem: Cardinal): Cardinal;
  external 'LocalFree@kernel32.dll stdcall';

function CreateFileW(lpFileName: String; dwDesiredAccess, dwShareMode, lpSecurityAttributes: Cardinal; dwCreationDisposition, dwFlagsAndAttributes, hTemplateFile: Cardinal): Cardinal;
  external 'CreateFileW@kernel32.dll stdcall';

function GetFileSize(hFile: Cardinal; lpFileSizeHigh: Cardinal): Cardinal;
  external 'GetFileSize@kernel32.dll stdcall';

// Copy a Win32 name buffer into a Pascal string, stopping at the first null.
// The Win32 name APIs disagree about whether the returned length includes the
// terminating null - verified empirically: GetUserNameW *does* count it while
// LookupAccountSidW does *not*. Length arithmetic therefore silently truncates
// names ("Administrators" becomes "Administrator"), which in turn makes every
// net.exe fallback that uses the name fail with "group not found". Walking the
// buffer until the terminator is the only safe option.
function TrimWin32Buffer(const S: string): string;
var
  i: Integer;
begin
  Result := '';
  for i := 1 to Length(S) do
  begin
    if S[i] = #0 then
      break;
    Result := Result + S[i];
  end;
  Result := Trim(Result);
end;

// Name of the account that owns the current (possibly elevated) process token
function WinGetCurrentUserName: string;
var
  Buf: string;
  Size: Cardinal;
begin
  Result := '';
  Size := 256;
  SetLength(Buf, Size);
  if GetUserNameW(Buf, Size) then
  begin
    if (Size > 0) and (Size <= Length(Buf)) then
      SetLength(Buf, Size);
    Result := TrimWin32Buffer(Buf);
  end;
end;

// True when the current process token is a member of the given well-known SID.
// CheckTokenMembership inspects the effective token, so this correctly reports
// the privilege the installer is actually running with.
function TokenContainsSid(const SidString: string): Boolean;
var
  SidPtr: Cardinal;
  IsMember: Cardinal;
begin
  Result := False;
  SidPtr := 0;
  if not ConvertStringSidToSidW(SidString, SidPtr) then
    exit;
  try
    IsMember := 0;
    if CheckTokenMembership(0, SidPtr, IsMember) then
      Result := (IsMember <> 0);
  finally
    LocalFreeMem(SidPtr);
  end;
end;

// File size in bytes, or -1 when the file cannot be opened.
// Uses CreateFileW/GetFileSize so no Inno file API version differences apply and
// no child process is created. TermWrap.dll is far below the 4 GB that
// GetFileSize can express without the high-order DWORD.
function WinGetFileSize(const FileName: string): Int64;
var
  H: Cardinal;
  Sz: Cardinal;
begin
  Result := -1;
  H := CreateFileW(FileName, 0, 7, 0, 3, 0, 0);
  if H = $FFFFFFFF then
    exit;
  try
    Sz := GetFileSize(H, 0);
    if Sz <> $FFFFFFFF then
      Result := Sz;
  finally
    CloseHandle(H);
  end;
end;

// ---------------------------------------------------------------------------
// COMPARE-WRITE REGISTRY HELPERS
// ---------------------------------------------------------------------------
// Every registry mutation is gated by a read first. A write that would not
// change the stored value is skipped: no-op writes are pure detection signal
// (T1112) and they make the log claim "applied" for something already true.
//
// ChangeDetected reports whether the value actually differed. Callers use it to
// decide whether a service restart or a "please reboot" hint is still needed.
// Why is mandatory so each callsite states, in its own words, why the change is
// required - that rationale lands in the AUDIT line next to the value.
function RegSetDWordIfChanged(const Root: Integer; const Key, ValueName: string;
  const NewValue: Cardinal; const Why: string; var ChangeDetected: Boolean): Boolean;
var
  Old: Cardinal;
  HadValue: Boolean;
begin
  Result := False;
  ChangeDetected := False;
  Old := 0;
  HadValue := RegQueryDWordValue(Root, Key, ValueName, Old);
  if HadValue and (Old = NewValue) then
  begin
    LogDebug('RegSetDWordIfChanged: ' + Key + '\' + ValueName + ' already ' +
      IntToStr(NewValue) + ', write skipped');
    Result := True;
    exit;
  end;

  if HadValue then
    LogDebug('RegSetDWordIfChanged: ' + Key + '\' + ValueName + ' ' +
      IntToStr(Old) + ' -> ' + IntToStr(NewValue))
  else
    LogDebug('RegSetDWordIfChanged: ' + Key + '\' + ValueName + ' <unset> -> ' + IntToStr(NewValue));

  Result := RegWriteDWordValue(Root, Key, ValueName, NewValue);
  ChangeDetected := Result;
  if Result then
    LogAudit('registry-change', 'set-dword', Key + '\' + ValueName,
      'changed(' + IntToStr(NewValue) + ')', Why)
  else
    LogAudit('registry-change', 'set-dword', Key + '\' + ValueName, 'write-failed', Why);
end;

// String flavour of the compare-write guard. Comparison is case-insensitive
// because every value this installer writes is a path or a service name.
function RegSetStringIfChanged(const Root: Integer; const Key, ValueName, NewValue: string;
  const Why: string; var ChangeDetected: Boolean): Boolean;
var
  Old: string;
  HadValue: Boolean;
begin
  Result := False;
  ChangeDetected := False;
  Old := '';
  HadValue := RegQueryStringValue(Root, Key, ValueName, Old);
  if HadValue and (CompareText(Trim(Old), Trim(NewValue)) = 0) then
  begin
    LogDebug('RegSetStringIfChanged: ' + Key + '\' + ValueName +
      ' already ''' + NewValue + ''', write skipped');
    Result := True;
    exit;
  end;

  if HadValue then
    LogDebug('RegSetStringIfChanged: ' + Key + '\' + ValueName + ' ''' + Old + ''' -> ''' + NewValue + '''')
  else
    LogDebug('RegSetStringIfChanged: ' + Key + '\' + ValueName + ' <unset> -> ''' + NewValue + '''');

  Result := RegWriteStringValue(Root, Key, ValueName, NewValue);
  ChangeDetected := Result;
  if Result then
    LogAudit('registry-change', 'set-string', Key + '\' + ValueName, 'changed', Why)
  else
    LogAudit('registry-change', 'set-string', Key + '\' + ValueName, 'write-failed', Why);
end;

// Drop-in replacements for RegWriteDWordValue / RegWriteStringValue that keep
// the "if RegWrite... then log" callsite shape intact. They differ only in that
// they read before writing (skipping no-op writes) and emit an AUDIT line with
// the mandatory rationale.
function RegApplyDWord(const Root: Integer; const Key, ValueName: string;
  const NewValue: Cardinal; const Why: string): Boolean;
var
  Changed: Boolean;
begin
  Result := RegSetDWordIfChanged(Root, Key, ValueName, NewValue, Why, Changed);
end;

function RegApplyString(const Root: Integer; const Key, ValueName, NewValue: string;
  const Why: string): Boolean;
var
  Changed: Boolean;
begin
  Result := RegSetStringIfChanged(Root, Key, ValueName, NewValue, Why, Changed);
end;

// ---------------------------------------------------------------------------
// RDP CONNECTION LIMIT ("Limit number of connections" / MaxInstanceCount)
// ---------------------------------------------------------------------------
// MaxInstanceCount caps how many Remote Desktop connections may exist at the
// same time. 1 = exactly one session machine-wide (this is the value behind the
// "it only lets me have one RDP session at a time" report), 0xFFFFFFFF is the
// documented unlimited default and 999999 is the de-facto unlimited value the
// community writes. Only restrictive values are raised: a missing value (unless
// WriteWhenAbsent) and a value already at or above the cap - the stock
// 0xFFFFFFFF, for example - are left exactly as they are. 0 is treated as "not
// restricted" so a host that already stores 0 for unlimited is not rewritten.
// Stage only labels the log lines ('policy' / 'listener'); Why is the mandatory
// AUDIT rationale forwarded to RegApplyDWord.
// Returns True when the value is unlimited or needed no change, False when the
// registry write failed. Changed reports whether a write actually happened.
// Section is the changes-file section to record the write under, or '' to write
// without recording (the "Edit System-wide settings" page changes values the user
// asked for - only the install flow records, because only what the INSTALL changed is
// reverted by the uninstall). CommentLines is only used when Section is not ''.
function EnsureUnlimitedMaxInstanceCount(const Section: string;
  CommentLines: TStringList; const Key, Stage: string;
  const WriteWhenAbsent: Boolean; const Why: string;
  var Changed: Boolean): Boolean;
var
  Old: Cardinal;
  HadValue: Boolean;
begin
  Result := True;
  Changed := False;
  Old := 0;
  HadValue := RegQueryDWordValue(HKLM, Key, 'MaxInstanceCount', Old);

  if HadValue then
  begin
    if (Old = 0) or (Old >= RDP_MAX_CONNECTIONS_UNLIMITED) then
    begin
      LogDebug('MaxInstanceCount[' + Stage + ']: ' + Key + ' already ' +
        IntToStr(Old) + ', left untouched');
      exit;
    end;
    WriteInstallerLog('Registry: MaxInstanceCount[' + Stage + '] ' + Key +
      ' is ' + IntToStr(Old) + ' (only ' + IntToStr(Old) +
      ' simultaneous RDP connection(s) allowed); raising to ' +
      IntToStr(RDP_MAX_CONNECTIONS_UNLIMITED) + ' (unlimited)');
  end
  else if not WriteWhenAbsent then
  begin
    LogDebug('MaxInstanceCount[' + Stage + ']: ' + Key + ' not set, left untouched');
    exit;
  end
  else
    WriteInstallerLog('Registry: MaxInstanceCount[' + Stage + '] ' + Key +
      ' not set; writing ' + IntToStr(RDP_MAX_CONNECTIONS_UNLIMITED) +
      ' (unlimited connections)');

  if Section <> '' then
    Changed := RegApplyAndRecordDWord(Section, CommentLines, HKLM, 'HKLM', Key,
      'MaxInstanceCount', RDP_MAX_CONNECTIONS_UNLIMITED, Why)
  else
    Changed := RegApplyDWord(HKLM, Key, 'MaxInstanceCount',
      RDP_MAX_CONNECTIONS_UNLIMITED, Why);
  if Changed then
    WriteInstallerLog('Registry: MaxInstanceCount[' + Stage + '] = ' +
      IntToStr(RDP_MAX_CONNECTIONS_UNLIMITED) + ' (unlimited connections)')
  else
  begin
    WriteInstallerLog('Registry: FAILED to set MaxInstanceCount[' + Stage +
      '] at ' + Key);
    Result := False;
  end;
end;

// ---------------------------------------------------------------------------
// PROCESS ENUMERATION AND PID-SCOPED TERMINATION (Toolhelp32)
// ---------------------------------------------------------------------------
// Two jobs, both done without spawning a tool that defenders watch for:
//   - "is a process running" is a Toolhelp32 snapshot walk.
//   - killing a wedged child is OpenProcess/TerminateProcess against the exact
//     PIDs we started.
// taskkill remains only as a last-resort fallback when the API path is denied.
type
  TProcessEntry32 = record
    dwSize: Cardinal;
    cntUsage: Cardinal;
    th32ProcessID: Cardinal;
    th32DefaultHeapID: Cardinal;
    th32ModuleID: Cardinal;
    cntThreads: Cardinal;
    th32ParentProcessID: Cardinal;
    pcPriClassBase: Integer;
    dwFlags: Cardinal;
    szExeFile: array[0..259] of Char;
  end;

function CreateToolhelp32Snapshot(dwFlags, th32ProcessID: Cardinal): Cardinal;
  external 'CreateToolhelp32Snapshot@kernel32.dll stdcall';

function Process32FirstW(hSnapshot: Cardinal; var lppe: TProcessEntry32): Boolean;
  external 'Process32FirstW@kernel32.dll stdcall';

function Process32NextW(hSnapshot: Cardinal; var lppe: TProcessEntry32): Boolean;
  external 'Process32NextW@kernel32.dll stdcall';

// Copy szExeFile (a fixed-size WCHAR array) into a Pascal string. The array is
// not implicitly a string in Pascal Script, so it is walked to the terminator.
function ProcessEntryName(var Entry: TProcessEntry32): string;
var
  i: Integer;
begin
  Result := '';
  for i := 0 to 259 do
  begin
    if Entry.szExeFile[i] = #0 then
      break;
    Result := Result + Entry.szExeFile[i];
  end;
end;

function TerminateProcess(hProcess: Cardinal; uExitCode: Cardinal): Boolean;
  external 'TerminateProcess@kernel32.dll stdcall';

// True when any running image name contains NameFragment (case-insensitive).
// Never spawns a child process.
function IsProcessRunningByName(const NameFragment: string): Boolean;
var
  Snap: Cardinal;
  Entry: TProcessEntry32;
  Frag: string;
begin
  Result := False;
  if NameFragment = '' then
    exit;
  Frag := UpperCase(NameFragment);
  Snap := CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0);
  if Snap = $FFFFFFFF then
  begin
    LogWarn('IsProcessRunningByName: CreateToolhelp32Snapshot failed');
    exit;
  end;
  try
    Entry.dwSize := PROCESSENTRY32_SIZE;
    if not Process32FirstW(Snap, Entry) then
      exit;
    repeat
      if Pos(Frag, UpperCase(ProcessEntryName(Entry))) > 0 then
      begin
        Result := True;
        exit;
      end;
      Entry.dwSize := PROCESSENTRY32_SIZE;
    until not Process32NextW(Snap, Entry);
  finally
    CloseHandle(Snap);
  end;
end;

// Terminate Pid and its descendants. Descendants are resolved from the
// snapshot parent-PID field, three passes deep - enough for the cmd.exe ->
// net.exe/reg.exe/sc.exe nesting this installer actually creates.
// Returns True when the root PID could be terminated through the API.
function TerminateProcessTreeByPid(Pid: Integer): Boolean;
var
  Pass: Integer;
  Snap: Cardinal;
  Entry: TProcessEntry32;
  ChildPid: Cardinal;
  KilledAny: Boolean;
  H: Cardinal;
begin
  Result := False;
  if Pid <= 0 then
    exit;

  for Pass := 1 to 3 do
  begin
    KilledAny := False;
    Snap := CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0);
    if Snap <> $FFFFFFFF then
    begin
      try
        Entry.dwSize := PROCESSENTRY32_SIZE;
        if Process32FirstW(Snap, Entry) then
          repeat
            if Entry.th32ParentProcessID = Cardinal(Pid) then
            begin
              ChildPid := Entry.th32ProcessID;
              H := OpenProcess(PROCESS_TERMINATE, False, ChildPid);
              if H <> 0 then
              begin
                TerminateProcess(H, 1);
                CloseHandle(H);
                KilledAny := True;
              end;
            end;
            Entry.dwSize := PROCESSENTRY32_SIZE;
          until not Process32NextW(Snap, Entry);
      finally
        CloseHandle(Snap);
      end;
    end;
    if not KilledAny then
      break;
  end;

  H := OpenProcess(PROCESS_TERMINATE, False, Cardinal(Pid));
  if H <> 0 then
  begin
    Result := TerminateProcess(H, 1);
    CloseHandle(H);
  end;
end;

// ---------------------------------------------------------------------------
// INTERACTIVE (LAUNCHER) USER PATH RESOLUTION
// ---------------------------------------------------------------------------
// Under UAC the elevated installer runs with the admin token, so {userdesktop}
// and {localappdata} resolve to the UAC account rather than the user who
// launched the installer.  These helpers resolve the LAUNCHER's own profile
// paths so RDP shortcuts and log copies land on the correct user's Desktop.
//
// Strategy (all pure Pascal Script, no external script):
//   1. WTSQuerySessionInformation reports the user name of the session in which
//      the launching process runs.  UAC elevation preserves the session, so
//      this is the user who launched the installer, not the elevated admin.
//   2. That user name is mapped to a SID by scanning
//      HKLM\...\ProfileList for the profile whose ProfileImagePath leaf matches.
//   3. The launcher's Desktop / Local AppData are then read from that user's
//      registry hive (HKU\<SID>...\Shell Folders), which honours OneDrive
//      redirection.
// Why not SHGetFolderPath(..., 0, ...)?  A NULL hToken resolves to the current
// *process* token (the elevated admin); WTSQueryUserToken additionally needs the
// SeTcbPrivilege that a UAC-elevated non-SYSTEM process typically lacks.  The
// session/profile-registry route above needs neither.

const
  WTS_USERNAME = 5;   // WTS_INFO_CLASS: user name
  REG_PROFILE_LIST = 'SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList';
  REG_SHELL_FOLDERS_SUFFIX = '\Software\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders';
  VAL_DESKTOP = 'Desktop';
  VAL_LOCAL_APP_DATA = 'Local AppData';

function ProcessIdToSessionId(ProcessId: DWORD; var SessionId: DWORD): Boolean;
  external 'ProcessIdToSessionId@kernel32.dll stdcall';

function WTSQuerySessionInformation(hServer: Cardinal; SessionId: DWORD; WTSInfoClass: DWORD; var ppBuffer: PAnsiChar; var pBytesReturned: Cardinal): Boolean;
  external 'WTSQuerySessionInformationA@wtsapi32.dll stdcall';

procedure WTSFreeMemory(pMemory: PAnsiChar);
  external 'WTSFreeMemory@wtsapi32.dll stdcall';

// Extracts the leading numeric portion of a version token such as "12-beta".
// This keeps comparison stable when GitHub releases include prerelease suffixes.
function NormalizeVersionToken(const Token: string): Integer;
var
  i: Integer;
  Num: string;
begin
  Result := 0;
  Num := '';
  for i := 1 to Length(Token) do
  begin
    if (Token[i] >= '0') and (Token[i] <= '9') then
      Num := Num + Token[i]
    else if Num <> '' then
      Break;
  end;
  if Num <> '' then
    Result := StrToIntDef(Num, 0);
end;

function VersionTokenHasSuffix(const Token: string): Boolean;
var
  i: Integer;
  SeenDigit: Boolean;
begin
  Result := False;
  SeenDigit := False;
  for i := 1 to Length(Token) do
  begin
    if (Token[i] >= '0') and (Token[i] <= '9') then
    begin
      SeenDigit := True;
      Continue;
    end;
    if SeenDigit then
    begin
      Result := True;
      Exit;
    end;
  end;
end;

// Compares two dotted version strings (e.g. "0.4.9" vs "0.4.10").
// Returns 1 if A > B, -1 if A < B, 0 if equal.
// GitHub release tags often carry a leading "v" and may include prerelease
// suffixes like "-beta"; normalize both before comparing so update checks do
// not silently mis-order valid release strings.
function CompareVersions(A, B: String): Integer;
var
  AParts, BParts: TStringList;
  i, AVal, BVal, MaxLen: Integer;
  AToken, BToken: string;
  j: Integer;
  AHasDigits, BHasDigits: Boolean;
  ASuffix, BSuffix: Boolean;
begin
  Result := 0;
  A := Trim(A);
  B := Trim(B);
  if (Length(A) > 0) and (A[1] = 'v') then
    Delete(A, 1, 1);
  if (Length(B) > 0) and (B[1] = 'v') then
    Delete(B, 1, 1);

  AParts := TStringList.Create;
  BParts := TStringList.Create;
  try
    AParts.Delimiter := '.';
    AParts.StrictDelimiter := True;
    AParts.DelimitedText := A;
    BParts.Delimiter := '.';
    BParts.StrictDelimiter := True;
    BParts.DelimitedText := B;
    if AParts.Count > BParts.Count then MaxLen := AParts.Count
    else MaxLen := BParts.Count;

    for i := 0 to MaxLen - 1 do
    begin
      AToken := '';
      BToken := '';
      if i < AParts.Count then AToken := AParts[i];
      if i < BParts.Count then BToken := BParts[i];

      AHasDigits := False;
      BHasDigits := False;
      for j := 1 to Length(AToken) do
        if (AToken[j] >= '0') and (AToken[j] <= '9') then
        begin
          AHasDigits := True;
          Break;
        end;
      for j := 1 to Length(BToken) do
        if (BToken[j] >= '0') and (BToken[j] <= '9') then
        begin
          BHasDigits := True;
          Break;
        end;

      ASuffix := VersionTokenHasSuffix(AToken);
      BSuffix := VersionTokenHasSuffix(BToken);
      AVal := NormalizeVersionToken(AToken);
      BVal := NormalizeVersionToken(BToken);

      if AHasDigits and BHasDigits then
      begin
        if AVal > BVal then begin Result := 1; Break; end;
        if AVal < BVal then begin Result := -1; Break; end;
        if AVal = BVal then
        begin
          if ASuffix and not BSuffix then begin Result := -1; Break; end;
          if BSuffix and not ASuffix then begin Result := 1; Break; end;
        end;
      end
      else if AHasDigits <> BHasDigits then
      begin
        if AHasDigits then begin Result := 1; Break; end;
        if BHasDigits then begin Result := -1; Break; end;
      end;
    end;
  finally
    AParts.Free;
    BParts.Free;
  end;
end;

// Fetches the latest release tag from GitHub Releases API.
// Returns tag_name (e.g. "0.4.9") with leading "v" stripped, or "" on failure.
function GetLatestGitHubVersion(): String;
var
  Http: Variant;
  Response: String;
  TagStart, TagEnd: Integer;
  Tag: String;
  Remainder: String;
begin
  Result := '';
  try
    Http := CreateOleObject('WinHttp.WinHttpRequest.5.1');
    // Bound every phase before opening: this runs before the first UI is shown, and
    // with WinHTTP's defaults an unreachable or proxied GitHub endpoint stalled the
    // wizard for tens of seconds with no timeout. The wait below is capped again.
    Http.SetTimeouts(3000, 3000, 3000, 5000);
    // Asynchronous request so a slow network cannot delay the wizard
    Http.Open('GET', 'https://api.github.com/repos/cpdx4/RDPWrapKit/releases/latest', True);
    Http.SetRequestHeader('User-Agent', 'RDPWrapKit-Installer');
    Http.Send('');
    // Wait at most 1.2s for the response, then give up silently. A timed out or
    // failed request leaves Status at 0, so the check below skips the prompt.
    Http.WaitForResponse(1200);
    if Http.Status <> 200 then
    begin
      UpdateCheckStatus := 'no usable response within 1200ms, check skipped';
      Exit;
    end;
    Response := Http.ResponseText;
    UpdateCheckStatus := 'HTTP 200 but no release tag could be parsed';
    // Extract the value of "tag_name":"..."
    TagStart := Pos('"tag_name"', Response);
    if TagStart = 0 then
      Exit;
    // Move past "tag_name" to get the substring starting from there
    Remainder := Copy(Response, TagStart + Length('"tag_name"'), Length(Response));
    // Find the opening quote in the remainder
    TagStart := Pos('"', Remainder);
    if TagStart = 0 then
      Exit;
    // Extract from after the opening quote
    Remainder := Copy(Remainder, TagStart + 1, Length(Remainder));
    // Find the closing quote
    TagEnd := Pos('"', Remainder);
    if TagEnd = 0 then
      Exit;
    Tag := Copy(Remainder, 1, TagEnd - 1);
    // Strip optional leading "v"
    if (Length(Tag) > 0) and (Tag[1] = 'v') then
      Tag := Copy(Tag, 2, Length(Tag) - 1);
    Result := Tag;
    UpdateCheckStatus := 'latest release tag=' + Tag;
  except
    Result := '';
    UpdateCheckStatus := 'no response / blocked (offline, proxy, or GitHub API rate limit)';
  end;
end;

// ---------------------------------------------------------------------------
// IN-PROCESS HTTP DOWNLOAD
// ---------------------------------------------------------------------------
// Downloads are functionally required (VC++ redistributable, mstsc installer),
// but a download performed by a script host is a textbook ingress-tool-transfer
// chain (T1105 + T1059.001 + T1562.001). URLDownloadToFileW is a native
// in-process WinINet API: no child process, no execution-policy bypass, no COM
// plumbing. (ADODB.Stream was the obvious COM alternative for the byte write,
// but its binary mode is set through a property literally named "Type", which
// is a reserved word in Pascal Script and cannot be parsed.)
//
// Trade-off, stated plainly: URLDownloadToFileW uses the WinINet defaults, so
// per-phase SetTimeouts control is not available here. Nothing is executed or
// trusted until the caller has validated the file size and the Authenticode
// publisher.
//
// Returns True only when the destination exists and is non-empty.
function URLDownloadToFileW(pCaller: Cardinal; szURL: String; szFileName: String;
  dwReserved: Cardinal; lpfnCB: Cardinal): Integer;
  external 'URLDownloadToFileW@urlmon.dll stdcall';

function DownloadFileNative(const Url, DestPath: string; const Why: string): Boolean;
var
  HResult: Integer;
  Size: Int64;
begin
  Result := False;
  LogInfo('Downloading: ' + Url);
  LogAudit('download-exec', 'begin', Url, 'requested', Why);

  HResult := URLDownloadToFileW(0, Url, DestPath, 0, 0);
  if HResult <> 0 then
  begin
    LogWarn('Download failed: URLDownloadToFile returned ' + IntToStr(HResult) +
      ' for ' + Url);
    LogAudit('download-exec', 'end', Url, 'failed', Why);
    exit;
  end;

  Size := WinGetFileSize(DestPath);
  if Size > 0 then
  begin
    Result := True;
    LogInfo('Download complete: ' + DestPath + ' (' + IntToStr(Size) + ' bytes)');
    LogAudit('download-exec', 'end', Url, 'saved(' + IntToStr(Size) + ')', Why);
  end
  else
  begin
    LogWarn('Download produced no data: ' + DestPath);
    LogAudit('download-exec', 'end', Url, 'empty-file', Why);
  end;
end;

// Runs at installer startup before the wizard opens.
// Shows an update prompt when a newer version is available on GitHub.
// Returns False to abort the installer, True to continue.
function InitializeSetup(): Boolean;
var
  LatestVersion: String;
  CurrentVersion: String;
  Msg: String;
  Answer: Integer;
begin
  Result := True;
  CurrentVersion := '{#APP_VERSION_STRING}';
  LatestVersion := GetLatestGitHubVersion();
  // Only prompt when a version string was returned and it is strictly newer
  if (LatestVersion <> '') and (CompareVersions(LatestVersion, CurrentVersion) > 0) then
  begin
    UpdateCheckStatus := UpdateCheckStatus + ' | newer version ' + LatestVersion + ' found, prompt shown';
    Msg := 'A newer version (v' + LatestVersion + ') is available.' + #13#10#13#10
         + 'Open the latest release page instead?';
    Answer := MsgBox(Msg, mbConfirmation, MB_YESNOCANCEL);
    if Answer = IDYES then
    begin
      ShellExec('open', 'https://github.com/cpdx4/RDPWrapKit/releases/latest', '', '', SW_SHOWNORMAL, ewNoWait, Answer);
      Result := False;
    end else if Answer = IDCANCEL then
      Result := False;
    // IDNO falls through with Result = True (install anyway)
  end
  else
    UpdateCheckStatus := UpdateCheckStatus + ' | current version is up to date, no prompt';
end;

// =============================================================================
// HELPER FUNCTIONS
// =============================================================================

// -----------------------------------------------------------------------------
// USER ACCOUNT VALIDATION
// -----------------------------------------------------------------------------

// Check if a local user account exists
function UserExists(const UserName: string): Boolean;
var
  BufPtr: Cardinal;
begin
  BufPtr := 0;
  Result := NetUserGetInfo('', UserName, 0, BufPtr) = NERR_Success;
  if BufPtr <> 0 then
    NetApiBufferFree(BufPtr);
end;

// Parse a "username|password" string into its components.
//
// THE '+' PREFIX: a user entry may ask for Administrators membership by
// prefixing the USERNAME part with '+', e.g. "+alice|secret". It is carried there
// and not as a third pipe field because a password may legally contain '|'
// (IsValidPassword only rejects control characters and quotes), which would make
// a trailing field ambiguous - while a username may not contain '+' at all
// (IsValidUsername allows letters, digits and spaces only). The prefix is
// stripped here, so every consumer of ParseUserEntry sees the plain account name.
function MakeUserEntry(const UserName, Password: string; const WantAdmin: Boolean): string;
begin
  if WantAdmin then
    Result := '+' + UserName + '|' + Password
  else
    Result := UserName + '|' + Password;
end;

// True when this entry asks for the account to be made an administrator.
function UserEntryWantsAdmin(const Entry: string): Boolean;
begin
  Result := (Copy(Entry, 1, 1) = '+');
end;

procedure ParseUserEntry(const Entry: string; var UserName, Password: string);
var
  PipePos: Integer;
begin
  LogEntry('ParseUserEntry');
  PipePos := Pos('|', Entry);
  UserName := Copy(Entry, 1, PipePos - 1);
  // Windows stores the canonical account name without leading/trailing spaces
  // (SAM normalises them at creation), so the in-memory copy must match or every
  // later membership comparison fails even though the add itself succeeded
  // (RDPWrapKit_install_20261115-161928.log, user "Roblox 9 "). The password is
  // deliberately NOT trimmed: passwords may legitimately contain edge spaces.
  UserName := Trim(UserName);
  if Copy(UserName, 1, 1) = '+' then
    UserName := Copy(UserName, 2, Length(UserName));
  Password := Copy(Entry, PipePos + 1, Length(Entry));
  LogDebug('ParseUserEntry: user=' + UserName + ' hasPassword=' + BoolToStr(Password <> '') +
    ' wantsAdmin=' + BoolToStr(UserEntryWantsAdmin(Entry)));
  LogExit('ParseUserEntry');
end;

// Return a version of a pipe-delimited user entry with the password obscured
function MaskPasswordInEntry(const Entry: string): string;
var
  PipePos: Integer;
begin
  LogEntry('MaskPasswordInEntry');
  PipePos := Pos('|', Entry);
  if PipePos > 0 then
    Result := Copy(Entry, 1, PipePos) + '*****'
  else
    Result := Entry;
  LogExit('MaskPasswordInEntry');
end;

function PosFrom(const Needle, Haystack: string; const FromPos: Integer): Integer;
var
  i: Integer;
begin
  Result := 0;
  if (Needle = '') or (Haystack = '') or (FromPos < 1) or (FromPos > Length(Haystack)) then
    exit;
  for i := FromPos to Length(Haystack) - Length(Needle) + 1 do
  begin
    if Copy(Haystack, i, Length(Needle)) = Needle then
    begin
      Result := i;
      exit;
    end;
  end;
end;

// Mask common password flags in arbitrary command strings (e.g. -Password "..." or -Password ...)
function MaskPasswordsInString(const S: string): string;
var
  U: string;
  idx, p, startPos, endPos, SearchPos: Integer;
begin
  Result := S;
  U := UpperCase(Result);
  SearchPos := 1;
  idx := PosFrom('-PASSWORD', U, SearchPos);
  while idx > 0 do
  begin
    p := idx + Length('-PASSWORD');
    while (p <= Length(Result)) and ((Result[p] = ' ') or (Result[p] = '=') ) do
      Inc(p);
    if p > Length(Result) then
      Break;
    if Result[p] = '"' then
    begin
      startPos := p;
      endPos := startPos + 1;
      while (endPos <= Length(Result)) and (Result[endPos] <> '"') do
        Inc(endPos);
      if endPos > Length(Result) then
        endPos := Length(Result);
      Delete(Result, startPos, endPos - startPos + 1);
      Insert('"*****"', Result, startPos);
    end
    else
    begin
      endPos := p;
      while (endPos <= Length(Result)) and (Result[endPos] <> ' ') do
        Inc(endPos);
      Delete(Result, p, endPos - p);
      Insert('*****', Result, p);
    end;
    U := UpperCase(Result);
    SearchPos := idx + Length('-PASSWORD') + 1;
    idx := PosFrom('-PASSWORD', U, SearchPos);
  end;
end;

procedure NextArgRange(const S: string; var Cursor, StartPos, EndPos: Integer);
begin
  while (Cursor <= Length(S)) and (S[Cursor] = ' ') do
    Inc(Cursor);

  StartPos := Cursor;
  EndPos := 0;
  if Cursor > Length(S) then
    exit;

  if S[Cursor] = '"' then
  begin
    Inc(Cursor);
    while (Cursor <= Length(S)) and (S[Cursor] <> '"') do
      Inc(Cursor);
    if Cursor <= Length(S) then
      EndPos := Cursor
    else
      EndPos := Length(S);
    Inc(Cursor);
  end
  else
  begin
    while (Cursor <= Length(S)) and (S[Cursor] <> ' ') do
      Inc(Cursor);
    EndPos := Cursor - 1;
  end;
end;

function StripWrappingQuotes(const S: string): string;
begin
  Result := S;
  if (Length(Result) >= 2) and (Result[1] = '"') and (Result[Length(Result)] = '"') then
    Result := Copy(Result, 2, Length(Result) - 2);
end;

function MaskCommandForLog(const FileName, Params: string): string;
var
  Cur: Integer;
  A1Start, A1End, A2Start, A2End, A3Start, A3End: Integer;
  Arg1: string;
begin
  Result := MaskPasswordsInString(Params);

  if CompareText(FileName, 'net.exe') <> 0 then
    exit;

  Cur := 1;
  A1Start := 0; A1End := 0;
  A2Start := 0; A2End := 0;
  A3Start := 0; A3End := 0;

  NextArgRange(Result, Cur, A1Start, A1End);
  if (A1Start <= 0) or (A1End < A1Start) then
    exit;

  Arg1 := UpperCase(StripWrappingQuotes(Copy(Result, A1Start, A1End - A1Start + 1)));
  if Arg1 <> 'USER' then
    exit;

  NextArgRange(Result, Cur, A2Start, A2End); // username
  NextArgRange(Result, Cur, A3Start, A3End); // password
  if (A3Start > 0) and (A3End >= A3Start) then
  begin
    Delete(Result, A3Start, A3End - A3Start + 1);
    Insert('"*****"', Result, A3Start);
  end;
end;

// -----------------------------------------------------------------------------
// PATH CONSTRUCTION HELPERS
// -----------------------------------------------------------------------------

// Expand a filename under {tmp}
function TempFile(const FileName: string): string;
begin
  Result := ExpandConstant('{tmp}\' + FileName);
end;

// Return a token that is unique for the lifetime of this Setup process.
// Every helper that writes a temp file MUST include it in the file name: the
// watchdogs pump the message queue, so a helper can legitimately be entered again
// while a previous instance is still running. With fixed names the second child
// opened the file the first child still held, and Setup died with
// "Cannot open file ...\psout.txt. The process cannot access the file because it
// is being used by another process."
function NextTempToken: string;
begin
  Inc(TempFileSeq);
  Result := IntToStr(GetTickCount) + '_' + IntToStr(TempFileSeq);
end;

// -----------------------------------------------------------------------------
// POWERSHELL HOST RESOLUTION
// -----------------------------------------------------------------------------
// Resolves Windows PowerShell to an absolute path so that a shadowing
// powershell.exe (found earlier in the search order, e.g. next to the installer
// or on PATH) can never be used instead of the real Windows PowerShell host.
// A shadowing host is the classic reason why Microsoft.PowerShell.LocalAccounts
// cmdlets appear to be "missing" and every account operation fails.
function PSHost: string;
var
  Candidate: string;
begin
  if PowerShellHostPath <> '' then
  begin
    Result := PowerShellHostPath;
    exit;
  end;

  Candidate := ExpandConstant('{sys}\WindowsPowerShell\v1.0\powershell.exe');
  if not FileExists(Candidate) then
    Candidate := ExpandConstant('{win}\System32\WindowsPowerShell\v1.0\powershell.exe');
  if not FileExists(Candidate) then
    Candidate := 'powershell.exe';   // last resort: rely on the search path

  PowerShellHostPath := Candidate;
  Result := Candidate;
end;

// User name of the user who launched the installer, resolved from the session
// in which the launching process runs (UAC preserves the session, so this is
// the launcher, not the elevated admin account).  Returns '' on failure.
function GetInteractiveUserName: string;
var
  SessionId: DWORD;
  pBuf: PAnsiChar;
  Bytes: Cardinal;
begin
  Result := '';
  if not ProcessIdToSessionId(GetCurrentProcessId, SessionId) then
    exit;
  pBuf := '';
  Bytes := 0;
  if WTSQuerySessionInformation(0, SessionId, WTS_USERNAME, pBuf, Bytes) and (Bytes > 0) then
  begin
    Result := pBuf;
    WTSFreeMemory(pBuf);
  end;
end;

// Finds the SID (ProfileList subkey) whose ProfileImagePath leaf folder name
// matches the given user name.  Returns '' when no match is found.
function FindSidForUserName(const UserName: string): string;
var
  Subkeys: TArrayOfString;
  i: Integer;
  ProfilePath: string;
begin
  Result := '';
  if not RegGetSubkeyNames(HKLM, REG_PROFILE_LIST, Subkeys) then
    exit;
  for i := 0 to GetArrayLength(Subkeys) - 1 do
  begin
    if RegQueryStringValue(HKLM, REG_PROFILE_LIST + '\' + Subkeys[i], 'ProfileImagePath', ProfilePath) and
       (CompareText(ExtractFileName(ProfilePath), UserName) = 0) then
    begin
      Result := Subkeys[i];
      exit;
    end;
  end;
end;

// Profile root (e.g. "C:\Users\Alice") of the launcher, or '' on failure.
function GetInteractiveProfilePath: string;
var
  Sid: string;
  ProfilePath: string;
begin
  Result := '';
  Sid := FindSidForUserName(GetInteractiveUserName);
  if Sid = '' then
    exit;
  if RegQueryStringValue(HKLM, REG_PROFILE_LIST + '\' + Sid, 'ProfileImagePath', ProfilePath) then
    Result := ProfilePath;
end;

// Desktop folder of the user who launched the installer (OneDrive-redirected
// paths included).  Falls back to {userdesktop} when it cannot be resolved.
function GetInteractiveDesktop: string;
var
  UserName: string;
  Sid: string;
  DesktopPath: string;
  ProfilePath: string;
begin
  Result := ExpandConstant('{userdesktop}');
  UserName := GetInteractiveUserName;
  if UserName = '' then
    exit;
  Sid := FindSidForUserName(UserName);
  if Sid <> '' then
  begin
    // 'Shell Folders\Desktop' holds the resolved path (handles OneDrive redirection).
    if RegQueryStringValue(HKU, Sid + REG_SHELL_FOLDERS_SUFFIX, VAL_DESKTOP, DesktopPath) and
       (DesktopPath <> '') and (Pos('%', DesktopPath) = 0) then
    begin
      Result := DesktopPath;
      exit;
    end;
  end;
  ProfilePath := GetInteractiveProfilePath;
  if (ProfilePath <> '') and (DirExists(ProfilePath + '\Desktop')) then
    Result := ProfilePath + '\Desktop';
end;

// Local AppData folder of the launcher.  Falls back to {localappdata}.
function GetInteractiveLocalAppData: string;
var
  UserName: string;
  Sid: string;
  AppDataPath: string;
  ProfilePath: string;
begin
  Result := ExpandConstant('{localappdata}');
  UserName := GetInteractiveUserName;
  if UserName = '' then
    exit;
  Sid := FindSidForUserName(UserName);
  if Sid <> '' then
  begin
    if RegQueryStringValue(HKU, Sid + REG_SHELL_FOLDERS_SUFFIX, VAL_LOCAL_APP_DATA, AppDataPath) and
       (AppDataPath <> '') and (Pos('%', AppDataPath) = 0) then
    begin
      Result := AppDataPath;
      exit;
    end;
  end;
  ProfilePath := GetInteractiveProfilePath;
  if ProfilePath <> '' then
    Result := ProfilePath + '\AppData\Local';
end;

function EnsureDebugWorkDir: string;
var
  BaseDir: string;
begin
  LogEntry('EnsureDebugWorkDir');
  BaseDir := GetInteractiveLocalAppData + '\RDPWrapKit';
  if (not DirExists(BaseDir)) and (not CreateDir(BaseDir)) then
  begin
    LogWarn('Could not create debug work base directory: ' + BaseDir);
    Result := ExpandConstant('{tmp}');
    LogExit('EnsureDebugWorkDir');
    exit;
  end;

  Result := BaseDir + '\DebugLogs';
  if (not DirExists(Result)) and (not CreateDir(Result)) then
  begin
    LogWarn('Could not create debug work directory: ' + Result);
    Result := ExpandConstant('{tmp}');
    LogExit('EnsureDebugWorkDir');
    exit;
  end;

  LogDebug('Debug work directory ready: ' + Result);
  LogExit('EnsureDebugWorkDir');
end;

function DebugLogFile(const FileName: string): string;
begin
  LogEntry('DebugLogFile');
  Result := EnsureDebugWorkDir + '\' + FileName;
  LogExit('DebugLogFile');
end;

function BuildPowerShellFileArgs(const ScriptPath, ExtraParams: string; Hidden: Boolean): string; forward;
function GetPSOutput(const Command: string): string; forward;

// Create a filesystem-safe filename from an arbitrary string by replacing
// non-alphanumeric characters with underscores.
function SanitizeFileName(const S: string): string;
var
  i: Integer;
  c: Char;
begin
  Result := '';
  for i := 1 to Length(S) do
  begin
    c := S[i];
    if ((c >= 'a') and (c <= 'z')) or ((c >= 'A') and (c <= 'Z')) or ((c >= '0') and (c <= '9')) then
      Result := Result + c
    else
      Result := Result + '_';
  end;
end;

// Returns True if the given string is safe to use as a Windows filename (no invalid chars).
// Invalid Windows filename characters: < > : " / \ | ? *
function IsValidShortcutName(const Name: string): Boolean;
var
  i: Integer;
  c: Char;
begin
  Result := False;
  if Trim(Name) = '' then
    exit;
  for i := 1 to Length(Name) do
  begin
    c := Name[i];
    if (c = '<') or (c = '>') or (c = ':') or (c = '"') or
       (c = '/') or (c = '\') or (c = '|') or (c = '?') or (c = '*') then
      exit;
  end;
  Result := True;
end;

// Escape single quotes for use in PowerShell single-quoted literals
function PSSingleQuote(const S: string): string;
var
  i: Integer;
begin
  Result := '';
  for i := 1 to Length(S) do
  begin
    if S[i] = '''' then
      Result := Result + ''''''
    else
      Result := Result + S[i];
  end;
end;

// Build a safe named PowerShell argument using single-quoted values
function BuildPSNamedParam(const Name, Value: string): string;
var
  i: Integer;
  SafeName: string;
  Escaped: string;
  c: Char;
begin
  SafeName := '';
  for i := 1 to Length(Name) do
  begin
    c := Name[i];
    if ((c >= 'A') and (c <= 'Z')) or ((c >= 'a') and (c <= 'z')) or ((c >= '0') and (c <= '9')) then
      SafeName := SafeName + c;
  end;
  if SafeName = '' then
    SafeName := 'Param';
  Escaped := '';
  for i := 1 to Length(Value) do
  begin
    if Value[i] = '"' then
      Escaped := Escaped + '\"'
    else
      Escaped := Escaped + Value[i];
  end;
  Result := '-' + SafeName + ' "' + Escaped + '"';
end;

// Quote an argument for direct executable invocation (CreateProcess semantics)
function QuoteExeArg(const S: string): string;
var
  i: Integer;
  Escaped: string;
begin
  Escaped := '';
  for i := 1 to Length(S) do
  begin
    if S[i] = '"' then
      Escaped := Escaped + '\"'
    else
      Escaped := Escaped + S[i];
  end;
  Result := '"' + Escaped + '"';
end;

function BuildAddGroupMemberPowerShellScript(const GroupSid, GroupName, UserName, OutPath, SuccessTag: string): string;
begin
  Result :=
    'param([string]$GroupSid, [string]$GroupName, [string]$UserName, [string]$OutPath, [string]$SuccessTag)' + #13#10 +
    // Normalise the username exactly as Windows SAM stores it, so the WinNT
    // member path and every comparison use the canonical name.
    '$UserName = "$UserName".Trim()' + #13#10 +
    '$ErrorActionPreference = ''Stop''' + #13#10 +
    BuildPSStageInit(AccountStageTracePath) +
    'Set-RdpStage (''addgroup:start sid='' + $GroupSid + '' name='' + $GroupName + '' user='' + $UserName)' + #13#10 +
    'try {' + #13#10 +
    '  $computerName = $env:COMPUTERNAME' + #13#10 +
    // Resolve the group: the well-known SID first (pure .NET, no LocalAccounts
    // cmdlets), then the NAME the caller already knows about. Field log
    // 20261216-175950: "Remote Desktop Users" was present in the account's
    // properties while S-1-5-32-555 would not translate - that is what happens
    // when the group was created by name on an edition without the built-in
    // group, because it then owns a machine-local SID (S-1-5-21-...) which a
    // SID-only lookup can never resolve.
    '  $resolvedName = '''' ' + #13#10 +
    '  $resolvedBy = '''' ' + #13#10 +
    '  if ($GroupSid -ne '''') {' + #13#10 +
    '    Set-RdpStage (''addgroup:translate-sid '' + $GroupSid + '' (SID->NTAccount)'')' + #13#10 +
    '    try { $resolvedName = (New-Object System.Security.Principal.SecurityIdentifier($GroupSid)).Translate([System.Security.Principal.NTAccount]).Value.Split([char]92)[-1]; $resolvedBy = ''sid'' } catch { $resolvedName = '''' }' + #13#10 +
    '  }' + #13#10 +
    '  if (($resolvedName -eq '''') -and ($GroupName -ne '''')) {' + #13#10 +
    '    try {' + #13#10 +
    '      $candidate = [ADSI](''WinNT://'' + $computerName + ''/'' + $GroupName + '',group'')' + #13#10 +
    '      $null = $candidate.InvokeGet(''objectSid'')' + #13#10 +
    '      $resolvedName = $GroupName' + #13#10 +
    '      $resolvedBy = ''name''' + #13#10 +
    '    } catch { $resolvedName = '''' }' + #13#10 +
    '  }' + #13#10 +
    '  if ($resolvedName -eq '''') {' + #13#10 +
    // Keep the "could not be translated" wording: the caller uses it to tell a
    // missing group (skip silently) apart from a failed add (warn + net.exe).
    '    throw (''the group could not be resolved (sid='' + $GroupSid + '' name='' + $GroupName + ''): some or all identity references could not be translated'')' + #13#10 +
    '  }' + #13#10 +
    // Add the member through the WinNT provider and verify the add so a
    // silently ignored failure cannot slip through.
    '  Set-RdpStage (''addgroup:bind-group WinNT://'' + $computerName + ''/'' + $resolvedName)' + #13#10 +
    '  $group = [ADSI](''WinNT://'' + $computerName + ''/'' + $resolvedName + '',group'')' + #13#10 +
    '  $memberPath = ''WinNT://'' + $computerName + ''/'' + $UserName + '',user''' + #13#10 +
    '  $added = $false' + #13#10 +
    '  $addErr = '''' ' + #13#10 +
    '  Set-RdpStage (''addgroup:group.Add '' + $memberPath + '' (can block on SID resolution)'')' + #13#10 +
    '  try { $group.Add($memberPath); $added = $true } catch { $addErr = $_.Exception.Message }' + #13#10 +
    '  if (-not $added) {' + #13#10 +
    '    $isMember = $false' + #13#10 +
    '    try { foreach ($m in $group.Members()) { if (("$($m.Name)").Trim() -ieq $UserName) { $isMember = $true; break } } } catch { }' + #13#10 +
    '    if (-not $isMember) { throw (''could not add the account to '' + $resolvedName + '': '' + $addErr) }' + #13#10 +
    '  }' + #13#10 +
    '  @($SuccessTag, (''Group={0}'' -f $resolvedName), (''GroupSid={0}'' -f $GroupSid), (''GroupResolvedBy={0}'' -f $resolvedBy), (''User={0}'' -f $UserName)) | Out-File -FilePath $OutPath -Encoding UTF8' + #13#10 +
    '  exit 0' + #13#10 +
    '} catch {' + #13#10 +
    '  @(' + #13#10 +
    '    ''ADD_GROUP_FAIL'',' + #13#10 +
    '    (''GroupSid={0}'' -f $GroupSid),' + #13#10 +
    '    (''GroupName={0}'' -f $GroupName),' + #13#10 +
    '    (''Group={0}'' -f $resolvedName),' + #13#10 +
    '    (''GroupResolvedBy={0}'' -f $resolvedBy),' + #13#10 +
    '    (''User={0}'' -f $UserName),' + #13#10 +
    '    ''ExceptionType='' + $_.Exception.GetType().FullName,' + #13#10 +
    '    ''Message='' + $_.Exception.Message,' + #13#10 +
    '    ''HResult='' + $_.Exception.HResult,' + #13#10 +
    '    ''CategoryInfo='' + $_.CategoryInfo.ToString(),' + #13#10 +
    '    ''FullyQualifiedErrorId='' + $_.FullyQualifiedErrorId,' + #13#10 +
    '    ''StackTrace:'',' + #13#10 +
    '    ($_ | Out-String)' + #13#10 +
    '  ) | Out-File -FilePath $OutPath -Encoding UTF8' + #13#10 +
    '  exit 1' + #13#10 +
    '}';
end;

function ValidateGroupMembership(const GroupName, UserName: string): Boolean;
var
  OutText: string;
  ResultCode: Integer;
  Lines: TStringList;
  i: Integer;
  Line: string;
  BackslashPos: Integer;
  MemberName: string;
  InList: Boolean;
begin
  LogEntry('ValidateGroupMembership');
  Result := False;

  // Preferred check: ADSI / WinNT provider. Works on every Windows edition and
  // does not depend on the Microsoft.PowerShell.LocalAccounts cmdlets.
  if ValidateGroupMembershipADSI(GroupName, UserName) then
  begin
    Result := True;
    LogExit('ValidateGroupMembership');
    exit;
  end;

  // Fallback listing through the watchdog: "net localgroup" is the very command
  // that froze the installer in RDPWrapKit_install_20261031-183924.log, so it is
  // bounded here as well.
  OutText := RunCmdCaptureText('net.exe localgroup ' + QuoteExeArg(GroupName),
    'grpmembers_' + SanitizeFileName(GroupName), PS_TIMEOUT_NET, ResultCode);

  if OutText = '' then
  begin
    LogDebug('ValidateGroupMembership: net.exe produced no output for ' + GroupName +
      ' (exit=' + IntToStr(ResultCode) + ')');
    LogExit('ValidateGroupMembership');
    exit;
  end;

  Lines := TStringList.Create;
  try
    Lines.Text := OutText;
    InList := False;
    for i := 0 to Lines.Count - 1 do
    begin
      Line := Trim(Lines[i]);
      if not InList then
      begin
        if (Length(Line) > 0) and (Line[1] = '-') then
          InList := True;
        continue;
      end;
      if Line = '' then
        continue;
      BackslashPos := Pos('\', Line);
      if BackslashPos > 0 then
        MemberName := Copy(Line, BackslashPos + 1, MaxInt)
      else
        MemberName := Line;
      // Both sides are trimmed: MemberName comes from a trimmed output line, and
      // UserName is trimmed here as defence in depth against untrimmed callers.
      if CompareText(MemberName, Trim(UserName)) = 0 then
      begin
        Result := True;
        break;
      end;
    end;
  finally
    Lines.Free;
  end;
  LogDebug('ValidateGroupMembership: group=' + GroupName + ' user=' + UserName + ' result=' + BoolToStr(Result));
  LogExit('ValidateGroupMembership');
end;

// -----------------------------------------------------------------------------
// LAUNCHER ADMINISTRATOR CHECK
// -----------------------------------------------------------------------------
// RDPWrapKit always runs elevated, so the process token is always an
// administrator's.  The meaningful question is whether the user who LAUNCHED
// the installer belongs to the local Administrators group: when UAC elevates to
// a DIFFERENT admin account, the saved RDP password (a DPAPI blob) is bound to
// that admin, so auto-login will not work for the launcher's account.
//
// The verdict is computed once and cached.  When the launcher cannot be
// resolved we report True so the advisory is never shown spuriously.
//
// Diagnostics: the resolved launcher name, the localized Administrators group
// name and the resulting verdict are written to the main installer log via
// WriteInstallerLog (search for "Launcher admin check").
function IsLauncherAdministrator(): Boolean;
var
  LauncherName: string;
  AdminGroupName: string;
begin
  if LauncherAdminChecked then
  begin
    Result := LauncherIsAdmin;
    exit;
  end;

  // Default to administrator so we never nag when detection is impossible.
  Result := True;
  LauncherAdminChecked := True;
  LauncherIsAdmin := True;

  LauncherName := GetInteractiveUserName;
  if LauncherName = '' then
  begin
    WriteInstallerLog('Launcher admin check: could not resolve the interactive user; assuming administrator (advisory skipped)');
    exit;
  end;

  AdminGroupName := GetLocalizedGroupName('S-1-5-32-544', 'Administrators');

  // Fast path (no child process at all): compare the account owning this elevated
  // process with the account that launched it. When they are the same account, the
  // elevated Administrator token this process already holds proves the launcher is
  // an administrator, so no group enumeration is required. Both the SID lookup and
  // the token check are in-process Win32 calls (microseconds).
  if CompareText(WinGetCurrentUserName, LauncherName) = 0 then
  begin
    Result := TokenContainsSid('S-1-5-32-544');
    LauncherIsAdmin := Result;
    if Result then
      WriteInstallerLog('Launcher admin check: user=' + LauncherName +
                        ' isAdmin=True (elevated token, no group lookup needed) -> advisory page skipped')
    else
      WriteInstallerLog('Launcher admin check: user=' + LauncherName +
                        ' isAdmin=False (token check) -> advisory page shown');
    exit;
  end;

  // Slow path: Setup is elevated with a DIFFERENT administrator's credentials
  // ("Run as different user"), so the launcher's own membership has to be checked.
  WriteInstallerLog('Launcher admin check: elevated as a different account; checking group membership of ' + LauncherName);
  Result := ValidateGroupMembership(AdminGroupName, LauncherName);
  LauncherIsAdmin := Result;
  if Result then
    WriteInstallerLog('Launcher admin check: user=' + LauncherName + ' group=' + AdminGroupName +
                      ' isAdmin=True -> advisory page skipped')
  else
    WriteInstallerLog('Launcher admin check: user=' + LauncherName + ' group=' + AdminGroupName +
                      ' isAdmin=False -> advisory page shown');
end;

// Opens the classic "User Accounts" dialog (netplwiz.exe).
// On 64-bit Windows a 32-bit installer must use {sysnative}: {sys} would point
// at SysWOW64, where netplwiz.exe does not exist.
procedure OpenUserAccounts(Sender: TObject);
var
  NetPlWizPath: string;
  ResultCode: Integer;
begin
  if IsWin64 then
    NetPlWizPath := ExpandConstant('{sysnative}\netplwiz.exe')
  else
    NetPlWizPath := ExpandConstant('{sys}\netplwiz.exe');

  if not FileExists(NetPlWizPath) then
    NetPlWizPath := 'netplwiz.exe';

  if not ShellExec('open', NetPlWizPath, '', '', SW_SHOWNORMAL, ewNoWait, ResultCode) then
    MsgBox('Could not open User Accounts automatically.' + #13#10#13#10 +
           'To open it manually: press Windows key + R, type "netplwiz", and press Enter.',
           mbError, MB_OK);
end;

// "Close Setup" on the administrator advisory: exit the installer so the user
// can promote their account and run setup again.
procedure OnAdminWarningCloseClick(Sender: TObject);
begin
  LogInfo('Administrator advisory: user chose Close Setup');
  // WizardForm.Close() is a no-op in this build, so invoke the wizard's own
  // Cancel handler instead; that exits Setup through the normal path.
  WizardForm.CancelButton.Visible := True;
  WizardForm.CancelButton.OnClick(WizardForm.CancelButton);
end;

// "Continue Anyway" on the administrator advisory: proceed into the wizard.
procedure OnAdminWarningContinueClick(Sender: TObject);
begin
  LogInfo('Administrator advisory: user chose Continue Anyway');
  WizardForm.NextButton.OnClick(WizardForm.NextButton);
end;

// Verify file is authenticode-signed by Microsoft Corporation.
//
// The check is MANDATORY before executing a downloaded installer. It runs in
// RdpWrapKitHelper.exe (already extracted to {tmp} by InitializeWizard), whose
// --verify verb calls WinVerifyTrust in-process, so no script host is spawned on
// every download check. The reported keys are unchanged so existing
// troubleshooting notes still apply.
function IsSignedByMicrosoftCorporation(const FilePath: string): Boolean;
var
  OutText: string;
  RC: Integer;
  OpTick: Cardinal;
  ExePath: string;
begin
  LogEntry('IsSignedByMicrosoftCorporation');
  OpTick := GetTickCount;
  LogSectionHeader('SIGNATURE VALIDATION');
  LogKeyValue('File', FilePath);

  ExePath := ExpandConstant('{tmp}\' + HELPER_EXE);
  if not FileExists(ExePath) then
  begin
    // Fail closed: without the verifier nothing may be executed.
    LogWarn('Signature verdict: ' + HELPER_EXE + ' missing at ' + ExePath +
      ', publisher validation cannot run');
    LogAudit('signer-op', 'verify', FilePath, 'signer-missing', 'required-publisher-check');
    Result := False;
    LogExit('IsSignedByMicrosoftCorporation');
    exit;
  end;

  RC := -1;
  OutText := RunCmdCaptureText('"' + ExePath + '" --verify "' + FilePath + '"',
    'verify_' + ExtractFileName(FilePath), PS_TIMEOUT_SIGN, RC);
  LogDebug('Signature details: ' + OutText);

  Result := Pos('|RESULT=OK', UpperCase(Trim(OutText))) > 0;
  if Result then
  begin
    LogInfo('Signature verdict: Microsoft publisher validation passed [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
    LogAudit('signer-op', 'verify', FilePath, 'trusted-publisher', 'required-publisher-check');
  end
  else
  begin
    LogWarn('Signature verdict: Microsoft publisher validation failed (exit=' + IntToStr(RC) +
      ') [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
    LogAudit('signer-op', 'verify', FilePath, 'not-trusted-publisher', 'required-publisher-check');
  end;
  LogExit('IsSignedByMicrosoftCorporation');
end;

// Resolve mstsc.exe path dynamically
function GetMstscPath: string;
begin
  Result := ExpandConstant('{sys}\mstsc.exe');
  if not FileExists(Result) then
    Result := '';
end;

function ValidateRdpPortInput(const PortText: string; var PortValue: Integer; var ErrorText: string): Boolean;
var
  i: Integer;
  CleanText: string;
begin
  Result := False;
  PortValue := 0;
  ErrorText := '';
  CleanText := Trim(PortText);

  if CleanText = '' then
  begin
    ErrorText := 'RDP Port is required.';
    exit;
  end;

  for i := 1 to Length(CleanText) do
  begin
    if (CleanText[i] < '0') or (CleanText[i] > '9') then
    begin
      ErrorText := 'RDP Port must contain digits only.';
      exit;
    end;
  end;

  PortValue := StrToIntDef(CleanText, 0);
  if (PortValue < 1) or (PortValue > 65535) then
  begin
    ErrorText := 'RDP Port must be between 1 and 65535.';
    exit;
  end;

  Result := True;
end;

// -----------------------------------------------------------------------------
// POWERSHELL EXECUTION HELPERS
// -----------------------------------------------------------------------------

// Encode a Pascal string as UTF-16LE base64 for use with PowerShell -EncodedCommand.
// Inno Setup strings are UCS-2/UTF-16LE internally, so each Char is two bytes.
function PSBase64Encode(const S: string): string;
var
  Table: string;
  Bytes: array of Byte;
  n, i, b0, b1, b2: Integer;
begin
  Table := 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
  n := Length(S) * 2;
  SetLength(Bytes, n);
  for i := 0 to Length(S) - 1 do
  begin
    Bytes[i * 2]     := Ord(S[i + 1]) and $FF;
    Bytes[i * 2 + 1] := (Ord(S[i + 1]) shr 8) and $FF;
  end;
  Result := '';
  i := 0;
  while i < n do
  begin
    b0 := Bytes[i];
    if i + 1 < n then b1 := Bytes[i + 1] else b1 := 0;
    if i + 2 < n then b2 := Bytes[i + 2] else b2 := 0;
    Result := Result + Table[(b0 shr 2) + 1];
    Result := Result + Table[((b0 and 3) shl 4) or (b1 shr 4) + 1];
    if i + 1 < n then
      Result := Result + Table[((b1 and $F) shl 2) or (b2 shr 6) + 1]
    else
      Result := Result + '=';
    if i + 2 < n then
      Result := Result + Table[(b2 and $3F) + 1]
    else
      Result := Result + '=';
    i := i + 3;
  end;
end;

// Build PowerShell -Command args
function BuildPowerShellArgs(const Command: string; Hidden: Boolean): string;
begin
  if Hidden then
    Result := PS_ARGS_HIDDEN + ' -Command "' + Command + '"'
  else
    Result := PS_ARGS_BASE + ' -Command "' + Command + '"';
end;

// Build PowerShell -File args (with optional extra params)
function BuildPowerShellFileArgs(const ScriptPath, ExtraParams: string; Hidden: Boolean): string;
var
  BaseArgs: string;
  CleanExtra: string;
begin
  if Hidden then
    BaseArgs := PS_ARGS_HIDDEN
  else
    BaseArgs := PS_ARGS_BASE;

  CleanExtra := Trim(ExtraParams);
  if CleanExtra <> '' then
    Result := BaseArgs + ' -File "' + ScriptPath + '" ' + CleanExtra
  else
    Result := BaseArgs + ' -File "' + ScriptPath + '"';
end;

function ExecPowerShellHidden(const Command: string; var ResultCode: Integer): Boolean;
var
  PSArgs: string;
  OpTick: Cardinal;
begin
  LogEntry('ExecPowerShellHidden');
  OpTick := GetTickCount;
  PSArgs := BuildPowerShellArgs(Command, True);
  // Log command and run (mask any embedded passwords)
  LogDebug('PowerShell Hidden: ' + MaskPasswordsInString(PSArgs));
  Result := Exec(PSHost, PSArgs, '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
  LogDebug('PowerShell exitcode=' + IntToStr(ResultCode) + ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  LogExit('ExecPowerShellHidden');
end;

// -----------------------------------------------------------------------------
// PROCESS WATCHDOG HELPERS (hard timeouts for child processes)
// -----------------------------------------------------------------------------
// Exec(..., ewWaitUntilTerminated) blocks the installer until the child exits.
// When a child wedges - a hung PowerShell cmdlet, a crypt32/CNG call waiting on a
// stopped cryptographic service, a certificate-store provider that never answers -
// the wizard simply never progresses and the user sees a frozen "Create user"
// step. That is what RDPWrapKit_install_20261031-180239.log shows (stops inside
// ExecPSCaptureAll) and what RDPWrapKit_install_20261031-183924.log shows again
// (stops inside RunNetHiddenCapture on "net localgroup").
//
// HARD-WON LESSON, do not regress this:
//   Exec(..., ewNoWait, ResultCode) does NOT give a usable process ID on this
//   Inno Setup. Every call in RDPWrapKit_install_20261031-183924.log reports the
//   same "PID=259" - 259 is STILL_ACTIVE, i.e. the value of the exit-code slot,
//   not a pid. Any watchdog that polls the process it *thinks* it started either
//   declares the child dead within ~1 s (losing its output - exactly how the
//   capability probe silently produced nothing in that log) or waits forever.
//
// Completion is therefore detected ONLY through files the child writes itself:
//   * MarkerPath : written by the child as its very last action (completion + rc)
//   * PidPath    : written by the child as its very FIRST action (the real $PID,
//                  used only to kill a child that exceeds its timeout)
// cmd.exe children (net.exe, sc.exe, RdpWrapKitHelper.exe) instead use the trailing
// "call echo %^ERRORLEVEL%> marker" idiom, and are killed by image name.
// When a limit is exceeded the child is force-terminated, so nothing can keep the
// installer (or the wizard) hostage.

function ResolveSystemExe(const FileName: string): string;
begin
  Result := ExpandConstant('{sys}\' + FileName);
  if not FileExists(Result) then
    Result := ExpandConstant('{win}\System32\' + FileName);
  if not FileExists(Result) then
    Result := FileName;
end;

// Read a whole text file, returning '' when it cannot be read.
function ReadTextFileSafe(const FilePath: string): string;
var
  SL: TStringList;
begin
  Result := '';
  if not FileExists(FilePath) then
    exit;
  SL := TStringList.Create;
  try
    try
      SL.LoadFromFile(FilePath);
      Result := SL.Text;
    except
      Result := '';
    end;
  finally
    SL.Free;
  end;
end;

// -----------------------------------------------------------------------------
// RESPONSIVE UI SYNCHRONIZATION HELPERS
// -----------------------------------------------------------------------------
// Pump all pending Windows messages for the current thread so the installer UI
// remains fully responsive (movable, repaintable, hoverable) during long operations.
procedure PumpMessages;
var
  Msg: TMsgBuf;
  Dispatched: Integer;
begin
  Dispatched := 0;
  while PeekMessage(Msg, 0, 0, 0, PM_REMOVE) do
  begin
    // Never let a self-feeding message flood (paint/input storms) keep us here:
    // the caller is waiting on a deadline, so return and let it re-enter later.
    Inc(Dispatched);
    if Dispatched > 256 then
      break;
    // WM_QUIT: stop pumping. Do NOT PostQuitMessage it back onto the queue - that
    // would make Inno Setup's own VCL loop see WM_QUIT and tear the wizard down
    // (which is exactly what an "empty" wizard window looks like).
    if Msg.message = WM_QUIT then
      break;
    TranslateMessage(Msg);
    DispatchMessage(Msg);
  end;
end;

// Wait for a specified number of milliseconds without blocking the UI thread.
// MsgWaitForMultipleObjects wakes immediately whenever new input messages arrive,
// so window movements and repaints feel completely instantaneous.
procedure WaitWithUI(Ms: Integer);
var
  StartTick, Elapsed, Remaining, WaitTime, WaitRes: Cardinal;
  DummyHandle: Cardinal;
begin
  if Ms <= 0 then
  begin
    PumpMessages;
    exit;
  end;
  StartTick := GetTickCount;
  DummyHandle := 0;
  repeat
    PumpMessages;
    Elapsed := GetTickCount - StartTick;
    if Elapsed >= Cardinal(Ms) then
      break;
    Remaining := Cardinal(Ms) - Elapsed;
    if Remaining > 50 then
      WaitTime := 50
    else
      WaitTime := Remaining;
    WaitRes := MsgWaitForMultipleObjects(0, DummyHandle, False, WaitTime, QS_ALLINPUT);
    PumpMessages;
  until (GetTickCount - StartTick) >= Cardinal(Ms);
end;

// Is the given process ID still running? Uses OpenProcess/GetExitCodeProcess with
// PROCESS_QUERY_LIMITED_INFORMATION for instantaneous checks without spawning
// helper processes (which previously caused 1s stalls per check).
function IsProcessAlive(Pid: Integer): Boolean;
var
  hProc: Cardinal;
  ExitCode: DWORD;
begin
  Result := False;
  if Pid <= 0 then
    exit;

  hProc := OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, DWORD(Pid));
  if hProc <> 0 then
  begin
    try
      ExitCode := 0;
      if GetExitCodeProcess(hProc, ExitCode) then
        Result := (ExitCode = STILL_ACTIVE);
    finally
      CloseHandle(hProc);
    end;
  end;
end;

// Force-terminate a process tree and confirm that it is really gone.
//
// The API path is tried FIRST: TerminateProcess against the exact PIDs we
// started spawns no process, so it produces none of the "taskkill /F /T"
// telemetry that process-termination detection (T1489) keys on. taskkill is
// kept only as a last resort - when the child was launched through an
// intermediary we cannot see, or when the API call is denied - and that branch
// logs an explicit warning and audit record so the escalation is visible.
function KillProcessTree(Pid: Integer): Boolean;
var
  RC: Integer;
  StartTick: Cardinal;
  ElapsedMs: Int64;
begin
  Result := False;
  if Pid <= 0 then
    exit;

  LogWarn('KillProcessTree: terminating process tree PID=' + IntToStr(Pid));
  LogAudit('process-terminate', 'kill-tree', 'PID=' + IntToStr(Pid), 'requested', 'watchdog-timeout');
  TerminateProcessTreeByPid(Pid);

  StartTick := GetTickCount;
  repeat
    if not IsProcessAlive(Pid) then
    begin
      LogInfo('KillProcessTree: PID ' + IntToStr(Pid) + ' terminated after ' + IntToStr(GetTickCount - StartTick) + 'ms');
      LogAudit('process-terminate', 'kill-tree', 'PID=' + IntToStr(Pid), 'terminated', 'watchdog-timeout');
      Result := True;
      exit;
    end;
    ElapsedMs := GetTickCount - StartTick;
    if ElapsedMs >= PS_KILL_GRACE then
      break;
    WaitWithUI(200);
  until False;

  // Last resort only. Reaching this line means the PID-scoped API kill failed.
  LogWarn('KillProcessTree: API termination did not confirm, falling back to taskkill /F /T');
  Exec(ResolveSystemExe('taskkill.exe'), '/F /T /PID ' + IntToStr(Pid), '', SW_HIDE, ewWaitUntilTerminated, RC);
  WaitWithUI(300);
  if IsProcessAlive(Pid) then
  begin
    LogError('KillProcessTree: PID ' + IntToStr(Pid) + ' is STILL alive after taskkill /F /T');
    LogAudit('process-terminate', 'kill-tree', 'PID=' + IntToStr(Pid), 'still-alive', 'watchdog-timeout');
  end
  else
  begin
    Result := True;
    LogAudit('process-terminate', 'kill-tree', 'PID=' + IntToStr(Pid), 'terminated-via-taskkill', 'watchdog-timeout');
  end;
end;

// Force-terminate every process with the given image name. Only used when the
// child never reported a PID (cmd.exe children such as net.exe, sc.exe and
// RdpWrapKitHelper.exe), so that a wedged command can still be stopped.
procedure KillProcessImage(const ImageName: string);
var
  RC: Integer;
begin
  if ImageName = '' then
    exit;
  // Never kill all cmd.exe processes: that could take down unrelated shells the
  // user has open. The cmd.exe wrapper is left to finish on its own.
  if CompareText(ImageName, 'cmd.exe') = 0 then
  begin
    LogWarn('KillProcessImage: refusing to kill every cmd.exe on the system');
    exit;
  end;
  LogWarn('KillProcessImage: taskkill /F /IM ' + ImageName);
  Exec(ResolveSystemExe('taskkill.exe'), '/F /IM ' + ImageName, '', SW_HIDE,
    ewWaitUntilTerminated, RC);
end;

// Derive the executable image name from a command line (used for the kill-by-image
// fallback). "C:\x\Tool.exe" "file" -> Tool.exe ; net.exe localgroup "G" -> net.exe
// NOTE: only a quote in the FIRST position means the executable path is quoted -
// later quotes belong to arguments (a quoted group name used to be mistaken for
// the executable, which made the timeout kill a no-op).
function ImageNameFromCmdLine(const CmdLine: string): string;
var
  P1, P2: Integer;
begin
  Result := '';
  if Pos('"', CmdLine) = 1 then
  begin
    P1 := 1;
    P2 := Pos('"', Copy(CmdLine, 2, Length(CmdLine)));
    if P2 > 0 then
      Result := ExtractFileName(Copy(CmdLine, 2, P2 - 1))
    else
      Result := ExtractFileName(Copy(CmdLine, 2, Length(CmdLine)));
  end
  else
    Result := ExtractFileName(Copy(CmdLine, 1, Pos(' ', CmdLine + ' ') - 1));
  if (Result <> '') and (Pos('.', Result) = 0) then
    Result := Result + '.exe';
end;

// Wait for a child to confirm completion, with a hard wall-clock timeout.
// Completion is detected ONLY through files the child writes itself (see the
// comment block above): MarkerPath as the last action, PidPath as the first.
// Returns True when the child finished (marker present, or the process is gone),
// False when the timeout expired and the child was force-terminated.
function WaitForChildCompletion(const MarkerPath, PidPath, KillImage, Tag: string;
  TimeoutMs: Integer; var ChildPidOut: Integer; var TimedOut: Boolean): Boolean;
var
  StartTick, LastAliveCheck, LastHeartbeat: Cardinal;
  ElapsedMs, SinceAliveCheck, SinceHeartbeat: Int64;
  PidText: string;
  PidWarned, ChildGone, StartFailed: Boolean;
begin
  Result := False;
  TimedOut := False;
  ChildPidOut := -1;
  PidWarned := False;
  ChildGone := False;
  StartFailed := False;
  StartTick := GetTickCount;
  LastAliveCheck := StartTick;
  LastHeartbeat := StartTick;

  repeat
    if (MarkerPath <> '') and FileExists(MarkerPath) then
    begin
      Result := True;
      break;
    end;

    // Learn the child's own PID as soon as it reports it.
    if (PidPath <> '') and (ChildPidOut <= 0) and FileExists(PidPath) then
    begin
      PidText := Trim(ReadTextFileSafe(PidPath));
      ChildPidOut := StrToIntDef(PidText, -1);
      if ChildPidOut > 0 then
        LogDebug('WaitForChildCompletion[' + Tag + ']: child self-reported PID=' + IntToStr(ChildPidOut));
    end;

    ElapsedMs := GetTickCount - StartTick;
    if ElapsedMs >= TimeoutMs then
    begin
      TimedOut := True;
      break;
    end;

    // The aliveness check is only meaningful once a real pid is known.
    SinceAliveCheck := GetTickCount - LastAliveCheck;
    if (ChildPidOut > 0) and (SinceAliveCheck >= PS_ALIVE_INTERVAL) then
    begin
      LastAliveCheck := GetTickCount;
      if not IsProcessAlive(ChildPidOut) then
      begin
        // Confirm the miss before trusting it.
        WaitWithUI(300);
        if (MarkerPath <> '') and FileExists(MarkerPath) then
        begin
          Result := True;
          break;
        end;
        if not IsProcessAlive(ChildPidOut) then
        begin
          ChildGone := True;
          Result := True;
          break;
        end;
      end;
    end;

    if (PidPath <> '') and (ChildPidOut <= 0) and (not PidWarned) and (ElapsedMs >= 20000) then
    begin
      PidWarned := True;
      LogWarn('WaitForChildCompletion[' + Tag + ']: child has not reported a PID after ' +
        IntToStr(ElapsedMs) + 'ms');
    end;

    // A PowerShell child normally reports its PID within a second or two. If it
    // never does, the host itself failed to start - do not burn the whole timeout.
    if (PidPath <> '') and (ChildPidOut <= 0) and (ElapsedMs >= PS_START_TIMEOUT) then
    begin
      StartFailed := True;
      break;
    end;

    SinceHeartbeat := GetTickCount - LastHeartbeat;
    if SinceHeartbeat >= PS_HEARTBEAT_INTERVAL then
    begin
      LastHeartbeat := GetTickCount;
      LogDebug('WaitForChildCompletion[' + Tag + ']: still waiting | elapsed=' + IntToStr(ElapsedMs) +
        'ms | childPid=' + IntToStr(ChildPidOut) +
        ' | markerPresent=' + BoolToStr((MarkerPath <> '') and FileExists(MarkerPath)));
    end;

    WaitWithUI(PS_POLL_INTERVAL);
  until False;

  if TimedOut then
  begin
    LogError('WaitForChildCompletion[' + Tag + ']: TIMEOUT after ' + IntToStr(GetTickCount - StartTick) +
      'ms (limit ' + IntToStr(TimeoutMs) + 'ms) - terminating the child');
    if ChildPidOut > 0 then
      KillProcessTree(ChildPidOut)
    else if KillImage <> '' then
      KillProcessImage(KillImage)
    else
      LogError('WaitForChildCompletion[' + Tag + ']: no PID and no image name - the child could not be killed');
  end
  else if StartFailed then
  begin
    LogError('WaitForChildCompletion[' + Tag + ']: the child never reported a PID within ' +
      IntToStr(GetTickCount - StartTick) + 'ms - assuming it failed to start');
    // Start-failure diagnostics (field log 20261118-201326: every tracked
    // PowerShell child on one machine reported no PID within 30s while cmd.exe
    // children ran fine, and the log could not say whether the host died
    // instantly (AV kill) or was alive but stuck (policy hang)). The process
    // snapshot answers that question in microseconds, in-process.
    if (KillImage = '') and (Pos('.ps1', PidPath) > 0) then
    begin
      if IsProcessRunningByName('powershell.exe') then
        LogWarn('WaitForChildCompletion[' + Tag + ']: DIAGNOSTIC - a powershell.exe process IS running ' +
          'but never reported its PID: the host is alive but stuck (policy/profile hang, ' +
          'or it is being suspended by security software). Check Event Viewer for PowerShell/AV entries.')
      else
        LogWarn('WaitForChildCompletion[' + Tag + ']: DIAGNOSTIC - NO powershell.exe process exists: ' +
          'the host died before executing any script code (killed on launch by antivirus/EDR, ' +
          'or the host itself is broken). Check the AV quarantine and Application event log.')
    end;
    // A host that never reported its PID can still be alive. Terminate it before
    // returning: an orphaned child keeps the helper's output file open, which used
    // to leak into the next query and end in a "file in use" runtime error.
    if KillImage <> '' then
      KillProcessImage(KillImage)
    else
      LogWarn('WaitForChildCompletion[' + Tag + ']: no image name to kill by - an orphaned child ' +
        '(if any) exits on its own; temp files are per-call unique, so it cannot disturb later queries');
    Result := True;
  end
  else if ChildGone then
    LogWarn('WaitForChildCompletion[' + Tag + ']: child exited without writing its completion marker ' +
      '(it probably used "exit"); exit code unavailable');

  LogDebug('WaitForChildCompletion[' + Tag + ']: finished=' + BoolToStr(Result) +
    ' timedOut=' + BoolToStr(TimedOut) + ' childGone=' + BoolToStr(ChildGone) +
    ' [DURATION:' + IntToStr(GetTickCount - StartTick) + 'ms]');
end;

// Build a PowerShell script that reports its own PID first, runs Body, and always
// writes the completion marker last. Body is raw PowerShell code.
function BuildTrackedPSScript(const Body, MarkerPath, PidPath, ErrorOutPath: string): string;
begin
  Result :=
    'Set-Content -LiteralPath ''' + PidPath + ''' -Value $PID -Encoding ASCII -Force' + #13#10 +
    '$rdpRc = 0' + #13#10 +
    'try {' + #13#10 +
    Body + #13#10 +
    '} catch {' + #13#10 +
    '  $rdpRc = 1';
  if ErrorOutPath <> '' then
    Result := Result + #13#10 +
      '  try { (''ERROR: '' + $_.Exception.Message) | Out-File -Encoding UTF8 -Append ''' +
      ErrorOutPath + ''' -Force } catch { }';
  Result := Result + #13#10 +
    '}' + #13#10 +
    'Set-Content -LiteralPath ''' + MarkerPath + ''' -Value $rdpRc -Encoding ASCII -Force' + #13#10;
end;

// True for the tag values that identify an ADSI account/group *mutation* script
// (as opposed to a read-only probe). Only those set AdsiHangDetected on a
// watchdog timeout: the read-only probes finish in seconds even on the machine
// whose account writes hang (field log 20261225-184105), so a read-only timeout
// does not prove that the write path is broken.
function IsAccountMutationTag(const Tag: string): Boolean;
begin
  Result := (Pos('CreateLocalUserViaADSI', Tag) > 0) or
            (Pos('AddUserToGroupViaADSI', Tag) > 0) or
            (Pos('DeleteLocalUserViaADSI', Tag) > 0) or
            (Pos('SetLocalUserEnabledViaADSI', Tag) > 0);
end;

// Launch PowerShell on a generated .ps1 and wait for it under the watchdog.
// The script reports its own PID and writes MarkerPath when it is done.
function ExecPSScriptTracked(const ScriptPath, PSParams, MarkerPath, PidPath, Tag: string;
  TimeoutMs: Integer; var ExitCodeOut: Integer; var TimedOut: Boolean): Boolean;
var
  StartTick: Cardinal;
  LaunchRc: Integer;
  ChildPid: Integer;
  MarkerText: string;
begin
  LogEntry('ExecPSScriptTracked');
  StartTick := GetTickCount;
  ExitCodeOut := -1;
  TimedOut := False;
  ImportAndDeleteTempFile(MarkerPath, 'ExecPSScriptTracked stale marker');
  ImportAndDeleteTempFile(PidPath, 'ExecPSScriptTracked stale pid');

  LogDebug('ExecPSScriptTracked[' + Tag + ']: script=' + ScriptPath +
    ' | timeout=' + IntToStr(TimeoutMs) + 'ms' +
    ' | args=' + MaskPasswordsInString(PSParams));
  // NOTE: the value Exec puts in LaunchRc is deliberately ignored - it is not a
  // usable pid (see the watchdog comment block).
  LaunchRc := 0;
  if not Exec(PSHost, BuildPowerShellFileArgs(ScriptPath, PSParams, True), '', SW_HIDE, ewNoWait, LaunchRc) then
  begin
    LogError('ExecPSScriptTracked[' + Tag + ']: could not start PowerShell at ' + PSHost);
    ImportAndDeleteTempFile(MarkerPath, 'ExecPSScriptTracked launch failure marker');
    ImportAndDeleteTempFile(PidPath, 'ExecPSScriptTracked launch failure pid');
    LogExit('ExecPSScriptTracked');
    exit;
  end;

  ChildPid := -1;
  Result := WaitForChildCompletion(MarkerPath, PidPath, '', Tag, TimeoutMs, ChildPid, TimedOut);

  if FileExists(MarkerPath) then
  begin
    MarkerText := Trim(ReadTextFileSafe(MarkerPath));
    ExitCodeOut := StrToIntDef(MarkerText, -1);
  end;
  ImportAndDeleteTempFile(MarkerPath, 'ExecPSScriptTracked completion marker');
  ImportAndDeleteTempFile(PidPath, 'ExecPSScriptTracked pid');

  if TimedOut then
    ExitCodeOut := -1;
  LogDebug('ExecPSScriptTracked[' + Tag + ']: exit=' + IntToStr(ExitCodeOut) +
    ' finished=' + BoolToStr(Result) + ' timedOut=' + BoolToStr(TimedOut) +
    ' [DURATION:' + IntToStr(GetTickCount - StartTick) + 'ms]');
  LogExit('ExecPSScriptTracked');
end;

// Run a generated PowerShell script (invoked with -File) under the watchdog.
// The account/group scripts cannot be changed to report a PID, so a tiny runner
// script is generated for them: it reports $PID, invokes the target with exactly
// the named parameters the installer already builds, and writes the completion
// marker. Those scripts report their real outcome through their own output file,
// so the exit code is informational only (and -1 when the script calls "exit").
function RunPSFileTimed(const ScriptPath, PSParams, Tag: string; TimeoutMs: Integer;
  var ResultCode: Integer): Boolean;
var
  OpTick: Cardinal;
  TimedOut: Boolean;
  RunnerPath, MarkerPath, PidPath, ErrPath, Body, CleanParams: string;
begin
  LogEntry('RunPSFileTimed');
  OpTick := GetTickCount;
  ResultCode := -1;
  TimedOut := False;

  CleanParams := Trim(PSParams);
  if CleanParams <> '' then
    Body := '  & ''' + PSSingleQuote(ScriptPath) + ''' ' + CleanParams
  else
    Body := '  & ''' + PSSingleQuote(ScriptPath) + '''';
  // A target script that ends with "exit N" only returns to this runner, so its
  // exit code is available here - propagate it instead of reporting a blind 0.
  Body := Body + #13#10 +
    '  if (($null -ne $LASTEXITCODE) -and ($LASTEXITCODE -ne 0)) { $rdpRc = $LASTEXITCODE }';

  RunnerPath := TempFile('runner_' + SanitizeFileName(Tag) + '.ps1');
  MarkerPath := TempFile('runner_' + SanitizeFileName(Tag) + '.done');
  PidPath := TempFile('runner_' + SanitizeFileName(Tag) + '.pid');
  ErrPath := TempFile('runner_' + SanitizeFileName(Tag) + '.err');
  ImportAndDeleteTempFile(ErrPath, 'RunPSFileTimed stale error capture');
  SaveStringToFile(RunnerPath, BuildTrackedPSScript(Body, MarkerPath, PidPath, ErrPath), False);

  LogDebug('RunPSFileTimed[' + Tag + ']: target=' + ScriptPath +
    ' | timeout=' + IntToStr(TimeoutMs) + 'ms' +
    ' | args=' + MaskPasswordsInString(PSParams));
  Result := ExecPSScriptTracked(RunnerPath, '', MarkerPath, PidPath, Tag, TimeoutMs,
    ResultCode, TimedOut);
  ImportAndDeleteTempFile(RunnerPath, 'RunPSFileTimed runner script');

  // Publish the timeout outcome for callers that need to distinguish "the script
  // failed" from "the script was killed at the limit" (used by the ADSI fallback
  // logic in CreateRDPUsers).
  LastPSTimedOut := TimedOut;

  if TimedOut then
  begin
    LogError('RunPSFileTimed[' + Tag + ']: script did not finish within ' + IntToStr(TimeoutMs) +
      'ms and was terminated');
    // The stage trace is the only evidence a killed script leaves: dump it into
    // the install log so the exact ADSI call it was blocked inside is visible.
    DumpAccountStageTrace(Tag + ' (watchdog timeout)');
    // A killed ADSI write script means the remaining ADSI mutations on this host
    // will almost certainly block too. Remember it so the caller can go straight
    // to the net.exe path instead of burning another timeout per step.
    if IsAccountMutationTag(Tag) then
      AdsiHangDetected := True;
  end;
  LogDebug('RunPSFileTimed[' + Tag + ']: finished=' + BoolToStr(Result) +
    ' | exit=' + IntToStr(ResultCode) +
    ' | timedOut=' + BoolToStr(TimedOut) +
    ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  // Any error the runner caught is evidence even when the script's own output
  // file was never written (for example a killed child).
  if FileExists(ErrPath) then
  begin
    DumpTextFileToLog('RunPSFileTimed[' + Tag + '] error output', ErrPath);
    DeleteFile(ErrPath);
  end;
  LogExit('RunPSFileTimed');
end;

// Run a PowerShell command string under the watchdog. The command is written to a
// real .ps1 file (so no -Command quoting rules can break it) which reports its own
// PID and writes the completion marker. When the command exits through `exit N`
// the exit code is reported as -1, which callers must treat as "unknown".
function RunPSCommandTimed(const PSCommand, Tag: string; TimeoutMs: Integer;
  var ResultCode: Integer): Boolean;
var
  ScriptPath, MarkerPath, PidPath, Body: string;
  TimedOut: Boolean;
  OpTick: Cardinal;
begin
  LogEntry('RunPSCommandTimed');
  OpTick := GetTickCount;
  ResultCode := -1;
  TimedOut := False;
  ScriptPath := TempFile('pscmd_' + SanitizeFileName(Tag) + '.ps1');
  MarkerPath := TempFile('pscmd_' + SanitizeFileName(Tag) + '.done');
  PidPath := TempFile('pscmd_' + SanitizeFileName(Tag) + '.pid');
  Body := '  & { ' + PSCommand + ' } *>&1 | Out-Null';
  SaveStringToFile(ScriptPath, BuildTrackedPSScript(Body, MarkerPath, PidPath, ''), False);
  LogDebug('RunPSCommandTimed[' + Tag + ']: timeout=' + IntToStr(TimeoutMs) +
    'ms | command=' + MaskPasswordsInString(PSCommand));
  Result := ExecPSScriptTracked(ScriptPath, '', MarkerPath, PidPath, Tag, TimeoutMs,
    ResultCode, TimedOut);
  ImportAndDeleteTempFile(ScriptPath, 'RunPSCommandTimed script');
  if TimedOut then
    LogError('RunPSCommandTimed[' + Tag + ']: PowerShell command TIMED OUT after ' +
      IntToStr(TimeoutMs) + 'ms and was terminated');
  LogDebug('RunPSCommandTimed[' + Tag + ']: exit=' + IntToStr(ResultCode) +
    ' finished=' + BoolToStr(Result) + ' timedOut=' + BoolToStr(TimedOut) +
    ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  LogExit('RunPSCommandTimed');
end;

// Run a command through cmd.exe with stdout/stderr captured and returned as text.
// Completion is guarded by a hard timeout, so a wedged command can never hang the
// installer. cmd.exe reports its exit code through a trailing marker, so no process
// id is needed; if the command exceeds its timeout it is killed by image name
// (net.exe / sc.exe / RdpWrapKitHelper.exe - all transient CLI tools).
function RunCmdCaptureText(const CmdLine, OutTag: string; TimeoutMs: Integer;
  var ExitCodeOut: Integer): string;
var
  OutPath, DonePath, FullCmd, KillImage, Token: string;
  TimedOut: Boolean;
  OpTick: Cardinal;
  LaunchRc, ChildPid: Integer;
begin
  LogEntry('RunCmdCaptureText');
  OpTick := GetTickCount;
  Result := '';
  ExitCodeOut := -1;
  TimedOut := False;
  // Unique per call: the watchdog pumps the message queue, so this function can be
  // re-entered while a previous instance is still running.
  Token := NextTempToken;
  OutPath := TempFile('cmd_' + SanitizeFileName(OutTag) + '_' + Token + '.log');
  DonePath := TempFile('cmd_' + SanitizeFileName(OutTag) + '_' + Token + '.done');
  ImportAndDeleteTempFile(OutPath, 'RunCmdCaptureText stale output');
  ImportAndDeleteTempFile(DonePath, 'RunCmdCaptureText stale done marker');

  // CRITICAL cmd.exe /c quoting rules (identical reasoning to RunCmdCapture):
  // when the command after /c starts with a quote, cmd.exe strips that leading
  // quote AND the last quote on the line, so the redirection has to live INSIDE
  // the outer quotes or the redirect target gets mangled.
  // The trailing "call echo %^ERRORLEVEL%" records the exit code so the watchdog
  // never has to guess whether the command succeeded.
  FullCmd := '/c "' + CmdLine + ' > "' + OutPath + '" 2>&1 & call echo %^ERRORLEVEL%> "' + DonePath + '"';
  LogDebug('RunCmdCaptureText[' + OutTag + ']: ' + EXE_CMD + ' ' + MaskPasswordsInString(FullCmd));

  // NOTE: the value Exec reports for ewNoWait is not a usable pid here.
  LaunchRc := 0;
  if not Exec(EXE_CMD, FullCmd, '', SW_HIDE, ewNoWait, LaunchRc) then
    LogError('RunCmdCaptureText[' + OutTag + ']: could not start cmd.exe');

  KillImage := ImageNameFromCmdLine(CmdLine);
  ChildPid := -1;
  WaitForChildCompletion(DonePath, '', KillImage, OutTag, TimeoutMs, ChildPid, TimedOut);
  if TimedOut then
    LogError('RunCmdCaptureText[' + OutTag + ']: command TIMED OUT after ' + IntToStr(TimeoutMs) +
      'ms and was terminated');

  if FileExists(DonePath) then
    ExitCodeOut := StrToIntDef(Trim(ReadTextFileSafe(DonePath)), -1);

  Result := Trim(ReadTextFileSafe(OutPath));
  ImportAndDeleteTempFile(OutPath, 'RunCmdCaptureText output capture');
  ImportAndDeleteTempFile(DonePath, 'RunCmdCaptureText done marker');

  LogDebug('RunCmdCaptureText[' + OutTag + ']: exit=' + IntToStr(ExitCodeOut) +
    ' | timedOut=' + BoolToStr(TimedOut) +
    ' | outputLen=' + IntToStr(Length(Result)) +
    ' | killImage=' + KillImage +
    ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  LogExit('RunCmdCaptureText');
end;

// Execute a PowerShell command and capture stdout to a temp file, returning
// the trimmed output as a string. Returns empty string on failure.
// NOTE: Temp file usage is required because Exec() does not return stdout.
// All captured output is logged to the main installer log before the file
// is deleted, so no external log files remain.
function GetPSOutput(const Command: string): string;
var
  PSPath, DonePath, PidPath, ScriptPath, Body, Token: string;
  RC: Integer;
  SL: TStringList;
  j: Integer;
  TimedOut: Boolean;
  OpTick: Cardinal;
begin
  LogEntry('GetPSOutput');
  OpTick := GetTickCount;
  Result := '';
  RC := -1;
  TimedOut := False;
  // Every path below carries a unique token. The watchdog pumps the message queue,
  // so a queued Back/Next click can re-enter this function (through
  // CurPageChanged) while the previous query is still running; with the old fixed
  // names the two queries shared one output file, which aborted Setup with
  // "Cannot open file ...psout.txt ... used by another process".
  Token := NextTempToken;
  PSPath := TempFile('psout_' + Token + '.txt');
  DonePath := TempFile('psout_' + Token + '.done');
  PidPath := TempFile('psout_' + Token + '.pid');
  ScriptPath := TempFile('psquery_' + Token + '.ps1');
  ImportAndDeleteTempFile(PSPath, 'GetPSOutput stale output');
  ImportAndDeleteTempFile(DonePath, 'GetPSOutput stale done marker');
  ImportAndDeleteTempFile(PidPath, 'GetPSOutput stale pid');

  // The query is written to a real .ps1 file (not passed with -Command) so no
  // command-line quoting rule can break it, and so the child can report its own
  // PID and completion. It runs inside a script block because a bare trailing
  // "| Out-File" is a PARSE ERROR for multi-statement commands ("if ... |
  // Out-File" yields "An empty pipe element is not allowed"), which silently
  // produced empty results for callers such as
  // IsRdpWrapperAutoupdateTaskPresent. The error stream is discarded so a failed
  // command still yields '' instead of an error record.
  Body := '  & { ' + Command + ' } 2>$null | Out-File -Encoding UTF8 ''' + PSPath + ''' -Force';
  SaveStringToFile(ScriptPath, BuildTrackedPSScript(Body, DonePath, PidPath, PSPath), False);
  LogDebug('GetPSOutput: host=' + PSHost + ' | timeout=' + IntToStr(PS_TIMEOUT_QUERY) +
    'ms | command=' + MaskPasswordsInString(Command));
  ExecPSScriptTracked(ScriptPath, '', DonePath, PidPath, 'GetPSOutput', PS_TIMEOUT_QUERY, RC, TimedOut);
  ImportAndDeleteTempFile(ScriptPath, 'GetPSOutput query script');
  if TimedOut then
  begin
    LogError('GetPSOutput: PowerShell query TIMED OUT after ' + IntToStr(PS_TIMEOUT_QUERY) +
      'ms and was terminated | command=' + MaskPasswordsInString(Command));
    RC := -1;
  end;
  if (RC = 0) and FileExists(PSPath) then
  begin
    SL := TStringList.Create;
    try
      try
        SL.LoadFromFile(PSPath);
        Result := Trim(SL.Text);
      except
        // The child has written its completion marker but may still hold the
        // output file open (an antivirus scanner can too). This is a status
        // readout, so a locked file must never abort the wizard the way the old
        // try..finally did: degrade to '' exactly like ReadTextFileSafe.
        SL.Clear;
        Result := '';
        LogWarn('GetPSOutput: output file could not be read (still in use?) - treating output as empty');
      end;
      // Log captured output to main installer log
      if Length(Result) > 0 then
      begin
        LogDebug('GetPSOutput (' + IntToStr(SL.Count) + ' lines):');
        for j := 0 to SL.Count - 1 do
          LogDebug('  ' + SL[j]);
      end
      else
        LogDebug('GetPSOutput: output file empty');
    finally
      SL.Free;
    end;
  end
  else
    LogDebug('GetPSOutput: no output (RC=' + IntToStr(RC) + ')');
  // Clean up on EVERY exit path. The old code deleted the output file only on the
  // success path, so a timeout or a failed read left a locked file behind.
  ImportAndDeleteTempFile(PSPath, 'GetPSOutput output capture');
  ImportAndDeleteTempFile(DonePath, 'GetPSOutput done marker');
  ImportAndDeleteTempFile(PidPath, 'GetPSOutput pid');
  LogDebug('GetPSOutput exit=' + IntToStr(RC) + ' resultLen=' + IntToStr(Length(Result)) + ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  LogExit('GetPSOutput');
end;

// Execute PowerShell and capture both stdout/stderr output regardless of exit code.
// NOTE: Temp file usage is required because Exec() does not return stdout.
// All captured output is logged to the main installer log before the file
// is deleted, so no external log files remain.
function ExecPSCaptureAll(const Command: string; var ResultCode: Integer): string;
var
  PSPath, DonePath, PidPath, ScriptPath, WrappedCommand, Token: string;
  SL: TStringList;
  j: Integer;
  TimedOut: Boolean;
  Finished: Boolean;
  OpTick: Cardinal;
begin
  LogEntry('ExecPSCaptureAll');
  OpTick := GetTickCount;
  Result := '';
  ResultCode := -1;
  TimedOut := False;
  Finished := False;
  // Unique per call for the same reason as GetPSOutput: the watchdog pumps the
  // message queue, so this function can be re-entered while a previous instance
  // is still writing its output file.
  Token := NextTempToken;
  PSPath := TempFile('psall_' + Token + '.txt');
  DonePath := TempFile('psall_' + Token + '.done');
  ImportAndDeleteTempFile(PSPath, 'ExecPSCaptureAll stale output');
  ImportAndDeleteTempFile(DonePath, 'ExecPSCaptureAll stale done marker');

  // The command is written to a real .ps1 file (not passed with -Command) so no
  // command-line quoting rule can break it, and so the child can report its own
  // PID and completion. The script keeps the original capture semantics (all
  // streams merged into one output file) and records the outcome in the marker.
  // The full command is logged (masked) before it runs - its absence is what made
  // the original field log impossible to diagnose: the installer stopped inside
  // this function with no record of the PowerShell it was waiting for.
  WrappedCommand := '  & { ' + Command + ' } *>&1 | Out-File -Encoding UTF8 ''' + PSPath + ''' -Force';
  PidPath := TempFile('psall_' + Token + '.pid');
  ScriptPath := TempFile('pscapture_' + Token + '.ps1');
  ImportAndDeleteTempFile(PidPath, 'ExecPSCaptureAll stale pid');
  SaveStringToFile(ScriptPath,
    BuildTrackedPSScript(WrappedCommand, DonePath, PidPath, PSPath), False);
  LogDebug('ExecPSCaptureAll: host=' + PSHost + ' | timeout=' + IntToStr(PS_TIMEOUT_CAPTURE) + 'ms');
  LogDebug('ExecPSCaptureAll: command=' + MaskPasswordsInString(Command));

  Finished := ExecPSScriptTracked(ScriptPath, '', DonePath, PidPath, 'ExecPSCaptureAll',
    PS_TIMEOUT_CAPTURE, ResultCode, TimedOut);
  ImportAndDeleteTempFile(ScriptPath, 'ExecPSCaptureAll script');

  if FileExists(PSPath) then
  begin
    SL := TStringList.Create;
    try
      try
        SL.LoadFromFile(PSPath);
        Result := Trim(SL.Text);
      except
        // Same reasoning as GetPSOutput: an output file that is still held open
        // must never abort Setup, it only loses the captured text.
        SL.Clear;
        Result := '';
        LogWarn('ExecPSCaptureAll: output file could not be read (still in use?) - treating output as empty');
      end;
      // Log captured output to main installer log
      if Length(Result) > 0 then
      begin
        if TimedOut then
          LogError('ExecPSCaptureAll: PARTIAL output captured before the timeout (' +
            IntToStr(SL.Count) + ' lines):')
        else
          LogDebug('ExecPSCaptureAll (' + IntToStr(SL.Count) + ' lines):');
        for j := 0 to SL.Count - 1 do
          LogDebug('  ' + SL[j]);
      end
      else
        LogDebug('ExecPSCaptureAll: output file empty');
    finally
      SL.Free;
    end;
  end
  else if TimedOut then
    LogError('ExecPSCaptureAll: TIMEOUT with no output at all - the PowerShell child produced nothing before it was killed')
  else
    LogDebug('ExecPSCaptureAll: no output file');
  // Clean up on EVERY exit path, including timeout and failed-read cases.
  ImportAndDeleteTempFile(PSPath, 'ExecPSCaptureAll output capture');
  ImportAndDeleteTempFile(DonePath, 'ExecPSCaptureAll done marker');
  ImportAndDeleteTempFile(PidPath, 'ExecPSCaptureAll pid');

  if TimedOut then
  begin
    LogError('ExecPSCaptureAll: PowerShell did not complete within ' + IntToStr(PS_TIMEOUT_CAPTURE) +
      'ms and was terminated | command=' + MaskPasswordsInString(Command));
    ResultCode := -1;
  end
  else if not Finished then
    LogError('ExecPSCaptureAll: PowerShell could not be started at all');

  LogDebug('ExecPSCaptureAll exit=' + IntToStr(ResultCode) + ' resultLen=' + IntToStr(Length(Result)) +
    ' finished=' + BoolToStr(Finished) + ' timedOut=' + BoolToStr(TimedOut) +
    ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  LogExit('ExecPSCaptureAll');
end;

procedure EnsureRDPSigningCert; forward;

// Does the RDP file carry a signature? This is the definitive success criterion
// for signing: it does not depend on an exit code that a watchdog wrapper may not
// be able to report.
function RdpFileHasSignature(const RdpPath: string): Boolean;
var
  SL: TStringList;
  i: Integer;
  Line: string;
begin
  Result := False;
  if not FileExists(RdpPath) then
    exit;
  SL := TStringList.Create;
  try
    try
      SL.LoadFromFile(RdpPath);
      for i := 0 to SL.Count - 1 do
      begin
        Line := LowerCase(Trim(SL[i]));
        if Pos('signature:', Line) = 1 then
        begin
          Result := True;
          break;
        end;
      end;
    except
      Result := False;
    end;
  finally
    SL.Free;
  end;
end;

procedure SignRdpFile(const RdpPath: string);
var
  ResultCode: Integer;
  OpTick: Cardinal;
  ExePath: string;
  CmdLine: string;
  RdpFound: Boolean;
  ExeFound: Boolean;
  Signed: Boolean;
begin
  LogEntry('SignRdpFile');
  OpTick := GetTickCount;
  LogDebug('SignRdpFile: RdpPath=''' + RdpPath + '''');

  // ---- Pre-flight diagnostics: validate RDP file exists and is accessible ----
  LogDebug('SignRdpFile: Pre-flight checking RDP file...');
  RdpFound := FileExists(RdpPath);
  LogDebug('SignRdpFile: FileExists(''' + RdpPath + ''')=' + BoolToStr(RdpFound));

  if RdpFound then
  begin
    LogDebug('SignRdpFile: RDP file confirmed accessible at path');
  end
  else
  begin
    LogWarn('SignRdpFile: RDP file does NOT exist at: ' + RdpPath);
    LogExit('SignRdpFile');
    exit;
  end;

  // ---- Pre-flight diagnostics: validate the helper executable exists ----
  ExePath := ExpandConstant('{tmp}\' + HELPER_EXE);
  ExeFound := FileExists(ExePath);
  LogDebug('SignRdpFile: FileExists(''' + ExePath + ''')=' + BoolToStr(ExeFound));
  if not ExeFound then
  begin
    LogWarn('SignRdpFile: ' + HELPER_EXE + ' NOT FOUND at ' + ExePath);
    LogExit('SignRdpFile');
    exit;
  end;

  // Ensure the signing certificate exists and is trusted before signing
  EnsureRDPSigningCert;

  // RdpWrapKitHelper.exe is a standalone C# console application compiled ahead-of-time
  // (see build.bat).  It performs all RDP signing logic directly via P/Invoke to
  // crypt32.dll with no child process.  The EXE is ~20KB and completes in ~100-300ms.
  //
  // Exit codes:
  //   0  = Success
  //   1  = Certificate not found
  //   2  = RDP file not found/unreadable
  //   3  = Missing "full address" field
  //   4  = CryptSignMessage failure
  //   5  = Internal error/exception
  //   99 = Invalid arguments
  // Explicit verb: the bare-path form still works, but callers should say
  // what they mean so the helper's contract stays readable.
  CmdLine := '--sign "' + RdpPath + '"';
  LogDebug('SignRdpFile: Executing: ' + ExePath + ' ' + CmdLine);

  // Capture helper output for diagnostic purposes. RunCmdCapture now runs
  // the tool under the process watchdog, so a wedged crypt32 call can no longer
  // block the wizard forever. The exit code is logged for diagnosis, but the
  // signature present in the RDP file is what decides success.
  ResultCode := RunCmdCapture('"' + ExePath + '" ' + CmdLine, 'rdpsign_' + ExtractFileName(RdpPath));
  LogDebug('SignRdpFile: ' + HELPER_EXE + ' exit=' + IntToStr(ResultCode) +
    ' (-1 means the watchdog could not report a code) [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');

  Signed := RdpFileHasSignature(RdpPath);
  if Signed then
    LogInfo('SignRdpFile: signed ' + RdpPath + ' | ' + HELPER_EXE + ' exit=' + IntToStr(ResultCode) +
      ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]')
  else
    LogWarn('SignRdpFile: RDP file is still UNSIGNED after signing ' + RdpPath +
      ' (' + HELPER_EXE + ' exit=' + IntToStr(ResultCode) + ') [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  LogInfo('SignRdpFile total [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  LogExit('SignRdpFile');
end;

procedure UnSignRdpFile(const RdpPath: string);
// Strips all signature-related lines (signscope, signature, alternate full address,
// and orphaned base64 artifacts) from an RDP file.
// This allows mstsc /edit to modify every field without signature validation
// interference. The file will be re-signed after the user finishes editing.
var
  Lines: TStringList;
  OutLines: TStringList;
  i: Integer;
  Line: string;
  LowerLine: string;
  StrippedCount: Integer;
  OpTick: Cardinal;
begin
  LogEntry('UnSignRdpFile');
  OpTick := GetTickCount;

  if not FileExists(RdpPath) then
  begin
    LogWarn('UnSignRdpFile: File not found: ' + RdpPath);
    LogExit('UnSignRdpFile');
    exit;
  end;

  LogDebug('UnSignRdpFile: Reading ' + RdpPath);
  Lines := TStringList.Create;
  OutLines := TStringList.Create;
  try
    Lines.LoadFromFile(RdpPath);
    StrippedCount := 0;

    for i := 0 to Lines.Count - 1 do
    begin
      Line := Trim(Lines[i]);
      if Line = '' then
        continue;

      LowerLine := LowerCase(Line);

      // Strip signscope, signature, and alternate full address lines
      if (Pos('signscope:', LowerLine) = 1) or
         (Pos('signature:', LowerLine) = 1) or
         (Pos('alternate full address:', LowerLine) = 1) then
      begin
        Inc(StrippedCount);
        LogDebug('UnSignRdpFile: Stripped line: ' + Copy(Line, 1, 60));
      end
      // Strip orphaned base64-only lines (no colon at all � leftover artifact
      // from previous signatures that used a different wrapping format)
      else if Pos(':', Line) = 0 then
      begin
        // Verify it looks like pure base64 (A-Za-z0-9+/=) before stripping
        if Length(Line) > 16 then
        begin
          Inc(StrippedCount);
          LogDebug('UnSignRdpFile: Stripped orphaned base64 line: ' + Copy(Line, 1, 60));
        end
        else
          OutLines.Add(Line);
      end
      else
        OutLines.Add(Line);
    end;

    if StrippedCount > 0 then
    begin
      OutLines.SaveToFile(RdpPath);
      LogInfo('UnSignRdpFile: Stripped ' + IntToStr(StrippedCount) +
        ' signature lines from ' + ExtractFileName(RdpPath) +
        ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
    end
    else
      LogDebug('UnSignRdpFile: No signature lines found in ' + ExtractFileName(RdpPath) +
        ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  finally
    Lines.Free;
    OutLines.Free;
  end;

  LogExit('UnSignRdpFile');
end;


// Cryptographic Services (CryptSvc) and CNG Key Isolation (KeyIso) must be
// running before any certificate or key work is attempted. When either service is
// stopped, stuck in "start pending" or marked for deletion, the CAPI/CNG calls do
// not fail - they BLOCK inside the service control manager. That is one of the
// documented reasons why New-SelfSignedCertificate (and certificate store access
// in general) can appear to hang forever instead of returning an error, which
// matches the field log where the installer stopped dead inside the certificate
// step. The state of both services is now recorded, and they are started when they
// are not running. All calls are bounded by the process watchdog.
procedure EnsureCryptServicesReady;
var
  OutText: string;
  RC: Integer;
begin
  LogEntry('EnsureCryptServicesReady');
  if CryptServicesChecked then
  begin
    LogDebug('EnsureCryptServicesReady: pre-flight already performed in this session');
    LogExit('EnsureCryptServicesReady');
    exit;
  end;
  CryptServicesChecked := True;

  // Cryptographic Services: hosts the certificate stores, CAT/CTL handling and
  // signature verification work.
  OutText := RunCmdCaptureText('sc.exe query cryptsvc', 'svcquery_cryptsvc', PS_TIMEOUT_QUERY, RC);
  if Pos('RUNNING', UpperCase(OutText)) > 0 then
    LogDebug('EnsureCryptServicesReady: CryptSvc (Cryptographic Services) is running')
  else
  begin
    LogWarn('EnsureCryptServicesReady: CryptSvc is NOT running - certificate work can block indefinitely in this state');
    OutText := RunCmdCaptureText('net start cryptsvc', 'start_cryptsvc', PS_TIMEOUT_QUERY, RC);
    LogWarn('EnsureCryptServicesReady: net start cryptsvc exit=' + IntToStr(RC) + ' | ' + OutText);
  end;

  // CNG Key Isolation: private key creation (RSA/CNG) is brokered through it.
  OutText := RunCmdCaptureText('sc.exe query keyiso', 'svcquery_keyiso', PS_TIMEOUT_QUERY, RC);
  if Pos('RUNNING', UpperCase(OutText)) > 0 then
    LogDebug('EnsureCryptServicesReady: KeyIso (CNG Key Isolation) is running')
  else
  begin
    LogWarn('EnsureCryptServicesReady: KeyIso is NOT running - key creation can block indefinitely in this state');
    OutText := RunCmdCaptureText('net start keyiso', 'start_keyiso', PS_TIMEOUT_QUERY, RC);
    LogWarn('EnsureCryptServicesReady: net start keyiso exit=' + IntToStr(RC) + ' | ' + OutText);
  end;

  LogExit('EnsureCryptServicesReady');
end;

// The certificate script is generated as a real .ps1 file instead of a single
// -Command one-liner. Two reasons:
//   1. No quoting hazards and no module autoload surprises from a huge one-liner.
//   2. Every step appends a "STAGE:" marker to the output file as it happens, so
//      if the script host wedges the log shows the LAST step reached - the one
//      thing the field log could not tell us.
// The certificate itself is created through the .NET CertificateRequest API, which
// avoids loading the PKI module (the slowest and most hang-prone part of
// New-SelfSignedCertificate). New-SelfSignedCertificate is kept as a fallback.
function BuildEnsureSigningCertScript: string;
begin
  Result :=
    'param([string]$OutPath, [string]$DonePath, [string]$SubjectName, [string]$PidPath)' + #13#10 +
    'Set-Content -LiteralPath $PidPath -Value $PID -Encoding ASCII -Force' + #13#10 +
    '$ErrorActionPreference = ''Stop''' + #13#10 +
    '$rc = 1' + #13#10 +
    '$my = $null' + #13#10 +
    '$root = $null' + #13#10 +
    '$certObj = $null' + #13#10 +
    'function Trace([string]$m) { try { Add-Content -LiteralPath $OutPath -Value (''STAGE: '' + $m) -Encoding UTF8 } catch { } }' + #13#10 +
    'function Emit([string]$m) { try { Add-Content -LiteralPath $OutPath -Value $m -Encoding UTF8 } catch { } }' + #13#10 +
    'try {' + #13#10 +
    '  $flag = [System.Security.Cryptography.X509Certificates.OpenFlags]::ReadWrite' + #13#10 +
    '  Trace ''opening LocalMachine\My''' + #13#10 +
    '  $my = [System.Security.Cryptography.X509Certificates.X509Store]::new(''My'', ''LocalMachine'')' + #13#10 +
    '  $my.Open($flag)' + #13#10 +
    '  Trace ''searching for an existing certificate''' + #13#10 +
    '  foreach ($c in $my.Certificates) { if ($c.Subject -eq $SubjectName) { $certObj = $c; break } }' + #13#10 +
    '  if ($certObj) { Trace (''reusing existing certificate '' + $certObj.Thumbprint); Emit ''CERT_STATE=reused'' } else {' + #13#10 +
    '    Trace ''creating certificate through the .NET CertificateRequest API''' + #13#10 +
    '    try {' + #13#10 +
    '      $rsa = [System.Security.Cryptography.RSA]::Create(2048)' + #13#10 +
    '      $req = [System.Security.Cryptography.X509Certificates.CertificateRequest]::new($SubjectName, $rsa, [System.Security.Cryptography.HashAlgorithmName]::SHA256, [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)' + #13#10 +
    '      $null = $req.CertificateExtensions.Add([System.Security.Cryptography.X509Certificates.X509BasicConstraintsExtension]::new($false, $false, 0, $false))' + #13#10 +
    '      $null = $req.CertificateExtensions.Add([System.Security.Cryptography.X509Certificates.X509KeyUsageExtension]::new([System.Security.Cryptography.X509Certificates.X509KeyUsageFlags]::DigitalSignature, $false))' + #13#10 +
    '      $eku = [System.Security.Cryptography.OidCollection]::new()' + #13#10 +
    '      $null = $eku.Add([System.Security.Cryptography.Oid]::new(''1.3.6.1.5.5.7.3.3'', ''Code Signing''))' + #13#10 +
    '      $null = $req.CertificateExtensions.Add([System.Security.Cryptography.X509Certificates.X509EnhancedKeyUsageExtension]::new($eku, $false))' + #13#10 +
    '      $null = $req.CertificateExtensions.Add([System.Security.Cryptography.X509Certificates.X509SubjectKeyIdentifierExtension]::new($req.PublicKey, $false))' + #13#10 +
    '      $self = $req.CreateSelfSigned([System.DateTimeOffset]::Now.AddDays(-2), [System.DateTimeOffset]::Now.AddYears(10))' + #13#10 +
    '      $pfx = $self.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Pfx, '''')' + #13#10 +
    '      $kf = [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::MachineKeySet -bor [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::PersistKeySet -bor [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::Exportable' + #13#10 +
    '      $certObj = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new([byte[]]$pfx, '''', $kf)' + #13#10 +
    '      $my.Add($certObj)' + #13#10 +
    '      Trace (''created certificate '' + $certObj.Thumbprint); Emit ''CERT_STATE=created''' + #13#10 +
    '    } catch {' + #13#10 +
    '      Trace (''.NET certificate creation failed: '' + $_.Exception.Message)' + #13#10 +
    '      Trace ''falling back to New-SelfSignedCertificate''' + #13#10 +
    '      $certObj = New-SelfSignedCertificate -Subject $SubjectName -CertStoreLocation ''Cert:\LocalMachine\My'' -KeyUsage DigitalSignature -Type CodeSigningCert -NotAfter (Get-Date).AddYears(10)' + #13#10 +
    '      Trace (''fallback created certificate '' + $certObj.Thumbprint); Emit ''CERT_STATE=created''' + #13#10 +
    '    }' + #13#10 +
    '  }' + #13#10 +
    '  $thumb = $certObj.Thumbprint' + #13#10 +
    '  if (-not $thumb) { throw ''Failed to obtain certificate thumbprint'' }' + #13#10 +
    '  Trace (''thumbprint='' + $thumb)' + #13#10 +
    '  Trace ''opening LocalMachine\Root''' + #13#10 +
    '  $root = [System.Security.Cryptography.X509Certificates.X509Store]::new(''Root'', ''LocalMachine'')' + #13#10 +
    '  $root.Open($flag)' + #13#10 +
    '  $inRoot = $false' + #13#10 +
    '  foreach ($c in $root.Certificates) { if ($c.Thumbprint -eq $thumb) { $inRoot = $true; break } }' + #13#10 +
    '  if (-not $inRoot) {' + #13#10 +
    '    Trace ''importing certificate into Trusted Root''' + #13#10 +
    '    $pub = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($certObj.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Cert))' + #13#10 +
    '    $root.Add($pub)' + #13#10 +
    '    Trace ''certificate added to Trusted Root''' + #13#10 +
    '    Emit ''ROOT_STATE=added''' + #13#10 +
    '  } else { Trace ''certificate already in Trusted Root''; Emit ''ROOT_STATE=present'' }' + #13#10 +
    '  Trace ''registering TrustedCertThumbprints policy''' + #13#10 +
    '  $keyPath = ''Software\Policies\Microsoft\Windows NT\Terminal Services''' + #13#10 +
    '  $key = [Microsoft.Win32.Registry]::LocalMachine.OpenSubKey($keyPath, $true)' + #13#10 +
    '  if (-not $key) {' + #13#10 +
    '    $null = [Microsoft.Win32.Registry]::LocalMachine.CreateSubKey($keyPath)' + #13#10 +
    '    $key = [Microsoft.Win32.Registry]::LocalMachine.OpenSubKey($keyPath, $true)' + #13#10 +
    '  }' + #13#10 +
    '  $raw = $key.GetValue(''TrustedCertThumbprints'', $null)' + #13#10 +
    '  if ($raw -is [string]) { $list = $raw } else { $list = '''' }' + #13#10 +
    '  if ($list -notmatch [regex]::Escape($thumb)) {' + #13#10 +
    '    if ($list -ne '''') { $newVal = $list + '','' + $thumb } else { $newVal = $thumb }' + #13#10 +
    '    $key.SetValue(''TrustedCertThumbprints'', $newVal, [Microsoft.Win32.RegistryValueKind]::String)' + #13#10 +
    '  }' + #13#10 +
    '  $key.Close()' + #13#10 +
    '  Trace ''policy registered''' + #13#10 +
    '  Emit (''THUMBPRINT='' + $thumb)' + #13#10 +
    '  $rc = 0' + #13#10 +
    '} catch {' + #13#10 +
    '  Emit (''ERROR: '' + $_.Exception.Message)' + #13#10 +
    '  $rc = 1' + #13#10 +
    '} finally {' + #13#10 +
    '  try { if ($my) { $my.Close() } } catch { }' + #13#10 +
    '  try { if ($root) { $root.Close() } } catch { }' + #13#10 +
    '  try { Set-Content -LiteralPath $DonePath -Value $rc -Encoding ASCII -Force } catch { }' + #13#10 +
    '}';
end;

// Ensures the RDPWrapKit code-signing cert exists, is trusted, and is registered
// as a trusted RDP publisher in the Terminal Services policy.
//
// The work runs in ONE generated PowerShell script that reports progress through
// STAGE markers, is executed with a hard timeout, and is cached for the rest of
// the installation so per-user shortcut creation does not repeat it.
procedure EnsureRDPSigningCert;
var
  ScriptPath, OutPath, DonePath, PidPath, PSParams, Subject, Line: string;
  ResultCode: Integer;
  OpTick: Cardinal;
  SL: TStringList;
  CL: TStringList;
  i: Integer;
  Found, CreatedByUs, AddedToRoot: Boolean;
  TimedOut: Boolean;
  BeforePolicy, AfterPolicy, CertState, RootState: string;
begin
  LogEntry('EnsureRDPSigningCert');

  if SigningCertThumbprint <> '' then
  begin
    LogInfo('EnsureRDPSigningCert: already ensured in this session (thumb=' +
      Copy(SigningCertThumbprint, 1, 8) + '...)');
    LogExit('EnsureRDPSigningCert');
    exit;
  end;

  OpTick := GetTickCount;
  Found := False;

  // Record (and if necessary start) the services the certificate work depends on.
  EnsureCryptServicesReady;

  // What the "trusted publisher thumbprints" policy holds BEFORE the script appends
  // our thumbprint to it, so the changes file can put the exact value back (or know
  // that there was no value at all).
  if RegQueryStringValue(HKLM, REG_TS_POLICIES, REG_TS_TRUSTED_CERT, BeforePolicy) then
    LogDebug('EnsureRDPSigningCert: ' + REG_TS_TRUSTED_CERT + ' before = "' + BeforePolicy + '"')
  else
    BeforePolicy := CHG_ABSENT;

  Subject := CERT_SIGNING_SUBJECT;
  OutPath := TempFile('signing_cert.log');
  DonePath := TempFile('signing_cert.done');
  PidPath := TempFile('signing_cert.pid');
  ScriptPath := TempFile('ensure_signing_cert.ps1');
  ImportAndDeleteTempFile(OutPath, 'EnsureRDPSigningCert stale output');
  ImportAndDeleteTempFile(DonePath, 'EnsureRDPSigningCert stale done marker');
  ImportAndDeleteTempFile(PidPath, 'EnsureRDPSigningCert stale pid');
  SaveStringToFile(ScriptPath, BuildEnsureSigningCertScript, False);

  PSParams :=
    BuildPSNamedParam('OutPath', OutPath) + ' ' +
    BuildPSNamedParam('DonePath', DonePath) + ' ' +
    BuildPSNamedParam('SubjectName', Subject) + ' ' +
    BuildPSNamedParam('PidPath', PidPath);

  LogDebug('EnsureRDPSigningCert: running ' + ScriptPath +
    ' | timeout=' + IntToStr(PS_TIMEOUT_CAPTURE) + 'ms');
  TimedOut := False;
  ExecPSScriptTracked(ScriptPath, PSParams, DonePath, PidPath, 'EnsureRDPSigningCert',
    PS_TIMEOUT_CAPTURE, ResultCode, TimedOut);
  ImportAndDeleteTempFile(ScriptPath, 'EnsureRDPSigningCert script');
  if TimedOut then
    LogError('EnsureRDPSigningCert: the certificate script TIMED OUT after ' +
      IntToStr(PS_TIMEOUT_CAPTURE) + 'ms and was terminated');

  if FileExists(OutPath) then
  begin
    SL := TStringList.Create;
    try
      try
        SL.LoadFromFile(OutPath);
        LogDebug('EnsureRDPSigningCert: certificate script output (' + IntToStr(SL.Count) + ' lines):');
        for i := 0 to SL.Count - 1 do
        begin
          // StripBom: the first line of a PowerShell "Add-Content -Encoding UTF8" file
          // carries a byte-order mark, and a marker line that happens to be first would
          // otherwise not be recognised.
          Line := StripBom(SL[i]);
          LogDebug('  ' + Line);
          if Pos('THUMBPRINT=', Line) = 1 then
          begin
            SigningCertThumbprint := Trim(Copy(Line, Length('THUMBPRINT=') + 1, Length(Line)));
            Found := SigningCertThumbprint <> '';
          end
          else if Pos('CERT_STATE=', Line) = 1 then
            CertState := Trim(Copy(Line, Length('CERT_STATE=') + 1, Length(Line)))
          else if Pos('ROOT_STATE=', Line) = 1 then
            RootState := Trim(Copy(Line, Length('ROOT_STATE=') + 1, Length(Line)));
        end;
      except
        LogWarn('EnsureRDPSigningCert: could not read ' + OutPath);
      end;
    finally
      SL.Free;
      DeleteFile(OutPath);
    end;
  end
  else
    LogError('EnsureRDPSigningCert: the certificate script produced NO output file at all - ' +
      'it either never started or was killed before its first stage marker');

  // Record the change so the uninstall can take the certificate back out of BOTH
  // stores and put the policy value back. Only what this run really did is recorded:
  // a certificate that was already there before the install ('reused') and a
  // thumbprint that was already trusted are NOT ours to remove. Nothing is recorded
  // when the script failed (Found = False) - the certificate is then not in place.
  AfterPolicy := CHG_ABSENT;
  if RegQueryStringValue(HKLM, REG_TS_POLICIES, REG_TS_TRUSTED_CERT, AfterPolicy) then
    LogDebug('EnsureRDPSigningCert: ' + REG_TS_TRUSTED_CERT + ' after = "' + AfterPolicy + '"')
  else
    AfterPolicy := CHG_ABSENT;

  CreatedByUs := (CertState = 'created');
  AddedToRoot := (RootState = 'added');
  if Found and (CreatedByUs or AddedToRoot or (CompareText(AfterPolicy, BeforePolicy) <> 0)) then
  begin
    CL := TStringList.Create;
    try
      AddChangeComment(CL, 'What: the self-signed code-signing certificate the installer made for the');
      AddChangeComment(CL, '      RDP shortcuts it writes (Personal store: LocalMachine\My), the same');
      AddChangeComment(CL, '      certificate written into the trusted root store (LocalMachine\Root),');
      AddChangeComment(CL, '      and its thumbprint added to the "Specify SHA1 thumbprints of');
      AddChangeComment(CL, '      certificates allowed in remote desktop connections" policy.');
      AddChangeComment(CL, 'Why:  an .rdp file the installer signs is only accepted by the RDP client');
      AddChangeComment(CL, '      when the certificate that signed it is trusted. The subject says out');
      AddChangeComment(CL, '      loud what the trust is for:');
      AddChangeComment(CL, '      "' + Subject + '".');
      AddChangeComment(CL, 'Undo: certmgr.msc -> Trusted Root Certification Authorities -> Certificates and');
      AddChangeComment(CL, '      -> Personal -> Certificates: delete the certificate with that subject.');
      AddChangeComment(CL, '      Then delete the thumbprint from the ' + REG_TS_TRUSTED_CERT + ' value');
      AddChangeComment(CL, '      under HKLM\' + REG_TS_POLICIES + '.');
      RecordCertificateChange(CERT_SECTION_SIGNING, CL, Subject, SigningCertThumbprint,
        ChangeYesNo(CreatedByUs), ChangeYesNo(AddedToRoot), BeforePolicy, AfterPolicy);
    finally
      CL.Free;
    end;
    LogInfo('EnsureRDPSigningCert: recorded in ' + FILE_SYSTEM_CHANGES + ' (created by this ' +
      'install=' + ChangeYesNo(CreatedByUs) + ', added to Trusted Root=' +
      ChangeYesNo(AddedToRoot) + ')');
  end
  else if Found then
    LogInfo('EnsureRDPSigningCert: the certificate and its trust were already in place before ' +
      'this install - nothing recorded');

  ImportAndDeleteTempFile(DonePath, 'EnsureRDPSigningCert done marker');

  if Found then
    LogInfo('EnsureRDPSigningCert: cert ensured and registered (thumb=' +
      Copy(SigningCertThumbprint, 1, 8) + '...) | script exit=' + IntToStr(ResultCode) +
      ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]')
  else
    LogError('EnsureRDPSigningCert: FAILED to ensure the RDP signing certificate ' +
      '(script exit=' + IntToStr(ResultCode) + '); RDP shortcuts will be written unsigned');

  LogExit('EnsureRDPSigningCert');
end;

procedure OpenTermWrap(Sender: TObject);
var
  rc: Integer;
begin
  ShellExec('', URL_TERMWRAP, '', '', SW_SHOWNORMAL, ewNoWait, rc);
end;

procedure OpenBSGH(Sender: TObject);
var
  rc: Integer;
begin
  ShellExec('', URL_BSGH_COMMUNITY, '', '', SW_SHOWNORMAL, ewNoWait, rc);
end;

procedure OpenBSSGrinders(Sender: TObject);
var
  rc: Integer;
begin
  ShellExec('', URL_BSS_GRINDERS, '', '', SW_SHOWNORMAL, ewNoWait, rc);
end;

procedure OpenProjectHome(Sender: TObject);
var
  rc: Integer;
begin
  ShellExec('', URL_PROJECT_HOME, '', '', SW_SHOWNORMAL, ewNoWait, rc);
end;

procedure OpenBugReportPage(Sender: TObject);
var
  rc: Integer;
begin
  ShellExec('', URL_BUG_REPORT, '', '', SW_SHOWNORMAL, ewNoWait, rc);
end;

// === Utility helpers ========================================================

function AppRoot: string;
begin
  Result := ExpandConstant('{app}');
end;

function AppBin(const FileName: string): string;
begin
  Result := ExpandConstant('{app}\' + FileName);
end;

function SafeRegString(const Root: Integer; const Key, ValueName: string; const Fallback: string): string;
var
  S: string;
begin
  if RegQueryStringValue(Root, Key, ValueName, S) then
    Result := S
  else
    Result := Fallback;
end;

function SafeRegDword(const Root: Integer; const Key, ValueName: string; const Fallback: Cardinal): Cardinal;
var
  D: Cardinal;
begin
  if RegQueryDWordValue(Root, Key, ValueName, D) then
    Result := D
  else
    Result := Fallback;
end;

// Product name with Windows 11 branding applied.
//
// HKLM\...\CurrentVersion\ProductName has not been maintained since Windows 10:
// on Windows 11 it still reads "Windows 10 Pro". WMI's Win32_OperatingSystem
// Caption (the string PowerShell prints) only looks right because the WMI
// provider applies its own branding, and WMI is what the field logs show as
// missing on stripped images. The build number is the reliable discriminator:
// 22000 and up is Windows 11. Server SKUs carry their own ProductName
// ("Windows Server 2025 Datacenter") and are never rewritten. The same rule
// lives in RdpWrapKitHelper.cs (--osinfo) so both sources agree.
function WindowsProductNameFromRegistry: string;
var
  Caption: string;
  BuildNum: Integer;
begin
  Caption := Trim(SafeRegString(HKLM, 'SOFTWARE\Microsoft\Windows NT\CurrentVersion', 'ProductName', ''));
  if Copy(Lowercase(Caption), 1, 10) = 'microsoft ' then
    Caption := Trim(Copy(Caption, 11, Length(Caption)));
  BuildNum := StrToIntDef(Trim(SafeRegString(HKLM,
    'SOFTWARE\Microsoft\Windows NT\CurrentVersion', 'CurrentBuildNumber', '')), 0);
  if (BuildNum >= 22000) and (Copy(Lowercase(Caption), 1, 11) = 'windows 10 ') then
    Caption := 'Windows 11 ' + Copy(Caption, 12, Length(Caption));
  Result := Caption;
end;

// -----------------------------------------------------------------------------
// WINDOWS EDITION CLASSIFICATION (Home vs Pro and above)
// -----------------------------------------------------------------------------
// ONE place that decides "is this a Home edition", so every Home-only step asks
// the same question. Home is the edition that ships without the remote redirection
// components - and without the Remote Desktop Users group and the Remote Desktop
// firewall rule - which is what the Home extras add back:
//   * UmWrap.dll   -> UmRdpService ServiceDll  (camera and USB redirection)
//   * EndpWrap.dll -> RDP-Tcp AudioEnumeratorDll (audio recording redirection)
//   * the three group policy values UmWrap's USB redirection needs
// Anything a Pro/Enterprise/Server install does must stay exactly as it was, so
// Home-only work is gated on IsHomeEdition and nothing else.
//
// EditionID is the reliable discriminator: the Home family reports 'Core',
// 'CoreN', 'CoreSingleLanguage' or 'CoreCountrySpecific', Pro reports
// 'Professional'. Server SKUs report 'Server*' and are deliberately NOT Home -
// they already carry the redirection components. ProductName is only a fallback
// for an image that leaves EditionID empty; it reads 'Windows 10 Home' on Windows
// 11 too, which is why it cannot be the primary source.
function WindowsEditionIdFromRegistry: string;
begin
  Result := Trim(SafeRegString(HKLM, 'SOFTWARE\Microsoft\Windows NT\CurrentVersion',
    'EditionID', ''));
end;

// /SimulateHomeEdition=Yes (also =1 / =true).
//
// TESTING SWITCH, and the only reason it exists: a Windows Home machine is the
// one place the RDP authorisation path differs (no built-in "Remote Desktop
// Users" group, so the installer creates RDPWrapKit RDP Users and grants the
// logon right to its SID). Pro cannot be turned into Home, so this switch makes
// the installer behave as if it were: IsHomeEdition answers True and the
// built-in group is treated as absent.
//
// What it does NOT do: fake anything on the machine. The real built-in group,
// the real edition and the real policy are left exactly as they are - the
// installer simply stops using the built-in group for the accounts it authorises.
// Every log line affected says "SIMULATION" so a field log can never be mistaken
// for a real Home run.
function IsSimulatingHomeEdition: Boolean;
var
  Raw: string;
begin
  if not SimulateHomeEditionResolved then
  begin
    Raw := Trim(ExpandConstant('{param:SimulateHomeEdition|}'));
    SimulateHomeEdition := (CompareText(Raw, 'yes') = 0) or (CompareText(Raw, '1') = 0) or
      (CompareText(Raw, 'true') = 0);
    SimulateHomeEditionResolved := True;
    if SimulateHomeEdition then
      WriteInstallerLog('SIMULATION: /SimulateHomeEdition=Yes - taking the Windows Home paths on this machine ' +
        '(the built-in Remote Desktop Users group is treated as absent, so "' + GROUP_RDP_AUTH +
        '" is used instead)');
  end;
  Result := SimulateHomeEdition;
end;

// Cached Home/not-Home verdict for this run. Resolved on first use; the first
// resolution is the only one that writes the EDITION line, so the log answers the
// question once no matter how many callers ask.
function IsHomeEdition: Boolean;
var
  EditionId, ProductName: string;
begin
  if not WindowsEditionResolved then
  begin
    WindowsEditionID := WindowsEditionIdFromRegistry;
    EditionId := Lowercase(WindowsEditionID);
    ProductName := Lowercase(Trim(SafeRegString(HKLM,
      'SOFTWARE\Microsoft\Windows NT\CurrentVersion', 'ProductName', '')));
    WindowsEditionIsRealHome := False;
    if EditionId <> '' then
      WindowsEditionIsRealHome := (Copy(EditionId, 1, 4) = 'core')
    else
      WindowsEditionIsRealHome := (Pos(' home', ProductName) > 0);
    // The simulation switch changes what this installer DECIDES; it never changes
    // the real edition answer, which is kept separately for anything that writes
    // to the machine (see IsRealHomeEdition and the Home extras).
    WindowsEditionIsHome := WindowsEditionIsRealHome or IsSimulatingHomeEdition;
    WindowsEditionResolved := True;
    WriteInstallerLog('EDITION: EditionID="' + WindowsEditionID + '" ProductName="' +
      ProductName + '" -> IsHomeEdition=' + BoolToStr(WindowsEditionIsHome) +
      ' (real=' + BoolToStr(WindowsEditionIsRealHome) +
      ' simulated=' + BoolToStr(SimulateHomeEdition) + ')');
  end;
  Result := WindowsEditionIsHome;
end;

// The REAL edition answer, ignoring /SimulateHomeEdition. Used by everything
// that puts files or policy values on the machine (the Home extras), so the
// testing switch can never make a Pro machine receive Home-only system DLLs.
function IsRealHomeEdition: Boolean;
var
  Dummy: Boolean;
begin
  Dummy := IsHomeEdition;   // resolves and caches both verdicts
  Result := WindowsEditionIsRealHome;
end;

// -----------------------------------------------------------------------------
// WINDOWS HOME EXTRAS (UmWrap + EndpWrap)
// -----------------------------------------------------------------------------
// Both files are TermWrap components by llccd (https://github.com/llccd/TermWrap)
// and are installed the way upstream's own setup installs them, with one addition
// upstream leaves to the user: the group policy values UmWrap's USB redirection
// needs are applied here (and put back on uninstall).
//
// -----------------------------------------------------------------------------
// REGISTRY TYPE PROBE AND TYPE-AWARE WRITES (raw advapi32, changes file only)
// -----------------------------------------------------------------------------
// Inno's RegQueryStringValue reads REG_SZ and REG_EXPAND_SZ into the same string and
// cannot say which it read, and RegWriteStringValue always writes REG_SZ. Windows
// itself stores the TermService ServiceDll as REG_EXPAND_SZ holding
// '%SystemRoot%\System32\termsrv.dll', so a revert that wrote it back as REG_SZ
// would quietly change the type of a value it was meant to leave exactly as it was.
// These are the only raw registry calls in this script and they exist for that.
function RegOpenKeyExW(hKey: Cardinal; lpSubKey: String; ulOptions, samDesired: Cardinal;
  var phkResult: Cardinal): Integer;
  external 'RegOpenKeyExW@advapi32.dll stdcall';

function RegQueryValueExW(hKey: Cardinal; lpValueName: String; lpReserved: Cardinal;
  var lpType: Cardinal; lpData: Cardinal; var lpcbData: Cardinal): Integer;
  external 'RegQueryValueExW@advapi32.dll stdcall';

function RegSetValueExW(hKey: Cardinal; lpValueName: String; Reserved, dwType: Cardinal;
  lpData: String; cbData: Cardinal): Integer;
  external 'RegSetValueExW@advapi32.dll stdcall';

function RegCloseKeyW(hKey: Cardinal): Integer;
  external 'RegCloseKey@advapi32.dll stdcall';

// The Win32 HKEY for an Inno Reg* root, or 0 when the root is not one we know.
function RawHKeyFor(const Root: Integer): Cardinal;
begin
  if Root = HKLM then Result := HKLM_HKEY
  else if Root = HKCU then Result := HKCU_HKEY
  else if Root = HKCR then Result := HKCR_HKEY
  else if Root = HKU then Result := HKU_HKEY
  else Result := 0;
end;

// The registry TYPE of a value as the changes file spells it ('REG_SZ',
// 'REG_EXPAND_SZ', 'REG_DWORD'), or '' when the value or its key is not there.
// Only the type is asked for - the data is still read with Inno's own helpers.
function RegQueryValueTypeName(const Root: Integer; const Key, ValueName: string): string;
var
  HKey, ValueType, Size: Cardinal;
  RC: Integer;
begin
  Result := '';
  HKey := 0;
  if RawHKeyFor(Root) = 0 then
    exit;
  if RegOpenKeyExW(RawHKeyFor(Root), Key, 0, KEY_READ_ACCESS, HKey) <> 0 then
    exit;
  try
    ValueType := 0;
    Size := 0;
    // Asking with a NULL buffer and a zero size returns the TYPE without reading the
    // data: the call answers ERROR_SUCCESS or ERROR_MORE_DATA and fills lpType
    // either way, which is all this needs.
    RC := RegQueryValueExW(HKey, ValueName, 0, ValueType, 0, Size);
    if (RC = 0) or (RC = 234) then      // ERROR_SUCCESS / ERROR_MORE_DATA
    begin
      if ValueType = REG_VALUE_TYPE_DWORD then Result := CHG_TYPE_DWORD
      else if ValueType = REG_VALUE_TYPE_EXPAND_SZ then Result := CHG_TYPE_EXPAND_SZ
      else if ValueType = REG_VALUE_TYPE_SZ then Result := CHG_TYPE_SZ
      else
        // A type this file does not carry (REG_MULTI_SZ, REG_BINARY, ...). The caller
        // then assumes REG_SZ, so say so out loud instead of degrading silently.
        LogWarn('RegQueryValueTypeName: ' + Key + '\' + ValueName + ' is type ' +
          IntToStr(ValueType) + ', which the changes file does not record - the value ' +
          'will be restored as REG_SZ');
    end
    else
      LogWarn('RegQueryValueTypeName: RegQueryValueEx failed for ' + Key + '\' + ValueName +
        ' (error ' + IntToStr(RC) + ') - the original type cannot be recorded');
  finally
    RegCloseKeyW(HKey);
  end;
end;

// Writes a string value back with the TYPE the changes file recorded, so a
// REG_EXPAND_SZ original ('%SystemRoot%\System32\termsrv.dll') comes back as
// REG_EXPAND_SZ. Anything that is not REG_EXPAND_SZ goes through Inno's own
// RegWriteStringValue. A missing key is created first, so the text is never lost
// just because the type could not be set afterwards.
function RegWriteStringAsType(const Root: Integer; const Key, ValueName, Value,
  ValueType: string): Boolean;
var
  HKey: Cardinal;
begin
  Result := False;
  if CompareText(ValueType, CHG_TYPE_EXPAND_SZ) <> 0 then
  begin
    Result := RegWriteStringValue(Root, Key, ValueName, Value);
    exit;
  end;
  HKey := 0;
  if (RawHKeyFor(Root) = 0) or
     (RegOpenKeyExW(RawHKeyFor(Root), Key, 0, KEY_WRITE_ACCESS, HKey) <> 0) then
  begin
    // The key is gone: let Inno create it from the text, then try once more for the
    // type. Never leave the value missing just to be right about its type.
    if not RegWriteStringValue(Root, Key, ValueName, Value) then
      exit;
    if RegOpenKeyExW(RawHKeyFor(Root), Key, 0, KEY_WRITE_ACCESS, HKey) <> 0 then
    begin
      LogWarn('RegWriteStringAsType: ' + Key + '\' + ValueName +
        ' was created as REG_SZ - the recorded type ' + ValueType + ' could not be set');
      Result := True;
      exit;
    end;
  end;
  try
    Result := RegSetValueExW(HKey, ValueName, 0, REG_VALUE_TYPE_EXPAND_SZ, Value,
      (Length(Value) + 1) * 2) = 0;
  finally
    RegCloseKeyW(HKey);
  end;
end;

// -----------------------------------------------------------------------------
// THE CHANGES FILE ({app}\system-changes.ini)
// -----------------------------------------------------------------------------
// Every change the installer makes is written to a plain-text INI: one [Section]
// per changed item, a ';' comment block that says what the item is and why it was
// changed, and BOTH values -
//   Original...  what the machine had BEFORE the installer ran (<absent> = nothing)
//   New...       what the installer wrote instead (<absent> = the installer removed
//                the value, so the restore puts Original back and nothing else)
// so a person can read the file and put the machine back by hand, and the
// uninstaller restores from it instead of re-deriving fixed "stock" values.
// Nothing is parked in the registry: apart from the hooks themselves, the machine's
// registry stays exactly as Windows and TermWrap left it.
//
// Section families (the restore picks the handler from this prefix, and only this):
//   Registry.<what>     a registry value. Fields: Root, Key, Value, Type, Original,
//                       New. Type is REG_SZ / REG_EXPAND_SZ / REG_DWORD, so a value
//                       Windows stored as REG_EXPAND_SZ comes back as REG_EXPAND_SZ.
//   File.<what>         a file copied into (or replaced in) a system folder. Fields:
//                       Path, Original (present|<absent>), OriginalBackup (a copy of
//                       the bytes in {app}\backup), New, NewSize.
//   Certificate.<what>  a certificate the installer created and/or trusted. Fields:
//                       Subject, Thumbprint, CreatedByInstaller, AddedToTrustedRoot,
//                       TrustedCertThumbprintsBefore, TrustedCertThumbprintsAfter.
// A prefix that is not one of these is left alone (and reported), so an older
// build's file can never be misread.
//
// Deliberately NOT recorded here: RDP shortcuts (the .rdp files, which the user
// asked for and may keep), user accounts (handled by the Remove Users option), the
// files staged in {app} (the uninstaller removes the folder) and the disabled "RDP
// Wrapper Autoupdate" scheduled task (which must stay disabled).
//
// Rules the writer keeps:
//   * a section is only written AFTER the change was really made, and only when the
//     value actually differed from what was there (RegApplyAndRecord*);
//   * the Original is never rewritten - when a section is already in the file its
//     recorded Original wins over the value this run just read, so running the
//     installer again can never turn "what was here before" into "what we wrote";
//   * sections are named after the family above and the restore walks every
//     section, so a new kind of change needs no change to the restore.

function ChangesFilePath: string;
begin
  Result := AppBin(FILE_SYSTEM_CHANGES);
end;

// Where the bytes of a system file that was already on the machine are kept after
// the installer replaced it. Next to the changes file, so it goes away with it.
function ChangesBackupDir: string;
begin
  Result := AppBin(CHANGES_BACKUP_DIR);
end;

procedure AddChangeComment(SL: TStringList; const Text: string);
begin
  SL.Add('; ' + Text);
end;

// Drops a leading byte-order mark. A generated PowerShell script writes its output
// with "Add-Content -Encoding UTF8", which puts a BOM at the start of the file; a
// machine-readable marker line that happens to be that first line would otherwise miss
// its prefix match ("ROOT=..." read as "\xFEFFRO...") and the caller would report the
// certificate as still in the store although it was removed.
function StripBom(const S: string): string;
begin
  if (Length(S) > 0) and (S[1] = #$FEFF) then
    Result := Copy(S, 2, Length(S))
  else
    Result := S;
end;

// Loads the changes file into SL. False when there is none (or it cannot be read),
// which is also the answer to "does this machine have anything recorded".
function ChangesFileLoad(SL: TStringList): Boolean;
begin
  Result := False;
  if not FileExists(ChangesFilePath) then
    exit;
  try
    SL.LoadFromFile(ChangesFilePath);
    Result := True;
  except
    LogWarn('ChangesFile: ' + ChangesFilePath + ' could not be read - treated as empty');
    SL.Clear;
    Result := False;
  end;
end;

procedure ChangesFileSave(SL: TStringList);
begin
  ForceDirectories(ExtractFileDir(ChangesFilePath));
  try
    SL.SaveToFile(ChangesFilePath);
    LogDebug('ChangesFile: wrote ' + ChangesFilePath + ' (' + IntToStr(SL.Count) + ' lines)');
  except
    LogWarn('ChangesFile: could not write ' + ChangesFilePath);
  end;
end;

// The header and [Info] block a new changes file starts with. Written once: a later
// run only adds or refreshes the sections below it.
procedure ChangesFileAddHeader(SL: TStringList);
begin
  SL.Add('; ============================================================================');
  SL.Add('; RDPWrapKit - every change this installer made to Windows');
  SL.Add('; ============================================================================');
  SL.Add('; Each [Section] below is ONE thing the installer changed on this machine. A');
  SL.Add('; section is only ever written AFTER the change was really made, and only when');
  SL.Add('; the machine really held something else before.');
  SL.Add(';');
  SL.Add('; How to read a section:');
  SL.Add(';   the "What:" lines say what the item is,');
  SL.Add(';   the "Why:"  lines say why the installer changed it,');
  SL.Add(';   the "Undo:" lines say how to put it back BY HAND,');
  SL.Add(';   Original = what the machine had BEFORE the installer ran,');
  SL.Add(';   New      = what the installer wrote instead,');
  SL.Add(';   ' + CHG_ABSENT + ' = there was nothing there at all (and, as a New value,');
  SL.Add(';              that the installer removed the value).');
  SL.Add(';');
  SL.Add('; Section names say which kind of thing was changed:');
  SL.Add(';   [Registry.<what>]     a registry value - Root, Key, Value, Type, Original, New.');
  SL.Add(';                         Type is REG_SZ, REG_EXPAND_SZ or REG_DWORD, so the value');
  SL.Add(';                         is put back with the type it had, not just the text.');
  SL.Add(';   [File.<what>]         a file copied into a system folder - Path, Original');
  SL.Add(';                         (present/' + CHG_ABSENT + '), OriginalBackup (the saved bytes in');
  SL.Add(';                         the ' + CHANGES_BACKUP_DIR + ' folder next to this file), New, NewSize.');
  SL.Add(';   [Certificate.<what>]  a certificate the installer created and trusted -');
  SL.Add(';                         Subject, Thumbprint, CreatedByInstaller,');
  SL.Add(';                         AddedToTrustedRoot, TrustedCertThumbprintsBefore/After.');
  SL.Add(';');
  SL.Add('; To undo ONE change by hand: put the Original back and follow the "Undo:" line.');
  SL.Add('; To undo EVERYTHING at once: run RDPWrapKit-Setup.exe, choose Uninstall, and it');
  SL.Add('; restores from this file. An Original is never rewritten, so running the');
  SL.Add('; installer again can never turn "what was there before" into "what we wrote".');
  SL.Add(';');
  SL.Add('; Deliberately NOT listed here, because the installer does not undo them:');
  SL.Add(';   * the RDP shortcuts (.rdp files and desktop shortcuts) - they are yours;');
  SL.Add(';   * any user account - see the "Remove Users" option in the installer;');
  SL.Add(';   * the files in the install folder - the uninstaller removes the folder;');
  SL.Add(';   * the "RDP Wrapper Autoupdate" scheduled task - it is disabled on purpose and');
  SL.Add(';     stays disabled, because it would re-apply RDP Wrapper over TermWrap.');
  SL.Add(';');
  SL.Add('; If the uninstall could not put something back (for example a value somebody');
  SL.Add('; changed by hand since the install), this file is kept and a copy is left in');
  SL.Add('; ' + ExpandConstant('{commonappdata}\') + '\' + CHANGES_KEEP_BASE + '\<date-time>\ so it survives');
  SL.Add('; the install folder being removed.');
  SL.Add('');
  SL.Add('[Info]');
  SL.Add('Installer=RDPWrapKit {#APP_VERSION_STRING}');
  SL.Add('Build=' + BUILD_FINGERPRINT);
  SL.Add('Windows=' + WindowsProductNameFromRegistry + ' (' + WindowsEditionID + ')');
  SL.Add('Written=' + GetDateTimeString('yyyy-mm-dd hh:nn:ss', #0, #0));
end;

// Index of the '[Section]' line, or -1.
function ChangesFileFindSection(SL: TStringList; const Section: string): Integer;
var
  i: Integer;
begin
  Result := -1;
  for i := 0 to SL.Count - 1 do
    if CompareText(Trim(SL[i]), '[' + Section + ']') = 0 then
    begin
      Result := i;
      exit;
    end;
end;

// Index of the line that starts the next section, or SL.Count.
function ChangesFileSectionEnd(SL: TStringList; SectionStart: Integer): Integer;
var
  i: Integer;
  Line: string;
begin
  Result := SL.Count;
  for i := SectionStart + 1 to SL.Count - 1 do
  begin
    Line := Trim(SL[i]);
    if (Line <> '') and (Line[1] = '[') then
    begin
      Result := i;
      exit;
    end;
  end;
end;

// Index of the 'FieldName=...' line inside the section starting at SectionStart.
function ChangesFileFindField(SL: TStringList; SectionStart: Integer;
  const FieldName: string): Integer;
var
  i: Integer;
  Line, Prefix: string;
begin
  Result := -1;
  Prefix := Lowercase(FieldName) + '=';
  for i := SectionStart + 1 to SL.Count - 1 do
  begin
    Line := Trim(SL[i]);
    if (Line <> '') and (Line[1] = '[') then
      exit;                        // the next section started: this one is done
    if Copy(Lowercase(Line), 1, Length(Prefix)) = Prefix then
    begin
      Result := i;
      exit;
    end;
  end;
end;

// Value of FieldName in a section already located at SectionStart ('' when absent).
function ChangesFileFieldAt(SL: TStringList; SectionStart: Integer;
  const FieldName: string): string;
var
  Idx: Integer;
  Line: string;
begin
  Result := '';
  Idx := ChangesFileFindField(SL, SectionStart, FieldName);
  if Idx < 0 then
    exit;
  Line := SL[Idx];
  Result := Trim(Copy(Line, Pos('=', Line) + 1, Length(Line)));
end;

// Value of FieldName in Section, read straight from the file ('' when missing).
function ChangesFileRead(const Section, FieldName: string): string;
var
  SL: TStringList;
  Start: Integer;
begin
  Result := '';
  SL := TStringList.Create;
  try
    if not ChangesFileLoad(SL) then
      exit;
    Start := ChangesFileFindSection(SL, Section);
    if Start < 0 then
      exit;
    Result := ChangesFileFieldAt(SL, Start, FieldName);
  finally
    SL.Free;
  end;
end;

// True when the file already carries this section.
function ChangesFileHasSection(const Section: string): Boolean;
var
  SL: TStringList;
begin
  Result := False;
  SL := TStringList.Create;
  try
    if not ChangesFileLoad(SL) then
      exit;
    Result := (ChangesFileFindSection(SL, Section) >= 0);
  finally
    SL.Free;
  end;
end;

procedure SLDeleteRange(SL: TStringList; StartIdx, EndIdx: Integer);
var
  i: Integer;
begin
  // From the end, so the earlier indexes stay valid.
  for i := EndIdx - 1 downto StartIdx do
    SL.Delete(i);
end;

// Writes one section, or replaces it when it is already there. Fields is a list of
// 'Name=Value' lines and CommentLines a list of '; ...' lines written above them.
// The caller has already resolved the Original (it keeps the one recorded in the
// file when there is one - see RecordRegistryChange), so replacing the whole section
// is what keeps the field order and the comments up to date as well.
procedure ChangesFileWriteSection(const Section: string; CommentLines, Fields: TStringList);
var
  SL: TStringList;
  Start, Stop, i: Integer;
begin
  SL := TStringList.Create;
  try
    if not ChangesFileLoad(SL) then
      ChangesFileAddHeader(SL);
    Start := ChangesFileFindSection(SL, Section);
    if Start >= 0 then
    begin
      Stop := ChangesFileSectionEnd(SL, Start);
      SLDeleteRange(SL, Start, Stop);
      // no dangling blank line left behind by the section that was removed
      while (Start < SL.Count) and (Trim(SL[Start]) = '') do
        SL.Delete(Start);
    end
    else if SL.Count > 0 then
      SL.Add('');
    SL.Add('[' + Section + ']');
    for i := 0 to CommentLines.Count - 1 do
      SL.Add(CommentLines[i]);
    for i := 0 to Fields.Count - 1 do
      SL.Add(Fields[i]);
    ChangesFileSave(SL);
  finally
    SL.Free;
  end;
end;

// Records one registry value change. OriginalValue is what this run read from the
// machine before writing NewValue; when the file already describes the item, the
// Original recorded earlier is kept instead - that is the state to go back to.
procedure RecordRegistryChange(const Section: string; CommentLines: TStringList;
  const RootName, Key, ValueName, ValueType, OriginalValue, NewValue: string);
var
  Fields: TStringList;
  KeptOriginal: string;
begin
  Fields := TStringList.Create;
  try
    if ChangesFileHasSection(Section) then
      KeptOriginal := ChangesFileRead(Section, CHG_ORIGINAL)
    else
      KeptOriginal := OriginalValue;
    if KeptOriginal <> OriginalValue then
      LogInfo('ChangesFile: ' + Section + ' keeps the original an earlier run recorded (' +
        KeptOriginal + '); this run read ' + OriginalValue);
    Fields.Add(CHG_ROOT + '=' + RootName);
    Fields.Add(CHG_KEY + '=' + Key);
    Fields.Add(CHG_VALUE + '=' + ValueName);
    Fields.Add(CHG_TYPE + '=' + ValueType);
    Fields.Add(CHG_ORIGINAL + '=' + KeptOriginal);
    Fields.Add(CHG_NEW + '=' + NewValue);
    ChangesFileWriteSection(Section, CommentLines, Fields);
    LogAudit('changes-file', 'record-registry', Key + '\' + ValueName, 'recorded', 'restore-record');
  finally
    Fields.Free;
  end;
end;

// ---------------------------------------------------------------------------
// WRITE AND RECORD IN ONE STEP
// ---------------------------------------------------------------------------
// The install flow must never be able to write a value without recording it, and
// must never record a value it did not really change. These helpers do both: read
// what the machine has now (data AND type), apply the write through the RegApply*
// wrappers everything else already uses, and only write a section when the value
// really differed. Returns the RegApply* result (True = the value is now what was
// asked for, whether or not a write was needed).

// Records a value the installer DELETED (New=<absent>) so the restore puts the
// Original back. Nothing in the current install flow deletes a value - this exists
// so the file format stays complete and a future delete is not the thing that has
// to invent it.
function RegDeleteAndRecordDWord(const Section: string; CommentLines: TStringList;
  const Root: Integer; const RootName, Key, ValueName, Why: string): Boolean;
var
  Original: string;
  Old: Cardinal;
  ValueType: string;
begin
  Result := False;
  Original := CHG_ABSENT;
  if not RegQueryDWordValue(Root, Key, ValueName, Old) then
  begin
    LogDebug('RegDeleteAndRecordDWord: ' + Key + '\' + ValueName +
      ' is not there - nothing to delete, nothing recorded');
    Result := True;
    exit;
  end;
  Original := IntToStr(Old);
  ValueType := RegQueryValueTypeName(Root, Key, ValueName);
  if ValueType = '' then ValueType := CHG_TYPE_DWORD;
  Result := RegDeleteValue(Root, Key, ValueName);
  if not Result then
  begin
    LogWarn('RegDeleteAndRecordDWord: could not delete ' + Key + '\' + ValueName);
    LogAudit('registry-change', 'delete-dword', Key + '\' + ValueName, 'delete-failed', Why);
    exit;
  end;
  LogAudit('registry-change', 'delete-dword', Key + '\' + ValueName, 'deleted', Why);
  RecordRegistryChange(Section, CommentLines, RootName, Key, ValueName, ValueType,
    Original, CHG_ABSENT);
end;

function RegApplyAndRecordDWord(const Section: string; CommentLines: TStringList;
  const Root: Integer; const RootName, Key, ValueName: string;
  const NewValue: Cardinal; const Why: string): Boolean;
var
  Original, ValueType: string;
  Old: Cardinal;
begin
  Original := CHG_ABSENT;
  if RegQueryDWordValue(Root, Key, ValueName, Old) then
    Original := IntToStr(Old);
  ValueType := RegQueryValueTypeName(Root, Key, ValueName);
  if ValueType = '' then ValueType := CHG_TYPE_DWORD;

  Result := RegApplyDWord(Root, Key, ValueName, NewValue, Why);
  if not Result then
    exit;                                  // the write failed: nothing was changed
  if Original = IntToStr(NewValue) then
  begin
    LogDebug('RegApplyAndRecordDWord: ' + Key + '\' + ValueName +
      ' already holds ' + Original + ' - nothing recorded');
    exit;
  end;
  RecordRegistryChange(Section, CommentLines, RootName, Key, ValueName, ValueType,
    Original, IntToStr(NewValue));
end;

function RegApplyAndRecordString(const Section: string; CommentLines: TStringList;
  const Root: Integer; const RootName, Key, ValueName, NewValue, Why: string): Boolean;
var
  Original, ValueType, Old: string;
begin
  Original := CHG_ABSENT;
  if RegQueryStringValue(Root, Key, ValueName, Old) then
    Original := Old;
  ValueType := RegQueryValueTypeName(Root, Key, ValueName);
  if ValueType = '' then ValueType := CHG_TYPE_SZ;

  Result := RegApplyString(Root, Key, ValueName, NewValue, Why);
  if not Result then
    exit;
  if (Original <> CHG_ABSENT) and (CompareText(Trim(Original), Trim(NewValue)) = 0) then
  begin
    LogDebug('RegApplyAndRecordString: ' + Key + '\' + ValueName +
      ' already holds that value - nothing recorded');
    exit;
  end;
  RecordRegistryChange(Section, CommentLines, RootName, Key, ValueName, ValueType,
    Original, NewValue);
end;

// Yes/no as the changes file spells it (the certificate section is the one place a
// boolean is written down instead of the value that was written).
function ChangeYesNo(const Value: Boolean): string;
begin
  if Value then Result := CHG_YES else Result := CHG_NO;
end;

// Same idea for a service account: SvcEnsureServiceAccount changes it through the
// Service Control Manager (in-process, no sc.exe), and what the SCM stores is the
// service's own ObjectName value - so the change is recorded as a registry value
// (what it really was -> what the SCM was told to set), and the restore can put both
// the registry value and the SCM's copy back. Returns the SvcEnsureServiceAccount
// result; nothing is recorded when the account already was the requested one.
function SvcEnsureServiceAccountRecorded(const Section: string; CommentLines: TStringList;
  const ServiceName, AccountName, Why: string): Boolean;
var
  Original: string;
begin
  Original := CHG_ABSENT;
  if RegQueryStringValue(HKLM, 'SYSTEM\CurrentControlSet\Services\' + ServiceName,
    'ObjectName', Original) then
    LogDebug('SvcEnsureServiceAccountRecorded: ' + ServiceName + ' ObjectName was "' +
      Original + '"')
  else
    Original := CHG_ABSENT;

  Result := SvcEnsureServiceAccount(ServiceName, AccountName);
  if not Result then
  begin
    LogWarn('SvcEnsureServiceAccountRecorded: could not set the ' + ServiceName +
      ' account - nothing recorded');
    exit;
  end;
  if CompareText(Trim(Original), Trim(AccountName)) = 0 then
  begin
    LogDebug('SvcEnsureServiceAccountRecorded: ' + ServiceName + ' already ran as ' +
      AccountName + ' - nothing recorded');
    exit;
  end;
  RecordRegistryChange(Section, CommentLines, 'HKLM',
    'SYSTEM\CurrentControlSet\Services\' + ServiceName, 'ObjectName', CHG_TYPE_SZ,
    Original, AccountName);
end;

// Records the certificate change (see the [Certificate.*] family in the header block
// above). When the file already describes it, the FIRST run's answer wins: a second
// install finds the certificate 'reused' and 'present' in the root store, and writing
// that down would record a state in which there would be "nothing to undo" - the
// opposite of what the uninstall needs.
procedure RecordCertificateChange(const Section: string; CommentLines: TStringList;
  const Subject, Thumbprint, CreatedByInstaller, AddedToTrustedRoot,
  TrustedBefore, TrustedAfter: string);
var
  Fields: TStringList;
  KeptCreated, KeptAdded, KeptBefore: string;
begin
  Fields := TStringList.Create;
  try
    if ChangesFileHasSection(Section) then
    begin
      KeptCreated := ChangesFileRead(Section, CHG_CREATED_BY_INSTALLER);
      KeptAdded := ChangesFileRead(Section, CHG_ADDED_TO_TRUSTED_ROOT);
      KeptBefore := ChangesFileRead(Section, CHG_TRUSTED_BEFORE);
      LogInfo('ChangesFile: ' + Section + ' keeps the certificate state an earlier run ' +
        'recorded (created=' + KeptCreated + ', added to Trusted Root=' + KeptAdded + ')');
    end
    else
    begin
      KeptCreated := CreatedByInstaller;
      KeptAdded := AddedToTrustedRoot;
      KeptBefore := TrustedBefore;
    end;
    Fields.Add(CHG_SUBJECT + '=' + Subject);
    Fields.Add(CHG_THUMBPRINT + '=' + Thumbprint);
    Fields.Add(CHG_CREATED_BY_INSTALLER + '=' + KeptCreated);
    Fields.Add(CHG_ADDED_TO_TRUSTED_ROOT + '=' + KeptAdded);
    Fields.Add(CHG_TRUSTED_BEFORE + '=' + KeptBefore);
    Fields.Add(CHG_TRUSTED_AFTER + '=' + TrustedAfter);
    ChangesFileWriteSection(Section, CommentLines, Fields);
    LogAudit('changes-file', 'record-certificate', Thumbprint, 'recorded', 'restore-record');
  finally
    Fields.Free;
  end;
end;

// Records one file change. OriginalPresent says whether the file was already on the
// machine; when it was, BackupPath names the copy of its bytes that the restore puts
// back, and NewSize is the size of the copy the installer leaves in place (the
// restore uses it to tell its own copy from anything put there later).
procedure RecordFileChange(const Section: string; CommentLines: TStringList;
  const DestPath, NewDesc: string; const OriginalPresent: Boolean;
  const BackupPath, NewSize: string);
var
  Fields: TStringList;
  OriginalText, KeptBackup: string;
begin
  Fields := TStringList.Create;
  try
    if ChangesFileHasSection(Section) then
    begin
      // Already described by an earlier run: its Original and the backup it saved
      // are the state to go back to, not what this run sees (our own copy).
      OriginalText := ChangesFileRead(Section, CHG_ORIGINAL);
      KeptBackup := ChangesFileRead(Section, CHG_ORIGINAL_BACKUP);
    end
    else
    begin
      if OriginalPresent then
        OriginalText := CHG_PRESENT
      else
        OriginalText := CHG_ABSENT;
      KeptBackup := BackupPath;
    end;
    Fields.Add(CHG_PATH + '=' + DestPath);
    Fields.Add(CHG_ORIGINAL + '=' + OriginalText);
    if (OriginalText = CHG_PRESENT) and (KeptBackup <> '') then
      Fields.Add(CHG_ORIGINAL_BACKUP + '=' + KeptBackup);
    Fields.Add(CHG_NEW + '=' + NewDesc);
    Fields.Add(CHG_NEW_SIZE + '=' + NewSize);
    ChangesFileWriteSection(Section, CommentLines, Fields);
    LogAudit('changes-file', 'record-file', DestPath, 'recorded', 'restore-record');
  finally
    Fields.Free;
  end;
end;

// Copies a system file into place and records the change in the changes file.
//
// A file that is already there is copied to the backup folder first, so the restore
// can put its exact bytes back - and a newer build still wins over an older copy,
// which is what an upgrade needs. When the changes file already describes this
// item, the backup the FIRST run made is left alone: what is on disk now is this
// installer's own copy, and backing that up would destroy the original.
function InstallHomeSysFile(const SrcPath, DestPath, Section: string;
  CommentLines: TStringList): Boolean;
var
  BackupPath: string;
  OriginalPresent: Boolean;
begin
  Result := False;
  BackupPath := '';
  OriginalPresent := FileExists(DestPath) and (not ChangesFileHasSection(Section));
  if OriginalPresent then
  begin
    ForceDirectories(ChangesBackupDir);
    BackupPath := ChangesBackupDir + '\' + ExtractFileName(DestPath);
    if not CopyFile(DestPath, BackupPath, False) then
    begin
      LogWarn('HomeExtras: could not back up the existing ' + DestPath +
        ' - it is NOT being replaced');
      LogAudit('file-op', 'backup', DestPath, 'failed', 'restore-record');
      exit;
    end;
    LogInfo('HomeExtras: backed up the existing ' + DestPath + ' to ' + BackupPath);
  end;
  if not CopyFile(SrcPath, DestPath, False) then
  begin
    LogWarn('HomeExtras: could not copy ' + SrcPath + ' -> ' + DestPath);
    LogAudit('file-op', 'copy', DestPath, 'failed', 'restore-record');
    exit;
  end;
  Result := True;
  LogInfo('HomeExtras: installed ' + DestPath + ' (' +
    IntToStr(WinGetFileSize(DestPath)) + ' bytes)');
  LogAudit('file-op', 'copy', DestPath, 'installed', 'restore-record');
  RecordFileChange(Section, CommentLines, DestPath,
    'copied from ' + SrcPath + ' (' + IntToStr(WinGetFileSize(SrcPath)) + ' bytes)',
    OriginalPresent, BackupPath, IntToStr(WinGetFileSize(DestPath)));
end;

// 'HKLM' -> HKLM and so on. Anything unknown maps to HKLM, the only root this
// installer writes.
function ChangesRootKey(const RootName: string): Integer;
begin
  if CompareText(RootName, 'HKCU') = 0 then Result := HKCU
  else if CompareText(RootName, 'HKCR') = 0 then Result := HKCR
  else if CompareText(RootName, 'HKU') = 0 then Result := HKU
  else Result := HKLM;
end;

// The first component of a registry path ('S-1-5-21-...' from
// 'S-1-5-21-...\Software\...'), which is the key that has to be there for a per-user
// value under HKU to be reachable at all.
function FirstPathComponent(const Path: string): string;
var
  p: Integer;
begin
  p := Pos('\', Path);
  if p > 0 then
    Result := Copy(Path, 1, p - 1)
  else
    Result := Path;
end;

// Puts one recorded registry value back. It is only touched while the machine still
// holds exactly the New value from the file: if something else changed it since the
// install, that is somebody's decision and this leaves it alone (and reports the
// item as not restored, so the changes file is kept as evidence).
function RestoreRegistryFromChanges(const Section: string): Boolean;
var
  RootName, Key, ValueName, ValueType, Original, NewValue, CurrentStr: string;
  SvcName: string;
  Root: Integer;
  CurrentDword: Cardinal;
  StillOurs: Boolean;
begin
  Result := False;
  RootName := ChangesFileRead(Section, CHG_ROOT);
  Key := ChangesFileRead(Section, CHG_KEY);
  ValueName := ChangesFileRead(Section, CHG_VALUE);
  ValueType := ChangesFileRead(Section, CHG_TYPE);
  Original := ChangesFileRead(Section, CHG_ORIGINAL);
  NewValue := ChangesFileRead(Section, CHG_NEW);
  if (Key = '') or (ValueName = '') then
  begin
    LogWarn('Restore [' + Section + ']: the section is incomplete - skipped');
    exit;
  end;
  Root := ChangesRootKey(RootName);

  // A per-user value under HKU can only be checked while that user's hive is loaded.
  // When it is not, the value is neither visible nor restorable now - and it WOULD
  // come back the moment that user logs on, so this must not be counted as restored.
  if (CompareText(RootName, 'HKU') = 0) and (not RegKeyExists(HKU, FirstPathComponent(Key))) then
  begin
    LogWarn('Restore [' + Section + ']: the hive of that user is not loaded, so ' + Key +
      '\' + ValueName + ' cannot be checked or put back now - it is left as it is and the ' +
      'change is reported as NOT restored');
    LogAudit('registry-change', 'restore', Key + '\' + ValueName, 'skipped-hive-not-loaded',
      'restore-record');
    exit;
  end;

  if NewValue = CHG_ABSENT then
    // The installer REMOVED this value, so the machine still shows the install's
    // work exactly while the value is still gone.
    StillOurs := (not RegQueryStringValue(Root, Key, ValueName, CurrentStr)) and
      (not RegQueryDWordValue(Root, Key, ValueName, CurrentDword))
  else if CompareText(ValueType, CHG_TYPE_DWORD) = 0 then
    StillOurs := RegQueryDWordValue(Root, Key, ValueName, CurrentDword) and
      (IntToStr(CurrentDword) = NewValue)
  else
    StillOurs := RegQueryStringValue(Root, Key, ValueName, CurrentStr) and
      (CompareText(Trim(CurrentStr), Trim(NewValue)) = 0);

  if not StillOurs then
  begin
    LogWarn('Restore [' + Section + ']: ' + Key + '\' + ValueName +
      ' no longer holds what the installer wrote (' + NewValue + ') - left alone');
    LogAudit('registry-change', 'restore', Key + '\' + ValueName, 'skipped-changed', 'restore-record');
    exit;
  end;

  if Original = CHG_ABSENT then
  begin
    Result := RegDeleteValue(Root, Key, ValueName);
    if Result then
      LogInfo('Restore [' + Section + ']: removed ' + Key + '\' + ValueName +
        ' (it did not exist before the install)')
    else
      LogWarn('Restore [' + Section + ']: could not remove ' + Key + '\' + ValueName);
    LogAudit('registry-change', 'delete-value', Key + '\' + ValueName,
      BoolToStr(Result), 'restore-record');
    exit;
  end;

  if CompareText(ValueType, CHG_TYPE_DWORD) = 0 then
    Result := RegApplyDWord(Root, Key, ValueName, StrToIntDef(Original, 0), 'restore-record')
  else
  begin
    // Written back with the TYPE the file recorded, so a REG_EXPAND_SZ original
    // ('%SystemRoot%\System32\termsrv.dll') is not silently turned into REG_SZ.
    Result := RegWriteStringAsType(Root, Key, ValueName, Original, ValueType);
    if Result then
      LogAudit('registry-change', 'set-string', Key + '\' + ValueName, 'restored',
        'restore-record');
  end;
  if Result then
    LogInfo('Restore [' + Section + ']: ' + Key + '\' + ValueName + ' = ' + Original +
      ' (' + ValueType + ', as it was before the install)')
  else
    LogWarn('Restore [' + Section + ']: could not restore ' + Key + '\' + ValueName);

  // A service account is cached by the Service Control Manager, so putting the
  // ObjectName value back is not enough on its own: the SCM has to be told as well, or
  // the service keeps running as the account the installer set until the next reboot.
  if Result and (CompareText(ValueName, 'ObjectName') = 0) and
     (Pos('SYSTEM\CurrentControlSet\Services\', Key) = 1) then
  begin
    SvcName := Copy(Key, Length('SYSTEM\CurrentControlSet\Services\') + 1, Length(Key));
    if Pos('\', SvcName) = 0 then
    begin
      if SvcEnsureServiceAccount(SvcName, Original) then
        LogInfo('Restore [' + Section + ']: told the Service Control Manager that ' +
          SvcName + ' runs as ' + Original)
      else
        LogWarn('Restore [' + Section + ']: the ObjectName value is back but the Service ' +
          'Control Manager was not told - ' + SvcName + ' keeps the account the installer ' +
          'set until the next reboot');
    end;
  end;
end;

// Puts one recorded file back: the saved bytes when the machine had a file of that
// name before the install, otherwise it removes the copy the installer put there.
// A DLL a running process has loaded cannot be deleted now, so its delete is
// scheduled for the next boot instead of being reported as removed.
function RestoreFileFromChanges(const Section: string): Boolean;
var
  DestPath, Original, BackupPath, NewSize, CurSize: string;
begin
  Result := False;
  DestPath := ChangesFileRead(Section, CHG_PATH);
  Original := ChangesFileRead(Section, CHG_ORIGINAL);
  BackupPath := ChangesFileRead(Section, CHG_ORIGINAL_BACKUP);
  NewSize := ChangesFileRead(Section, CHG_NEW_SIZE);
  if DestPath = '' then
  begin
    LogWarn('Restore [' + Section + ']: the section has no Path - skipped');
    exit;
  end;
  if not FileExists(DestPath) then
  begin
    LogInfo('Restore [' + Section + ']: ' + DestPath + ' is already gone - nothing to undo');
    Result := True;
    exit;
  end;
  CurSize := IntToStr(WinGetFileSize(DestPath));
  if (NewSize <> '') and (CurSize <> NewSize) then
  begin
    LogWarn('Restore [' + Section + ']: ' + DestPath + ' is not the copy the installer put there (' +
      CurSize + ' bytes, expected ' + NewSize + ') - left alone');
    LogAudit('file-op', 'restore', DestPath, 'skipped-changed', 'restore-record');
    exit;
  end;

  if (Original = CHG_PRESENT) and (BackupPath <> '') then
  begin
    if not FileExists(BackupPath) then
    begin
      LogWarn('Restore [' + Section + ']: the saved original ' + BackupPath +
        ' is missing - ' + DestPath + ' was left as it is');
      exit;
    end;
    Result := CopyFile(BackupPath, DestPath, False);
    if Result then
      LogInfo('Restore [' + Section + ']: ' + DestPath + ' put back from ' + BackupPath)
    else
      LogWarn('Restore [' + Section + ']: could not put ' + DestPath + ' back from ' + BackupPath);
    LogAudit('file-op', 'restore', DestPath, BoolToStr(Result), 'restore-record');
    exit;
  end;

  if DeleteFile(DestPath) then
  begin
    Result := True;
    LogInfo('Restore [' + Section + ']: removed ' + DestPath +
      ' (it did not exist before the install)');
    LogAudit('file-op', 'delete', DestPath, 'removed', 'restore-record');
    exit;
  end;
  if MoveFileExW(DestPath, 0, MOVEFILE_DELAY_UNTIL_REBOOT) then
  begin
    Result := True;
    LogWarn('Restore [' + Section + ']: ' + DestPath +
      ' is in use; Windows removes it at the next restart');
    LogAudit('file-op', 'delete-delayed', DestPath, 'scheduled', 'restore-record');
  end
  else
    LogWarn('Restore [' + Section + ']: could not remove ' + DestPath + ' (still in use?)');
end;

// ---------------------------------------------------------------------------
// CERTIFICATE RESTORE
// ---------------------------------------------------------------------------
// The certificate work is the one change in the file that is neither a registry value
// nor a file: a self-signed code-signing certificate the installer created in
// LocalMachine\My, the same certificate put into LocalMachine\Root (so the .rdp files
// it signs are accepted), and its thumbprint appended to the Terminal Services
// TrustedCertThumbprints policy value. Undoing it means:
//   * take the certificate out of LocalMachine\Root - only when the installer was the
//     one that put it there (AddedToTrustedRoot=yes);
//   * take it out of LocalMachine\My (which also drops its private key) - only when
//     the installer was the one that created it (CreatedByInstaller=yes);
//   * put TrustedCertThumbprints back the way it was, which for a value that did not
//     exist before the install means removing the value again.
//
// There is no certificate-store API in Pascal Script, so the two store deletes are
// done by a small generated PowerShell script - the same approach the create side
// uses. The registry value is handled here, so it is logged and audited like every
// other registry change.

// The script that takes the recorded certificate out of the two stores. It reports one
// machine-readable line per store (ROOT=removed|absent|failed|skipped and MY=...), so
// the caller can tell "removed", "was already gone" and "could not be removed" apart.
function BuildRemoveSigningCertScript: string;
begin
  Result :=
    'param([string]$OutPath, [string]$DonePath, [string]$PidPath, [string]$Thumbprint, [string]$RemoveRoot, [string]$RemoveMy)' + #13#10 +
    'Set-Content -LiteralPath $PidPath -Value $PID -Encoding ASCII -Force' + #13#10 +
    '$ErrorActionPreference = ''Stop''' + #13#10 +
    '$rc = 0' + #13#10 +
    'function Emit([string]$m) { try { Add-Content -LiteralPath $OutPath -Value $m -Encoding UTF8 } catch { } }' + #13#10 +
    'function RemoveFromStore([string]$StoreName, [string]$Thumb, [string]$Tag) {' + #13#10 +
    '  $store = $null' + #13#10 +
    '  try {' + #13#10 +
    '    $store = [System.Security.Cryptography.X509Certificates.X509Store]::new($StoreName, ''LocalMachine'')' + #13#10 +
    '    $store.Open([System.Security.Cryptography.X509Certificates.OpenFlags]::ReadWrite)' + #13#10 +
    '    $found = $null' + #13#10 +
    '    foreach ($c in $store.Certificates) { if ($c.Thumbprint -eq $Thumb) { $found = $c; break } }' + #13#10 +
    '    if (-not $found) { Emit ($Tag + ''=absent''); return }' + #13#10 +
    '    $store.Remove($found)' + #13#10 +
    '    Emit ($Tag + ''=removed'')' + #13#10 +
    '  } catch {' + #13#10 +
    '    Emit ($Tag + ''=failed'')' + #13#10 +
    '    Emit ($Tag + ''_ERROR='' + $_.Exception.Message)' + #13#10 +
    '    $script:rc = 1' + #13#10 +
    '  } finally {' + #13#10 +
    '    try { if ($store) { $store.Close() } } catch { }' + #13#10 +
    '  }' + #13#10 +
    '}' + #13#10 +
    'try {' + #13#10 +
    '  if ($RemoveRoot -eq ''yes'') { RemoveFromStore ''Root'' $Thumbprint ''ROOT'' } else { Emit ''ROOT=skipped'' }' + #13#10 +
    '  if ($RemoveMy -eq ''yes'') { RemoveFromStore ''My'' $Thumbprint ''MY'' } else { Emit ''MY=skipped'' }' + #13#10 +
    '} catch {' + #13#10 +
    '  Emit (''ERROR: '' + $_.Exception.Message)' + #13#10 +
    '  $script:rc = 1' + #13#10 +
    '} finally {' + #13#10 +
    '  try { Set-Content -LiteralPath $DonePath -Value $script:rc -Encoding ASCII -Force } catch { }' + #13#10 +
    '}';
end;

// One entry out of a comma separated list, the rest kept in order. Used when the
// policy value was edited by somebody else since the install: only this installer's
// own thumbprint comes out of it, instead of overwriting their edit.
function RemoveCsvEntry(const List, Entry: string): string;
var
  Rest, Part: string;
  p: Integer;
begin
  Result := '';
  Rest := List;
  while Rest <> '' do
  begin
    p := Pos(',', Rest);
    if p > 0 then
    begin
      Part := Trim(Copy(Rest, 1, p - 1));
      Rest := Copy(Rest, p + 1, Length(Rest));
    end
    else
    begin
      Part := Trim(Rest);
      Rest := '';
    end;
    if (Part <> '') and (CompareText(Part, Entry) <> 0) then
    begin
      if Result <> '' then
        Result := Result + ',';
      Result := Result + Part;
    end;
  end;
end;

// Puts the TrustedCertThumbprints policy value back. Three cases, in this order:
// unchanged since the install (write the recorded original back, or delete the value
// when there was none), edited by somebody else (take only our thumbprint out), or
// already gone (nothing to do unless the original was a real value).
function RestoreTrustedCertThumbprints(const Thumbprint, Before, After: string): Boolean;
var
  Current, Remaining: string;
begin
  Result := False;
  if not RegQueryStringValue(HKLM, REG_TS_POLICIES, REG_TS_TRUSTED_CERT, Current) then
  begin
    if Before = CHG_ABSENT then
    begin
      LogInfo('Restore certificate: ' + REG_TS_TRUSTED_CERT + ' is not there - nothing to undo');
      Result := True;
    end
    else
    begin
      LogWarn('Restore certificate: ' + REG_TS_TRUSTED_CERT + ' is missing but the machine ' +
        'held "' + Before + '" before the install - putting that back');
      Result := RegApplyString(HKLM, REG_TS_POLICIES, REG_TS_TRUSTED_CERT, Before, 'restore-record');
    end;
    exit;
  end;

  if (After <> '') and (CompareText(Trim(Current), Trim(After)) = 0) then
  begin
    // Untouched since the install: put the recorded original straight back.
    if Before = CHG_ABSENT then
    begin
      Result := RegDeleteValue(HKLM, REG_TS_POLICIES, REG_TS_TRUSTED_CERT);
      if Result then
        LogInfo('Restore certificate: removed ' + REG_TS_TRUSTED_CERT +
          ' (it did not exist before the install)')
      else
        LogWarn('Restore certificate: could not remove ' + REG_TS_TRUSTED_CERT);
    end
    else
    begin
      Result := RegApplyString(HKLM, REG_TS_POLICIES, REG_TS_TRUSTED_CERT, Before,
        'restore-record');
      if Result then
        LogInfo('Restore certificate: ' + REG_TS_TRUSTED_CERT + ' = "' + Before +
          '" (as it was before the install)')
      else
        LogWarn('Restore certificate: could not restore ' + REG_TS_TRUSTED_CERT);
    end;
    LogAudit('registry-change', 'restore', REG_TS_POLICIES + '\' + REG_TS_TRUSTED_CERT,
      BoolToStr(Result), 'restore-record');
    exit;
  end;

  // Somebody edited the list since the install. Take our own thumbprint out and leave
  // the rest of their edit alone.
  Remaining := RemoveCsvEntry(Current, Thumbprint);
  if Remaining = '' then
  begin
    if Before = CHG_ABSENT then
      Result := RegDeleteValue(HKLM, REG_TS_POLICIES, REG_TS_TRUSTED_CERT)
    else
      Result := RegApplyString(HKLM, REG_TS_POLICIES, REG_TS_TRUSTED_CERT, Before,
        'restore-record');
    if Result then
      LogInfo('Restore certificate: ' + REG_TS_TRUSTED_CERT + ' was edited since the ' +
        'install - our thumbprint was the only entry left, so the value is now ' + Before)
    else
      LogWarn('Restore certificate: could not put ' + REG_TS_TRUSTED_CERT + ' back');
  end
  else
  begin
    Result := RegApplyString(HKLM, REG_TS_POLICIES, REG_TS_TRUSTED_CERT, Remaining,
      'restore-record');
    if Result then
      LogInfo('Restore certificate: ' + REG_TS_TRUSTED_CERT + ' had been edited since the ' +
        'install - only this installer''s thumbprint was removed, the rest is kept (' +
        Remaining + ')')
    else
      LogWarn('Restore certificate: could not update ' + REG_TS_TRUSTED_CERT);
  end;
  LogAudit('registry-change', 'restore', REG_TS_POLICIES + '\' + REG_TS_TRUSTED_CERT,
    BoolToStr(Result), 'restore-record');
end;

// Puts one recorded certificate change back. False (so the item counts as NOT restored
// and the changes file is kept) when the policy value could not be put back or the
// certificate is still sitting in a store the installer put it in.
function RestoreCertificateFromChanges(const Section: string): Boolean;
var
  Subject, Thumbprint, CreatedByInstaller, AddedToRoot, Before, After: string;
  RemoveRoot, RemoveMy, RegOK, RootOK, MyOK, TimedOut: Boolean;
  ScriptPath, OutPath, DonePath, PidPath, PSParams, Line, RootState, MyState: string;
  ResultCode: Integer;
  SL: TStringList;
  i: Integer;
begin
  Result := False;
  Thumbprint := ChangesFileRead(Section, CHG_THUMBPRINT);
  Subject := ChangesFileRead(Section, CHG_SUBJECT);
  CreatedByInstaller := ChangesFileRead(Section, CHG_CREATED_BY_INSTALLER);
  AddedToRoot := ChangesFileRead(Section, CHG_ADDED_TO_TRUSTED_ROOT);
  Before := ChangesFileRead(Section, CHG_TRUSTED_BEFORE);
  After := ChangesFileRead(Section, CHG_TRUSTED_AFTER);
  if Thumbprint = '' then
  begin
    LogWarn('Restore [' + Section + ']: the section has no Thumbprint - skipped');
    exit;
  end;

  // 1. The policy value that names the trusted publisher thumbprints.
  RegOK := RestoreTrustedCertThumbprints(Thumbprint, Before, After);

  // 2. The two certificate stores.
  RemoveRoot := CompareText(AddedToRoot, CHG_YES) = 0;
  RemoveMy := CompareText(CreatedByInstaller, CHG_YES) = 0;
  if not (RemoveRoot or RemoveMy) then
  begin
    LogInfo('Restore [' + Section + ']: the certificate ' + Copy(Thumbprint, 1, 8) +
      '... was already on the machine and already trusted before the install - the stores ' +
      'are left exactly as they are');
    Result := RegOK;
    exit;
  end;

  OutPath := TempFile('remove_cert.log');
  DonePath := TempFile('remove_cert.done');
  PidPath := TempFile('remove_cert.pid');
  ScriptPath := TempFile('remove_signing_cert.ps1');
  ImportAndDeleteTempFile(OutPath, 'RestoreCertificate stale output');
  ImportAndDeleteTempFile(DonePath, 'RestoreCertificate stale done marker');
  ImportAndDeleteTempFile(PidPath, 'RestoreCertificate stale pid');
  SaveStringToFile(ScriptPath, BuildRemoveSigningCertScript, False);

  PSParams :=
    BuildPSNamedParam('OutPath', OutPath) + ' ' +
    BuildPSNamedParam('DonePath', DonePath) + ' ' +
    BuildPSNamedParam('PidPath', PidPath) + ' ' +
    BuildPSNamedParam('Thumbprint', Thumbprint) + ' ' +
    BuildPSNamedParam('RemoveRoot', ChangeYesNo(RemoveRoot)) + ' ' +
    BuildPSNamedParam('RemoveMy', ChangeYesNo(RemoveMy));

  LogDebug('Restore [' + Section + ']: removing certificate ' + Copy(Thumbprint, 1, 8) +
    '... (Trusted Root=' + ChangeYesNo(RemoveRoot) + ', Personal=' + ChangeYesNo(RemoveMy) +
    ') | timeout=' + IntToStr(PS_TIMEOUT_CAPTURE) + 'ms');
  TimedOut := False;
  ExecPSScriptTracked(ScriptPath, PSParams, DonePath, PidPath, 'RestoreCertificate',
    PS_TIMEOUT_CAPTURE, ResultCode, TimedOut);
  ImportAndDeleteTempFile(ScriptPath, 'RestoreCertificate script');
  ImportAndDeleteTempFile(PidPath, 'RestoreCertificate pid');
  ImportAndDeleteTempFile(DonePath, 'RestoreCertificate done marker');
  if TimedOut then
    LogError('Restore [' + Section + ']: the certificate removal script TIMED OUT after ' +
      IntToStr(PS_TIMEOUT_CAPTURE) + 'ms and was terminated');

  // A store the installer never touched needs nothing done, so it starts out as OK.
  RootOK := not RemoveRoot;
  MyOK := not RemoveMy;
  RootState := 'skipped';
  MyState := 'skipped';
  if FileExists(OutPath) then
  begin
    SL := TStringList.Create;
    try
      try
        SL.LoadFromFile(OutPath);
        for i := 0 to SL.Count - 1 do
        begin
          // StripBom: "ROOT=" is the FIRST line this script writes, so it is the one
          // that can carry the byte-order mark.
          Line := Trim(StripBom(SL[i]));
          if Copy(Line, 1, 5) = 'ROOT=' then
          begin
            RootState := Copy(Line, 6, Length(Line));
            RootOK := (RootState = 'removed') or (RootState = 'absent');
          end
          else if Copy(Line, 1, 3) = 'MY=' then
          begin
            MyState := Copy(Line, 4, Length(Line));
            MyOK := (MyState = 'removed') or (MyState = 'absent');
          end
          else
            LogDebug('Restore [' + Section + ']: certificate script: ' + Line);
        end;
      except
        LogWarn('Restore [' + Section + ']: could not read ' + OutPath);
      end;
    finally
      SL.Free;
    end;
  end
  else
    LogWarn('Restore [' + Section + ']: the certificate removal script produced no output - ' +
      'nothing can be said about the stores');

  ImportAndDeleteTempFile(OutPath, 'RestoreCertificate output');

  if RootOK and MyOK then
  begin
    LogInfo('Restore [' + Section + ']: certificate "' + Subject + '" (' +
      Copy(Thumbprint, 1, 8) + '...) is out of the stores (Trusted Root: ' + RootState +
      ', Personal: ' + MyState + ')');
    LogAudit('certificate', 'restore', Thumbprint, 'removed', 'restore-record');
  end
  else
  begin
    LogWarn('Restore [' + Section + ']: certificate "' + Subject + '" (' +
      Copy(Thumbprint, 1, 8) + '...) is still in a store the installer put it in ' +
      '(Trusted Root: ' + RootState + ', Personal: ' + MyState + ') - remove it by hand');
    LogAudit('certificate', 'restore', Thumbprint, 'not-removed', 'restore-record');
  end;

  Result := RegOK and RootOK and MyOK;
end;

// Undoes everything the changes file describes. Every [Registry.*], [File.*] and
// [Certificate.*] section is walked, so a kind of change a later build records is
// restored without touching this code. [Info] is skipped (it describes the file, not
// the machine). A section whose prefix is none of the known families is reported as
// NOT restored, so the file is kept instead of being deleted with that change still
// in place. True only when nothing was left undone - an item somebody else has
// changed since the install counts as left undone, so the file is kept and the
// decision stays visible.
function RestoreAllChanges: Boolean;
var
  SL: TStringList;
  i: Integer;
  Line, Section: string;
begin
  Result := False;
  SL := TStringList.Create;
  try
    if not ChangesFileLoad(SL) then
    begin
      LogDebug('RestoreAllChanges: no ' + FILE_SYSTEM_CHANGES + ' at ' + ChangesFilePath);
      exit;
    end;
    LogInfo('RestoreAllChanges: ' + IntToStr(SL.Count) + ' lines in ' + ChangesFilePath);
    Result := True;
    for i := 0 to SL.Count - 1 do
    begin
      Line := Trim(SL[i]);
      if (Length(Line) > 2) and (Line[1] = '[') and (Line[Length(Line)] = ']') then
      begin
        Section := Copy(Line, 2, Length(Line) - 2);
        if CompareText(Section, 'Info') = 0 then
        begin
          // The file describing itself, not a change to the machine.
        end
        else if Copy(Section, 1, 9) = 'Registry.' then
        begin
          if not RestoreRegistryFromChanges(Section) then
            Result := False;
        end
        else if Copy(Section, 1, 5) = 'File.' then
        begin
          if not RestoreFileFromChanges(Section) then
            Result := False;
        end
        else if Copy(Section, 1, 12) = 'Certificate.' then
        begin
          if not RestoreCertificateFromChanges(Section) then
            Result := False;
        end
        else
        begin
          LogWarn('RestoreAllChanges: section [' + Section + '] is a kind of change this ' +
            'build does not know how to undo - left in place');
          LogAudit('changes-file', 'restore', Section, 'unknown-section', 'restore-record');
          Result := False;
        end;
      end;
    end;
  finally
    SL.Free;
  end;
end;

// 64-bit load check through the helper. Setup.exe is a 32-bit process and cannot
// load a 64-bit DLL, so the only way to prove that EndpWrap.dll loads (and would
// therefore not take remote audio away from every program) is to ask the helper.
function HelperLoadTest(const DllPath: string): Boolean;
var
  ExePath, OutText: string;
  ResultCode: Integer;
  OpTick: Cardinal;
begin
  Result := False;
  OpTick := GetTickCount;
  ExePath := ExpandConstant('{tmp}\' + HELPER_EXE);
  if not FileExists(ExePath) then
  begin
    LogWarn('HelperLoadTest: ' + HELPER_EXE + ' is missing at ' + ExePath +
      ' - the load check cannot run, so the DLL is not hooked');
    exit;
  end;
  OutText := RunCmdCaptureText('"' + ExePath + '" --loadtest "' + DllPath + '"',
    'loadtest', PS_TIMEOUT_NET, ResultCode);
  Result := (Pos('LOADTEST|RESULT=OK', OutText) > 0);
  LogDebug('HelperLoadTest: ' + DllPath + ' exit=' + IntToStr(ResultCode) + ' ok=' +
    BoolToStr(Result) + ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
end;

// '0x' + the hex language id from Nls\Language\InstallLanguage ('0409' ->
// '0x0409'). '' when the value is missing or not hexadecimal. This is the
// fallback for the language tag when the helper cannot map the id to a BCP-47
// name such as 'en-CA'. The value is already hex text, so no conversion is
// needed - which also keeps this usable from LogSystemInfo, well before the
// numeric formatting helpers later in this script.
function WindowsLanguageIdFromRegistry: string;
var
  Raw, Ch: string;
  i: Integer;
begin
  Result := '';
  Raw := Trim(SafeRegString(HKLM, 'SYSTEM\CurrentControlSet\Control\Nls\Language', 'InstallLanguage', ''));
  if Raw = '' then
    exit;
  for i := 1 to Length(Raw) do
  begin
    Ch := Lowercase(Copy(Raw, i, 1));
    if not (((Ch >= '0') and (Ch <= '9')) or ((Ch >= 'a') and (Ch <= 'f'))) then
      exit;
  end;
  while Length(Raw) < 4 do
    Raw := '0' + Raw;
  Result := '0x' + Uppercase(Raw);
end;

procedure LogSystemInfo;
var
  ProductName: string;
  DisplayVersion: string;
  BuildNumber: string;
  EditionID: string;
  UBR: Cardinal;
  InstallLang: string;
  Arch: string;
begin
  LogEntry('LogSystemInfo');
  ProductName := SafeRegString(HKLM, 'SOFTWARE\Microsoft\Windows NT\CurrentVersion', 'ProductName', 'Unknown');
  DisplayVersion := SafeRegString(HKLM, 'SOFTWARE\Microsoft\Windows NT\CurrentVersion', 'DisplayVersion', '');
  if DisplayVersion = '' then
    DisplayVersion := SafeRegString(HKLM, 'SOFTWARE\Microsoft\Windows NT\CurrentVersion', 'ReleaseId', '');
  BuildNumber := SafeRegString(HKLM, 'SOFTWARE\Microsoft\Windows NT\CurrentVersion', 'CurrentBuildNumber', '');
  EditionID := SafeRegString(HKLM, 'SOFTWARE\Microsoft\Windows NT\CurrentVersion', 'EditionID', '');
  UBR := SafeRegDword(HKLM, 'SOFTWARE\Microsoft\Windows NT\CurrentVersion', 'UBR', 0);
  InstallLang := SafeRegString(HKLM, 'SYSTEM\CurrentControlSet\Control\Nls\Language', 'InstallLanguage', '');

  if IsWin64 then
    Arch := 'x64'
  else
    Arch := 'x86';

  LogInfo('SystemInfo: OS=' + ProductName + ' Build.UBR=' + BuildNumber + '.' + IntToStr(UBR));
  // The two values the Show RDP Info page shows and the bug reports are triaged
  // on: the branded product name (ProductName alone says "Windows 10" on Win11)
  // and the install language id the repair-install ISO has to match.
  LogInfo('SystemInfo: Caption=' + WindowsProductNameFromRegistry +
    ' LangId=' + WindowsLanguageIdFromRegistry);
  if DisplayVersion <> '' then
    LogInfo('SystemInfo: Version=' + DisplayVersion);
  if BuildNumber <> '' then
    LogInfo('SystemInfo: Build=' + BuildNumber + ' (UBR ' + IntToStr(UBR) + ')');
  if EditionID <> '' then
    LogInfo('SystemInfo: Edition=' + EditionID);
  if InstallLang <> '' then
    LogInfo('SystemInfo: InstallLanguage=' + InstallLang);
  // The one classification every Home-only step is gated on (see IsHomeEdition).
  // Logged here so a field log says up front which path the run took.
  if IsHomeEdition then
    LogInfo('SystemInfo: EditionKind=Home (Home extras apply: UmWrap, EndpWrap, USB redirection policies)')
  else
    LogInfo('SystemInfo: EditionKind=Pro/other (the Home extras do not apply)');
  LogInfo('SystemInfo: Arch=' + Arch);
  LogExit('LogSystemInfo');
end;

// Extra facts that decide whether the WinNT ADSI account/group calls can succeed
// or silently block. Field log 20261225-184105 shows account writes hanging for
// the full watchdog limit while read-only ADSI probes finish in seconds, so the
// log must record the machine's identity backend:
//   * domain/workgroup membership and the domain name (an ADSI group operation
//     resolves member SIDs through the identity provider; an unreachable domain
//     turns that into a multi-minute block),
//   * LSA Notification Packages (third-party password-filter DLLs run inside
//     every SAM write and are a classic cause of a hanging SetPassword),
//   * password policy (a maximum password age conflicts with the never-expiring
//     accounts the installer creates),
//   * the antivirus / EDR product names registered with Windows Security Center.
// Convert a REG_MULTI_SZ value (NUL-separated) into one comma-separated line for
// the install log.
function MultiStringToText(const S: string): string;
var
  i: Integer;
  c: Char;
begin
  Result := '';
  for i := 1 to Length(S) do
  begin
    c := S[i];
    if c = #0 then
    begin
      if (Result <> '') and (Result[Length(Result)] <> ',') then
        Result := Result + ', ';
    end
    else if c >= ' ' then
      Result := Result + c;
  end;
  Result := Trim(Result);
  if Result = '' then
    Result := '(empty)';
end;

procedure LogAccountEnvironment;
var
  PartOfDomain: Boolean;
  DomainName: string;
  PackageList: string;
  MaxPwAge: Cardinal;
begin
  LogEntry('LogAccountEnvironment');

  // --- domain / workgroup membership --------------------------------------
  DomainName := '';
  PartOfDomain := RegQueryStringValue(HKLM, 'SYSTEM\CurrentControlSet\Services\Tcpip\Parameters',
    'Domain', DomainName) and (DomainName <> '');
  if PartOfDomain then
    LogWarn('AccountEnv: machine is joined to domain "' + DomainName + '" - the WinNT ADSI ' +
      'provider resolves group members through the domain controller; an unreachable DC ' +
      'blocks every add/remove, so this is a candidate cause for the ADSI watchdog timeouts')
  else
    LogInfo('AccountEnv: machine is not domain-joined (workgroup, local SAM only)');

  // --- password policy ----------------------------------------------------
  MaxPwAge := SafeRegDword(HKLM, 'SYSTEM\CurrentControlSet\Services\Netlogon\Parameters',
    'MaximumPasswordAge', 0);
  LogInfo('AccountEnv: MaximumPasswordAge=' + IntToStr(MaxPwAge) + ' (0 = unset, 42 = default)');

  // --- LSA Notification Packages (password filters) -----------------------
  PackageList := '';
  if RegQueryMultiStringValue(HKLM, 'SYSTEM\CurrentControlSet\Control\Lsa',
    'Notification Packages', PackageList) then
    LogWarn('AccountEnv: LSA Notification Packages present (' + MultiStringToText(PackageList) +
      ') - a third-party password filter runs inside every SAM password write and can block it')
  else
    LogInfo('AccountEnv: LSA Notification Packages not present (no password filter installed)');

  LogExit('LogAccountEnvironment');
end;

function GetTimestampString: string;
var
  ST: SYSTEMTIME;
  h, m, s, ms: string;
begin
  GetSystemTime(ST);
  // Pad numbers with zeros
  if ST.wHour < 10 then h := '0' + IntToStr(ST.wHour) else h := IntToStr(ST.wHour);
  if ST.wMinute < 10 then m := '0' + IntToStr(ST.wMinute) else m := IntToStr(ST.wMinute);
  if ST.wSecond < 10 then s := '0' + IntToStr(ST.wSecond) else s := IntToStr(ST.wSecond);
  if ST.wMilliseconds < 10 then ms := '00' + IntToStr(ST.wMilliseconds)
  else if ST.wMilliseconds < 100 then ms := '0' + IntToStr(ST.wMilliseconds)
  else ms := IntToStr(ST.wMilliseconds);
  Result := '[' + h + ':' + m + ':' + s + '.' + ms + ']';
end;

function DWordToHex(const Value: Cardinal; const MinDigits: Integer): string;
var
  V: Cardinal;
  Digit: Integer;
begin
  Result := '';
  V := Value;
  if V = 0 then
    Result := '0'
  else
  begin
    while V > 0 do
    begin
      Digit := V and $F;
      if Digit < 10 then
        Result := Chr(Ord('0') + Digit) + Result
      else
        Result := Chr(Ord('A') + Digit - 10) + Result;
      V := V shr 4;
    end;
  end;
  // Pad to minimum digits
  while Length(Result) < MinDigits do
    Result := '0' + Result;
end;

function GetThreadIdHex: string;
begin
  Result := DWordToHex(GetCurrentThreadId, 4);
end;

function GetProcessIdHex: string;
begin
  Result := DWordToHex(GetCurrentProcessId, 4);
end;

function RepeatChar(const Ch: string; const Count: Integer): string;
var
  i: Integer;
begin
  Result := '';
  for i := 1 to Count do
    Result := Result + Ch;
end;

// -----------------------------------------------------------------------------
// CENTRALIZED LOGGER ARCHITECTURE
// -----------------------------------------------------------------------------
// All log output flows through LoggerWrite which applies:
//   1. Sensitive key redaction (Password, Credential, AuthToken, Secret, APIKey, ServiceAccount)
//   2. Thread ID and Process ID metadata injection
//   3. Duration tracking via LoggerStartOp/LoggerEndOp
//   4. [DEBUG]/[INFO]/[WARN]/[ERROR] level tagging
// -----------------------------------------------------------------------------

// Helper: redact a single sensitive key pattern from Result/U in-place
procedure RedactKeyPattern(var ResultStr, UpperStr: string; const KeyPattern: string);
var
  p, startPos, endPos, SearchPos, idx: Integer;
begin
  SearchPos := 1;
  idx := PosFrom(KeyPattern, UpperStr, SearchPos);
  while idx > 0 do
  begin
    p := idx + Length(KeyPattern);
    while (p <= Length(ResultStr)) and ((ResultStr[p] = ' ') or (ResultStr[p] = '=')) do
      Inc(p);
    if p > Length(ResultStr) then
      Break;
    if ResultStr[p] = '"' then
    begin
      startPos := p;
      endPos := startPos + 1;
      while (endPos <= Length(ResultStr)) and (ResultStr[endPos] <> '"') do
        Inc(endPos);
      if endPos > Length(ResultStr) then
        endPos := Length(ResultStr);
      Delete(ResultStr, startPos, endPos - startPos + 1);
      Insert('"[REDACTED]"', ResultStr, startPos);
    end
    else
    begin
      endPos := p;
      while (endPos <= Length(ResultStr)) and (ResultStr[endPos] <> ' ') do
        Inc(endPos);
      Delete(ResultStr, p, endPos - p);
      Insert('[REDACTED]', ResultStr, p);
    end;
    UpperStr := UpperCase(ResultStr);
    SearchPos := idx + Length(KeyPattern) + 1;
    idx := PosFrom(KeyPattern, UpperStr, SearchPos);
  end;
end;

// Centralized redaction engine - scrubs all sensitive values before any log output
function LoggerRedact(const S: string): string;
var
  U: string;
  idx, p, startPos, endPos: Integer;
begin
  // First pass: use existing password masking (handles -Password "..." and net.exe patterns)
  Result := MaskPasswordsInString(S);

  // Second pass: redact additional sensitive key patterns using the helper
  U := UpperCase(Result);
  RedactKeyPattern(Result, U, '-PASSWORD');
  RedactKeyPattern(Result, U, '-CREDENTIAL');
  RedactKeyPattern(Result, U, '-AUTHTOKEN');
  RedactKeyPattern(Result, U, '-SECRET');
  RedactKeyPattern(Result, U, '-APIKEY');
  RedactKeyPattern(Result, U, '-SERVICEACCOUNT');

  // Third pass: redact Password/credential values in key=value contexts (e.g. User=x Password=y)
  U := UpperCase(Result);
  idx := Pos('PASSWORD:', U);
  while idx > 0 do
  begin
    p := idx + Length('PASSWORD:');
    if (p <= Length(Result)) and (Result[p] <> ' ') then
    begin
      startPos := p;
      endPos := startPos;
      while (endPos <= Length(Result)) and (Result[endPos] <> ' ') and (Result[endPos] <> '|') and (Result[endPos] <> #13) and (Result[endPos] <> #10) do
        Inc(endPos);
      Delete(Result, startPos, endPos - startPos);
      Insert('[REDACTED]', Result, startPos);
    end;
    U := UpperCase(Result);
    idx := Pos('PASSWORD:', U);
  end;
end;

// -----------------------------------------------------------------------------
// RUNTIME SECRET SCRUBBING
// -----------------------------------------------------------------------------
// Belt-and-braces guarantee that a live password can never be written to the log:
// every secret currently being processed is registered here and removed from the
// final log string, in addition to the centralized pattern-based redaction.
procedure RegisterLoggerSecret(const Secret: string);
begin
  if (Secret = '') or (Length(Secret) < 3) then
    exit;
  if LoggerSecretList = nil then
    LoggerSecretList := TStringList.Create;
  if LoggerSecretList.IndexOf(Secret) < 0 then
    LoggerSecretList.Add(Secret);
end;

// Forget every registered secret (called as soon as the password leaves scope)
procedure ClearLoggerSecrets;
begin
  if LoggerSecretList <> nil then
    LoggerSecretList.Clear;
end;

// Replace every occurrence of every registered secret with [REDACTED]
function ScrubRegisteredSecrets(const S: string): string;
var
  i, p: Integer;
  Secret: string;
begin
  Result := S;
  if (LoggerSecretList = nil) or (LoggerSecretList.Count = 0) then
    exit;
  for i := 0 to LoggerSecretList.Count - 1 do
  begin
    Secret := LoggerSecretList[i];
    if Secret = '' then
      continue;
    p := Pos(Secret, Result);
    while p > 0 do
    begin
      Delete(Result, p, Length(Secret));
      Insert('[REDACTED]', Result, p);
      p := Pos(Secret, Result);
    end;
  end;
end;

// Core log writer - every log entry flows through here
procedure LoggerWrite(const Level, Msg: string);
var
  FinalMsg: string;
  RedactedMsg: string;
  DurationStr: string;
begin
  // Apply centralized redaction, then strip any secret registered at runtime
  RedactedMsg := ScrubRegisteredSecrets(LoggerRedact(Msg));

  // Build duration string if an operation is active
  if LoggerOpActive then
    DurationStr := ' [DURATION:' + IntToStr(GetTickCount - LoggerOpStartTick) + 'ms]'
  else
    DurationStr := '';

  // Format: [HH:MM:SS.mmm] [LEVEL] [Thread:0xTID] [PID:0xPID] [Time: Xms] Message
  FinalMsg := GetTimestampString + ' [' + Level + '] [Thread:0x' + GetThreadIdHex + '] [PID:0x' + GetProcessIdHex + ']' + DurationStr + ' ' + RedactedMsg;

  try
    SaveStringToFile(InstallLogPath, FinalMsg + #13#10, True);
  except
  end;
end;

// Convenience wrappers
procedure LogInfo(const Msg: string);
begin
  LoggerWrite('INFO', Msg);
end;

procedure LogDebug(const Msg: string);
begin
  LoggerWrite('DEBUG', Msg);
end;

procedure LogWarn(const Msg: string);
begin
  LoggerWrite('WARN', Msg);
end;

procedure LogError(const Msg: string);
begin
  LoggerWrite('ERROR', Msg);
end;

// Lifecycle tracing - function entry/exit
procedure LogEntry(const FuncName: string);
begin
  LogDebug('>>> ENTER ' + FuncName);
end;

procedure LogExit(const FuncName: string);
begin
  LogDebug('<<< EXIT ' + FuncName);
end;

// Performance profiling helpers
procedure LoggerStartOp;
begin
  LoggerOpStartTick := GetTickCount;
  LoggerOpActive := True;
end;

function LoggerEndOp: Cardinal;
begin
  LoggerOpActive := False;
  Result := GetTickCount - LoggerOpStartTick;
end;

// Typed I/O operation logging with performance metric
procedure LogFileOp(const Operation, FilePath: string; const Success: Boolean; const Extra: string);
var
  Duration: Cardinal;
  StatusStr: string;
begin
  LoggerStartOp;
  // The operation happens externally; we log before and after
  if Success then
    StatusStr := 'Success'
  else
    StatusStr := 'Failed';
  Duration := LoggerEndOp;
  LogDebug('File' + Operation + ': Path=''' + FilePath + ''', Result=''' + StatusStr + ''', Duration=' + IntToStr(Duration) + 'ms' + Extra);
end;

// Typed registry operation logging with performance metric
procedure LogRegOp(const Operation, RegKey, RegValue: string; const Success: Boolean);
var
  Duration: Cardinal;
  StatusStr: string;
begin
  if Success then
    StatusStr := 'Success'
  else
    StatusStr := 'Failed';
  // Duration is the time of the write operation itself
  Duration := 0;
  LoggerWrite('DEBUG', 'Reg' + Operation + ': Key=''' + RegKey + ''', Value=''' + LoggerRedact(RegValue) + ''', Result=''' + StatusStr + ''', Duration=' + IntToStr(Duration) + 'ms');
end;

// Typed service operation logging with performance metric
procedure LogServiceOp(const Operation, ServiceName: string; const ResultCode: Integer);
var
  Duration: Cardinal;
begin
  Duration := LoggerEndOp;
  LoggerWrite('DEBUG', 'Service' + Operation + ': Name=''' + ServiceName + ''', ExitCode=' + IntToStr(ResultCode) + ', Duration=' + IntToStr(Duration) + 'ms');
end;

// Single machine-parseable audit record for every security-sensitive action.
// The shape is deliberately fixed so the install log can be grepped or parsed:
//   AUDIT|cat=<category>|action=<action>|target=<target>|result=<result>|why=<rationale>
// The rationale field is mandatory on purpose: a reviewer (or a Defender
// analyst reading the log) must be able to tell required product behaviour from
// anything unexpected without reading the source. LoggerWrite applies the usual
// redaction, so secrets passed as Target can never reach the log.
procedure LogAudit(const Category, Action, Target, AuditResult, Why: string);
begin
  LoggerWrite('INFO', 'AUDIT|cat=' + Category + '|action=' + Action + '|target=' + Target +
    '|result=' + AuditResult + '|why=' + Why);
end;

// Simulation scenario logging (uses [SIM] level)
procedure LogSim(const ScenarioText: string);
begin
  LoggerWrite('SIM', 'SIMULATED SCENARIO: ' + ScenarioText);
  Log('SIMULATED SCENARIO: ' + ScenarioText);
end;

procedure LogSectionHeader(const Title: string);
begin
  LoggerWrite('INFO', '+' + RepeatChar('-', 78) + '+');
  LoggerWrite('INFO', '| ' + Title);
  LoggerWrite('INFO', '+' + RepeatChar('-', 78) + '+');
end;

function NormalizeLogLevel(const Msg: string): string;
var
  U: string;
begin
  U := UpperCase(Trim(Msg));
  if Pos('ERROR:', U) = 1 then
    Result := 'ERROR'
  else if Pos('WARNING:', U) = 1 then
    Result := 'WARN '
  else if Pos('SIMULATED SCENARIO:', U) = 1 then
    Result := 'SIM  '
  else if Pos('DEBUG:', U) = 1 then
    Result := 'DEBUG'
  else
    Result := 'INFO ';
end;

function BeautifyLogMessage(const Msg: string): string;
var
  Lvl: string;
begin
  Lvl := NormalizeLogLevel(Msg);
  Result := '[' + Lvl + '] ' + Msg;
end;

function GetCurrentInstallModeName: string;
begin
  case SelectedInstallMode of
    installModeInstall:
      Result := 'Install';
    installModeEditShortcuts:
      Result := 'Edit Shortcut Settings';
    installModeEditSystemwideSettings:
      Result := 'Edit System-wide RDP Settings';
    installModeUninstall:
      Result := 'Uninstall';
    installModeShowRDPInfo:
      Result := 'Show RDP Info';
    installModeQuickFixes:
      Result := 'Quick Fixes';
  else
    Result := 'Unknown(' + IntToStr(SelectedInstallMode) + ')';
  end;
end;

function GetPageNameById(const PageID: Integer): string;
begin
  if PageID = wpWelcome then Result := 'Welcome'
  else if PageID = wpLicense then Result := 'License Agreement'
  else if PageID = wpPassword then Result := 'Password'
  else if PageID = wpInfoBefore then Result := 'Info Before'
  else if PageID = wpUserInfo then Result := 'User Info'
  else if PageID = wpSelectDir then Result := 'Select Destination Location'
  else if PageID = wpSelectComponents then Result := 'Select Components'
  else if PageID = wpSelectProgramGroup then Result := 'Select Start Menu Folder'
  else if PageID = wpSelectTasks then Result := 'Select Additional Tasks'
  else if PageID = wpReady then Result := 'Ready to Install'
  else if PageID = wpPreparing then Result := 'Preparing to Install'
  else if PageID = wpInstalling then Result := 'Installing'
  else if PageID = wpInfoAfter then Result := 'Info After'
  else if PageID = wpFinished then Result := 'Finished'
  else if Assigned(Page_InstallOptions) and (PageID = Page_InstallOptions.ID) then Result := 'Custom: Setup Options'
  else if Assigned(UserPage) and (PageID = UserPage.ID) then Result := 'Custom: Create RDP User Account'
  else if Assigned(Page_ShortcutSettings) and (PageID = Page_ShortcutSettings.ID) then Result := 'Custom: Shortcut Settings'
  else if Assigned(Page_CreateShortcutsForExistingUsers) and (PageID = Page_CreateShortcutsForExistingUsers.ID) then Result := 'Custom: Create Shortcuts for Existing Users'
  else if Assigned(EditShortcutPage) and (PageID = EditShortcutPage.ID) then Result := 'Custom: Edit Existing Shortcut'
  else if Assigned(Page_EditShortcutAdvanced) and (PageID = Page_EditShortcutAdvanced.ID) then Result := 'Custom: Advanced Shortcut Editing'
  else if Assigned(Page_CreateShortcutAdvanced) and (PageID = Page_CreateShortcutAdvanced.ID) then Result := 'Custom: Create Shortcut Advanced'
  else if Assigned(EditSystemwideSettingsPage) and (PageID = EditSystemwideSettingsPage.ID) then Result := 'Custom: Edit System-wide RDP Settings'
  else if Assigned(QuickFixesPage) and (PageID = QuickFixesPage.ID) then Result := 'Custom: Quick Fixes'
  else if Assigned(QuickFixLowFPSPage) and (PageID = QuickFixLowFPSPage.ID) then Result := 'Custom: Low FPS and Lag Troubleshooting'
  else if Assigned(Page_ShowRDPInfo) and (PageID = Page_ShowRDPInfo.ID) then Result := 'Custom: Show RDP Info'
  else
    Result := 'Custom/Unknown';
end;

procedure LogPageContext(const PageID: Integer);
var
  ChosenAction: string;
begin
  LogKeyValue('PageId', IntToStr(PageID));
  LogKeyValue('PageName', GetPageNameById(PageID));
  LogKeyValue('Wizard Next Caption', WizardForm.NextButton.Caption);

  if Assigned(rbInstall) and rbInstall.Checked then
    ChosenAction := 'Install'
  else if Assigned(rbEditShortcutSettings) and rbEditShortcutSettings.Checked then
    ChosenAction := 'Edit Shortcut Settings'
  else if Assigned(rbEditSystemwideSettings) and rbEditSystemwideSettings.Checked then
    ChosenAction := 'Edit System-wide RDP Settings'
  else if Assigned(rbShowRDPInfo) and rbShowRDPInfo.Checked then
    ChosenAction := 'Tune System Performance'
  else if Assigned(rbQuickFixes) and rbQuickFixes.Checked then
    ChosenAction := 'Quick Fixes'
  else if Assigned(rbUninstall) and rbUninstall.Checked then
    ChosenAction := 'Uninstall'
  else
    ChosenAction := 'Not selected yet';

  LogKeyValue('Top-level selection', ChosenAction);
  LogKeyValue('Resolved mode', GetCurrentInstallModeName);
  LogKeyValue('Install TermWrap', BoolToStr(DoInstallTermWrap));
  LogKeyValue('Create shortcuts', BoolToStr(DoCreateRdpShortcuts));

  if Assigned(rbCreateUsers) and Assigned(rbUseExistingUsers) then
  begin
    if rbCreateUsers.Checked then
      LogKeyValue('Shortcut user source', 'Create new users')
    else if rbUseExistingUsers.Checked then
      LogKeyValue('Shortcut user source', 'Use existing users')
    else
      LogKeyValue('Shortcut user source', 'Not selected');
  end;
end;

procedure LogKeyValue(const KeyName, KeyValue: string);
begin
  LogDebug('  - ' + KeyName + ': ' + KeyValue);
end;

procedure DumpTextFileToLog(const HeaderText, FilePath: string);
var
  Tmp: TStringList;
  k: Integer;
begin
  LogEntry('DumpTextFileToLog');
  if not FileExists(FilePath) then
  begin
    LogWarn(HeaderText + ' file not found: ' + FilePath);
    LogExit('DumpTextFileToLog');
    exit;
  end;

  Tmp := TStringList.Create;
  try
    try
      Tmp.LoadFromFile(FilePath);
      LogDebug(HeaderText + ' (' + IntToStr(Tmp.Count) + ' lines):');
      for k := 0 to Tmp.Count - 1 do
        LogDebug(Tmp[k]);
    except
      LogWarn('Failed to read debug output file: ' + FilePath);
    end;
  finally
    Tmp.Free;
  end;
  LogExit('DumpTextFileToLog');
end;

// -----------------------------------------------------------------------------
// TEMP FILE IMPORT (evidence preservation)
// -----------------------------------------------------------------------------
// Setup deletes its {tmp} folder when it exits, so every diagnostic artifact the
// run produced there - PowerShell error captures, generated scripts, marker files,
// the account stage trace - used to disappear together with that folder. Each of
// those files now passes through ImportAndDeleteTempFile(), which copies its text
// into the persistent installer log BEFORE the file is removed, so the evidence
// outlives the temp directory.
//
// Two classes of file are deliberately NOT imported:
//   * secret-bearing files: the plaintext password staging file (pw_*.tmp) and the
//     DPAPI-protected blob (enc_*.txt). Their content must never reach a log that
//     support may receive, so they are deleted without being read.
//   * binaries (downloaded installers): a text dump of an .exe is noise, and the
//     size/signature facts are already logged by the caller.
// Every imported line still flows through LoggerWrite, so the centralized redaction
// and the runtime secret scrubber apply exactly as they do to any other log line.
function IsSecretTempFileName(const FilePath: string): Boolean;
var
  Name: string;
begin
  Name := Lowercase(ExtractFileName(FilePath));
  Result := (Pos('pw_', Name) = 1) or (Pos('enc_', Name) = 1);
end;

function IsBinaryTempFileExt(const FilePath: string): Boolean;
var
  Ext: string;
begin
  Ext := Lowercase(ExtractFileExt(FilePath));
  Result := (Ext = '.exe') or (Ext = '.dll') or (Ext = '.msi') or (Ext = '.zip') or
    (Ext = '.bmp') or (Ext = '.png') or (Ext = '.ico');
end;

procedure ImportAndDeleteTempFile(const FilePath, Context: string);
var
  Tmp: TStringList;
  k, Shown: Integer;
  Line: string;
  FileBytes: Int64;
begin
  if Trim(FilePath) = '' then
    exit;

  // Nothing on disk means the caller is pre-cleaning a name a previous run left
  // behind (or the child never wrote anything): there is no evidence to keep.
  if not FileExists(FilePath) then
    exit;

  if IsSecretTempFileName(FilePath) then
  begin
    LogDebug('TempImport[' + Context + ']: secret-bearing temp file deleted without import: ' + FilePath);
    DeleteFile(FilePath);
    exit;
  end;

  if IsBinaryTempFileExt(FilePath) then
  begin
    FileBytes := WinGetFileSize(FilePath);
    LogDebug('TempImport[' + Context + ']: binary temp file deleted without import: ' + FilePath +
      ' (size=' + IntToStr(FileBytes) + ' bytes)');
    DeleteFile(FilePath);
    exit;
  end;

  Tmp := TStringList.Create;
  try
    try
      Tmp.LoadFromFile(FilePath);
      if Tmp.Count = 0 then
        LogDebug('TempImport[' + Context + ']: ' + FilePath + ' (empty, nothing to import)')
      else
      begin
        Shown := Tmp.Count;
        if Shown > TEMP_IMPORT_MAX_LINES then
          Shown := TEMP_IMPORT_MAX_LINES;
        LogDebug('TempImport[' + Context + ']: ' + FilePath + ' (' + IntToStr(Tmp.Count) + ' lines)');
        for k := 0 to Shown - 1 do
        begin
          Line := Tmp[k];
          if Length(Line) > TEMP_IMPORT_MAX_LINE_LEN then
            Line := Copy(Line, 1, TEMP_IMPORT_MAX_LINE_LEN) + '...[line truncated]';
          LogDebug('  | ' + Line);
        end;
        if Tmp.Count > Shown then
          LogDebug('  | ... ' + IntToStr(Tmp.Count - Shown) + ' more line(s) not imported');
      end;
    except
      // A locked or unreadable file still gets deleted: the delete is the point,
      // the import is best-effort evidence.
      LogWarn('TempImport[' + Context + ']: could not read ' + FilePath);
    end;
  finally
    Tmp.Free;
  end;

  if not DeleteFile(FilePath) then
    LogWarn('TempImport[' + Context + ']: failed to delete ' + FilePath);
end;

procedure LogPasswordPipeline(const StageName, UserName, Password: string);
begin
  if PASSWORD_PIPELINE_DIAG = 0 then
    exit;
  LogDebug('PASSWORD_DIAG [' + StageName + '] user=' + UserName + ' :: details=[REDACTED]');
end;

procedure LogEncryptedFileSummary(const StageName, FilePath: string);
var
  EncRaw: AnsiString;
  EncText: string;
begin
  if PASSWORD_PIPELINE_DIAG = 0 then
    exit;

  if not FileExists(FilePath) then
  begin
    LogDebug('PASSWORD_DIAG [' + StageName + '] encrypted file missing: ' + FilePath);
    exit;
  end;

  if not LoadStringFromFile(FilePath, EncRaw) then
  begin
    LogDebug('PASSWORD_DIAG [' + StageName + '] failed reading encrypted file: ' + FilePath);
    exit;
  end;

  EncText := Trim(String(EncRaw));
  LogDebug('PASSWORD_DIAG [' + StageName + '] encLen=' + IntToStr(Length(EncText)));
end;

procedure PreserveDebugLogFileToDesktop(const FilePath: string);
var
  DestDir: string;
  DestPath: string;
  BaseName: string;
begin
  LogEntry('PreserveDebugLogFileToDesktop');
  if PRESERVE_USER_CREATE_DEBUG_LOGS = 0 then
  begin
    LogExit('PreserveDebugLogFileToDesktop');
    exit;
  end;

  if not FileExists(FilePath) then
  begin
    LogExit('PreserveDebugLogFileToDesktop');
    exit;
  end;

  DestDir := GetInteractiveDesktop + '\RDPWrapKit_DebugLogs';
  if (not DirExists(DestDir)) and (not CreateDir(DestDir)) then
  begin
    LogWarn('Could not create debug log folder: ' + DestDir);
    LogExit('PreserveDebugLogFileToDesktop');
    exit;
  end;

  BaseName := ChangeFileExt(ExtractFileName(FilePath), '');
  DestPath := DestDir + '\' + BaseName + '_' + IntToStr(GetTickCount) + '.log';
  if CopyFile(FilePath, DestPath, False) then
    LogInfo('Saved debug user-create log: ' + DestPath)
  else
    LogWarn('Failed to save debug user-create log copy for ' + FilePath);
  LogExit('PreserveDebugLogFileToDesktop');
end;

procedure RegisterDebugFileForFinishCleanup(const FilePath: string);
begin
  if (Trim(FilePath) = '') or (not FileExists(FilePath)) then
    exit;
  if not Assigned(PendingDebugCleanupFiles) then
    PendingDebugCleanupFiles := TStringList.Create;
  if PendingDebugCleanupFiles.IndexOf(FilePath) < 0 then
  begin
    PendingDebugCleanupFiles.Add(FilePath);
    LogDebug('Deferred cleanup registered for Finish: ' + FilePath);
  end;
end;

procedure CleanupPendingDebugFiles;
var
  i: Integer;
  P: string;
begin
  LogEntry('CleanupPendingDebugFiles');
  if not Assigned(PendingDebugCleanupFiles) then
  begin
    LogExit('CleanupPendingDebugFiles');
    exit;
  end;

  if CLEANUP_DEBUG_FILES_ON_FINISH = 0 then
  begin
    LogSectionHeader('FINISH CLEANUP: DEFERRED DEBUG FILES');
    LogInfo('Deferred debug cleanup skipped; files retained for troubleshooting');
    LogKeyValue('Queued files retained', IntToStr(PendingDebugCleanupFiles.Count));
    PendingDebugCleanupFiles.Clear;
    LogExit('CleanupPendingDebugFiles');
    exit;
  end;

  LogSectionHeader('FINISH CLEANUP: DEFERRED DEBUG FILES');
  LogKeyValue('Queued files', IntToStr(PendingDebugCleanupFiles.Count));

  for i := 0 to PendingDebugCleanupFiles.Count - 1 do
  begin
    P := PendingDebugCleanupFiles[i];
    if FileExists(P) then
      ImportAndDeleteTempFile(P, 'Deferred debug file (Finish cleanup)')
    else
      LogDebug('Deferred debug file already missing: ' + P);
  end;

  PendingDebugCleanupFiles.Clear;
  LogExit('CleanupPendingDebugFiles');
end;

procedure PromptManualDownload(const ComponentName, Url, Reason: string);
var
  Choice: Integer;
  RC: Integer;
begin
  LogEntry('PromptManualDownload');
  LogSectionHeader('MANUAL DOWNLOAD REQUIRED');
  LogKeyValue('Component', ComponentName);
  LogKeyValue('Reason', Reason);
  LogKeyValue('URL', Url);

  Choice := MsgBox(
    'Failed to install ' + ComponentName + '.' + #13#10 +
    'Reason: ' + Reason + #13#10#13#10 +
    'Download URL:' + #13#10 + Url + #13#10#13#10 +
    'Open the download page now?',
    mbError,
    MB_YESNO);

  if Choice = IDYES then
  begin
    LogInfo('Manual download prompt: user chose YES for ' + ComponentName);
    if not ShellExec('', Url, '', '', SW_SHOWNORMAL, ewNoWait, RC) then
      LogWarn('Manual download launch failed for ' + ComponentName + ', ShellExec rc=' + IntToStr(RC))
    else
      LogInfo('Manual download launch succeeded for ' + ComponentName);
  end
  else
  begin
    LogInfo('Manual download prompt: user chose NO for ' + ComponentName);
  end;
  LogExit('PromptManualDownload');
end;

// Keep the persistent log directory bounded. Timestamped file names sort
// chronologically, so the oldest logs are dropped first.
procedure PruneOldInstallerLogs(const LogDir: string; const Keep: Integer);
var
  FindRec: TFindRec;
  Names: TStringList;
  i: Integer;
begin
  if not DirExists(LogDir) then
    exit;
  Names := TStringList.Create;
  try
    if FindFirst(LogDir + '\RDPWrapKit_install_*.log', FindRec) then
    begin
      try
        repeat
          Names.Add(FindRec.Name);
        until not FindNext(FindRec);
      finally
        FindClose(FindRec);
      end;
    end;
    Names.Sort;
    // If there is nothing to prune this loop simply does not execute
    for i := 0 to Names.Count - Keep - 1 do
      DeleteFile(LogDir + '\' + Names[i]);
  finally
    Names.Free;
  end;
end;

procedure InitInstallerLog;
var
  HeaderTS: string;
  LogDir: string;
begin
  // Persist the log OUTSIDE {tmp}, because Setup deletes its temp folder on exit -
  // which destroyed exactly the timing evidence ([DURATION:...ms] lines) this log
  // exists to provide. A stable path also lets support collect it without the user
  // pressing "Show Install Log". Falls back to {tmp} if ProgramData is not writable.
  LogDir := ExpandConstant('{commonappdata}\RDPWrapKit\Logs');
  if ForceDirectories(LogDir) then
  begin
    PruneOldInstallerLogs(LogDir, 10);
    InstallLogPath := LogDir + '\RDPWrapKit_install_' + GetDateTimeString('yyyymmdd-hhnnss', #0, #0) + '.log';
  end
  else
    InstallLogPath := ExpandConstant(INSTALL_LOG_PATH);
  LoggerProcId := GetCurrentProcessId;
  LoggerThreadId := GetCurrentThreadId;
  LoggerOpActive := False;

  HeaderTS := GetTimestampString;
  try
    SaveStringToFile(InstallLogPath, HeaderTS + ' [INFO] [Thread:0x' + GetThreadIdHex + '] [PID:0x' + GetProcessIdHex + '] +' + RepeatChar('=', 78) + '+' + #13#10, False);
    SaveStringToFile(InstallLogPath, HeaderTS + ' [INFO] [Thread:0x' + GetThreadIdHex + '] [PID:0x' + GetProcessIdHex + '] | RDPWrapKit Installer Log' + #13#10, True);
    SaveStringToFile(InstallLogPath, HeaderTS + ' [INFO] [Thread:0x' + GetThreadIdHex + '] [PID:0x' + GetProcessIdHex + '] | Build: ' + BUILD_FINGERPRINT + #13#10, True);
    SaveStringToFile(InstallLogPath, HeaderTS + ' [INFO] [Thread:0x' + GetThreadIdHex + '] [PID:0x' + GetProcessIdHex + '] | Session started (UTC)' + #13#10, True);
    SaveStringToFile(InstallLogPath, HeaderTS + ' [INFO] [Thread:0x' + GetThreadIdHex + '] [PID:0x' + GetProcessIdHex + '] +' + RepeatChar('=', 78) + '+' + #13#10, True);
  except
  end;
  LogSectionHeader('ENVIRONMENT SNAPSHOT');
  LogSystemInfo;
  LogAccountEnvironment;
  LogInfo('Logger initialized: PID=0x' + GetProcessIdHex + ' TID=0x' + GetThreadIdHex);
  // Report the startup release check outcome here: it runs before this log file
  // exists, so it would otherwise leave no trace at all.
  LogInfo('UpdateCheck: ' + UpdateCheckStatus);
  LogInfo('Installer log path: ' + InstallLogPath);
end;

procedure WriteInstallerLog(const Msg: string);
begin
  // Legacy bridge - routes old-style WriteInstallerLog calls through the new centralized logger.
  // Auto-detects log level from message prefix for backward compatibility.
  LoggerWrite(Trim(NormalizeLogLevel(Msg)), Msg);
end;

// Run any process hidden and return its exit code.
// Bounded by the process watchdog so a wedged helper can never freeze the wizard.
function RunHidden(const FileName, Params: string): Integer;
var
  RC: Integer;
  OpTick: Cardinal;
  CmdLine: string;
begin
  LogEntry('RunHidden');
  OpTick := GetTickCount;
  RC := -1;
  CmdLine := FileName;
  if Trim(Params) <> '' then
    CmdLine := CmdLine + ' ' + Params;
  LogDebug('Exec: ' + MaskCommandForLog(FileName, Params));
  RunCmdCaptureText(CmdLine, 'runhidden', PS_TIMEOUT_NET, RC);
  LogDebug('ExitCode: ' + IntToStr(RC) + ' for ' + FileName + ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  Result := RC;
  LogExit('RunHidden');
end;

// Run a cmd.exe one-liner hidden and return its exit code
function RunCmdHidden(const CmdLine: string): Integer;
begin
  Result := RunHidden(EXE_CMD, '/c ' + CmdLine);
end;

// Convert boolean to string
function BoolToStr(Value: Boolean): string;
begin
  if Value then
    Result := 'True'
  else
    Result := 'False';
end;

function SimulateNoMstsc: Boolean;
begin
  Result := SIM_SCENARIO_NO_MSTSC <> 0;
end;

function SimulateNoVCRedist: Boolean;
begin
  Result := SIM_SCENARIO_NO_VCREDIST <> 0;
end;

function SimulateNetFailPowerShell: Boolean;
begin
  Result := SIM_SCENARIO_NET_FAIL_POWERSHELL <> 0;
end;

procedure LogSimulationScenario(const ScenarioText: string);
begin
  LogSim(ScenarioText);
end;

function RunNetHidden(const Params: string): Integer;
begin
  LogEntry('RunNetHidden');
  if SimulateNetFailPowerShell then
  begin
    if SimulateNetFailPowerShell and (not SimLogNetPsShown) then
    begin
      LogSimulationScenario('System fails on net.exe commands and uses PowerShell fallback');
      SimLogNetPsShown := True;
    end;
    LogWarn('Simulation: forcing net.exe failure for params: ' + MaskCommandForLog('net.exe', Params));
    Result := 1;
    LogExit('RunNetHidden');
    exit;
  end;

  Result := RunHidden('net.exe', Params);
  LogExit('RunNetHidden');
end;

// -----------------------------------------------------------------------------
// DEBUG-ENHANCED COMMAND EXECUTION
// -----------------------------------------------------------------------------
// Enhanced wrappers around RunCmdHidden / RunNetHidden that capture stdout
// and stderr to a temp file and dump the output into the installer log.
// These help diagnose failures without revealing passwords (output goes
// through the centralized LoggerRedact pipeline).
// -----------------------------------------------------------------------------

// Run a command via cmd.exe with stdout/stderr captured and dumped into the
// installer log. OutTag is a short alphanumeric identifier used for the temp
// filename. Returns the exit code (-1 when the watchdog cannot recover it).
//
// The command runs under the process watchdog (see RunCmdCaptureText), so a
// wedged child can no longer hang the installer for ever - signing an RDP file
// with a blocked crypt32/CAPI call used to freeze the whole user creation step.
function RunCmdCapture(const CmdLine, OutTag: string): Integer;
var
  OutText: string;
  SL: TStringList;
  j: Integer;
  RC: Integer;
begin
  LogEntry('RunCmdCapture');
  RC := -1;
  OutText := RunCmdCaptureText(CmdLine, OutTag, PS_TIMEOUT_SIGN, RC);
  if OutText <> '' then
  begin
    SL := TStringList.Create;
    try
      try
        SL.Text := OutText;
        LogDebug('Command output (' + OutTag + ', ' + IntToStr(SL.Count) + ' lines):');
        for j := 0 to SL.Count - 1 do
          LogDebug('  ' + SL[j]);
      except
        LogWarn('RunCmdCapture: failed to split captured output for tag=' + OutTag);
      end;
    finally
      SL.Free;
    end;
  end
  else
    LogDebug('RunCmdCapture: no output for tag=' + OutTag +
      ' (command: ' + MaskPasswordsInString(CmdLine) + ')');
  Result := RC;
  LogDebug('RunCmdCapture: exit=' + IntToStr(RC) + ' tag=' + OutTag);
  LogExit('RunCmdCapture');
end;

// Run net.exe with stdout/stderr captured and logged.
// Like RunNetHidden but dumps the command output on failure.
// Uses the simulation bypass from RunNetHidden.
// Runs under the process watchdog: a hung net.exe (seen in
// RDPWrapKit_install_20261031-183924.log, where "net localgroup" blocked the whole
// installer) is now killed at the timeout and reported instead of freezing the
// wizard. RunCmdCaptureText owns the cmd.exe quoting rules, the captured output
// and the exit code.
function RunNetHiddenCapture(const Params, OutTag: string): Integer;
var
  OutText: string;
  SL: TStringList;
  j: Integer;
  RC: Integer;
begin
  LogEntry('RunNetHiddenCapture');
  if SimulateNetFailPowerShell then
  begin
    if not SimLogNetPsShown then
    begin
      LogSimulationScenario('System fails on net.exe commands and uses PowerShell fallback');
      SimLogNetPsShown := True;
    end;
    LogWarn('Simulation: forcing net.exe failure for: ' + MaskCommandForLog('net.exe', Params));
    Result := 1;
    LogExit('RunNetHiddenCapture');
    exit;
  end;

  RC := -1;
  LogDebug('RunNetHiddenCapture: ' + MaskCommandForLog('net.exe', Params));
  OutText := RunCmdCaptureText('net.exe ' + Params, OutTag, PS_TIMEOUT_NET, RC);
  LogDebug('RunNetHiddenCapture: exit=' + IntToStr(RC) + ' tag=' + OutTag);

  // Always dump whatever the command produced. Diagnostics must never depend on
  // a non-zero exit code: no output at all is itself a signal.
  if OutText <> '' then
  begin
    SL := TStringList.Create;
    try
      try
        SL.Text := OutText;
        LogDebug('net.exe output (' + OutTag + ', ' + IntToStr(SL.Count) + ' lines):');
        for j := 0 to SL.Count - 1 do
          LogDebug('  ' + SL[j]);
      except
        LogWarn('RunNetHiddenCapture: failed to split captured output for tag=' + OutTag);
      end;
    finally
      SL.Free;
    end;
  end
  else
    LogDebug('RunNetHiddenCapture: no output for tag=' + OutTag +
      ' (exit=' + IntToStr(RC) + ') - the command produced nothing');

  if RC = 0 then
    LogDebug('RunNetHiddenCapture: command succeeded (exit=0) for tag=' + OutTag);

  Result := RC;
  LogExit('RunNetHiddenCapture');
end;

// -----------------------------------------------------------------------------
// RANDOM TEMPORARY PASSWORD
// -----------------------------------------------------------------------------
// Replaces the old hard-coded throwaway password. The net.exe fallback needs a
// SHORT initial password: when the password handed to "net user X <pw> /add"
// is longer than 14 characters, net.exe prints a legacy LM-hash confirmation
// prompt and waits on stdin - which a hidden child never answers - so the
// command hangs until the watchdog kills it (field log 20261118-201326:
// create_ step TIMEOUT after 30000ms with 0 bytes of output, because the
// prompt text was still sitting in net.exe's unflushed stdout buffer).
// The password must never be a constant, otherwise an interrupted run leaves
// an account with a publicly known password.
function GenerateRandomPassword: string;
var
  Raw: string;
  i: Integer;
begin
  Result := '';
  // Generated in-process, so no child process is spawned for twelve random
  // characters. Random() is seeded per process by Setup, and the tick count and
  // PID are mixed in because Random alone is predictable across runs.
  // GetProcessIdHex already returns a string; IntToStr() on a string raises
  // "Runtime error (at ...): Type Mismatch" (field log 20261118-161245, which
  // died exactly here on the net.exe fallback path). Concatenate directly.
  Raw := IntToStr(GetTickCount and $FFFF) + GetProcessIdHex;
  // Pad with random digits up to 8 characters total. The final suffix below
  // brings the length to 12, safely under the 14-character LM prompt limit.
  i := 0;
  while (Length(Raw) < 8) and (i < 16) do
  begin
    Raw := Raw + IntToStr(Random(10));
    Inc(i);
  end;
  if Raw = '' then
    Raw := 'Tmp' + IntToStr(GetTickCount and $FFFF);
  // Truncate defensively: never hand net.exe a throwaway password of 14+ chars
  if Length(Raw) > 8 then
    Raw := Copy(Raw, 1, 8);
  // Guarantee complexity so the temporary password satisfies local policy
  // (digits + lowercase + uppercase + symbol). Total length: 12 characters.
  Result := Raw + 'aA9#';
end;

// Strip a DOMAIN\ or COMPUTER\ prefix from an account or group name
function StripDomainPrefix(const S: string): string;
var
  i, p: Integer;
begin
  Result := S;
  p := 0;
  for i := 1 to Length(Result) do
    if Result[i] = '\' then
      p := i;
  if p > 0 then
    Result := Copy(Result, p + 1, MaxInt);
end;

// Case-insensitive "starts with" test. Copy() never fails on a short string, so
// the length check is the whole guard: 'missing' does not start with 'missing:'.
function TextStartsWith(const S, Prefix: string): Boolean;
begin
  Result := (Length(Prefix) > 0) and (Length(S) >= Length(Prefix)) and
    (CompareText(Copy(S, 1, Length(Prefix)), Prefix) = 0);
end;

// -----------------------------------------------------------------------------
// RUNTIME CAPABILITY PROBE
// -----------------------------------------------------------------------------
// Determines which account-management facilities actually exist on this host and
// logs them, so the installer chooses a strategy that works instead of failing
// blind. Written into the install log header for support triage.
function LogCapabilityProbe: Boolean;
var
  ScriptPath: string;
  OutPath: string;
  PSParams: string;
  PSScript: string;
  ResultCode: Integer;
  SL: TStringList;
  i: Integer;
  Line: string;
  Key: string;
  Value: string;
  SepPos: Integer;
  GroupSpec: string;
  BarPos: Integer;
begin
  LogEntry('LogCapabilityProbe');
  Result := False;
  if CapabilityProbeDone then
  begin
    Result := True;
    LogExit('LogCapabilityProbe');
    exit;
  end;
  CapabilityProbeDone := True;

  // Defaults: assume the old behaviour unless the probe proves otherwise.
  LocalAccountsModuleAvailable := False;
  NetExeAvailable := False;
  AdsiAvailable := False;
  RDPGroupPresent := True;
  RDPGroupPresenceKnown := False;
  RDPGroupNameOnly := False;
  RDPGroupNameOnlySid := '';

  OutPath := TempFile('capability_probe.txt');
  ScriptPath := TempFile('capability_probe.ps1');
  PSScript :=
    'param([string]$OutPath)' + #13#10 +
    '$lines = @()' + #13#10 +
    'function Add-Line([string]$k, [string]$v) { $script:lines += ($k + ''='' + $v) }' + #13#10 +
    // Errors are reported with their type and message instead of a bare "missing".
    // The previous probe collapsed "the group is absent" and "the lookup itself
    // broke" into the same token, which made field log 20261216-175950 impossible
    // to diagnose from the log alone.
    'function Get-ErrText($e) { return ($e.Exception.GetType().Name + '':'' + (($e.Exception.Message) -replace ''\s+'', '' '')) }' + #13#10 +
    'function Add-SidLine([string]$sidText) {' + #13#10 +
    '  try {' + #13#10 +
    '    $sid = New-Object System.Security.Principal.SecurityIdentifier($sidText)' + #13#10 +
    '    Add-Line (''Sid-'' + $sidText) (''present:'' + $sid.Translate([System.Security.Principal.NTAccount]).Value)' + #13#10 +
    '  } catch {' + #13#10 +
    '    Add-Line (''Sid-'' + $sidText) (''missing:'' + (Get-ErrText $_))' + #13#10 +
    '  }' + #13#10 +
    '}' + #13#10 +
    'try { Add-Line ''PSHostPath'' ([System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName) } catch { Add-Line ''PSHostPath'' ''unknown'' }' + #13#10 +
    'try { Add-Line ''PSVersion'' ($PSVersionTable.PSVersion.ToString()) } catch { Add-Line ''PSVersion'' ''unknown'' }' + #13#10 +
    'try { if (Get-Command -Name New-LocalUser -ErrorAction SilentlyContinue) { Add-Line ''LocalAccounts'' ''available'' } else { Add-Line ''LocalAccounts'' ''missing'' } } catch { Add-Line ''LocalAccounts'' ''missing'' }' + #13#10 +
    'try { if (Get-Command -Name Get-CimInstance -ErrorAction SilentlyContinue) { Add-Line ''CimWmi'' ''available'' } else { Add-Line ''CimWmi'' ''missing'' } } catch { Add-Line ''CimWmi'' ''missing'' }' + #13#10 +
    'try { $null = [ADSI](''WinNT://'' + $env:COMPUTERNAME + '',computer''); Add-Line ''Adsi'' ''available'' } catch { Add-Line ''Adsi'' ''missing'' }' + #13#10 +
    'try { if (Test-Path ([System.IO.Path]::Combine($env:SystemRoot, ''System32\net.exe''))) { Add-Line ''NetExe'' ''available'' } else { Add-Line ''NetExe'' ''missing'' } } catch { Add-Line ''NetExe'' ''unknown'' }' + #13#10 +
    'Add-SidLine ''S-1-5-32-544''' + #13#10 +
    'Add-SidLine ''S-1-5-32-555''' + #13#10 +
    // The well-known SID is only ONE way to own the group. A group CREATED BY
    // NAME on an edition without the built-in one receives a machine-local SID
    // (S-1-5-21-...) and S-1-5-32-555 then fails to translate even though the
    // account properties clearly show "Remote Desktop Users" (field log
    // 20261216-175950). Enumerate the local groups through the WinNT provider
    // (in-process, no child process) and match on the SID first, then on name.
    'try {' + #13#10 +
    '  $rdpNames = @(''Remote Desktop Users'')' + #13#10 +
    '  try { $rdpNames += (New-Object System.Security.Principal.SecurityIdentifier(''S-1-5-32-555'')).Translate([System.Security.Principal.NTAccount]).Value.Split([char]92)[-1] } catch { }' + #13#10 +
    '  $computer = [ADSI](''WinNT://'' + $env:COMPUTERNAME + '',computer'')' + #13#10 +
    '  $builtinName = '''' ' + #13#10 +
    '  $nameOnlyName = '''' ' + #13#10 +
    '  $nameOnlySid = '''' ' + #13#10 +
    '  $seenGroups = @()' + #13#10 +
    '  foreach ($g in $computer.Children) {' + #13#10 +
    '    if ($g.SchemaClassName -eq ''Group'') {' + #13#10 +
    '      $gname = "$($g.Name)"' + #13#10 +
    '      $seenGroups += $gname' + #13#10 +
    '      $gsid = '''' ' + #13#10 +
    '      try { $gsid = (New-Object System.Security.Principal.SecurityIdentifier($g.InvokeGet(''objectSid''), 0)).Value } catch { $gsid = '''' }' + #13#10 +
    '      if ($gsid -eq ''S-1-5-32-555'') { $builtinName = $gname }' + #13#10 +
    '      elseif ($rdpNames -contains $gname) { $nameOnlyName = $gname; $nameOnlySid = $gsid }' + #13#10 +
    '    }' + #13#10 +
    '  }' + #13#10 +
    '  if ($builtinName -ne '''') { Add-Line ''Group-S-1-5-32-555'' (''present:'' + $builtinName) }' + #13#10 +
    '  elseif ($nameOnlyName -ne '''') { Add-Line ''Group-S-1-5-32-555'' (''name-only:'' + $nameOnlySid + ''|'' + $nameOnlyName) }' + #13#10 +
    '  else { Add-Line ''Group-S-1-5-32-555'' ''absent'' }' + #13#10 +
    '  Add-Line ''LocalGroups'' ($seenGroups -join '', '')' + #13#10 +
    // Full member list of the RDP-authorising groups: a stale/orphaned member
    // (deleted domain account, unresolvable SID) makes the WinNT group.Add /
    // members enumeration block on SID resolution - one plausible cause of the
    // ADSI watchdog timeouts. Logging the members makes that visible.
    '  $adminName = '''' ' + #13#10 +
    '  try { $adminName = (New-Object System.Security.Principal.SecurityIdentifier(''S-1-5-32-544'')).Translate([System.Security.Principal.NTAccount]).Value.Split([char]92)[-1] } catch { }' + #13#10 +
    '  foreach ($gn in @($builtinName, $nameOnlyName, $adminName)) {' + #13#10 +
    '    if ([string]::IsNullOrEmpty($gn)) { continue }' + #13#10 +
    '    try {' + #13#10 +
    '      $g = [ADSI](''WinNT://'' + $env:COMPUTERNAME + ''/'' + $gn + '',group'')' + #13#10 +
    '      $names = @()' + #13#10 +
    '      foreach ($m in $g.Members()) { $names += "$($m.Name)" }' + #13#10 +
    '      Add-Line (''Members-'' + $gn) ($names -join '', '')' + #13#10 +
    '    } catch { Add-Line (''Members-'' + $gn) (''error:'' + (Get-ErrText $_)) }' + #13#10 +
    '  }' + #13#10 +
    '} catch { Add-Line ''Group-S-1-5-32-555'' (''error:'' + (Get-ErrText $_)) }' + #13#10 +
    // Workgroup/domain context: an unreachable DC makes ADSI group/member calls
    // block for minutes, which is exactly the 90s watchdog signature.
    'try { Add-Line ''Domain'' ([System.Net.NetworkInformation.IPGlobalProperties]::GetIPGlobalProperties().DomainName) } catch { Add-Line ''Domain'' ''unknown'' }' + #13#10 +
    'try { Add-Line ''LsaNotificationPackages'' ((Get-ItemProperty -Path ''HKLM:\SYSTEM\CurrentControlSet\Control\Lsa'' -Name ''Notification Packages'' -ErrorAction SilentlyContinue).''Notification Packages'' -join '','') } catch { Add-Line ''LsaNotificationPackages'' ''unreadable'' }' + #13#10 +
    // Installed antivirus/EDR products: security software that hooks the SAM or
    // suspends a script host is the other classic cause of an ADSI call blocking
    // until the watchdog kills it.
    'try {' + #13#10 +
    '  $avNames = @()' + #13#10 +
    '  try { foreach ($av in (Get-CimInstance -Namespace root/SecurityCenter2 -ClassName AntivirusProduct -ErrorAction Stop)) { if ($av.displayName) { $avNames += $av.displayName } } } catch { }' + #13#10 +
    '  if ($avNames.Count -eq 0) { Add-Line ''AntivirusProducts'' ''none reported by SecurityCenter2'' } else { Add-Line ''AntivirusProducts'' ($avNames -join '', '') }' + #13#10 +
    '} catch { Add-Line ''AntivirusProducts'' ''unknown'' }' + #13#10 +
    '$lines | Out-File -FilePath $OutPath -Encoding UTF8' + #13#10 +
    'exit 0';
  SaveStringToFile(ScriptPath, PSScript, False);
  PSParams := BuildPSNamedParam('OutPath', OutPath);
  WriteInstallerLog('CapabilityProbe: PowerShell host=' + PSHost);
  RunPSFileTimed(ScriptPath, PSParams, 'CapabilityProbe', PS_TIMEOUT_SCRIPT, ResultCode);
  ImportAndDeleteTempFile(ScriptPath, 'CapabilityProbe script');
  LogDebug('CapabilityProbe: exit=' + IntToStr(ResultCode));

  if not FileExists(OutPath) then
  begin
    WriteInstallerLog('CapabilityProbe: WARNING - probe produced no output (exit=' + IntToStr(ResultCode) + '); using per-operation detection');
    LogExit('LogCapabilityProbe');
    exit;
  end;

  SL := TStringList.Create;
  try
    try
      SL.LoadFromFile(OutPath);
      for i := 0 to SL.Count - 1 do
      begin
        Line := Trim(SL[i]);
        if Line = '' then
          continue;
        SepPos := Pos('=', Line);
        if SepPos <= 0 then
        begin
          WriteInstallerLog('CapabilityProbe: ' + Line);
          continue;
        end;
        Key := Copy(Line, 1, SepPos - 1);
        Value := Copy(Line, SepPos + 1, MaxInt);
        WriteInstallerLog('CapabilityProbe: ' + Key + '=' + Value);

        if CompareText(Key, 'LocalAccounts') = 0 then
          LocalAccountsModuleAvailable := (CompareText(Value, 'available') = 0)
        else if CompareText(Key, 'Adsi') = 0 then
          AdsiAvailable := (CompareText(Value, 'available') = 0)
        else if CompareText(Key, 'NetExe') = 0 then
          NetExeAvailable := (CompareText(Value, 'available') = 0)
        else if CompareText(Key, 'Sid-' + SID_RDP_USERS) = 0 then
        begin
          // Value forms: present:<name> | missing:<type>:<message> |
          //              error:<type>:<message>
          // A non-resolving SID is NOT proof that the group is absent: a group
          // created by NAME under a machine-local SID produces the same
          // exception (field log 20261216-175950 - "Remote Desktop Users" was
          // visible in the account's properties while S-1-5-32-555 would not
          // translate). The Group- entry below decides presence when the SID
          // did not resolve, so presence is left unknown here.
          if TextStartsWith(Value, 'present:') then
          begin
            RDPGroupPresenceKnown := True;
            RDPGroupPresent := True;
            GroupRDPUsersName := StripDomainPrefix(Copy(Value, Length('present:') + 1, MaxInt));
          end
          else if (CompareText(Value, 'missing') = 0) or TextStartsWith(Value, 'missing:') then
          begin
            WriteInstallerLog('CapabilityProbe: SID ' + SID_RDP_USERS + ' did not resolve (' + Value + ') - checking for a local group of that name');
            RDPGroupPresenceKnown := False;
            RDPGroupPresent := False;
          end
          else
          begin
            // Probe error, not proof of absence: keep the optimistic default so
            // the per-operation path (which reports real errors) is used.
            WriteInstallerLog('CapabilityProbe: SID ' + SID_RDP_USERS + ' probe failed (' + Value + ') - presence unknown, per-operation detection will decide');
            RDPGroupPresenceKnown := False;
            RDPGroupPresent := True;
          end;
        end
        else if CompareText(Key, 'Group-' + SID_RDP_USERS) = 0 then
        begin
          // Value forms: present:<name> | name-only:<sid>|<name> | absent |
          //              error:<type>:<message>
          if TextStartsWith(Value, 'present:') then
          begin
            RDPGroupPresenceKnown := True;
            RDPGroupPresent := True;
            RDPGroupNameOnly := False;
            GroupRDPUsersName := Copy(Value, Length('present:') + 1, MaxInt);
          end
          else if TextStartsWith(Value, 'name-only:') then
          begin
            GroupSpec := Copy(Value, Length('name-only:') + 1, MaxInt);
            BarPos := Pos('|', GroupSpec);
            if BarPos > 0 then
            begin
              RDPGroupNameOnlySid := Copy(GroupSpec, 1, BarPos - 1);
              GroupRDPUsersName := Copy(GroupSpec, BarPos + 1, MaxInt);
            end
            else
            begin
              RDPGroupNameOnlySid := '';
              GroupRDPUsersName := GroupSpec;
            end;
            RDPGroupPresenceKnown := True;
            RDPGroupPresent := True;
            RDPGroupNameOnly := True;
            WriteInstallerLog('CapabilityProbe: group "' + GroupRDPUsersName + '" exists under machine-local SID ' +
              RDPGroupNameOnlySid + ' (not ' + SID_RDP_USERS + ') - it will be used by name');
          end
          else if CompareText(Value, 'absent') = 0 then
          begin
            // Only trust the enumeration when the SID lookup did not already
            // prove the built-in group exists.
            if not (RDPGroupPresenceKnown and RDPGroupPresent) then
            begin
              RDPGroupPresenceKnown := True;
              RDPGroupPresent := False;
            end;
          end
          else
            WriteInstallerLog('CapabilityProbe: local group enumeration failed (' + Value + ') - keeping the SID result');
        end
        else if CompareText(Key, 'Sid-' + SID_ADMINISTRATORS) = 0 then
        begin
          if (Length(Value) > Length('present:')) then
            GroupAdministratorsName := StripDomainPrefix(Copy(Value, Length('present:') + 1, MaxInt));
        end;
      end;
    except
      WriteInstallerLog('CapabilityProbe: failed to read probe output file');
    end;
  finally
    SL.Free;
    ImportAndDeleteTempFile(OutPath, 'CapabilityProbe output capture');
  end;

  if not LocalAccountsModuleAvailable then
    WriteInstallerLog('CapabilityProbe: Microsoft.PowerShell.LocalAccounts cmdlets are NOT available - account work will use ADSI/WinNT, CIM and net.exe instead');
  if RDPGroupPresenceKnown and (not RDPGroupPresent) then
    WriteInstallerLog('CapabilityProbe: Remote Desktop Users group is absent on this system (neither ' + SID_RDP_USERS +
      ' nor a local group of that name exists; Administrators membership is the RDP path)');
  if RDPGroupNameOnly then
    WriteInstallerLog('CapabilityProbe: Remote Desktop Users group is not the built-in group - using "' + GroupRDPUsersName +
      '" (sid=' + RDPGroupNameOnlySid + ') by name');
  if (not NetExeAvailable) and (not LocalAccountsModuleAvailable) then
    WriteInstallerLog('CapabilityProbe: WARNING - neither net.exe nor the LocalAccounts cmdlets are available; user creation may be impossible on this host');

  // RDP authorisation snapshot: which carrier group this machine will use and
  // every SID that currently holds SeRemoteInteractiveLogonRight. Read-only. It
  // makes the install log answer "why can (or can't) this account connect"
  // without needing a second run on the affected machine.
  //
  // /SimulateHomeEdition=Yes forces the Home answer here too: the capability
  // probe is what CreateRDPUsers consults for "does this edition have the group".
  if IsSimulatingHomeEdition then
  begin
    if RDPGroupPresent or RDPGroupNameOnly then
      WriteInstallerLog('SIMULATION: the built-in "' + GroupRDPUsersName +
        '" group exists on this machine but is being treated as absent for this run');
    RDPGroupPresenceKnown := True;
    RDPGroupPresent := False;
    RDPGroupNameOnly := False;
    RDPGroupNameOnlySid := '';
  end;
  LogRdpAuthorisationSnapshot;

  Result := True;
  LogExit('LogCapabilityProbe');
end;

// -----------------------------------------------------------------------------
// MODULE-INDEPENDENT LOCAL ACCOUNT AND GROUP HELPERS (ADSI / WinNT)
// -----------------------------------------------------------------------------
// SECURITY NOTE - WHY POWERSHELL IS STILL USED IN THIS SECTION
// Every call below (create/reset password, enable/disable, delete, group add,
// group membership validation, local user enumeration) runs over the WinNT ADSI
// provider inside a temporary .ps1 file through the tracked, watchdog-bounded
// launcher. This is deliberate and it is the one genuinely required PowerShell
// surface in the installer:
//   - the WinNT provider is a .NET/COM API with no Pascal Script binding;
//   - the cmdlet alternatives (Get-LocalUser / New-LocalUser) are absent on a
//     growing number of builds, which LogCapabilityProbe detects and logs;
//   - NetUserAdd/NetUserSetInfo would need Win32 record marshalling that this
//     script cannot express safely.
// Detection profile is therefore narrow on purpose: no -EncodedCommand, no
// download, no policy change, and the script never contains a password (the
// password is passed as a named parameter and every log line is redacted by
// RegisterLoggerSecret). Account work only happens when the user asks for it,
// and every mutation emits an AUDIT|cat=account-change record.
// -----------------------------------------------------------------------------
// These helpers deliberately avoid the Microsoft.PowerShell.LocalAccounts cmdlets
// (Get-LocalUser / New-LocalUser / Get-LocalGroup / Add-LocalGroupMember). That
// module is missing on many Windows 11 24H2+ / Server 2025 and debloated images,
// which is exactly what made every account operation fail silently in the field:
// the WMI/CIM style script failed, the cmd.exe-based fallback never actually ran,
// and the installer still reported success. The WinNT ADSI provider, SID
// translation and net.exe are always present, so they are the primary path now.
// -----------------------------------------------------------------------------

function BoolToIntStr(const Value: Boolean): string;
begin
  if Value then
    Result := '1'
  else
    Result := '0';
end;

// Log every line of a captured output file, then delete it.
// Everything passes through the logger, which scrubs registered secrets.
procedure DumpOutputFileToLog(const Tag, OutPath: string);
var
  SL: TStringList;
  j: Integer;
begin
  if not FileExists(OutPath) then
  begin
    LogDebug(Tag + ': no output file (' + OutPath + ')');
    exit;
  end;

  SL := TStringList.Create;
  try
    try
      SL.LoadFromFile(OutPath);
      if SL.Count > 0 then
      begin
        LogDebug(Tag + ' output (' + IntToStr(SL.Count) + ' lines):');
        for j := 0 to SL.Count - 1 do
          LogDebug('  ' + SL[j]);
      end
      else
        LogDebug(Tag + ': output file is empty');
    except
      LogWarn(Tag + ': failed to read output file: ' + OutPath);
    end;
  finally
    SL.Free;
    DeleteFile(OutPath);
  end;
end;

// Find a tagged line in a captured output file (BOM tolerant).
// Returns the whole matching line, or '' when the tag is absent.
function ReadOutputTag(const OutPath, Tag: string): string;
var
  SL: TStringList;
  i: Integer;
  Line: string;
begin
  Result := '';
  if not FileExists(OutPath) then
    exit;
  SL := TStringList.Create;
  try
    try
      SL.LoadFromFile(OutPath);
      for i := 0 to SL.Count - 1 do
      begin
        Line := Trim(SL[i]);
        if Pos(Tag, Line) > 0 then
        begin
          Result := Line;
          break;
        end;
      end;
    except
      Result := '';
    end;
  finally
    SL.Free;
  end;
end;

// Extract a human readable failure reason from a captured script output file
function ExtractOutputDetail(const OutPath: string): string;
var
  SL: TStringList;
  i, p: Integer;
  Line: string;
begin
  Result := '';
  if not FileExists(OutPath) then
    exit;
  SL := TStringList.Create;
  try
    try
      SL.LoadFromFile(OutPath);
      for i := 0 to SL.Count - 1 do
      begin
        Line := Trim(SL[i]);
        p := Pos('Message=', Line);
        if p > 0 then
        begin
          Result := Copy(Line, p + Length('Message='), MaxInt);
          break;
        end;
        p := Pos('Error=', Line);
        if p > 0 then
        begin
          Result := Copy(Line, p + Length('Error='), MaxInt);
          break;
        end;
      end;
    except
      Result := '';
    end;
  finally
    SL.Free;
  end;
  if Result = '' then
    Result := 'no detailed reason was reported by PowerShell';
end;

// -----------------------------------------------------------------------------
// ACCOUNT-OPERATION STAGE TRACE
// -----------------------------------------------------------------------------
// Field log 20261225-184105 could not say WHERE the ADSI scripts hung: the
// watchdog killed them, so they never reached their "catch"/"exit" blocks and
// wrote no output file at all. The helper below is written at the top of every
// account/group script and states which ADSI call it is inside at the moment of
// the hang, in a file that is opened, written and closed for every line:
//
//   * the installer dumps it when the watchdog kills the child, and
//   * its final state is copied to the desktop when the run fails (so solo
//     users who never press "Show Install Log" still have the evidence).
//
// The path comes from compilations-level {userappdata} and never changes, so
// the copy can be made without passing a new parameter to the scripts.
function AccountStageTracePath: string;
begin
  Result := ExpandConstant('{userappdata}\RDPWrapKit\account_stage_trace.log');
end;

// Make sure the trace directory exists: Add-Content inside the scripts is
// best-effort (wrapped in try/catch) and would silently write nothing when the
// folder is missing.
procedure EnsureAccountStageTraceDir;
var
  Dir: string;
begin
  Dir := ExpandConstant('{userappdata}\RDPWrapKit');
  if not DirExists(Dir) then
    ForceDirectories(Dir);
end;

// PowerShell helper injected into every ADSI account/group script. Uses the
// WinNT provider directly (the provider field logs show working here) so its
// own error handling cannot hide the operation under test.
function BuildPSStageHelper(const StagePath: string): string;
begin
  Result :=
    '$__stagePath = ''' + PSSingleQuote(StagePath) + '''' + #13#10 +
    'function Set-RdpStage([string]$stage) {' + #13#10 +
    '  try {' + #13#10 +
    '    $line = (Get-Date -Format ''HH:mm:ss.fff'') + '' '' + $PID + '' '' + $stage + '' (machine='' + $env:COMPUTERNAME + '', domain='' + $env:USERDOMAIN + '')''' + #13#10 +
    '    Add-Content -LiteralPath $__stagePath -Value $line -Encoding UTF8 -ErrorAction SilentlyContinue' + #13#10 +
    '  } catch { }' + #13#10 +
    '}' + #13#10;
end;

function BuildPSStageInit(const StagePath: string): string;
begin
  // Stage lines are APPENDED across every account/group script of one installer
  // run, so the complete sequence of a user's setup survives a kill. The first
  // script of the run truncates the file via the installer (ResetAccountStageTrace
  // in CreateRDPUsers); the previous run's lines can therefore never be confused
  // with this one.
  Result := BuildPSStageHelper(StagePath);
end;

// Empty the trace once per installer run (called from CreateRDPUsers before the
// first account script executes).
procedure ResetAccountStageTrace;
begin
  EnsureAccountStageTraceDir;
  // A trace left behind by a previous run is imported into the log before the
  // reset, so that earlier sequence survives the deletion of its file.
  ImportAndDeleteTempFile(AccountStageTracePath, 'Previous run account stage trace');
  LogDebug('StageTrace: reset ' + AccountStageTracePath);
end;

// Log the trace contents and keep them for the failure report (the desktop copy
// is what a user who never presses "Show Install Log" will find).
procedure DumpAccountStageTrace(const Context: string);
var
  TracePath, DestDir, DestPath: string;
begin
  TracePath := AccountStageTracePath;
  if not FileExists(TracePath) then
  begin
    LogDebug('StageTrace[' + Context + ']: no trace file at ' + TracePath);
    exit;
  end;
  LogInfo('StageTrace[' + Context + ']: ' + TracePath);
  DumpTextFileToLog('StageTrace[' + Context + ']', TracePath);
  try
    // GetInteractiveDesktop resolves the desktop of the user who LAUNCHED the
    // installer, which is not necessarily the elevated account running Setup.
    DestDir := GetInteractiveDesktop + '\RDPWrapKit_DebugLogs';
    if DirExists(DestDir) or CreateDir(DestDir) then
    begin
      // One fixed name: repeated dumps (one per watchdog timeout) overwrite it,
      // so the user always finds exactly one trace file to attach to a report.
      DestPath := DestDir + '\account_stage_trace.log';
      if CopyFile(TracePath, DestPath, False) then
        LogInfo('StageTrace[' + Context + ']: saved copy to ' + DestPath)
      else
        LogWarn('StageTrace[' + Context + ']: failed to save desktop copy for ' + TracePath);
    end;
  except
    LogWarn('StageTrace[' + Context + ']: desktop copy failed');
  end;
end;

// --- Account creation / password reset through ADSI -------------------------
// Success tags: ADSI_CREATE_OK (new account) or ADSI_SETPASSWORD_OK (existing).
function BuildCreateLocalUserPowerShellScript: string;
begin
  Result :=
    'param([string]$UserName, [string]$Password, [string]$OutPath)' + #13#10 +
    // Normalise the username exactly as Windows SAM stores it.
    '$UserName = "$UserName".Trim()' + #13#10 +
    '$ErrorActionPreference = ''Stop''' + #13#10 +
    BuildPSStageInit(AccountStageTracePath) +
    'Set-RdpStage ''create:start''' + #13#10 +
    'try {' + #13#10 +
    '  $computerName = $env:COMPUTERNAME' + #13#10 +
    '  Set-RdpStage ''create:bind-computer (WinNT provider, enumerating children)''' + #13#10 +
    '  $computer = [ADSI](''WinNT://'' + $computerName + '',computer'')' + #13#10 +
    '  $user = $null' + #13#10 +
    '  foreach ($child in $computer.Children) {' + #13#10 +
    '    if ($child.SchemaClassName -eq ''User'') { if ($child.Name -ieq $UserName) { $user = $child; break } }' + #13#10 +
    '  }' + #13#10 +
    '  $created = $false' + #13#10 +
    '  if ($null -eq $user) {' + #13#10 +
    '    Set-RdpStage ''create:Create(user) calling computer.Create''' + #13#10 +
    '    $user = $computer.Create(''user'', $UserName)' + #13#10 +
    '    try {' + #13#10 +
    '      Set-RdpStage ''create:new-account SetPassword/SetInfo (attempt 1)''' + #13#10 +
    '      $user.SetPassword($Password)' + #13#10 +
    '      $user.SetInfo()' + #13#10 +
    '    } catch {' + #13#10 +
    '      Set-RdpStage ''create:new-account SetPassword/SetInfo (attempt 2, after error)''' + #13#10 +
    '      $user.SetInfo()' + #13#10 +
    '      $user.SetPassword($Password)' + #13#10 +
    '      $user.SetInfo()' + #13#10 +
    '    }' + #13#10 +
    '    $created = $true' + #13#10 +
    '  } else {' + #13#10 +
    '    Set-RdpStage ''create:existing-account SetPassword/SetInfo''' + #13#10 +
    '    $user.SetPassword($Password)' + #13#10 +
    '    $user.SetInfo()' + #13#10 +
    '  }' + #13#10 +
    '  Set-RdpStage ''create:reopen-account + read UserFlags''' + #13#10 +
    '  $user = [ADSI](''WinNT://'' + $computerName + ''/'' + $UserName + '',user'')' + #13#10 +
    '  $flags = [int]$user.UserFlags.Value' + #13#10 +
    // 0x10000 = ADS_UF_DONT_EXPIRE_PASSWD, ~0x2 = clear ADS_UF_ACCOUNTDISABLE
    '  $flags = $flags -bor 0x10000' + #13#10 +
    '  $flags = $flags -band (-bnot 0x2)' + #13#10 +
    '  $user.UserFlags.Value = $flags' + #13#10 +
    '  Set-RdpStage ''create:UserFlags SetInfo (enable + password never expires)''' + #13#10 +
    '  $user.SetInfo()' + #13#10 +
    '  Set-RdpStage ''create:reopen-account + set PasswordExpired=0''' + #13#10 +
    '  $user = [ADSI](''WinNT://'' + $computerName + ''/'' + $UserName + '',user'')' + #13#10 +
    '  $user.PasswordExpired = 0' + #13#10 +
    '  Set-RdpStage ''create:PasswordExpired SetInfo''' + #13#10 +
    '  $user.SetInfo()' + #13#10 +
    '  if ($created) { @(''ADSI_CREATE_OK'', (''User='' + $UserName)) | Out-File -FilePath $OutPath -Encoding UTF8 }' + #13#10 +
    '  else { @(''ADSI_SETPASSWORD_OK'', (''User='' + $UserName)) | Out-File -FilePath $OutPath -Encoding UTF8 }' + #13#10 +
    '  Set-RdpStage ''create:done''' + #13#10 +
    '  exit 0' + #13#10 +
    '} catch {' + #13#10 +
    '  Set-RdpStage (''create:EXCEPTION '' + $_.Exception.Message)' + #13#10 +
    '  @(' + #13#10 +
    '    ''ADSI_USER_FAIL'',' + #13#10 +
    '    (''User='' + $UserName),' + #13#10 +
    '    (''ExceptionType='' + $_.Exception.GetType().FullName),' + #13#10 +
    '    (''Message='' + $_.Exception.Message),' + #13#10 +
    '    (''HResult='' + $_.Exception.HResult)' + #13#10 +
    '  ) | Out-File -FilePath $OutPath -Encoding UTF8' + #13#10 +
    '  exit 1' + #13#10 +
    '}';
end;

// Enable (Enable=1) or disable (Enable=0) a local account through ADSI
function BuildSetLocalUserStateScript: string;
begin
  Result :=
    'param([string]$UserName, [int]$Enable, [string]$OutPath)' + #13#10 +
    // Normalise the username exactly as Windows SAM stores it.
    '$UserName = "$UserName".Trim()' + #13#10 +
    '$ErrorActionPreference = ''Stop''' + #13#10 +
    'try {' + #13#10 +
    '  $user = [ADSI](''WinNT://'' + $env:COMPUTERNAME + ''/'' + $UserName + '',user'')' + #13#10 +
    '  $flags = [int]$user.UserFlags.Value' + #13#10 +
    '  if ($Enable -ne 0) { $flags = $flags -band (-bnot 0x2) } else { $flags = $flags -bor 0x2 }' + #13#10 +
    '  $user.UserFlags.Value = $flags' + #13#10 +
    '  $user.SetInfo()' + #13#10 +
    '  @(''SET_USER_STATE_OK'', (''User='' + $UserName), (''Enable='' + $Enable)) | Out-File -FilePath $OutPath -Encoding UTF8' + #13#10 +
    '  exit 0' + #13#10 +
    '} catch {' + #13#10 +
    '  @(''SET_USER_STATE_FAIL'', (''User='' + $UserName), (''Error='' + $_.Exception.Message)) | Out-File -FilePath $OutPath -Encoding UTF8' + #13#10 +
    '  exit 1' + #13#10 +
    '}';
end;

// Delete a local account through ADSI and verify that it is really gone.
// ADSI_DELETE_OK is only written after the account is confirmed absent.
function BuildDeleteLocalUserPowerShellScript: string;
begin
  Result :=
    'param([string]$UserName, [string]$OutPath)' + #13#10 +
    // Normalise the username exactly as Windows SAM stores it.
    '$UserName = "$UserName".Trim()' + #13#10 +
    '$ErrorActionPreference = ''Stop''' + #13#10 +
    'try {' + #13#10 +
    '  $computerName = $env:COMPUTERNAME' + #13#10 +
    '  $computer = [ADSI](''WinNT://'' + $computerName + '',computer'')' + #13#10 +
    '  $user = $null' + #13#10 +
    '  foreach ($child in $computer.Children) {' + #13#10 +
    '    if ($child.SchemaClassName -eq ''User'') { if ($child.Name -ieq $UserName) { $user = $child; break } }' + #13#10 +
    '  }' + #13#10 +
    '  if ($null -ne $user) {' + #13#10 +
    '    try { $user.DeleteObject(0) } catch { $computer.Delete(''user'', $UserName) }' + #13#10 +
    '  }' + #13#10 +
    '  $stillThere = $false' + #13#10 +
    '  foreach ($child in $computer.Children) {' + #13#10 +
    '    if ($child.SchemaClassName -eq ''User'') { if ($child.Name -ieq $UserName) { $stillThere = $true; break } }' + #13#10 +
    '  }' + #13#10 +
    '  if ($stillThere) {' + #13#10 +
    '    @(''ADSI_DELETE_FAIL'', (''User='' + $UserName), ''Error=the account still exists after deletion'') | Out-File -FilePath $OutPath -Encoding UTF8' + #13#10 +
    '    exit 1' + #13#10 +
    '  }' + #13#10 +
    '  @(''ADSI_DELETE_OK'', (''User='' + $UserName)) | Out-File -FilePath $OutPath -Encoding UTF8' + #13#10 +
    '  exit 0' + #13#10 +
    '} catch {' + #13#10 +
    '  @(''ADSI_DELETE_FAIL'', (''User='' + $UserName), (''Error='' + $_.Exception.Message)) | Out-File -FilePath $OutPath -Encoding UTF8' + #13#10 +
    '  exit 1' + #13#10 +
    '}';
end;

// Local account existence check without any cmdlets
function BuildUserExistsPowerShellScript: string;
begin
  Result :=
    'param([string]$UserName, [string]$OutPath)' + #13#10 +
    // Normalise the username exactly as Windows SAM stores it.
    '$UserName = "$UserName".Trim()' + #13#10 +
    'try {' + #13#10 +
    '  $computer = [ADSI](''WinNT://'' + $env:COMPUTERNAME + '',computer'')' + #13#10 +
    '  $found = $false' + #13#10 +
    '  foreach ($child in $computer.Children) {' + #13#10 +
    '    if ($child.SchemaClassName -eq ''User'') { if ($child.Name -ieq $UserName) { $found = $true; break } }' + #13#10 +
    '  }' + #13#10 +
    '  if ($found) { ''EXISTS=1'' | Out-File -FilePath $OutPath -Encoding UTF8 } else { ''EXISTS=0'' | Out-File -FilePath $OutPath -Encoding UTF8 }' + #13#10 +
    '  exit 0' + #13#10 +
    '} catch {' + #13#10 +
    '  ''EXISTS=UNKNOWN'' | Out-File -FilePath $OutPath -Encoding UTF8' + #13#10 +
    '  exit 1' + #13#10 +
    '}';
end;

// Group membership check without any cmdlets (ADSI IsMember / Members)
function BuildGroupMembershipPowerShellScript: string;
begin
  Result :=
    'param([string]$GroupName, [string]$UserName, [string]$OutPath)' + #13#10 +
    // Normalise the username exactly as Windows SAM stores it, so IsMember and
    // the member enumeration compare against the canonical name.
    '$UserName = "$UserName".Trim()' + #13#10 +
    '$ErrorActionPreference = ''Stop''' + #13#10 +
    BuildPSStageInit(AccountStageTracePath) +
    'Set-RdpStage (''membership:start group='' + $GroupName + '' user='' + $UserName)' + #13#10 +
    'try {' + #13#10 +
    '  $computerName = $env:COMPUTERNAME' + #13#10 +
    '  Set-RdpStage (''membership:bind-group WinNT://'' + $computerName + ''/'' + $GroupName)' + #13#10 +
    '  $group = [ADSI](''WinNT://'' + $computerName + ''/'' + $GroupName + '',group'')' + #13#10 +
    '  $memberPath = ''WinNT://'' + $computerName + ''/'' + $UserName + '',user''' + #13#10 +
    '  $found = $false' + #13#10 +
    '  Set-RdpStage (''membership:group.IsMember '' + $memberPath)' + #13#10 +
    '  try { if ($group.IsMember($memberPath)) { $found = $true } } catch { }' + #13#10 +
    '  if (-not $found) {' + #13#10 +
    '    Set-RdpStage (''membership:group.Members enumeration (can block on SID resolution)'')' + #13#10 +
    '    try { foreach ($m in $group.Members()) { if (("$($m.Name)").Trim() -ieq $UserName) { $found = $true; break } } } catch { }' + #13#10 +
    '  }' + #13#10 +
    '  if ($found) {' + #13#10 +
    '    ''MEMBER=True'' | Out-File -FilePath $OutPath -Encoding UTF8' + #13#10 +
    '    exit 0' + #13#10 +
    '  }' + #13#10 +
    '  ''MEMBER=False'' | Out-File -FilePath $OutPath -Encoding UTF8' + #13#10 +
    '  exit 2' + #13#10 +
    '} catch {' + #13#10 +
    '  ''CHECK_FAILED'' | Out-File -FilePath $OutPath -Encoding UTF8' + #13#10 +
    '  exit 1' + #13#10 +
    '}';
end;

// Validate group membership through ADSI. Returns False both when the account is
// not a member and when the check was inconclusive; callers must fall back to a
// secondary check (net localgroup) rather than treating False as "not a member".
function ValidateGroupMembershipADSI(const GroupName, UserName: string): Boolean;
var
  ScriptPath, OutPath, PSParams, Text: string;
  ResultCode: Integer;
  SL: TStringList;
begin
  LogEntry('ValidateGroupMembershipADSI');
  Result := False;
  if (GroupName = '') or (UserName = '') then
  begin
    LogExit('ValidateGroupMembershipADSI');
    exit;
  end;

  OutPath := TempFile('grp_adsi_' + SanitizeFileName(GroupName) + '_' + SanitizeFileName(UserName) + '.txt');
  ScriptPath := TempFile('group_membership_check.ps1');
  SaveStringToFile(ScriptPath, BuildGroupMembershipPowerShellScript, False);
  PSParams :=
    BuildPSNamedParam('GroupName', GroupName) + ' ' +
    BuildPSNamedParam('UserName', UserName) + ' ' +
    BuildPSNamedParam('OutPath', OutPath);
  RunPSFileTimed(ScriptPath, PSParams, 'ValidateGroupMembershipADSI', PS_TIMEOUT_SCRIPT, ResultCode);
  ImportAndDeleteTempFile(ScriptPath, 'ValidateGroupMembershipADSI script');

  if FileExists(OutPath) then
  begin
    Text := '';
    SL := TStringList.Create;
    try
      try
        SL.LoadFromFile(OutPath);
        Text := Trim(SL.Text);
      except
        Text := '';
      end;
    finally
      SL.Free;
      ImportAndDeleteTempFile(OutPath, 'ValidateGroupMembershipADSI output capture');
    end;
    if Pos('MEMBER=True', Text) > 0 then
      Result := True
    else if Pos('MEMBER=False', Text) > 0 then
      Result := False
    else
      LogWarn('ValidateGroupMembershipADSI: inconclusive check for group=' + GroupName + ' user=' + UserName + ' (exit=' + IntToStr(ResultCode) + ')');
  end
  else
    LogWarn('ValidateGroupMembershipADSI: no output for group=' + GroupName + ' user=' + UserName);

  LogDebug('ValidateGroupMembershipADSI: group=' + GroupName + ' user=' + UserName + ' result=' + BoolToStr(Result));
  LogExit('ValidateGroupMembershipADSI');
end;

// Local account existence check (ADSI first, net.exe as fallback)
function UserExistsLocal(const UserName: string): Boolean;
var
  ScriptPath, OutPath, PSParams, Text: string;
  ResultCode: Integer;
  SL: TStringList;
begin
  LogEntry('UserExistsLocal');
  Result := False;
  if UserName = '' then
  begin
    LogExit('UserExistsLocal');
    exit;
  end;

  OutPath := TempFile('user_exists_' + SanitizeFileName(UserName) + '.txt');
  ScriptPath := TempFile('user_exists_check.ps1');
  SaveStringToFile(ScriptPath, BuildUserExistsPowerShellScript, False);
  PSParams := BuildPSNamedParam('UserName', UserName) + ' ' + BuildPSNamedParam('OutPath', OutPath);
  RunPSFileTimed(ScriptPath, PSParams, 'UserExistsLocal', PS_TIMEOUT_SCRIPT, ResultCode);
  ImportAndDeleteTempFile(ScriptPath, 'UserExistsLocal script');

  Text := '';
  if FileExists(OutPath) then
  begin
    SL := TStringList.Create;
    try
      try
        SL.LoadFromFile(OutPath);
        Text := Trim(SL.Text);
      except
        Text := '';
      end;
    finally
      SL.Free;
      ImportAndDeleteTempFile(OutPath, 'UserExistsLocal output capture');
    end;
  end;

  if Pos('EXISTS=1', Text) > 0 then
    Result := True
  else if Pos('EXISTS=0', Text) > 0 then
    Result := False
  else
  begin
    // Inconclusive: net.exe output capture is reliable now, so use it
    Result := (RunNetHiddenCapture('user ' + QuoteExeArg(UserName), 'exists_' + UserName) = 0);
    LogDebug('UserExistsLocal: ADSI inconclusive for ' + UserName + '; net.exe fallback result=' + BoolToStr(Result));
  end;

  LogDebug('UserExistsLocal: user=' + UserName + ' exists=' + BoolToStr(Result));
  LogExit('UserExistsLocal');
end;

// Create or reset a local account through ADSI
function CreateLocalUserViaADSI(const UserName, Password: string; var ErrorText: string): Boolean;
var
  ScriptPath, OutPath, PSParams, Tag: string;
  ResultCode: Integer;
begin
  LogEntry('CreateLocalUserViaADSI');
  Result := False;
  ErrorText := '';
  // An earlier ADSI mutation already wedged until the watchdog killed it. On that
  // host every ADSI write blocks for the full timeout (field log 20261225-184105),
  // so go straight to the caller's net.exe fallback instead of burning another
  // PS_TIMEOUT_ACCOUNT on a call that cannot complete.
  if AdsiHangDetected then
  begin
    ErrorText := 'ADSI skipped: an earlier ADSI account operation on this host timed out';
    LogWarn('CreateLocalUserViaADSI: ADSI bypassed for ' + UserName + ' (AdsiHangDetected)');
    LogExit('CreateLocalUserViaADSI');
    exit;
  end;
  OutPath := TempFile('user_adsi_' + SanitizeFileName(UserName) + '.log');
  ScriptPath := TempFile('create_local_user_adsi.ps1');
  SaveStringToFile(ScriptPath, BuildCreateLocalUserPowerShellScript, False);
  PSParams :=
    BuildPSNamedParam('UserName', UserName) + ' ' +
    BuildPSNamedParam('Password', Password) + ' ' +
    BuildPSNamedParam('OutPath', OutPath);
  WriteInstallerLog('PowerShell File: ' + ScriptPath + ' ' + MaskPasswordsInString(PSParams));
  RunPSFileTimed(ScriptPath, PSParams, 'CreateLocalUserViaADSI', PS_TIMEOUT_ACCOUNT, ResultCode);
  ImportAndDeleteTempFile(ScriptPath, 'CreateLocalUserViaADSI script');

  Tag := ReadOutputTag(OutPath, 'ADSI_CREATE_OK');
  if Tag = '' then
    Tag := ReadOutputTag(OutPath, 'ADSI_SETPASSWORD_OK');
  Result := (Tag <> '');
  if Result and (Pos('ADSI_CREATE_OK', Tag) = 0) then
    LogWarn('CreateLocalUserViaADSI: user ' + UserName + ' already existed; its password was reset');
  if not Result then
  begin
    if LastPSTimedOut then
      ErrorText := 'the ADSI script was terminated by the watchdog after ' + IntToStr(PS_TIMEOUT_ACCOUNT) + 'ms'
    else
      ErrorText := ExtractOutputDetail(OutPath);
  end;
  DumpOutputFileToLog('CreateLocalUserViaADSI', OutPath);

  LogDebug('CreateLocalUserViaADSI: user=' + UserName + ' exit=' + IntToStr(ResultCode) + ' success=' + BoolToStr(Result));
  LogExit('CreateLocalUserViaADSI');
end;

// Enable or disable a local account through ADSI
function SetLocalUserEnabledViaADSI(const UserName: string; const Enable: Boolean; var ErrorText: string): Boolean;
var
  ScriptPath, OutPath, PSParams, Tag: string;
  ResultCode: Integer;
begin
  LogEntry('SetLocalUserEnabledViaADSI');
  Result := False;
  ErrorText := '';
  if AdsiHangDetected then
  begin
    ErrorText := 'ADSI skipped: an earlier ADSI account operation on this host timed out';
    LogWarn('SetLocalUserEnabledViaADSI: ADSI bypassed for ' + UserName + ' (AdsiHangDetected)');
    LogExit('SetLocalUserEnabledViaADSI');
    exit;
  end;
  OutPath := TempFile('user_state_' + SanitizeFileName(UserName) + '.log');
  ScriptPath := TempFile('set_local_user_state.ps1');
  SaveStringToFile(ScriptPath, BuildSetLocalUserStateScript, False);
  PSParams :=
    BuildPSNamedParam('UserName', UserName) + ' ' +
    BuildPSNamedParam('Enable', BoolToIntStr(Enable)) + ' ' +
    BuildPSNamedParam('OutPath', OutPath);
  RunPSFileTimed(ScriptPath, PSParams, 'SetLocalUserEnabledViaADSI', PS_TIMEOUT_ACCOUNT, ResultCode);
  ImportAndDeleteTempFile(ScriptPath, 'SetLocalUserEnabledViaADSI script');

  Tag := ReadOutputTag(OutPath, 'SET_USER_STATE_OK');
  Result := (Tag <> '');
  if not Result then
    ErrorText := ExtractOutputDetail(OutPath);
  DumpOutputFileToLog('SetLocalUserEnabledViaADSI', OutPath);

  LogDebug('SetLocalUserEnabledViaADSI: user=' + UserName + ' enable=' + BoolToStr(Enable) + ' result=' + BoolToStr(Result));
  LogExit('SetLocalUserEnabledViaADSI');
end;

// Delete a local account through ADSI and verify that it is really gone
function DeleteLocalUserViaADSI(const UserName: string; var ErrorText: string): Boolean;
var
  ScriptPath, OutPath, PSParams, Tag: string;
  ResultCode: Integer;
begin
  LogEntry('DeleteLocalUserViaADSI');
  Result := False;
  ErrorText := '';
  if AdsiHangDetected then
  begin
    ErrorText := 'ADSI skipped: an earlier ADSI account operation on this host timed out';
    LogWarn('DeleteLocalUserViaADSI: ADSI bypassed for ' + UserName + ' (AdsiHangDetected)');
    LogExit('DeleteLocalUserViaADSI');
    exit;
  end;
  OutPath := TempFile('user_delete_' + SanitizeFileName(UserName) + '.log');
  ScriptPath := TempFile('delete_local_user.ps1');
  SaveStringToFile(ScriptPath, BuildDeleteLocalUserPowerShellScript, False);
  PSParams := BuildPSNamedParam('UserName', UserName) + ' ' + BuildPSNamedParam('OutPath', OutPath);
  RunPSFileTimed(ScriptPath, PSParams, 'DeleteLocalUserViaADSI', PS_TIMEOUT_ACCOUNT, ResultCode);
  ImportAndDeleteTempFile(ScriptPath, 'DeleteLocalUserViaADSI script');

  Tag := ReadOutputTag(OutPath, 'ADSI_DELETE_OK');
  Result := (Tag <> '');
  if not Result then
    ErrorText := ExtractOutputDetail(OutPath);
  DumpOutputFileToLog('DeleteLocalUserViaADSI', OutPath);

  LogDebug('DeleteLocalUserViaADSI: user=' + UserName + ' exit=' + IntToStr(ResultCode) + ' success=' + BoolToStr(Result));
  LogExit('DeleteLocalUserViaADSI');
end;

// Containment for an account that could not be removed: disable it so a partial
// account can never be used to log on. This is a security requirement, because a
// failed creation sequence used to leave an account holding a known password.
procedure DisableLocalUserAccount(const UserName: string);
var
  ErrText: string;
  Ok: Boolean;
begin
  LogEntry('DisableLocalUserAccount');
  if UserName = '' then
  begin
    LogExit('DisableLocalUserAccount');
    exit;
  end;

  Ok := SetLocalUserEnabledViaADSI(UserName, False, ErrText);
  if Ok then
    LogWarn('DisableLocalUserAccount: account ' + UserName + ' was disabled to prevent unauthorised use')
  else
  begin
    LogError('DisableLocalUserAccount: could not disable account ' + UserName + ' (' + ErrText + '); trying net.exe');
    if RunNetHiddenCapture('user ' + QuoteExeArg(UserName) + ' /active:no', 'disable_' + UserName) = 0 then
      LogWarn('DisableLocalUserAccount: account ' + UserName + ' disabled via net.exe')
    else
      LogError('DisableLocalUserAccount: FAILED to disable account ' + UserName + ' - it may still be usable');
  end;

  LogExit('DisableLocalUserAccount');
end;

// Add a user to a local group through ADSI, with net.exe fallback, and verify the
// membership independently before reporting success.
function AddUserToGroupViaADSI(const GroupSid, GroupName, UserName: string; var ErrorText: string): Boolean;
var
  ScriptPath, OutPath, PSParams, Tag, RawOut: string;
  ResultCode: Integer;
begin
  LogEntry('AddUserToGroupViaADSI');
  Result := False;
  ErrorText := '';

  if AdsiHangDetected then
  begin
    // Report the same shape as a failed ADSI add so the existing net.exe fallback
    // below runs immediately instead of waiting out another timeout.
    ErrorText := 'ADSI skipped: an earlier ADSI account operation on this host timed out';
    LogWarn('AddUserToGroupViaADSI: ADSI bypassed for group=' + GroupName + ' user=' + UserName +
      '; going straight to net.exe');
    if RunNetHiddenCapture('localgroup ' + QuoteExeArg(GroupName) + ' ' + QuoteExeArg(UserName) + ' /add',
      'addgroup_' + UserName) <> 0 then
    begin
      LogWarn('AddUserToGroupViaADSI: net.exe add also failed for group=' + GroupName + ' user=' + UserName);
      LogExit('AddUserToGroupViaADSI');
      exit;
    end;
    Result := ValidateGroupMembership(GroupName, UserName);
    if Result then
      ErrorText := ''
    else
      ErrorText := 'the account does not appear in the group after the add';
    LogDebug('AddUserToGroupViaADSI: direct net.exe path group=' + GroupName + ' user=' + UserName +
      ' result=' + BoolToStr(Result));
    LogExit('AddUserToGroupViaADSI');
    exit;
  end;

  OutPath := TempFile('add_group_' + SanitizeFileName(UserName) + '_' + SanitizeFileName(GroupName) + '.log');
  ScriptPath := TempFile('add_group_adsi.ps1');
  SaveStringToFile(ScriptPath, BuildAddGroupMemberPowerShellScript(GroupSid, GroupName, UserName, OutPath, 'ADD_GROUP_OK'), False);
  PSParams :=
    BuildPSNamedParam('GroupSid', GroupSid) + ' ' +
    // The name is the fallback for a group that exists under a machine-local SID
    // because it was created by name (no built-in group on this edition).
    BuildPSNamedParam('GroupName', GroupName) + ' ' +
    BuildPSNamedParam('UserName', UserName) + ' ' +
    BuildPSNamedParam('OutPath', OutPath) + ' ' +
    BuildPSNamedParam('SuccessTag', 'ADD_GROUP_OK');
  RunPSFileTimed(ScriptPath, PSParams, 'AddUserToGroupViaADSI', PS_TIMEOUT_ACCOUNT, ResultCode);
  ImportAndDeleteTempFile(ScriptPath, 'AddUserToGroupViaADSI script');

  Tag := ReadOutputTag(OutPath, 'ADD_GROUP_OK');
  Result := (Tag <> '');
  // Keep the raw output: ExtractOutputDetail only returns the text behind a
  // "Message="/"Error=" tag, and the identity-translation failure is reported on
  // the line AFTER an empty "Message=" line.
  RawOut := ReadTextFileSafe(OutPath);
  if not Result then
    ErrorText := ExtractOutputDetail(OutPath);
  DumpOutputFileToLog('AddUserToGroupViaADSI[' + GroupName + ']', OutPath);

  if not Result then
  begin
    // The script only reports this wording after BOTH the well-known SID and the
    // group NAME failed to resolve, so it genuinely means the group does not exist
    // on this edition. Running net.exe for it is pointless and used to block the
    // installer for minutes, so that case is reported and skipped outright.
    if (Pos('could not be translated', RawOut) > 0) or
       (Pos('IdentityNotMapped', RawOut) > 0) then
    begin
      LogInfo('AddUserToGroupViaADSI: group ' + GroupName + ' does not exist on this system; ' +
        'skipping the group add (net.exe fallback not attempted)');
      ErrorText := 'the group ' + GroupName + ' does not exist on this system';
    end
    else
    begin
      LogWarn('AddUserToGroupViaADSI: ADSI add failed for group=' + GroupName + ' user=' + UserName + '; trying net.exe');
      if RunNetHiddenCapture('localgroup ' + QuoteExeArg(GroupName) + ' ' + QuoteExeArg(UserName) + ' /add', 'addgroup_' + UserName) = 0 then
      begin
        Result := True;
        ErrorText := '';
      end
      else
        LogWarn('AddUserToGroupViaADSI: net.exe add also failed for group=' + GroupName + ' user=' + UserName);
    end;
  end;

  // Never trust the add itself - confirm the membership independently
  if Result and (not ValidateGroupMembership(GroupName, UserName)) then
  begin
    LogError('AddUserToGroupViaADSI: membership verification failed for group=' + GroupName + ' user=' + UserName);
    ErrorText := 'the account does not appear in the group after the add';
    Result := False;
  end;

  // Rescue path: the add step can report failure for a member that is actually
  // present (ADSI/net.exe surface "already a member" as an error). Re-check
  // once before giving up so a verifiable membership is never reported - or
  // acted on downstream (account containment) - as a failure.
  if (not Result) and ValidateGroupMembership(GroupName, UserName) then
  begin
    LogWarn('AddUserToGroupViaADSI: add reported failure for group=' + GroupName + ' user=' + UserName + ' but membership is verified; treating as success');
    Result := True;
    ErrorText := '';
  end;

  if Result then
    LogInfo('AddUserToGroupViaADSI: user=' + UserName + ' added to group=' + GroupName);

  LogDebug('AddUserToGroupViaADSI: group=' + GroupName + ' user=' + UserName + ' result=' + BoolToStr(Result));
  LogExit('AddUserToGroupViaADSI');
end;

// -----------------------------------------------------------------------------
// RDP WRAPPER AUTOUPDATE TASK CONFLICT
// -----------------------------------------------------------------------------
// RDP Wrapper is an alternate method to enable local RDP. Its installer can
// register a scheduled task named "RDP Wrapper Autoupdate" that periodically
// re-applies RDP Wrapper's TermService hooks, which breaks TermWrap (the
// wrapper RDPWrapKit installs).  We detect that task when the user chooses to
// (re)install TermWrap, inform the user, and disable it during installation.

// Returns True when the "RDP Wrapper Autoupdate" scheduled task exists.
function IsRdpWrapperAutoupdateTaskPresent: Boolean;
var
  TaskFile: string;
  TaskKey: string;
  ByFile, ByRegistry: Boolean;
begin
  LogEntry('IsRdpWrapperAutoupdateTaskPresent');
  // In-process checks only: spawning a query here cost 3.4s of frozen UI in the
  // field log of 04:00:02-04:00:05 because it runs inside the Setup Options
  // [Next] handler. A task in the root task folder always has a definition file
  // under System32\Tasks and a TaskCache\Tree registry key, so either signal
  // proves the task exists - no process spawn needed.
  TaskFile := ExpandConstant('{sys}\Tasks\RDP Wrapper Autoupdate');
  TaskKey := 'SOFTWARE\Microsoft\Windows NT\CurrentVersion\Schedule\TaskCache\Tree\RDP Wrapper Autoupdate';
  ByFile := FileExists(TaskFile);
  ByRegistry := RegKeyExists(HKLM, TaskKey);
  Result := ByFile or ByRegistry;
  LogDebug('IsRdpWrapperAutoupdateTaskPresent: file=' + BoolToStr(ByFile) + ' (' + TaskFile +
    '), registry=' + BoolToStr(ByRegistry) + ' -> present=' + BoolToStr(Result));
  LogInfo('RDP Wrapper autoupdate task present: ' + BoolToStr(Result));
  LogExit('IsRdpWrapperAutoupdateTaskPresent');
end;

// Enable the "password never expires" flag on every local account.
//
// The Microsoft.PowerShell.LocalAccounts cmdlets (Set-LocalUser
// -PasswordNeverExpires / -AccountNeverExpires) are missing on a growing number
// of builds, which LogCapabilityProbe reports, so that quick fix did nothing
// there. ADSI is always present. Both flags reduce to the same
// UF_DONT_EXPIRE_PASSWD (0x10000) bit.
// Why PowerShell is still required here: the WinNT ADSI provider is a .NET API
// with no Pascal Script equivalent, and NetUserSetInfo would need a win32
// record marshaller that this script cannot express safely.
function BuildPasswordNeverExpiresScript: string;
begin
  Result :=
    'param([string]$OutPath)' + #13#10 +
    'try {' + #13#10 +
    '  $computer = [ADSI](''WinNT://'' + $env:COMPUTERNAME + '',computer'')' + #13#10 +
    '  $changed = 0' + #13#10 +
    '  foreach ($child in $computer.Children) {' + #13#10 +
    '    if ($child.SchemaClassName -ne ''User'') { continue }' + #13#10 +
    '    try {' + #13#10 +
    '      $flags = [int]$child.UserFlags.Value' + #13#10 +
    '      $desired = $flags -bor 0x10000' + #13#10 +
    '      if ($desired -ne $flags) {' + #13#10 +
    '        $child.UserFlags.Value = $desired' + #13#10 +
    '        $child.SetInfo()' + #13#10 +
    '        $changed = $changed + 1' + #13#10 +
    '      }' + #13#10 +
    '    } catch { }' + #13#10 +
    '  }' + #13#10 +
    '  @(''PW_NEVER_EXPIRES_OK'', (''Changed='' + $changed)) | Out-File -FilePath $OutPath -Encoding UTF8' + #13#10 +
    '  exit 0' + #13#10 +
    '} catch {' + #13#10 +
    '  @(''PW_NEVER_EXPIRES_FAIL'', (''Error='' + $_.Exception.Message)) | Out-File -FilePath $OutPath -Encoding UTF8' + #13#10 +
    '  exit 1' + #13#10 +
    '}' + #13#10;
end;

procedure SetAllLocalAccountsPasswordNeverExpires;
var
  ScriptPath, OutPath, PSParams, Tag: string;
  ResultCode: Integer;
begin
  LogEntry('SetAllLocalAccountsPasswordNeverExpires');
  OutPath := TempFile('pw_never_expires.log');
  ScriptPath := TempFile('pw_never_expires.ps1');
  SaveStringToFile(ScriptPath, BuildPasswordNeverExpiresScript, False);
  PSParams := BuildPSNamedParam('OutPath', OutPath);
  RunPSFileTimed(ScriptPath, PSParams, 'SetAllLocalAccountsPasswordNeverExpires',
    PS_TIMEOUT_SCRIPT, ResultCode);
  ImportAndDeleteTempFile(ScriptPath, 'Generated account script');

  Tag := ReadOutputTag(OutPath, 'PW_NEVER_EXPIRES_OK');
  if Tag <> '' then
  begin
    LogInfo('QuickFixes: password-never-expires applied (' + Tag + ')');
    LogAudit('account-change', 'password-never-expires', 'all-local-accounts', 'success', 'user-selected-quickfix');
  end
  else
  begin
    LogWarn('QuickFixes: password-never-expires failed (exit=' + IntToStr(ResultCode) + ')');
    LogAudit('account-change', 'password-never-expires', 'all-local-accounts', 'failed', 'user-selected-quickfix');
  end;
  DumpOutputFileToLog('SetAllLocalAccountsPasswordNeverExpires', OutPath);
  LogExit('SetAllLocalAccountsPasswordNeverExpires');
end;

// Disables the "RDP Wrapper Autoupdate" scheduled task (no-op if absent).
//
// This is a conflict resolution, not a required action: it only runs when
// IsRdpWrapperAutoupdateTaskPresent already found the task AND the user was
// told about it at the options page. The COM Task Scheduler API performs the
// disable in-process, so no task-scheduler command line is ever created.
procedure DisableRdpWrapperAutoupdateTask;
var
  Service: Variant;
  Root: Variant;
  Task: Variant;
  Reason: string;
begin
  LogEntry('DisableRdpWrapperAutoupdateTask');
  Reason := 'not-found';
  try
    Service := CreateOleObject('Schedule.Service');
    Service.Connect;
    Root := Service.GetFolder('\');
    Task := Root.GetTask('RDP Wrapper Autoupdate');
    Task.Enabled := False;
    Reason := 'disabled';
  except
    Reason := 'exception';
  end;

  if Reason = 'disabled' then
  begin
    LogInfo('Scheduled task "RDP Wrapper Autoupdate" disabled');
    LogAudit('scheduled-task', 'disable', 'RDP Wrapper Autoupdate', 'disabled', 'conflicts-with-termwrap-hook');
  end
  else
  begin
    LogWarn('Could not disable scheduled task "RDP Wrapper Autoupdate" (' + Reason + ')');
    LogAudit('scheduled-task', 'disable', 'RDP Wrapper Autoupdate', Reason, 'conflicts-with-termwrap-hook');
  end;
  LogExit('DisableRdpWrapperAutoupdateTask');
end;

// Sleep with UI updates (uses WaitWithUI to keep the window fully responsive)
procedure SleepWithUI(Milliseconds: Integer);
begin
  WaitWithUI(Milliseconds);
  if Assigned(WizardForm) then
    WizardForm.Update;
end;

// Convert plain text to a minimal RTF string (escapes braces and backslashes and converts CRLF to \par)
function PlainToRtf(const S: string): string;
var
  i: Integer;
  ch: string;
begin
  Result := '{\rtf1\ansi ';
  i := 1;
  while i <= Length(S) do
  begin
    if (i < Length(S)) and (S[i] = #13) and (S[i+1] = #10) then
    begin
      Result := Result + '\par ';
      i := i + 2;
    end
    else
    begin
      ch := Copy(S, i, 1);
      if ch = '\' then Result := Result + '\\'
      else if ch = '{' then Result := Result + '\{'
      else if ch = '}' then Result := Result + '\}'
      else Result := Result + ch;
      i := i + 1;
    end;
  end;
  Result := Result + '}';
end;

function RGBToColor(R, G, B: Integer): Longint;
begin
  Result := (B shl 16) or (G shl 8) or R;
end;

// Resolve a TColor to an actual RGB value.
// System color constants (clBtnFace, clWindow, etc.) have bit 31 set (negative when
// treated as a signed Longint).  GetSysColor converts the index to a real BGR value.
function ResolveColor(C: Longint): Longint;
begin
  if C < 0 then
    Result := GetSysColor(C and $FF)
  else
    Result := C;
end;

function IsDarkColor(C: Longint): Boolean;
var R, G, B, bright: Integer;
begin
  C := ResolveColor(C);
  R := C and $FF;
  G := (C shr 8) and $FF;
  B := (C shr 16) and $FF;
  bright := (R * 299 + G * 587 + B * 114) div 1000;
  Result := bright < 128;
end;

function PlainToRtfWithColor(const S: string; Color: Longint): string;
var
  i: Integer;
  ch: string;
  R, G, B: Integer;
begin
  R := Color and $FF;
  G := (Color shr 8) and $FF;
  B := (Color shr 16) and $FF;
  Result := '{\rtf1\ansi{\colortbl;' +
    '\red' + IntToStr(R) + '\green' + IntToStr(G) + '\blue' + IntToStr(B) + ';}';
  i := 1;
  while i <= Length(S) do
  begin
    if (i < Length(S)) and (S[i] = #13) and (S[i+1] = #10) then
    begin
      Result := Result + '\par ';
      i := i + 2;
    end
    else
    begin
      ch := Copy(S, i, 1);
      if ch = '\' then Result := Result + '\\'
      else if ch = '{' then Result := Result + '\{'
      else if ch = '}' then Result := Result + '\}'
      else Result := Result + ch;
      i := i + 1;
    end;
  end;
  Result := Result + '}';
end;

// Resolve a well-known SID to its localized name, with no child process.
// A spawned query cost ~1s (measured in field logs), and this is called from
// the launcher admin check, so it sits directly on the user-visible path.
function GetLocalizedGroupName(const Sid, Fallback: string): string;
var
  SidPtr: Cardinal;
  NameBuf: string;
  DomainBuf: string;
  ResolvedName: string;
  CchName: Cardinal;
  CchDomain: Cardinal;
  UseType: Cardinal;
begin
  Result := Fallback;
  SidPtr := 0;
  if not ConvertStringSidToSidW(Sid, SidPtr) then
    exit;
  try
    CchName := 256;
    CchDomain := 256;
    SetLength(NameBuf, CchName);
    SetLength(DomainBuf, CchDomain);
    if LookupAccountSidW('', SidPtr, NameBuf, CchName, DomainBuf, CchDomain, UseType) then
    begin
      // Do NOT trust CchName arithmetic: verified empirically that this API does
      // not count the terminating null the way GetUserNameW does, so subtracting
      // one truncates the name ("Administrators" -> "Administrator").
      if (CchName > 0) and (CchName <= Length(NameBuf)) then
        SetLength(NameBuf, CchName);
      ResolvedName := TrimWin32Buffer(NameBuf);
      if ResolvedName <> '' then
        Result := ResolvedName;
    end;
  finally
    LocalFreeMem(SidPtr);
  end;
end;

// Pre-trust the current user's RDP client for RDP_LOOPBACK_IP.
// Creates the LocalDevices registry entry that Windows sets when the user ticks
// "Don't ask me again". Value 76 (0x4C) is the device/resource trust flag set.
//
// This is a plain registry write. RegSetDWordIfChanged creates the intermediate
// keys itself, so the trust entry needs no child process.
procedure PreTrustRDPCertCurrentUser;
var
  OpTick: Cardinal;
  LauncherName: string;
  LauncherSid: string;
  CL: TStringList;
begin
  LogEntry('PreTrustRDPCertCurrentUser');
  OpTick := GetTickCount;

  // The comment block the changes-file section carries. Written only when a value is
  // really added: a machine that already trusts 127.0.0.2 records nothing.
  CL := TStringList.Create;
  try
    AddChangeComment(CL, 'What: the "don''t ask me again" trust entry for ' + RDP_LOOPBACK_IP +
      ' in the Remote Desktop client');
    AddChangeComment(CL, '      (LocalDevices, under the hive of the user who launches the shortcut -');
    AddChangeComment(CL, '      ' + IntToStr(LOCALDEVICES_TRUST_VALUE) +
      ' is the trust flag Windows itself writes when the consent prompt is accepted).');
    AddChangeComment(CL, 'Why:  TermWrap connects to the local machine through ' + RDP_LOOPBACK_IP +
      ', so without this');
    AddChangeComment(CL, '      the client asks "do you trust this connection?" on every launch of a');
    AddChangeComment(CL, '      shortcut this installer created.');
    AddChangeComment(CL, 'Undo: delete the ' + RDP_LOOPBACK_IP + ' value under');
    AddChangeComment(CL, '      Software\Microsoft\Terminal Server Client\LocalDevices - the prompt simply');
    AddChangeComment(CL, '      comes back.');

    // FIELD LESSON (log 20261129-134741): HKCU under an elevated installer is
    // the ELEVATED ADMIN's hive, but the person who double-clicks the shortcut
    // is the LAUNCHER (a non-admin "Main" in that log, elevated via "Run as
    // different user"). The consent-suppression entry must live in the
    // LAUNCHER's hive or mstsc shows the certificate prompt every launch.
    // The interactive user's SID is resolved through ProfileList (the same
    // mechanism GetInteractiveDesktop uses) and the value is written to
    // HKU\<SID>\...\LocalDevices directly.
    LauncherName := GetInteractiveUserName;
    LauncherSid := '';
    if LauncherName <> '' then
      LauncherSid := FindSidForUserName(LauncherName);

    if LauncherSid <> '' then
    begin
      // The section name carries the root, because the value goes into the LAUNCHER's
      // own hive - the uninstall then sends its delete/restore to the same hive.
      if RegApplyAndRecordDWord('Registry.LocalDevices.HKU.' + RDP_LOOPBACK_IP, CL, HKU, 'HKU',
        LauncherSid + '\Software\Microsoft\Terminal Server Client\LocalDevices',
        RDP_LOOPBACK_IP, LOCALDEVICES_TRUST_VALUE, 'user-consent-suppression') then
        LogInfo('PreTrustRDPCertCurrentUser: LocalDevices entry for ' + RDP_LOOPBACK_IP +
          ' is in place in the LAUNCHER hive (' + LauncherName + ', SID ' + LauncherSid + ')')
      else
        LogWarn('PreTrustRDPCertCurrentUser: could not write the LocalDevices entry for ' +
          RDP_LOOPBACK_IP + ' in the launcher hive (' + LauncherName + ')');
    end
    else
    begin
      // Fallback: the elevated process's own HKCU (better than nothing when the
      // launcher could not be resolved - e.g. services contexts).
      if RegApplyAndRecordDWord('Registry.LocalDevices.HKCU.' + RDP_LOOPBACK_IP, CL, HKCU, 'HKCU',
        'Software\Microsoft\Terminal Server Client\LocalDevices',
        RDP_LOOPBACK_IP, LOCALDEVICES_TRUST_VALUE, 'user-consent-suppression') then
        LogInfo('PreTrustRDPCertCurrentUser: LocalDevices entry for ' + RDP_LOOPBACK_IP +
          ' is in place in HKCU (launcher could not be resolved; interactive user=' +
          LauncherName + ')')
      else
        LogWarn('PreTrustRDPCertCurrentUser: could not write the LocalDevices entry for ' +
          RDP_LOOPBACK_IP + ' in HKCU');
    end;
  finally
    CL.Free;
  end;

  LogInfo('PreTrustRDPCertCurrentUser completed [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  LogExit('PreTrustRDPCertCurrentUser');
end;

// -----------------------------------------------------------------------------
// WINDOWS SERVICE MANAGEMENT
// -----------------------------------------------------------------------------

// Returns the Remote Desktop service status ("Running", "Stopped", ...) or ''
// when the service is not installed at all. This is the single query used by both
// the Show RDP Info page and the Install TermWrap guard.
function GetTermServiceStatus: string;
var
  State: Cardinal;
begin
  LogEntry('GetTermServiceStatus');
  // Queried through the service control manager in-process, which answers in
  // microseconds inside a [Next] handler.
  Result := '';
  if WinQueryServiceState('TermService', State) then
  begin
    case State of
      SVC_STATE_STOPPED:       Result := 'Stopped';
      SVC_STATE_START_PENDING: Result := 'Start Pending';
      SVC_STATE_STOP_PENDING:  Result := 'Stop Pending';
      SVC_STATE_RUNNING:       Result := 'Running';
      SVC_STATE_CONT_PENDING:  Result := 'Continue Pending';
      SVC_STATE_PAUSE_PENDING: Result := 'Pause Pending';
      SVC_STATE_PAUSED:        Result := 'Paused';
    else
      Result := 'Unknown (' + IntToStr(State) + ')';
    end;
  end;
  LogDebug('GetTermServiceStatus: "' + Result + '"');
end;

// True when the Remote Desktop service (TermService) is installed.
// TermWrap works by replacing the ServiceDll of TermService, so a missing service
// makes the whole Install TermWrap flow impossible.
function IsTermServiceInstalled: Boolean;
var
  State: Cardinal;
begin
  LogEntry('IsTermServiceInstalled');
  // Primary check: the service control manager (same query the Show RDP Info page
  // uses to report "Not installed"), answered in-process.
  State := 0;
  if WinQueryServiceState('TermService', State) then
  begin
    Result := True;
    LogDebug('IsTermServiceInstalled: TermService resolved by the service control manager');
  end
  else
  begin
    // Never treat a failed SCM query alone as "missing": the service key in the
    // registry is the authoritative "service is installed" marker.
    Result := RegKeyExists(HKLM, REG_TERMSERVICE);
    LogDebug('IsTermServiceInstalled: SCM query failed, registry key ' +
      REG_TERMSERVICE + ' exists=' + BoolToStr(Result));
  end;
  LogExit('IsTermServiceInstalled');
end;

// Stop TermService with retry logic (up to 5 attempts).
// Required before replacing TermWrap DLLs; disconnects active RDP sessions.
//
// Re-implements the pre-0.6.5 "disable + stop" behaviour (v0.6.3 / v0.6.4) on
// top of the SCM-native helpers instead of PowerShell: the service start type
// is set to Disabled BEFORE the stop attempts and stays Disabled for the rest
// of Setup, until StartTermServiceEx restores Automatic. A Disabled service
// cannot be restarted by anything - the SCM rejects StartService with
// ERROR_SERVICE_DISABLED (1058) - so TermService is guaranteed to stay down
// between this stop and the fresh start after the new ServiceDll is written.
// Field log 20261213-232658 shows the failure this prevents: TermService was
// already stopped when the stop ran, something restarted TermService during the
// ~25s account-creation phase that follows, and StartTermServiceEx then logged
// "already running" and skipped the start, so the freshly configured
// TermWrap.dll never loaded until a reboot. DeinitializeSetup restores
// Automatic if Setup ends before StartTermServiceEx runs.
procedure StopTermService;
var
  ResultCode: Integer;
  Attempt: Integer;
  ServiceRunning: Boolean;
  OpTick: Cardinal;
begin
  LogEntry('StopTermService');
  OpTick := GetTickCount;
  LogInfo('Stopping Remote Desktop Services...');
  StatusOverlay.Caption := 'Stopping Remote Desktop Services...';
  
  // Disable first, exactly like the old Set-Service -StartupType Disabled call
  // did: this is what keeps the service down while Setup rewrites the
  // ServiceDll and creates accounts. The start type is restored to Automatic by
  // StartTermServiceEx, or by DeinitializeSetup if Setup ends before that.
  if not TermServiceStartTypeDisabled then
  begin
    TermServiceStartTypeDisabled := SvcSetStartType('TermService', SERVICE_DISABLED);
    if TermServiceStartTypeDisabled then
      LogInfo('StopTermService: TermService start type set to Disabled (kept until StartTermServiceEx)')
    else
      LogWarn('StopTermService: could not set TermService start type to Disabled; continuing with a plain stop');
  end;
  
  // UmRdpService depends on TermService and the SCM refuses to stop a service
  // that still has running dependents (error 1051), so the dependent goes first.
  SvcStop('UmRdpService', PS_TIMEOUT_QUERY);

  ServiceRunning := True;
  Attempt := 0;
  while ServiceRunning and (Attempt < 5) do
  begin
    Inc(Attempt);
    LogDebug('StopTermService: Attempt ' + IntToStr(Attempt) + '/5');
    WizardForm.Update;
    
    // TermService is already Disabled at this point (see above), so a plain
    // stop request is enough: no restarter can bring it back while we work.
    SleepWithUI(SLEEP_MEDIUM);
    
    // Stop through the SCM: no process is spawned and no execution policy
    // bypass appears on the command line. sc.exe is a fallback only for the
    // dependent-services case where an unknown parent still holds the service.
    ResultCode := 0;
    if not SvcStop('TermService', PS_TIMEOUT_QUERY) then
    begin
      LogWarn('StopTermService: SCM stop did not confirm, retrying via sc.exe');
      ResultCode := RunHidden('sc.exe', 'stop TermService');
      LogDebug('StopTermService: sc.exe stop exit=' + IntToStr(ResultCode));
    end;
    
    // Wait longer for service to actually stop
    SleepWithUI(SLEEP_LONG + SLEEP_LONG);
    
    // Verify the state through the SCM instead of "Get-Service": this is the
    // same check IsTermServiceInstalled and the status page already use.
    ServiceRunning := not SvcWaitForState('TermService', SVC_STATE_STOPPED, SLEEP_LONG);
    LogDebug('Service running=' + BoolToStr(ServiceRunning) + ' after attempt ' + IntToStr(Attempt));

    // Only reachable when the Disabled write above failed and something kept
    // (re)starting the service - Razer Cortex's service booster, an antivirus
    // "self-heal" hook, or a leftover RDP Wrapper autoupdate task. Retry the
    // Disabled escalation (the SCM then rejects StartService with
    // ERROR_SERVICE_DISABLED) so the next stop attempt cannot be undone by a
    // restarter either.
    if ServiceRunning and (not TermServiceStartTypeDisabled) then
    begin
      LogWarn('StopTermService: TermService is running again and its start type is not Disabled - retrying the Disabled escalation');
      TermServiceStartTypeDisabled := SvcSetStartType('TermService', SERVICE_DISABLED);
      if not TermServiceStartTypeDisabled then
        LogWarn('StopTermService: could not set TermService start type to Disabled');
    end;
  end;
  
  if ServiceRunning then
  begin
    LogWarn('Service still running after 5 attempts, proceeding anyway');
    // Tell StartTermServiceEx that "already running" must not be trusted: the
    // in-memory image is the OLD ServiceDll, so a real stop/start cycle is
    // required before the freshly written configuration takes effect.
    TermServiceStopIncomplete := True;
    // A Disabled start type does not help while the service image is still
    // loaded, and leaving it behind would keep RDP off after a reboot, so the
    // configuration is put back before Setup continues.
    if TermServiceStartTypeDisabled then
    begin
      if SvcEnsureAutoStart('TermService') then
        TermServiceStartTypeDisabled := False
      else
        LogWarn('StopTermService: could not restore TermService start type');
    end;
  end
  else
  begin
    LogInfo('Service verified stopped');
    TermServiceStopIncomplete := False;
    // TermServiceStartTypeDisabled deliberately stays True: the service stays
    // Disabled (and cannot be restarted by anything) until StartTermServiceEx
    // puts the start type back to Automatic when it starts the service.
  end;
  
  LogInfo('StopTermService completed [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  LogExit('StopTermService');
end;

// Safety net for the Disabled start type StopTermService sets. Setup can end
// (user cancel, fatal error, wizard closed) after the service was stopped but
// before StartTermServiceEx re-asserted the Automatic start type; without this
// the machine would reboot with the Remote Desktop service disabled. Rewriting
// the startup type does not start the service.
procedure DeinitializeSetup;
begin
  if TermServiceStartTypeDisabled then
  begin
    LogInfo('DeinitializeSetup: restoring TermService start type to Automatic');
    if SvcEnsureAutoStart('TermService') then
      TermServiceStartTypeDisabled := False
    else
      LogWarn('DeinitializeSetup: could not restore TermService start type');
  end;
end;

// Start TermService and set it to Automatic startup, return exit code
function StartTermServiceEx: Integer;
var
  RC: Integer;
  OpTick: Cardinal;
  State: Cardinal;
  ServiceWasRunning: Boolean;
begin
  LogEntry('StartTermServiceEx');
  OpTick := GetTickCount;
  LogInfo('Starting Remote Desktop Services...');
  StatusOverlay.Caption := 'Restarting Remote Desktop Services...';
  
  LogDebug('Ensuring TermService startup type is Automatic');
  if SvcEnsureAutoStart('TermService') then
  begin
    // Undo the Disabled start type StopTermService keeps for the duration of
    // Setup before the service is started again.
    TermServiceStartTypeDisabled := False;
    RC := 0;
  end
  else
    RC := 1;

  // The registry ServiceDll was rewritten AFTER TermService was stopped, so a
  // TermService that is running now still carries the OLD image. Never trust
  // "already running": whenever the service is up - StopTermService gave up
  // with TermServiceStopIncomplete, or something restarted it while Setup ran
  // (field log 20261213-232658) - force a real stop/start cycle so the freshly
  // configured TermWrap ServiceDll is actually loaded.
  State := 0;
  ServiceWasRunning := WinQueryServiceState('TermService', State) and (State <> SVC_STATE_STOPPED);
  if ServiceWasRunning and ((State = SVC_STATE_STOP_PENDING) or (State = SVC_STATE_START_PENDING)) then
  begin
    // A pending state settles on its own - wait for STOPPED and re-query.
    SvcWaitForState('TermService', SVC_STATE_STOPPED, SLEEP_LONG);
    State := 0;
    ServiceWasRunning := WinQueryServiceState('TermService', State) and (State <> SVC_STATE_STOPPED);
  end;
  if ServiceWasRunning then
  begin
    LogWarn('StartTermServiceEx: TermService is running with a stale ServiceDll image - forcing a stop before starting');
    if not SvcStop('TermService', PS_TIMEOUT_QUERY) then
    begin
      LogWarn('StartTermServiceEx: forced pre-start stop did not confirm, retrying via sc.exe');
      RunHidden('sc.exe', 'stop TermService');
    end;
    // The stop is asynchronous; give the SCM time to settle before starting.
    SleepWithUI(SLEEP_LONG);
    if SvcWaitForState('TermService', SVC_STATE_STOPPED, SLEEP_LONG) then
      LogInfo('StartTermServiceEx: stale service image unloaded (forced stop succeeded)')
    else
      LogWarn('StartTermServiceEx: forced pre-start stop did not reach STOPPED; continuing');
  end;
  TermServiceStopIncomplete := False;
  
  SleepWithUI(SLEEP_MEDIUM);
  LogDebug('Executing SCM start for TermService');
  if SvcStart('TermService', PS_TIMEOUT_QUERY) then
    RC := 0
  else
    RC := 1;
  SleepWithUI(SLEEP_LONG);
  LogInfo('StartTermServiceEx completed [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  LogExit('StartTermServiceEx');
  Result := RC;
end;

// REMOVED: EnsureServiceStringConfig and EnsureServiceDWordConfig.
//
// They queried a service's registry value and then fixed it by shelling out to
// the service control CLI. That process shape (elevated installer -> cmd.exe ->
// service reconfiguration -> %TEMP% output redirection -> exit code written to
// a marker file) is what heuristic AV engines score as T1059 / T1543.003, so
// both helpers are gone.
//
// Service configuration is now done in-process through the SCM API helpers
// defined with the other SCM helpers above the middle of the file:
//   * start type          -> SvcEnsureAutoStart      (reads "Start", skips write)
//   * service account     -> SvcEnsureServiceAccount (reads "ObjectName", skips write)
// Neither path spawns a process, and neither touches %TEMP%.

// (The TermService account check that used to live here is now done by
// SvcEnsureServiceAccountRecorded in the install flow, which performs the same SCM
// write and records the account the service really had in {app}\system-changes.ini,
// so the uninstall puts that account back instead of assuming a stock one.)

// Wrapper that calls StartTermServiceEx and discards the exit code
procedure StartTermService;
begin
  LogEntry('StartTermService');
  StartTermServiceEx;
  LogExit('StartTermService');
end;

procedure EnsureUmRdpServiceAutomatic;
var
  OpTick: Cardinal;
begin
  LogEntry('EnsureUmRdpServiceAutomatic');
  OpTick := GetTickCount;
  // Start type 2 = Automatic. SvcEnsureAutoStart reads the service's own Start
  // value first and skips the ChangeServiceConfigW write when it is already
  // Automatic, so the common case reconfigures nothing.
  LogDebug('UmRdpService startup type check: expected Start=2 (Automatic)');
  if SvcEnsureAutoStart('UmRdpService') then
    LogInfo('UmRdpService startup type check: UmRdpService is Automatic')
  else
    LogWarn('UmRdpService startup type fix: could not set Start=2 (Automatic)');
  LogInfo('EnsureUmRdpServiceAutomatic completed [DURATION:' +
    IntToStr(GetTickCount - OpTick) + 'ms]');
  LogExit('EnsureUmRdpServiceAutomatic');
end;

function IsExcludedUser(const UserName: string): Boolean;
begin
  Result :=
    (CompareText(UserName, 'Administrator') = 0) or
    (CompareText(UserName, 'Guest') = 0) or
    (CompareText(UserName, 'DefaultAccount') = 0) or
    (CompareText(UserName, 'defaultuser0') = 0) or
    (CompareText(UserName, 'WDAGUtilityAccount') = 0);
end;

// Populates UsersList (login names) and DisplayList (email if online account,
// else same as login name). Filters to enabled true-local accounts only by
// comparing each account's SID domain portion against the local machine SID.
procedure GetLocalUsers(UsersList: TStringList; DisplayList: TStringList);
var
  PSPath: string;
  ResultCode: Integer;
  i: Integer;
  Line: string;
  Parts: TStringList;
  UserName: string;
  DisplayName: string;
  PSCommand: string;
  OpTick: Cardinal;
  ExePath: string;
  ToolOutput: string;
begin
  LogEntry('GetLocalUsers');
  OpTick := GetTickCount;
  PSPath := ExpandConstant(TEMP_LOCAL_USERS);
  ImportAndDeleteTempFile(PSPath, 'GetLocalUsers stale user list');

  // PRIMARY PATH - native enumeration via the helper's --list-users verb.
  // That verb calls NetUserEnum (netapi32) once over the local SAM - the same
  // API the Windows "User Accounts" control panel uses - and returns in tens of
  // milliseconds, so the shortcut and remove-user pages fill immediately
  // instead of sitting blank while a query provider loads.
  ExePath := ExpandConstant('{tmp}\' + HELPER_EXE);
  if FileExists(ExePath) then
  begin
    ToolOutput := RunCmdCaptureText('"' + ExePath + '" --list-users "' + PSPath + '"',
      'listusers', PS_TIMEOUT_NET, ResultCode);
    LogDebug('GetLocalUsers: ' + HELPER_EXE + ' --list-users exit=' + IntToStr(ResultCode) +
      ' | ' + Trim(ToolOutput) + ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
    if not FileExists(PSPath) then
      LogWarn('GetLocalUsers: --list-users produced no file (exit=' + IntToStr(ResultCode) +
        ') - falling back to the PowerShell query');
  end
  else
    LogWarn('GetLocalUsers: ' + HELPER_EXE + ' missing at ' + ExePath +
      ' - falling back to the PowerShell query');

  // FALLBACK PATH - PowerShell + CIM (Win32_UserAccount). Only runs when the
  // native helper is missing or failed, so a broken helper can never leave the
  // account pages empty.
  if not FileExists(PSPath) then
  begin
    // Use CIM (Win32_UserAccount) instead of Get-LocalUser for maximum reliability.
    // Get-LocalUser (from Microsoft.PowerShell.LocalAccounts) is unavailable on
    // some Windows 11 24H2 / Server 2025 builds where the LocalAccounts WMI provider
    // is not installed.  Win32_UserAccount via CIM is always present on modern Windows.
    PSCommand :=
      'try {' +
      ' $out=@();' +
      ' $sq=[char]39;' +
      ' $machineName = (Get-CimInstance Win32_ComputerSystem).Name;' +
      ' foreach($u in (Get-CimInstance -ClassName Win32_UserAccount -Filter ''LocalAccount=True AND Disabled=False'')) {' +
      '  if($u.Domain -ne $machineName) { continue }' + // ensure truly local, not built-in domain account
      '  $n=$u.Name;' +
      '  if($n[0] -eq $sq) { continue }' + // skip if name starts with single-quote
      '  $detail=$null;' +
      '  if($u.FullName -match ''@'') { $detail=$u.FullName }' +
      '  elseif($u.FullName -and $u.FullName.Trim() -ne '''') { $detail=$u.FullName.Trim() }' +
      '  if(-not $detail) { try {' +
      '   $s=$u.SID;' +
      '   $r=''HKLM:\SOFTWARE\Microsoft\IdentityStore\Cache\''+$s+''\IdentityCache\''+$s;' +
      '   $e=(Get-ItemProperty -Path $r -Name UserName -ErrorAction Stop).UserName;' +
      '   if($e -and $e.Trim() -ne '''') {$detail=$e.Trim()}' +
      '  } catch {} }' +
      '  if($detail -and $detail -ne $n) { $d=$n+'' (''+$detail+'')'' } else { $d=$n }' +
      '  $out+=($n+''|''+$d)' +
      ' }' +
      ' $out | Out-File -Encoding UTF8 ''' + PSPath + ''' -Force;' +
      ' exit 0' +
      '} catch { exit 1 }';
    // Read-only, bounded by the watchdog, and emitted only when the user opens
    // the account page - never on a plain install path.
    RunPSCommandTimed(PSCommand, 'GetLocalUsers', PS_TIMEOUT_SCRIPT, ResultCode);
    LogDebug('GetLocalUsers: PS exit=' + IntToStr(ResultCode) + ' (-1 = script exited before reporting) [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');

    if not FileExists(PSPath) then
    begin
      LogDebug('GetLocalUsers: no output file, no users found');
      LogExit('GetLocalUsers');
      exit;
    end;
  end;

  Parts := TStringList.Create;
  try
    Parts.LoadFromFile(PSPath);
    LogDebug('GetLocalUsers: raw lines=' + IntToStr(Parts.Count));
    for i := 0 to Parts.Count - 1 do
    begin
      Line := Trim(Parts[i]);
      if Line = '' then
        continue;
      if Pos('|', Line) > 0 then
      begin
        UserName := Copy(Line, 1, Pos('|', Line) - 1);
        DisplayName := Copy(Line, Pos('|', Line) + 1, MaxInt);
      end
      else
      begin
        UserName := Line;
        DisplayName := Line;
      end;
      UserName := Trim(UserName);
      DisplayName := Trim(DisplayName);
      if (UserName = '') or IsExcludedUser(UserName) then
      begin
        LogDebug('GetLocalUsers: skipped excluded/empty user: ' + UserName);
        continue;
      end;
      UsersList.Add(UserName);
      DisplayList.Add(DisplayName);
    end;
    LogDebug('GetLocalUsers: found ' + IntToStr(UsersList.Count) + ' users [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  finally
    Parts.Free;
    ImportAndDeleteTempFile(PSPath, 'GetLocalUsers user list capture');
  end;
  LogExit('GetLocalUsers');
end;

function GetDesktopRdpFiles: TStringList;
var
  FilesList: TStringList;
  FindRec: TFindRec;
  DesktopPattern: string;
  DesktopPath: string;
begin
  LogEntry('GetDesktopRdpFiles');
  FilesList := TStringList.Create;
  DesktopPath := GetInteractiveDesktop;
  DesktopPattern := DesktopPath + '\*.rdp';

  if FindFirst(DesktopPattern, FindRec) then
  begin
    try
      repeat
        if (FindRec.Attributes and 16) = 0 then
          FilesList.Add(DesktopPath + '\' + FindRec.Name);
      until not FindNext(FindRec);
    finally
      FindClose(FindRec);
    end;
  end;

  FilesList.Sort;
  Result := FilesList;
end;

function IsPathEndingWithRdpExe(const FilePath: string): Boolean;
var
  S: string;
begin
  S := LowerCase(Trim(StripWrappingQuotes(FilePath)));
  Result := (Length(S) >= Length('rdp.exe')) and
            (Copy(S, Length(S) - Length('rdp.exe') + 1, Length('rdp.exe')) = 'rdp.exe');
end;

function DesktopFolderHasRdpShortcut(const DesktopDir: string): Boolean;
var
  FindRec: TFindRec;
  LnkPattern: string;
  ShellObj: Variant;
  ShortcutObj: Variant;
  TargetPath: string;
begin
  Result := False;
  if not DirExists(DesktopDir) then
    exit;

  LnkPattern := AddBackslash(DesktopDir) + '*.lnk';
  if not FindFirst(LnkPattern, FindRec) then
    exit;

  ShellObj := Unassigned;
  try
    try
      ShellObj := CreateOleObject('WScript.Shell');
    except
      WriteInstallerLog('WARNING: Could not create WScript.Shell COM object for shortcut detection');
      exit;
    end;

    repeat
      if (FindRec.Attributes and 16) = 0 then
      begin
        TargetPath := '';
        try
          ShortcutObj := ShellObj.CreateShortcut(AddBackslash(DesktopDir) + FindRec.Name);
          TargetPath := ShortcutObj.TargetPath;
        except
          // Ignore malformed shortcut files and continue scanning.
          TargetPath := '';
        end;

        if IsPathEndingWithRdpExe(TargetPath) then
        begin
          Result := True;
          exit;
        end;
      end;
    until not FindNext(FindRec);
  finally
    FindClose(FindRec);
  end;
end;

function HasDesktopShortcutTargetingRdpExe: Boolean;
var
  UserDesktop: string;
  CommonDesktop: string;
begin
  UserDesktop := GetInteractiveDesktop;
  CommonDesktop := ExpandConstant('{commondesktop}');

  Result := DesktopFolderHasRdpShortcut(UserDesktop);
  if (not Result) and (CommonDesktop <> '') and (CompareText(UserDesktop, CommonDesktop) <> 0) then
    Result := DesktopFolderHasRdpShortcut(CommonDesktop);
end;

procedure OnShortcutCheckBoxClick(Sender: TObject);
begin
  LogEntry('OnShortcutCheckBoxClick');
  // No action needed on click - validation happens in NextButtonClick
  LogExit('OnShortcutCheckBoxClick');
end;

procedure BuildShortcutEditorControls;
var
  i: Integer;
begin
  LogEntry('BuildShortcutEditorControls');
  if EditShortcutControlsBuilt then
  begin
    LogExit('BuildShortcutEditorControls');
    exit;
  end;

  if ShortcutsPerPage = 0 then
    ShortcutsPerPage := 8;

  ShortcutHeaderLabel := TLabel.Create(EditShortcutPage);
  ShortcutHeaderLabel.Parent := EditShortcutPage.Surface;
  ShortcutHeaderLabel.Left := ScaleX(20);
  ShortcutHeaderLabel.Top := ScaleY(12);
  ShortcutHeaderLabel.Caption := 'Desktop .rdp shortcuts (check one or more to edit)';
  ShortcutHeaderLabel.Font.Style := [fsBold];

  ShortcutEmptyLabel := TLabel.Create(EditShortcutPage);
  ShortcutEmptyLabel.Parent := EditShortcutPage.Surface;
  ShortcutEmptyLabel.Left := ScaleX(20);
  ShortcutEmptyLabel.Top := ShortcutHeaderLabel.Top + ScaleY(28);
  ShortcutEmptyLabel.Caption := 'No .rdp files were found on your Desktop.';
  ShortcutEmptyLabel.Visible := False;

  SetLength(ShortcutCheckBoxes, DesktopRdpFiles.Count);
  for i := 0 to DesktopRdpFiles.Count - 1 do
  begin
    ShortcutCheckBoxes[i] := TCheckBox.Create(EditShortcutPage);
    ShortcutCheckBoxes[i].Parent := EditShortcutPage.Surface;
    ShortcutCheckBoxes[i].Left := ScaleX(20);
    ShortcutCheckBoxes[i].Width := EditShortcutPage.SurfaceWidth - ScaleX(40);
    ShortcutCheckBoxes[i].Caption := ExtractFileName(DesktopRdpFiles[i]);
    ShortcutCheckBoxes[i].Tag := i;
    ShortcutCheckBoxes[i].OnClick := @OnShortcutCheckBoxClick;
    ShortcutCheckBoxes[i].Visible := False;
  end;

  if DesktopRdpFiles.Count > ShortcutsPerPage then
  begin
    ShortcutPrevButton := TButton.Create(EditShortcutPage);
    ShortcutPrevButton.Parent := EditShortcutPage.Surface;
    ShortcutPrevButton.Left := ScaleX(20);
    ShortcutPrevButton.Width := ScaleX(80);
    ShortcutPrevButton.Caption := 'Previous';
    ShortcutPrevButton.OnClick := @OnPrevShortcutPageClick;

    ShortcutPageLabel := TLabel.Create(EditShortcutPage);
    ShortcutPageLabel.Parent := EditShortcutPage.Surface;
    ShortcutPageLabel.AutoSize := True;
    ShortcutPageLabel.Left := ScaleX(110);

    ShortcutNextButton := TButton.Create(EditShortcutPage);
    ShortcutNextButton.Parent := EditShortcutPage.Surface;
    ShortcutNextButton.Width := ScaleX(80);
    ShortcutNextButton.Caption := 'Next';
    ShortcutNextButton.OnClick := @OnNextShortcutPageClick;
  end
  else
  begin
    ShortcutPrevButton := nil;
    ShortcutNextButton := nil;
    ShortcutPageLabel := nil;
  end;

  CurrentShortcutPage := 0;
  UpdateShortcutPageDisplay;
  EditShortcutControlsBuilt := True;
end;

procedure BuildEditShortcutAdvancedControls;
begin
  LogEntry('BuildEditShortcutAdvancedControls');
  if EditShortcutAdvancedControlsBuilt then
  begin
    LogExit('BuildEditShortcutAdvancedControls');
    exit;
  end;

  // Instruction text explaining what to do
  EditShortcutAdvancedLabel := TLabel.Create(Page_EditShortcutAdvanced);
  EditShortcutAdvancedLabel.Parent := Page_EditShortcutAdvanced.Surface;
  EditShortcutAdvancedLabel.Left := ScaleX(20);
  EditShortcutAdvancedLabel.Top := ScaleY(12);
  EditShortcutAdvancedLabel.Width := Page_EditShortcutAdvanced.SurfaceWidth - ScaleX(40);
  EditShortcutAdvancedLabel.AutoSize := False;
  EditShortcutAdvancedLabel.Height := ScaleY(80);
  EditShortcutAdvancedLabel.WordWrap := True;
  EditShortcutAdvancedLabel.Caption :=
    'The shortcut was opened in the Remote Desktop Connection app. Make your changes there.' + #13#10#13#10 +
    'Important: Always click [Save] on the General tab. Then click Next here to finalize the shortcut settings.';

  // Screenshot image showing where to click Save
  EditShortcutAdvancedImage := TBitmapImage.Create(Page_EditShortcutAdvanced);
  EditShortcutAdvancedImage.Parent := Page_EditShortcutAdvanced.Surface;
  EditShortcutAdvancedImage.Left := ScaleX(20);
  EditShortcutAdvancedImage.Top := EditShortcutAdvancedLabel.Top + EditShortcutAdvancedLabel.Height + ScaleY(8);
  EditShortcutAdvancedImage.Width := ScaleX(200);
  EditShortcutAdvancedImage.Height := ScaleY(210);
  EditShortcutAdvancedImage.Stretch := True;
  EditShortcutAdvancedImage.Visible := False;

  EditShortcutAdvancedControlsBuilt := True;
end;

procedure BuildCreateShortcutAdvancedControls;
begin
  LogEntry('BuildCreateShortcutAdvancedControls');
  if CreateShortcutAdvancedControlsBuilt then
  begin
    LogExit('BuildCreateShortcutAdvancedControls');
    exit;
  end;

  // Instruction text explaining what to do
  CreateShortcutAdvancedLabel := TLabel.Create(Page_CreateShortcutAdvanced);
  CreateShortcutAdvancedLabel.Parent := Page_CreateShortcutAdvanced.Surface;
  CreateShortcutAdvancedLabel.Left := ScaleX(20);
  CreateShortcutAdvancedLabel.Top := ScaleY(12);
  CreateShortcutAdvancedLabel.Width := Page_CreateShortcutAdvanced.SurfaceWidth - ScaleX(40);
  CreateShortcutAdvancedLabel.AutoSize := False;
  CreateShortcutAdvancedLabel.Height := ScaleY(80);
  CreateShortcutAdvancedLabel.WordWrap := True;
  CreateShortcutAdvancedLabel.Caption :=
    'The shortcut was opened in the Remote Desktop Connection app. Make your changes there.' + #13#10#13#10 +
    'Important: Always click [Save] on the General tab. Then click Next here to finalize the shortcut settings.';

  // Screenshot image showing where to click Save
  CreateShortcutAdvancedImage := TBitmapImage.Create(Page_CreateShortcutAdvanced);
  CreateShortcutAdvancedImage.Parent := Page_CreateShortcutAdvanced.Surface;
  CreateShortcutAdvancedImage.Left := ScaleX(20);
  CreateShortcutAdvancedImage.Top := CreateShortcutAdvancedLabel.Top + CreateShortcutAdvancedLabel.Height + ScaleY(8);
  CreateShortcutAdvancedImage.Width := ScaleX(200);
  CreateShortcutAdvancedImage.Height := ScaleY(210);
  CreateShortcutAdvancedImage.Stretch := True;
  CreateShortcutAdvancedImage.Visible := False;

  CreateShortcutAdvancedControlsBuilt := True;
  LogExit('BuildCreateShortcutAdvancedControls');
end;

procedure UpdateShortcutPageDisplay;
var
  i, PageCount, StartIdx, EndIdx, VisIndex, BaseTop, RowHeight: Integer;
begin
  LogEntry('UpdateShortcutPageDisplay');
  BaseTop := ShortcutHeaderLabel.Top + ScaleY(26);
  RowHeight := ScaleY(24);

  if DesktopRdpFiles.Count = 0 then
  begin
    ShortcutEmptyLabel.Visible := True;
    if Assigned(ShortcutPrevButton) then ShortcutPrevButton.Visible := False;
    if Assigned(ShortcutNextButton) then ShortcutNextButton.Visible := False;
    if Assigned(ShortcutPageLabel) then ShortcutPageLabel.Visible := False;
    exit;
  end;

  ShortcutEmptyLabel.Visible := False;

  PageCount := (DesktopRdpFiles.Count + ShortcutsPerPage - 1) div ShortcutsPerPage;
  if CurrentShortcutPage < 0 then CurrentShortcutPage := 0;
  if CurrentShortcutPage >= PageCount then CurrentShortcutPage := PageCount - 1;

  StartIdx := CurrentShortcutPage * ShortcutsPerPage;
  EndIdx := StartIdx + ShortcutsPerPage - 1;
  if EndIdx > DesktopRdpFiles.Count - 1 then EndIdx := DesktopRdpFiles.Count - 1;

  VisIndex := 0;
  for i := 0 to DesktopRdpFiles.Count - 1 do
  begin
    ShortcutCheckBoxes[i].Visible := (i >= StartIdx) and (i <= EndIdx);
    if ShortcutCheckBoxes[i].Visible then
    begin
      ShortcutCheckBoxes[i].Top := BaseTop + VisIndex * RowHeight;
      Inc(VisIndex);
    end;
  end;

  if Assigned(ShortcutPrevButton) and Assigned(ShortcutNextButton) and Assigned(ShortcutPageLabel) then
  begin
    ShortcutPrevButton.Visible := True;
    ShortcutNextButton.Visible := True;
    ShortcutPageLabel.Visible := True;
    ShortcutPrevButton.Top := EditShortcutPage.SurfaceHeight - ScaleY(30);
    ShortcutNextButton.Top := ShortcutPrevButton.Top;
    ShortcutNextButton.Left := ShortcutPrevButton.Left + ShortcutPrevButton.Width + ScaleX(120);
    ShortcutPageLabel.Top := ShortcutPrevButton.Top + ScaleY(4);
    ShortcutPageLabel.Caption := 'Page ' + IntToStr(CurrentShortcutPage + 1) + ' of ' + IntToStr(PageCount);
    ShortcutPrevButton.Enabled := CurrentShortcutPage > 0;
    ShortcutNextButton.Enabled := CurrentShortcutPage < PageCount - 1;
  end;
end;

procedure OnPrevShortcutPageClick(Sender: TObject);
begin
  LogEntry('OnPrevShortcutPageClick');
  if CurrentShortcutPage > 0 then
    Dec(CurrentShortcutPage);
  UpdateShortcutPageDisplay;
  LogExit('OnPrevShortcutPageClick');
end;

procedure OnNextShortcutPageClick(Sender: TObject);
var
  PageCount: Integer;
begin
  LogEntry('OnNextShortcutPageClick');
  PageCount := (DesktopRdpFiles.Count + ShortcutsPerPage - 1) div ShortcutsPerPage;
  if CurrentShortcutPage < PageCount - 1 then
    Inc(CurrentShortcutPage);
  UpdateShortcutPageDisplay;
  LogExit('OnNextShortcutPageClick');
end;

// -------------------------------------------------------------------------
// Existing-users password status helpers
// -------------------------------------------------------------------------
// A validation message belongs to exactly one user row. Every writer must go
// through SetUserPasswordStatus so the label is (a) anchored to that row's own
// password edit box and (b) only drawn while that row's pagination page is the
// one on screen. Previously callers flipped Visible on directly, so the label
// kept whatever Top it had from the page it was last laid out on: an error for
// a user on page 2 was then painted over page 1 (or over a neighbouring user).
function IsUserRowOnCurrentPage(Index: Integer): Boolean;
var
  StartIdx, EndIdx: Integer;
begin
  if UsersPerPage <= 0 then
  begin
    Result := True;
    exit;
  end;
  StartIdx := CurrentUserPage * UsersPerPage;
  EndIdx := StartIdx + UsersPerPage - 1;
  Result := (Index >= StartIdx) and (Index <= EndIdx);
end;

procedure SetUserPasswordStatus(Index: Integer; const Caption: string);
begin
  if (Index < 0) or (Index > High(UserPasswordStatus)) then
    exit;
  if not Assigned(UserPasswordStatus[Index]) then
    exit;

  UserPasswordStatus[Index].Caption := Caption;

  if Caption = '' then
  begin
    UserPasswordStatus[Index].Visible := False;
    exit;
  end;

  // Only draw the message while its own row is on screen, and always anchor it
  // to that row's edit box so it can never appear against a neighbouring user.
  if IsUserRowOnCurrentPage(Index) and Assigned(UserPasswordEdits[Index]) then
  begin
    UserPasswordStatus[Index].Top := UserPasswordEdits[Index].Top;
    UserPasswordStatus[Index].Visible := True;
  end
  else
    UserPasswordStatus[Index].Visible := False;
end;

procedure SetUserControlsEnabled(Enabled: Boolean);
var
  i: Integer;
begin
  for i := 0 to High(UserCheckBoxes) do
  begin
    if Assigned(UserCheckBoxes[i]) then
      UserCheckBoxes[i].Enabled := Enabled;
    if Assigned(UserPasswordEdits[i]) then
    begin
      UserPasswordEdits[i].Enabled := Enabled and UserCheckBoxes[i].Checked;
      if not UserPasswordEdits[i].Enabled then
        UserPasswordEdits[i].Text := '';
    end;
    SetUserPasswordStatus(i, '');
  end;
end;

function FindUserIndexFromCheckBox(CB: TCheckBox): Integer;
var
  i: Integer;
begin
  Result := -1;
  for i := 0 to High(UserCheckBoxes) do
  begin
    if UserCheckBoxes[i] = CB then
    begin
      Result := i;
      exit;
    end;
  end;
end;

function FindUserIndexFromEdit(E: TEdit): Integer;
var
  i: Integer;
begin
  Result := -1;
  for i := 0 to High(UserPasswordEdits) do
  begin
    if UserPasswordEdits[i] = E then
    begin
      Result := i;
      exit;
    end;
  end;
end;


procedure OnPasswordEditChange(Sender: TObject);
var
  idx: Integer;
begin
  LogEntry('OnPasswordEditChange');
  idx := FindUserIndexFromEdit(TEdit(Sender));
  if idx >= 0 then
    // Clear the message (not just hide it) so paging away and back cannot
    // resurrect a stale 'Incorrect PW' for text the user has already fixed.
    SetUserPasswordStatus(idx, '');
  LogExit('OnPasswordEditChange');
end;

procedure OnUserCheckBoxClick(Sender: TObject);
var
  idx: Integer;
begin
  LogEntry('OnUserCheckBoxClick');
  idx := FindUserIndexFromCheckBox(TCheckBox(Sender));
  if idx >= 0 then
  begin
    UserPasswordEdits[idx].Enabled := UserCheckBoxes[idx].Checked;
    if not UserCheckBoxes[idx].Checked then
    begin
      UserPasswordEdits[idx].Text := '';
      SetUserPasswordStatus(idx, '');
    end;
  end;
  LogExit('OnUserCheckBoxClick');
end;

procedure SyncSetupOptionHintStates();
begin
  if Assigned(chkInstallTermWrapHint) and Assigned(chkInstallTermWrap) then
    chkInstallTermWrapHint.Enabled := chkInstallTermWrap.Enabled;
  if Assigned(rbUseExistingUsersHint) and Assigned(rbUseExistingUsers) then
    rbUseExistingUsersHint.Enabled := rbUseExistingUsers.Enabled;
end;

// Single source of truth for the Setup Options card geometry.
//
// The Setup card height depends on two optional sub-notes (the "Re-install
// TermWrap" note and the "Selected because your desktop already has RDP+
// shortcuts" note), so the shortcut-choice group is sized to the note only when
// that note is actually visible - otherwise it would leave a visible placeholder
// gap under the "Create new users" / "Use existing users" row.
procedure RelayoutInstallOptionsPage();
var
  LowerRowTop: Integer;
  LowerCardHeight: Integer;
begin
  if not (Assigned(cardSetup) and Assigned(CreateRdpShortcutsGroup)) then
    exit;

  if Assigned(rbUseExistingUsersHint) and rbUseExistingUsersHint.Visible then
    CreateRdpShortcutsGroup.Height := ScaleY(44)
  else
    CreateRdpShortcutsGroup.Height := ScaleY(24);

  // Height is measured relative to the card top so the header block above the
  // cards can move without affecting it. 5px of bottom padding inside the card.
  cardSetup.Height := (CreateRdpShortcutsGroup.Top - cardSetup.Top) +
    CreateRdpShortcutsGroup.Height + ScaleY(5);

  // Halved bottom padding relative to the last lower-row radio
  LowerCardHeight := ScaleY(103);

  // Place the lower row under the Setup card, clamped to the dark page surface.
  // 40px is reserved at the bottom for the footer credit line.
  LowerRowTop := cardSetup.Top + cardSetup.Height + ScaleY(8);
  if LowerRowTop + LowerCardHeight > Page_InstallOptions.SurfaceHeight - ScaleY(40) then
    LowerRowTop := Page_InstallOptions.SurfaceHeight - ScaleY(40) - LowerCardHeight;
  if LowerRowTop < cardSetup.Top + cardSetup.Height then
    LowerRowTop := cardSetup.Top + cardSetup.Height + ScaleY(2);

  if Assigned(cardManage) then
  begin
    cardManage.Height := LowerCardHeight;
    cardManage.Top := LowerRowTop;
  end;
  if Assigned(cardCleanup) then
  begin
    cardCleanup.Height := LowerCardHeight;
    cardCleanup.Top := LowerRowTop;
  end;

  if Assigned(lblManageHeader) then lblManageHeader.Top := LowerRowTop + ScaleY(6);
  if Assigned(lblCleanupHeader) then lblCleanupHeader.Top := LowerRowTop + ScaleY(6);

  if Assigned(rbEditShortcutSettings) then rbEditShortcutSettings.Top := LowerRowTop + ScaleY(26);
  if Assigned(rbEditSystemwideSettings) then rbEditSystemwideSettings.Top := LowerRowTop + ScaleY(43);
  if Assigned(rbShowRDPInfo) then rbShowRDPInfo.Top := LowerRowTop + ScaleY(60);
  if Assigned(rbQuickFixes) then rbQuickFixes.Top := LowerRowTop + ScaleY(77);
  if Assigned(rbRemoveUsers) then rbRemoveUsers.Top := LowerRowTop + ScaleY(26);
  if Assigned(rbUninstall) then rbUninstall.Top := LowerRowTop + ScaleY(43);

  LogDebug('RelayoutInstallOptionsPage: setupHeight=' + IntToStr(cardSetup.Height) +
    ' shortcutGroupHeight=' + IntToStr(CreateRdpShortcutsGroup.Height) +
    ' rowTop=' + IntToStr(LowerRowTop) +
    ' surfaceHeight=' + IntToStr(Page_InstallOptions.SurfaceHeight));
end;

procedure OnCreateRdpShortcutsClick(Sender: TObject);
begin
  LogEntry('OnCreateRdpShortcutsClick');
  if Assigned(rbCreateUsers) then
    rbCreateUsers.Enabled := chkCreateRdpShortcuts.Checked;
  if Assigned(rbUseExistingUsers) then
    rbUseExistingUsers.Enabled := chkCreateRdpShortcuts.Checked;
  // Update derived flags so page skipping and next-button validation are accurate
  DoCreateRdpShortcuts := chkCreateRdpShortcuts.Checked;
  if DoCreateRdpShortcuts then
  begin
    if Assigned(rbCreateUsers) and rbCreateUsers.Checked then
      CreateUserMode := createUserModeNew
    else
      CreateUserMode := createUserModeExisting;
  end;
  SyncSetupOptionHintStates();
  LogDebug('OnCreateRdpShortcutsClick: DoCreateRdpShortcuts=' + BoolToStr(DoCreateRdpShortcuts) + ' CreateUserMode=' + IntToStr(CreateUserMode));
  LogExit('OnCreateRdpShortcutsClick');
end;

  procedure OnInstallModeChange(Sender: TObject);
begin
  // Always show controls, but only enable them for Install mode
  if Assigned(chkInstallTermWrap) then chkInstallTermWrap.Enabled := Assigned(rbInstall) and rbInstall.Checked;
  if Assigned(chkCreateRdpShortcuts) then chkCreateRdpShortcuts.Enabled := Assigned(rbInstall) and rbInstall.Checked;
  if Assigned(CreateRdpShortcutsGroup) then CreateRdpShortcutsGroup.Enabled := Assigned(rbInstall) and rbInstall.Checked;
  if Assigned(rbCreateUsers) then rbCreateUsers.Enabled := Assigned(rbInstall) and rbInstall.Checked and chkCreateRdpShortcuts.Checked;
  if Assigned(rbUseExistingUsers) then rbUseExistingUsers.Enabled := Assigned(rbInstall) and rbInstall.Checked and chkCreateRdpShortcuts.Checked;
  SyncSetupOptionHintStates();
end;

procedure OnUseAllMonitorsClick(Sender: TObject);
begin
  LogEntry('OnUseAllMonitorsClick');
  LogDebug('OnUseAllMonitorsClick: checked=' + BoolToStr(Assigned(chkUseAllMonitors) and chkUseAllMonitors.Checked));
  if Assigned(chkFullScreen) then
  begin
    if chkUseAllMonitors.Checked then
    begin
      chkFullScreen.Checked := True;
      chkFullScreen.Enabled := False;
      OnFullScreenClick(nil);
    end
    else
      chkFullScreen.Enabled := True;
  end;
  LogExit('OnUseAllMonitorsClick');
end;

procedure OnFullScreenClick(Sender: TObject);
begin
  LogEntry('OnFullScreenClick');
  LogDebug('OnFullScreenClick: checked=' + BoolToStr(Assigned(chkFullScreen) and chkFullScreen.Checked));
  if Assigned(cboResolution) then
    cboResolution.Enabled := not chkFullScreen.Checked;
  // When full screen is forced, hide the custom size inputs; otherwise restore them
  if chkFullScreen.Checked then
  begin
    if Assigned(lblCustomWidth)  then lblCustomWidth.Visible  := False;
    if Assigned(edtCustomWidth)  then edtCustomWidth.Visible  := False;
    if Assigned(lblCustomHeight) then lblCustomHeight.Visible := False;
    if Assigned(edtCustomHeight) then edtCustomHeight.Visible := False;
  end
  else
    OnResolutionChange(nil);
  LogExit('OnFullScreenClick');
end;

procedure OnResolutionChange(Sender: TObject);
var
  IsCustom: Boolean;
begin
  LogEntry('OnResolutionChange');
  if not Assigned(cboResolution) then
  begin
    LogDebug('OnResolutionChange: cboResolution not assigned, skipping');
    LogExit('OnResolutionChange');
    exit;
  end;
  IsCustom := (cboResolution.ItemIndex >= 0) and
              (cboResolution.Items[cboResolution.ItemIndex] = 'Custom');
  LogDebug('OnResolutionChange: IsCustom=' + BoolToStr(IsCustom));
  if Assigned(lblCustomWidth)  then lblCustomWidth.Visible  := IsCustom;
  if Assigned(edtCustomWidth)  then edtCustomWidth.Visible  := IsCustom;
  if Assigned(lblCustomHeight) then lblCustomHeight.Visible := IsCustom;
  if Assigned(edtCustomHeight) then edtCustomHeight.Visible := IsCustom;
  LogExit('OnResolutionChange');
end;

procedure OnPerformanceHeaderClick(Sender: TObject);
begin
  ShowPerformanceSettings := not ShowPerformanceSettings;
  // Update the header label caption with arrow indicator
  if ShowPerformanceSettings then
    lblPerformanceHeader.Caption := '▼ Quality vs Performance (unchecked = better perf)'
  else
    lblPerformanceHeader.Caption := '▶ Quality vs Performance (click to expand)';
  // Toggle visibility of the performance panel (contains all 6 checkboxes)
  if Assigned(PerformancePanel) then
    PerformancePanel.Visible := ShowPerformanceSettings
  else
  begin
    // Fallback: toggle individual checkboxes (should not be needed, but safe)
    if Assigned(chkExpWallpaper) then chkExpWallpaper.Visible := ShowPerformanceSettings;
    if Assigned(chkExpFontSmooth) then chkExpFontSmooth.Visible := ShowPerformanceSettings;
    if Assigned(chkExpComposition) then chkExpComposition.Visible := ShowPerformanceSettings;
    if Assigned(chkExpDragContents) then chkExpDragContents.Visible := ShowPerformanceSettings;
    if Assigned(chkExpMenuAnim) then chkExpMenuAnim.Visible := ShowPerformanceSettings;
    if Assigned(chkExpVisualStyles) then chkExpVisualStyles.Visible := ShowPerformanceSettings;
  end;
end;

procedure OnBasicHeaderClick(Sender: TObject);
begin
  ShowBasicSettings := not ShowBasicSettings;
  // Update the header label caption with arrow indicator
  if ShowBasicSettings then
    lblBasicHeader.Caption := '▼ Basic Shortcut Settings'
  else
    lblBasicHeader.Caption := '▶ Basic Shortcut Settings (click to expand)';
  // Toggle visibility of the basic settings panel
  if Assigned(BasicPanel) then
    BasicPanel.Visible := ShowBasicSettings
  else
  begin
    // Fallback: toggle individual controls (should not be needed, but safe)
    if Assigned(chkCopyPaste) then chkCopyPaste.Visible := ShowBasicSettings;
    if Assigned(chkSound) then chkSound.Visible := ShowBasicSettings;
    if Assigned(lblKeyboardHook) then lblKeyboardHook.Visible := ShowBasicSettings;
    if Assigned(cboKeyboardHook) then cboKeyboardHook.Visible := ShowBasicSettings;
  end;
end;

function IsTermWrapInstalled(): Boolean;
var
  TermWrapPath, ZydisPath: string;
  TermWrapExists, ZydisExists: Boolean;
  ServiceDllPath: string;
  RegistryPointsToTermWrap: Boolean;
begin
  // Define the expected paths for TermWrap.dll and Zydis.dll
  // Files are installed to {commonpf64}\RDPWrapKit\ (matching DefaultDirName)
  TermWrapPath := ExpandConstant('{commonpf64}\RDPWrapKit\TermWrap.dll');
  ZydisPath := ExpandConstant('{commonpf64}\RDPWrapKit\Zydis.dll');

  // Check if the files exist
  TermWrapExists := FileExists(TermWrapPath);
  ZydisExists := FileExists(ZydisPath);

  // Check if registry ServiceDll points to TermWrap.dll
  RegistryPointsToTermWrap := False;
  if RegQueryStringValue(HKLM, REG_TERMSERVICE_PARAMS, 'ServiceDll', ServiceDllPath) then
  begin
    // Check if the ServiceDll path contains TermWrap.dll (case-insensitive)
    RegistryPointsToTermWrap := (Pos('termwrap.dll', Lowercase(ServiceDllPath)) > 0);
  end;

  // Log the results
  WriteInstallerLog('IsTermWrapInstalled: File check - TermWrap.dll exists: ' + BoolToStr(TermWrapExists) + ' at ' + TermWrapPath);
  WriteInstallerLog('IsTermWrapInstalled: File check - Zydis.dll exists: ' + BoolToStr(ZydisExists) + ' at ' + ZydisPath);
  WriteInstallerLog('IsTermWrapInstalled: Registry check - ServiceDll points to TermWrap: ' + BoolToStr(RegistryPointsToTermWrap));
  if ServiceDllPath <> '' then
    WriteInstallerLog('IsTermWrapInstalled: Registry check - Current ServiceDll = ' + ServiceDllPath);

  // Return true only if both files exist AND registry points to TermWrap
  Result := TermWrapExists and ZydisExists and RegistryPointsToTermWrap;
end;


// Returns the version string of the installed TermWrap.dll (e.g. "0.0.6.0").
// Reads the version resource directly with the Inno API, so the two calls on the
// wizard startup path cost microseconds instead of a ~1s child-process spawn each.
// Inno Setup 7 signature: GetVersionNumbersString(FileName, var VersionString).
// Returns empty string if TermWrap is not installed or the file cannot be read.
function GetInstalledTermWrapVersion(): string;
var
  ServiceDllPath: string;
  VersionStr: string;
begin
  Result := '';
  if RegQueryStringValue(HKLM, REG_TERMSERVICE_PARAMS, 'ServiceDll', ServiceDllPath) then
  begin
    if (Pos('termwrap.dll', Lowercase(ServiceDllPath)) > 0) and FileExists(ServiceDllPath) then
    begin
      VersionStr := '';
      if GetVersionNumbersString(ServiceDllPath, VersionStr) then
        Result := VersionStr;
    end;
  end;
end;


// Returns the file size (in bytes) of the installed TermWrap.dll as a string.
// Uses Win32 CreateFileW/GetFileSize directly on the wizard startup path.
// Returns empty string if TermWrap is not installed or the file cannot be read.
function GetInstalledTermWrapSize(): string;
var
  ServiceDllPath: string;
  Sz: Int64;
begin
  Result := '';
  if RegQueryStringValue(HKLM, REG_TERMSERVICE_PARAMS, 'ServiceDll', ServiceDllPath) then
  begin
    if (Pos('termwrap.dll', Lowercase(ServiceDllPath)) > 0) and FileExists(ServiceDllPath) then
    begin
      Sz := WinGetFileSize(ServiceDllPath);
      if Sz >= 0 then
        Result := Int64ToStr(Sz);
    end;
  end;
end;

// "<version> (<bytes> bytes)" for a DLL, read in-process, so the System Status
// panel costs microseconds on every page change.
function FileVersionWithSize(const FilePath: string): string;
var
  Ver: string;
  Sz: Int64;
begin
  Result := '';
  Ver := '';
  if not GetVersionNumbersString(FilePath, Ver) then
    Ver := '';
  Sz := WinGetFileSize(FilePath);
  if (Ver = '') and (Sz < 0) then
    exit;
  if Ver <> '' then
    Result := Ver
  else
    Result := 'unknown version';
  if Sz >= 0 then
    Result := Result + ' (' + Int64ToStr(Sz) + ' bytes)';
end;


// Reveals the install log in Windows Explorer with the file selected.
// The log itself stays in its stable location (%ProgramData%\RDPWrapKit\Logs);
// nothing is copied to the Desktop any more. Shared by the footer's
// "Show Install Log" link and the user-creation failure dialog below.
procedure RevealInstallLog;
var
  LogPath: string;
  ResultCode: Integer;
begin
  LogEntry('RevealInstallLog');
  LogPath := InstallLogPath;
  if LogPath = '' then
    LogPath := ExpandConstant(INSTALL_LOG_PATH);
  WriteInstallerLog('User requested the install log (reveal: ' + LogPath + ')');

  if not FileExists(LogPath) then
  begin
    MsgBox('The install log could not be found at:' + #13#10#13#10 + LogPath,
      mbError, MB_OK);
    LogExit('RevealInstallLog');
    exit;
  end;

  // "/select,<file>" opens the containing folder and highlights the file.
  if not ShellExec('open', 'explorer.exe', '/select,"' + LogPath + '"', '',
    SW_SHOWNORMAL, ewNoWait, ResultCode) then
  begin
    LogWarn('RevealInstallLog: ShellExec explorer /select failed');
    // Fallback: at least show the folder that holds the log.
    if not ShellExec('open', 'explorer.exe', '"' + ExtractFileDir(LogPath) + '"', '',
      SW_SHOWNORMAL, ewNoWait, ResultCode) then
      MsgBox('Failed to open Windows Explorer at:' + #13#10#13#10 + LogPath,
        mbError, MB_OK);
  end;
  LogExit('RevealInstallLog');
end;

// Footer link handler (thin wrapper so the shared reveal logic stays reusable).
procedure OnViewLogLinkClick(Sender: TObject);
begin
  RevealInstallLog;
end;

// Modal error dialog shown when one or more user accounts could not be set up.
// A custom form is used instead of MsgBox because the closing sentence must
// contain two clickable links: "Install Log" reveals the log in Explorer
// (identical to the footer's Show Install Log link) and "Bug report" opens the
// GitHub issues page so the log can be attached to a new report.
procedure ShowUserCreateFailureDialog(const FailNames: string);
var
  DlgForm: TSetupForm;
  DlgHead: TLabel;
  DlgBody: TLabel;
  DlgTailLead, DlgTailMid, DlgTailEnd: TLabel;
  DlgLogLink, DlgBugLink: TLabel;
  DlgOkButton: TButton;
  DlgClientW: Integer;
  DlgY: Integer;
begin
  LogEntry('ShowUserCreateFailureDialog');

  // CreateCustomForm (not TForm.Create) so the dialog inherits the wizard's
  // dialog font and behaves like a native Setup modal window. The two booleans
  // disable vertical auto-sizing and keep the dialog non-resizable.
  DlgClientW := ScaleX(440);
  DlgForm := CreateCustomForm(DlgClientW, ScaleY(320), False, True);
  try
    DlgForm.Caption := 'RDPWrapKit Setup';

    // Heading
    DlgHead := TLabel.Create(DlgForm);
    DlgHead.Parent := DlgForm;
    DlgHead.Left := ScaleX(16);
    DlgHead.Top := ScaleY(16);
    DlgHead.Caption := 'Some user accounts could not be set up correctly.';
    DlgHead.AutoSize := True;
    DlgHead.Font.Style := [fsBold];
    DlgY := DlgHead.Top + DlgHead.Height + ScaleY(10);

    // Body: the failed accounts plus the cleanup notice. The width is fixed and
    // AutoSize is enabled afterwards so only the height grows to fit the wrapped
    // text (the same technique the Finish page summary label uses).
    DlgBody := TLabel.Create(DlgForm);
    DlgBody.Parent := DlgForm;
    DlgBody.Left := ScaleX(16);
    DlgBody.Top := DlgY;
    DlgBody.AutoSize := False;
    DlgBody.Width := DlgClientW - ScaleX(32);
    DlgBody.WordWrap := True;
    DlgBody.Caption := FailNames + #13#10 +
      'No RDP shortcut was created for these accounts, and anything that could ' +
      'not be cleaned up was disabled so it cannot be used to sign in.' + #13#10#13#10 +
      'An account-operation trace was saved to ' + AccountStageTracePath;
    DlgBody.AutoSize := True;
    DlgBody.Update;
    DlgY := DlgBody.Top + DlgBody.Height + ScaleY(14);

    // Closing sentence, assembled from separate labels so "Install Log" and
    // "Bug report" are real clickable links (same trick as the credits row on
    // the Setup Options page).
    DlgTailLead := TLabel.Create(DlgForm);
    DlgTailLead.Parent := DlgForm;
    DlgTailLead.Left := ScaleX(16);
    DlgTailLead.Top := DlgY;
    DlgTailLead.Caption := 'Please attach the ';
    DlgTailLead.AutoSize := True;

    DlgLogLink := TLabel.Create(DlgForm);
    DlgLogLink.Parent := DlgForm;
    DlgLogLink.Left := DlgTailLead.Left + DlgTailLead.Width;
    DlgLogLink.Top := DlgY;
    DlgLogLink.Caption := 'Install Log';
    DlgLogLink.AutoSize := True;
    DlgLogLink.Font.Color := clBlue;
    DlgLogLink.Font.Style := [fsUnderline];
    DlgLogLink.Cursor := crHand;
    DlgLogLink.OnClick := @OnViewLogLinkClick;

    DlgTailMid := TLabel.Create(DlgForm);
    DlgTailMid.Parent := DlgForm;
    DlgTailMid.Left := DlgLogLink.Left + DlgLogLink.Width;
    DlgTailMid.Top := DlgY;
    DlgTailMid.Caption := ' and submit a ';
    DlgTailMid.AutoSize := True;

    DlgBugLink := TLabel.Create(DlgForm);
    DlgBugLink.Parent := DlgForm;
    DlgBugLink.Left := DlgTailMid.Left + DlgTailMid.Width;
    DlgBugLink.Top := DlgY;
    DlgBugLink.Caption := 'Bug report';
    DlgBugLink.AutoSize := True;
    DlgBugLink.Font.Color := clBlue;
    DlgBugLink.Font.Style := [fsUnderline];
    DlgBugLink.Cursor := crHand;
    DlgBugLink.OnClick := @OpenBugReportPage;

    DlgTailEnd := TLabel.Create(DlgForm);
    DlgTailEnd.Parent := DlgForm;
    DlgTailEnd.Left := DlgBugLink.Left + DlgBugLink.Width;
    DlgTailEnd.Top := DlgY;
    DlgTailEnd.Caption := '.';
    DlgTailEnd.AutoSize := True;

    // OK button bottom-right; Enter (Default) and Escape (Cancel) both close it.
    DlgOkButton := TButton.Create(DlgForm);
    DlgOkButton.Parent := DlgForm;
    DlgOkButton.Caption := 'OK';
    DlgOkButton.Width := ScaleX(88);
    DlgOkButton.Height := ScaleY(26);
    DlgOkButton.Left := DlgClientW - ScaleX(16) - DlgOkButton.Width;
    DlgOkButton.Top := DlgY + ScaleY(24);
    DlgOkButton.ModalResult := mrOk;
    DlgOkButton.Default := True;
    DlgOkButton.Cancel := True;

    DlgForm.ClientHeight := DlgOkButton.Top + DlgOkButton.Height + ScaleY(14);
    DlgForm.ShowModal;
  finally
    DlgForm.Free;
  end;
  LogExit('ShowUserCreateFailureDialog');
end;

procedure OnPasswordResetLinkClick(Sender: TObject);
var
  ResultCode: Integer;
begin
  LogEntry('OnPasswordResetLinkClick');
  Exec('control.exe', 'userpasswords2', '', SW_SHOW, ewNoWait, ResultCode);
  LogDebug('OnPasswordResetLinkClick: launched, exit=' + IntToStr(ResultCode));
  LogExit('OnPasswordResetLinkClick');
end;

// -------------------------------------------------------------------------
// Transient "please wait" text for pages that block while accounts load
// -------------------------------------------------------------------------
// GetLocalUsers spawns a helper process and waits for it, so the wizard thread
// is stuck inside CurPageChanged and the page body stays empty until the list
// arrives (the controls that fill it are only created afterwards). Creating
// this label and forcing a repaint BEFORE the blocking call is the only way to
// tell the user something is happening: Inno does not paint a page the script
// is blocking on.
procedure HidePageWaitLabel;
begin
  if Assigned(PageWaitLabel) then
  begin
    PageWaitLabel.Hide;
    PageWaitLabel.Free;
    PageWaitLabel := nil;
  end;
  if Assigned(WizardForm) then
    WizardForm.Update;
end;

procedure ShowPageWaitLabel(Page: TWizardPage; const Caption: string);
var
  Lbl: TLabel;
begin
  HidePageWaitLabel;
  if not Assigned(Page) then
    exit;

  Lbl := TLabel.Create(Page);
  Lbl.Parent := Page.Surface;
  Lbl.AutoSize := False;
  Lbl.Left := ScaleX(10);
  Lbl.Top := (Page.SurfaceHeight div 2) - ScaleY(24);
  Lbl.Width := Page.SurfaceWidth - ScaleX(20);
  Lbl.Height := ScaleY(56);
  Lbl.Alignment := taCenter;
  Lbl.Caption := Caption;
  Lbl.Transparent := True;
  // Force white text. The dark background behind this label comes from
  // WizardBackColor/WizardBackImageFile in the [Setup] section, NOT from
  // Page.Surface.Color - that stays the theme's light default, so IsDarkColor()
  // on it answers the wrong question and produced black-on-dark text. seFont
  // must be removed for the colour to survive a repaint (see CONTEXT.md).
  Lbl.ParentFont := False;
  Lbl.StyleElements := Lbl.StyleElements - [seFont];
  Lbl.Font := WizardForm.Font;
  Lbl.Font.Style := [fsBold];
  Lbl.Font.Color := clWhite;
  Lbl.Show;
  PageWaitLabel := Lbl;

  // Force the paint now - the caller blocks this thread immediately after.
  if Assigned(WizardForm) then
    WizardForm.Update;
end;

procedure BuildCreateShortcutsControls;
var
  i: Integer;
  TopPos: Integer;
  BottomPos: Integer;
begin
  LogEntry('BuildCreateShortcutsControls');
  // Avoid building controls multiple times (prevents duplicate buttons/labels)
  if CreateShortcutsControlsBuilt then
  begin
    LogDebug('BuildCreateShortcutsControls: already built, skipping');
    LogExit('BuildCreateShortcutsControls');
    exit;
  end;
  LogDebug('BuildCreateShortcutsControls: building for ' + IntToStr(LocalUsersList.Count) + ' users');
  TopPos := ScaleY(10);

  // Default users-per-page
  if UsersPerPage = 0 then
    UsersPerPage := 7;

  // Create "Users found" header
  Tool1UsersHeaderLabel := TLabel.Create(Page_CreateShortcutsForExistingUsers);
  Tool1UsersHeaderLabel.Parent := Page_CreateShortcutsForExistingUsers.Surface;
  Tool1UsersHeaderLabel.Left := ScaleX(20);
  Tool1UsersHeaderLabel.Top := TopPos;
  Tool1UsersHeaderLabel.Caption := 'Users found';
  Tool1UsersHeaderLabel.Font.Style := [fsBold];

  // Create "Password" header
  Tool1PasswordHeaderLabel := TLabel.Create(Page_CreateShortcutsForExistingUsers);
  Tool1PasswordHeaderLabel.Parent := Page_CreateShortcutsForExistingUsers.Surface;
  Tool1PasswordHeaderLabel.Left := ScaleX(220);
  Tool1PasswordHeaderLabel.Top := TopPos;
  Tool1PasswordHeaderLabel.Caption := 'Password';
  Tool1PasswordHeaderLabel.Font.Style := [fsBold];

  TopPos := TopPos + ScaleY(25);

  // Create controls for all users but only show a page at a time
  for i := 0 to LocalUsersList.Count - 1 do
  begin
    // Checkbox
    UserCheckBoxes[i] := TCheckBox.Create(Page_CreateShortcutsForExistingUsers);
    UserCheckBoxes[i].Parent := Page_CreateShortcutsForExistingUsers.Surface;
    UserCheckBoxes[i].Left := ScaleX(20);
    UserCheckBoxes[i].Width := ScaleX(180);
    UserCheckBoxes[i].Caption := LocalUserDisplayList[i];
    UserCheckBoxes[i].OnClick := @OnUserCheckBoxClick;
    UserCheckBoxes[i].Tag := i;

    // Password edit
    UserPasswordEdits[i] := TEdit.Create(Page_CreateShortcutsForExistingUsers);
    UserPasswordEdits[i].Parent := Page_CreateShortcutsForExistingUsers.Surface;
    UserPasswordEdits[i].Left := ScaleX(220);
    UserPasswordEdits[i].Width := ScaleX(200);
    UserPasswordEdits[i].PasswordChar := '*';
    UserPasswordEdits[i].Enabled := False;
    UserPasswordEdits[i].OnChange := @OnPasswordEditChange;
    UserPasswordEdits[i].Tag := i;

    // Status label
    UserPasswordStatus[i] := TLabel.Create(Page_CreateShortcutsForExistingUsers);
    UserPasswordStatus[i].Parent := Page_CreateShortcutsForExistingUsers.Surface;
    UserPasswordStatus[i].Left := ScaleX(430);
    UserPasswordStatus[i].Font.Color := clRed;
    UserPasswordStatus[i].Caption := '';
    UserPasswordStatus[i].Visible := False;
  end;

  // Pagination controls (only if more users than fit on a single page)
  if LocalUsersList.Count > UsersPerPage then
  begin
    // Prev button
    Tool1PrevButton := TButton.Create(Page_CreateShortcutsForExistingUsers);
    Tool1PrevButton.Parent := Page_CreateShortcutsForExistingUsers.Surface;
    Tool1PrevButton.Left := ScaleX(20);
    Tool1PrevButton.Width := ScaleX(80);
    Tool1PrevButton.Caption := 'Previous';
    Tool1PrevButton.OnClick := @OnPrevUsersPageClick;

    // Page label
    Tool1PageLabel := TLabel.Create(Page_CreateShortcutsForExistingUsers);
    Tool1PageLabel.Parent := Page_CreateShortcutsForExistingUsers.Surface;
    Tool1PageLabel.AutoSize := True;
    Tool1PageLabel.Left := ScaleX(110);

    // Next button
    Tool1NextButton := TButton.Create(Page_CreateShortcutsForExistingUsers);
    Tool1NextButton.Parent := Page_CreateShortcutsForExistingUsers.Surface;
    Tool1NextButton.Width := ScaleX(80);
    Tool1NextButton.Caption := 'Next';
    Tool1NextButton.OnClick := @OnNextUsersPageClick;
  end
  else
  begin
    Tool1PrevButton := nil;
    Tool1NextButton := nil;
    Tool1PageLabel := nil;
  end;

  // Calculate bottom position for the password reset link
  BottomPos := Page_CreateShortcutsForExistingUsers.SurfaceHeight - ScaleY(70);

  // Create password reset link
  Tool1PasswordResetLink := TLabel.Create(Page_CreateShortcutsForExistingUsers);
  Tool1PasswordResetLink.Parent := Page_CreateShortcutsForExistingUsers.Surface;
  Tool1PasswordResetLink.Left := ScaleX(20);
  Tool1PasswordResetLink.Top := BottomPos;
  Tool1PasswordResetLink.Caption := 'Can''t remember a password? Click here to Reset it';
  // Choose a link color appropriate for current page theme
  if IsDarkColor(Page_CreateShortcutsForExistingUsers.Surface.Color) then
    Tool1PasswordResetLink.Font.Color := RGBToColor(135,206,250)
  else
    Tool1PasswordResetLink.Font.Color := clBlue;
  Tool1PasswordResetLink.Font.Style := [fsUnderline];
  Tool1PasswordResetLink.Cursor := crHandPoint;
  Tool1PasswordResetLink.OnClick := @OnPasswordResetLinkClick;

  // Start at first page and arrange visible controls
  CurrentUserPage := 0;
  UpdateUsersPageDisplay;

  SetUserControlsEnabled(True);

  // Mark controls as built to avoid duplicates on re-entry
  CreateShortcutsControlsBuilt := True;
end;

// -------------------------------------------------------------------------
// Remove Users page controls
// -------------------------------------------------------------------------

procedure BuildRemoveUsersControls;
var
  i: Integer;
  UserCount: Integer;
  TopPos: Integer;
  RowHeight: Integer;
  Username: string;
  DisplayLabel: string;
  IsCurrentUser: Boolean;
  PageCount: Integer;
begin
  LogEntry('BuildRemoveUsersControls');

  if RemoveUsersControlsBuilt then
  begin
    LogDebug('BuildRemoveUsersControls: already built, skipping');
    LogExit('BuildRemoveUsersControls');
    exit;
  end;

  // Populate the user list
  RemoveUsersUsersList.Clear;
  RemoveUsersUsersDisplay.Clear;
  GetLocalUsers(RemoveUsersUsersList, RemoveUsersUsersDisplay);
  RemoveUsersCurrentUserName := GetInteractiveUserName();
  LogDebug('BuildRemoveUsersControls: found ' + IntToStr(RemoveUsersUsersList.Count) + ' users, current=' + RemoveUsersCurrentUserName);

  if RemoveUsersUsersList.Count = 0 then
  begin
    LogDebug('BuildRemoveUsersControls: no users found');
    RemoveUsersControlsBuilt := True;
    LogExit('BuildRemoveUsersControls');
    exit;
  end;

  // Initialize pagination
  RemoveUsersCurrentPage := 0;
  if RemoveUsersPerPage = 0 then
    RemoveUsersPerPage := 6; // users per page

  UserCount := RemoveUsersUsersList.Count;
  SetLength(RemoveUsersUserCheckBoxes, UserCount);
  SetLength(RemoveUsersDelRegCheckBoxes, UserCount);
  SetLength(RemoveUsersUserDisplayNames, UserCount);
  SetLength(RemoveUsersDelRegLabels, UserCount);

  TopPos := ScaleY(10) + ScaleY(50); // after column headers
  RowHeight := ScaleY(36);

  // Create controls for all users but only show a page at a time
  for i := 0 to UserCount - 1 do
  begin
    Username := RemoveUsersUsersList[i];
    DisplayLabel := RemoveUsersUsersDisplay[i];
    IsCurrentUser := Lowercase(Username) = Lowercase(RemoveUsersCurrentUserName);

    // Main checkbox for selecting user deletion
    RemoveUsersUserCheckBoxes[i] := TCheckBox.Create(Page_RemoveUsers);
    RemoveUsersUserCheckBoxes[i].Parent := Page_RemoveUsers.Surface;
    RemoveUsersUserCheckBoxes[i].Left := ScaleX(16);
    RemoveUsersUserCheckBoxes[i].Width := ScaleX(180);
    if IsCurrentUser then
      RemoveUsersUserCheckBoxes[i].Caption := DisplayLabel + ' (current user)'
    else
      RemoveUsersUserCheckBoxes[i].Caption := DisplayLabel;
    RemoveUsersUserCheckBoxes[i].Enabled := not IsCurrentUser;
    RemoveUsersUserCheckBoxes[i].Checked := False;
    if IsCurrentUser then
    begin
      RemoveUsersUserCheckBoxes[i].Font.Color := RGBToColor(128, 128, 128);
      RemoveUsersUserCheckBoxes[i].Enabled := False;
      RemoveUsersUserCheckBoxes[i].Checked := False; // greyed out and unchecked (cannot be selected)
    end;
    RemoveUsersUserCheckBoxes[i].Tag := i;

    // "Also delete registry/files" sub-checkbox (default: unchecked)
    RemoveUsersDelRegCheckBoxes[i] := TCheckBox.Create(Page_RemoveUsers);
    RemoveUsersDelRegCheckBoxes[i].Parent := Page_RemoveUsers.Surface;
    RemoveUsersDelRegCheckBoxes[i].Left := ScaleX(200);
    RemoveUsersDelRegCheckBoxes[i].Width := ScaleX(220);
    RemoveUsersDelRegCheckBoxes[i].Caption := 'Delete this user''s registry/files';
    RemoveUsersDelRegCheckBoxes[i].Enabled := not IsCurrentUser;
    RemoveUsersDelRegCheckBoxes[i].Checked := False; // default unchecked
    RemoveUsersDelRegCheckBoxes[i].Tag := i;
    if IsCurrentUser then
    begin
      RemoveUsersDelRegCheckBoxes[i].Font.Color := RGBToColor(128, 128, 128);
      RemoveUsersDelRegCheckBoxes[i].Enabled := False;
    end;
  end;

  // Pagination controls (only if more users than fit on a single page)
  PageCount := (UserCount + RemoveUsersPerPage - 1) div RemoveUsersPerPage;
  if UserCount > RemoveUsersPerPage then
  begin
    // Previous button
    RemoveUsersPrevButton := TButton.Create(Page_RemoveUsers);
    RemoveUsersPrevButton.Parent := Page_RemoveUsers.Surface;
    RemoveUsersPrevButton.Left := ScaleX(16);
    RemoveUsersPrevButton.Width := ScaleX(80);
    RemoveUsersPrevButton.Caption := 'Previous';
    RemoveUsersPrevButton.OnClick := @OnRemoveUsersPrevPageClick;

    // Page label
    RemoveUsersPageLabel := TLabel.Create(Page_RemoveUsers);
    RemoveUsersPageLabel.Parent := Page_RemoveUsers.Surface;
    RemoveUsersPageLabel.AutoSize := True;
    RemoveUsersPageLabel.Left := ScaleX(100);

    // Next button
    RemoveUsersNextButton := TButton.Create(Page_RemoveUsers);
    RemoveUsersNextButton.Parent := Page_RemoveUsers.Surface;
    RemoveUsersNextButton.Width := ScaleX(80);
    RemoveUsersNextButton.Caption := 'Next';
    RemoveUsersNextButton.OnClick := @OnRemoveUsersNextPageClick;

    // Set initial visibility - controls will be positioned by UpdateRemoveUsersPageDisplay
    RemoveUsersPrevButton.Visible := False;
    RemoveUsersNextButton.Visible := False;
    RemoveUsersPageLabel.Visible := False;
  end
  else
  begin
    RemoveUsersPrevButton := nil;
    RemoveUsersNextButton := nil;
    RemoveUsersPageLabel := nil;
  end;

  // Show first page
  UpdateRemoveUsersPageDisplay;

  RemoveUsersControlsBuilt := True;
  LogExit('BuildRemoveUsersControls');
end;

procedure UpdateRemoveUsersPageDisplay;
var
  PageCount, StartIdx, EndIdx, VisIndex, RowHeight, TopPos: Integer;
  i: Integer;
begin
  LogEntry('UpdateRemoveUsersPageDisplay');
  if RemoveUsersUsersList.Count = 0 then
  begin
    LogDebug('UpdateRemoveUsersPageDisplay: no users, skipping');
    LogExit('UpdateRemoveUsersPageDisplay');
    exit;
  end;

  PageCount := (RemoveUsersUsersList.Count + RemoveUsersPerPage - 1) div RemoveUsersPerPage;
  if RemoveUsersCurrentPage < 0 then RemoveUsersCurrentPage := 0;
  if RemoveUsersCurrentPage >= PageCount then RemoveUsersCurrentPage := PageCount - 1;

  StartIdx := RemoveUsersCurrentPage * RemoveUsersPerPage;
  EndIdx := StartIdx + RemoveUsersPerPage - 1;
  if EndIdx > RemoveUsersUsersList.Count - 1 then EndIdx := RemoveUsersUsersList.Count - 1;

  RowHeight := ScaleY(36);
  TopPos := ScaleY(10) + ScaleY(50); // after column headers
  VisIndex := 0;

  for i := 0 to RemoveUsersUsersList.Count - 1 do
  begin
    if Assigned(RemoveUsersUserCheckBoxes[i]) then
    begin
      RemoveUsersUserCheckBoxes[i].Visible := (i >= StartIdx) and (i <= EndIdx);
      if RemoveUsersUserCheckBoxes[i].Visible then
        RemoveUsersUserCheckBoxes[i].Top := TopPos + VisIndex * RowHeight;
    end;
    if Assigned(RemoveUsersDelRegCheckBoxes[i]) then
    begin
      RemoveUsersDelRegCheckBoxes[i].Visible := (i >= StartIdx) and (i <= EndIdx);
      if RemoveUsersDelRegCheckBoxes[i].Visible then
        RemoveUsersDelRegCheckBoxes[i].Top := TopPos + VisIndex * RowHeight;
    end;

    if (i >= StartIdx) and (i <= EndIdx) then
      Inc(VisIndex);
  end;

  // Position and update pagination controls
  if Assigned(RemoveUsersPrevButton) and Assigned(RemoveUsersNextButton) and Assigned(RemoveUsersPageLabel) then
  begin
    RemoveUsersPrevButton.Visible := True;
    RemoveUsersNextButton.Visible := True;
    RemoveUsersPageLabel.Visible := True;
    RemoveUsersPrevButton.Top := Page_RemoveUsers.SurfaceHeight - ScaleY(30);
    RemoveUsersNextButton.Top := RemoveUsersPrevButton.Top;
    RemoveUsersNextButton.Left := RemoveUsersPrevButton.Left + RemoveUsersPrevButton.Width + ScaleX(120);
    RemoveUsersPageLabel.Top := RemoveUsersPrevButton.Top + ScaleY(4);
    RemoveUsersPageLabel.Caption := 'Page ' + IntToStr(RemoveUsersCurrentPage + 1) + ' of ' + IntToStr(PageCount);
    RemoveUsersPrevButton.Enabled := RemoveUsersCurrentPage > 0;
    RemoveUsersNextButton.Enabled := RemoveUsersCurrentPage < PageCount - 1;
  end;
  LogExit('UpdateRemoveUsersPageDisplay');
end;

procedure OnRemoveUsersPrevPageClick(Sender: TObject);
begin
  LogEntry('OnRemoveUsersPrevPageClick');
  if RemoveUsersCurrentPage > 0 then
    Dec(RemoveUsersCurrentPage);
  UpdateRemoveUsersPageDisplay;
  LogExit('OnRemoveUsersPrevPageClick');
end;

procedure OnRemoveUsersNextPageClick(Sender: TObject);
var
  PageCount: Integer;
begin
  LogEntry('OnRemoveUsersNextPageClick');
  PageCount := (RemoveUsersUsersList.Count + RemoveUsersPerPage - 1) div RemoveUsersPerPage;
  if RemoveUsersCurrentPage < PageCount - 1 then
    Inc(RemoveUsersCurrentPage);
  UpdateRemoveUsersPageDisplay;
  LogExit('OnRemoveUsersNextPageClick');
end;

// Delete a single local user account, optionally removing their registry and profile files
function DeleteUserAccount(const UserName: string; DeleteRegAndFiles: Boolean; var ErrorMessage: string): Boolean;
var
  PSCommand: string;
  PSOutput: string;
  ResultCode: Integer;
begin
  LogEntry('DeleteUserAccount');
  LogDebug('DeleteUserAccount: user=' + UserName + ' DeleteRegAndFiles=' + BoolToStr(DeleteRegAndFiles));
  Result := False;
  ErrorMessage := '';

  // Robust account removal. Remove-LocalUser fails (exit 1) when the account still
  // has an active/disconnected session or a loaded profile, so we:
  //   1) force-terminate every process owned by the user (ends sessions, unloads profile),
  //   2) optionally remove the user profile (registry hive + profile folder),
  //   3) delete the account, falling back to net.exe if Remove-LocalUser errors.
  // *>&1 captures the failure text so we can surface the real reason.
  PSCommand :=
    '$ErrorActionPreference = ''SilentlyContinue''; ' +
    '$u = ''' + UserName + '''; ' +
    // 1) End the user's processes/sessions
    'Get-CimInstance Win32_Process | ForEach-Object { try { if ($_.GetOwner().User -ieq $u) { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue } } catch {} }; ' +
    'Start-Sleep -Milliseconds 800; ';

  if DeleteRegAndFiles then
  begin
    // 2) Unload and delete the user profile (LocalPath is like 'C:\Users\<name>')
    PSCommand := PSCommand +
      'Get-CimInstance Win32_UserProfile | ForEach-Object { try { if ($_.LocalPath -like (''*\'' + $u)) { $_.Delete() } } catch { Remove-Item -LiteralPath $_.LocalPath -Recurse -Force -ErrorAction SilentlyContinue } }; ' +
      'Remove-Item -LiteralPath (''C:\Users\'' + $u) -Recurse -Force -ErrorAction SilentlyContinue; ';
  end;

  // 3) Delete the account (Remove-LocalUser preferred, net.exe as fallback)
  PSCommand := PSCommand +
    'try { ' +
    'Remove-LocalUser -Name $u -ErrorAction Stop; ' +
    'Write-Output ''DELETE_RESULT_OK'' ' +
    '} catch { ' +
    '$first = $_.Exception.Message; ' +
    '$netOut = (net user "$u" /delete 2>&1) -join '' ''; ' +
    'if (($LASTEXITCODE -eq 0) -or ($null -eq (Get-LocalUser -Name $u -ErrorAction SilentlyContinue))) { ' +
    'Write-Output ''DELETE_RESULT_OK'' ' +
    '} else { ' +
    'Write-Output (''DELETE_RESULT_FAILED: '' + $first + '' || '' + $netOut) ' +
    '} }';

  // Required: account deletion drives Remove-LocalUser with a net.exe fallback
  // and deletes the profile in the same pass (see the ADSI section header).
  // Only reached from user-initiated account removal.
  PSOutput := ExecPSCaptureAll(PSCommand, ResultCode);

  if Pos('DELETE_RESULT_OK', PSOutput) > 0 then
  begin
    Result := True;
    LogInfo('DeleteUserAccount: removed user ' + UserName);
  end
  else
  begin
    Result := False;
    ErrorMessage := PSOutput;
    if ErrorMessage = '' then
      ErrorMessage := 'PowerShell exit code ' + IntToStr(ResultCode);
    LogWarn('DeleteUserAccount: FAILED to remove user ' + UserName + ' - ' + ErrorMessage);
  end;

  LogExit('DeleteUserAccount');
end;

// Build the confirmation list and show it on RemoveUsersConfirmPage
procedure BuildRemoveUsersConfirmation;
var
  i, UserCount, SelectedCount: Integer;
  ConfirmText: string;
  Username: string;
  DeleteReg: Boolean;
begin
  LogEntry('BuildRemoveUsersConfirmation');

  RemoveUsersSelectedForDeletion.Clear;
  UserCount := RemoveUsersUsersList.Count;
  SelectedCount := 0;
  ConfirmText := '';

  for i := 0 to UserCount - 1 do
  begin
    if Assigned(RemoveUsersUserCheckBoxes[i]) and RemoveUsersUserCheckBoxes[i].Checked then
    begin
      // Skip current user if it's disabled (greyed out)
      if not RemoveUsersUserCheckBoxes[i].Enabled then
        continue;
      Username := RemoveUsersUsersList[i];
      DeleteReg := Assigned(RemoveUsersDelRegCheckBoxes[i]) and RemoveUsersDelRegCheckBoxes[i].Checked;
      RemoveUsersSelectedForDeletion.Add(Username + '|' + BoolToStr(DeleteReg));
      Inc(SelectedCount);
      ConfirmText := ConfirmText + #13#10'  - ' + Username;
      if DeleteReg then
        ConfirmText := ConfirmText + ' (will delete registry/files)'
      else
        ConfirmText := ConfirmText + ' (registry/files kept)';
    end;
  end;

  if SelectedCount = 0 then
  begin
    MsgBox('No user accounts selected for deletion.', mbInformation, MB_OK);
    LogDebug('BuildRemoveUsersConfirmation: no accounts selected');
    LogExit('BuildRemoveUsersConfirmation');
    exit;
  end;

  ConfirmText := 'The following ' + IntToStr(SelectedCount) + ' account(s) will be deleted permanently without any possibility of recovery:' + ConfirmText;

  lblConfirmList.Caption := ConfirmText;

  LogDebug('BuildRemoveUsersConfirmation: ' + IntToStr(SelectedCount) + ' accounts selected for deletion');
  LogExit('BuildRemoveUsersConfirmation');
end;

procedure OnRemoveUsersConfirmProceed(Sender: TObject);
var
  DeleteCount, i: Integer;
  Username, ParsePass, ErrMsg: string;
  DeleteReg: Boolean;
begin
  LogEntry('OnRemoveUsersConfirmProceed');
  
  DeleteCount := RemoveUsersSelectedForDeletion.Count;
  LogInfo('RemoveUsersConfirmProceed: deleting ' + IntToStr(DeleteCount) + ' user account(s)');
  
  WizardForm.NextButton.Enabled := False;
  
  for i := 0 to DeleteCount - 1 do
  begin
    ParseUserEntry(RemoveUsersSelectedForDeletion[i], Username, ParsePass);
    DeleteReg := Pos('|True', RemoveUsersSelectedForDeletion[i]) > 0;
    LogInfo('Removing user: ' + Username + ' (delete registry/files=' + BoolToStr(DeleteReg) + ')');
    if not DeleteUserAccount(Username, DeleteReg, ErrMsg) then
      LogWarn('RemoveUsersConfirmProceed: failed to remove ' + Username + ' - ' + ErrMsg);
  end;
  
  LogInfo('RemoveUsersConfirmProceed: all user accounts deleted');
  
  LogExit('OnRemoveUsersConfirmProceed');
end;

procedure OnRemoveUsersConfirmCancel(Sender: TObject);
begin
  LogEntry('OnRemoveUsersConfirmCancel');
  WizardForm.Close;
  LogExit('OnRemoveUsersConfirmCancel');
end;

function OnRemoveUsersConfirmNextClick(CurPageID: Integer): Boolean;
begin
  Result := True;
  LogInfo('NextButtonClick: RemoveUsersConfirmPage - Proceeding with user deletion');
end;

procedure UpdateUsersPageDisplay;
var
  i, PageCount, StartIdx, EndIdx, VisIndex, RowHeight, BaseTop: Integer;
begin
  LogEntry('UpdateUsersPageDisplay');
  if LocalUsersList.Count = 0 then
  begin
    LogDebug('UpdateUsersPageDisplay: no users, skipping');
    LogExit('UpdateUsersPageDisplay');
    exit;
  end;

  PageCount := (LocalUsersList.Count + UsersPerPage - 1) div UsersPerPage;
  if CurrentUserPage < 0 then CurrentUserPage := 0;
  if CurrentUserPage >= PageCount then CurrentUserPage := PageCount - 1;

  StartIdx := CurrentUserPage * UsersPerPage;
  EndIdx := StartIdx + UsersPerPage - 1;
  if EndIdx > LocalUsersList.Count - 1 then EndIdx := LocalUsersList.Count - 1;

  RowHeight := ScaleY(26);
  BaseTop := Tool1UsersHeaderLabel.Top + ScaleY(25);
  VisIndex := 0;

  for i := 0 to LocalUsersList.Count - 1 do
  begin
    if Assigned(UserCheckBoxes[i]) then
    begin
      UserCheckBoxes[i].Visible := (i >= StartIdx) and (i <= EndIdx);
      if UserCheckBoxes[i].Visible then
        UserCheckBoxes[i].Top := BaseTop + VisIndex * RowHeight;
    end;
    if Assigned(UserPasswordEdits[i]) then
    begin
      UserPasswordEdits[i].Visible := (i >= StartIdx) and (i <= EndIdx);
      if UserPasswordEdits[i].Visible then
        UserPasswordEdits[i].Top := BaseTop + VisIndex * RowHeight - ScaleY(2);
    end;
    // Re-apply the message through the helper: it pins the label to this row's
    // edit box (already positioned above) and keeps it hidden while the row is
    // on another pagination page.
    if Assigned(UserPasswordStatus[i]) then
      SetUserPasswordStatus(i, UserPasswordStatus[i].Caption);

    if (i >= StartIdx) and (i <= EndIdx) then
      Inc(VisIndex);
  end;

  if Assigned(Tool1PrevButton) and Assigned(Tool1NextButton) and Assigned(Tool1PageLabel) then
  begin
    Tool1PrevButton.Top := Page_CreateShortcutsForExistingUsers.SurfaceHeight - ScaleY(30);
    Tool1NextButton.Top := Tool1PrevButton.Top;
    Tool1NextButton.Left := Tool1PrevButton.Left + Tool1PrevButton.Width + ScaleX(120);
    Tool1PageLabel.Top := Tool1PrevButton.Top + ScaleY(4);
    Tool1PageLabel.Caption := 'Page ' + IntToStr(CurrentUserPage + 1) + ' of ' + IntToStr(PageCount);
    Tool1PrevButton.Enabled := CurrentUserPage > 0;
    Tool1NextButton.Enabled := CurrentUserPage < PageCount - 1;
  end;
end;

procedure OnPrevUsersPageClick(Sender: TObject);
begin
  LogEntry('OnPrevUsersPageClick');
  if CurrentUserPage > 0 then
    Dec(CurrentUserPage);
  UpdateUsersPageDisplay;
  LogExit('OnPrevUsersPageClick');
end;

procedure OnNextUsersPageClick(Sender: TObject);
var
  PageCount: Integer;
  StartIdx: Integer;
  EndIdx: Integer;
  i: Integer;
  HasErrors: Boolean;
  Password: string;
begin
  LogEntry('OnNextUsersPageClick');
  LogDebug('OnNextUsersPageClick: currentPage=' + IntToStr(CurrentUserPage));
  PageCount := (LocalUsersList.Count + UsersPerPage - 1) div UsersPerPage;

  StartIdx := CurrentUserPage * UsersPerPage;
  EndIdx := StartIdx + UsersPerPage - 1;
  if EndIdx > LocalUsersList.Count - 1 then
    EndIdx := LocalUsersList.Count - 1;

  HasErrors := False;
  for i := StartIdx to EndIdx do
  begin
    if Assigned(UserCheckBoxes[i]) and UserCheckBoxes[i].Checked then
    begin
      if Assigned(UserPasswordEdits[i]) then
        Password := UserPasswordEdits[i].Text
      else
        Password := '';

      if Password = '' then
      begin
        SetUserPasswordStatus(i, 'Can''t be blank');
        HasErrors := True;
        continue;
      end;

      if IsValidPassword(Password) <> '' then
      begin
        SetUserPasswordStatus(i, 'Invalid password');
        HasErrors := True;
        continue;
      end;

      if not ValidateLocalCredential(LocalUsersList[i], Password) then
      begin
        SetUserPasswordStatus(i, 'Incorrect PW');
        HasErrors := True;
        continue;
      end;

      SetUserPasswordStatus(i, '');
    end
    else
      // User was unchecked — clear any stale validation message
      SetUserPasswordStatus(i, '');
  end;

  if HasErrors then
  begin
    // Keep user on the same page and refresh statuses
    UpdateUsersPageDisplay;
    exit;
  end;

  if CurrentUserPage < PageCount - 1 then
    Inc(CurrentUserPage);
  UpdateUsersPageDisplay;
end;

function UserAlreadyEntered(const UserName: string): Boolean;
var
  i: Integer;
  CurrentUser: string;
  TempPassword: string;
begin
  LogEntry('UserAlreadyEntered');
  Result := False;
  for i := 0 to UsersList.Count - 1 do
  begin
    ParseUserEntry(UsersList[i], CurrentUser, TempPassword);
    if CompareText(CurrentUser, UserName) = 0 then
    begin
      Result := True;
      LogDebug('UserAlreadyEntered: user=' + UserName + ' already entered at index ' + IntToStr(i));
      LogExit('UserAlreadyEntered');
      exit;
    end;
  end;
  LogDebug('UserAlreadyEntered: user=' + UserName + ' not found in list');
  LogExit('UserAlreadyEntered');
end;

function IsValidUsername(const UserName: string): String;
var
  Len: Integer;
  i: Integer;
  Ch: Char;
begin
  LogEntry('IsValidUsername');
  Result := '';  // Empty string means valid

  // Windows SAM strips leading/trailing spaces when it stores an account name,
  // so an entry relying on them can never match the stored name later (the
  // field failure: the group add succeeded but membership verification failed
  // for "Roblox 9 "). The wizard trims at capture; this guard catches any
  // caller that does not.
  if Trim(UserName) <> UserName then
  begin
    Result := 'Username cannot begin or end with a space.';
    LogDebug('IsValidUsername: rejected username with leading/trailing space');
    LogExit('IsValidUsername');
    exit;
  end;
  
  UserName := Trim(UserName);
  Len := Length(UserName);
  
  // Check length (Windows limit is 20 characters for compatibility)
  if Len = 0 then
    Result := 'Username cannot be empty.'
  else if Len > 20 then
    Result := 'Username cannot exceed 20 characters.'
  else
  begin
    // Allow alphanumeric characters (a-z, A-Z, 0-9) and spaces
    for i := 1 to Len do
    begin
      Ch := UserName[i];
      if not ((Ch >= 'a') and (Ch <= 'z')) and
         not ((Ch >= 'A') and (Ch <= 'Z')) and
         not ((Ch >= '0') and (Ch <= '9')) and
         not (Ch = ' ') then
      begin
        Result := 'Username can only contain letters (a-z, A-Z), numbers (0-9), and spaces. No special characters allowed.';
        exit;
      end;
    end;
  end;
end;

function IsValidPassword(const Password: string): String;
var
  i: Integer;
  c: Char;
begin
  LogEntry('IsValidPassword');
  Result := '';  // Empty string means valid
  
  if Length(Password) = 0 then
    Result := 'Password cannot be empty.'
  else if Length(Password) > 128 then
    Result := 'Password is too long (maximum 128 characters).'
  else
  begin
    for i := 1 to Length(Password) do
    begin
      c := Password[i];
      if (Ord(c) < 32) or (Ord(c) = 127) then
      begin
        Result := 'Password cannot contain control characters.';
        exit;
      end;
      if (c = '''') or (c = '"') or (c = '`') then
      begin
        Result := 'Password cannot contain quote characters (single quote, double quote, or backtick).';
        exit;
      end;
    end;
  end;
end;

function ValidateLocalCredential(const UserName, Password: string): Boolean;
var
  Token: Cardinal;
begin
  LogEntry('ValidateLocalCredential');
  // Fast local credential check via LogonUser; avoids slow PowerShell/WinRM
  Token := 0;
  Result := LogonUser(UserName, '.', Password, 2, 0, Token);
  if Token <> 0 then
    CloseHandle(Token);
  LogDebug('ValidateLocalCredential: user=' + UserName + ' result=' + BoolToStr(Result));
  LogExit('ValidateLocalCredential');
end;

function ShouldInstallFiles: Boolean;
begin
  LogEntry('ShouldInstallFiles');
  // Only install bundled TermWrap files when Install TermWrap is selected or when the
  // user explicitly selected "Install TermWrap" on the welcome/options page.
  Result := DoInstallTermWrap;
  LogDebug('ShouldInstallFiles: DoInstallTermWrap=' + BoolToStr(DoInstallTermWrap) + ' returning ' + BoolToStr(Result));
  LogExit('ShouldInstallFiles');
end;

function ShouldInstallHomeExtras: Boolean;
begin
  LogEntry('ShouldInstallHomeExtras');
  // The Home extras only make sense together with TermWrap: UmWrap.dll is loaded by
  // UmRdpService as its ServiceDll and EndpWrap.dll replaces the audio enumerator
  // DLL. Asked from [Files] as a Check, so it must not touch the UI.
  // IsRealHomeEdition, NOT IsHomeEdition: /SimulateHomeEdition=Yes is for testing
  // the RDP authorisation path on a Pro machine and must not also overwrite two
  // Pro system DLLs (UmRdpService's ServiceDll, the audio enumerator DLL) with the
  // Home-only wrappers.
  Result := DoInstallTermWrap and IsRealHomeEdition;
  LogDebug('ShouldInstallHomeExtras: DoInstallTermWrap=' + BoolToStr(DoInstallTermWrap) +
    ' IsRealHomeEdition=' + BoolToStr(IsRealHomeEdition) +
    ' simulated=' + BoolToStr(SimulateHomeEdition) + ' returning ' + BoolToStr(Result));
  LogExit('ShouldInstallHomeExtras');
end;

// Drops one section from the changes file (used when a change had to be rolled back
// straight away, so the file never describes something that is not in place).
procedure ChangesFileRemoveSection(const Section: string);
var
  SL: TStringList;
  Start, Stop: Integer;
begin
  SL := TStringList.Create;
  try
    if not ChangesFileLoad(SL) then
      exit;
    Start := ChangesFileFindSection(SL, Section);
    if Start < 0 then
      exit;
    Stop := ChangesFileSectionEnd(SL, Start);
    SLDeleteRange(SL, Start, Stop);
    while (Start < SL.Count) and (Trim(SL[Start]) = '') do
      SL.Delete(Start);
    ChangesFileSave(SL);
  finally
    SL.Free;
  end;
end;

// ---------------------------------------------------------------------------
// WINDOWS HOME EXTRAS: APPLY
// ---------------------------------------------------------------------------
// Runs in the Install TermWrap flow, after TermService (and UmRdpService, which
// StopTermService stops first) has been stopped and after TermWrap's own hook is in
// place. Every step is skipped on a non-Home edition, so Pro is left exactly as it
// was. Each change is written to the changes file as it is made - with the value
// the machine held a moment before - so the uninstall restores what was really
// there instead of a hard-coded list of "stock" values.
procedure ApplyHomeEditionExtras;
var
  UmWrapPath, EndpWrapPath, ZydisSrcPath: string;
  SysEndpWrap, SysZydis: string;
  Original: string;
  Old: Cardinal;
  ZydisInstalled, EndpWrapInstalled: Boolean;
  CL: TStringList;
begin
  LogEntry('ApplyHomeEditionExtras');
  UmWrapHooked := False;
  if not IsHomeEdition then
  begin
    LogDebug('ApplyHomeEditionExtras: EditionID="' + WindowsEditionID +
      '" is not Home - nothing to do');
    LogExit('ApplyHomeEditionExtras');
    exit;
  end;

  LogSectionHeader('WINDOWS HOME EXTRAS (UmWrap / EndpWrap)');
  LogKeyValue('EditionID', WindowsEditionID);
  LogKeyValue('Caption', WindowsProductNameFromRegistry);
  LogKeyValue('ChangesFile', ChangesFilePath);

  CL := TStringList.Create;
  try
    // --- UmWrap: UmRdpService ServiceDll = camera and USB redirection ---------
    // Home's umrdp.dll does not provide it. UmWrap.dll sits next to TermWrap.dll,
    // so the Zydis.dll already there resolves for it: the service host loads a
    // ServiceDll with that DLL's own folder in the search path, exactly as it does
    // for TermWrap.dll today.
    UmWrapPath := AppBin(FILE_UMWRAP);
    if not FileExists(UmWrapPath) then
      LogWarn('HomeExtras: ' + FILE_UMWRAP + ' is missing at ' + UmWrapPath +
        ' - camera and USB redirection were NOT hooked')
    else
    begin
      Original := CHG_ABSENT;
      if RegQueryStringValue(HKLM, REG_UMRDPSERVICE_PARAMS, 'ServiceDll', Original) then
        LogInfo('HomeExtras: UmRdpService ServiceDll was "' + Original + '" before this install')
      else
        Original := CHG_ABSENT;
      if RegApplyString(HKLM, REG_UMRDPSERVICE_PARAMS, 'ServiceDll', UmWrapPath,
        'home-usb-camera-redirection') then
      begin
        UmWrapHooked := True;
        LogInfo('HomeExtras: UmRdpService ServiceDll=' + UmWrapPath +
          ' (camera and USB redirection)');
        CL.Clear;
        AddChangeComment(CL, 'What: the DLL the "User Mode RDP Service" (UmRdpService) loads.');
        AddChangeComment(CL, 'Why:  Windows Home ships umrdp.dll, which cannot do camera or USB');
        AddChangeComment(CL, '      redirection. UmWrap.dll (part of TermWrap, by llccd) adds it');
        AddChangeComment(CL, '      back. Restart the UmRdpService service after restoring.');
        RecordRegistryChange('Registry.UmRdpService.ServiceDll', CL, 'HKLM',
          REG_UMRDPSERVICE_PARAMS, 'ServiceDll', 'REG_SZ', Original, UmWrapPath);
      end
      else
        LogWarn('HomeExtras: could not set the UmRdpService ServiceDll to ' + UmWrapPath);
    end;

    // --- EndpWrap: RDP-Tcp AudioEnumeratorDll = audio recording redirection ---
    // Windows loads this DLL by name out of System32, in every process that plays or
    // records remote audio. Two consequences:
    //   * it has to be in System32, not next to TermWrap.dll, and
    //   * its static import of Zydis.dll is resolved from System32 as well (the
    //     loader does not search a by-name DLL's own folder), so Zydis.dll has to be
    //     there too or EndpWrap.dll cannot load at all.
    // The hook is only written after a 64-bit process has really loaded the DLL: a
    // DLL that does not load would leave every program without remote audio.
    EndpWrapPath := AppBin(FILE_ENDPWRAP);
    ZydisSrcPath := AppBin(FILE_ZYDIS);
    SysEndpWrap := ExpandConstant('{sys}\' + FILE_ENDPWRAP);
    SysZydis := ExpandConstant('{sys}\' + FILE_ZYDIS);
    if (not FileExists(EndpWrapPath)) or (not FileExists(ZydisSrcPath)) then
      LogWarn('HomeExtras: ' + FILE_ENDPWRAP + ' or ' + FILE_ZYDIS + ' is missing in ' +
        AppRoot + ' - audio recording redirection was NOT hooked')
    else
    begin
      CL.Clear;
      AddChangeComment(CL, 'What: Zydis.dll copied into System32.');
      AddChangeComment(CL, 'Why:  EndpWrap.dll imports Zydis.dll by name and the loader does not');
      AddChangeComment(CL, '      look in EndpWrap''s own folder, so without this copy EndpWrap');
      AddChangeComment(CL, '      cannot load at all.');
      ZydisInstalled := InstallHomeSysFile(ZydisSrcPath, SysZydis, 'File.System32.Zydis', CL);

      CL.Clear;
      AddChangeComment(CL, 'What: EndpWrap.dll copied into System32.');
      AddChangeComment(CL, 'Why:  Windows Home cannot record the local microphone over Remote');
      AddChangeComment(CL, '      Desktop. EndpWrap.dll (part of TermWrap, by llccd) adds it back.');
      AddChangeComment(CL, '      Every program that plays remote audio loads this DLL.');
      EndpWrapInstalled := InstallHomeSysFile(EndpWrapPath, SysEndpWrap,
        'File.System32.EndpWrap', CL);

      if ZydisInstalled and EndpWrapInstalled then
      begin
        if HelperLoadTest(SysEndpWrap) then
        begin
          Original := CHG_ABSENT;
          if RegQueryStringValue(HKLM, REG_RDP_TCP, 'AudioEnumeratorDll', Original) then
            LogInfo('HomeExtras: AudioEnumeratorDll was "' + Original + '" before this install')
          else
            Original := CHG_ABSENT;
          if RegApplyString(HKLM, REG_RDP_TCP, 'AudioEnumeratorDll', FILE_ENDPWRAP,
            'home-audio-recording-redirection') then
          begin
            LogInfo('HomeExtras: AudioEnumeratorDll=' + FILE_ENDPWRAP +
              ' (audio recording redirection)');
            CL.Clear;
            AddChangeComment(CL, 'What: the DLL Windows loads to hand remote audio to a session.');
            AddChangeComment(CL, 'Why:  Windows Home cannot record from the local microphone over');
            AddChangeComment(CL, '      Remote Desktop. EndpWrap.dll (TermWrap, llccd) adds it back.');
            RecordRegistryChange('Registry.RdpTcp.AudioEnumeratorDll', CL, 'HKLM',
              REG_RDP_TCP, 'AudioEnumeratorDll', 'REG_SZ', Original, FILE_ENDPWRAP);
          end
          else
            LogWarn('HomeExtras: could not set AudioEnumeratorDll to ' + FILE_ENDPWRAP);
        end
        else
        begin
          // Fail closed: nothing points at the two files now, so put System32 back
          // the way it was instead of leaving unreferenced DLLs there. The file
          // sections are dropped again so the changes file only ever describes
          // changes that are really in place.
          LogWarn('HomeExtras: ' + SysEndpWrap + ' did not load in a 64-bit process - ' +
            'AudioEnumeratorDll was left as it was and the copies were rolled back');
          LogAudit('file-op', 'loadtest', SysEndpWrap, 'failed', 'home-audio-recording-redirection');
          RestoreFileFromChanges('File.System32.EndpWrap');
          RestoreFileFromChanges('File.System32.Zydis');
          ChangesFileRemoveSection('File.System32.EndpWrap');
          ChangesFileRemoveSection('File.System32.Zydis');
        end;
      end;
    end;

    // --- The three group policy values UmWrap's USB redirection needs ---------
    // Machine-wide values under SOFTWARE\Policies. What each one held before is read
    // first and recorded, so the uninstall puts back what this machine really had.
    Original := CHG_ABSENT;
    if RegQueryDWordValue(HKLM, REG_DEVICE_INSTALL_POLICY, 'AllowRemoteRPC', Old) then
      Original := IntToStr(Old);
    if RegApplyDWord(HKLM, REG_DEVICE_INSTALL_POLICY, 'AllowRemoteRPC', 1,
      'home-usb-redirection-policy') then
    begin
      LogInfo('HomeExtras: AllowRemoteRPC=1 (Allow remote access to the Plug and Play interface: Enabled)');
      CL.Clear;
      AddChangeComment(CL, 'What: group policy "Allow remote access to the Plug and Play interface".');
      AddChangeComment(CL, 'Why:  UmWrap''s USB redirection needs it; with it off nothing can reach');
      AddChangeComment(CL, '      a USB device across the Remote Desktop session.');
      AddChangeComment(CL, '      (TermWrap README, "Enable USB redirection")');
      RecordRegistryChange('Registry.DeviceInstall.AllowRemoteRPC', CL, 'HKLM',
        REG_DEVICE_INSTALL_POLICY, 'AllowRemoteRPC', 'REG_DWORD', Original, '1');
    end
    else
      LogWarn('HomeExtras: could not set AllowRemoteRPC=1');

    Original := CHG_ABSENT;
    if RegQueryDWordValue(HKLM, REG_TS_POLICIES, 'fDisablePNPRedir', Old) then
      Original := IntToStr(Old);
    if RegApplyDWord(HKLM, REG_TS_POLICIES, 'fDisablePNPRedir', 0,
      'home-usb-redirection-policy') then
    begin
      LogInfo('HomeExtras: fDisablePNPRedir=0 (Do not allow supported Plug and Play device redirection: Disabled)');
      CL.Clear;
      AddChangeComment(CL, 'What: group policy "Do not allow supported Plug and Play device');
      AddChangeComment(CL, '      redirection" - set to Disabled.');
      AddChangeComment(CL, 'Why:  the same USB redirection requirement as AllowRemoteRPC above.');
      RecordRegistryChange('Registry.TerminalServices.fDisablePNPRedir', CL, 'HKLM',
        REG_TS_POLICIES, 'fDisablePNPRedir', 'REG_DWORD', Original, '0');
    end
    else
      LogWarn('HomeExtras: could not set fDisablePNPRedir=0');

    Original := CHG_ABSENT;
    if RegQueryDWordValue(HKLM, REG_TS_CLIENT_POLICY, 'fUsbRedirectionEnableMode', Old) then
      Original := IntToStr(Old);
    if RegApplyDWord(HKLM, REG_TS_CLIENT_POLICY, 'fUsbRedirectionEnableMode',
      USB_REDIRECTION_MODE_ADMINS_AND_USERS, 'home-usb-redirection-policy') then
    begin
      LogInfo('HomeExtras: fUsbRedirectionEnableMode=' +
        IntToStr(USB_REDIRECTION_MODE_ADMINS_AND_USERS) +
        ' (Allow RDP redirection of other supported RemoteFX USB devices: Enabled, administrators and users)');
      CL.Clear;
      AddChangeComment(CL, 'What: group policy "Allow RDP redirection of other supported RemoteFX');
      AddChangeComment(CL, '      USB devices from this computer" - Enabled.');
      AddChangeComment(CL, 'Why:  the same USB redirection requirement as AllowRemoteRPC above.');
      AddChangeComment(CL, '      ' + IntToStr(USB_REDIRECTION_MODE_ADMINS_AND_USERS) +
        ' = administrators and users (1 would be administrators only).');
      RecordRegistryChange('Registry.TerminalServices.Client.fUsbRedirectionEnableMode', CL,
        'HKLM', REG_TS_CLIENT_POLICY, 'fUsbRedirectionEnableMode', 'REG_DWORD', Original,
        IntToStr(USB_REDIRECTION_MODE_ADMINS_AND_USERS));
    end
    else
      LogWarn('HomeExtras: could not set fUsbRedirectionEnableMode');
  finally
    CL.Free;
  end;

  LogExit('ApplyHomeEditionExtras');
end;

// ---------------------------------------------------------------------------
// RESTORE WHAT THE CHANGES FILE RECORDS
// ---------------------------------------------------------------------------
// Puts back every change {app}\system-changes.ini describes. Nothing here names an
// item: it walks the file, so everything the install flow records - the TermService
// hook, the policy and client values, the MaxInstanceCount repair, the pre-trust
// entry, the Windows Home extras and the signing certificate - is restored the same
// way, and a new kind of change needs no change here. Called from the installer's own
// Uninstall mode and from the standard Inno uninstaller, so it must be safe to run
// twice and must do nothing on a machine nothing was recorded on.
//
// RestartServices says whether the services whose DLL was put back should be
// restarted now so the restored DLL is the one that loads. The installer's own
// Uninstall mode says yes (it restarts them anyway a moment later); the standard
// uninstaller says no, because dropping somebody's live Remote Desktop session to
// finish an uninstall is not its call - the restored registry value is picked up the
// next time the service starts.
//
// Returns True when everything in the file was put back (or there was nothing to put
// back). False means at least one item was left undone and the file is kept - and, so
// that keeping it survives the install folder being deleted, it is copied to
// {commonappdata}\RDPWrapKit\unrestored\<timestamp>\ first.
function PreserveChangesFile: string;
var
  DestDir, BackupSrc, BackupDst, Stamp: string;
begin
  Result := '';
  Stamp := GetDateTimeString('yyyymmdd-hhnnss', #0, #0);
  DestDir := ExpandConstant('{commonappdata}\' + CHANGES_KEEP_BASE + '\' + Stamp);
  if not ForceDirectories(DestDir) then
  begin
    LogError('PreserveChangesFile: could not create ' + DestDir);
    exit;
  end;
  if not CopyFile(ChangesFilePath, DestDir + '\' + FILE_SYSTEM_CHANGES, False) then
  begin
    LogError('PreserveChangesFile: could not copy ' + ChangesFilePath + ' to ' + DestDir);
    exit;
  end;
  // The backup folder holds the original bytes of every system file the installer
  // replaced, so a hand restore of a [File.*] item needs it too.
  BackupSrc := ChangesBackupDir;
  if DirExists(BackupSrc) then
  begin
    BackupDst := DestDir + '\' + CHANGES_BACKUP_DIR;
    if CopyFlatDir(BackupSrc, BackupDst) then
      LogInfo('PreserveChangesFile: copied the file backups to ' + BackupDst)
    else
      LogWarn('PreserveChangesFile: the file backups in ' + BackupSrc +
        ' could not all be copied to ' + BackupDst);
  end;
  Result := DestDir;
end;

// Copies the files of one folder into another (the changes backup folder is flat).
function CopyFlatDir(const SrcDir, DestDir: string): Boolean;
var
  FindRec: TFindRec;
begin
  Result := True;
  if not ForceDirectories(DestDir) then
  begin
    Result := False;
    exit;
  end;
  if not FindFirst(SrcDir + '\*', FindRec) then
    exit;
  try
    repeat
      if (FindRec.Attributes and FILE_ATTRIBUTE_DIRECTORY) = 0 then
        if not CopyFile(SrcDir + '\' + FindRec.Name, DestDir + '\' + FindRec.Name, False) then
          Result := False;
    until not FindNext(FindRec);
  finally
    FindClose(FindRec);
  end;
end;

function RestoreRecordedChanges(const RestartServices: Boolean): Boolean;
var
  ChangesFile, KeptDir: string;
  UmRdpHookRecorded, TermServiceHookRecorded: Boolean;
  State: Cardinal;
begin
  Result := True;                       // nothing recorded = nothing left undone
  LogEntry('RestoreRecordedChanges');
  ChangesFile := ChangesFilePath;
  if not FileExists(ChangesFile) then
  begin
    LogDebug('RestoreRecordedChanges: no ' + FILE_SYSTEM_CHANGES + ' at ' + ChangesFile +
      ' - nothing was recorded, nothing to restore');
    LogExit('RestoreRecordedChanges');
    exit;
  end;

  // A service whose ServiceDll was put back has to load it again for the restore to
  // take effect - UmRdpService for the Home camera/USB hook, TermService for the
  // TermWrap hook itself.
  UmRdpHookRecorded := ChangesFileHasSection('Registry.UmRdpService.ServiceDll');
  TermServiceHookRecorded := ChangesFileHasSection('Registry.TermService.ServiceDll');

  LogSectionHeader('RESTORING WHAT IS RECORDED IN ' + FILE_SYSTEM_CHANGES);
  LogKeyValue('ChangesFile', ChangesFile);
  if RestoreAllChanges then
  begin
    LogInfo('RestoreRecordedChanges: every recorded change was put back - removing ' + ChangesFile);
    DeleteFile(ChangesFile);
    if DirExists(ChangesBackupDir) then
      DelTree(ChangesBackupDir, True, True, True);
    Result := True;
  end
  else
  begin
    Result := False;
    LogWarn('RestoreRecordedChanges: at least one recorded change was NOT put back - ' +
      ChangesFile + ' is kept so the rest can be restored by hand');
    KeptDir := PreserveChangesFile;
    if KeptDir <> '' then
      LogWarn('RestoreRecordedChanges: the changes file and its backups were COPIED to ' +
        KeptDir + ' so they survive the install folder being removed')
    else
      LogError('RestoreRecordedChanges: the copy to ' + ExpandConstant('{commonappdata}\' +
        CHANGES_KEEP_BASE) + ' FAILED - the file is only in ' + ChangesFile +
        ', which the uninstall is about to remove');
  end;

  if RestartServices and TermServiceHookRecorded then
  begin
    State := 0;
    if WinQueryServiceState('TermService', State) and (State = SVC_STATE_RUNNING) then
    begin
      if SvcStop('TermService', PS_TIMEOUT_QUERY) and SvcStart('TermService', PS_TIMEOUT_QUERY) then
        LogInfo('RestoreRecordedChanges: TermService restarted on the restored DLL')
      else
        LogWarn('RestoreRecordedChanges: TermService did not restart on the restored DLL - ' +
          'a restart is needed before it stops loading TermWrap');
    end
    else
      LogInfo('RestoreRecordedChanges: TermService loads the restored DLL when Remote Desktop Services starts');
  end;

  if UmRdpHookRecorded then
  begin
    State := 0;
    if WinQueryServiceState('TermService', State) and (State = SVC_STATE_RUNNING) then
    begin
      SvcStop('UmRdpService', PS_TIMEOUT_QUERY);
      if SvcStart('UmRdpService', PS_TIMEOUT_QUERY) then
        LogInfo('RestoreRecordedChanges: UmRdpService restarted on the restored DLL')
      else
        LogWarn('RestoreRecordedChanges: UmRdpService did not reach RUNNING - a restart may be needed');
    end
    else
      LogInfo('RestoreRecordedChanges: UmRdpService loads the restored DLL when Remote Desktop Services starts');
  end;

  LogExit('RestoreRecordedChanges');
end;

// Last-resort un-hook for a machine with NO changes file for this item (an install
// from before the changes file existed, or one somebody deleted): when the service's
// ServiceDll still points at the exact file this installer put there, put the stock
// Windows DLL back. A ServiceDll that points anywhere else is somebody else's decision
// and is left alone - the uninstall removes what THIS installer did, nothing more.
procedure RestoreStockServiceDllIfOurs(const ParamsKey, OurPath, StockPath, Section: string);
var
  Current: string;
begin
  if not RegQueryStringValue(HKLM, ParamsKey, 'ServiceDll', Current) then
  begin
    LogDebug('Uninstall: ' + ParamsKey + '\ServiceDll is not set - nothing to un-hook');
    exit;
  end;
  if CompareText(Trim(Current), Trim(OurPath)) <> 0 then
  begin
    LogDebug('Uninstall: ' + ParamsKey + '\ServiceDll is "' + Current +
      '" which is not ours - left alone');
    exit;
  end;
  if RegApplyString(HKLM, ParamsKey, 'ServiceDll', StockPath, 'uninstall-restore-stock-dll') then
    LogWarn('Uninstall: ' + ParamsKey + '\ServiceDll still pointed at ' + OurPath +
      ' with no recorded original ([' + Section + ']) - put the stock ' + StockPath + ' back')
  else
    LogWarn('Uninstall: could not put the stock ' + StockPath + ' back for ' + ParamsKey);
end;

// Called when the user clicks Cancel (or closes the wizard) or when the
// advisory page's "Close Setup" button routes through the wizard's Cancel
// handler.  Nothing has been installed while the advisory is displayed, so the
// "Setup is not complete" confirmation is meaningless there — suppress it for
// that page only; every other page keeps the standard confirmation.
procedure CancelButtonClick(CurPageID: Integer; var Cancel, Confirm: Boolean);
begin
  if BusyDepth > 0 then
  begin
    // Ignore cancel clicks while an asynchronous operation is in progress
    Cancel := False;
    exit;
  end;
  if Assigned(Page_AdminWarning) and (CurPageID = Page_AdminWarning.ID) then
  begin
    Confirm := False;
    WriteInstallerLog('Administrator advisory: closing Setup without the standard confirmation');
  end;
end;

function ShouldSkipPage(PageID: Integer): Boolean;
begin
  LogEntry('ShouldSkipPage');
  Result := False;
  
  // Always skip directory selection page
  if PageID = wpSelectDir then
    Result := True;

  // Administrator advisory: only relevant when the LAUNCHING user is not an
  // administrator (i.e. UAC elevated to a different account).
  if Assigned(Page_AdminWarning) and (PageID = Page_AdminWarning.ID) then
  begin
    if IsLauncherAdministrator() then
      Result := True;
  end;
  
  // Skip User Page unless installing in Install mode with Create new users selected
  if (PageID = UserPage.ID) and
     ((SelectedInstallMode <> installModeInstall) or (not DoCreateRdpShortcuts) or (CreateUserMode <> createUserModeNew)) then
    Result := True;
// Show shortcut editing pages only for Edit Shortcut Settings mode
if (PageID = EditShortcutPage.ID) and (SelectedInstallMode <> installModeEditShortcuts) then
  Result := True;

// Show Advanced Editing page (edit mode) only when user chose the advanced option
if Assigned(Page_EditShortcutAdvanced) and (PageID = Page_EditShortcutAdvanced.ID) then
  Result := not ((SelectedInstallMode = installModeEditShortcuts) and
                 Assigned(chkShowMoreShortcutOptions) and chkShowMoreShortcutOptions.Checked);

// Show Create Shortcut Advanced page only in Install mode when advanced editing was requested
if Assigned(Page_CreateShortcutAdvanced) and (PageID = Page_CreateShortcutAdvanced.ID) then
  Result := not ((SelectedInstallMode = installModeInstall) and DoShowMstscEdit);


  // Skip Ready page - no need to show install path
  if PageID = wpReady then
    Result := True;

  // Show Edit System-wide RDP settings page only in that mode
  if (PageID = EditSystemwideSettingsPage.ID) and (SelectedInstallMode <> installModeEditSystemwideSettings) then
    Result := True;

  // Show Page_ShowRDPInfo only in that mode
  if Assigned(Page_ShowRDPInfo) and (PageID = Page_ShowRDPInfo.ID) and (SelectedInstallMode <> installModeShowRDPInfo) then
    Result := True;

  // Show Quick Fixes page only in that mode
  if Assigned(QuickFixesPage) and (PageID = QuickFixesPage.ID) and (SelectedInstallMode <> installModeQuickFixes) then
    Result := True;

  // Show the Low FPS and Lag Troubleshooting page only when that quick fix was selected
  if Assigned(QuickFixLowFPSPage) and (PageID = QuickFixLowFPSPage.ID) and
     ((SelectedInstallMode <> installModeQuickFixes) or (not (Assigned(rbQFLowFPS) and rbQFLowFPS.Checked))) then
    Result := True;

  // Show Create Shortcuts for Existing Users page only when:
  //   Install mode + Create RDP shortcuts + Use existing users
  if PageID = Page_CreateShortcutsForExistingUsers.ID then
    Result := not ((SelectedInstallMode = installModeInstall) and DoCreateRdpShortcuts and (CreateUserMode = createUserModeExisting));

  // Show the Remove Users page and its confirmation page only in Remove Users mode.
  // Both pages are created after every other option page, so without these checks
  // the wizard falls through to them whenever the selected mode skips its own pages.
  if (PageID = Page_RemoveUsers.ID) or (PageID = RemoveUsersConfirmPage.ID) then
    Result := SelectedInstallMode <> installModeRemoveUsers;

  // Show Shortcut Settings page when creating shortcuts (any method) or editing shortcuts
  if PageID = Page_ShortcutSettings.ID then
    Result := not (((SelectedInstallMode = installModeInstall) and DoCreateRdpShortcuts) or
                   (SelectedInstallMode = installModeEditShortcuts));

end;

function IsVCRedistInstalled: Boolean;
var
  Major: Cardinal;
begin
  if SimulateNoVCRedist then
  begin
    if not SimLogNoVCRedistShown then
    begin
      LogSimulationScenario('System doesnt have VC++');
      SimLogNoVCRedistShown := True;
    end;
    Result := False;
    exit;
  end;

  // Check for VC++ 2015-2022 Redistributable (x64), version 14.x or higher
  Result := RegQueryDWordValue(HKLM, REG_VCREDIST, 'Major', Major) and (Major >= 14);
end;

procedure SecureCleanupTempFiles(const UserName: string);
begin
  LogEntry('SecureCleanupTempFiles');
  // Securely delete temporary files that contained sensitive data. The enc_* blob is
  // skipped by the importer (secret-bearing); the generated script is kept in the log.
  ImportAndDeleteTempFile(TempFile('enc_' + UserName + '.txt'), 'SecureCleanupTempFiles password blob');
  ImportAndDeleteTempFile(TempFile('create_rdp_' + UserName + '.ps1'), 'SecureCleanupTempFiles RDP script');
  LogDebug('SecureCleanupTempFiles: cleaned up for user=' + UserName);
  LogExit('SecureCleanupTempFiles');
end;

// Produce the DPAPI-protected password blob that goes into the RDP file's
// "password 51:b:" field.
//
// The work happens in RdpWrapKitHelper.exe (--protect) using ProtectedData with
// DataProtectionScope.CurrentUser - the DPAPI scope and hex format mstsc.exe
// expects, so existing behaviour and saved credentials are unchanged - and the
// plaintext never appears on any command line: it is handed over through a temp
// file that is deleted immediately afterwards.
function EncryptPasswordToFile(const Password, UserName: string): string;
var
  ResultCode: Integer;
  EncPath: string;
  PlainPath: string;
  ExePath: string;
  OpTick: Cardinal;
  ProtectArgs: string;
begin
  LogEntry('EncryptPasswordToFile');
  OpTick := GetTickCount;
  EncPath := TempFile('enc_' + UserName + '.txt');
  PlainPath := TempFile('pw_' + UserName + '.tmp');
  LogDebug('EncryptPasswordToFile: user=' + UserName + ' encPath=''' + EncPath + '''');

  ExePath := ExpandConstant('{tmp}\' + HELPER_EXE);
  ResultCode := -1;

  if not FileExists(ExePath) then
    LogWarn('EncryptPasswordToFile: ' + HELPER_EXE + ' missing at ' + ExePath)
  else if not SaveStringToFile(PlainPath, Password, False) then
    LogWarn('EncryptPasswordToFile: could not stage the password for the helper')
  else
  begin
    try
      // Blob scope selection (FIELD LESSON log 20261129-134741):
      // mstsc decrypts the embedded "password 51:b:" blob in the context of
      // whoever LAUNCHES the shortcut - not the account the shortcut logs in
      // as. Three cases:
      //   1. Launcher == target account  -> --protect-for works.
      //   2. Launcher == elevated admin, target == created user, same person
      //      uses both -> --protect-for works only when the launcher's
      //      interactive token matches the target; with "Run as different
      //      user" it does NOT.
      //   3. Launcher is a DIFFERENT non-admin account (carl's case: launcher
      //      "Main", shortcut logs in as "MacroAlt") -> NO per-user scope
      //      works; only machine scope is decryptable by both.
      // --protect-machine (DataProtectionScope.LocalMachine) makes the blob
      // decryptable by any account on this machine - the correct trust model
      // for an .rdp file on a shared desktop. It is tried FIRST; --protect-for
      // remains as the fallback for helper builds that predate the verb.
      ProtectArgs := '--protect-machine "' + UserName + '" "' + PlainPath + '" "' + EncPath + '"';
      ResultCode := RunCmdCapture('"' + ExePath + '" ' + ProtectArgs, 'protect_' + UserName);
      if ResultCode <> 0 then
      begin
        LogWarn('EncryptPasswordToFile: --protect-machine failed (exit=' + IntToStr(ResultCode) + '); retrying with --protect-for');
        ProtectArgs := '--protect-for "' + UserName + '" "' + PlainPath + '" "' + EncPath + '"';
        ResultCode := RunCmdCapture('"' + ExePath + '" ' + ProtectArgs, 'protect_for_' + UserName);
      end;
      if ResultCode <> 0 then
      begin
        // Last resort for older helper builds: legacy CurrentUser scope under
        // the installer's own token. Works only when the launcher and the
        // shortcut user are the same account.
        LogWarn('EncryptPasswordToFile: --protect-for failed (exit=' + IntToStr(ResultCode) + '); retrying with the legacy --protect verb');
        ResultCode := RunCmdCapture('"' + ExePath + '" --protect "' +
          PlainPath + '" "' + EncPath + '"', 'protect_legacy_' + UserName);
      end;
    finally
      // The plaintext staging file must never outlive this call. Its pw_* name is on
      // the importer's skip list, so it is deleted WITHOUT its content being logged.
      ImportAndDeleteTempFile(PlainPath, 'EncryptPasswordToFile plaintext staging');
    end;
  end;

  if (ResultCode = 0) and FileExists(EncPath) then
  begin
    LogDebug('EncryptPasswordToFile: success for user=' + UserName + ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
    LogAudit('account-change', 'protect-password', UserName, 'blob-created', 'required-rdp-shortcut-credential');
    Result := EncPath;
  end
  else
  begin
    if FileExists(EncPath) then
      ImportAndDeleteTempFile(EncPath, 'EncryptPasswordToFile failure cleanup');
    LogWarn('EncryptPasswordToFile failed for user=' + UserName + ' (exit=' + IntToStr(ResultCode) + ') [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
    LogAudit('account-change', 'protect-password', UserName, 'failed', 'required-rdp-shortcut-credential');
    Result := '';
  end;
  LogExit('EncryptPasswordToFile');
end;

// -----------------------------------------------------------------------------
// HELPER OUTPUT HELPERS
// -----------------------------------------------------------------------------
// Runs RdpWrapKitHelper.exe with the given arguments and returns everything it
// printed. The helper is extracted to {tmp} by [Files]; when it is missing the
// call is skipped with a warning instead of failing silently, so the log always
// says why nothing changed.
function RunHelperCapture(const Params, Tag: string; var ExitCodeOut: Integer): string;
var
  ExePath: string;
begin
  Result := '';
  ExitCodeOut := -1;
  ExePath := ExpandConstant('{tmp}\' + HELPER_EXE);
  if not FileExists(ExePath) then
  begin
    LogWarn('RunHelperCapture: ' + HELPER_EXE + ' is missing at ' + ExePath +
      '; the helper call (' + Tag + ') was skipped and nothing was changed');
    exit;
  end;
  Result := RunCmdCaptureText('"' + ExePath + '" ' + Params, Tag, PS_TIMEOUT_SCRIPT, ExitCodeOut);
end;

// One key=value field out of a pipe-delimited helper line, e.g. the 'SID' field
// of 'RESOLVE_SID|NAME=x|SID=S-1-5-21-...|TYPE=group|EXISTS=1|ACCOUNT=CORP\G'.
function PipeFieldValue(const Line, Key: string): string;
var
  Needle: string;
  P, Q: Integer;
begin
  Result := '';
  Needle := '|' + Key + '=';
  P := Pos(Needle, Line);
  if P <= 0 then
    exit;
  P := P + Length(Needle);
  Q := PosFrom('|', Line, P);
  if Q <= 0 then
    Result := Trim(Copy(Line, P, MaxInt))
  else
    Result := Trim(Copy(Line, P, Q - P));
end;

// The first line of the helper output that contains Prefix ('' when none does).
function FindOutputLine(const Text, Prefix: string): string;
var
  SL: TStringList;
  i: Integer;
begin
  Result := '';
  if (Text = '') or (Prefix = '') then
    exit;
  SL := TStringList.Create;
  try
    SL.Text := Text;
    for i := 0 to SL.Count - 1 do
      if Pos(Prefix, SL[i]) > 0 then
      begin
        Result := SL[i];
        break;
      end;
  finally
    SL.Free;
  end;
end;

// -----------------------------------------------------------------------------
// RDP AUTHORISATION GROUP: WHO MAY CONNECT WITHOUT BEING AN ADMINISTRATOR
// -----------------------------------------------------------------------------
// A Remote Desktop logon is authorised by the LSA user right
// SeRemoteInteractiveLogonRight. Windows grants that right to Administrators and
// to the built-in "Remote Desktop Users" group - and Windows Home ships without
// that group, so on Home the only carrier was Administrators. That is why this
// installer used to put every account it created into Administrators: it was the
// only way to make RDP work, and it handed a remote user full control of the PC.
//
// Cloning the group NAME does not fix that on its own: a group created by name
// receives a machine-local SID (S-1-5-21-...), while the default policy entry
// names the built-in alias S-1-5-32-555, which then resolves to nobody (field log
// 20261216-175950). The right has to be granted to the SID the group really owns.
//
// NOTE: S-1-5-32-555 CANNOT be created by any supported API, so "recreating the
// built-in group" is not an option on Home.

// Resolve a local account or group NAME (or a SID string) through the helper.
// ExistsOut is the SID -> name translation, which is the only reliable existence
// test for a well-known SID: on Home S-1-5-32-555 does not translate at all.
function HelperResolveSid(const Name: string; var SidOut, TypeOut, AccountOut: string;
  var ExistsOut: Boolean): Boolean;
var
  OutText, Line: string;
  Rc: Integer;
begin
  Result := False;
  SidOut := '';
  TypeOut := '';
  AccountOut := '';
  ExistsOut := False;
  if Name = '' then
    exit;
  LogEntry('HelperResolveSid');
  OutText := RunHelperCapture('--resolve-sid "' + Name + '"',
    'rsid_' + SanitizeFileName(Name), Rc);
  Line := FindOutputLine(OutText, 'RESOLVE_SID|');
  if Line <> '' then
  begin
    SidOut := PipeFieldValue(Line, 'SID');
    TypeOut := PipeFieldValue(Line, 'TYPE');
    AccountOut := StripDomainPrefix(PipeFieldValue(Line, 'ACCOUNT'));
    ExistsOut := (PipeFieldValue(Line, 'EXISTS') = '1');
  end;
  Result := (SidOut <> '');
  LogDebug('HelperResolveSid: name=' + Name + ' sid=' + SidOut + ' type=' + TypeOut +
    ' exists=' + BoolToStr(ExistsOut) + ' account=' + AccountOut + ' rc=' + IntToStr(Rc));
  LogExit('HelperResolveSid');
end;

// Grant SeRemoteInteractiveLogonRight (and clear the Deny twin) for a SID or an
// account/group name. Verified by the helper's own re-enumeration, and the
// captured output is the authority (see the field lesson in GrantRdpLogonRight).
function GrantRdpRightToSid(const Target, TargetDesc: string; const IsGroup: Boolean): Boolean;
var
  OutText, Params: string;
  Rc: Integer;
begin
  LogEntry('GrantRdpRightToSid');
  Result := False;
  if Target = '' then
  begin
    LogWarn('GrantRdpRightToSid: no target given for ' + TargetDesc);
    LogExit('GrantRdpRightToSid');
    exit;
  end;

  Params := '--grant-rdp-right "' + Target + '"';
  if IsGroup then
    Params := Params + ' --kind group'
  else
    Params := Params + ' --kind user';
  OutText := RunHelperCapture(Params, 'grr_' + SanitizeFileName(Target), Rc);

  Result := (Pos('RDP_RIGHT|GRANTED', OutText) > 0);
  if Result then
  begin
    LogInfo('GrantRdpRightToSid: SeRemoteInteractiveLogonRight GRANTED for ' + TargetDesc +
      ' (target=' + Target + ', helper exit=' + IntToStr(Rc) + ')');
    LogAudit('account-change', 'grant-logon-right', TargetDesc, 'granted', 'required-rdp-authorisation');
    if Pos('|UNVERIFIED|', OutText) > 0 then
      LogWarn('GrantRdpRightToSid: the grant was applied but the helper could not read it back for ' + Target);
  end
  else
  begin
    LogError('GrantRdpRightToSid: helper exit=' + IntToStr(Rc) + ' with no GRANTED marker for ' +
      TargetDesc + ' (target=' + Target + ')');
    LogAudit('account-change', 'grant-logon-right', TargetDesc, 'failed', 'required-rdp-authorisation');
  end;
  LogExit('GrantRdpRightToSid');
end;

// True when the LSA holder list for SeRemoteInteractiveLogonRight names this SID.
// This is the proof step: an install is never reported as authorised on the
// strength of a call that merely returned success.
function RdpRightHeldBySid(const SidText: string; var HoldersText: string): Boolean;
var
  Rc: Integer;
begin
  Result := False;
  HoldersText := RunHelperCapture('--rdp-right-holders', 'rdp_right_holders', Rc);
  if (SidText = '') or (HoldersText = '') then
  begin
    LogWarn('RdpRightHeldBySid: the holder list is empty (helper exit=' + IntToStr(Rc) + ')');
    exit;
  end;
  Result := (Pos('SID=' + SidText, HoldersText) > 0);
  LogDebug('RdpRightHeldBySid: sid=' + SidText + ' held=' + BoolToStr(Result) +
    ' rc=' + IntToStr(Rc));
end;

// Records the group this installer created in system-changes.ini, so only that
// group is deleted again on uninstall and the right can be taken off its SID.
procedure RecordRdpAuthGroupChange;
var
  CL, Fields: TStringList;
begin
  LogEntry('RecordRdpAuthGroupChange');
  if (RdpAuthGroupName = '') or (RdpAuthGroupSid = '') or (not RdpAuthGroupCreatedByUs) then
  begin
    LogExit('RecordRdpAuthGroupChange');
    exit;
  end;
  CL := TStringList.Create;
  Fields := TStringList.Create;
  try
    AddChangeComment(CL, 'What: the "' + RdpAuthGroupName + '" local group and the');
    AddChangeComment(CL, '      SeRemoteInteractiveLogonRight held by it (sid=' + RdpAuthGroupSid + ').');
    AddChangeComment(CL, 'Why:  Windows Home ships without the built-in Remote Desktop Users group,');
    AddChangeComment(CL, '      so this group carries the user right that authorises a Remote Desktop');
    AddChangeComment(CL, '      logon - which is what lets an account connect WITHOUT being an');
    AddChangeComment(CL, '      administrator.');
    AddChangeComment(CL, 'Undo: the right is removed from that SID and the group is deleted. The');
    AddChangeComment(CL, '      group is only deleted when this installer created it.');
    Fields.Add(CHG_RDPAUTH_GROUP + '=' + RdpAuthGroupName);
    Fields.Add(CHG_RDPAUTH_SID + '=' + RdpAuthGroupSid);
    Fields.Add(CHG_RDPAUTH_CREATED + '=' + ChangeYesNo(RdpAuthGroupCreatedByUs));
    Fields.Add(CHG_RDPAUTH_LISTENER_ACE + '=' + ChangeYesNo(RdpListenerAceAdded));
    Fields.Add(CHG_RDPAUTH_LISTENER_VALUE + '=' + ChangeYesNo(RdpListenerValueCreated));
    ChangesFileWriteSection(CHG_SECTION_RDP_AUTH_GROUP, CL, Fields);
    LogInfo('RDP authorisation: recorded the installer-created group "' + RdpAuthGroupName +
      '" (sid=' + RdpAuthGroupSid + ') in the changes file');
    LogAudit('changes-file', 'record-group', RdpAuthGroupName, 'recorded', 'restore-record');
  finally
    Fields.Free;
    CL.Free;
  end;
  LogExit('RecordRdpAuthGroupChange');
end;

// Adds the authorisation group to the RDP-Tcp listener's OWN security descriptor
// and restarts TermService so the listener loads it. The call site in
// EnsureRdpAuthorisationGroup explains why that second gate exists; the short
// version is that the listener refuses any principal its descriptor does not
// name, whatever the LSA user rights say, and the descriptor names Administrators
// and the built-in Remote Desktop Users group - which Windows Home does not have.
function GrantRdpListenerAccess(const GroupSid, GroupName: string): Boolean;
var
  OutText: string;
  Rc: Integer;
begin
  LogEntry('GrantRdpListenerAccess');
  Result := False;
  if GroupSid = '' then
  begin
    LogExit('GrantRdpListenerAccess');
    exit;
  end;

  OutText := RunHelperCapture('--grant-rdp-listener "' + GroupSid + '"',
    'grl_' + SanitizeFileName(GroupSid), Rc);

  Result := (Pos('RDP_LISTENER|ACE_SET', OutText) > 0);
  if Result then
  begin
    RdpListenerAceAdded := True;
    if Pos('SOURCE=default', OutText) > 0 then
      RdpListenerValueCreated := True;
    LogInfo('RDP listener: "' + GroupName + '" (' + GroupSid +
      ') may now connect - ACE added to the RDP-Tcp listener descriptor');
    LogAudit('account-change', 'grant-listener-access', GroupName, 'granted', 'required-rdp-authorisation');
    // The listener reads the descriptor when it starts.
    LogInfo('RDP listener: restarting TermService so the new descriptor is loaded');
    StopTermService;
    StartTermService;
  end
  else
  begin
    LogError('RDP listener: could not add "' + GroupName + '" (' + GroupSid +
      ') to the RDP-Tcp descriptor (helper exit=' + IntToStr(Rc) +
      '); a connection from that group will be refused even though its logon right is granted');
    LogAudit('account-change', 'grant-listener-access', GroupName, 'failed', 'required-rdp-authorisation');
  end;
  LogExit('GrantRdpListenerAccess');
end;

// Resolves the group that carries SeRemoteInteractiveLogonRight on this machine,
// creates it when the edition has none, grants the right to the SID the group
// actually owns, and proves the grant. Returns True when a usable carrier exists.
function EnsureRdpAuthorisationGroup: Boolean;
var
  SidOut, TypeOut, AccountOut, GroupName, GroupSid, HoldersText: string;
  ExistsOut, BuiltIn, GrantOk, Held: Boolean;
  Rc: Integer;
begin
  LogEntry('EnsureRdpAuthorisationGroup');
  Result := False;
  if RdpAuthGroupResolved then
  begin
    Result := (RdpAuthGroupSid <> '');
    LogExit('EnsureRdpAuthorisationGroup');
    exit;
  end;
  if not CapabilityProbeDone then
    LogCapabilityProbe;

  GroupName := '';
  GroupSid := '';
  BuiltIn := False;

  // (1) The built-in group first: every Pro/Enterprise/Server machine has it and
  //     nothing about those installs may change. ExistsOut is the SID -> name
  //     translation, which is locale-proof - it fails exactly where the alias
  //     was never created (Home).
  //
  //     /SimulateHomeEdition=Yes skips this step on purpose: that is the whole
  //     point of the testing switch, so a Pro machine can be walked through the
  //     Home path.
  if IsSimulatingHomeEdition then
    WriteInstallerLog('RDP authorisation: SIMULATION - skipping the built-in Remote Desktop Users group ' +
      'and creating/using "' + GROUP_RDP_AUTH + '" instead')
  else if HelperResolveSid(SID_RDP_USERS, SidOut, TypeOut, AccountOut, ExistsOut) and ExistsOut then
  begin
    BuiltIn := True;
    GroupName := AccountOut;
    if GroupName = '' then
      GroupName := GroupRDPUsersName;
    GroupSid := SidOut;
    WriteInstallerLog('RDP authorisation: using the built-in "' + GroupName +
      '" group (sid=' + GroupSid + ')');
  end;

  // (2) A group of that name created on an edition without the built-in one
  //     (an earlier installer run, or an administrator adding it by hand). It
  //     owns a machine-local SID, which is the SID the right must sit on.
  if (not BuiltIn) and RDPGroupNameOnly and (RDPGroupNameOnlySid <> '') then
  begin
    GroupName := GroupRDPUsersName;
    GroupSid := RDPGroupNameOnlySid;
    WriteInstallerLog('RDP authorisation: reusing the existing "' + GroupName +
      '" group (machine-local sid=' + GroupSid + ')');
  end;

  // (3) Create the product-owned group. This is the Windows Home path.
  if (not BuiltIn) and (GroupSid = '') then
  begin
    GroupName := GROUP_RDP_AUTH;
    // It may already be there from an earlier run: resolve first and only create
    // when the lookup fails, so re-running the installer is a no-op.
    if not HelperResolveSid(GroupName, SidOut, TypeOut, AccountOut, ExistsOut) then
    begin
      WriteInstallerLog('RDP authorisation: creating the "' + GroupName +
        '" local group (this edition has no Remote Desktop Users group)');
      Rc := RunNetHiddenCapture('localgroup ' + QuoteExeArg(GroupName) + ' /add /comment:' +
        QuoteExeArg(GROUP_RDP_AUTH_COMMENT), 'creategrp_rdpauth');
      LogAudit('account-change', 'create-group', GroupName, 'attempted',
        'required-rdp-authorisation-carrier');
      if Rc <> 0 then
        LogWarn('RDP authorisation: net localgroup /add returned ' + IntToStr(Rc) +
          ' for "' + GroupName + '"; checking whether the group exists anyway');
      if HelperResolveSid(GroupName, SidOut, TypeOut, AccountOut, ExistsOut) then
      begin
        GroupSid := SidOut;
        RdpAuthGroupCreatedByUs := True;
        WriteInstallerLog('RDP authorisation: created "' + GroupName + '" (sid=' + GroupSid + ')');
      end
      else
      begin
        LogError('RDP authorisation: could not create the "' + GroupName +
          '" group; only the per-account logon right can authorise RDP on this machine');
        GroupSid := '';
      end;
    end
    else
    begin
      GroupSid := SidOut;
      // Only a group THIS installer created may be deleted on uninstall, and the
      // changes file is what remembers that across runs.
      if ChangesFileHasSection(CHG_SECTION_RDP_AUTH_GROUP) then
        RdpAuthGroupCreatedByUs := True;
      WriteInstallerLog('RDP authorisation: reusing the existing "' + GroupName +
        '" group (sid=' + GroupSid + ')');
    end;
  end;

  RdpAuthGroupName := GroupName;
  RdpAuthGroupSid := GroupSid;
  RdpAuthGroupIsBuiltIn := BuiltIn;

  if GroupSid = '' then
  begin
    LogError('RDP authorisation: no carrier group is available on this machine');
    LogExit('EnsureRdpAuthorisationGroup');
    exit;
  end;

  // (4) Grant the right to the group SID. LsaAddAccountRights is idempotent, so
  //     this also repairs a machine whose policy lost the default grant.
  GrantOk := GrantRdpRightToSid(GroupSid, 'authorisation group "' + GroupName + '"', True);

  // (5) Prove it: the holder list has to name that SID.
  if GrantOk then
  begin
    Held := RdpRightHeldBySid(GroupSid, HoldersText);
    if Held then
      LogInfo('RDP authorisation: verified - SeRemoteInteractiveLogonRight is held by "' +
        GroupName + '" (' + GroupSid + ')')
    else
      LogWarn('RDP authorisation: the grant for ' + GroupSid + ' was reported but the holder list ' +
        'does not show it; the per-account grant still applies');
  end;

  // (6) THE SECOND GATE: the RDP-Tcp listener has its own security descriptor
  //     and refuses principals it does not name, no matter what the LSA user
  //     rights say (field log 20270101-192552 - the account and its group were in
  //     SeRemoteInteractiveLogonRight, no Deny right existed, and the listener
  //     still answered "The connection was denied because the user account is not
  //     authorized for remote login"; adding the account to the built-in "Remote
  //     Desktop Users" group made it connect immediately).
  //
  //     The built-in group is already named by that descriptor, so nothing has to
  //     be done on Pro/Enterprise/Server. It is the Home path - where the group
  //     does not exist - that needs the ACE. The listener reads its descriptor at
  //     start-up, so TermService is restarted on the way out.
  if (not BuiltIn) and (GroupSid <> '') then
    GrantRdpListenerAccess(GroupSid, GroupName);

  if (not GrantOk) and (not BuiltIn) then
  begin
    // A group that authorises nothing is worse than no group: remove what was
    // just created instead of leaving the machine with a misleading account.
    LogError('RDP authorisation: the right could not be granted to "' + GroupName +
      '" (' + GroupSid + ')');
    if RdpAuthGroupCreatedByUs then
    begin
      if RunNetHiddenCapture('localgroup ' + QuoteExeArg(GroupName) + ' /delete',
        'delgrp_rdpauth') = 0 then
      begin
        LogWarn('RDP authorisation: the unusable group "' + GroupName + '" was deleted again');
        RdpAuthGroupCreatedByUs := False;
        RdpAuthGroupName := '';
        RdpAuthGroupSid := '';
      end
      else
        LogWarn('RDP authorisation: could not delete the unusable group "' + GroupName + '"');
    end;
    LogExit('EnsureRdpAuthorisationGroup');
    exit;
  end;

  if RdpAuthGroupCreatedByUs then
    RecordRdpAuthGroupChange;

  RdpAuthGroupResolved := True;
  Result := True;
  LogExit('EnsureRdpAuthorisationGroup');
end;

// Read-only snapshot for the log: the carrier group this machine will authorise
// through, plus every SID that currently holds SeRemoteInteractiveLogonRight.
// An EMPTY holder list is a warning - it means no account at all can connect
// until the installer grants the right (the state a fresh Windows Home install
// is in, because the built-in group that normally holds it does not exist).
procedure LogRdpAuthorisationSnapshot;
var
  SidOut, TypeOut, AccountOut, Holders: string;
  ExistsOut, EmptyList: Boolean;
  Rc, i: Integer;
  SL: TStringList;
begin
  LogEntry('LogRdpAuthorisationSnapshot');
  if IsSimulatingHomeEdition then
    WriteInstallerLog('RDP authorisation: SIMULATION - the built-in Remote Desktop Users group (' + SID_RDP_USERS +
      ') is being ignored on purpose, so the installer takes the Home path and uses "' + GROUP_RDP_AUTH + '"')
  else if HelperResolveSid(SID_RDP_USERS, SidOut, TypeOut, AccountOut, ExistsOut) then
  begin
    if ExistsOut then
      WriteInstallerLog('RDP authorisation: built-in "' + AccountOut + '" group present (sid=' + SidOut + ')')
    else
      WriteInstallerLog('RDP authorisation: the built-in Remote Desktop Users group (' + SID_RDP_USERS +
        ') does not exist on this edition; the installer will use "' + GROUP_RDP_AUTH + '" instead');
  end;
  if HelperResolveSid(GROUP_RDP_AUTH, SidOut, TypeOut, AccountOut, ExistsOut) and ExistsOut then
    WriteInstallerLog('RDP authorisation: installer group "' + GROUP_RDP_AUTH + '" is already present (sid=' +
      SidOut + ', type=' + TypeOut + ', recordedInChangesFile=' +
      BoolToStr(ChangesFileHasSection(CHG_SECTION_RDP_AUTH_GROUP)) + ')');

  Holders := RunHelperCapture('--rdp-right-holders', 'rdp_right_holders_probe', Rc);
  if Holders = '' then
  begin
    WriteInstallerLog('RDP authorisation: the logon-right holder list could not be read (helper exit=' +
      IntToStr(Rc) + ')');
    LogExit('LogRdpAuthorisationSnapshot');
    exit;
  end;

  EmptyList := False;
  SL := TStringList.Create;
  try
    SL.Text := Holders;
    for i := 0 to SL.Count - 1 do
      if (Pos('RDP_HOLDERS|', SL[i]) > 0) or (Pos('RDP_HOLDER|', SL[i]) > 0) then
      begin
        WriteInstallerLog('RDP authorisation: ' + SL[i]);
        if Pos('RDP_HOLDERS|COUNT=0', SL[i]) > 0 then
          EmptyList := True;
      end;
  finally
    SL.Free;
  end;
  // SeInteractiveLogonRight holders too: a new remote session needs this right as
  // well as the Remote Desktop one, and an account that is in no group at all
  // carries neither Administrators nor Users, so it holds nothing. Logging the
  // list makes that invisible failure visible in a field log.
  Holders := RunHelperCapture('--rdp-right-holders --right SeInteractiveLogonRight',
    'ilog_right_holders_probe', Rc);
  if Holders <> '' then
  begin
    SL := TStringList.Create;
    try
      SL.Text := Holders;
      for i := 0 to SL.Count - 1 do
        if (Pos('RDP_HOLDERS|', SL[i]) > 0) or (Pos('RDP_HOLDER|', SL[i]) > 0) then
          WriteInstallerLog('Interactive logon right: ' + SL[i]);
    finally
      SL.Free;
    end;
  end;
  if EmptyList then
    WriteInstallerLog('RDP authorisation: WARNING - no account or group holds SeRemoteInteractiveLogonRight ' +
      'on this machine, so nothing can connect until the installer grants it');
  LogExit('LogRdpAuthorisationSnapshot');
end;

// Puts the account into BUILTIN\Users, which is what every normal Windows account
// tool does (net user /add does it implicitly) and what an account created through
// the WinNT/ADSI provider is MISSING: that provider creates the account in no
// group at all, and only the installer's own groups were being added afterwards.
//
// WHY IT MATTERS FOR RDP: a new Remote Desktop session is an interactive logon, so
// in addition to SeRemoteInteractiveLogonRight it needs SeInteractiveLogonRight
// ("Allow log on locally"). That right is held by Administrators and Users - NOT
// by Remote Desktop Users and NOT by the installer's authorisation group. While
// the account was made an administrator this was invisible; once it is a plain
// standard user, the missing interactive-logon right makes Windows refuse the
// session with "The connection was denied because the user account is not
// authorized for remote login" even though the Remote Desktop right is granted
// (field log 20270101-192552: SeRemoteInteractiveLogonRight listed the account by
// name, no Deny right anywhere, and the logon was still refused).
//
// Membership is only added, never removed, and an account that is already a
// member - or that is an administrator, and so holds the right anyway - is left
// exactly as it is.
procedure EnsureInteractiveLogonGroup(const UserName: string);
var
  GroupErr: string;
begin
  LogEntry('EnsureInteractiveLogonGroup');
  if UserName = '' then
  begin
    LogExit('EnsureInteractiveLogonGroup');
    exit;
  end;

  if GroupUsersName = '' then
    GroupUsersName := GetLocalizedGroupName(SID_USERS, GROUP_USERS);
  if GroupUsersName = '' then
  begin
    LogWarn('EnsureInteractiveLogonGroup: the Users group could not be resolved; ' + UserName +
      ' may be refused a remote logon unless it is an administrator');
    LogExit('EnsureInteractiveLogonGroup');
    exit;
  end;

  if ValidateGroupMembership(GroupUsersName, UserName) then
  begin
    LogDebug('EnsureInteractiveLogonGroup: ' + UserName + ' is already a member of ' + GroupUsersName);
    LogExit('EnsureInteractiveLogonGroup');
    exit;
  end;

  GroupErr := '';
  if AddUserToGroupViaADSI(SID_USERS, GroupUsersName, UserName, GroupErr) then
    LogInfo('User ' + UserName + ' added to group ' + GroupUsersName +
      ' (needed for the interactive logon right a remote session requires)')
  else
    LogWarn('EnsureInteractiveLogonGroup: could not add ' + UserName + ' to ' + GroupUsersName +
      ': ' + GroupErr + ' (a remote logon may be refused unless the account is an administrator)');
  LogExit('EnsureInteractiveLogonGroup');
end;

// Authorises an account that ALREADY exists (the "use existing users" flow).
// The same two legs as the create-new-user flow: membership of the authorisation
// group plus the logon right on the account itself. Group memberships the account
// already has are never touched - in particular it is NOT made an administrator.
procedure AuthoriseExistingAccount(const UserName: string);
var
  GroupErr: string;
  RightOk, AuthOk: Boolean;
begin
  LogEntry('AuthoriseExistingAccount');
  if UserName = '' then
  begin
    LogExit('AuthoriseExistingAccount');
    exit;
  end;

  AuthOk := False;
  if EnsureRdpAuthorisationGroup then
  begin
    GroupErr := '';
    if AddUserToGroupViaADSI(RdpAuthGroupSid, RdpAuthGroupName, UserName, GroupErr) then
    begin
      AuthOk := True;
      LogInfo('Existing account ' + UserName + ' added to group ' + RdpAuthGroupName)
    end
    else
      LogWarn('AuthoriseExistingAccount: could not add ' + UserName + ' to ' + RdpAuthGroupName +
        ': ' + GroupErr + ' (the logon right below is the fallback)');
    // Existing accounts keep their groups, but one that is in no group at all
    // would be refused a remote logon; adding Users only ever adds.
    EnsureInteractiveLogonGroup(UserName);
  end;

  RightOk := GrantRdpLogonRight(UserName);
  if (not RightOk) and (not AuthOk) then
    LogError('AuthoriseExistingAccount: ' + UserName +
      ' is authorised for Remote Desktop by neither the group nor a logon right');
  LogExit('AuthoriseExistingAccount');
end;

// Grant SeRemoteInteractiveLogonRight (and clear the Deny twin) for an account
// through the helper's --grant-rdp-right verb.
//
// WHY THIS EXISTS: group membership does NOT authorise a Remote Interactive
// logon. The LSA enforces SeRemoteInteractiveLogonRight separately, and a
// machine whose policy holds an explicit SeDenyRemoteInteractiveLogonRight or
// a restricted Allow list rejects the session with exactly the error users
// reported: "The connection was denied because the user account is not
// authorized for remote login" (ERROR_LOGON_NOT_GRANTED / 1327) - while
// net.exe membership checks and LogonUser both still pass. The field logs
// (20261120/20261121) show precisely that combination: Administrators
// membership verified, credential verified, then the denial at connect time.
// The LSA right is the missing third leg, and nothing in the installer set it.
function GrantRdpLogonRight(const UserName: string): Boolean;
var
  ResultCode: Integer;
  OutText: string;
begin
  LogEntry('GrantRdpLogonRight');
  Result := False;
  if UserName = '' then
  begin
    LogExit('GrantRdpLogonRight');
    exit;
  end;

  // RunHelperCapture uses RunCmdCaptureText (not RunCmdCapture) so the helper's
  // DIAG lines and the decisive RDP_RIGHT markers are available here for the
  // outcome decision; the function already dumps every line into the log.
  OutText := RunHelperCapture('--grant-rdp-right "' + UserName + '" --kind user',
    'grdp_' + SanitizeFileName(UserName), ResultCode);

  // FIELD LESSON (log 20261123-010400): the helper can SUCCEED and still exit
  // non-zero - a diagnostic dump crashed with AccessViolationException AFTER
  // LsaAddAccountRights had returned 0. The captured output is therefore the
  // authority: any RDP_RIGHT|GRANTED marker means the right was applied,
  // regardless of the process exit code.
  if Pos('RDP_RIGHT|GRANTED', OutText) > 0 then
  begin
    Result := True;
    LogInfo('GrantRdpLogonRight: SeRemoteInteractiveLogonRight GRANTED for ' + UserName +
      ' (helper exit=' + IntToStr(ResultCode) + '; Deny rights cleared when present)');
    LogAudit('account-change', 'grant-logon-right', UserName, 'granted', 'required-rdp-authorisation');
    if Pos('|UNVERIFIED|', OutText) > 0 then
      LogWarn('GrantRdpLogonRight: the grant landed but the helper could not read it back for ' + UserName);
  end
  else
  begin
    // This is NO LONGER a warning. The account is no longer made an
    // administrator, so this right IS its authorisation: a missing grant means
    // the account cannot connect, and the caller contains it (delete or disable).
    LogError('GrantRdpLogonRight: helper exit=' + IntToStr(ResultCode) + ' for ' + UserName +
      ' with no GRANTED marker; the account is NOT authorised for Remote Desktop');
    LogAudit('account-change', 'grant-logon-right', UserName, 'failed', 'required-rdp-authorisation');
  end;
  LogExit('GrantRdpLogonRight');
end;

// Read experience / performance checkboxes into RDP key integer values.
// disable wallpaper: 0=show, 1=disable  — checkbox means "allow" so invert for disable key
// allow font smoothing: 1=allow  — checkbox value maps directly
// allow desktop composition: 1=allow
// disable full window drag: 0=show contents, 1=hide  — inverted
// disable menu anims: 0=show, 1=hide  — inverted
// disable themes: 0=use themes, 1=disable  — inverted
procedure GetExperienceSettings(var DisableWallpaper, AllowFontSmooth, AllowComposition,
  DisableFullWindowDrag, DisableMenuAnims, DisableThemes: Integer);
begin
  if Assigned(chkExpWallpaper)    then begin if chkExpWallpaper.Checked    then DisableWallpaper      := 0 else DisableWallpaper      := 1; end else DisableWallpaper      := 1;
  if Assigned(chkExpFontSmooth)   then begin if chkExpFontSmooth.Checked   then AllowFontSmooth       := 1 else AllowFontSmooth       := 0; end else AllowFontSmooth       := 1;
  if Assigned(chkExpComposition)  then begin if chkExpComposition.Checked  then AllowComposition      := 1 else AllowComposition      := 0; end else AllowComposition      := 1;
  if Assigned(chkExpDragContents) then begin if chkExpDragContents.Checked then DisableFullWindowDrag := 0 else DisableFullWindowDrag := 1; end else DisableFullWindowDrag := 0;
  if Assigned(chkExpMenuAnim)     then begin if chkExpMenuAnim.Checked     then DisableMenuAnims      := 0 else DisableMenuAnims      := 1; end else DisableMenuAnims      := 0;
  if Assigned(chkExpVisualStyles) then begin if chkExpVisualStyles.Checked then DisableThemes         := 0 else DisableThemes         := 1; end else DisableThemes         := 0;
end;

// Read shortcut display settings from UI controls into output vars.
// Shared by WriteRDPFileDirect, GenerateRDPPowerShellScript, and WriteShortcutSettingsToRdpFile.
procedure GetShortcutDisplaySettings(var ScreenModeId, DesktopWidth, DesktopHeight, UseMultiMon, AudioMode, RedirectClipboard, KeyboardHook: Integer);
var
  ResStr: string;
  XPos: Integer;
begin
  if Assigned(chkFullScreen) and chkFullScreen.Checked then
    ScreenModeId := 2
  else
    ScreenModeId := 1;

  DesktopWidth  := DEFAULT_RDP_WIDTH;
  DesktopHeight := DEFAULT_RDP_HEIGHT;
  if Assigned(cboResolution) and (cboResolution.ItemIndex >= 0) then
  begin
    if cboResolution.Items[cboResolution.ItemIndex] = 'Custom' then
    begin
      if Assigned(edtCustomWidth)  then DesktopWidth  := StrToIntDef(Trim(edtCustomWidth.Text),  DEFAULT_RDP_WIDTH);
      if Assigned(edtCustomHeight) then DesktopHeight := StrToIntDef(Trim(edtCustomHeight.Text), DEFAULT_RDP_HEIGHT);
    end
    else
    begin
      ResStr := cboResolution.Items[cboResolution.ItemIndex];
      XPos := Pos(' x ', ResStr);
      if XPos > 0 then
      begin
        DesktopWidth  := StrToIntDef(Trim(Copy(ResStr, 1, XPos - 1)), DEFAULT_RDP_WIDTH);
        DesktopHeight := StrToIntDef(Trim(Copy(ResStr, XPos + 3, Length(ResStr))), DEFAULT_RDP_HEIGHT);
      end;
    end;
  end;

  if Assigned(chkUseAllMonitors) and chkUseAllMonitors.Checked then UseMultiMon := 1 else UseMultiMon := 0;
  if Assigned(chkSound) and chkSound.Checked then AudioMode := 0 else AudioMode := 2;
  if Assigned(chkCopyPaste) and chkCopyPaste.Checked then RedirectClipboard := 1 else RedirectClipboard := 0;
  // Keyboard Hook: 0=main PC, 1=RDP, 2=RDP only if full-screen
  if Assigned(cboKeyboardHook) then
    KeyboardHook := cboKeyboardHook.ItemIndex
  else
    KeyboardHook := 0;
end;

function GetCurrentRdpPort: Integer;
// Reads the configured RDP listening port from the registry.
// Returns the default RDP_LISTEN_PORT (3389) if the registry value is absent.
var
  PortNumber: Cardinal;
begin
  if RegQueryDWordValue(HKLM, REG_RDP_TCP, 'PortNumber', PortNumber) then
    Result := PortNumber
  else
    Result := RDP_LISTEN_PORT;
end;

function WriteRDPFileDirect(const UserName, RDPPath, EncPath: string): Boolean;
var
  ScreenModeId: Integer;
  DesktopWidth: Integer;
  DesktopHeight: Integer;
  UseMultiMon: Integer;
  AudioMode: Integer;
  RedirectClipboard: Integer;
  KeyboardHook: Integer;
  DisableWallpaper, AllowFontSmooth, AllowComposition: Integer;
  DisableFullWindowDrag, DisableMenuAnims, DisableThemes: Integer;
  RdpPort: Integer;
  SL: TStringList;
  EncTextRaw: AnsiString;
  EncText: string;
  HasEnc: Boolean;
  OpTick: Cardinal;
begin
  LogEntry('WriteRDPFileDirect');
  OpTick := GetTickCount;
  Result := False;
  EncText := '';
  HasEnc := False;

  if (EncPath <> '') and FileExists(EncPath) then
  begin
    if LoadStringFromFile(EncPath, EncTextRaw) then
    begin
      EncText := Trim(String(EncTextRaw));
      HasEnc := EncText <> '';
    end;
  end;

  GetShortcutDisplaySettings(ScreenModeId, DesktopWidth, DesktopHeight, UseMultiMon, AudioMode, RedirectClipboard, KeyboardHook);
  GetExperienceSettings(DisableWallpaper, AllowFontSmooth, AllowComposition, DisableFullWindowDrag, DisableMenuAnims, DisableThemes);

  SL := TStringList.Create;
  try
    SL.Add('username:s:' + UserName);
    SL.Add('screen mode id:i:' + IntToStr(ScreenModeId));
    SL.Add('desktopwidth:i:' + IntToStr(DesktopWidth));
    SL.Add('desktopheight:i:' + IntToStr(DesktopHeight));
    SL.Add('use multimon:i:' + IntToStr(UseMultiMon));
    SL.Add('session bpp:i:32');
    SL.Add('smart sizing:i:1');
    SL.Add('dynamic resolution:i:1');
    // Append port if non-default (e.g. 127.0.0.2:3390), otherwise use bare IP
    RdpPort := GetCurrentRdpPort;
    if RdpPort = RDP_LISTEN_PORT then
      SL.Add('full address:s:' + RDP_LOOPBACK_IP)
    else
      SL.Add('full address:s:' + RDP_LOOPBACK_IP + ':' + IntToStr(RdpPort));
    SL.Add('autoreconnection enabled:i:1');
    SL.Add('enableworkspacereconnect:i:1');
    SL.Add('compression:i:1');
    SL.Add('networkautodetect:i:0');
    SL.Add('bandwidthautodetect:i:0');
    SL.Add('connection type:i:6');
    SL.Add('keyboardhook:i:' + IntToStr(KeyboardHook));
    SL.Add('audiocapturemode:i:0');
    SL.Add('audiomode:i:' + IntToStr(AudioMode));
    SL.Add('redirectclipboard:i:' + IntToStr(RedirectClipboard));
    SL.Add('redirectdrives:i:0');
    SL.Add('redirectprinters:i:0');
    SL.Add('redirectsmartcards:i:0');
    SL.Add('redirectwebauthn:i:0');
    SL.Add('videoplaybackmode:i:1');
    SL.Add('displayconnectionbar:i:1');
    SL.Add('disable wallpaper:i:' + IntToStr(DisableWallpaper));
    SL.Add('allow font smoothing:i:' + IntToStr(AllowFontSmooth));
    SL.Add('allow desktop composition:i:' + IntToStr(AllowComposition));
    SL.Add('disable full window drag:i:' + IntToStr(DisableFullWindowDrag));
    SL.Add('disable menu anims:i:' + IntToStr(DisableMenuAnims));
    SL.Add('disable themes:i:' + IntToStr(DisableThemes));
    SL.Add('bitmapcachepersistenable:i:1');
    SL.Add('authentication level:i:0');
    if HasEnc then
      SL.Add('prompt for credentials:i:0')
    else
      SL.Add('prompt for credentials:i:1');
    SL.Add('negotiate security layer:i:1');
    SL.Add('enablecredsspsupport:i:1');
    SL.Add('remoteapplicationmode:i:0');
    SL.Add('drivestoredirect:s:');
    SL.Add('alternate shell:s:');
    SL.Add('shell working directory:s:');
    SL.Add('gatewayhostname:s:');
    SL.Add('gatewayusagemethod:i:0');
    SL.Add('gatewaycredentialssource:i:0');
    SL.Add('gatewayprofileusagemethod:i:0');
    SL.Add('promptcredentialonce:i:0');
    SL.Add('use redirection server name:i:0');
    // Credential storage contract: RDPWrapKit deliberately embeds the credential in
    // the generated .rdp file as a DPAPI-protected "password 51:b:" blob instead of
    // creating a Credential Manager entry. This is why nothing appears under
    // Windows Credentials. A "cmdkey /generic:TERMSRV/..." entry is intentionally NOT
    // written: the installer runs elevated, so cmdkey would file the credential in
    // the administrator's vault instead of the target user's profile.
    // Consequence: the shortcut only works while the blob still matches the account
    // password, which is why the password is verified before the blob is written.
    if HasEnc then
      SL.Add('password 51:b:' + EncText);
    SL.Add('disableconnectionsharing:i:0');
    SL.SaveToFile(RDPPath);
    Result := FileExists(RDPPath);
  finally
    SL.Free;
  end;
end;

function GenerateRDPPowerShellScript(const UserName, RDPPath, EncPath: string): string;
var
  ScreenModeId: Integer;
  DesktopWidth: Integer;
  DesktopHeight: Integer;
  UseMultiMon: Integer;
  AudioMode: Integer;
  RedirectClipboard: Integer;
  KeyboardHook: Integer;
  DisableWallpaper, AllowFontSmooth, AllowComposition: Integer;
  DisableFullWindowDrag, DisableMenuAnims, DisableThemes: Integer;
  FullAddressLine: string;
  RdpPort: Integer;
begin
  LogEntry('GenerateRDPPowerShellScript');
  LogDebug('GenerateRDPPowerShellScript: user=' + UserName + ' path=' + RDPPath);
  GetShortcutDisplaySettings(ScreenModeId, DesktopWidth, DesktopHeight, UseMultiMon, AudioMode, RedirectClipboard, KeyboardHook);
  GetExperienceSettings(DisableWallpaper, AllowFontSmooth, AllowComposition, DisableFullWindowDrag, DisableMenuAnims, DisableThemes);

  // Append port if non-default (e.g. 127.0.0.2:3390), otherwise use bare IP
  RdpPort := GetCurrentRdpPort;
  if RdpPort = RDP_LISTEN_PORT then
    FullAddressLine := 'full address:s:' + RDP_LOOPBACK_IP
  else
    FullAddressLine := 'full address:s:' + RDP_LOOPBACK_IP + ':' + IntToStr(RdpPort);

  Result :=
    'param([string]$EncPath = '''')' + #13#10 +
    'try {' + #13#10 +
    '  Write-Host "Starting RDP file creation..."' + #13#10 +
    '  $hasEnc = ($EncPath -ne '''') -and (Test-Path $EncPath)' + #13#10 +
    '  $encPass = ""' + #13#10 +
    '  if ($hasEnc) {' + #13#10 +
    '    $encPassLines = @(Get-Content "$EncPath")' + #13#10 +
    '    $encPass = ($encPassLines -join "").Trim()' + #13#10 +
    '    Write-Host "Encrypted password loaded"' + #13#10 +
    '  } else {' + #13#10 +
    '    Write-Host "No encrypted password available; shortcut will prompt for password"' + #13#10 +
    '  }' + #13#10 +
    '  $rdp = @()' + #13#10 +
    '  $rdp += "' + FullAddressLine + '"' + #13#10 +
    '  $rdp += "username:s:' + UserName + '"' + #13#10 +
    '  $rdp += "screen mode id:i:' + IntToStr(ScreenModeId) + '"' + #13#10 +
    '  $rdp += "desktopwidth:i:' + IntToStr(DesktopWidth) + '"' + #13#10 +
    '  $rdp += "desktopheight:i:' + IntToStr(DesktopHeight) + '"' + #13#10 +
    '  $rdp += "use multimon:i:' + IntToStr(UseMultiMon) + '"' + #13#10 +
    '  $rdp += "session bpp:i:32"' + #13#10 +
    '  $rdp += "smart sizing:i:1"' + #13#10 +
    '  $rdp += "dynamic resolution:i:1"' + #13#10 +
    '  $rdp += "autoreconnection enabled:i:1"' + #13#10 +
    '  $rdp += "enableworkspacereconnect:i:1"' + #13#10 +
    '  $rdp += "compression:i:1"' + #13#10 +
    '  $rdp += "networkautodetect:i:0"' + #13#10 +
    '  $rdp += "connection type:i:6"' + #13#10 +
    '  $rdp += "bandwidthautodetect:i:0"' + #13#10 +
    '  $rdp += "keyboardhook:i:' + IntToStr(KeyboardHook) + '"' + #13#10 +
    '  $rdp += "audiocapturemode:i:0"' + #13#10 +
    '  $rdp += "audiomode:i:' + IntToStr(AudioMode) + '"' + #13#10 +
    '  $rdp += "redirectclipboard:i:' + IntToStr(RedirectClipboard) + '"' + #13#10 +
    '  $rdp += "redirectdrives:i:0"' + #13#10 +
    '  $rdp += "redirectprinters:i:0"' + #13#10 +
    '  $rdp += "videoplaybackmode:i:1"' + #13#10 +
    '  $rdp += "displayconnectionbar:i:1"' + #13#10 +
    '  $rdp += "disable wallpaper:i:' + IntToStr(DisableWallpaper) + '"' + #13#10 +
    '  $rdp += "allow font smoothing:i:' + IntToStr(AllowFontSmooth) + '"' + #13#10 +
    '  $rdp += "allow desktop composition:i:' + IntToStr(AllowComposition) + '"' + #13#10 +
    '  $rdp += "disable full window drag:i:' + IntToStr(DisableFullWindowDrag) + '"' + #13#10 +
    '  $rdp += "disable menu anims:i:' + IntToStr(DisableMenuAnims) + '"' + #13#10 +
    '  $rdp += "disable themes:i:' + IntToStr(DisableThemes) + '"' + #13#10 +
    '  $rdp += "bitmapcachepersistenable:i:1"' + #13#10 +
    '  $rdp += "authentication level:i:0"' + #13#10 +
    '  if ($hasEnc) { $rdp += "prompt for credentials:i:0" } else { $rdp += "prompt for credentials:i:1" }' + #13#10 +
    '  $rdp += "negotiate security layer:i:1"' + #13#10 +
    '  $rdp += "enablecredsspsupport:i:1"' + #13#10 +
    '  $rdp += "remoteapplicationmode:i:0"' + #13#10 +
    '  $rdp += "drivestoredirect:s:"' + #13#10 +
    '  $rdp += "alternate shell:s:"' + #13#10 +
    '  $rdp += "shell working directory:s:"' + #13#10 +
    '  $rdp += "gatewayhostname:s:"' + #13#10 +
    '  $rdp += "gatewayusagemethod:i:0"' + #13#10 +
    '  $rdp += "gatewaycredentialssource:i:0"' + #13#10 +
    '  $rdp += "gatewayprofileusagemethod:i:0"' + #13#10 +
    '  $rdp += "promptcredentialonce:i:0"' + #13#10 +
    '  $rdp += "use redirection server name:i:0"' + #13#10 +
    '  if ($hasEnc) { $rdp += ("password 51:b:" + $encPass) }' + #13#10 +
    '  $rdp += "disableconnectionsharing:i:0"' + #13#10 +
    '  [System.IO.File]::WriteAllLines("' + RDPPath + '", $rdp)' + #13#10 +
    '  Start-Sleep -Milliseconds 500' + #13#10 +
    '  if (Test-Path "' + RDPPath + '") {' + #13#10 +
    '    Write-Host "File created successfully"' + #13#10 +
    '    exit 0' + #13#10 +
    '  } else {' + #13#10 +
    '    Write-Host "ERROR: File not created"' + #13#10 +
    '    exit 1' + #13#10 +
    '  }' + #13#10 +
    '} catch {' + #13#10 +
    '  Write-Host "EXCEPTION: $_"' + #13#10 +
    '  exit 1' + #13#10 +
    '}';
end;

// Returns the full desktop path for a new shortcut, respecting the custom name editor
// (edtShortcutName) when visible and non-empty, otherwise falling back to UserName.rdp.
function GetShortcutPathForUser(const UserName: string): string;
var
  ShortcutFileName: string;
begin
  if Assigned(edtShortcutName) and edtShortcutName.Visible and (Trim(edtShortcutName.Text) <> '') then
    ShortcutFileName := Trim(edtShortcutName.Text)
  else
    ShortcutFileName := UserName + '.rdp';
  if CompareText(ExtractFileExt(ShortcutFileName), '.rdp') <> 0 then
    ShortcutFileName := ShortcutFileName + '.rdp';
  Result := GetInteractiveDesktop + '\' + ShortcutFileName;
end;

// Records the full Desktop path of a shortcut this run actually created so the
// Finish page can link straight to it. Only files that exist are recorded, and
// each path is recorded once, so re-runs of the same shortcut never duplicate.
procedure RecordCreatedShortcut(const ShortcutPath: string);
begin
  if not Assigned(CreatedShortcutPaths) then
    CreatedShortcutPaths := TStringList.Create;
  if (ShortcutPath = '') or (not FileExists(ShortcutPath)) then
  begin
    LogDebug('RecordCreatedShortcut: not recording missing file "' + ShortcutPath + '"');
    exit;
  end;
  if CreatedShortcutPaths.IndexOf(ShortcutPath) >= 0 then
    exit;
  CreatedShortcutPaths.Add(ShortcutPath);
  LogDebug('RecordCreatedShortcut: ' + ShortcutPath + ' (total=' +
    IntToStr(CreatedShortcutPaths.Count) + ')');
end;

// Full path of the first shortcut created by this run (the target of the Finish
// page link). Falls back to recomputing the Desktop path from the user lists so
// the link still resolves if nothing was recorded.
function ResolveFirstCreatedShortcutPath: string;
var
  i: Integer;
  Candidate: string;
  User: string;
  Pass: string;
begin
  Result := '';
  if Assigned(CreatedShortcutPaths) then
  begin
    for i := 0 to CreatedShortcutPaths.Count - 1 do
    begin
      if FileExists(CreatedShortcutPaths[i]) then
      begin
        Result := CreatedShortcutPaths[i];
        exit;
      end;
    end;
    // Nothing on disk any more: keep the recorded path so the reveal handler can
    // report the expected location instead of an empty string.
    if CreatedShortcutPaths.Count > 0 then
      Result := CreatedShortcutPaths[0];
  end;

  if Result <> '' then
    exit;

  if Assigned(CreatedUsersList) then
  begin
    for i := 0 to CreatedUsersList.Count - 1 do
    begin
      Candidate := GetShortcutPathForUser(CreatedUsersList[i]);
      if FileExists(Candidate) then
      begin
        Result := Candidate;
        exit;
      end;
      if (Result = '') and (Candidate <> '') then
        Result := Candidate;
    end;
  end;

  if Result <> '' then
    exit;

  if Assigned(ShortcutsList) then
  begin
    for i := 0 to ShortcutsList.Count - 1 do
    begin
      User := '';
      Pass := '';
      ParseUserEntry(ShortcutsList[i], User, Pass);
      if User <> '' then
      begin
        Candidate := GetShortcutPathForUser(User);
        if FileExists(Candidate) then
        begin
          Result := Candidate;
          exit;
        end;
        if (Result = '') and (Candidate <> '') then
          Result := Candidate;
      end;
    end;
  end;
end;

// Reveals the created shortcut in Windows Explorer with the file selected. This
// is the same reveal behaviour as "Show Install Log" (RevealInstallLog): the file
// is highlighted inside its folder rather than launched. An empty argument means
// "the first shortcut created by this run".
procedure RevealShortcutInExplorer(const ShortcutPath: string);
var
  ResultCode: Integer;
  Path: string;
  FolderPath: string;
begin
  LogEntry('RevealShortcutInExplorer');
  Path := ShortcutPath;
  if Path = '' then
    Path := ResolveFirstCreatedShortcutPath;
  WriteInstallerLog('User requested the created shortcut (reveal: ' + Path + ')');

  if (Path <> '') and FileExists(Path) then
  begin
    // "/select,<file>" opens the containing folder and highlights the file.
    if ShellExec('open', 'explorer.exe', '/select,"' + Path + '"', '',
      SW_SHOWNORMAL, ewNoWait, ResultCode) then
    begin
      LogExit('RevealShortcutInExplorer');
      exit;
    end;
    LogWarn('RevealShortcutInExplorer: ShellExec explorer /select failed');
  end
  else
    LogWarn('RevealShortcutInExplorer: shortcut not found at "' + Path + '"');

  // Fallback: at least show the folder that holds the shortcut, so the user can
  // still find it on the Desktop instead of getting an error.
  if Path <> '' then
    FolderPath := ExtractFileDir(Path)
  else
    FolderPath := GetInteractiveDesktop;
  if (FolderPath = '') or (not DirExists(FolderPath)) then
  begin
    MsgBox('The shortcut could not be found at:' + #13#10#13#10 + Path,
      mbError, MB_OK);
    LogExit('RevealShortcutInExplorer');
    exit;
  end;
  if not ShellExec('open', 'explorer.exe', '"' + FolderPath + '"', '',
    SW_SHOWNORMAL, ewNoWait, ResultCode) then
  begin
    LogWarn('RevealShortcutInExplorer: ShellExec explorer on folder failed');
    MsgBox('Failed to open Windows Explorer at:' + #13#10#13#10 + FolderPath,
      mbError, MB_OK);
  end;
  LogExit('RevealShortcutInExplorer');
end;

// Finish-page link handler: opens the first created shortcut with the file
// highlighted (thin wrapper so the shared reveal logic stays reusable).
procedure OnFinishShortcutLinkClick(Sender: TObject);
begin
  RevealShortcutInExplorer('');
end;

procedure CreateRDPShortcut(const UserName, Password, CreationSource: string);
var
  ResultCode: Integer;
  RDPPath: string;
  EncPath: string;
  ScriptPath: string;
  RunnerPath: string;
  RunnerScript: string;
  PowerShellScript: string;
  OpTick: Cardinal;
  FileSizeStr: string;
begin
  LogEntry('CreateRDPShortcut');
  OpTick := GetTickCount;
  RDPPath := GetShortcutPathForUser(UserName);
  ScriptPath := TempFile('create_rdp_' + UserName + '.ps1');
  LogDebug('CreateRDPShortcut: RDPPath=''' + RDPPath + ''' CreationSource=' + CreationSource);

  if PASSWORD_PIPELINE_DIAG <> 0 then
  begin
    LogSectionHeader('PASSWORD PIPELINE DEBUG');
    LogKeyValue('User', UserName);
    LogKeyValue('Creation Source', CreationSource);
    LogPasswordPipeline('SHORTCUT_INPUT', UserName, Password);
  end;

  LogDebug('CreateRDPShortcut: Creating RDP file at ' + RDPPath);

  // Remove any existing shortcut so we always overwrite with the new one
  if FileExists(RDPPath) then
  begin
    LogDebug('CreateRDPShortcut: Deleting existing RDP file');
    DeleteFile(RDPPath);
  end;

  // Encrypt the password
  LogDebug('CreateRDPShortcut: Encrypting password for user ' + UserName);
  EncPath := EncryptPasswordToFile(Password, UserName);
  if EncPath <> '' then
    LogEncryptedFileSummary('AFTER_ENCRYPT', EncPath);

  // Direct write path avoids PowerShell hangs in shortcut generation.
  if WriteRDPFileDirect(UserName, RDPPath, EncPath) then
  begin
    LogDebug('CreateRDPShortcut: Direct write succeeded, signing...');

    // Verify the RDP file exists and log its size for diagnostics
    if FileExists(RDPPath) then
    begin
      // WinGetFileSize uses CreateFileW/GetFileSize directly.
      FileSizeStr := IntToStr(WinGetFileSize(RDPPath));
      LogDebug('CreateRDPShortcut: RDP file verified: ' + RDPPath + ' size=' + FileSizeStr + ' bytes');
    end
    else
      LogWarn('CreateRDPShortcut: RDP file NOT FOUND after direct write: ' + RDPPath);

    SignRdpFile(RDPPath);
    RecordCreatedShortcut(RDPPath);
    SecureCleanupTempFiles(UserName);
    LogInfo('CreateRDPShortcut: Completed for ' + UserName + ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
    LogExit('CreateRDPShortcut');
    exit;
  end
  else
  begin
    LogWarn('CreateRDPShortcut: Direct write failed, falling back to PowerShell script path');
  end;

  // Generate and execute PowerShell script
  LogDebug('CreateRDPShortcut: Generating RDP PowerShell script');
  PowerShellScript := GenerateRDPPowerShellScript(UserName, RDPPath, EncPath);
  SaveStringToFile(ScriptPath, PowerShellScript, False);
  LogDebug('CreateRDPShortcut: Script saved to ' + ScriptPath);
  
  RunnerPath := TempFile('run_create_rdp_' + UserName + '.ps1');
  RunnerScript :=
    'param([string]$TargetScript, [string]$EncPath, [int]$TimeoutSec)' + #13#10 +
    'try {' + #13#10 +
    '  $sb = {' + #13#10 +
    '    param([string]$TS, [string]$EP)' + #13#10 +
    '    & $TS -EncPath $EP' + #13#10 +
    '  }' + #13#10 +
    '  $job = Start-Job -ScriptBlock $sb -ArgumentList $TargetScript, $EncPath' + #13#10 +
    '  if (Wait-Job -Job $job -Timeout $TimeoutSec) {' + #13#10 +
    '    Receive-Job -Job $job -ErrorAction SilentlyContinue | Out-Null' + #13#10 +
    '    Remove-Job -Job $job -Force -ErrorAction SilentlyContinue | Out-Null' + #13#10 +
    '    exit 0' + #13#10 +
    '  } else {' + #13#10 +
    '    Stop-Job -Job $job -Force -ErrorAction SilentlyContinue | Out-Null' + #13#10 +
    '    Remove-Job -Job $job -Force -ErrorAction SilentlyContinue | Out-Null' + #13#10 +
    '    exit 124' + #13#10 +
    '  }' + #13#10 +
    '} catch {' + #13#10 +
    '  exit 1' + #13#10 +
    '}';
  SaveStringToFile(RunnerPath, RunnerScript, False);
  LogDebug('CreateRDPShortcut: Executing PowerShell script with timeout wrapper');
  // The runner enforces its own 30s job timeout; the installer-side watchdog is
  // the outer safety net in case PowerShell never even gets that far.
  if not RunPSFileTimed(RunnerPath,
    BuildPSNamedParam('TargetScript', ScriptPath) + ' ' + BuildPSNamedParam('EncPath', EncPath) + ' -TimeoutSec 30',
    'CreateRDPShortcut', PS_TIMEOUT_SCRIPT, ResultCode) then
    LogWarn('CreateRDPShortcut: the RDP-file PowerShell runner was terminated by the watchdog');
  LogDebug('CreateRDPShortcut: Wrapped PowerShell script exit code=' + IntToStr(ResultCode));
  ImportAndDeleteTempFile(RunnerPath, 'CreateRDPShortcut runner script');
  
  if ResultCode <> 0 then
  begin
    LogWarn('RDP file creation failed with exit code=' + IntToStr(ResultCode));
  end
  else
  begin
    LogDebug('CreateRDPShortcut: RDP file created successfully via PowerShell, signing...');

    // Verify the RDP file exists and log its size for diagnostics
    if FileExists(RDPPath) then
    begin
      FileSizeStr := IntToStr(WinGetFileSize(RDPPath));
      LogDebug('CreateRDPShortcut: RDP file verified after PS: ' + RDPPath + ' size=' + FileSizeStr + ' bytes');
    end
    else
      LogWarn('CreateRDPShortcut: RDP file NOT FOUND after PS creation: ' + RDPPath);

    SignRdpFile(RDPPath);
    RecordCreatedShortcut(RDPPath);
  end;

  LogDebug('CreateRDPShortcut: Cleaning up temporary files');
  SecureCleanupTempFiles(UserName);
  LogInfo('CreateRDPShortcut: Completed for ' + UserName + ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  LogExit('CreateRDPShortcut');
end;

procedure ClearPasswordsFromMemory;
begin
  LogEntry('ClearPasswordsFromMemory');
  if Assigned(UsersList) then
  begin
    LogDebug('ClearPasswordsFromMemory: clearing ' + IntToStr(UsersList.Count) + ' entries');
    UsersList.Clear;
  end;
  LogExit('ClearPasswordsFromMemory');
end;

procedure CreateRDPUsers;
var
  i: Integer;
  UserInfo: string;
  UserName: string;
  Password: string;
  StartTick: Cardinal;
  UserStartTick: Cardinal;
  NetRc: Integer;
  UserCreatePath: string;
  CredentialMatchesEnteredPassword: Boolean;
  ValidationError: string;
  FailureReason: string;
  CreateErr: string;
  GroupErr: string;
  TempPw: string;
  AccountRemoved: Boolean;
  NetCreateRc: Integer;
  AccountPreExisted: Boolean;
  CreatedInThisRun: Boolean;
  StageTick: Cardinal;
  AuthOk: Boolean;      // account is a member of the RDP authorisation group
  RightOk: Boolean;     // account itself holds SeRemoteInteractiveLogonRight
  WantAdmin: Boolean;   // the user ticked "Make this account an Administrator"
begin
  LogEntry('CreateRDPUsers');
  // Make sure the one-shot capability probe has run (it also runs during
  // InitializeWizard; this is a safety net for other entry points).
  if not CapabilityProbeDone then
    LogCapabilityProbe;

  // Group names were already resolved from the well-known SIDs by the probe using
  // pure .NET SID translation, which does not need the LocalAccounts cmdlets.
  // Only fall back to the PowerShell translate helper if the probe could not.
  if GroupAdministratorsName = '' then
    GroupAdministratorsName := GetLocalizedGroupName(SID_ADMINISTRATORS, GROUP_ADMINISTRATORS);
  if GroupRDPUsersName = '' then
    GroupRDPUsersName := GetLocalizedGroupName(SID_RDP_USERS, GROUP_RDP_USERS);
  LogDebug('CreateRDPUsers: Administrators group=' + GroupAdministratorsName +
    ' | Remote Desktop Users group=' + GroupRDPUsersName +
    ' | RDP group present=' + BoolToStr(RDPGroupPresent) + ' (known=' + BoolToStr(RDPGroupPresenceKnown) + ')' +
    ' | RDP group name-only=' + BoolToStr(RDPGroupNameOnly) + ' (sid=' + RDPGroupNameOnlySid + ')' +
    ' | LocalAccounts available=' + BoolToStr(LocalAccountsModuleAvailable));
  if RDPGroupPresenceKnown and (not RDPGroupPresent) then
    WriteInstallerLog('INFO: Remote Desktop Users group is absent on this edition; new users are authorised for RDP through the "' +
      GROUP_RDP_AUTH + '" group and their own logon right (NOT through ' + GroupAdministratorsName + ')');
  if RDPGroupNameOnly then
    WriteInstallerLog('INFO: Remote Desktop Users group is not the built-in group (sid=' + RDPGroupNameOnlySid +
      '); membership will be added to "' + GroupRDPUsersName + '" by name');
  
  // Start overall watchdog timer
  StartTick := GetTickCount;
  // Clear the ADSI stage trace left by any previous installer run, so the trace
  // written during this run contains only this run's account operations.
  ResetAccountStageTrace;
  LogInfo('Starting CreateRDPUsers for ' + IntToStr(UsersList.Count) + ' users | Timeout=' + IntToStr(USERS_OVERALL_TIMEOUT) + 'ms');

  // Simulation toggle: inject a fake failure so the Finish-page error dialog
  // (with its Install Log / Bug report links) can be tested without creating
  // or breaking any real account. No user processing happens in this mode.
  if SIM_SCENARIO_USER_CREATE_FAIL <> 0 then
  begin
    LogSim('User creation fails (fake failure injected for dialog testing)');
    UserCreateFailures.Add('SimUser|SIMULATION: the account could not be set up completely');
    LogError('ERROR: User SimUser was NOT set up correctly (SIMULATION)');
    LogError('CreateRDPUsers finished with ' + IntToStr(UserCreateFailures.Count) + ' failed account(s) and ' +
      IntToStr(CreatedUsersList.Count) + ' verified account(s)');
    LogExit('CreateRDPUsers');
    exit;
  end;
  
  for i := 0 to UsersList.Count - 1 do
  begin
    UserStartTick := GetTickCount;
    LogDebug('CreateRDPUsers: Processing user ' + IntToStr(i+1) + '/' + IntToStr(UsersList.Count) +
      ' | overall elapsed=' + IntToStr(GetTickCount - StartTick) + 'ms of ' +
      IntToStr(USERS_OVERALL_TIMEOUT) + 'ms budget');
    // Check overall timeout
    if (GetTickCount - StartTick) > USERS_OVERALL_TIMEOUT then
    begin
      LogError('CreateRDPUsers overall timeout reached after ' + IntToStr(GetTickCount - StartTick) + ' ms; aborting remaining users');
      break;
    end;

    UserInfo := UsersList[i];
    ParseUserEntry(UserInfo, UserName, Password);

    ValidationError := IsValidUsername(UserName);
    if ValidationError <> '' then
    begin
      LogError('Skipping user due to invalid username input: ' + ValidationError + ' | User=' + UserName);
      continue;
    end;
    ValidationError := IsValidPassword(Password);
    if ValidationError <> '' then
    begin
      LogError('Skipping user due to invalid password input: ' + ValidationError + ' | User=' + UserName);
      continue;
    end;

    StatusOverlay.Caption := 'Creating user account (' + IntToStr(i + 1) + ' of ' + IntToStr(UsersList.Count) + '): ' + UserName;
    LogDebug('Creating user: ' + UserName + ' (user ' + IntToStr(i+1) + '/' + IntToStr(UsersList.Count) + ')');
    // Register the live password with the logger so it can never be written to the
    // install log, even if a child process echoes it back inside an error message
    // or a stack trace. Cleared again as soon as this user is finished.
    RegisterLoggerSecret(Password);
    UserCreatePath := 'ADSI';
    LogPasswordPipeline('CREATE_FLOW_INPUT', UserName, Password);
    FailureReason := '';
    AccountRemoved := False;

    // PRIMARY PATH: create (or reset) the account through the WinNT ADSI provider.
    // ADSI does not depend on Microsoft.PowerShell.LocalAccounts (Get-LocalUser /
    // New-LocalUser), which is missing on a growing number of Windows builds, and it
    // avoids every cmd.exe quoting trap - making it the most reliable path here.
    CreateErr := '';
    CreatedInThisRun := False;
    AccountPreExisted := False;
    StageTick := GetTickCount;
    WriteInstallerLog('STEP CreateRDPUsers[' + UserName + ']: ADSI create/reset starting');
    if CreateLocalUserViaADSI(UserName, Password, CreateErr) then
    begin
      CreatedInThisRun := True;
      LogInfo('User account created/reset via ADSI for ' + UserName + ' [stage ' + IntToStr(GetTickCount - StageTick) + 'ms]')
    end
    else
    begin
      WriteInstallerLog('STEP CreateRDPUsers[' + UserName + ']: ADSI create/reset FAILED after ' +
        IntToStr(GetTickCount - StageTick) + 'ms; falling back to net.exe');
      WriteInstallerLog('WARNING: ADSI user creation failed for ' + UserName + ' (' + CreateErr + '); falling back to net.exe');
      UserCreatePath := 'NET';

      // An account that already exists when the fallback starts was created by the
      // ADSI step just before the watchdog killed it: the wizard refuses to continue
      // when the name exists, so it cannot be a pre-existing account. Field log
      // 20261225-184105 is exactly this case - the ADSI child timed out at 90s, then
      // "net user /add" returned 2 / "The account already exists" while the entered
      // password authenticated. That must be treated as success, not as a failure.
      AccountPreExisted := UserExistsLocal(UserName);
      if AccountPreExisted then
        WriteInstallerLog('INFO: account ' + UserName + ' exists after the ADSI step; the net.exe fallback will only reset its password');

      // Set system-wide maximum password age to unlimited so that already issued
      // passwords do not expire. With /expires:never below the account itself also
      // stays valid indefinitely.
      RunNetHiddenCapture('accounts /maxpwage:unlimited', 'maxpwage_' + UserName);

      // Two-step net.exe creation. Step 1 uses a RANDOM throwaway password so that
      // the >14 character LM confirmation prompt is avoided and no known-password
      // account can ever be left behind if this run is interrupted between steps.
      TempPw := GenerateRandomPassword;
      RegisterLoggerSecret(TempPw);
      NetCreateRc := RunNetHiddenCapture('user ' + QuoteExeArg(UserName) + ' ' + QuoteExeArg(TempPw) + ' /add /fullname:' + QuoteExeArg(UserName) + ' /expires:never', 'create_' + UserName);
      if NetCreateRc = 0 then
      begin
        CreatedInThisRun := True;
        AccountPreExisted := False;
      end
      else if NetCreateRc = 2 then
      begin
        // NERR_UserExists = 2 ("NET HELPMSG 2224: The account already exists").
        // Not a creation failure: the ADSI step created the account and only the
        // watchdog kill prevented it from reporting that. Treat it as created and
        // fall through to the password set so the account matches the input.
        AccountPreExisted := True;
        WriteInstallerLog('INFO: net user /add reported that ' + UserName +
          ' already exists (exit=' + IntToStr(NetCreateRc) +
          '); the account is treated as created by the ADSI step');
      end
      else if AccountPreExisted then
      begin
        // Non-zero exit for an account that already existed before this net.exe
        // attempt: never report it as a creation failure.
        WriteInstallerLog('INFO: net user /add for the existing account ' + UserName +
          ' returned exit=' + IntToStr(NetCreateRc) + '; continuing with the password set');
      end
      else if UserExistsLocal(UserName) then
      begin
        // Last chance to detect a partially successful ADSI run whose exit code was
        // not 2 (localised net.exe output still returns 2, but a wrapper or group
        // policy can surface another code).
        AccountPreExisted := True;
        WriteInstallerLog('INFO: ' + UserName + ' exists after net user /add returned exit=' +
          IntToStr(NetCreateRc) + '; treating it as created by the ADSI step');
      end
      else
        FailureReason := 'net.exe could not create the local account';

      if FailureReason = '' then
      begin
        NetRc := RunNetHiddenCapture('user ' + QuoteExeArg(UserName) + ' ' + QuoteExeArg(Password), 'setpwd_' + UserName);
        if NetRc = 0 then
        begin
          // Make the account usable even when the ADSI step died midway: ADSI sets
          // the enable flag and the non-expiring flag in separate SetInfo calls, so
          // an interrupted script can leave the account disabled. Re-assert both
          // through the net.exe path that is proven to work on this machine.
          RunNetHiddenCapture('user ' + QuoteExeArg(UserName) + ' /active:yes', 'active_' + UserName);
          RunNetHiddenCapture('user ' + QuoteExeArg(UserName) + ' /expires:never', 'expires_' + UserName);
        end
        else
        begin
          FailureReason := 'the account password could not be applied';
          WriteInstallerLog('WARNING: NET user password set failed for ' + UserName + '; removing the partial account');
          // Only remove an account this run created. An account that existed
          // before the installer touched it belongs to the user and must never be
          // deleted by us; it is only reported.
          if CreatedInThisRun then
          begin
            NetRc := RunNetHiddenCapture('user ' + QuoteExeArg(UserName) + ' /delete', 'del_' + UserName);
            if (NetRc <> 0) or UserExistsLocal(UserName) then
            begin
              WriteInstallerLog('ERROR: NET user delete did not remove ' + UserName + '; trying an ADSI deletion');
              if not DeleteLocalUserViaADSI(UserName, CreateErr) then
              begin
                FailureReason := 'the partial account could not be removed';
                DisableLocalUserAccount(UserName);
              end;
            end;
          end
          else
            WriteInstallerLog('WARNING: ' + UserName + ' existed before the net.exe fallback and was left untouched');
        end;
      end;
    end;

    // Verify the credential BEFORE group membership or a shortcut is created, so a
    // shortcut can never point at a password that does not work.
    StageTick := GetTickCount;
    CredentialMatchesEnteredPassword := ValidateLocalCredential(UserName, Password);
    WriteInstallerLog('PASSWORD_DIAG [POST_CREATE_CREDENTIAL_TEST] user=' + UserName +
      ' | method=' + UserCreatePath +
      ' | enteredPasswordValid=' + BoolToStr(CredentialMatchesEnteredPassword) +
      ' | [stage ' + IntToStr(GetTickCount - StageTick) + 'ms]');

    // A create-step failure flag must never outlive a successful credential check:
    // when the entered password authenticates the account is real and usable, so a
    // stale reason (for example "net.exe could not create the local account" after
    // an ADSI step that created the account and was killed by the watchdog) would
    // report a working account as failed and skip its shortcut.
    if CredentialMatchesEnteredPassword and (FailureReason <> '') then
    begin
      WriteInstallerLog('INFO: clearing create-step failure "' + FailureReason + '" for ' + UserName +
        ' because the entered password authenticates the account');
      FailureReason := '';
    end;
    if not CredentialMatchesEnteredPassword then
    begin
      WriteInstallerLog('ERROR: Credential validation failed immediately after user creation for ' + UserName + ' (method=' + UserCreatePath + ')');
      if FailureReason = '' then
        FailureReason := 'the password set on the account was not accepted';

      // Never leave an account behind that might be holding a temporary password.
      // Deletion is verified; if that fails the account is disabled instead.
      if UserExistsLocal(UserName) then
      begin
        WriteInstallerLog('WARNING: Removing the unusable account ' + UserName);
        if DeleteLocalUserViaADSI(UserName, CreateErr) then
        begin
          WriteInstallerLog('WARNING: Account ' + UserName + ' was removed because its password could not be applied');
          FailureReason := FailureReason + ' (the unusable account was removed)';
        end
        else
        begin
          WriteInstallerLog('ERROR: Could not remove account ' + UserName + ' (' + CreateErr + '); disabling it instead');
          DisableLocalUserAccount(UserName);
          FailureReason := FailureReason + ' (the leftover account was disabled, but it still exists)';
        end;
      end;
    end;

    if CredentialMatchesEnteredPassword then
    begin
      // --- RDP authorisation: the authorisation group ---------------------------
      // What authorises a Remote Desktop logon is SeRemoteInteractiveLogonRight,
      // carried by the group EnsureRdpAuthorisationGroup resolved: the built-in
      // Remote Desktop Users group where the edition has it, and the installer's
      // own group on Windows Home. Administrators membership is NO LONGER part of
      // the authorisation - it is applied further down only when the user ticked
      // "Make this account an Administrator", which is off by default.
      AuthOk := False;
      StageTick := GetTickCount;
      if AccountRemoved then
        WriteInstallerLog('INFO: authorisation group membership skipped for ' + UserName + ' (the account was removed)')
      else if not EnsureRdpAuthorisationGroup then
        WriteInstallerLog('WARNING: no RDP authorisation group is available on this machine; ' + UserName +
          ' will be authorised by its own logon right only')
      else
      begin
        WriteInstallerLog('STEP CreateRDPUsers[' + UserName + ']: authorisation group membership starting (group="' +
          RdpAuthGroupName + '", sid=' + RdpAuthGroupSid + ')');
        GroupErr := '';
        if AddUserToGroupViaADSI(RdpAuthGroupSid, RdpAuthGroupName, UserName, GroupErr) then
        begin
          AuthOk := True;
          LogInfo('User ' + UserName + ' added to group ' + RdpAuthGroupName +
            ' [stage ' + IntToStr(GetTickCount - StageTick) + 'ms]')
        end
        else
          LogWarn('WARNING: Could not add ' + UserName + ' to ' + RdpAuthGroupName + ': ' + GroupErr +
            ' (the per-account logon right below is the fallback) [stage ' + IntToStr(GetTickCount - StageTick) + 'ms]');
      end;

      // --- Interactive logon right (BUILTIN\Users) ------------------------------
      // A new remote session is an interactive logon, so it needs
      // SeInteractiveLogonRight as well as the Remote Desktop right. An account
      // created through ADSI is in no group at all, so this is what makes a
      // standard user able to connect at all - see EnsureInteractiveLogonGroup.
      if not AccountRemoved then
        EnsureInteractiveLogonGroup(UserName);

      // --- LSA remote-interactive logon right ---------------------------------
      // Group membership is necessary but NOT sufficient: the LSA enforces
      // SeRemoteInteractiveLogonRight independently, and an explicit
      // SeDenyRemoteInteractiveLogonRight (policy-hardened machines) rejects
      // the session with "The connection was denied because the user account
      // is not authorized for remote login" even though every membership and
      // credential check passed. Granting the right (and clearing the Deny
      // twin) closes that gap for the account we just authorised.
      StageTick := GetTickCount;
      WriteInstallerLog('STEP CreateRDPUsers[' + UserName + ']: granting SeRemoteInteractiveLogonRight');
      RightOk := GrantRdpLogonRight(UserName);
      WriteInstallerLog('STEP CreateRDPUsers[' + UserName + ']: logon right stage finished [stage ' +
        IntToStr(GetTickCount - StageTick) + 'ms] (granted=' + BoolToStr(RightOk) + ')');

      // --- No authorisation at all: contain the account ------------------------
      // With Administrators membership out of the picture a missing logon right
      // means the account simply cannot connect, so it must not be left behind
      // holding a password its creator knows.
      if (not RightOk) and (not AuthOk) and (not AccountRemoved) then
      begin
        LogError('ERROR: ' + UserName + ' is authorised for Remote Desktop by neither the ' +
          RdpAuthGroupName + ' group nor a logon right');
        if FailureReason = '' then
          FailureReason := 'the account could not be authorised for Remote Desktop access';
        if UserExistsLocal(UserName) then
        begin
          WriteInstallerLog('WARNING: Removing the unauthorised account ' + UserName + ' (known password, no RDP authorisation)');
          if DeleteLocalUserViaADSI(UserName, CreateErr) then
          begin
            AccountRemoved := True;
            FailureReason := FailureReason + ' (the unauthorised account was removed)';
            WriteInstallerLog('WARNING: Account ' + UserName + ' was removed because RDP authorisation could not be established');
          end
          else
          begin
            WriteInstallerLog('ERROR: Could not remove account ' + UserName + ' (' + CreateErr + '); disabling it instead');
            DisableLocalUserAccount(UserName);
            FailureReason := FailureReason + ' (the leftover account was disabled, but it still exists)';
          end;
        end;
      end;

      // --- Administrators: only when the user asked for it ---------------------
      // Off by default: a remote account needs the logon right to connect and
      // nothing more, and an administrator can change anything on this PC.
      WantAdmin := UserEntryWantsAdmin(UserInfo);
      if AccountRemoved then
        WriteInstallerLog('INFO: Administrators membership skipped for ' + UserName + ' (the account was removed)')
      else if not WantAdmin then
        WriteInstallerLog('INFO: ' + UserName + ' is a standard account; Administrators membership was not requested ' +
          '(Remote Desktop access comes from "' + RdpAuthGroupName + '")')
      else
      begin
        StageTick := GetTickCount;
        WriteInstallerLog('STEP CreateRDPUsers[' + UserName + ']: Administrators membership starting (group="' +
          GroupAdministratorsName + '", requested on the user page)');
        GroupErr := '';
        if AddUserToGroupViaADSI(SID_ADMINISTRATORS, GroupAdministratorsName, UserName, GroupErr) then
          LogInfo('User ' + UserName + ' added to group ' + GroupAdministratorsName + ' (requested)' +
            ' [stage ' + IntToStr(GetTickCount - StageTick) + 'ms]')
        else
        begin
          WriteInstallerLog('WARNING: Administrators membership FAILED for ' + UserName + ' after ' +
            IntToStr(GetTickCount - StageTick) + 'ms: ' + GroupErr);
          LogWarn('WARNING: Could not add ' + UserName + ' to ' + GroupAdministratorsName + ': ' + GroupErr +
            ' (the account keeps Remote Desktop access through "' + RdpAuthGroupName + '")');
        end;
      end;

      // --- RDP shortcut: created only for an account that is verified usable ----
      if FailureReason = '' then
      begin
        // Stage markers make it obvious from the log which phase of a user's setup
        // the installer was in - the original field log simply stopped with no
        // indication that the certificate/signing step was the one hanging.
        WriteInstallerLog('STEP CreateRDPUsers: shortcut phase starting for ' + UserName +
          ' | elapsed=' + IntToStr(GetTickCount - UserStartTick) + 'ms');
        CreateRDPShortcut(UserName, Password, UserCreatePath);
        WriteInstallerLog('STEP CreateRDPUsers: shortcut phase finished for ' + UserName +
          ' | elapsed=' + IntToStr(GetTickCount - UserStartTick) + 'ms');
        LogDebug('Created shortcut for ' + UserName + ' [DURATION:' + IntToStr(GetTickCount - UserStartTick) + 'ms]');
      end
      else
        WriteInstallerLog('INFO: No RDP shortcut was created for ' + UserName + ' because the account is not usable for RDP');
    end
    else
      WriteInstallerLog('INFO: Group membership and shortcut creation were skipped for ' + UserName + ' because its credential could not be verified');

    // Record the outcome so the finish page reports reality instead of intent.
    // Only accounts that were both created and verified are reported as successful.
    if (FailureReason = '') and CredentialMatchesEnteredPassword then
    begin
      CreatedUsersList.Add(UserName);
      LogInfo('User ' + UserName + ' created, verified and authorised successfully');
    end
    else
    begin
      if FailureReason = '' then
        FailureReason := 'the account could not be set up completely';
      UserCreateFailures.Add(UserName + '|' + FailureReason);
      LogError('ERROR: User ' + UserName + ' was NOT set up correctly: ' + FailureReason +
        ' [createPath=' + UserCreatePath + ' | credentialValid=' + BoolToStr(CredentialMatchesEnteredPassword) +
        ' | accountPreExisted=' + BoolToStr(AccountPreExisted) +
        ' | createdInThisRun=' + BoolToStr(CreatedInThisRun) +
        ' | adsiHang=' + BoolToStr(AdsiHangDetected) + ']');
      // Preserve the ADSI stage trace for the bug report even when no watchdog
      // timeout fired: it is the record of where each ADSI call actually stuck.
      DumpAccountStageTrace('user ' + UserName + ' failed');
    end;
    ClearLoggerSecrets;

    if (GetTickCount - UserStartTick) > PER_USER_TIMEOUT then
      LogWarn('CreateRDPUsers per-user time exceeded ' + IntToStr(PER_USER_TIMEOUT) + ' ms for ' + UserName);
  end;

  if UserCreateFailures.Count > 0 then
    LogError('CreateRDPUsers finished with ' + IntToStr(UserCreateFailures.Count) + ' failed account(s) and ' +
      IntToStr(CreatedUsersList.Count) + ' verified account(s)')
  else
    LogInfo('CreateRDPUsers completed: ' + IntToStr(CreatedUsersList.Count) + ' account(s) created and verified');
  LogInfo('CreateRDPUsers processed ' + IntToStr(UsersList.Count) + ' users [DURATION:' + IntToStr(GetTickCount - StartTick) + 'ms]');
  LogExit('CreateRDPUsers');
end;

procedure CreateShortcutsForExistingUsers;
var
  i: Integer;
  Entry: string;
  UserName: string;
  Password: string;
  StartTick: Cardinal;
  UserStartTick: Cardinal;
begin
  LogEntry('CreateShortcutsForExistingUsers');
  StartTick := GetTickCount;
  LogInfo('Starting CreateShortcutsForExistingUsers for ' + IntToStr(ShortcutsList.Count) + ' entries');

  // Log summary of shortcut entries (masked) for diagnostics
  LogDebug('CreateShortcutsForExistingUsers: ShortcutsList entries:');
  for i := 0 to ShortcutsList.Count - 1 do
    LogDebug('  [' + IntToStr(i) + '] ' + MaskPasswordInEntry(ShortcutsList[i]));

  // Log desktop info for shortcut path resolution
  LogDebug('CreateShortcutsForExistingUsers: Desktop path=' + GetInteractiveDesktop +
    ' | user desktop exists=' + BoolToStr(DirExists(GetInteractiveDesktop)));

  for i := 0 to ShortcutsList.Count - 1 do
  begin
    UserStartTick := GetTickCount;
    LogDebug('CreateShortcutsForExistingUsers: Processing entry ' + IntToStr(i+1) + '/' + IntToStr(ShortcutsList.Count));
    if (GetTickCount - StartTick) > USERS_OVERALL_TIMEOUT then
    begin
      LogError('CreateShortcutsForExistingUsers overall timeout reached after ' + IntToStr(GetTickCount - StartTick) + ' ms; aborting remaining shortcuts');
      break;
    end;
    Entry := ShortcutsList[i];
    ParseUserEntry(Entry, UserName, Password);
    // Register the live password so it can never reach the log file, and clear it
    // again at the end of this iteration.
    RegisterLoggerSecret(Password);
    LogDebug('CreateShortcutsForExistingUsers: User=' + UserName + ' hasPassword=' + BoolToStr(Password <> ''));

    StatusOverlay.Caption := 'Creating RDP shortcut (' + IntToStr(i + 1) + ' of ' + IntToStr(ShortcutsList.Count) + '): ' + UserName;

    // Only build a shortcut whose embedded password is known to work: a shortcut
    // pointing at a credential that does not match the account is a trap for the
    // end user. Runs when a password was supplied for this entry.
    if (Password <> '') and (not ValidateLocalCredential(UserName, Password)) then
    begin
      WriteInstallerLog('ERROR: Skipping shortcut for ' + UserName + ' because the supplied password was not accepted');
      UserCreateFailures.Add(UserName + '|the supplied password was not accepted, so no shortcut was created');
    end
    else
    begin
      // The LSA remote-interactive logon right is enforced independently of
      // group membership; existing accounts on a hardened machine can hold an
      // explicit Deny that produces "The connection was denied because the
      // user account is not authorized for remote login". AuthoriseExistingAccount
      // also puts the account in the authorisation group, which keeps the
      // existing-users flow at parity with the create-new-user flow.
      AuthoriseExistingAccount(UserName);

      // Create RDP shortcut using helper function
      CreateRDPShortcut(UserName, Password, 'EXISTING_USER');
      LogDebug('Created shortcut for ' + UserName + ' [DURATION:' + IntToStr(GetTickCount - UserStartTick) + 'ms]');
    end;

    if (GetTickCount - UserStartTick) > PER_USER_TIMEOUT then
      LogWarn('CreateShortcutsForExistingUsers per-user time exceeded ' + IntToStr(PER_USER_TIMEOUT) + ' ms for ' + UserName);

    ClearLoggerSecrets;
  end;
  LogInfo('CreateShortcutsForExistingUsers completed: ' + IntToStr(ShortcutsList.Count) + ' shortcuts [DURATION:' + IntToStr(GetTickCount - StartTick) + 'ms]');
  LogExit('CreateShortcutsForExistingUsers');
end;

// Helper functions to display and update step-by-step progress on Installing page
procedure SetStepPending(L: TLabel; const Text: string);
begin
  LogDebug('SetStepPending: ' + Text);
  if Assigned(L) then
  begin
    L.Caption := '>> ' + Text;
    L.Font.Color := clGray;
    L.Font.Style := [];
    L.Visible := True;
  end;
end;

procedure SetStepInProgress(L: TLabel; const Text: string);
begin
  LogDebug('SetStepInProgress: ' + Text);
  if Assigned(L) then
  begin
    L.Caption := '>>> ' + Text;
    if IsDarkColor(WizardForm.Color) then
      L.Font.Color := clWhite
    else
      L.Font.Color := clBlack;
    L.Font.Style := [fsBold];
    L.Visible := True;
  end;
end;

procedure SetStepDone(L: TLabel; const Text: string);
begin
  LogDebug('SetStepDone: ' + Text);
  if Assigned(L) then
  begin
    L.Caption := '[x] ' + Text;
    L.ParentFont := False;
    L.StyleElements := L.StyleElements - [seFont];
    L.Font.Color := RGBToColor(0, 200, 0);
    // Advance determinate progress bar
    if StepsTotal > 0 then
    begin
      StepsDone := StepsDone + 1;
      if StepsDone > StepsTotal then StepsDone := StepsTotal;
      WizardForm.ProgressGauge.Position := StepsDone;
      LogDebug('Progress: ' + IntToStr(StepsDone) + '/' + IntToStr(StepsTotal) + ' (' + IntToStr(StepsDone * 100 div StepsTotal) + '%) - ' + Text);
    end;
    L.Font.Style := [];
    L.Visible := True;
  end;
end;

function CreateStepLabel(Parent: TWinControl; LeftPos, TopPos, WidthVal: Integer): TLabel;
var
  L: TLabel;
begin
  L := TLabel.Create(WizardForm);
  L.Parent := Parent;
  L.Left := LeftPos;
  L.Top := TopPos;
  L.Width := WidthVal;
  L.AutoSize := False;
  L.Transparent := True;
  L.WordWrap := True;
  L.Visible := False;
  Result := L;
end;

// Hide all step labels before laying out the ones relevant to the selected mode
procedure HideAllStepLabels;
begin
  if Assigned(StepStopSvc) then StepStopSvc.Visible := False;
  if Assigned(StepEnsureVC) then StepEnsureVC.Visible := False;
  if Assigned(StepInstallTermWrap) then StepInstallTermWrap.Visible := False;
  if Assigned(StepConfigureService) then StepConfigureService.Visible := False;
  if Assigned(StepCreateUsers) then StepCreateUsers.Visible := False;
  if Assigned(StepCreateShortcuts) then StepCreateShortcuts.Visible := False;
  if Assigned(StepPreTrust) then StepPreTrust.Visible := False;
  if Assigned(StepStartSvc) then StepStartSvc.Visible := False;
  if Assigned(StepCheckRDP) then StepCheckRDP.Visible := False;
  if Assigned(StepUninstallTermWrap) then StepUninstallTermWrap.Visible := False;
  if Assigned(StepRemoveFolder) then StepRemoveFolder.Visible := False;
  if Assigned(StepQuickFixes) then StepQuickFixes.Visible := False;
  if Assigned(StepShowRDPInfo) then StepShowRDPInfo.Visible := False;
end;

// Begin a fresh layout pass for the steps list
procedure BeginStepLayout;
begin
  HideAllStepLabels;
  StepNextTop := StepTopBase;
end;

// Add a pending step label at the next position and counts it for the progress bar
procedure AddStepPendingLabel(L: TLabel; const Text: string);
begin
  if Assigned(L) then
  begin
    L.Left := StepLeftPos;
    L.Top := StepNextTop;
    L.Width := StepWidthVal;
    SetStepPending(L, Text);
    StepNextTop := StepNextTop + ScaleY(16);
    StepsTotal := StepsTotal + 1;
    WizardForm.ProgressGauge.Max := StepsTotal;
  end;
end;

function PrepareToInstall(var NeedsRestart: Boolean): String;
begin
  // This is called before the install page shows, so we skip all blocking operations here
  // Service stop will be handled in CurStepChanged(ssInstall) after UI renders
  Result := '';
  Log('[PrepareToInstall] Skipping service operations (will be done in ssInstall step)');
end;

procedure ReadShortcutSettingsFromRdpFile(const RdpPath: string);
// Reads display/audio settings from an existing .rdp file and populates the
// shortcut settings controls.  Uses PowerShell to handle both UTF-8 and
// UTF-16 LE encodings (mstsc writes UTF-16; this installer writes UTF-8).
var
  OutPath, PSScript, ScriptPath: string;
  Lines: TStringList;
  i, EqPos: Integer;
  Key, Val, Line: string;
  ScreenMode, DesktopWidth, DesktopHeight, UseMultiMon, AudioMode, RedirectClipboard, KeyboardHook: Integer;
  DisableWallpaper, AllowFontSmooth, AllowComposition: Integer;
  DisableFullWindowDrag, DisableMenuAnims, DisableThemes: Integer;
  ResIndex, ResultCode: Integer;
begin
  LogEntry('ReadShortcutSettingsFromRdpFile');
  LogDebug('ReadShortcutSettingsFromRdpFile: path=' + RdpPath);
  if not FileExists(RdpPath) then
  begin
    LogDebug('ReadShortcutSettingsFromRdpFile: file not found, skipping');
    LogExit('ReadShortcutSettingsFromRdpFile');
    exit;
  end;

  // Use PowerShell to read the file regardless of encoding (UTF-16 LE or UTF-8)
  // and emit key=value pairs for the settings we care about.
  OutPath := TempFile('rdp_read_settings.txt');
  PSScript :=
    '$p = ''' + RdpPath + ''';' +
    '$bytes = [System.IO.File]::ReadAllBytes($p);' +
    'if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE)' +
    '  { $lines = Get-Content -Encoding Unicode $p }' +
    'else' +
    '  { $lines = Get-Content $p };' +
    '$out = @();' +
    'foreach ($l in $lines) {' +
    '  if ($l -match "^screen mode id:i:(.+)$")   { $out += "screen_mode_id="    + $Matches[1] };' +
    '  if ($l -match "^desktopwidth:i:(.+)$")      { $out += "desktopwidth="      + $Matches[1] };' +
    '  if ($l -match "^desktopheight:i:(.+)$")     { $out += "desktopheight="     + $Matches[1] };' +
    '  if ($l -match "^use multimon:i:(.+)$")      { $out += "use_multimon="      + $Matches[1] };' +
    '  if ($l -match "^audiomode:i:(.+)$")                  { $out += "audiomode="              + $Matches[1] };' +
    '  if ($l -match "^redirectclipboard:i:(.+)$")         { $out += "redirectclipboard="       + $Matches[1] };' +
    '  if ($l -match "^disable wallpaper:i:(.+)$")         { $out += "disable_wallpaper="       + $Matches[1] };' +
    '  if ($l -match "^allow font smoothing:i:(.+)$")      { $out += "allow_font_smoothing="    + $Matches[1] };' +
    '  if ($l -match "^allow desktop composition:i:(.+)$") { $out += "allow_composition="       + $Matches[1] };' +
    '  if ($l -match "^disable full window drag:i:(.+)$")  { $out += "disable_drag_contents="   + $Matches[1] };' +
    '  if ($l -match "^disable menu anims:i:(.+)$")        { $out += "disable_menu_anims="      + $Matches[1] };' +
    '  if ($l -match "^disable themes:i:(.+)$")            { $out += "disable_themes="          + $Matches[1] };' +
    '  if ($l -match "^keyboardhook:i:(.+)$")              { $out += "keyboardhook="            + $Matches[1] };' +
    '};' +
    '[System.IO.File]::WriteAllText(''' + OutPath + ''', ($out -join "`n"))';

  ScriptPath := TempFile('read_rdp_settings.ps1');
  SaveStringToFile(ScriptPath, PSScript, False);
  // Required by design: RDP files are encoding-flexible (UTF-16LE with BOM,
  // UTF-8, mixed line endings) and the settings block has to be parsed without
  // corrupting non-ASCII values. That transform is what this bounded script is
  // for; it performs no system mutation and no network access.
  RunPSFileTimed(ScriptPath, '', 'ReadShortcutSettingsFromRdpFile', PS_TIMEOUT_SCRIPT, ResultCode);
  WriteInstallerLog('ReadShortcutSettingsFromRdpFile: PS exit=' + IntToStr(ResultCode) + ' path=' + RdpPath);

  if not FileExists(OutPath) then exit;

  // Defaults (match BuildShortcutSettingsBlock initial state)
  ScreenMode := 1; DesktopWidth := DEFAULT_RDP_WIDTH; DesktopHeight := DEFAULT_RDP_HEIGHT;
  UseMultiMon := 0; AudioMode := 0; RedirectClipboard := 1; KeyboardHook := 0;
  DisableWallpaper := 1; AllowFontSmooth := 1; AllowComposition := 1;
  DisableFullWindowDrag := 0; DisableMenuAnims := 0; DisableThemes := 0;

  Lines := TStringList.Create;
  try
    Lines.LoadFromFile(OutPath);
    for i := 0 to Lines.Count - 1 do
    begin
      Line := Trim(Lines[i]);
      EqPos := Pos('=', Line);
      if EqPos = 0 then continue;
      Key := Copy(Line, 1, EqPos - 1);
      Val := Trim(Copy(Line, EqPos + 1, Length(Line)));
      if      Key = 'screen_mode_id'    then ScreenMode       := StrToIntDef(Val, 1)
      else if Key = 'desktopwidth'      then DesktopWidth     := StrToIntDef(Val, DEFAULT_RDP_WIDTH)
      else if Key = 'desktopheight'     then DesktopHeight    := StrToIntDef(Val, DEFAULT_RDP_HEIGHT)
      else if Key = 'use_multimon'      then UseMultiMon      := StrToIntDef(Val, 0)
      else if Key = 'audiomode'         then AudioMode        := StrToIntDef(Val, 0)
      else if Key = 'redirectclipboard'    then RedirectClipboard    := StrToIntDef(Val, 1)
      else if Key = 'disable_wallpaper'    then DisableWallpaper     := StrToIntDef(Val, 1)
      else if Key = 'allow_font_smoothing' then AllowFontSmooth      := StrToIntDef(Val, 1)
      else if Key = 'allow_composition'    then AllowComposition     := StrToIntDef(Val, 1)
      else if Key = 'disable_drag_contents' then DisableFullWindowDrag := StrToIntDef(Val, 0)
      else if Key = 'disable_menu_anims'   then DisableMenuAnims     := StrToIntDef(Val, 0)
      else if Key = 'disable_themes'       then DisableThemes        := StrToIntDef(Val, 0)
      else if Key = 'keyboardhook'          then KeyboardHook          := StrToIntDef(Val, 0);
    end;
  finally
    Lines.Free;
    ImportAndDeleteTempFile(OutPath, 'ReadShortcutSettingsFromRdpFile output');
  end;

  // Apply to controls — Full Screen drives whether cboResolution is enabled
  if Assigned(chkFullScreen) then chkFullScreen.Checked := (ScreenMode = 2);

  ResIndex := -1;  // -1 = no preset match yet
  if      (DesktopWidth = 1280) and (DesktopHeight = 720)  then ResIndex := 0
  else if (DesktopWidth = DEFAULT_RDP_WIDTH) and (DesktopHeight = DEFAULT_RDP_HEIGHT) then ResIndex := 1
  else if (DesktopWidth = 1600) and (DesktopHeight = 900)  then ResIndex := 2
  else if (DesktopWidth = 1920) and (DesktopHeight = 1080) then ResIndex := 3
  else if (DesktopWidth = 2560) and (DesktopHeight = 1440) then ResIndex := 4
  else if (DesktopWidth = 3840) and (DesktopHeight = 2160) then ResIndex := 5;

  if ResIndex = -1 then
  begin
    // Unknown resolution — select Custom and pre-fill the W/H boxes
    ResIndex := 6;
    if Assigned(edtCustomWidth)  then edtCustomWidth.Text  := IntToStr(DesktopWidth);
    if Assigned(edtCustomHeight) then edtCustomHeight.Text := IntToStr(DesktopHeight);
  end;

  if Assigned(cboResolution) then
  begin
    cboResolution.ItemIndex := ResIndex;
    cboResolution.Enabled := (ScreenMode <> 2);
    // Show/hide W/H row to match the selection, then let full screen override
    OnResolutionChange(nil);
    if Assigned(chkFullScreen) and chkFullScreen.Checked then
      OnFullScreenClick(nil);
  end;

  if Assigned(chkUseAllMonitors) then
  begin
    chkUseAllMonitors.Checked := (UseMultiMon = 1);
    OnUseAllMonitorsClick(nil);
  end;
  if Assigned(chkSound)          then chkSound.Checked          := (AudioMode = 0);  // 0 = play on this PC
  if Assigned(chkCopyPaste)      then chkCopyPaste.Checked      := (RedirectClipboard = 1);
  // Experience checkboxes — invert disable keys, pass-through allow keys
  if Assigned(chkExpWallpaper)    then chkExpWallpaper.Checked    := (DisableWallpaper = 0);
  if Assigned(chkExpFontSmooth)   then chkExpFontSmooth.Checked   := (AllowFontSmooth = 1);
  if Assigned(chkExpComposition)  then chkExpComposition.Checked  := (AllowComposition = 1);
  if Assigned(chkExpDragContents) then chkExpDragContents.Checked := (DisableFullWindowDrag = 0);
  if Assigned(chkExpMenuAnim)     then chkExpMenuAnim.Checked     := (DisableMenuAnims = 0);
  if Assigned(chkExpVisualStyles) then chkExpVisualStyles.Checked := (DisableThemes = 0);
  // Keyboard Hook: 0=main PC, 1=RDP, 2=RDP only if full-screen
  if Assigned(cboKeyboardHook) then
  begin
    if (KeyboardHook >= 0) and (KeyboardHook < cboKeyboardHook.Items.Count) then
      cboKeyboardHook.ItemIndex := KeyboardHook
    else
      cboKeyboardHook.ItemIndex := 0;
  end;
end;

procedure WriteShortcutSettingsToRdpFile(const RdpPath: string);
// Reads the existing .rdp file and updates the display/audio/experience settings from the
// current shortcut settings UI controls, then writes the file back in-place.
// It also repairs a laggy connectivity profile (auto-detect left on, or no "connection type"
// key at all) by pinning networkautodetect:i:0 / bandwidthautodetect:i:0 / connection type:i:6.
// See the $autoDetect block in the generated script for the rationale.
var
  ScreenModeId, DesktopWidth, DesktopHeight, UseMultiMon, AudioMode, RedirectClipboard, KeyboardHook: Integer;
  DisableWallpaper, AllowFontSmooth, AllowComposition: Integer;
  DisableFullWindowDrag, DisableMenuAnims, DisableThemes: Integer;
  ResultCode: Integer;
  PSScript, ScriptPath: string;
  OpTick: Cardinal;
begin
  LogEntry('WriteShortcutSettingsToRdpFile');
  OpTick := GetTickCount;
  // Collect values from UI controls
  GetShortcutDisplaySettings(ScreenModeId, DesktopWidth, DesktopHeight, UseMultiMon, AudioMode, RedirectClipboard, KeyboardHook);
  GetExperienceSettings(DisableWallpaper, AllowFontSmooth, AllowComposition, DisableFullWindowDrag, DisableMenuAnims, DisableThemes);

  // PowerShell: update specific keys in the .rdp file without touching the rest (e.g. password hash)
  //
  // Connectivity keys are handled CONDITIONALLY - see the $autoDetect block below.  Why:
  //   * RDPWrapKit always connects to loopback (RDP_LOOPBACK_IP), so bandwidth auto-detection
  //     has nothing meaningful to measure.  networkautodetect:i:1 ("Detect connection quality
  //     automatically") regularly settles on a slow profile and causes lag.
  //   * networkautodetect:i:0 with no explicit "connection type" key falls back to 56 kbps,
  //     which lags even harder on a link that has no bandwidth limit to detect in the first place.
  // New shortcuts therefore always get networkautodetect:i:0 / bandwidthautodetect:i:0 /
  // connection type:i:6 (LAN, 10 Mbps or higher) from WriteRDPFileDirect and from the
  // GenerateRDPPowerShellScript fallback.  When EDITING an existing shortcut we repair only the
  // broken states - auto-detect left on, or a missing connection type - and otherwise leave
  // whatever the user selected in the advanced mstsc /edit page (WAN, Satellite, ...) untouched.
  PSScript :=
    '$path = ''' + RdpPath + '''' + #13#10 +
    '$lines = if (Test-Path $path) { [System.IO.File]::ReadAllLines($path) } else { @() }' + #13#10 +
    'function Set-RdpKey($lines, $prefix, $val) {' + #13#10 +
    '  $found = $false' + #13#10 +
    '  for ($i = 0; $i -lt $lines.Count; $i++) {' + #13#10 +
    '    if ($lines[$i] -match ("^" + [regex]::Escape($prefix) + ":")) { $lines[$i] = $val; $found = $true }' + #13#10 +
    '  }' + #13#10 +
    '  if (-not $found) { $lines += $val }' + #13#10 +
    '  return ,$lines' + #13#10 +
    '}' + #13#10 +
    // Conditional connectivity repair: only act when the file is in a laggy state.
    //  $autoDetect  = networkautodetect:i:1 (Auto-detect) is enabled
    //  $hasConnType = an explicit "connection type:i:N" key exists
    // If auto-detect is on we turn it off and pin the WAN profile (type 5); a type chosen
    // while auto-detect was on is ignored by mstsc anyway, so nothing of value is lost.
    // If no connection type exists at all we append type 5, because autodetect-off without a
    // type falls back to 56 kbps.  An explicit user choice (e.g. type 6 = LAN) is left alone.
    '$autoDetect = $false' + #13#10 +
    '$hasConnType = $false' + #13#10 +
    'foreach ($l in $lines) {' + #13#10 +
    '  if ([regex]::IsMatch($l, ''^networkautodetect:i:1\s*$'')) { $autoDetect = $true }' + #13#10 +
    '  if ([regex]::IsMatch($l, ''^connection type:'')) { $hasConnType = $true }' + #13#10 +
    '}' + #13#10 +
    'if ($autoDetect -or (-not $hasConnType)) {' + #13#10 +
    '  $lines = Set-RdpKey $lines "networkautodetect" "networkautodetect:i:0"' + #13#10 +
    '  $lines = Set-RdpKey $lines "bandwidthautodetect" "bandwidthautodetect:i:0"' + #13#10 +
    '  $lines = Set-RdpKey $lines "connection type" "connection type:i:6"' + #13#10 +
    '}' + #13#10 +
    '$lines = Set-RdpKey $lines "screen mode id" "screen mode id:i:' + IntToStr(ScreenModeId) + '"' + #13#10 +
    '$lines = Set-RdpKey $lines "desktopwidth" "desktopwidth:i:' + IntToStr(DesktopWidth) + '"' + #13#10 +
    '$lines = Set-RdpKey $lines "desktopheight" "desktopheight:i:' + IntToStr(DesktopHeight) + '"' + #13#10 +
    '$lines = Set-RdpKey $lines "use multimon" "use multimon:i:' + IntToStr(UseMultiMon) + '"' + #13#10 +
    '$lines = Set-RdpKey $lines "audiomode" "audiomode:i:' + IntToStr(AudioMode) + '"' + #13#10 +
    '$lines = Set-RdpKey $lines "redirectclipboard" "redirectclipboard:i:' + IntToStr(RedirectClipboard) + '"' + #13#10 +
    '$lines = Set-RdpKey $lines "disable wallpaper" "disable wallpaper:i:' + IntToStr(DisableWallpaper) + '"' + #13#10 +
    '$lines = Set-RdpKey $lines "allow font smoothing" "allow font smoothing:i:' + IntToStr(AllowFontSmooth) + '"' + #13#10 +
    '$lines = Set-RdpKey $lines "allow desktop composition" "allow desktop composition:i:' + IntToStr(AllowComposition) + '"' + #13#10 +
    '$lines = Set-RdpKey $lines "disable full window drag" "disable full window drag:i:' + IntToStr(DisableFullWindowDrag) + '"' + #13#10 +
    '$lines = Set-RdpKey $lines "disable menu anims" "disable menu anims:i:' + IntToStr(DisableMenuAnims) + '"' + #13#10 +
    '$lines = Set-RdpKey $lines "disable themes" "disable themes:i:' + IntToStr(DisableThemes) + '"' + #13#10 +
    '$lines = Set-RdpKey $lines "keyboardhook" "keyboardhook:i:' + IntToStr(KeyboardHook) + '"' + #13#10 +
    '[System.IO.File]::WriteAllLines($path, $lines)';

  ScriptPath := TempFile('update_rdp_settings.ps1');
  SaveStringToFile(ScriptPath, PSScript, False);
  LogDebug('WriteShortcutSettingsToRdpFile: Starting PS update for ' + RdpPath);
  OpTick := GetTickCount;
  // Same rationale as ReadShortcutSettingsFromRdpFile: an encoding-flex text
  // transform of the local .rdp file, bounded by the process watchdog, with no
  // system mutation and no network access.
  RunPSFileTimed(ScriptPath, '', 'WriteShortcutSettingsToRdpFile', PS_TIMEOUT_SCRIPT, ResultCode);
  LogDebug('WriteShortcutSettingsToRdpFile: PS exit=' + IntToStr(ResultCode) + ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  if ResultCode = 0 then
  begin
    LogDebug('WriteShortcutSettingsToRdpFile: Update succeeded, signing file...');
    SignRdpFile(RdpPath);
  end
  else
    LogWarn('WriteShortcutSettingsToRdpFile: PS update failed with exit=' + IntToStr(ResultCode));
  LogInfo('WriteShortcutSettingsToRdpFile: completed for ' + RdpPath + ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  LogExit('WriteShortcutSettingsToRdpFile');
end;

// Displays help for a setting on the Shortcut Settings page.
// Tag 1=Shortcut Name, 3=Monitor settings (Window Size/Full Screen/All Monitors), 4=Performance vs Quality checkboxes, 6=Basic Shortcut Settings (combined)
procedure ShowShortcutHelpInfo(Sender: TObject);
var
  HelpText: string;
begin
  case TButton(Sender).Tag of
    1: HelpText :=
         'Shortcut Name' + #13#10#13#10 +
         'This is the name of the RDP shortcut file that will be created on the Desktop. ';
    3: HelpText :=
         'Window Size / Full Screen / Use All Monitors' + #13#10#13#10 +
         'Window Size: sets the resolution of the remote desktop window.' + #13#10 +
         '  Choose a preset resolution or "Custom" to enter exact pixel dimensions.' + #13#10#13#10 +
         'Full Screen: opens the RDP session filling the entire screen at the monitor''s native resolution. ' +
         'Overrides the Window Size setting.' + #13#10#13#10 +
         'Use All Monitors: spans the remote session across all connected monitors. ' +
         'Each monitor''s full resolution is used. Requires Full Screen to be unchecked.';
    4: HelpText :=
        'Performance vs Quality' + #13#10#13#10 +
        'These settings control which visual effects are displayed in the RDP connection. ' +
        'Disabling effects improves responsiveness and performance.' + #13#10#13#10 +
         'Desktop wallpaper: shows or hides the background image in the session.' + #13#10 +
         'Smooth text (ClearType): enables font anti-aliasing for sharper text.' + #13#10 +
         'Transparent windows & effects: enables Aero glass and window animations.' + #13#10 +
         'Show contents while dragging: renders window contents as you drag them.' + #13#10 +
         'Animated menus & transitions: enables fade/slide animations on menus.' + #13#10 +
         'Visual themes: enables Windows visual styling (disabling gives a classic look).';
    6: HelpText :=
        'Allow Copy & Paste' + #13#10#13#10 +
        'Enables clipboard sharing between your PC and the RDP session.' + #13#10#13#10 +
        'Allow Sound' + #13#10#13#10 +
        'Plays audio from the RDP session on your device.' + #13#10#13#10 +
        'Keyboard Combos' + #13#10#13#10 +
        'Controls where keyboard shortcuts like ALT+TAB are sent (host PC or RDP session).';
 else
    HelpText := 'No additional information available for this setting.';
  end;
  MsgBox(HelpText, mbInformation, MB_OK);
end;

// Creates a small "[?]" help button on a raw TWinControl surface (e.g. inside BuildShortcutSettingsBlock).
// Tag identifies which help text to show (see ShowShortcutHelpInfo).
function MakeShortcutHelpButton(Surface: TWinControl; ATop, ATag: Integer): TButton;
var
  Btn: TButton;
begin
  Btn := TButton.Create(Surface);
  Btn.Parent := Surface;
  Btn.Caption := '?';
  Btn.Width := ScaleX(20);
  Btn.Height := ScaleY(20);
  Btn.Left := Surface.Width - ScaleX(26);
  Btn.Top := ATop;
  Btn.Tag := ATag;
  Btn.OnClick := @ShowShortcutHelpInfo;
  Result := Btn;
end;

procedure BuildShortcutSettingsBlock(ParentSurface: TWinControl; StartTop: Integer);
begin

  // Green instructional label at the very top (where Shortcut Name used to be)
  lblInstructional := TLabel.Create(ParentSurface);
  lblInstructional.Parent := ParentSurface;
  lblInstructional.Left := ScaleX(10);
  lblInstructional.Top := StartTop;
  lblInstructional.Caption := 'If you don''t know what to choose here, just click [Next]';
  lblInstructional.ParentFont := False;
  lblInstructional.StyleElements := lblInstructional.StyleElements - [seFont];
  lblInstructional.Font.Style := [fsBold];
  lblInstructional.Font.Color := RGBToColor(0, 200, 0);
  lblInstructional.AutoSize := True;

  // Shortcut Name field (moved down below the instructional label)
  lblShortcutName := TLabel.Create(ParentSurface);
  lblShortcutName.Parent := ParentSurface;
  lblShortcutName.Left := ScaleX(10);
  lblShortcutName.Top := StartTop + ScaleY(22);
  lblShortcutName.Caption := 'Shortcut Name:';
  lblShortcutName.AutoSize := True;

  edtShortcutName := TEdit.Create(ParentSurface);
  edtShortcutName.Parent := ParentSurface;
  edtShortcutName.Left := lblShortcutName.Left + ScaleX(84);
  edtShortcutName.Top := lblShortcutName.Top - ScaleY(2);
  edtShortcutName.Width := ScaleX(120);
  edtShortcutName.Text := 'macro1';

  lblShortcutExtension := TLabel.Create(ParentSurface);
  lblShortcutExtension.Parent := ParentSurface;
  lblShortcutExtension.Left := edtShortcutName.Left + edtShortcutName.Width + ScaleX(4);
  lblShortcutExtension.Top := edtShortcutName.Top + ScaleY(3);
  lblShortcutExtension.Caption := '.rdp';
  lblShortcutExtension.AutoSize := True;

  MakeShortcutHelpButton(ParentSurface, lblShortcutName.Top, 1);

  // --- Window Size row moved up (always visible, right after Shortcut Name) ---

  // Row — Screen Size label
  lblScreenSize := TLabel.Create(ParentSurface);
  lblScreenSize.Parent := ParentSurface;
  lblScreenSize.Left := ScaleX(10);
  lblScreenSize.Top := lblShortcutName.Top + ScaleY(26);
  lblScreenSize.Caption := 'Window Size:';
  lblScreenSize.AutoSize := True;

  // Row — Resolution drop-down
  cboResolution := TComboBox.Create(ParentSurface);
  cboResolution.Parent := ParentSurface;
  cboResolution.Left := lblScreenSize.Left + ScaleX(72);
  cboResolution.Top := lblScreenSize.Top - ScaleY(3);
  cboResolution.Width := ScaleX(120);
  cboResolution.Style := csDropDownList;
  cboResolution.Items.Add('1280 x 720');
  cboResolution.Items.Add('1366 x 768');
  cboResolution.Items.Add('1600 x 900');
  cboResolution.Items.Add('1920 x 1080');
  cboResolution.Items.Add('2560 x 1440');
  cboResolution.Items.Add('3840 x 2160');
  cboResolution.Items.Add('Custom');
  cboResolution.ItemIndex := 1;  // default: 1366 x 768
  cboResolution.OnChange := @OnResolutionChange;

  // Row — Full Screen checkbox
  chkFullScreen := TCheckBox.Create(ParentSurface);
  chkFullScreen.Parent := ParentSurface;
  chkFullScreen.Left := cboResolution.Left + cboResolution.Width + ScaleX(10);
  chkFullScreen.Top := lblScreenSize.Top - ScaleY(1);
  chkFullScreen.Width := ScaleX(80);
  chkFullScreen.Caption := 'Full Screen';
  chkFullScreen.Checked := False;
  chkFullScreen.OnClick := @OnFullScreenClick;
  cboResolution.Enabled := True;

  // Row — Use All Monitors
  chkUseAllMonitors := TCheckBox.Create(ParentSurface);
  chkUseAllMonitors.Parent := ParentSurface;
  chkUseAllMonitors.Left := chkFullScreen.Left + chkFullScreen.Width + ScaleX(20);
  chkUseAllMonitors.Top := lblScreenSize.Top - ScaleY(1);
  chkUseAllMonitors.Width := ScaleX(110);
  chkUseAllMonitors.Caption := 'Use All Monitors';
  chkUseAllMonitors.Checked := False;
  chkUseAllMonitors.OnClick := @OnUseAllMonitorsClick;
  MakeShortcutHelpButton(ParentSurface, lblScreenSize.Top - ScaleY(1), 3);

  // Row — Custom resolution W/H inputs (hidden until "Custom" is selected)
  lblCustomWidth := TLabel.Create(ParentSurface);
  lblCustomWidth.Parent := ParentSurface;
  lblCustomWidth.Left := cboResolution.Left;
  lblCustomWidth.Top := lblScreenSize.Top + ScaleY(26);
  lblCustomWidth.Caption := 'W:';
  lblCustomWidth.AutoSize := True;
  lblCustomWidth.Visible := False;

  edtCustomWidth := TEdit.Create(ParentSurface);
  edtCustomWidth.Parent := ParentSurface;
  edtCustomWidth.Left := lblCustomWidth.Left + ScaleX(18);
  edtCustomWidth.Top := lblCustomWidth.Top - ScaleY(3);
  edtCustomWidth.Width := ScaleX(45);
  edtCustomWidth.Text := '1920';
  edtCustomWidth.Visible := False;

  lblCustomHeight := TLabel.Create(ParentSurface);
  lblCustomHeight.Parent := ParentSurface;
  lblCustomHeight.Left := edtCustomWidth.Left + edtCustomWidth.Width + ScaleX(10);
  lblCustomHeight.Top := lblCustomWidth.Top;
  lblCustomHeight.Caption := 'H:';
  lblCustomHeight.AutoSize := True;
  lblCustomHeight.Visible := False;

  edtCustomHeight := TEdit.Create(ParentSurface);
  edtCustomHeight.Parent := ParentSurface;
  edtCustomHeight.Left := lblCustomHeight.Left + ScaleX(18);
  edtCustomHeight.Top := edtCustomWidth.Top;
  edtCustomHeight.Width := ScaleX(45);
  edtCustomHeight.Text := '1080';
  edtCustomHeight.Visible := False;
// --- Basic Shortcut Settings accordion (NEW — collapsed by default) ---
lblBasicHeader := TLabel.Create(ParentSurface);
lblBasicHeader.Parent := ParentSurface;
lblBasicHeader.Left := ScaleX(10);
lblBasicHeader.Top := lblScreenSize.Top + ScaleY(52);
lblBasicHeader.Caption := '▶ Basic Shortcut Settings (click to expand)';
lblBasicHeader.Font.Style := [fsBold];
lblBasicHeader.AutoSize := True;
lblBasicHeader.Cursor := crHandPoint;
lblBasicHeader.OnClick := @OnBasicHeaderClick;
// Single help button for the entire Basic accordion (replaces individual per-setting buttons)
MakeShortcutHelpButton(ParentSurface, lblBasicHeader.Top, 6);


  // Collapsible panel for Basic Shortcut Settings controls
  BasicPanel := TPanel.Create(ParentSurface);
  BasicPanel.Parent := ParentSurface;
  BasicPanel.Left := ScaleX(10);
  BasicPanel.Top := lblBasicHeader.Top + ScaleY(18);
  BasicPanel.Width := ParentSurface.Width - ScaleX(20);
  BasicPanel.Height := ScaleY(56);
  BasicPanel.BevelOuter := bvNone;
  BasicPanel.Visible := ShowBasicSettings;

  // Inside BasicPanel — Copy & Paste (1st column)
  chkCopyPaste := TCheckBox.Create(BasicPanel);
  chkCopyPaste.Parent := BasicPanel;
  chkCopyPaste.Left := ScaleX(10);
  chkCopyPaste.Top := ScaleY(4);
  chkCopyPaste.Width := ScaleX(150);
  chkCopyPaste.Caption := 'Allow Copy && Paste';
  chkCopyPaste.Checked := True;

  // Inside BasicPanel — Sound (2nd column)
  chkSound := TCheckBox.Create(BasicPanel);
  chkSound.Parent := BasicPanel;
  chkSound.Left := ScaleX(180);
  chkSound.Top := ScaleY(4);
  chkSound.Width := ScaleX(180);
  chkSound.Caption := 'Allow Sound';
  chkSound.Checked := True;

  // Inside BasicPanel — Keyboard Combos dropdown
  lblKeyboardHook := TLabel.Create(BasicPanel);
  lblKeyboardHook.Parent := BasicPanel;
  lblKeyboardHook.Left := ScaleX(10);
  lblKeyboardHook.Top := ScaleY(28);
  lblKeyboardHook.Caption := 'Keyboard Combos (like ALT+TAB):';
  lblKeyboardHook.AutoSize := True;

  cboKeyboardHook := TComboBox.Create(BasicPanel);
  cboKeyboardHook.Parent := BasicPanel;
  cboKeyboardHook.Left := ScaleX(200);
  cboKeyboardHook.Top := ScaleY(24);
  cboKeyboardHook.Width := ScaleX(210);
  cboKeyboardHook.Style := csDropDownList;
  cboKeyboardHook.Items.Add('Send to the main/host PC');
  cboKeyboardHook.Items.Add('Send to the RDP');
  cboKeyboardHook.Items.Add('Send to the RDP, only if full-screen');
  cboKeyboardHook.ItemIndex := 0;

  // Keep lblShortcutSection for backward compatibility (invisible, code references set its caption)
  lblShortcutSection := TLabel.Create(ParentSurface);
  lblShortcutSection.Parent := ParentSurface;
  lblShortcutSection.Left := ScaleX(10);
  lblShortcutSection.Top := lblBasicHeader.Top;
  lblShortcutSection.Caption := '▶ Basic Shortcut Settings (click to expand)';
  lblShortcutSection.Font.Style := [fsBold];
  lblShortcutSection.AutoSize := True;
  lblShortcutSection.Visible := False;

  // --- Quality vs Performance accordion (existing — collapsed by default) ---
  lblPerformanceHeader := TLabel.Create(ParentSurface);
  lblPerformanceHeader.Parent := ParentSurface;
  lblPerformanceHeader.Left := ScaleX(10);
  lblPerformanceHeader.Top := lblBasicHeader.Top + ScaleY(76);
  lblPerformanceHeader.Caption := '▶ Quality vs Performance (click to expand)';
  lblPerformanceHeader.Font.Style := [fsBold];
  lblPerformanceHeader.Width := ScaleX(320);
  lblPerformanceHeader.AutoSize := False;
  lblPerformanceHeader.Cursor := crHandPoint;
  lblPerformanceHeader.OnClick := @OnPerformanceHeaderClick;
  MakeShortcutHelpButton(ParentSurface, lblPerformanceHeader.Top, 4);

  // Collapsible panel containing the 6 experience checkboxes
  PerformancePanel := TPanel.Create(ParentSurface);
  PerformancePanel.Parent := ParentSurface;
  PerformancePanel.Left := ScaleX(10);
  PerformancePanel.Top := lblPerformanceHeader.Top + ScaleY(18);
  PerformancePanel.Width := ParentSurface.Width - ScaleX(20);
  PerformancePanel.Height := ScaleY(74);
  PerformancePanel.BevelOuter := bvNone;
  PerformancePanel.Visible := ShowPerformanceSettings;

  // Row 6 — Experience checkboxes (2 columns, 3 rows), parented to PerformancePanel
  // Col 1, Row 1
  chkExpWallpaper := TCheckBox.Create(PerformancePanel);
  chkExpWallpaper.Parent := PerformancePanel;
  chkExpWallpaper.Left := ScaleX(10);
  chkExpWallpaper.Top := ScaleY(4);
  chkExpWallpaper.Width := ScaleX(180);
  chkExpWallpaper.Caption := 'Desktop wallpaper';
  chkExpWallpaper.Checked := False;

  // Col 2, Row 1
  chkExpFontSmooth := TCheckBox.Create(PerformancePanel);
  chkExpFontSmooth.Parent := PerformancePanel;
  chkExpFontSmooth.Left := ScaleX(200);
  chkExpFontSmooth.Top := ScaleY(4);
  chkExpFontSmooth.Width := ScaleX(160);
  chkExpFontSmooth.Caption := 'Smooth text (ClearType)';
  chkExpFontSmooth.Checked := True;

  // Col 1, Row 2
  chkExpComposition := TCheckBox.Create(PerformancePanel);
  chkExpComposition.Parent := PerformancePanel;
  chkExpComposition.Left := ScaleX(10);
  chkExpComposition.Top := ScaleY(26);
  chkExpComposition.Width := ScaleX(180);
  chkExpComposition.Caption := 'Transparent windows && effects';
  chkExpComposition.Checked := True;

  // Col 2, Row 2
  chkExpDragContents := TCheckBox.Create(PerformancePanel);
  chkExpDragContents.Parent := PerformancePanel;
  chkExpDragContents.Left := ScaleX(200);
  chkExpDragContents.Top := ScaleY(26);
  chkExpDragContents.Width := ScaleX(230);
  chkExpDragContents.Caption := 'Show window contents while dragging';
  chkExpDragContents.Checked := True;

  // Col 1, Row 3
  chkExpMenuAnim := TCheckBox.Create(PerformancePanel);
  chkExpMenuAnim.Parent := PerformancePanel;
  chkExpMenuAnim.Left := ScaleX(10);
  chkExpMenuAnim.Top := ScaleY(48);
  chkExpMenuAnim.Width := ScaleX(180);
  chkExpMenuAnim.Caption := 'Animated menus && transitions';
  chkExpMenuAnim.Checked := True;

  // Col 2, Row 3
  chkExpVisualStyles := TCheckBox.Create(PerformancePanel);
  chkExpVisualStyles.Parent := PerformancePanel;
  chkExpVisualStyles.Left := ScaleX(200);
  chkExpVisualStyles.Top := ScaleY(48);
  chkExpVisualStyles.Width := ScaleX(180);
  chkExpVisualStyles.Caption := 'Visual themes';
  chkExpVisualStyles.Checked := True;

  // Multi-user note (shown on the same row as Shortcut Name when 2+ shortcuts will be created/edited)
  lblMultiShortcutEditingNote := TLabel.Create(ParentSurface);
  lblMultiShortcutEditingNote.Parent := ParentSurface;
  lblMultiShortcutEditingNote.Left := ScaleX(10);
  lblMultiShortcutEditingNote.Top := StartTop + ScaleY(22);
  lblMultiShortcutEditingNote.Font.Style := [fsBold];
  lblMultiShortcutEditingNote.AutoSize := True;
  lblMultiShortcutEditingNote.Visible := False;

  // "Open advanced shortcut options" checkbox (shown below the performance accordion)
  chkShowMoreShortcutOptions := TCheckBox.Create(ParentSurface);
  chkShowMoreShortcutOptions.Parent := ParentSurface;
  chkShowMoreShortcutOptions.Left := ScaleX(260);
  chkShowMoreShortcutOptions.Top := lblPerformanceHeader.Top + ScaleY(91);
  chkShowMoreShortcutOptions.Width := ScaleX(260);
  chkShowMoreShortcutOptions.Caption := 'Open advanced shortcut options (Next page)';
  chkShowMoreShortcutOptions.Checked := False;
  chkShowMoreShortcutOptions.Visible := False;
end;

// Populate a TCheckBox from a registry DWord: Checked = (value = TrueValue).
// Falls back to DefaultChecked when the key/value is absent.
procedure LoadDWordCheckbox(Root: Integer; const Key, Name: string; TrueValue: Cardinal; Ctrl: TCheckBox; DefaultChecked: Boolean);
var
  V: Cardinal;
begin
  if RegQueryDWordValue(Root, Key, Name, V) then
    Ctrl.Checked := (V = TrueValue)
  else
    Ctrl.Checked := DefaultChecked;
end;

// Loads a DWORD registry value into a TComboBox.
// Index 0 in the combo is always "Not Set" (value absent).
// Subsequent items map to integer values 0,1,2... (i.e. comboIndex = regValue + 1).
// If the registry value is absent or out of range, selects index 0.
procedure LoadDWordCombo(Root: Integer; const Key, Name: string; Ctrl: TComboBox);
var
  V: Cardinal;
begin
  if RegQueryDWordValue(Root, Key, Name, V) then
  begin
    if (Integer(V) + 1 < Ctrl.Items.Count) then
      Ctrl.ItemIndex := Integer(V) + 1
    else
      Ctrl.ItemIndex := 0;
  end
  else
    Ctrl.ItemIndex := 0;
end;


// Displays help information for a setting on the Show RDP Info page.
// Sender.Tag identifies which setting (1-5). Descriptions focus on local session impact.
// Displays help for a setting on the Edit System-wide RDP Settings page.
// Tag 1=Enable RDP, 2=Show users, 3=Prevent duplicate, 4=RDP Port, 5=Image quality, 6=Compression, 7=Restart RDP
procedure ShowGPHelpInfo(Sender: TObject);
var
  HelpText: string;
begin
  case TButton(Sender).Tag of
    1: HelpText :=
      'Enable Remote Desktop' + #13#10#13#10 +
      'Allows or blocks RDP connections to this PC.' + #13#10#13#10 + #13#10#13#10 +
      'Note: TermWrap requires RDP to be enabled. Disabling it here will prevent TermWrap from functioning.';
    2: HelpText :=
      'Show users on logon screen' + #13#10#13#10 +
      'Controls whether local user accounts are listed on the Windows login screen.' + #13#10#13#10 +
      'When enabled, user account names appear as tiles on the lock/login screen. ' +
      'Disabling can improve security and keep things tidy by not displaying account names on the screen.';
    3: HelpText :=
      'Prevent duplicate connections per user' + #13#10#13#10 +
      'When enabled, a user who already has an active RDP session cannot open a second simultaneous session. ' +
      'Their new connection takes over the existing one.' + #13#10#13#10 +
      'When disabled, the same user account can have multiple independent RDP sessions running at the same time. ' +
      'This is useful in shared-access scenarios where you may need to log in more than once to the same account.';
    4: HelpText :=
      'RDP Listening Port' + #13#10#13#10 +
      'The TCP port that the Remote Desktop service listens on for incoming connections. Default is 3389.' + #13#10#13#10 +
      'Change this to a non-standard port to reduce exposure to automated port scans and brute-force attempts. ' +
      'If you change it, you must edit all RDP shortcuts to use the new port (e.g. 127.0.0.2:3390).' + #13#10#13#10 +
      'Requires a restart of the RDP service to take effect.';
    5: HelpText :=
      'RemoteFX Image Quality' + #13#10#13#10 +
      'Sets the image encoding quality level used by the RemoteFX Adaptive Graphics pipeline.' + #13#10#13#10 +
      'Options:' + #13#10 +
      '  Not Set  - Windows chooses automatically' + #13#10 +
      '  0 - Low      (lowest quality, fewest resources)' + #13#10 +
      '  1 - Medium   (good balance of quality and CPU)' + #13#10 +
      '  2 - High     (near-lossless, higher CPU cost)' + #13#10 +
      '  3 - Lossless (perfect quality, highest CPU/memory)' + #13#10#13#10 +
      'For local sessions, Medium or High is usually indistinguishable visually.';
    6: HelpText :=
      'RemoteFX Compression' + #13#10#13#10 +
      'Controls the compression algorithm applied to RemoteFX display data before it is sent.' + #13#10#13#10 +
      'Options:' + #13#10 +
      '  Not Set  - Windows chooses automatically' + #13#10 +
      '  0 - No compression      (lowest CPU, highest memory use)' + #13#10 +
      '  1 - Optimized for memory (reduces RAM during encoding)' + #13#10 +
      '  2 - Balanced            (recommended for most cases)' + #13#10 +
      '  3 - Optimized for bandwidth (most CPU, smallest frames)' + #13#10#13#10 +
      'For a local same-PC session, option 1 or 2 is generally best. Bandwidth is not ' +
      'a bottleneck, so heavy compression wastes CPU without benefit.';
    7: HelpText :=
      'Restart RDP Service' + #13#10#13#10 +
      'Stops and restarts the Windows Remote Desktop service (TermService) after applying changes.' + #13#10#13#10 +
      'Some settings (such as the RDP port number) do not take effect until the service is restarted. ' +
      'Active RDP sessions will be disconnected. Check this box if you changed the port or want to ' +
      'ensure all settings are fully applied immediately.';
    8: HelpText :=
      'RDP Transport: Use TCP instead of UDP' + #13#10#13#10 +
      'Turns off the UDP transport in the Remote Desktop client so the session uses TCP only.' + #13#10#13#10 +
      'There is a known issue where having UDP enabled can make RDP stutter, freeze, or lag. ' +
      'Switching to TCP-only prevents RDP lag in many cases because TCP retransmits lost data ' +
      'reliably, at the cost of slightly higher latency.' + #13#10#13#10 +
      'Reconnect the RDP session for the change to take effect.';
    10: HelpText :=
      'Restart RDP Service' + #13#10#13#10 +
      'Stops and restarts the Windows Remote Desktop service (TermService).' + #13#10#13#10 +
      'Active RDP sessions will be disconnected. Use this fix if RDP is not working properly ' +
      'or if you have made changes that require a service restart.';
    11: HelpText :=
      'Set all Local Accounts to Never Expire' + #13#10#13#10 +
      'Stops Windows from forcing a password change every 42 days or getting Account Expiration reminders' + #13#10#13#10 +
      'This is useful for RDP accounts that should remain permanently accessible without requiring password rotation.';
    12: HelpText :=
      'Restore deleted Remote Desktop Service' + #13#10#13#10 +
      'Re-imports the Registry keys for the Remote Desktop Service (TermService) using a backup .reg file.' + #13#10#13#10 +
      'Use this if antivirus software or a system cleanup tool has accidentally removed the ' +
      'TermService registry entries, preventing RDP from functioning. This will restore the ' +
      'service configuration, image path, and required privileges to their default values.';
    13: HelpText :=
      'Low FPS and Lag Troubleshooting' + #13#10#13#10 +
      'Applies RDP settings that commonly fix low frame rate and lag.' + #13#10#13#10 +
      'Reconnect the RDP session after applying for the changes to take effect.';
  else
    HelpText := 'No additional information available for this setting.';
  end;
  MsgBox(HelpText, mbInformation, MB_OK);
end;

// Creates a small "[?]" help button to the right of a control on a wizard page.
// Tag identifies which help text to show (see ShowGPHelpInfo).
function MakeHelpButton(Page: TWizardPage; ATop, ATag: Integer): TButton;
var
  Btn: TButton;
begin
  Btn := TButton.Create(Page);
  Btn.Parent := Page.Surface;
  Btn.Caption := '?';
  Btn.Width := ScaleX(20);
  Btn.Height := ScaleY(20);
  Btn.Left := Page.SurfaceWidth - ScaleX(26);
  Btn.Top := ATop;
  Btn.Tag := ATag;
  Btn.OnClick := @ShowGPHelpInfo;
  Result := Btn;
end;

// =============================================================================
// LOW FPS AND LAG TROUBLESHOOTING QUICK FIX
// =============================================================================
// Reviews and applies four policy values that commonly cause low frame rate and
// lag over Remote Desktop:
//   0. fClientDisableUDP   HKLM\...\Policies\...\Terminal Services\Client -> recommended 1
//   1. SelectNetworkDetect HKLM\...\Policies\...\Terminal Services        -> recommended (Not set)
//   2. ImageQuality        HKLM\...\Policies\...\Terminal Services        -> recommended 2
//   3. MaxCompressionLevel HKLM\...\Policies\...\Terminal Services        -> recommended 2
// The page shows the current value (green when already recommended, red when it
// needs fixing) next to the recommended value; [Next] writes all recommendations.

function LowFPSFriendlyName(Index: Integer): string;
begin
  case Index of
    0: Result := 'RDP Transport (TCP only)';
    1: Result := 'Network Auto-Detect';
    2: Result := 'RemoteFX Image Quality';
    3: Result := 'RemoteFX Compression';
  else
    Result := 'Setting ' + IntToStr(Index);
  end;
end;

function LowFPSRecommendedText(Index: Integer): string;
begin
  case Index of
    0: Result := 'Enabled (1)';
    1: Result := 'Not set';
    2: Result := '2 - High';
    3: Result := '2 - Balanced';
  else
    Result := '';
  end;
end;

function LowFPSImageQualityText(Value: Cardinal): string;
begin
  case Value of
    0: Result := '0 - Low';
    1: Result := '1 - Medium';
    2: Result := '2 - High';
    3: Result := '3 - Lossless';
  else
    Result := IntToStr(Value) + ' - Unknown';
  end;
end;

function LowFPSCompressionText(Value: Cardinal): string;
begin
  case Value of
    0: Result := '0 - None';
    1: Result := '1 - Memory';
    2: Result := '2 - Balanced';
    3: Result := '3 - Bandwidth';
  else
    Result := IntToStr(Value) + ' - Unknown';
  end;
end;

// Returns a human-readable description of the current registry value for the
// given setting index and sets IsGood to True when it already matches the
// recommendation.
function LowFPSCurrentText(Index: Integer; var IsGood: Boolean): string;
var
  D: Cardinal;
  S: string;
begin
  IsGood := False;
  Result := 'Not set';
  case Index of
    0:
    begin
      if RegQueryDWordValue(HKLM, REG_TS_POLICIES + '\Client', 'fClientDisableUDP', D) then
      begin
        if D = 1 then
        begin
          Result := 'Enabled (1)';
          IsGood := True;
        end
        else
          Result := 'Disabled (' + IntToStr(D) + ')';
      end
      else
        Result := 'Not set';
    end;
    1:
    begin
      if RegQueryDWordValue(HKLM, REG_TS_POLICIES, 'SelectNetworkDetect', D) then
        Result := 'Present (' + IntToStr(D) + ')'
      else if RegQueryStringValue(HKLM, REG_TS_POLICIES, 'SelectNetworkDetect', S) then
        Result := 'Present (' + S + ')'
      else
      begin
        Result := 'Not set';
        IsGood := True;
      end;
    end;
    2:
    begin
      if RegQueryDWordValue(HKLM, REG_TS_POLICIES, 'ImageQuality', D) then
      begin
        Result := LowFPSImageQualityText(D);
        IsGood := (D = 2);
      end
      else
        Result := 'Not set';
    end;
    3:
    begin
      if RegQueryDWordValue(HKLM, REG_TS_POLICIES, 'MaxCompressionLevel', D) then
      begin
        Result := LowFPSCompressionText(D);
        IsGood := (D = 2);
      end
      else
        Result := 'Not set';
    end;
  end;
end;

// Re-reads every setting and updates the Low FPS page labels/colours.
procedure RefreshLowFPSPage;
var
  i: Integer;
  IsGood: Boolean;
  GoodColor, BadColor: TColor;
begin
  if (not Assigned(QuickFixLowFPSPage)) or (Length(LowFPSCurrentLabels) < LOWFPS_COUNT) then
    exit;

  if IsDarkColor(QuickFixLowFPSPage.Surface.Color) then
  begin
    GoodColor := clLime;
    BadColor := clRed;
  end
  else
  begin
    GoodColor := clGreen;
    BadColor := clRed;
  end;

  for i := 0 to LOWFPS_COUNT - 1 do
  begin
    if Assigned(LowFPSNameLabels[i]) then
      LowFPSNameLabels[i].Caption := LowFPSFriendlyName(i);
    if Assigned(LowFPSRecommendedLabels[i]) then
      LowFPSRecommendedLabels[i].Caption := LowFPSRecommendedText(i);
    if Assigned(LowFPSCurrentLabels[i]) then
    begin
      LowFPSCurrentLabels[i].Caption := LowFPSCurrentText(i, IsGood);
      if IsGood then
        LowFPSCurrentLabels[i].Font.Color := GoodColor
      else
        LowFPSCurrentLabels[i].Font.Color := BadColor;
    end;
  end;
end;

// Returns True when a Show RDP Info status value indicates a problem that should
// be highlighted in red: unavailable data ("Unknown", "Missing", "not found",
// "Not installed") or an unhealthy service/listener state ("Stopped", "Paused",
// "Start Pending", "Disabled", "Not Listening") or no wrapper installed
// ("None (Windows default)").
function ShowRDPInfoValueIsBad(const AValue: string): Boolean;
var
  LowerValue: string;
begin
  LowerValue := Lowercase(Trim(AValue));
  Result := (Pos('unknown', LowerValue) > 0) or
            (Pos('missing', LowerValue) > 0) or
            (Pos('not found', LowerValue) > 0) or
            (Pos('not installed', LowerValue) > 0) or
            (Pos('not listening', LowerValue) > 0) or
            (Pos('none (windows default)', LowerValue) > 0) or
            (Pos('disabled', LowerValue) > 0) or
            (Pos('stopped', LowerValue) > 0) or
            (Pos('paused', LowerValue) > 0) or
            (Pos('pending', LowerValue) > 0);
end;

// Returns True when a Show RDP Info status value is a real, healthy reading
// (a version string, "Running", "Listening on port 3389", "TermWrap <ver>").
// Loading placeholders ('--', '...') are neither good nor bad.
function ShowRDPInfoValueIsPositive(const AValue: string): Boolean;
var
  TrimmedValue: string;
begin
  TrimmedValue := Trim(AValue);
  Result := (TrimmedValue <> '') and
            (TrimmedValue <> '--') and
            (TrimmedValue <> '...') and
            (not ShowRDPInfoValueIsBad(TrimmedValue));
end;

// Colours a Show RDP Info value label: red for problem states, green (lime on a
// dark background) for healthy states, and the page's normal label colour for
// loading placeholders.
procedure SetShowRDPInfoValueColor(ALabel: TLabel; const AValue: string);
var
  IsDark: Boolean;
begin
  if not Assigned(ALabel) then
    exit;
  // VCL styles repaint the label font on refresh and silently drop custom
  // colours unless seFont is removed from StyleElements. This is the same
  // override SetStepDone uses to make the green progress-page text appear.
  ALabel.ParentFont := False;
  ALabel.StyleElements := ALabel.StyleElements - [seFont];
  IsDark := Assigned(Page_ShowRDPInfo) and IsDarkColor(Page_ShowRDPInfo.Surface.Color);
  if ShowRDPInfoValueIsBad(AValue) then
    ALabel.Font.Color := clRed
  else if ShowRDPInfoValueIsPositive(AValue) then
  begin
    if IsDark then
      ALabel.Font.Color := clLime
    else
      ALabel.Font.Color := clGreen;
  end
  else if IsDark then
    ALabel.Font.Color := clWhite
  else
    ALabel.Font.Color := clBlack;
end;

// -----------------------------------------------------------------------------
// WINDOWS VERSION TEXT (helper --osinfo, registry fallback)
// -----------------------------------------------------------------------------
// This row is what a user pastes into a bug report, and it also decides which
// Microsoft ISO they download for a repair install, so two things matter:
//
//   1. The name must read "Windows 11 Pro" - see WindowsProductNameFromRegistry
//      for why the registry alone says "Windows 10 Pro" on Windows 11.
//   2. The bracketed tag must be the OS *install/display* language ('en-CA'),
//      not the user's regional format. setup.exe compares the ISO language
//      against the installed system language, so a fr-CA regional format on an
//      en-US Windows still needs the English ISO; printing 'fr-CA' would send
//      that user to the wrong download.
//
// RdpWrapKitHelper.exe --osinfo answers both natively (registry + kernel32, no
// PowerShell/WMI, so nothing depends on the script hosts that are missing on
// stripped images). The registry path below is the fallback, so a missing or
// failing helper can never blank the row: it produces the same text with the
// raw language id ('0x0409') instead of the BCP-47 name.

// Returns the value of "Key=Value" in the helper's key=value output, '' if absent.
// The helper also prints an "OSINFO|RESULT=OK|..." completion line on stderr, and
// RunCmdCaptureText merges stderr into the captured text, so only lines whose
// left-hand side matches a known key are accepted.
function OsInfoField(const Text, Key: string): string;
var
  Lines: TStringList;
  i, p: Integer;
  Line: string;
begin
  Result := '';
  if Text = '' then
    exit;
  Lines := TStringList.Create;
  try
    Lines.Text := Text;
    for i := 0 to Lines.Count - 1 do
    begin
      Line := Lines[i];
      p := Pos('=', Line);
      if p > 0 then
      begin
        if Lowercase(Trim(Copy(Line, 1, p - 1))) = Lowercase(Key) then
        begin
          Result := Trim(Copy(Line, p + 1, Length(Line)));
          exit;
        end;
      end;
    end;
  finally
    Lines.Free;
  end;
end;

// Assembles 'Windows 11 Pro 24H2 (10.0.26100.2314) [en-CA]' from its parts,
// skipping whatever is unknown. 'Unknown' when even the product name is missing,
// which is what makes SetShowRDPInfoValueColor paint the row red.
function BuildWindowsVersionText(const Caption, DisplayVer, BuildStr, UBRStr,
  LangTag: string): string;
begin
  Result := Trim(Caption);
  if Result = '' then
    Result := 'Unknown';
  if DisplayVer <> '' then
    Result := Result + ' ' + DisplayVer;
  if BuildStr <> '' then
  begin
    Result := Result + ' (10.0.' + BuildStr;
    if UBRStr <> '' then
      Result := Result + '.' + UBRStr;
    Result := Result + ')';
  end;
  if LangTag <> '' then
    Result := Result + ' [' + LangTag + ']';
end;

// Returns the composed Show RDP Info "Windows Version" text, resolving it once.
function GetWindowsVersionText: string;
var
  ExePath, OutText, Caption, DisplayVer, BuildStr, UBRStr, LangTag: string;
  ResultCode: Integer;
  OpTick, UBR: Cardinal;
begin
  if CachedWindowsVersionResolved then
  begin
    Result := CachedWindowsVersionText;
    exit;
  end;

  Caption := '';
  DisplayVer := '';
  BuildStr := '';
  UBRStr := '';
  LangTag := '';
  OutText := '';
  ResultCode := -1;
  OpTick := GetTickCount;

  // Primary: one helper spawn (registry + kernel32, no PowerShell/WMI).
  ExePath := ExpandConstant('{tmp}\' + HELPER_EXE);
  if FileExists(ExePath) then
  begin
    OutText := RunCmdCaptureText('"' + ExePath + '" --osinfo', 'osinfo', PS_TIMEOUT_NET, ResultCode);
    Caption := OsInfoField(OutText, 'Caption');
    DisplayVer := OsInfoField(OutText, 'DisplayVersion');
    BuildStr := OsInfoField(OutText, 'Build');
    UBRStr := OsInfoField(OutText, 'UBR');
    LangTag := OsInfoField(OutText, 'Lang');
    LogDebug('GetWindowsVersionText: ' + HELPER_EXE + ' --osinfo exit=' + IntToStr(ResultCode) +
      ' caption="' + Caption + '" build="' + BuildStr + '" lang="' + LangTag +
      '" userLang="' + OsInfoField(OutText, 'UserLang') + '"' +
      ' [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  end
  else
    LogWarn('GetWindowsVersionText: ' + HELPER_EXE + ' not found in {tmp} - using the registry fallback');

  // Fallback / gap fill: the registry supplies whatever the helper did not.
  if Caption = '' then
    Caption := WindowsProductNameFromRegistry;
  if DisplayVer = '' then
  begin
    DisplayVer := SafeRegString(HKLM, 'SOFTWARE\Microsoft\Windows NT\CurrentVersion', 'DisplayVersion', '');
    if DisplayVer = '' then
      DisplayVer := SafeRegString(HKLM, 'SOFTWARE\Microsoft\Windows NT\CurrentVersion', 'ReleaseId', '');
  end;
  if BuildStr = '' then
    BuildStr := SafeRegString(HKLM, 'SOFTWARE\Microsoft\Windows NT\CurrentVersion', 'CurrentBuildNumber', '');
  if UBRStr = '' then
  begin
    UBR := SafeRegDword(HKLM, 'SOFTWARE\Microsoft\Windows NT\CurrentVersion', 'UBR', 0);
    if UBR > 0 then
      UBRStr := IntToStr(UBR);
  end;
  if LangTag = '' then
    LangTag := WindowsLanguageIdFromRegistry;

  Result := BuildWindowsVersionText(Caption, DisplayVer, BuildStr, UBRStr, LangTag);
  CachedWindowsVersionText := Result;
  CachedWindowsVersionResolved := True;
  LogInfo('WindowsVersion: ' + Result);
end;

// -----------------------------------------------------------------------------
// RDP LISTENER PROBE (netstat, no script host)
// -----------------------------------------------------------------------------
// The Show RDP Info page answers "is RDP listening?" from netstat, a tiny
// console tool that exits immediately. No script host is started on every visit
// to the page just to render one status line, so Back/Next navigation stays fast.

// Returns the Nth whitespace-separated field of a line (0-based), '' when absent.
function ExtractWhitespaceField(const Line: string; Index: Integer): string;
var
  i, Count: Integer;
  Cur: string;
begin
  Result := '';
  Count := 0;
  Cur := '';
  for i := 1 to Length(Line) do
  begin
    if (Line[i] = ' ') or (Line[i] = #9) then
    begin
      if Cur <> '' then
      begin
        if Count = Index then
        begin
          Result := Cur;
          exit;
        end;
        Inc(Count);
        Cur := '';
      end;
    end
    else
      Cur := Cur + Line[i];
  end;
  if (Cur <> '') and (Count = Index) then
    Result := Cur;
end;

// True when a netstat line reports a listening socket on Port. This is language
// independent on purpose: a listening socket always has a wildcard foreign
// address (0.0.0.0:0 or [::]:0), so no localised state word ("LISTENING",
// "ABHÖREN", ...) is needed to recognise it.
function NetstatLineShowsListener(const Line: string; Port: Cardinal): Boolean;
var
  LocalAddr, PeerAddr, PortSuffix: string;
begin
  Result := False;
  LocalAddr := ExtractWhitespaceField(Line, 1);
  PeerAddr := ExtractWhitespaceField(Line, 2);
  if (LocalAddr = '') or (PeerAddr = '') then
    exit;
  PortSuffix := ':' + IntToStr(Port);
  if Length(LocalAddr) < Length(PortSuffix) then
    exit;
  if Copy(LocalAddr, Length(LocalAddr) - Length(PortSuffix) + 1, Length(PortSuffix)) <> PortSuffix then
    exit;
  Result := (PeerAddr = '0.0.0.0:0') or (PeerAddr = '[::]:0');
end;

// Returns 'Listening on port N' or 'Not Listening on port N' for Port.
function GetRdpListenerStatus(Port: Cardinal): string;
var
  NetstatOut: string;
  SL: TStringList;
  i, RC: Integer;
  Listening: Boolean;
begin
  LogEntry('GetRdpListenerStatus');
  NetstatOut := '';
  RC := -1;
  Listening := False;
  NetstatOut := RunCmdCaptureText('netstat.exe -ano -p tcp', 'RdpListener', PS_TIMEOUT_NET, RC);
  if NetstatOut <> '' then
  begin
    SL := TStringList.Create;
    try
      try
        SL.Text := NetstatOut;
        for i := 0 to SL.Count - 1 do
        begin
          if NetstatLineShowsListener(SL[i], Port) then
          begin
            Listening := True;
            break;
          end;
        end;
      except
        LogWarn('GetRdpListenerStatus: could not parse netstat output - assuming not listening');
        Listening := False;
      end;
    finally
      SL.Free;
    end;
  end
  else
    LogWarn('GetRdpListenerStatus: netstat produced no output (exit=' + IntToStr(RC) + ')');

  if Listening then
    Result := 'Listening on port ' + IntToStr(Port)
  else
    Result := 'Not Listening on port ' + IntToStr(Port);
  LogDebug('GetRdpListenerStatus: ' + Result + ' (netstat exit=' + IntToStr(RC) + ')');
end;

// Boolean form of the listener probe, for callers that only need a verdict.
function IsRdpListeningOnPort(Port: Cardinal): Boolean;
var
  Status: string;
begin
  Status := GetRdpListenerStatus(Port);
  Result := (Status <> '') and (Pos('Not Listening', Status) = 0);
end;

// Writes every recommended value for the Low FPS / lag quick fix.
procedure ApplyLowFPSRecommended;
begin
  // 1. fClientDisableUDP -> 1 (use TCP, disable UDP transport)
  if RegApplyDWord(HKLM, REG_TS_POLICIES + '\Client', 'fClientDisableUDP', 1, 'lowfps-tweak') then
    WriteInstallerLog('LowFPS: Set fClientDisableUDP=1 (TCP only)')
  else
    WriteInstallerLog('LowFPS: FAILED to set fClientDisableUDP');

  // 2. SelectNetworkDetect -> clear when present (recommended: Not set)
  if RegValueExists(HKLM, REG_TS_POLICIES, 'SelectNetworkDetect') then
  begin
    if RegDeleteValue(HKLM, REG_TS_POLICIES, 'SelectNetworkDetect') then
      WriteInstallerLog('LowFPS: Deleted SelectNetworkDetect')
    else
      WriteInstallerLog('LowFPS: FAILED to delete SelectNetworkDetect');
  end
  else
    WriteInstallerLog('LowFPS: SelectNetworkDetect already Not set');

  // 3. ImageQuality -> 2 (High)
  if RegApplyDWord(HKLM, REG_TS_POLICIES, 'ImageQuality', 2, 'lowfps-tweak') then
    WriteInstallerLog('LowFPS: Set ImageQuality=2 (High)')
  else
    WriteInstallerLog('LowFPS: FAILED to set ImageQuality');

  // 4. MaxCompressionLevel -> 2 (Balanced)
  if RegApplyDWord(HKLM, REG_TS_POLICIES, 'MaxCompressionLevel', 2, 'lowfps-tweak') then
    WriteInstallerLog('LowFPS: Set MaxCompressionLevel=2 (Balanced)')
  else
    WriteInstallerLog('LowFPS: FAILED to set MaxCompressionLevel');
end;

procedure InitializeWizard;
var
  leftPos, topPos, widthVal: Integer;
  colUserWidth, colDelRegWidth: Integer;
  TermWrapAlreadyInstalled: Boolean;
  InstallHintOffset: Integer;
  childIndent, childLeft, valueLeft: Integer;
  // Setup Options page header: shrunk logo plus the intro sentence, and the
  // single-line credit rendered as a footer below the section cards
  OptionsLogo: TBitmapImage;
  OptionsIntroLabel: TLabel;
  lblCreditLead: TLabel;
  lblCreditMid1: TLabel;
  lblCreditMid2: TLabel;
  // Credit link labels
  lblTermName: TLabel;
  lblBSGHName: TLabel;
  lblAnd: TLabel;
  lblBSSName: TLabel;
  lblProjectHome: TLabel;
  // Administrator advisory page controls
  AdminWarnHead: TLabel;
  AdminWarnBody: TLabel;
  AdminWarnStep1: TLabel;
  AdminWarnStep1Link: TLabel;
  AdminWarnSteps: TLabel;
  AdminWarnY: Integer;
  // Controls for Edit System-wide Settings page (declared in global var block)

  LinkColor: TColor;
  LabelColor: TColor;
  // Setup Options page header layout (logo plus single-line credit)
  creditX: Integer;
  creditTop: Integer;
  optionsCardTop: Integer;
    regVal: Cardinal;
    manageCardWidth: Integer;
    cleanupCardWidth: Integer;
    TmpLabel: TLabel;
  // Low FPS and Lag Troubleshooting quick fix page layout
  lblLowFPSColName, lblLowFPSColCurrent, lblLowFPSColRec: TLabel;
  lowFPSRowTop, lowFPSRowHeight: Integer;
  lowFPSNameLeft, lowFPSCurrentLeft, lowFPSRecommendedLeft: Integer;
  lowFPSIndex: Integer;
begin
  // Create transparent label overlay for status text to prevent grey flash.
  StatusOverlay := TLabel.Create(WizardForm);
  StatusOverlay.Parent := WizardForm.StatusLabel.Parent;
  StatusOverlay.SetBounds(WizardForm.StatusLabel.Left, WizardForm.StatusLabel.Top,
    WizardForm.StatusLabel.Width, WizardForm.StatusLabel.Height);
  StatusOverlay.Font := WizardForm.StatusLabel.Font;
  StatusOverlay.Transparent := True;
  StatusOverlay.Caption := '';
  StatusOverlay.Show;
  WizardForm.StatusLabel.Visible := False;

  InstallOptionsAutoUserSourceApplied := False;

  // Initialize installer log file
  InitInstallerLog;
  WriteInstallerLog('BUILD_FINGERPRINT=' + BUILD_FINGERPRINT);
  WriteInstallerLog('PRESERVE_USER_CREATE_DEBUG_LOGS=' + BoolToStr(PRESERVE_USER_CREATE_DEBUG_LOGS <> 0));
  WriteInstallerLog('PASSWORD_PIPELINE_DIAG=' + BoolToStr(PASSWORD_PIPELINE_DIAG <> 0));

  // NOTE: the environment probe (LogCapabilityProbe) is deliberately NOT run here.
  // It spawns one PowerShell process (~1s) and its output is log-only, so running
  // it during InitializeWizard delayed the first page for no user-visible benefit.
  // It is invoked lazily from CreateRDPUsers, where a short pause on the Installing
  // page is expected, and its results are cached in CapabilityProbeDone.

  // Extract the helper upfront so it is available for signing, publisher
  // verification, account enumeration and password protection.
  ExtractTemporaryFile(HELPER_EXE);
  WriteInstallerLog('InitializeWizard: Extracted ' + HELPER_EXE + ' to ' + ExpandConstant('{tmp}\' + HELPER_EXE));

  SimLogNoMstscShown := False;
  SimLogNoVCRedistShown := False;
  SimLogNetPsShown := False;
  LastLoggedPageId := -1;
  LastLoggedPageTick := 0;
  LastSuppressedPageLogs := 0;
  FocusNextButtonAfterPopulate := False;
  PendingDebugCleanupFiles := TStringList.Create;

  if SimulateNoMstsc then
  begin
    LogSimulationScenario('System doesnt have mstsc');
    SimLogNoMstscShown := True;
  end;
  if SimulateNoVCRedist then
  begin
    LogSimulationScenario('System doesnt have VC++');
    SimLogNoVCRedistShown := True;
  end;
  if SimulateNetFailPowerShell then
  begin
    LogSimulationScenario('System fails on net.exe commands and uses PowerShell fallback');
    SimLogNetPsShown := True;
  end;

  if (Ord(SimulateNoMstsc) + Ord(SimulateNoVCRedist) + Ord(SimulateNetFailPowerShell)) > 1 then
    WriteInstallerLog('Simulation warning: multiple scenarios are enabled; run one scenario at a time for deterministic test results.');

  // Detect Smart App Control (VerifiedAndReputablePolicyState == 1)
  SmartAppControlIsOn := False;
  if RegQueryDWordValue(HKLM, 'SYSTEM\CurrentControlSet\Control\CI\Policy', 'VerifiedAndReputablePolicyState', regVal) then
  begin
    WriteInstallerLog('SmartAppControl: Registry value VerifiedAndReputablePolicyState=' + IntToStr(regVal));
    if regVal = 1 then
      SmartAppControlIsOn := True;
  end
  else
  begin
    WriteInstallerLog('SmartAppControl: Registry value VerifiedAndReputablePolicyState not found');
  end;
  // DON'T stop TermService here - it delays the wizard from showing by 5 seconds
  // It will be stopped later in the ssInstall step instead
  
  // -------------------------------------------------------------------------
  // Administrator advisory page — the FIRST page of the wizard.
  // Only displayed when the LAUNCHING user is not an administrator; see
  // ShouldSkipPage().  Without administrator rights the saved RDP password is
  // bound to the UAC-elevated admin (DPAPI), so auto-login will not work for
  // the launcher's own account.
  //
  // NOTE: the separate Welcome page was removed; its logo and credit line now
  // live on the Setup Options page.  Page_InstallOptions anchors to THIS page's
  // ID so it is guaranteed to follow the advisory in the page order.
  // -------------------------------------------------------------------------
  Page_AdminWarning := CreateCustomPage(
    wpWelcome,
    'Administrator Account Recommended',
    ''
  );

  AdminWarnY := ScaleY(10);

  AdminWarnHead := TLabel.Create(Page_AdminWarning);
  AdminWarnHead.Parent := Page_AdminWarning.Surface;
  AdminWarnHead.Left := ScaleX(10);
  AdminWarnHead.Top := AdminWarnY;
  AdminWarnHead.AutoSize := False;
  AdminWarnHead.Width := Page_AdminWarning.SurfaceWidth - ScaleX(20);
  AdminWarnHead.Height := ScaleY(20);
  AdminWarnHead.WordWrap := True;
  AdminWarnHead.Font.Style := [fsBold];
  AdminWarnHead.Font.Color := clRed;
  AdminWarnHead.Caption := 'Your main account does not have administrator privileges.';
  AdminWarnY := AdminWarnY + ScaleY(30);

  AdminWarnBody := TLabel.Create(Page_AdminWarning);
  AdminWarnBody.Parent := Page_AdminWarning.Surface;
  AdminWarnBody.Left := ScaleX(10);
  AdminWarnBody.Top := AdminWarnY;
  AdminWarnBody.AutoSize := False;
  AdminWarnBody.Width := Page_AdminWarning.SurfaceWidth - ScaleX(20);
  AdminWarnBody.Height := ScaleY(60);
  AdminWarnBody.WordWrap := True;
  AdminWarnBody.Caption :=
    'Every connection will prompt for your password.' + #13#10 + #13#10 +
    'To make this account an Administrator:';
  AdminWarnY := AdminWarnY + ScaleY(62);

  // Step 1 — "User Accounts" is an inline clickable link.
  AdminWarnStep1 := TLabel.Create(Page_AdminWarning);
  AdminWarnStep1.Parent := Page_AdminWarning.Surface;
  AdminWarnStep1.Left := ScaleX(10);
  AdminWarnStep1.Top := AdminWarnY;
  AdminWarnStep1.AutoSize := True;
  AdminWarnStep1.Caption := '1. Open';

  AdminWarnStep1Link := TLabel.Create(Page_AdminWarning);
  AdminWarnStep1Link.Parent := Page_AdminWarning.Surface;
  AdminWarnStep1Link.Left := AdminWarnStep1.Left + AdminWarnStep1.Width + ScaleX(5);
  AdminWarnStep1Link.Top := AdminWarnY;
  AdminWarnStep1Link.AutoSize := True;
  AdminWarnStep1Link.Caption := '''User Accounts'' by clicking here';
  AdminWarnStep1Link.Font.Color := clBlue;
  AdminWarnStep1Link.Font.Style := [fsUnderline];
  AdminWarnStep1Link.Cursor := crHand;
  AdminWarnStep1Link.OnClick := @OpenUserAccounts;
  AdminWarnY := AdminWarnY + ScaleY(20);

  // Steps 2-4 (wrapped block).
  AdminWarnSteps := TLabel.Create(Page_AdminWarning);
  AdminWarnSteps.Parent := Page_AdminWarning.Surface;
  AdminWarnSteps.Left := ScaleX(10);
  AdminWarnSteps.Top := AdminWarnY;
  AdminWarnSteps.AutoSize := False;
  AdminWarnSteps.Width := Page_AdminWarning.SurfaceWidth - ScaleX(20);
  AdminWarnSteps.Height := ScaleY(85);
  AdminWarnSteps.WordWrap := True;
  AdminWarnSteps.Caption :=
    '2. Select your account, click "Properties"' + #13#10 +
    '3. On the "Group Membership" tab choose "Administrator" and click [OK]' + #13#10 +
    '4. Restart your PC and run RDPWrapKit Setup again';

  // Page buttons: our own two buttons replace the wizard's on this page.
  AdminWarningCloseButton := TButton.Create(Page_AdminWarning);
  AdminWarningCloseButton.Parent := Page_AdminWarning.Surface;
  AdminWarningCloseButton.Caption := 'Close Setup';
  AdminWarningCloseButton.Width := ScaleX(110);
  AdminWarningCloseButton.Height := ScaleY(25);
  AdminWarningCloseButton.Left := Page_AdminWarning.SurfaceWidth - ScaleX(235);
  AdminWarningCloseButton.Top := Page_AdminWarning.SurfaceHeight - ScaleY(35);
  AdminWarningCloseButton.OnClick := @OnAdminWarningCloseClick;

  AdminWarningContinueButton := TButton.Create(Page_AdminWarning);
  AdminWarningContinueButton.Parent := Page_AdminWarning.Surface;
  AdminWarningContinueButton.Caption := 'Continue Anyway';
  AdminWarningContinueButton.Width := ScaleX(115);
  AdminWarningContinueButton.Height := ScaleY(25);
  AdminWarningContinueButton.Left := Page_AdminWarning.SurfaceWidth - ScaleX(120);
  AdminWarningContinueButton.Top := Page_AdminWarning.SurfaceHeight - ScaleY(35);
  AdminWarningContinueButton.OnClick := @OnAdminWarningContinueClick;

  WriteInstallerLog('Administrator advisory page created (ID=' + IntToStr(Page_AdminWarning.ID) + ')');



  // Choices page — the first content page, anchored after the administrator advisory
  Page_InstallOptions := CreateCustomPage(
    Page_AdminWarning.ID,
    'Setup Options',
    ''
  );
  Page_InstallOptions.Surface.Color := RGBToColor(11, 16, 24);

  // ---------------------------------------------------------------------------
  // Section cards (declutter layout).
  //
  // These panels are created BEFORE the radios so they act purely as backdrop
  // frames. The radios deliberately stay parented to Page_InstallOptions.Surface:
  // TRadioButton exclusivity is scoped to a control's parent, so re-parenting
  // them into the cards would allow two modes to be selected at the same time.
  // ---------------------------------------------------------------------------
  if IsDarkColor(Page_InstallOptions.Surface.Color) then
    LabelColor := clWhite
  else
    LabelColor := clBlack;

  manageCardWidth   := ((Page_InstallOptions.SurfaceWidth - ScaleX(18)) * 62) div 100;
  cleanupCardWidth  := (Page_InstallOptions.SurfaceWidth - ScaleX(18)) - manageCardWidth;
  // Top of the Setup card: the logo and credit line occupy the space above it
  optionsCardTop    := ScaleY(56);

  cardSetup := TPanel.Create(Page_InstallOptions);
  cardSetup.Parent := Page_InstallOptions.Surface;
  cardSetup.Caption := '';
  cardSetup.BorderStyle := bsSingle;
  cardSetup.BevelInner := bvNone;
  cardSetup.BevelOuter := bvNone;
  cardSetup.BevelWidth := 0;
  cardSetup.Color := Page_InstallOptions.Surface.Color;
  // Final height is set below, once InstallHintOffset is known
  cardSetup.SetBounds(ScaleX(6), optionsCardTop, Page_InstallOptions.SurfaceWidth - ScaleX(12), ScaleY(138));

  cardManage := TPanel.Create(Page_InstallOptions);
  cardManage.Parent := Page_InstallOptions.Surface;
  cardManage.Caption := '';
  cardManage.BorderStyle := bsSingle;
  cardManage.BevelInner := bvNone;
  cardManage.BevelOuter := bvNone;
  cardManage.BevelWidth := 0;
  cardManage.Color := Page_InstallOptions.Surface.Color;
  // Final top is set below, once the Setup card height is known
  cardManage.SetBounds(ScaleX(6), optionsCardTop + ScaleY(144), manageCardWidth, ScaleY(103));

  cardCleanup := TPanel.Create(Page_InstallOptions);
  cardCleanup.Parent := Page_InstallOptions.Surface;
  cardCleanup.Caption := '';
  cardCleanup.BorderStyle := bsSingle;
  cardCleanup.BevelInner := bvNone;
  cardCleanup.BevelOuter := bvNone;
  cardCleanup.BevelWidth := 0;
  cardCleanup.Color := Page_InstallOptions.Surface.Color;
  cardCleanup.SetBounds(cardManage.Left + cardManage.Width + ScaleX(6), cardManage.Top,
    cleanupCardWidth, ScaleY(103));

  // --- Setup card: the Install mode and its children ---
  rbInstall := TRadioButton.Create(Page_InstallOptions);
  rbInstall.Parent := Page_InstallOptions.Surface;
  rbInstall.Left := ScaleX(16);
  rbInstall.Top := optionsCardTop + ScaleY(24);
  rbInstall.Width := Page_InstallOptions.SurfaceWidth - ScaleX(40);
  rbInstall.Caption := 'Install RDPWrapKit on this PC';
  rbInstall.Checked := True;
  rbInstall.OnClick := @OnInstallModeChange;

  // Under Install, add checkboxes and nested radios (always visible, only enabled for Install)
  chkInstallTermWrap := TCheckBox.Create(Page_InstallOptions);
  chkInstallTermWrap.Parent := Page_InstallOptions.Surface;
  chkInstallTermWrap.Left := ScaleX(32);
  chkInstallTermWrap.Top := optionsCardTop + ScaleY(42);
  chkInstallTermWrap.Width := Page_InstallOptions.SurfaceWidth - ScaleX(60);
  TermWrapAlreadyInstalled := IsTermWrapInstalled();
  InstallHintOffset := 0;
  if TermWrapAlreadyInstalled then
  begin
    // TermWrap is installed — check whether versions/sizes match (upgrade) or are identical (re-install)
    if (GetInstalledTermWrapVersion() = '{#SourceTermWrapVersion}') and (GetInstalledTermWrapSize() = '{#SourceTermWrapSize}') then
    begin
      // Case 2: Same version and size — show "Re-install TermWrap", unchecked, with hint sub-label
      chkInstallTermWrap.Caption := 'Re-install TermWrap';
      chkInstallTermWrap.Checked := False;

      chkInstallTermWrapHint := TLabel.Create(Page_InstallOptions);
      chkInstallTermWrapHint.Parent := Page_InstallOptions.Surface;
      chkInstallTermWrapHint.Left := ScaleX(48);
      chkInstallTermWrapHint.Top := chkInstallTermWrap.Top + ScaleY(20);
      chkInstallTermWrapHint.Width := Page_InstallOptions.SurfaceWidth - ScaleX(90);
      chkInstallTermWrapHint.AutoSize := False;
      chkInstallTermWrapHint.Transparent := True;
      chkInstallTermWrapHint.WordWrap := True;
      chkInstallTermWrapHint.Caption := '(Already installed. Selecting this will re-install it)';
      chkInstallTermWrapHint.Font.Style := [fsItalic];

      InstallHintOffset := ScaleY(16);
    end
    else
    begin
      // Case 3: Different version or size — show "Upgrade TermWrap", checked, no sub-label
      chkInstallTermWrap.Caption := 'Upgrade TermWrap';
      chkInstallTermWrap.Checked := True;
    end;
  end
  else
  begin
    // Case 1: Not installed — show "Install TermWrap", checked, no sub-label
    chkInstallTermWrap.Caption := 'Install TermWrap';
    chkInstallTermWrap.Checked := True;
  end;

  // Card heights and the lower-row positions are finalised by
  // RelayoutInstallOptionsPage(), which is called once every control exists.

  chkCreateRdpShortcuts := TCheckBox.Create(Page_InstallOptions);
  chkCreateRdpShortcuts.Parent := Page_InstallOptions.Surface;
  chkCreateRdpShortcuts.Left := ScaleX(32);
  chkCreateRdpShortcuts.Top := optionsCardTop + ScaleY(62) + InstallHintOffset;
  chkCreateRdpShortcuts.Width := Page_InstallOptions.SurfaceWidth - ScaleX(60);
  chkCreateRdpShortcuts.Caption := 'Create RDP shortcuts';
  chkCreateRdpShortcuts.Checked := True;
  chkCreateRdpShortcuts.OnClick := @OnCreateRdpShortcutsClick;

  CreateRdpShortcutsGroup := TPanel.Create(Page_InstallOptions);
  CreateRdpShortcutsGroup.Parent := Page_InstallOptions.Surface;
  CreateRdpShortcutsGroup.Left := ScaleX(42);
  CreateRdpShortcutsGroup.Top := chkCreateRdpShortcuts.Top + ScaleY(20);
  CreateRdpShortcutsGroup.Width := Page_InstallOptions.SurfaceWidth - ScaleX(70);
  // Tall enough for the two side-by-side radios plus the optional wrapped sub-note
  CreateRdpShortcutsGroup.Height := ScaleY(46);
  CreateRdpShortcutsGroup.BorderStyle := bsNone;
  CreateRdpShortcutsGroup.Color := Page_InstallOptions.Surface.Color;
  CreateRdpShortcutsGroup.BevelInner := bvNone;
  CreateRdpShortcutsGroup.BevelOuter := bvNone;
  CreateRdpShortcutsGroup.BevelWidth := 0;

  rbCreateUsers := TRadioButton.Create(CreateRdpShortcutsGroup);
  rbCreateUsers.Parent := CreateRdpShortcutsGroup;
  rbCreateUsers.Left := ScaleX(8);
  rbCreateUsers.Top := ScaleY(2);
  rbCreateUsers.Width := ScaleX(150);
  rbCreateUsers.Caption := 'Create new users';
  rbCreateUsers.Checked := True;
  rbCreateUsers.OnClick := @OnCreateRdpShortcutsClick;

  // Placed beside "Create new users" to keep the Setup card compact
  rbUseExistingUsers := TRadioButton.Create(CreateRdpShortcutsGroup);
  rbUseExistingUsers.Parent := CreateRdpShortcutsGroup;
  rbUseExistingUsers.Left := ScaleX(166);
  rbUseExistingUsers.Top := ScaleY(2);
  rbUseExistingUsers.Width := ScaleX(150);
  rbUseExistingUsers.Caption := 'Use existing users';
  rbUseExistingUsers.Checked := False;
  rbUseExistingUsers.OnClick := @OnCreateRdpShortcutsClick;

  rbUseExistingUsersHint := TLabel.Create(CreateRdpShortcutsGroup);
  rbUseExistingUsersHint.Parent := CreateRdpShortcutsGroup;
  rbUseExistingUsersHint.Left := ScaleX(24);
  rbUseExistingUsersHint.Top := ScaleY(22);
  rbUseExistingUsersHint.Width := CreateRdpShortcutsGroup.Width - ScaleX(32);
  rbUseExistingUsersHint.AutoSize := False;
  rbUseExistingUsersHint.Transparent := True;
  rbUseExistingUsersHint.WordWrap := True;
  rbUseExistingUsersHint.Caption := '(Selected because your desktop already has RDP+ shortcuts)';
  rbUseExistingUsersHint.Font.Style := [fsItalic];
  rbUseExistingUsersHint.Visible := False;

  // --- Lower section cards: Settings and troubleshooting (left), Cleanup (right) ---

  // Set initial enabled state based on Create RDP shortcuts checkbox
  rbCreateUsers.Enabled := chkCreateRdpShortcuts.Checked;
  rbUseExistingUsers.Enabled := chkCreateRdpShortcuts.Checked;
  SyncSetupOptionHintStates();



  // --- Section card headers ---
  // Created after the radios so they always paint on top of the card backdrop.
  lblSetupHeader := TLabel.Create(Page_InstallOptions);
  lblSetupHeader.Parent := Page_InstallOptions.Surface;
  lblSetupHeader.Left := cardSetup.Left + ScaleX(10);
  lblSetupHeader.Top := cardSetup.Top + ScaleY(6);
  lblSetupHeader.Caption := 'Setup';
  lblSetupHeader.Font.Style := [fsBold];
  lblSetupHeader.ParentFont := False;
  lblSetupHeader.Font.Color := LabelColor;
  lblSetupHeader.Transparent := True;
  lblSetupHeader.AutoSize := True;

  lblManageHeader := TLabel.Create(Page_InstallOptions);
  lblManageHeader.Parent := Page_InstallOptions.Surface;
  lblManageHeader.Left := cardManage.Left + ScaleX(10);
  lblManageHeader.Top := cardManage.Top + ScaleY(6);
  lblManageHeader.Caption := 'Settings and troubleshooting';
  lblManageHeader.Font.Style := [fsBold];
  lblManageHeader.ParentFont := False;
  lblManageHeader.Font.Color := LabelColor;
  lblManageHeader.Transparent := True;
  lblManageHeader.AutoSize := True;

  lblCleanupHeader := TLabel.Create(Page_InstallOptions);
  lblCleanupHeader.Parent := Page_InstallOptions.Surface;
  lblCleanupHeader.Left := cardCleanup.Left + ScaleX(10);
  lblCleanupHeader.Top := cardCleanup.Top + ScaleY(6);
  lblCleanupHeader.Caption := 'Cleanup';
  lblCleanupHeader.Font.Style := [fsBold];
  lblCleanupHeader.ParentFont := False;
  lblCleanupHeader.Font.Color := LabelColor;
  lblCleanupHeader.Transparent := True;
  lblCleanupHeader.AutoSize := True;

  rbEditShortcutSettings := TRadioButton.Create(Page_InstallOptions);
  rbEditShortcutSettings.Parent := Page_InstallOptions.Surface;
  rbEditShortcutSettings.Left := cardManage.Left + ScaleX(10);
  rbEditShortcutSettings.Top := cardManage.Top + ScaleY(26);
  rbEditShortcutSettings.Width := cardManage.Width - ScaleX(18);
  rbEditShortcutSettings.Caption := 'Edit existing shortcut settings';
  rbEditShortcutSettings.Checked := False;
  rbEditShortcutSettings.OnClick := @OnInstallModeChange;

  rbEditSystemwideSettings := TRadioButton.Create(Page_InstallOptions);
  rbEditSystemwideSettings.Parent := Page_InstallOptions.Surface;
  rbEditSystemwideSettings.Left := cardManage.Left + ScaleX(10);
  rbEditSystemwideSettings.Top := cardManage.Top + ScaleY(43);
  rbEditSystemwideSettings.Width := cardManage.Width - ScaleX(18);
  rbEditSystemwideSettings.Caption := 'Edit System-wide RDP settings';
  rbEditSystemwideSettings.Checked := False;
  rbEditSystemwideSettings.OnClick := @OnInstallModeChange;

  rbShowRDPInfo := TRadioButton.Create(Page_InstallOptions);
  rbShowRDPInfo.Parent := Page_InstallOptions.Surface;
  rbShowRDPInfo.Left := cardManage.Left + ScaleX(10);
  rbShowRDPInfo.Top := cardManage.Top + ScaleY(60);
  rbShowRDPInfo.Width := cardManage.Width - ScaleX(18);
  rbShowRDPInfo.Caption := 'Show RDP Info';
  rbShowRDPInfo.Checked := False;
  rbShowRDPInfo.OnClick := @OnInstallModeChange;

  rbQuickFixes := TRadioButton.Create(Page_InstallOptions);
  rbQuickFixes.Parent := Page_InstallOptions.Surface;
  rbQuickFixes.Left := cardManage.Left + ScaleX(10);
  rbQuickFixes.Top := cardManage.Top + ScaleY(77);
  rbQuickFixes.Width := cardManage.Width - ScaleX(18);
  rbQuickFixes.Caption := 'Quick Fixes';
  rbQuickFixes.Checked := False;
  rbQuickFixes.OnClick := @OnInstallModeChange;

  rbRemoveUsers := TRadioButton.Create(Page_InstallOptions);
  rbRemoveUsers.Parent := Page_InstallOptions.Surface;
  rbRemoveUsers.Left := cardCleanup.Left + ScaleX(10);
  rbRemoveUsers.Top := cardCleanup.Top + ScaleY(26);
  rbRemoveUsers.Width := cardCleanup.Width - ScaleX(18);
  rbRemoveUsers.Caption := 'Remove user accounts';
  rbRemoveUsers.Checked := False;
  rbRemoveUsers.OnClick := @OnInstallModeChange;

  rbUninstall := TRadioButton.Create(Page_InstallOptions);
  rbUninstall.Parent := Page_InstallOptions.Surface;
  rbUninstall.Left := cardCleanup.Left + ScaleX(10);
  rbUninstall.Top := cardCleanup.Top + ScaleY(43);
  rbUninstall.Width := cardCleanup.Width - ScaleX(18);
  rbUninstall.Caption := 'Uninstall (keeps users)';
  rbUninstall.Checked := False;
  rbUninstall.OnClick := @OnInstallModeChange;

  // Every Setup Options control now exists, so apply the final card heights and
  // lower-row positions.
  RelayoutInstallOptionsPage();

  // ---------------------------------------------------------------------------
  // Page header: shrunken logo plus a single-line credit.  This replaces the
  // separate Welcome page that used to hold them.
  // ---------------------------------------------------------------------------
  LinkColor := RGBToColor(0,120,215);

  OptionsLogo := TBitmapImage.Create(Page_InstallOptions);
  OptionsLogo.Parent := Page_InstallOptions.Surface;
  OptionsLogo.Stretch := True;
  try
    ExtractTemporaryFile(FILE_ICON_BMP);
    OptionsLogo.Bitmap.LoadFromFile(ExpandConstant(TEMP_ICON_BMP));
  except
    Log('[Icon Load Error] Failed to load RDPWrapKitIcon.bmp for the Setup Options page');
  end;
  // Sized AFTER loading: LoadFromFile resets the control bounds to the bitmap size
  OptionsLogo.Left := ScaleX(6);
  OptionsLogo.Top := ScaleY(2);
  OptionsLogo.Width := ScaleX(48);
  OptionsLogo.Height := ScaleY(48);

  // Intro sentence carried over verbatim from the removed Welcome page
  OptionsIntroLabel := TLabel.Create(Page_InstallOptions);
  OptionsIntroLabel.Parent := Page_InstallOptions.Surface;
  OptionsIntroLabel.Left := ScaleX(62);
  OptionsIntroLabel.Top := ScaleY(6);
  // Two explicit lines with AutoSize: the label then always sizes itself to the
  // text, so no fixed width can clip it at the page edge.
  OptionsIntroLabel.Caption :=
    'RDPWrapKit sets up local RDP access, allowing you to run multiple' + #13#10 +
    'users on your computer via Remote Desktop Protocol (RDP).';
  OptionsIntroLabel.WordWrap := False;
  OptionsIntroLabel.AutoSize := True;
  OptionsIntroLabel.ParentFont := False;
  OptionsIntroLabel.Font.Size := WizardForm.Font.Size;
  OptionsIntroLabel.Font.Color := LabelColor;
  OptionsIntroLabel.Transparent := True;

  // Single credit line, rendered as a footer below the three section cards
  creditTop := Page_InstallOptions.SurfaceHeight - ScaleY(20);
  creditX := ScaleX(10);

  lblCreditLead := TLabel.Create(Page_InstallOptions);
  lblCreditLead.Parent := Page_InstallOptions.Surface;
  lblCreditLead.Left := creditX;
  lblCreditLead.Top := creditTop;
  lblCreditLead.Caption := 'Credit: Uses ';
  lblCreditLead.ParentFont := False;
  lblCreditLead.Font.Size := 8;
  lblCreditLead.Font.Color := LabelColor;
  lblCreditLead.Transparent := True;
  lblCreditLead.AutoSize := True;
  creditX := lblCreditLead.Left + lblCreditLead.Width;

  lblTermName := TLabel.Create(Page_InstallOptions);
  lblTermName.Parent := Page_InstallOptions.Surface;
  lblTermName.Left := creditX;
  lblTermName.Top := creditTop;
  lblTermName.Caption := 'llccd''s TermWrap';
  lblTermName.ParentFont := False;
  lblTermName.Font.Size := 8;
  lblTermName.Font.Color := LinkColor;
  lblTermName.Font.Style := [fsUnderline];
  lblTermName.Cursor := crHand;
  lblTermName.OnClick := @OpenTermWrap;
  lblTermName.Transparent := True;
  lblTermName.AutoSize := True;
  creditX := lblTermName.Left + lblTermName.Width;

  lblCreditMid1 := TLabel.Create(Page_InstallOptions);
  lblCreditMid1.Parent := Page_InstallOptions.Surface;
  lblCreditMid1.Left := creditX;
  lblCreditMid1.Top := creditTop;
  lblCreditMid1.Caption := '. Inspired by ';
  lblCreditMid1.ParentFont := False;
  lblCreditMid1.Font.Size := 8;
  lblCreditMid1.Font.Color := LabelColor;
  lblCreditMid1.Transparent := True;
  lblCreditMid1.AutoSize := True;
  creditX := lblCreditMid1.Left + lblCreditMid1.Width;

  lblBSGHName := TLabel.Create(Page_InstallOptions);
  lblBSGHName.Parent := Page_InstallOptions.Surface;
  lblBSGHName.Left := creditX;
  lblBSGHName.Top := creditTop;
  lblBSGHName.Caption := 'BSGH';
  lblBSGHName.ParentFont := False;
  lblBSGHName.Font.Size := 8;
  lblBSGHName.Font.Color := LinkColor;
  lblBSGHName.Font.Style := [fsUnderline];
  lblBSGHName.Cursor := crHand;
  lblBSGHName.OnClick := @OpenBSGH;
  lblBSGHName.Transparent := True;
  lblBSGHName.AutoSize := True;
  creditX := lblBSGHName.Left + lblBSGHName.Width;

  lblAnd := TLabel.Create(Page_InstallOptions);
  lblAnd.Parent := Page_InstallOptions.Surface;
  lblAnd.Left := creditX;
  lblAnd.Top := creditTop;
  lblAnd.Caption := ' and ';
  lblAnd.ParentFont := False;
  lblAnd.Font.Size := 8;
  lblAnd.Font.Color := LabelColor;
  lblAnd.Transparent := True;
  lblAnd.AutoSize := True;
  creditX := lblAnd.Left + lblAnd.Width;

  lblBSSName := TLabel.Create(Page_InstallOptions);
  lblBSSName.Parent := Page_InstallOptions.Surface;
  lblBSSName.Left := creditX;
  lblBSSName.Top := creditTop;
  lblBSSName.Caption := 'BSS Grinders';
  lblBSSName.ParentFont := False;
  lblBSSName.Font.Size := 8;
  lblBSSName.Font.Color := LinkColor;
  lblBSSName.Font.Style := [fsUnderline];
  lblBSSName.Cursor := crHand;
  lblBSSName.OnClick := @OpenBSSGrinders;
  lblBSSName.Transparent := True;
  lblBSSName.AutoSize := True;
  creditX := lblBSSName.Left + lblBSSName.Width;

  lblCreditMid2 := TLabel.Create(Page_InstallOptions);
  lblCreditMid2.Parent := Page_InstallOptions.Surface;
  lblCreditMid2.Left := creditX;
  lblCreditMid2.Top := creditTop;
  lblCreditMid2.Caption := '. Assembled by ';
  lblCreditMid2.ParentFont := False;
  lblCreditMid2.Font.Size := 8;
  lblCreditMid2.Font.Color := LabelColor;
  lblCreditMid2.Transparent := True;
  lblCreditMid2.AutoSize := True;
  creditX := lblCreditMid2.Left + lblCreditMid2.Width;

  lblProjectHome := TLabel.Create(Page_InstallOptions);
  lblProjectHome.Parent := Page_InstallOptions.Surface;
  lblProjectHome.Left := creditX;
  lblProjectHome.Top := creditTop;
  lblProjectHome.Caption := 'cpdx4';
  lblProjectHome.ParentFont := False;
  lblProjectHome.Font.Size := 8;
  lblProjectHome.Font.Color := LinkColor;
  lblProjectHome.Font.Style := [fsUnderline];
  lblProjectHome.Cursor := crHand;
  lblProjectHome.OnClick := @OpenProjectHome;
  lblProjectHome.Transparent := True;
  lblProjectHome.AutoSize := True;

  // Diagnostic: records the measured header geometry for this page
  WriteInstallerLog('Options header geometry: surfaceW=' + IntToStr(Page_InstallOptions.SurfaceWidth) +
    ' surfaceH=' + IntToStr(Page_InstallOptions.SurfaceHeight) +
    ' cardTop=' + IntToStr(optionsCardTop) + ' cardH=' + IntToStr(cardSetup.Height) +
    ' logoW=' + IntToStr(OptionsLogo.Width) + ' logoH=' + IntToStr(OptionsLogo.Height) +
    ' introLeft=' + IntToStr(OptionsIntroLabel.Left) + ' introW=' + IntToStr(OptionsIntroLabel.Width) +
    ' introH=' + IntToStr(OptionsIntroLabel.Height) +
    ' introFont=' + IntToStr(OptionsIntroLabel.Font.Size) + ' wizardFont=' + IntToStr(WizardForm.Font.Size) +
    ' creditTop=' + IntToStr(creditTop) + ' creditRight=' + IntToStr(lblProjectHome.Left + lblProjectHome.Width));







  // Initialize derived flags to reflect defaults so page skipping works immediately
  DoInstallTermWrap := chkInstallTermWrap.Checked;
  DoCreateRdpShortcuts := chkCreateRdpShortcuts.Checked;
  if DoCreateRdpShortcuts and rbCreateUsers.Checked then
    CreateUserMode := createUserModeNew
  else
    CreateUserMode := createUserModeExisting;
  
  // Create User Page (after InstallTypePage)
  UserPage := CreateInputQueryPage(
    Page_InstallOptions.ID,
    'Create RDP User Account',
    'Create a new user by entering a username (such as "macro1" or "rdp1") and password below.',
    ''
  );
  UserPage.Add('Create a Username: (eg. macro1)', False);
  UserPage.Add('Set a Password:', True);  // masked input
  // Move Username and Password controls up slightly to improve layout
  try
    // Shift the edit controls and their labels (username/password)
    UserPage.Edits[0].Top := UserPage.Edits[0].Top - ScaleY(10);
    UserPage.Edits[1].Top := UserPage.Edits[1].Top - ScaleY(20);
    UserPage.PromptLabels[0].Top := UserPage.PromptLabels[0].Top - ScaleY(10);
    UserPage.PromptLabels[1].Top := UserPage.PromptLabels[1].Top - ScaleY(20);
  except
  end;

  // Shortcut Settings page — reachable from Create Users, Existing Users, and Edit Shortcuts.
  // Anchored to UserPage.ID so it physically follows UserPage (and therefore ExistingUsers/
  // EditShortcuts, which are all before UserPage in traversal order).
  Page_ShortcutSettings := CreateCustomPage(
    UserPage.ID,
    'Shortcut Settings',
    'Configure the settings for your RDP desktop shortcuts.'
  );
  BuildShortcutSettingsBlock(Page_ShortcutSettings.Surface, ScaleY(10));


  // Create Edit System-wide Settings page as a custom page.
  // Using a custom page avoids InputOptionPage's built-in checklist control,
  // which can obscure non-windowed labels in some wizard themes.
  EditSystemwideSettingsPage := CreateCustomPage(
    Page_InstallOptions.ID,
    'Edit System-wide RDP settings',
    'Warning: Changes below should only be changed if you know what you are doing'#13#10 +
    'Make changes and then click [Next]'
  );
  if IsDarkColor(EditSystemwideSettingsPage.Surface.Color) then
    LabelColor := clWhite
  else
    LabelColor := clBlack;
  // Build controls for Edit System-wide Settings page
  begin
    leftPos := ScaleX(20);
    topPos := ScaleY(12);

    // indentation and value column for neat alignment
    childIndent := ScaleX(16);
    childLeft := leftPos + childIndent;
    valueLeft := childLeft + ScaleX(140);

    // General Settings
    lblGenHeader := TLabel.Create(EditSystemwideSettingsPage);
    lblGenHeader.Parent := EditSystemwideSettingsPage.Surface;
    lblGenHeader.Left := leftPos;
    lblGenHeader.Top := topPos;
    lblGenHeader.Caption := 'General Settings';
    lblGenHeader.Font.Style := [fsBold];
    lblGenHeader.ParentFont := False;
    lblGenHeader.Font.Color := LabelColor;
    lblGenHeader.Transparent := True;
    topPos := topPos + ScaleY(20);

    chkEnableRDP := TCheckBox.Create(EditSystemwideSettingsPage);
    chkEnableRDP.Parent := EditSystemwideSettingsPage.Surface;
    chkEnableRDP.Left := childLeft;
    chkEnableRDP.Top := topPos;
    chkEnableRDP.Width := ScaleX(420) - childIndent;
    chkEnableRDP.Caption := 'Enable Remote Desktop';
    chkEnableRDP.Checked := True;
    chkEnableRDP.ParentFont := False;
    chkEnableRDP.Font.Color := LabelColor;
    MakeHelpButton(EditSystemwideSettingsPage, topPos, 1);
    topPos := topPos + ScaleY(20);

    chkShowUsers := TCheckBox.Create(EditSystemwideSettingsPage);
    chkShowUsers.Parent := EditSystemwideSettingsPage.Surface;
    chkShowUsers.Left := childLeft;
    chkShowUsers.Top := topPos;
    chkShowUsers.Width := ScaleX(420) - childIndent;
    chkShowUsers.Caption := 'Show users on logon screen';
    chkShowUsers.Checked := True;
    chkShowUsers.ParentFont := False;
    chkShowUsers.Font.Color := LabelColor;
    MakeHelpButton(EditSystemwideSettingsPage, topPos, 2);
    topPos := topPos + ScaleY(20);

    chkPreventDuplicate := TCheckBox.Create(EditSystemwideSettingsPage);
    chkPreventDuplicate.Parent := EditSystemwideSettingsPage.Surface;
    chkPreventDuplicate.Left := childLeft;
    chkPreventDuplicate.Top := topPos;
    chkPreventDuplicate.Width := ScaleX(420) - childIndent;
    chkPreventDuplicate.Caption := 'Prevent duplicate connections per user';
    chkPreventDuplicate.Checked := True;
    chkPreventDuplicate.ParentFont := False;
    chkPreventDuplicate.Font.Color := LabelColor;
    MakeHelpButton(EditSystemwideSettingsPage, topPos, 3);
    topPos := topPos + ScaleY(26);

    chkDisableUdpTransport := TCheckBox.Create(EditSystemwideSettingsPage);
    chkDisableUdpTransport.Parent := EditSystemwideSettingsPage.Surface;
    chkDisableUdpTransport.Left := childLeft;
    chkDisableUdpTransport.Top := topPos;
    chkDisableUdpTransport.Width := ScaleX(420) - childIndent;
    chkDisableUdpTransport.Caption := 'RDP Transport: Use TCP instead of UDP';
    chkDisableUdpTransport.Checked := False;
    chkDisableUdpTransport.ParentFont := False;
    chkDisableUdpTransport.Font.Color := LabelColor;
    MakeHelpButton(EditSystemwideSettingsPage, topPos, 8);
    topPos := topPos + ScaleY(26);

    lblRdpPort := TLabel.Create(EditSystemwideSettingsPage);
    lblRdpPort.Parent := EditSystemwideSettingsPage.Surface;
    lblRdpPort.Left := childLeft;
    lblRdpPort.Top := topPos;
    lblRdpPort.Caption := 'RDP Port:';
    lblRdpPort.ParentFont := False;
    lblRdpPort.Font.Color := LabelColor;
    lblRdpPort.Transparent := True;

    edtRdpPort := TEdit.Create(EditSystemwideSettingsPage);
    edtRdpPort.Parent := EditSystemwideSettingsPage.Surface;
    edtRdpPort.Left := childLeft + ScaleX(60);
    edtRdpPort.Top := topPos - ScaleY(2);
    edtRdpPort.Width := Round(ScaleX(80) * 0.6); // reduce width by 40%
    edtRdpPort.Text := '3389';
    edtRdpPort.ParentFont := False;
    edtRdpPort.Font.Color := LabelColor;

    lblPortDefault := TLabel.Create(EditSystemwideSettingsPage);
    lblPortDefault.Parent := EditSystemwideSettingsPage.Surface;
    lblPortDefault.Left := childLeft + ScaleX(120);
    lblPortDefault.Top := topPos;
    lblPortDefault.Caption := '(default: 3389. Requires restart of RDP Service)';
    lblPortDefault.ParentFont := False;
    lblPortDefault.Font.Color := LabelColor;
    lblPortDefault.Transparent := True;
    MakeHelpButton(EditSystemwideSettingsPage, topPos - ScaleY(2), 4);
    topPos := topPos + ScaleY(36);

    // Performance
    TmpLabel := TLabel.Create(EditSystemwideSettingsPage);
    TmpLabel.Parent := EditSystemwideSettingsPage.Surface;
    TmpLabel.Left := leftPos;
    TmpLabel.Top := topPos;
    TmpLabel.Caption := 'Performance';
    TmpLabel.Font.Style := [fsBold];
    TmpLabel.ParentFont := False;
    TmpLabel.Font.Color := LabelColor;
    TmpLabel.Transparent := True;
    topPos := topPos + ScaleY(20);

    TmpLabel := TLabel.Create(EditSystemwideSettingsPage);
    TmpLabel.Parent := EditSystemwideSettingsPage.Surface;
    TmpLabel.Left := childLeft;
    TmpLabel.Top := topPos + ScaleY(3);
    TmpLabel.Caption := 'RemoteFX image quality:';
    TmpLabel.ParentFont := False;
    TmpLabel.Font.Color := LabelColor;
    TmpLabel.Transparent := True;
    cmbGPImageQuality := TComboBox.Create(EditSystemwideSettingsPage);
    cmbGPImageQuality.Parent := EditSystemwideSettingsPage.Surface;
    cmbGPImageQuality.Left := childLeft + ScaleX(130);
    cmbGPImageQuality.Top := topPos;
    cmbGPImageQuality.Width := ScaleX(420) - childIndent - ScaleX(140);
    cmbGPImageQuality.Style := csDropDownList;
    cmbGPImageQuality.Items.Add('Not Set (system default)');
    cmbGPImageQuality.Items.Add('0 - Low');
    cmbGPImageQuality.Items.Add('1 - Medium');
    cmbGPImageQuality.Items.Add('2 - High');
    cmbGPImageQuality.Items.Add('3 - Lossless');
    cmbGPImageQuality.ItemIndex := 0;
    MakeHelpButton(EditSystemwideSettingsPage, topPos, 5);
    topPos := topPos + ScaleY(24);

    TmpLabel := TLabel.Create(EditSystemwideSettingsPage);
    TmpLabel.Parent := EditSystemwideSettingsPage.Surface;
    TmpLabel.Left := childLeft;
    TmpLabel.Top := topPos + ScaleY(3);
    TmpLabel.Caption := 'RemoteFX compression:';
    TmpLabel.ParentFont := False;
    TmpLabel.Font.Color := LabelColor;
    TmpLabel.Transparent := True;
    cmbGPCompression := TComboBox.Create(EditSystemwideSettingsPage);
    cmbGPCompression.Parent := EditSystemwideSettingsPage.Surface;
    cmbGPCompression.Left := childLeft + ScaleX(130);
    cmbGPCompression.Top := topPos;
    cmbGPCompression.Width := ScaleX(420) - childIndent - ScaleX(140);
    cmbGPCompression.Style := csDropDownList;
    cmbGPCompression.Items.Add('Not Set (system default)');
    cmbGPCompression.Items.Add('0 - No compression');
    cmbGPCompression.Items.Add('1 - Optimised for memory');
    cmbGPCompression.Items.Add('2 - Balanced (memory / bandwidth)');
    cmbGPCompression.Items.Add('3 - Optimised for bandwidth');
    cmbGPCompression.ItemIndex := 0;
    MakeHelpButton(EditSystemwideSettingsPage, topPos, 6);
    topPos := topPos + ScaleY(28);

    // Actions
    lblActionsHeader := TLabel.Create(EditSystemwideSettingsPage);
    lblActionsHeader.Parent := EditSystemwideSettingsPage.Surface;
    lblActionsHeader.Left := leftPos;
    lblActionsHeader.Top := topPos;
    lblActionsHeader.Caption := 'Actions';
    lblActionsHeader.Font.Style := [fsBold];
    lblActionsHeader.ParentFont := False;
    lblActionsHeader.Font.Color := LabelColor;
    lblActionsHeader.Transparent := True;
    topPos := topPos + ScaleY(20);

    chkRestartRDP := TCheckBox.Create(EditSystemwideSettingsPage);
    chkRestartRDP.Parent := EditSystemwideSettingsPage.Surface;
    chkRestartRDP.Left := childLeft;
    chkRestartRDP.Top := topPos;
    chkRestartRDP.Width := ScaleX(420) - childIndent;
    chkRestartRDP.Caption := 'Restart RDP Service';
    chkRestartRDP.Checked := False;
    chkRestartRDP.ParentFont := False;
    chkRestartRDP.Font.Color := LabelColor;
    MakeHelpButton(EditSystemwideSettingsPage, topPos, 7);
    topPos := topPos + ScaleY(20);
  end

  // -------------------------------------------------------------------------
  // Create "Quick Fixes" page
  // Provides quick one-click fixes for common RDP-related issues.
  // -------------------------------------------------------------------------
  QuickFixesPage := CreateCustomPage(
    Page_InstallOptions.ID,
    'Quick Fixes',
    'Select a quick fix to apply, then click [Next] to execute it.'
  );
  if IsDarkColor(QuickFixesPage.Surface.Color) then
    LabelColor := clWhite
  else
    LabelColor := clBlack;
  begin
    leftPos := ScaleX(20);
    topPos := ScaleY(12);
    childIndent := ScaleX(16);
    childLeft := leftPos + childIndent;

    lblQFHeader := TLabel.Create(QuickFixesPage);
    lblQFHeader.Parent := QuickFixesPage.Surface;
    lblQFHeader.Left := leftPos;
    lblQFHeader.Top := topPos;
    lblQFHeader.Caption := 'Select a fix:';
    lblQFHeader.Font.Style := [fsBold];
    lblQFHeader.ParentFont := False;
    lblQFHeader.Font.Color := LabelColor;
    lblQFHeader.Transparent := True;
    topPos := topPos + ScaleY(24);

    rbQFRestartRDP := TRadioButton.Create(QuickFixesPage);
    rbQFRestartRDP.Parent := QuickFixesPage.Surface;
    rbQFRestartRDP.Left := childLeft;
    rbQFRestartRDP.Top := topPos;
    rbQFRestartRDP.Width := ScaleX(420) - childIndent;
    rbQFRestartRDP.Caption := 'Restart RDP Service';
    rbQFRestartRDP.Checked := True;
    rbQFRestartRDP.ParentFont := False;
    rbQFRestartRDP.Font.Color := LabelColor;
    MakeHelpButton(QuickFixesPage, topPos, 10);
    topPos := topPos + ScaleY(24);

    rbQFAccountNeverExpires := TRadioButton.Create(QuickFixesPage);
    rbQFAccountNeverExpires.Parent := QuickFixesPage.Surface;
    rbQFAccountNeverExpires.Left := childLeft;
    rbQFAccountNeverExpires.Top := topPos;
    rbQFAccountNeverExpires.Width := ScaleX(420) - childIndent;
    rbQFAccountNeverExpires.Caption := 'Set all Local Accounts to Never Expire';
    rbQFAccountNeverExpires.Checked := False;
    rbQFAccountNeverExpires.ParentFont := False;
    rbQFAccountNeverExpires.Font.Color := LabelColor;
    MakeHelpButton(QuickFixesPage, topPos, 11);
    topPos := topPos + ScaleY(24);

    rbQFRestoreTermService := TRadioButton.Create(QuickFixesPage);
    rbQFRestoreTermService.Parent := QuickFixesPage.Surface;
    rbQFRestoreTermService.Left := childLeft;
    rbQFRestoreTermService.Top := topPos;
    rbQFRestoreTermService.Width := ScaleX(420) - childIndent;
    rbQFRestoreTermService.Caption := 'Restore deleted Remote Desktop Service';
    rbQFRestoreTermService.Checked := False;
    rbQFRestoreTermService.ParentFont := False;
    rbQFRestoreTermService.Font.Color := LabelColor;
    MakeHelpButton(QuickFixesPage, topPos, 12);
    topPos := topPos + ScaleY(24);

    rbQFLowFPS := TRadioButton.Create(QuickFixesPage);
    rbQFLowFPS.Parent := QuickFixesPage.Surface;
    rbQFLowFPS.Left := childLeft;
    rbQFLowFPS.Top := topPos;
    rbQFLowFPS.Width := ScaleX(420) - childIndent;
    rbQFLowFPS.Caption := 'Low FPS and Lag Troubleshooting';
    rbQFLowFPS.Checked := False;
    rbQFLowFPS.ParentFont := False;
    rbQFLowFPS.Font.Color := LabelColor;
    MakeHelpButton(QuickFixesPage, topPos, 13);
  end

  // -------------------------------------------------------------------------
  // Create "Low FPS and Lag Troubleshooting" quick fix page
  // Shown only when the matching Quick Fix is selected on the previous page.
  // Lists each relevant RDP policy value along with its current value (green
  // when already recommended, red when it needs fixing) and the recommended
  // value. Clicking [Next] writes every recommended value.
  // -------------------------------------------------------------------------
  QuickFixLowFPSPage := CreateCustomPage(
    QuickFixesPage.ID,
    'Low FPS and Lag Troubleshooting',
    'Experiencing low FPS or lag? Click [Next] to apply settings that might help.'
  );
  if IsDarkColor(QuickFixLowFPSPage.Surface.Color) then
    LabelColor := clWhite
  else
    LabelColor := clBlack;
  begin
    lowFPSNameLeft := ScaleX(20);
    lowFPSCurrentLeft := ScaleX(20) + ScaleX(190);
    lowFPSRecommendedLeft := ScaleX(20) + ScaleX(310);
    lowFPSRowTop := ScaleY(40);
    lowFPSRowHeight := ScaleY(24);

    // Column headers
    lblLowFPSColName := TLabel.Create(QuickFixLowFPSPage);
    lblLowFPSColName.Parent := QuickFixLowFPSPage.Surface;
    lblLowFPSColName.Left := lowFPSNameLeft;
    lblLowFPSColName.Top := ScaleY(16);
    lblLowFPSColName.Caption := 'Setting';
    lblLowFPSColName.Font.Style := [fsBold];
    lblLowFPSColName.ParentFont := False;
    lblLowFPSColName.Font.Color := LabelColor;
    lblLowFPSColName.Transparent := True;

    lblLowFPSColCurrent := TLabel.Create(QuickFixLowFPSPage);
    lblLowFPSColCurrent.Parent := QuickFixLowFPSPage.Surface;
    lblLowFPSColCurrent.Left := lowFPSCurrentLeft;
    lblLowFPSColCurrent.Top := ScaleY(16);
    lblLowFPSColCurrent.Caption := 'Current Value';
    lblLowFPSColCurrent.Font.Style := [fsBold];
    lblLowFPSColCurrent.ParentFont := False;
    lblLowFPSColCurrent.Font.Color := LabelColor;
    lblLowFPSColCurrent.Transparent := True;

    lblLowFPSColRec := TLabel.Create(QuickFixLowFPSPage);
    lblLowFPSColRec.Parent := QuickFixLowFPSPage.Surface;
    lblLowFPSColRec.Left := lowFPSRecommendedLeft;
    lblLowFPSColRec.Top := ScaleY(16);
    lblLowFPSColRec.Caption := 'Recommended';
    lblLowFPSColRec.Font.Style := [fsBold];
    lblLowFPSColRec.ParentFont := False;
    lblLowFPSColRec.Font.Color := LabelColor;
    lblLowFPSColRec.Transparent := True;

    // Value rows
    SetLength(LowFPSNameLabels, LOWFPS_COUNT);
    SetLength(LowFPSCurrentLabels, LOWFPS_COUNT);
    SetLength(LowFPSRecommendedLabels, LOWFPS_COUNT);
    for lowFPSIndex := 0 to LOWFPS_COUNT - 1 do
    begin
      LowFPSNameLabels[lowFPSIndex] := TLabel.Create(QuickFixLowFPSPage);
      LowFPSNameLabels[lowFPSIndex].Parent := QuickFixLowFPSPage.Surface;
      LowFPSNameLabels[lowFPSIndex].Left := lowFPSNameLeft;
      LowFPSNameLabels[lowFPSIndex].Top := lowFPSRowTop + lowFPSIndex * lowFPSRowHeight;
      LowFPSNameLabels[lowFPSIndex].Caption := LowFPSFriendlyName(lowFPSIndex);
      LowFPSNameLabels[lowFPSIndex].ParentFont := False;
      LowFPSNameLabels[lowFPSIndex].Font.Color := LabelColor;
      LowFPSNameLabels[lowFPSIndex].Transparent := True;

      LowFPSCurrentLabels[lowFPSIndex] := TLabel.Create(QuickFixLowFPSPage);
      LowFPSCurrentLabels[lowFPSIndex].Parent := QuickFixLowFPSPage.Surface;
      LowFPSCurrentLabels[lowFPSIndex].Left := lowFPSCurrentLeft;
      LowFPSCurrentLabels[lowFPSIndex].Top := LowFPSNameLabels[lowFPSIndex].Top;
      LowFPSCurrentLabels[lowFPSIndex].Caption := '...';
      LowFPSCurrentLabels[lowFPSIndex].Font.Style := [fsBold];
      LowFPSCurrentLabels[lowFPSIndex].ParentFont := False;
      LowFPSCurrentLabels[lowFPSIndex].Font.Color := LabelColor;
      LowFPSCurrentLabels[lowFPSIndex].Transparent := True;

      LowFPSRecommendedLabels[lowFPSIndex] := TLabel.Create(QuickFixLowFPSPage);
      LowFPSRecommendedLabels[lowFPSIndex].Parent := QuickFixLowFPSPage.Surface;
      LowFPSRecommendedLabels[lowFPSIndex].Left := lowFPSRecommendedLeft;
      LowFPSRecommendedLabels[lowFPSIndex].Top := LowFPSNameLabels[lowFPSIndex].Top;
      LowFPSRecommendedLabels[lowFPSIndex].Caption := LowFPSRecommendedText(lowFPSIndex);
      LowFPSRecommendedLabels[lowFPSIndex].ParentFont := False;
      LowFPSRecommendedLabels[lowFPSIndex].Font.Color := LabelColor;
      LowFPSRecommendedLabels[lowFPSIndex].Transparent := True;
    end;
  end

  // -------------------------------------------------------------------------
  // Create "Show RDP Info" page
  // Shows system status and allows configuring RemoteFX / startup GP settings.
  // -------------------------------------------------------------------------
  Page_ShowRDPInfo := CreateCustomPage(
    Page_InstallOptions.ID,
    'Show RDP Info',
    'View system status and configure RDP performance settings.'
  );
  begin
    if IsDarkColor(Page_ShowRDPInfo.Surface.Color) then
      LabelColor := clWhite
    else
      LabelColor := clBlack;

    // Indents are tighter than they look: the Windows Version value is a full
    // sentence ('Windows 11 Pro 24H2 (10.0.26100.2314) [en-CA]') and it still has
    // to sit on one line next to its label. The name column only needs to fit the
    // longest caption ('Wrapper file info:').
    leftPos := ScaleX(14);
    topPos := ScaleY(5);
    childIndent := ScaleX(10);
    childLeft := leftPos + childIndent;
    valueLeft := childLeft + ScaleX(104);

    // --- System Status header (moved from Edit System-wide RDP Settings page) ---
    lblSysHeader := TLabel.Create(Page_ShowRDPInfo);
    lblSysHeader.Parent := Page_ShowRDPInfo.Surface;
    lblSysHeader.Left := leftPos;
    lblSysHeader.Top := topPos;
    lblSysHeader.Caption := 'System Status';
    lblSysHeader.Font.Style := [fsBold];
    lblSysHeader.ParentFont := False;
    lblSysHeader.Font.Color := LabelColor;
    lblSysHeader.Transparent := True;
    topPos := topPos + ScaleY(20);

    lblWinVerName := TLabel.Create(Page_ShowRDPInfo);
    lblWinVerName.Parent := Page_ShowRDPInfo.Surface;
    lblWinVerName.Left := childLeft;
    lblWinVerName.Top := topPos;
    lblWinVerName.Caption := 'Windows Version:';
    lblWinVerName.ParentFont := False;
    lblWinVerName.Font.Color := LabelColor;
    lblWinVerName.Transparent := True;
    // Every status VALUE is bold: this page gets screenshotted and re-compressed
    // in chat, and thin 9pt white text on the dark wizard style turns to grey
    // mush. seFont is removed for the same reason the red hints below do it - a
    // VCL style repaint silently drops a custom font on refresh.
    //
    // This value stays on the label's own row and is never wrapped: it is one
    // line ('Windows 11 Pro 24H2 (10.0.26100.2314) [en-CA]'). AutoSize is left at
    // its default (True) and WordWrap off, so the label sizes itself to the text
    // and cannot break onto a second line; the value column is ~376px wide at
    // 100% DPI (surface 516) for a ~296px string. The natural width is logged by
    // PopulateCurrentPage, so any future captions that outgrow the column show up
    // in the install log instead of silently clipping.
    lblWinVer := TLabel.Create(Page_ShowRDPInfo);
    lblWinVer.Parent := Page_ShowRDPInfo.Surface;
    lblWinVer.Left := valueLeft;
    lblWinVer.Top := topPos;
    lblWinVer.Caption := '...';
    lblWinVer.ParentFont := False;
    lblWinVer.StyleElements := lblWinVer.StyleElements - [seFont];
    lblWinVer.Font.Style := [fsBold];
    lblWinVer.Font.Color := LabelColor;
    lblWinVer.Transparent := True;
    topPos := topPos + ScaleY(18);

    lblRDPServiceName := TLabel.Create(Page_ShowRDPInfo);
    lblRDPServiceName.Parent := Page_ShowRDPInfo.Surface;
    lblRDPServiceName.Left := childLeft;
    lblRDPServiceName.Top := topPos;
    lblRDPServiceName.Caption := 'RDP Service:';
    lblRDPServiceName.ParentFont := False;
    lblRDPServiceName.Font.Color := LabelColor;
    lblRDPServiceName.Transparent := True;
    lblRDPService := TLabel.Create(Page_ShowRDPInfo);
    lblRDPService.Parent := Page_ShowRDPInfo.Surface;
    lblRDPService.Left := valueLeft;
    lblRDPService.Top := topPos;
    lblRDPService.Caption := '...';
    lblRDPService.ParentFont := False;
    lblRDPService.StyleElements := lblRDPService.StyleElements - [seFont];
    lblRDPService.Font.Style := [fsBold];
    lblRDPService.Font.Color := LabelColor;
    lblRDPService.Transparent := True;
    topPos := topPos + ScaleY(18);

    lblWinRDPVerName := TLabel.Create(Page_ShowRDPInfo);
    lblWinRDPVerName.Parent := Page_ShowRDPInfo.Surface;
    lblWinRDPVerName.Left := childLeft;
    lblWinRDPVerName.Top := topPos;
    lblWinRDPVerName.Caption := 'RDP DLL Version:';
    lblWinRDPVerName.ParentFont := False;
    lblWinRDPVerName.Font.Color := LabelColor;
    lblWinRDPVerName.Transparent := True;
    lblWinRDPVer := TLabel.Create(Page_ShowRDPInfo);
    lblWinRDPVer.Parent := Page_ShowRDPInfo.Surface;
    lblWinRDPVer.Left := valueLeft;
    lblWinRDPVer.Top := topPos;
    lblWinRDPVer.Caption := '...';
    lblWinRDPVer.ParentFont := False;
    lblWinRDPVer.StyleElements := lblWinRDPVer.StyleElements - [seFont];
    lblWinRDPVer.Font.Style := [fsBold];
    lblWinRDPVer.Font.Color := LabelColor;
    lblWinRDPVer.Transparent := True;
    topPos := topPos + ScaleY(18);

    lblWrapperVerName := TLabel.Create(Page_ShowRDPInfo);
    lblWrapperVerName.Parent := Page_ShowRDPInfo.Surface;
    lblWrapperVerName.Left := childLeft;
    lblWrapperVerName.Top := topPos;
    lblWrapperVerName.Caption := 'Wrapper file info:';
    lblWrapperVerName.ParentFont := False;
    lblWrapperVerName.Font.Color := LabelColor;
    lblWrapperVerName.Transparent := True;
    lblWrapperVer := TLabel.Create(Page_ShowRDPInfo);
    lblWrapperVer.Parent := Page_ShowRDPInfo.Surface;
    lblWrapperVer.Left := valueLeft;
    lblWrapperVer.Top := topPos;
    lblWrapperVer.Caption := '...';
    lblWrapperVer.ParentFont := False;
    lblWrapperVer.StyleElements := lblWrapperVer.StyleElements - [seFont];
    lblWrapperVer.Font.Style := [fsBold];
    lblWrapperVer.Font.Color := LabelColor;
    lblWrapperVer.Transparent := True;
    topPos := topPos + ScaleY(18);

    lblListenerName := TLabel.Create(Page_ShowRDPInfo);
    lblListenerName.Parent := Page_ShowRDPInfo.Surface;
    lblListenerName.Left := childLeft;
    lblListenerName.Top := topPos;
    lblListenerName.Caption := 'Listening Status:';
    lblListenerName.ParentFont := False;
    lblListenerName.Font.Color := LabelColor;
    lblListenerName.Transparent := True;
    lblListener := TLabel.Create(Page_ShowRDPInfo);
    lblListener.Parent := Page_ShowRDPInfo.Surface;
    lblListener.Left := valueLeft;
    lblListener.Top := topPos;
    lblListener.Caption := '...';
    lblListener.ParentFont := False;
    lblListener.StyleElements := lblListener.StyleElements - [seFont];
    lblListener.Font.Style := [fsBold];
    lblListener.Font.Color := LabelColor;
    lblListener.Transparent := True;
    topPos := topPos + ScaleY(26);

    // Red guidance lines shown in the empty area below the status rows.
    //   1. Remote Desktop service (TermService) missing -> use Quick Fixes to reinstall it.
    //   2. TermWrap missing (vanilla termsrv.dll, legacy RDP Wrapper, a custom DLL,
    //      or a configured TermWrap.dll that is not on disk) -> install it from the
    //      main setup page.
    // Both labels are hidden by default; CurPageChanged toggles them and stacks them
    // so the second hint always sits directly under the first when both are shown.
    lblServiceMissingHint := TLabel.Create(Page_ShowRDPInfo);
    lblServiceMissingHint.Parent := Page_ShowRDPInfo.Surface;
    lblServiceMissingHint.Left := leftPos;
    lblServiceMissingHint.Top := topPos + ScaleY(4);
    lblServiceMissingHint.Width := Page_ShowRDPInfo.Surface.Width - ScaleX(40);
    lblServiceMissingHint.Height := ScaleY(32);
    lblServiceMissingHint.AutoSize := False;
    lblServiceMissingHint.WordWrap := True;
    lblServiceMissingHint.Caption :=
      'The Remote Desktop service (TermService) is not installed. Run the Quick Fixes ' +
      'option to reinstall the RDP service.';
    lblServiceMissingHint.ParentFont := False;
    // Keep the red font from being overridden by the active VCL style.
    lblServiceMissingHint.StyleElements := lblServiceMissingHint.StyleElements - [seFont];
    lblServiceMissingHint.Font.Style := [fsBold];
    lblServiceMissingHint.Font.Color := clRed;
    lblServiceMissingHint.Transparent := True;
    lblServiceMissingHint.Visible := False;

    lblTermWrapMissingHint := TLabel.Create(Page_ShowRDPInfo);
    lblTermWrapMissingHint.Parent := Page_ShowRDPInfo.Surface;
    lblTermWrapMissingHint.Left := leftPos;
    lblTermWrapMissingHint.Top := topPos + ScaleY(4);
    lblTermWrapMissingHint.Width := Page_ShowRDPInfo.Surface.Width - ScaleX(40);
    lblTermWrapMissingHint.Height := ScaleY(32);
    lblTermWrapMissingHint.AutoSize := False;
    lblTermWrapMissingHint.WordWrap := True;
    lblTermWrapMissingHint.Caption :=
      'TermWrap is not installed. Install it from the main setup page using the ' +
      '''Install and configure TermWrap'' option.';
    lblTermWrapMissingHint.ParentFont := False;
    lblTermWrapMissingHint.StyleElements := lblTermWrapMissingHint.StyleElements - [seFont];
    lblTermWrapMissingHint.Font.Style := [fsBold];
    lblTermWrapMissingHint.Font.Color := clRed;
    lblTermWrapMissingHint.Transparent := True;
    lblTermWrapMissingHint.Visible := False;

  end;

  // Create Tool 1 Page: Create RDP desktop shortcuts for existing local users
  Page_CreateShortcutsForExistingUsers := CreateCustomPage(
    Page_InstallOptions.ID,
    'Create RDP Desktop Shortcuts',
    'This is a list of users found on this PC. Checkmark the accounts you want to make desktop shortcuts for and type their password.'
  );
  

  EditShortcutPage := CreateCustomPage(
    Page_InstallOptions.ID,
    'Edit existing shortcut settings',
    'Select one or more Desktop .rdp shortcuts to edit.'
  );
  

  
  // -------------------------------------------------------------------------
  // Create "Remove user accounts" page
  // Lists local users with checkboxes; user can select which to delete.
  // -------------------------------------------------------------------------
  Page_RemoveUsers := CreateCustomPage(
    Page_InstallOptions.ID,
    'Remove user accounts',
    'Select one or more user accounts to delete. Each account has an optional checkbox to also delete that user''s registry entries and profile files.'
  );
  begin
    leftPos := ScaleX(16);
    topPos := ScaleY(10);
    colUserWidth := ScaleX(140);
    colDelRegWidth := ScaleX(180);

    lblRemoveUsersHeader := TLabel.Create(Page_RemoveUsers);
    lblRemoveUsersHeader.Parent := Page_RemoveUsers.Surface;
    lblRemoveUsersHeader.Left := leftPos;
    lblRemoveUsersHeader.Top := topPos;
    lblRemoveUsersHeader.Caption := 'Select accounts to remove:';
    lblRemoveUsersHeader.Font.Style := [fsBold];
    lblRemoveUsersHeader.Font.Color := LabelColor;
    lblRemoveUsersHeader.Transparent := True;
    topPos := topPos + ScaleY(22);

    // Column headers
    lblColUser := TLabel.Create(Page_RemoveUsers);
    lblColUser.Parent := Page_RemoveUsers.Surface;
    lblColUser.Left := leftPos;
    lblColUser.Top := topPos;
    lblColUser.Caption := 'User Account';
    lblColUser.Font.Color := LabelColor;
    lblColUser.Transparent := True;

    lblColDelReg := TLabel.Create(Page_RemoveUsers);
    lblColDelReg.Parent := Page_RemoveUsers.Surface;
    lblColDelReg.Left := leftPos + colUserWidth;
    lblColDelReg.Top := topPos;
    lblColDelReg.Caption := 'Also delete registry/files';
    lblColDelReg.Font.Color := LabelColor;
    lblColDelReg.Transparent := True;
    topPos := topPos + ScaleY(20);
  end;

  // Confirmation page shown before deletion
  RemoveUsersConfirmPage := CreateCustomPage(
    Page_RemoveUsers.ID,
    'Confirm account removal',
    'Review the accounts that will be permanently deleted.'
  );
  begin
    leftPos := ScaleX(16);
    topPos := ScaleY(10);

    // Confirmation list label (will be set dynamically)
    lblConfirmList := TLabel.Create(RemoveUsersConfirmPage);
    lblConfirmList.Parent := RemoveUsersConfirmPage.Surface;
    lblConfirmList.Left := leftPos;
    lblConfirmList.Top := topPos;
    lblConfirmList.Width := ScaleX(460);
    lblConfirmList.Height := ScaleY(200);
    lblConfirmList.AutoSize := False;
    lblConfirmList.WordWrap := True;
    lblConfirmList.Font.Color := LabelColor;
    lblConfirmList.Transparent := True;
    lblConfirmList.Caption := '';
    topPos := topPos + ScaleY(210);

    // Note: Proceed/Cancel buttons removed — user confirms by clicking [Next] on the main wizard.
  end;

  
  // Advanced editing page (shown only when user checks "Open advanced shortcut options")
  // Positioned after ShortcutSettings page so it appears just before the Installing page.
  Page_EditShortcutAdvanced := CreateCustomPage(
    Page_ShortcutSettings.ID,
    'Advanced Shortcut Editing',
    'Manual editing instructions for your RDP shortcut.'
  );
  // Advanced editing page for NEW shortcuts (install flow) — positioned after Installing page
  // since the .rdp file doesn't exist until shortcut is created during installation.
  Page_CreateShortcutAdvanced := CreateCustomPage(
    wpInstalling,
    'Advanced Shortcut Editing',
    'Manual editing instructions for your RDP shortcut.'
  );
  
  // Initialize lists for tracking
  LocalUsersList := TStringList.Create;        // Will be populated when Create Shortcuts page is shown
  LocalUserDisplayList := TStringList.Create;  // Parallel display labels (email for online accounts)
  DesktopRdpFiles := TStringList.Create;
  SetLength(UserCheckBoxes, 0);
  SetLength(UserPasswordEdits, 0);
  SetLength(UserPasswordStatus, 0);
  SetLength(ShortcutCheckBoxes, 0);
  CurrentShortcutPage := 0;
  ShortcutsPerPage := 8;
  SelectedShortcutIndex := -1;
  SelectedShortcutPath := '';
  SelectedShortcutPaths := TStringList.Create;
  EditShortcutControlsBuilt := False;
  EditShortcutAdvancedControlsBuilt := False;
  CreateShortcutAdvancedControlsBuilt := False;
  RemoveUsersControlsBuilt := False;
  ShowPerformanceSettings := False;  // collapsed by default
  ShowBasicSettings := False;         // collapsed by default
  ShortcutsList := TStringList.Create;
  

  // Add label for options section
  OptionsLabel := TLabel.Create(UserPage);
  OptionsLabel.Parent := UserPage.Surface;
  OptionsLabel.Left := ScaleX(260);
  OptionsLabel.Top := ScaleY(246);
  OptionsLabel.Caption := 'What would you like to do next?';
  OptionsLabel.Font.Style := [fsBold];

  // Add "Create more users" radio button
  AddMoreRadio := TRadioButton.Create(UserPage);
  AddMoreRadio.Parent := UserPage.Surface;
  AddMoreRadio.Left := ScaleX(270);
  AddMoreRadio.Top := OptionsLabel.Top + ScaleY(20);
  AddMoreRadio.Width := ScaleX(400);
  AddMoreRadio.Caption := 'I want to create another user';
  AddMoreRadio.Checked := False;

  // Add "Done creating users" radio button
  DoneRadio := TRadioButton.Create(UserPage);
  DoneRadio.Parent := UserPage.Surface;
  DoneRadio.Left := ScaleX(270);
  DoneRadio.Top := AddMoreRadio.Top + ScaleY(22);
  DoneRadio.Width := ScaleX(400);
  DoneRadio.Caption := 'I''m done creating users, continue setup';
  DoneRadio.Checked := True;  // Default selection

  // "Make this account an Administrator" - left column, aligned with the options
  // block, and UNCHECKED by default. A remote account needs only the Remote
  // Desktop logon right to connect; making it an administrator hands whoever
  // connects full control of this PC.
  AdminCheckBox := TCheckBox.Create(UserPage);
  AdminCheckBox.Parent := UserPage.Surface;
  AdminCheckBox.Left := ScaleX(20);
  AdminCheckBox.Top := OptionsLabel.Top;
  AdminCheckBox.Width := ScaleX(230);
  AdminCheckBox.Caption := 'Make this account an Administrator';
  AdminCheckBox.Checked := False;
   
  // Initialize UsersList
  UsersList := TStringList.Create;
  CreatedUsersList := TStringList.Create;
  CreatedShortcutPaths := TStringList.Create;
  UserCreateFailures := TStringList.Create;
  UserCreateFailureShown := False;
  CurrentUserIndex := 0;
  // Shortcuts selections
  // ShortcutsList already initialized above; nothing else needed

  // Initialize Remove Users lists
  RemoveUsersUsersList := TStringList.Create;
  RemoveUsersUsersDisplay := TStringList.Create;
  RemoveUsersSelectedForDeletion := TStringList.Create;
  RemoveUsersFailedDeletes := TStringList.Create;
  RemoveUsersFailureShown := False;
  RemoveUsersCurrentUserName := '';
  
  // Debug: Set to True to force VC++ download
  DebugMode := False;

  // Initialize group names with defaults (will be resolved on-demand if needed)
  // Deferring PowerShell calls to avoid blocking the first UI from showing.
  // Both names start empty so they can be resolved from the well-known SIDs by
  // LogCapabilityProbe (pure .NET SID translation, which does not need the
  // LocalAccounts cmdlets), with a PowerShell fallback and then an English default.
  GroupAdministratorsName := '';
  GroupRDPUsersName := '';

  // Build the progress steps area on the Installing page (under the progress bar)
  leftPos := WizardForm.ProgressGauge.Left;
  topPos := WizardForm.ProgressGauge.Top + WizardForm.ProgressGauge.Height + ScaleY(12);
  widthVal := WizardForm.ProgressGauge.Width;

  StepsHeaderLabel := TLabel.Create(WizardForm);
  StepsHeaderLabel.Parent := WizardForm.InstallingPage;
  StepsHeaderLabel.Left := leftPos;
  StepsHeaderLabel.Top := topPos;
  StepsHeaderLabel.Caption := 'Steps:';
  StepsHeaderLabel.Font.Style := [fsBold];
  StepsHeaderLabel.Visible := True;

  topPos := topPos + ScaleY(18);
  // Capture layout metrics for later dynamic reflow
  StepLeftPos := leftPos;
  StepTopBase := topPos;
  StepWidthVal := widthVal;
  StepStopSvc := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal);          topPos := topPos + ScaleY(16);
  StepDisableRdpWrapperTask := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal); topPos := topPos + ScaleY(16);
  StepEnsureVC := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal);         topPos := topPos + ScaleY(16);
  StepInstallTermWrap := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal);topPos := topPos + ScaleY(16);
  StepConfigureService := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal); topPos := topPos + ScaleY(16);
  StepCreateUsers := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal);      topPos := topPos + ScaleY(16);
  StepCreateShortcuts := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal);  topPos := topPos + ScaleY(16);
  StepPreTrust := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal);         topPos := topPos + ScaleY(16);
  StepStartSvc := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal);         topPos := topPos + ScaleY(16);
  StepCheckRDP := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal);         topPos := topPos + ScaleY(16);
  StepCheckMSTSC := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal);       topPos := topPos + ScaleY(16);
  StepInstallMSTSC := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal);     topPos := topPos + ScaleY(16);
  StepRemoveFolder := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal);     topPos := topPos + ScaleY(16);
  StepUninstallTermWrap := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal); topPos := topPos + ScaleY(16);
  StepEnableRDP := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal);       topPos := topPos + ScaleY(16);
  StepShowUsers := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal);       topPos := topPos + ScaleY(16);
  StepPreventDuplicate := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal); topPos := topPos + ScaleY(16);
  StepSetRdpPort := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal);     topPos := topPos + ScaleY(16);
  StepRestartRDP := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal);     topPos := topPos + ScaleY(16);
  StepQuickFixes := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal);      topPos := topPos + ScaleY(16);
  StepAccountNeverExpires := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal); topPos := topPos + ScaleY(16);
  StepShowRDPInfo := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal);          topPos := topPos + ScaleY(16);
  StepRemoveUsers := CreateStepLabel(WizardForm.InstallingPage, leftPos, topPos, widthVal);     topPos := topPos + ScaleY(16);
  // Create a label on the Finished page to show completion messages (positioned right below header)
  FinishedText := TLabel.Create(WizardForm.FinishedLabel.Parent);
  FinishedText.Parent := WizardForm.FinishedLabel.Parent;
  FinishedText.Left := WizardForm.FinishedLabel.Left;
  FinishedText.Top := WizardForm.FinishedHeadingLabel.Top + WizardForm.FinishedHeadingLabel.Height + ScaleY(8);
  FinishedText.Width := WizardForm.FinishedLabel.Width;
  FinishedText.AutoSize := False;
  FinishedText.WordWrap := True;
  FinishedText.Transparent := True;
  FinishedText.Font.Size := WizardForm.FinishedLabel.Font.Size;
  FinishedText.Visible := True;
  WizardForm.FinishedLabel.Visible := False;

  // Keep log access in the wizard footer on every page. Pinned to the lower-left
  // corner of the wizard footer so it can never collide with (or hide under) the
  // Back / Next / Cancel buttons, which are all right-aligned.
  ViewLogLink := TLabel.Create(WizardForm);
  ViewLogLink.Parent := WizardForm;
  ViewLogLink.AutoSize := True;
  ViewLogLink.Caption := 'Show Install Log';
  ViewLogLink.Font.Color := LinkColor;
  ViewLogLink.Font.Style := [fsUnderline];
  ViewLogLink.Cursor := crHand;
  ViewLogLink.OnClick := @OnViewLogLinkClick;
  ViewLogLink.Transparent := True;
  ViewLogLink.Left := ScaleX(16);
  // Vertically center on the footer button row. The row origin (NextButton.Top)
  // is identical on every page even when individual buttons are hidden.
  ViewLogLink.Top := WizardForm.NextButton.Top +
    (WizardForm.NextButton.Height - ViewLogLink.Height) div 2;

  // Optional example image shown only on the real final page when using
  // Edit Shortcut Settings mode.
  FinishedExampleImage := TBitmapImage.Create(WizardForm.FinishedLabel.Parent);
  FinishedExampleImage.Parent := WizardForm.FinishedLabel.Parent;
  FinishedExampleImage.Left := WizardForm.FinishedLabel.Left;
  FinishedExampleImage.Top := FinishedText.Top + ScaleY(100);
  FinishedExampleImage.Width := ScaleX(142);
  FinishedExampleImage.Height := ScaleY(150);
  FinishedExampleImage.Stretch := False;
  FinishedExampleImage.Visible := False;

  // Screenshot of a freshly created Desktop shortcut. Shown on the Finish page
  // only when this run created at least one new shortcut. The bitmap is loaded
  // lazily on the Finish page so runs that create no shortcut never extract it.
  FinishedShortcutImage := TBitmapImage.Create(WizardForm.FinishedLabel.Parent);
  FinishedShortcutImage.Parent := WizardForm.FinishedLabel.Parent;
  FinishedShortcutImage.Width := ScaleX(180);
  FinishedShortcutImage.Height := ScaleY(129);
  FinishedShortcutImage.Stretch := True;
  FinishedShortcutImage.Visible := False;

  // Labels that make up the Finish-page closing sentence. The word "shortcut"
  // gets its own label so it can be a real clickable link (a TLabel cannot host
  // a link inside its own Caption). Captions, colours and positions are set on
  // the Finish page, and the three labels stay hidden until then.
  FinishedShortcutLead := TLabel.Create(WizardForm.FinishedLabel.Parent);
  FinishedShortcutLead.Parent := WizardForm.FinishedLabel.Parent;
  FinishedShortcutLead.Left := WizardForm.FinishedLabel.Left;
  FinishedShortcutLead.Width := WizardForm.FinishedLabel.Width;
  FinishedShortcutLead.AutoSize := False;
  FinishedShortcutLead.WordWrap := True;
  FinishedShortcutLead.Transparent := True;
  FinishedShortcutLead.Font.Size := WizardForm.FinishedLabel.Font.Size;
  FinishedShortcutLead.Visible := False;

  FinishedShortcutLink := TLabel.Create(WizardForm.FinishedLabel.Parent);
  FinishedShortcutLink.Parent := WizardForm.FinishedLabel.Parent;
  FinishedShortcutLink.AutoSize := True;
  FinishedShortcutLink.Caption := 'shortcut';
  FinishedShortcutLink.Font.Size := WizardForm.FinishedLabel.Font.Size;
  FinishedShortcutLink.Font.Style := [fsUnderline];
  FinishedShortcutLink.Cursor := crHand;
  FinishedShortcutLink.OnClick := @OnFinishShortcutLinkClick;
  FinishedShortcutLink.Transparent := True;
  FinishedShortcutLink.Visible := False;

  FinishedShortcutTail := TLabel.Create(WizardForm.FinishedLabel.Parent);
  FinishedShortcutTail.Parent := WizardForm.FinishedLabel.Parent;
  FinishedShortcutTail.AutoSize := True;
  FinishedShortcutTail.Caption := ' on your Desktop.';
  FinishedShortcutTail.Font.Size := WizardForm.FinishedLabel.Font.Size;
  FinishedShortcutTail.Transparent := True;
  FinishedShortcutTail.Visible := False;
end;

// Caption for the shortcut "apply" step on the Installing page. The advanced
// mstsc editor only opens when the user ticked the advanced option, so the
// "and open in editor" suffix must not be shown in the plain apply case.
function ShortcutApplyStepCaption: String;
begin
  if DoShowMstscEdit then
    Result := 'Apply settings and open in editor'
  else
    Result := 'Apply settings';
end;

// Applies the settings chosen on the Shortcut Settings page to the selected .rdp
// files and (re)signs them.
//
// WHY THIS IS ITS OWN ROUTINE: these writes used to run inside NextButtonClick.
// Writing + signing one shortcut takes ~1.4s (and the first one also pays the
// certificate/CNG pre-flight), so with two shortcuts the wizard sat motionless on
// the settings page for ~4.5s, then flashed Preparing -> Installing -> Finished,
// because by the time the Installing page appeared the work was already done.
// Running the work from CurStepChanged(ssPostInstall) means [Next] advances to the
// Installing page immediately and the writes are visible on the gauge, in the step
// checklist and in the status overlay.
//
// The one exception is the advanced (mstsc /edit) path: the Advanced Shortcut
// Editing page comes right after the settings page and launches mstsc /edit on the
// file, so the settings must already be on disk when NextButtonClick returns. That
// path calls this routine directly.
procedure ApplyEditShortcutSettings;
var
  i: Integer;
  Total: Integer;
begin
  LogEntry('ApplyEditShortcutSettings');

  Total := 0;
  if SelectedShortcutPath <> '' then
    Total := 1
  else if Assigned(SelectedShortcutPaths) then
    Total := SelectedShortcutPaths.Count;

  if Total = 0 then
  begin
    LogWarn('ApplyEditShortcutSettings: no shortcut selected, nothing to apply');
    LogExit('ApplyEditShortcutSettings');
    exit;
  end;

  if SelectedShortcutPath <> '' then
  begin
    // Single selection (also the only case the advanced editor handles).
    StatusOverlay.Caption := 'Applying shortcut settings: ' + ExtractFileName(SelectedShortcutPath) + '...';
    if Assigned(WizardForm) then
      WizardForm.Update;
    WriteShortcutSettingsToRdpFile(SelectedShortcutPath);
    WriteInstallerLog('Edit Shortcut: Settings written to ' + SelectedShortcutPath);
    if DoShowMstscEdit then
    begin
      WriteInstallerLog('Edit Shortcut: Advanced mode - stripping signature for mstsc edit');
      UnSignRdpFile(SelectedShortcutPath);
    end;
  end
  else
  begin
    // Multi-selection: report per-file progress so the Installing page shows movement.
    for i := 0 to Total - 1 do
    begin
      StatusOverlay.Caption := 'Applying shortcut settings (' + IntToStr(i + 1) + '/' + IntToStr(Total) + '): ' +
        ExtractFileName(SelectedShortcutPaths[i]) + '...';
      if Assigned(WizardForm) then
        WizardForm.Update;
      WriteInstallerLog('Edit Shortcut: Applying settings to (' + IntToStr(i + 1) + '/' + IntToStr(Total) + '): ' + SelectedShortcutPaths[i]);
      WriteShortcutSettingsToRdpFile(SelectedShortcutPaths[i]);
    end;
    if DoShowMstscEdit then
    begin
      for i := 0 to Total - 1 do
      begin
        WriteInstallerLog('Edit Shortcut: Stripping signature from (' + IntToStr(i + 1) + '/' + IntToStr(Total) + '): ' + SelectedShortcutPaths[i]);
        UnSignRdpFile(SelectedShortcutPaths[i]);
      end;
    end;
  end;

  LogExit('ApplyEditShortcutSettings');
end;

function NextButtonClick(CurPageID: Integer): Boolean;
var
  UserName: string;
  Password: string;
  i: Integer;
  SelectedCount: Integer;
  SelectedTotal: Integer;
  HasErrors: Boolean;
  FirstErrorIndex: Integer;
  RdpPortValue: Integer;
  PortError: string;
  NewShortcutBase: string;
  NewShortcutPath: string;
  UserCount: Integer;
  ConfirmText: string;
  DeleteReg: Boolean;
begin
  LogEntry('NextButtonClick');
  LogDebug('NextButtonClick: CurPageID=' + IntToStr(CurPageID) + ' (' + GetPageNameById(CurPageID) + ')');
  Result := True;

  if BusyDepth > 0 then
  begin
    // Ignore clicks while a long operation is currently executing
    Result := False;
    exit;
  end;

  if CurPageID = wpFinished then
  begin
    CleanupPendingDebugFiles;
    Result := True;
    exit;
  end;
  
  if CurPageID = Page_InstallOptions.ID then
  begin
    // Derive install mode and flags from the options page controls
    DoInstallTermWrap := False;
    RdpWrapperAutoupdatePresent := False;
    DoCreateRdpShortcuts := False;
    CreateUserMode := createUserModeNew;
    DoEditSystemWideSettings := False;

    if Assigned(rbQuickFixes) and rbQuickFixes.Checked then
    begin
      SelectedInstallMode := installModeQuickFixes;
    end
    else if Assigned(rbRemoveUsers) and rbRemoveUsers.Checked then
    begin
      SelectedInstallMode := installModeRemoveUsers;
    end
    else if rbUninstall.Checked then
    begin
      SelectedInstallMode := installModeUninstall;
    end
    else if (Assigned(rbEditSystemwideSettings) and rbEditSystemwideSettings.Checked) then
    begin
      SelectedInstallMode := installModeEditSystemwideSettings;
      DoEditSystemWideSettings := True;
    end
    else if (Assigned(rbShowRDPInfo) and rbShowRDPInfo.Checked) then
    begin
      SelectedInstallMode := installModeShowRDPInfo;
    end
    else if rbEditShortcutSettings.Checked then
    begin
      SelectedInstallMode := installModeEditShortcuts;
      if Assigned(DesktopRdpFiles) then
        DesktopRdpFiles.Free;
      DesktopRdpFiles := GetDesktopRdpFiles;
      // Hide old controls before clearing references
      if Assigned(ShortcutHeaderLabel) then ShortcutHeaderLabel.Visible := False;
      if Assigned(ShortcutEmptyLabel)  then ShortcutEmptyLabel.Visible  := False;
      if Assigned(ShortcutPrevButton)  then ShortcutPrevButton.Visible  := False;
      if Assigned(ShortcutNextButton)  then ShortcutNextButton.Visible  := False;
      if Assigned(ShortcutPageLabel)   then ShortcutPageLabel.Visible   := False;
      for i := 0 to Length(ShortcutCheckBoxes) - 1 do
        if Assigned(ShortcutCheckBoxes[i]) then ShortcutCheckBoxes[i].Visible := False;
      EditShortcutControlsBuilt := False;
      SetLength(ShortcutCheckBoxes, 0);
      SelectedShortcutIndex := -1;
      SelectedShortcutPath := '';
      if Assigned(SelectedShortcutPaths) then
        SelectedShortcutPaths.Clear;
      Result := True;
      exit;
    end
    else // Install selected
    begin
      SelectedInstallMode := installModeInstall;
      DoInstallTermWrap    := chkInstallTermWrap.Checked;
      DoCreateRdpShortcuts := chkCreateRdpShortcuts.Checked;

      if DoCreateRdpShortcuts then
      begin
        if rbCreateUsers.Checked then
          CreateUserMode := createUserModeNew
        else
          CreateUserMode := createUserModeExisting;
      end;

      // Require at least one action under Setup
      if (not DoInstallTermWrap) and (not DoCreateRdpShortcuts) then
      begin
        MsgBox('Please select at least one option under Setup (Install TermWrap or Create RDP shortcuts)', mbError, MB_OK);
        Result := False;
        exit;
      end;

      // Detect the "RDP Wrapper Autoupdate" scheduled task before proceeding.
      // RDP Wrapper is an alternate method to enable local RDP, but its
      // autoupdate task re-applies RDP Wrapper's TermService hooks and breaks
      // TermWrap, so it will be disabled during installation.
      if DoInstallTermWrap then
      begin
        // TermWrap is installed by pointing the TermService ServiceDll at
        // TermWrap.dll, so it cannot be installed when the Remote Desktop service
        // is missing. Stop the install and tell the user how to restore the
        // service through Quick Fixes.
        if not IsTermServiceInstalled then
        begin
          LogError('NextButtonClick: Install TermWrap aborted - Remote Desktop service (TermService) is not installed');
          MsgBox('The Remote Desktop service (TermService) is not installed on this PC.' + #13#10#13#10 +
                 'TermWrap cannot be installed without it.' + #13#10#13#10 +
                 'Re-run Setup and use "Quick Fixes" > "Restore deleted Remote Desktop Service" ' +
                 'to reinstall the missing RDP service, then run the TermWrap installation again.',
                 mbCriticalError, MB_OK);
          Result := False;
          exit;
        end;

        RdpWrapperAutoupdatePresent := IsRdpWrapperAutoupdateTaskPresent;
        if RdpWrapperAutoupdatePresent then
        begin
          MsgBox('RDP Wrapper detected on this system.' + #13#10#13#10 +
                 'RDP Wrapper is an alternate method to enable local RDP, but its "RDP Wrapper Autoupdate" scheduled task breaks TermWrap (which RDPWrapKit uses).' + #13#10#13#10 +
                 'That scheduled task will be disabled during installation.',
                 mbInformation, MB_OK);
          LogInfo('USER SELECTIONS: RDP Wrapper autoupdate task detected; user notified it will be disabled');
        end;
      end;

      // The existing-users list is NOT loaded here any more: querying local accounts
      // costs ~1s and used to freeze this [Next] button. It is lazy-loaded by
      // CurPageChanged(Page_CreateShortcutsForExistingUsers) instead, so the click
      // returns immediately and the page fills in behind itself.
      if DoCreateRdpShortcuts and (CreateUserMode = createUserModeExisting) then
        LogDebug('NextButtonClick: existing-users list will be lazy-loaded by the Create Shortcuts page');
    end;

    // Log detailed user selections on the Install Options page
    LogSectionHeader('USER SELECTIONS');
    if Assigned(rbInstall) and rbInstall.Checked then
    begin
      LogInfo('  (x) Install');
      if Assigned(chkInstallTermWrap) then
      begin
        if chkInstallTermWrap.Checked then
          LogInfo('       [x] Install TermWrap')
        else
          LogInfo('       [ ] Install TermWrap');
      end;
      if Assigned(chkCreateRdpShortcuts) then
      begin
        if chkCreateRdpShortcuts.Checked then
          LogInfo('       [x] Create Shortcuts')
        else
          LogInfo('       [ ] Create Shortcuts');
      end;
      if DoCreateRdpShortcuts then
      begin
        if Assigned(rbCreateUsers) and rbCreateUsers.Checked then
        begin
          LogInfo('          (x) Create New Users');
          LogInfo('          ( ) Use Existing Users');
        end
        else if Assigned(rbUseExistingUsers) and rbUseExistingUsers.Checked then
        begin
          LogInfo('          ( ) Create New Users');
          LogInfo('          (x) Use Existing Users');
        end;
      end;
    end
    else if Assigned(rbEditShortcutSettings) and rbEditShortcutSettings.Checked then
      LogInfo('  (x) Edit Shortcut Settings')
    else if Assigned(rbEditSystemwideSettings) and rbEditSystemwideSettings.Checked then
      LogInfo('  (x) Edit System-wide RDP Settings')
    else if Assigned(rbShowRDPInfo) and rbShowRDPInfo.Checked then
      LogInfo('  (x) Tune System Performance')
    else if Assigned(rbQuickFixes) and rbQuickFixes.Checked then
      LogInfo('  (x) Quick Fixes')
    else if Assigned(rbUninstall) and rbUninstall.Checked then
      LogInfo('  (x) Uninstall');
  end
  else if CurPageID = EditShortcutPage.ID then
  begin
    if DesktopRdpFiles.Count = 0 then
    begin
      MsgBox('No .rdp shortcuts were found on your Desktop.', mbError, MB_OK);
      Result := False;
      exit;
    end;

    // Count checked checkboxes and collect selected paths
    if not Assigned(SelectedShortcutPaths) then
      SelectedShortcutPaths := TStringList.Create;
    SelectedShortcutPaths.Clear;
    for i := 0 to DesktopRdpFiles.Count - 1 do
    begin
      if Assigned(ShortcutCheckBoxes[i]) and ShortcutCheckBoxes[i].Checked then
        SelectedShortcutPaths.Add(DesktopRdpFiles[i]);
    end;

    // Log which shortcuts the user selected
    LogDebug('EditShortcutPage: ' + IntToStr(SelectedShortcutPaths.Count) + ' shortcut(s) selected:');
    for i := 0 to SelectedShortcutPaths.Count - 1 do
      LogDebug('  [x] ' + ExtractFileName(SelectedShortcutPaths[i]));

    if SelectedShortcutPaths.Count = 0 then
    begin
      MsgBox('Select at least one shortcut to edit before continuing.', mbError, MB_OK);
      Result := False;
      exit;
    end;

    // For single selection, use the existing single-shortcut flow
    if SelectedShortcutPaths.Count = 1 then
    begin
      SelectedShortcutPath := SelectedShortcutPaths[0];
      SelectedShortcutIndex := -1;
      // Find the index
      for i := 0 to DesktopRdpFiles.Count - 1 do
      begin
        if CompareText(DesktopRdpFiles[i], SelectedShortcutPath) = 0 then
        begin
          SelectedShortcutIndex := i;
          break;
        end;
      end;
    end
    else
    begin
      // Multi-select: clear single path (will be handled in ssPostInstall)
      SelectedShortcutPath := '';
      SelectedShortcutIndex := -1;
    end;
  end
  else if CurPageID = Page_ShortcutSettings.ID then
  begin
    // Remember whether the user wants to open the advanced mstsc editor
    // Captured for all paths that show the checkbox (Edit Shortcuts single, Install single new/existing user)
    DoShowMstscEdit := False;  // default
    if SelectedInstallMode = installModeEditShortcuts then
      DoShowMstscEdit := Assigned(chkShowMoreShortcutOptions) and chkShowMoreShortcutOptions.Checked
    else if (SelectedInstallMode = installModeInstall) and DoCreateRdpShortcuts then
    begin
      if ((CreateUserMode = createUserModeNew) and (UsersList.Count <= 1)) or
         ((CreateUserMode = createUserModeExisting) and (ShortcutsList.Count <= 1)) then
        DoShowMstscEdit := Assigned(chkShowMoreShortcutOptions) and chkShowMoreShortcutOptions.Checked;
    end;

    if SelectedInstallMode = installModeEditShortcuts then
    begin
      // Handle shortcut file rename when the user changed the shortcut name
      if (SelectedShortcutPath <> '') and Assigned(edtShortcutName) then
      begin
        NewShortcutBase := Trim(edtShortcutName.Text);
        if NewShortcutBase <> '' then
        begin
          // Validate shortcut name — reject invalid Windows filename characters
          if not IsValidShortcutName(NewShortcutBase) then
          begin
            MsgBox(
              'The shortcut name contains invalid characters.' + #13#10#13#10 +
              'Windows filenames cannot contain:  < > : " / \ | ? *' + #13#10#13#10 +
              'Please remove those characters and try again.',
              mbError, MB_OK);
            Result := False;
            exit;
          end;
          // Ensure .rdp extension
          if CompareText(ExtractFileExt(NewShortcutBase), '.rdp') <> 0 then
            NewShortcutBase := NewShortcutBase + '.rdp';
          NewShortcutPath := GetInteractiveDesktop + '\' + NewShortcutBase;
          // Only rename if the new path differs from the current one
          if CompareText(NewShortcutPath, SelectedShortcutPath) <> 0 then
          begin
            WriteInstallerLog('Edit Shortcut: renaming "' + SelectedShortcutPath + '" to "' + NewShortcutPath + '"');
            // Check if target already exists (user would be overwriting an existing file)
            if FileExists(NewShortcutPath) then
            begin
              if MsgBox(
                   'A shortcut named "' + NewShortcutBase + '" already exists on the Desktop.' + #13#10#13#10 +
                   'Do you want to replace it?',
                   mbConfirmation, MB_YESNO) = IDNO then
              begin
                // User chose not to overwrite; keep them on the page to make further edits
                WriteInstallerLog('Edit Shortcut: user declined overwrite, staying on page');
                Result := False;
                exit;
              end
              else
              begin
                // User confirmed overwrite; delete the existing file first
                if not DeleteFile(NewShortcutPath) then
                  WriteInstallerLog('WARNING: Could not delete existing file at "' + NewShortcutPath + '"');
              end;
            end;
            // Perform the rename (copy then delete original)
            if CopyFile(SelectedShortcutPath, NewShortcutPath, False) then
            begin
              if not DeleteFile(SelectedShortcutPath) then
                WriteInstallerLog('WARNING: Could not delete original file "' + SelectedShortcutPath + '" after copy');
              SelectedShortcutPath := NewShortcutPath;
              WriteInstallerLog('Edit Shortcut: renamed to "' + SelectedShortcutPath + '"');
            end
            else
            begin
              WriteInstallerLog('ERROR: Failed to rename shortcut to "' + NewShortcutPath + '"');
            end;
          end;
        end;
      end;

      // Log the shortcut settings being applied
      LogSectionHeader('SHORTCUT SETTINGS');
      if Assigned(edtShortcutName) and edtShortcutName.Visible then
        LogKeyValue('Shortcut name', edtShortcutName.Text);
      if Assigned(chkFullScreen) then
      begin
        if chkFullScreen.Checked then LogInfo('  [x] Full Screen') else LogInfo('  [ ] Full Screen');
      end;
      if Assigned(chkUseAllMonitors) then
      begin
        if chkUseAllMonitors.Checked then LogInfo('  [x] Use All Monitors') else LogInfo('  [ ] Use All Monitors');
      end;
      if Assigned(cboResolution) and (cboResolution.ItemIndex >= 0) then
        LogKeyValue('Resolution', cboResolution.Items[cboResolution.ItemIndex]);
      if Assigned(chkCopyPaste) then
      begin
        if chkCopyPaste.Checked then LogInfo('  [x] Redirect Clipboard') else LogInfo('  [ ] Redirect Clipboard');
      end;
      if Assigned(chkSound) then
      begin
        if chkSound.Checked then LogInfo('  [x] Play Sounds') else LogInfo('  [ ] Play Sounds');
      end;
      if Assigned(cboKeyboardHook) then
        LogKeyValue('Keyboard hook mode', IntToStr(cboKeyboardHook.ItemIndex));
      if Assigned(chkShowMoreShortcutOptions) then
      begin
        if chkShowMoreShortcutOptions.Checked then LogInfo('  [x] Advanced mstsc editor') else LogInfo('  [ ] Advanced mstsc editor');
      end;
      if Assigned(chkExpWallpaper) then
      begin
        if chkExpWallpaper.Checked then LogInfo('  [x] Experience: Wallpaper') else LogInfo('  [ ] Experience: Wallpaper');
      end;
      if Assigned(chkExpFontSmooth) then
      begin
        if chkExpFontSmooth.Checked then LogInfo('  [x] Experience: Font Smoothing') else LogInfo('  [ ] Experience: Font Smoothing');
      end;
      if Assigned(chkExpComposition) then
      begin
        if chkExpComposition.Checked then LogInfo('  [x] Experience: Desktop Composition') else LogInfo('  [ ] Experience: Desktop Composition');
      end;
      if Assigned(chkExpDragContents) then
      begin
        if chkExpDragContents.Checked then LogInfo('  [x] Experience: Drag Contents') else LogInfo('  [ ] Experience: Drag Contents');
      end;
      if Assigned(chkExpMenuAnim) then
      begin
        if chkExpMenuAnim.Checked then LogInfo('  [x] Experience: Menu Animations') else LogInfo('  [ ] Experience: Menu Animations');
      end;
      if Assigned(chkExpVisualStyles) then
      begin
        if chkExpVisualStyles.Checked then LogInfo('  [x] Experience: Visual Styles') else LogInfo('  [ ] Experience: Visual Styles');
      end;

      // The actual .rdp writes do NOT happen here any more. Writing and signing
      // every selected shortcut takes seconds per file, and doing it inside this
      // click handler kept the wizard frozen on this page and then flashed
      // Preparing -> Installing -> Finished with nothing left to show. The writes
      // now run on the Installing page (CurStepChanged / ssPostInstall).
      // Exception: the advanced mstsc editor needs the file on disk before its page
      // opens, so that path still applies the settings right here.
      if DoShowMstscEdit then
        ApplyEditShortcutSettings
      else
      begin
        SelectedTotal := 0;
        if SelectedShortcutPath <> '' then
          SelectedTotal := 1
        else if Assigned(SelectedShortcutPaths) then
          SelectedTotal := SelectedShortcutPaths.Count;
        EditShortcutApplyPending := SelectedTotal > 0;
        WriteInstallerLog('Edit Shortcut: settings write deferred to the Installing page (selected=' +
          IntToStr(SelectedTotal) + ', pending=' + BoolToStr(EditShortcutApplyPending) + ')');
      end;
    end;
  end
  else if CurPageID = Page_EditShortcutAdvanced.ID then
  begin
    // User finished editing in mstsc - re-sign the shortcut(s).
    // Signing spawns RdpWrapKitHelper.exe, so show what is happening instead of leaving
    // the page looking frozen after the click.
    if SelectedShortcutPath <> '' then
    begin
      StatusOverlay.Caption := 'Saving and signing ' + ExtractFileName(SelectedShortcutPath) + '...';
      if Assigned(WizardForm) then
        WizardForm.Update;
      WriteInstallerLog('Advanced Edit: Re-signing shortcut after manual edit: ' + SelectedShortcutPath);
      SignRdpFile(SelectedShortcutPath);
    end
    else if Assigned(SelectedShortcutPaths) and (SelectedShortcutPaths.Count > 0) then
    begin
      WriteInstallerLog('Advanced Edit: Re-signing ' + IntToStr(SelectedShortcutPaths.Count) + ' shortcuts after manual edit');
      for i := 0 to SelectedShortcutPaths.Count - 1 do
        SignRdpFile(SelectedShortcutPaths[i]);
    end;
    Result := True;
  end
  else if Assigned(Page_CreateShortcutAdvanced) and (CurPageID = Page_CreateShortcutAdvanced.ID) then
  begin
    // User finished editing in mstsc - re-sign the shortcut
    if AdvancedEditShortcutPath <> '' then
    begin
      StatusOverlay.Caption := 'Saving and signing ' + ExtractFileName(AdvancedEditShortcutPath) + '...';
      if Assigned(WizardForm) then
        WizardForm.Update;
      WriteInstallerLog('Create Shortcut Advanced: Re-signing shortcut after manual edit: ' + AdvancedEditShortcutPath);
      SignRdpFile(AdvancedEditShortcutPath);
    end;
    Result := True;
  end
  else if CurPageID = EditSystemwideSettingsPage.ID then
  begin
    if not ValidateRdpPortInput(edtRdpPort.Text, RdpPortValue, PortError) then
    begin
      MsgBox(PortError, mbError, MB_OK);
      Result := False;
      exit;
    end;
    edtRdpPort.Text := IntToStr(RdpPortValue);

    // Log the system-wide settings being applied
    LogSectionHeader('USER SELECTIONS - System-wide RDP Settings');
    if Assigned(chkEnableRDP) then
    begin
      if chkEnableRDP.Checked then LogInfo('  [x] Enable Remote Desktop') else LogInfo('  [ ] Enable Remote Desktop');
    end;
    if Assigned(chkShowUsers) then
    begin
      if chkShowUsers.Checked then LogInfo('  [x] Show users on logon screen') else LogInfo('  [ ] Show users on logon screen');
    end;
    if Assigned(chkPreventDuplicate) then
    begin
      if chkPreventDuplicate.Checked then LogInfo('  [x] Prevent duplicate connections per user') else LogInfo('  [ ] Prevent duplicate connections per user');
    end;
    if Assigned(chkDisableUdpTransport) then
    begin
      if chkDisableUdpTransport.Checked then LogInfo('  [x] RDP Transport: Use TCP instead of UDP') else LogInfo('  [ ] RDP Transport: Use TCP instead of UDP');
    end;
    if Assigned(edtRdpPort) then
      LogKeyValue('RDP Port', edtRdpPort.Text);
    if Assigned(chkRestartRDP) then
    begin
      if chkRestartRDP.Checked then LogInfo('  [x] Restart RDP Service') else LogInfo('  [ ] Restart RDP Service');
    end;
  end
  else if CurPageID = Page_CreateShortcutsForExistingUsers.ID then
  begin
      ShortcutsList.Clear;

      SelectedCount := 0;
      HasErrors := False;
      FirstErrorIndex := -1;

      // Collect selections and validate all at once
      for i := 0 to High(UserCheckBoxes) do
      begin
        if Assigned(UserCheckBoxes[i]) and UserCheckBoxes[i].Checked then
        begin
          Inc(SelectedCount);
          if SelectedCount > MAX_SHORTCUTS then
          begin
            MsgBox('You can create a maximum of ' + IntToStr(MAX_SHORTCUTS) + ' shortcuts at a time.', mbError, MB_OK);
            Result := False;
            exit;
          end;

          if Assigned(UserPasswordEdits[i]) then
            Password := UserPasswordEdits[i].Text
          else
            Password := '';

          if Password = '' then
          begin
            SetUserPasswordStatus(i, 'Can''t be blank');
            if FirstErrorIndex < 0 then FirstErrorIndex := i;
            HasErrors := True;
            continue;
          end;

          if IsValidPassword(Password) <> '' then
          begin
            SetUserPasswordStatus(i, 'Invalid password');
            if FirstErrorIndex < 0 then FirstErrorIndex := i;
            HasErrors := True;
            continue;
          end;

          if not ValidateLocalCredential(LocalUsersList[i], Password) then
          begin
            SetUserPasswordStatus(i, 'Incorrect PW');
            if FirstErrorIndex < 0 then FirstErrorIndex := i;
            HasErrors := True;
            continue;
          end;

          SetUserPasswordStatus(i, '');

          ShortcutsList.Add(LocalUsersList[i] + '|' + Password);
        end
        else
          SetUserPasswordStatus(i, '');
      end;

      // Log which existing users were selected
      LogSectionHeader('USER SELECTIONS - Existing Users');
      LogKeyValue('Selected users', IntToStr(SelectedCount));
      for i := 0 to High(UserCheckBoxes) do
      begin
        if Assigned(UserCheckBoxes[i]) then
        begin
          if UserCheckBoxes[i].Checked then
            LogInfo('  [x] ' + LocalUserDisplayList[i])
          else
            LogInfo('  [ ] ' + LocalUserDisplayList[i]);
        end;
      end;

      if SelectedCount = 0 then
      begin
        MsgBox('Select at least one user to create a shortcut.', mbError, MB_OK);
        Result := False;
        exit;
      end;

      if HasErrors then
      begin
        // The failing row may live on a different pagination page than the one
        // currently on screen. Jump to that page and re-run the layout so the
        // message is drawn against its own edit box instead of being painted at
        // a stale position on the page the user happened to be looking at.
        if (FirstErrorIndex >= 0) and (UsersPerPage > 0) then
          CurrentUserPage := FirstErrorIndex div UsersPerPage;
        UpdateUsersPageDisplay;

        if (FirstErrorIndex >= 0) and Assigned(UserPasswordEdits[FirstErrorIndex]) then
        begin
          if Assigned(WizardForm) then
            WizardForm.ActiveControl := UserPasswordEdits[FirstErrorIndex];
          UserPasswordEdits[FirstErrorIndex].SelStart := 0;
          UserPasswordEdits[FirstErrorIndex].SelLength := Length(UserPasswordEdits[FirstErrorIndex].Text);
        end;

        if (FirstErrorIndex >= 0) and (FirstErrorIndex < LocalUsersList.Count) then
          LogInfo('NextButtonClick: existing-users password validation failed for ' + LocalUsersList[FirstErrorIndex] +
            ' (row ' + IntToStr(FirstErrorIndex) + ', page ' + IntToStr(CurrentUserPage + 1) + ')')
        else
          LogInfo('NextButtonClick: existing-users password validation failed');

        Result := False;
        exit;
      end;

      Result := True;
  end
  else if CurPageID = Page_RemoveUsers.ID then
  begin
    // Collect selected users and build confirmation text before proceeding
    if not RemoveUsersControlsBuilt then
    begin
      Result := True;
      exit;
    end;
    RemoveUsersSelectedForDeletion.Clear;
    UserCount := RemoveUsersUsersList.Count;
    SelectedCount := 0;
    ConfirmText := '';
    for i := 0 to UserCount - 1 do
    begin
      if Assigned(RemoveUsersUserCheckBoxes[i]) and RemoveUsersUserCheckBoxes[i].Checked then
      begin
        if not RemoveUsersUserCheckBoxes[i].Enabled then
          continue;
        Username := RemoveUsersUsersList[i];
        DeleteReg := Assigned(RemoveUsersDelRegCheckBoxes[i]) and RemoveUsersDelRegCheckBoxes[i].Checked;
        RemoveUsersSelectedForDeletion.Add(Username + '|' + BoolToStr(DeleteReg));
        Inc(SelectedCount);
        ConfirmText := ConfirmText + #13#10'  - ' + Username;
        if DeleteReg then
          ConfirmText := ConfirmText + ' (will delete registry/files)'
        else
          ConfirmText := ConfirmText + ' (registry/files kept)';
      end;
    end;
    if SelectedCount = 0 then
    begin
      MsgBox('No user accounts selected for deletion.', mbInformation, MB_OK);
      Result := False;
      exit;
    end;
    ConfirmText := 'The following ' + IntToStr(SelectedCount) + ' account(s) will be deleted permanently without any possibility of recovery:' + ConfirmText;
    if Assigned(lblConfirmList) then
      lblConfirmList.Caption := ConfirmText;
    // Proceed to confirmation page then to installing
    Result := True;
  end
  else if CurPageID = RemoveUsersConfirmPage.ID then
  begin
    // User confirmed by clicking [Next] — deletion handled in CurStepChanged ssPostInstall
    LogInfo('NextButtonClick: RemoveUsersConfirmPage - Proceeding with user deletion');
    Result := True;
  end
  else if CurPageID = QuickFixesPage.ID then
  begin
    // Log the Quick Fixes selection
    LogSectionHeader('USER SELECTIONS - Quick Fixes');
    if Assigned(rbQFRestartRDP) and rbQFRestartRDP.Checked then
    begin
      LogInfo('  (x) Restart RDP Service');
      LogInfo('  ( ) Set all Local Accounts to Never Expire');
      LogInfo('  ( ) Restore deleted Remote Desktop Service');
      LogInfo('  ( ) Low FPS and Lag Troubleshooting');
    end
    else if Assigned(rbQFAccountNeverExpires) and rbQFAccountNeverExpires.Checked then
    begin
      LogInfo('  ( ) Restart RDP Service');
      LogInfo('  (x) Set all Local Accounts to Never Expire');
      LogInfo('  ( ) Restore deleted Remote Desktop Service');
      LogInfo('  ( ) Low FPS and Lag Troubleshooting');
    end
    else if Assigned(rbQFRestoreTermService) and rbQFRestoreTermService.Checked then
    begin
      LogInfo('  ( ) Restart RDP Service');
      LogInfo('  ( ) Set all Local Accounts to Never Expire');
      LogInfo('  (x) Restore deleted Remote Desktop Service');
      LogInfo('  ( ) Low FPS and Lag Troubleshooting');
    end
    else if Assigned(rbQFLowFPS) and rbQFLowFPS.Checked then
    begin
      LogInfo('  ( ) Restart RDP Service');
      LogInfo('  ( ) Set all Local Accounts to Never Expire');
      LogInfo('  ( ) Restore deleted Remote Desktop Service');
      LogInfo('  (x) Low FPS and Lag Troubleshooting');
    end;
  end
  else if CurPageID = UserPage.ID then
  begin
    // Skip user page for uninstall and system-edit types
    if SelectedInstallMode <> installModeInstall then
    begin
      Result := True;
      exit;
    end;
    
    // Trim once at capture so the value stored in UsersList matches the canonical
    // name Windows will store; a trailing space made group-membership verification
    // fail in the field (RDPWrapKit_install_20261115-161928.log).
    UserName := Trim(UserPage.Values[0]);
    Password := UserPage.Values[1];
    
    // Check if user selected "I'm done creating users"
    // Log the current user creation state
    LogSectionHeader('USER SELECTIONS - New Users');
    if Assigned(AddMoreRadio) and Assigned(DoneRadio) then
    begin
      if AddMoreRadio.Checked then
        LogInfo('  (x) Add more users')
      else
        LogInfo('  ( ) Add more users');
      if DoneRadio.Checked then
        LogInfo('  (x) Done creating users')
      else
        LogInfo('  ( ) Done creating users');
    end;
    if UserName <> '' then
      LogInfo('  Current user: ' + UserName);
    LogKeyValue('Users entered so far', IntToStr(UsersList.Count));

    if DoneRadio.Checked then
    begin
      // If current fields have data, validate and add before counting
      if (UserName <> '') or (Password <> '') then
      begin
        if UserName = '' then
        begin
          MsgBox('Please enter a username.', mbError, MB_OK);
          Result := False;
          exit;
        end;

        // Validate username format
        if IsValidUsername(UserName) <> '' then
        begin
          MsgBox(IsValidUsername(UserName), mbError, MB_OK);
          Result := False;
          exit;
        end;

        if UserAlreadyEntered(UserName) then
        begin
          MsgBox('Error: You already entered a user named "' + UserName + '". Please choose a different username.', mbError, MB_OK);
          Result := False;
          exit;
        end;

        if UserExists(UserName) then
        begin
          MsgBox('Error: User "' + UserName + '" already exists. Please choose a different username.', mbError, MB_OK);
          Result := False;
          exit;
        end;

        if Password = '' then
        begin
          MsgBox('Please enter a password.', mbError, MB_OK);
          Result := False;
          exit;
        end;
        
        // Validate password
        if IsValidPassword(Password) <> '' then
        begin
          MsgBox(IsValidPassword(Password), mbError, MB_OK);
          Result := False;
          exit;
        end;
        
        // The '+' prefix carries the "make this account an administrator"
        // request; see MakeUserEntry / ParseUserEntry.
        UsersList.Add(MakeUserEntry(UserName, Password, AdminCheckBox.Checked));
        LogInfo('Added user ' + UserName + ' to list; administrator requested=' +
          BoolToStr(AdminCheckBox.Checked));
      end;

      // After adding pending entry, ensure at least one user exists
      if (UsersList.Count = 0) then
      begin
        MsgBox('Please create at least one user account before proceeding.', mbError, MB_OK);
        Result := False;
        exit;
      end;

      // Proceed to install phase; file copying is gated by ShouldInstallFiles (DoInstallTermWrap flag)
      Result := True;
      exit;
    end;
    
    // "I want to create more users" is selected - validate current entry
    if UserName = '' then
    begin
      MsgBox('Please enter a username.', mbError, MB_OK);
      Result := False;
      exit;
    end;

    // Validate username format
    if IsValidUsername(UserName) <> '' then
    begin
      MsgBox(IsValidUsername(UserName), mbError, MB_OK);
      Result := False;
      exit;
    end;

    if UserAlreadyEntered(UserName) then
    begin
      MsgBox('Error: You already entered a user named "' + UserName + '". Please choose a different username.', mbError, MB_OK);
      Result := False;
      exit;
    end;

    if UserExists(UserName) then
    begin
      MsgBox('Error: User "' + UserName + '" already exists. Please choose a different username.', mbError, MB_OK);
      Result := False;
      exit;
    end;

    if Password = '' then
    begin
      MsgBox('Please enter a password.', mbError, MB_OK);
      Result := False;
      exit;
    end;
    
    // Validate password
    if IsValidPassword(Password) <> '' then
    begin
      MsgBox(IsValidPassword(Password), mbError, MB_OK);
      Result := False;
      exit;
    end;
    
    // Store the user credentials (with the administrator request, if ticked)
    UsersList.Add(MakeUserEntry(UserName, Password, AdminCheckBox.Checked));
    LogInfo('Added user ' + UserName + ' to list; administrator requested=' +
      BoolToStr(AdminCheckBox.Checked));
    
    // Clear fields and stay on this page for another user
    UserPage.Values[0] := '';
    UserPage.Values[1] := '';
    // The administrator request belongs to ONE account: the next account starts
    // as a standard user again.
    AdminCheckBox.Checked := False;
    
    LogInfo('Added user ' + UserName + ' to list; staying on page for more entries');

    // Default to "I'm done adding users" for the next entry
    DoneRadio.Checked := True;
    AddMoreRadio.Checked := False;
    
    Result := False;
  end;
end;

function BackButtonClick(CurPageID: Integer): Boolean;
var
  LastUserInfo: string;
  UserName: string;
  Password: string;
begin
  LogEntry('BackButtonClick');
  LogDebug('BackButtonClick: CurPageID=' + IntToStr(CurPageID) + ' (' + GetPageNameById(CurPageID) + ')');
  Result := True;

  if BusyDepth > 0 then
  begin
    // Ignore clicks while a long operation is currently executing
    Result := False;
    exit;
  end;
  
  // If user clicks Back on the UserPage and there are users in the list,
  // go back to the previous user (for editing)
  if CurPageID = UserPage.ID then
  begin
    if UsersList.Count > 0 then
    begin
      // Get the last user from the list
      LastUserInfo := UsersList[UsersList.Count - 1];
      ParseUserEntry(LastUserInfo, UserName, Password);

      // Populate the fields with the previous user's data
      UserPage.Values[0] := UserName;
      UserPage.Values[1] := Password;
      // Restore the administrator request that was stored with this entry.
      AdminCheckBox.Checked := UserEntryWantsAdmin(LastUserInfo);

      // Remove this user from the list (so they can re-enter or modify)
      UsersList.Delete(UsersList.Count - 1);

      // Select "add more users" since they're editing
      AddMoreRadio.Checked := True;
      DoneRadio.Checked := False;

      // Stay on this page
      Result := False;
    end
    // If no previous users, allow normal Back behavior (goes to InstallTypePage)
  end
  // When navigating back from ShortcutSettings to UserPage (new-user path),
  // restore the last entered user so they can re-enter or modify without a duplicate error
  else if (CurPageID = Page_ShortcutSettings.ID) and
          (SelectedInstallMode = installModeInstall) and
          DoCreateRdpShortcuts and
          (CreateUserMode = createUserModeNew) and
          (UsersList.Count > 0) then
  begin
    LastUserInfo := UsersList[UsersList.Count - 1];
    ParseUserEntry(LastUserInfo, UserName, Password);
    UserPage.Values[0] := UserName;
    UserPage.Values[1] := Password;
    AdminCheckBox.Checked := UserEntryWantsAdmin(LastUserInfo);
    UsersList.Delete(UsersList.Count - 1);
    DoneRadio.Checked := True;
    AddMoreRadio.Checked := False;
  end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
var
  ResultCode: Integer;
  VCRedistPath: string;
  i: Integer;
  UserName: string;
  Password: string;
  DeleteErrMsg: string;
  PortNumber: Cardinal;
  StepName: string;
  UnlimitedSessionsChanged: Boolean;
  // The comment block of the change being recorded (What / Why / Undo lines).
  CL: TStringList;
begin
  if CurStep = ssInstall then StepName := 'ssInstall'
  else if CurStep = ssPostInstall then StepName := 'ssPostInstall'
  else StepName := 'ssDone';
  LogEntry('CurStepChanged');
  LogDebug('CurStepChanged: CurStep=' + StepName + ' SelectedInstallMode=' + IntToStr(SelectedInstallMode));
  CL := TStringList.Create;
  BusyDepth := BusyDepth + 1;
  try
  if CurStep = ssInstall then
  begin
    LogSectionHeader('STEP TRANSITION: ssInstall');
    LogKeyValue('SelectedInstallMode', IntToStr(SelectedInstallMode));
    LogKeyValue('DoInstallTermWrap', BoolToStr(DoInstallTermWrap));
    LogKeyValue('DoCreateRdpShortcuts', BoolToStr(DoCreateRdpShortcuts));
    LogKeyValue('CreateUserMode', IntToStr(CreateUserMode));
    // Hide cancel button during installation to prevent confusion
    WizardForm.CancelButton.Visible := False;
    
    // Initialize determinate progress bar
    StepsTotal := 0;
    StepsDone := 0;
    WizardForm.ProgressGauge.Style := npbstNormal;
    LogDebug('Progress: gauge initialized to Normal style');

    // Initialize and show relevant steps (pending state) with contiguous layout
    BeginStepLayout;
    if SelectedInstallMode = installModeUninstall then
    begin
      StepsHeaderLabel.Caption := 'Uninstall Steps:';
      AddStepPendingLabel(StepStopSvc, TXT_StopSvc);
      AddStepPendingLabel(StepRemoveFolder, TXT_RemoveFolder);
      AddStepPendingLabel(StepStartSvc, TXT_RestartSvc);
    end
    else if (SelectedInstallMode = installModeEditSystemwideSettings) and DoEditSystemWideSettings then
    begin
      StepsHeaderLabel.Caption := 'System changes:';
      if Assigned(chkEnableRDP) and (chkEnableRDP.Checked <> OrigEnableRDP) then
        AddStepPendingLabel(StepEnableRDP, 'Enable Remote Desktop');
      if Assigned(chkShowUsers) and (chkShowUsers.Checked <> OrigShowUsers) then
        AddStepPendingLabel(StepShowUsers, 'Show users on logon screen');
      if Assigned(chkPreventDuplicate) and (chkPreventDuplicate.Checked <> OrigPreventDuplicate) then
        AddStepPendingLabel(StepPreventDuplicate, 'Prevent duplicate connections per user');
      if (StrToIntDef(Trim(edtRdpPort.Text), RDP_LISTEN_PORT) <> OrigRdpPort) then
        AddStepPendingLabel(StepSetRdpPort, 'Set RDP listening port to ' + edtRdpPort.Text);
      if Assigned(chkRestartRDP) and chkRestartRDP.Checked then
        AddStepPendingLabel(StepRestartRDP, 'Restart Remote Desktop Services');
    end
    else if SelectedInstallMode = installModeEditSystemwideSettings then
    begin
      StepsHeaderLabel.Caption := 'Create Shortcuts:';
      AddStepPendingLabel(StepCreateShortcuts, TXT_CreateShortcuts);
      AddStepPendingLabel(StepPreTrust, TXT_PreTrust);
    end
    else if SelectedInstallMode = installModeShowRDPInfo then
    begin
      StepsHeaderLabel.Caption := 'RDP Settings:';
      AddStepPendingLabel(StepShowRDPInfo, TXT_ShowRDPInfo);
    end
    else if SelectedInstallMode = installModeQuickFixes then
    begin
      StepsHeaderLabel.Caption := 'Quick Fixes:';
      if Assigned(rbQFRestartRDP) and rbQFRestartRDP.Checked then
        AddStepPendingLabel(StepQuickFixes, 'Restart Remote Desktop Services')
      else if Assigned(rbQFAccountNeverExpires) and rbQFAccountNeverExpires.Checked then
        AddStepPendingLabel(StepQuickFixes, 'Set all Local Accounts to Never Expire')
      else if Assigned(rbQFRestoreTermService) and rbQFRestoreTermService.Checked then
        AddStepPendingLabel(StepQuickFixes, 'Restore deleted Remote Desktop Service')
      else if Assigned(rbQFLowFPS) and rbQFLowFPS.Checked then
        AddStepPendingLabel(StepQuickFixes, 'Apply Low FPS and Lag troubleshooting settings');
    end
    else if SelectedInstallMode = installModeInstall then
    begin
      StepsHeaderLabel.Caption := 'Install Steps:';
      if DoInstallTermWrap then
      begin
        AddStepPendingLabel(StepCheckMSTSC, TXT_CheckMSTSC);
        AddStepPendingLabel(StepInstallMSTSC, TXT_InstallMSTSC);
        AddStepPendingLabel(StepStopSvc, TXT_StopSvc);
        AddStepPendingLabel(StepEnsureVC, TXT_EnsureVC);
        if RdpWrapperAutoupdatePresent then
          AddStepPendingLabel(StepDisableRdpWrapperTask, TXT_DisableRdpWrapperTask);
        AddStepPendingLabel(StepConfigureService, TXT_ConfigureService);
      end;
      if DoCreateRdpShortcuts and (CreateUserMode = createUserModeNew) and (UsersList.Count > 0) then
        AddStepPendingLabel(StepCreateUsers, TXT_CreateUsers);
      if DoCreateRdpShortcuts and (ShortcutsList.Count > 0) then
        AddStepPendingLabel(StepCreateShortcuts, TXT_CreateShortcuts);
      if DoInstallTermWrap then
      begin
        AddStepPendingLabel(StepStartSvc, TXT_StartSvc);
        AddStepPendingLabel(StepPreTrust, TXT_PreTrust);
        AddStepPendingLabel(StepCheckRDP, TXT_CheckRDP);
      end
      else
        AddStepPendingLabel(StepPreTrust, TXT_PreTrust);
    end
    else if SelectedInstallMode = installModeRemoveUsers then
    begin
      StepsHeaderLabel.Caption := 'Remove User Accounts:';
      AddStepPendingLabel(StepRemoveUsers, TXT_RemoveUsers);
    end
    else // SelectedInstallMode = installModeEditShortcuts (Edit Shortcut Settings)
    begin
      StepsHeaderLabel.Caption := 'Shortcut Settings:';
      AddStepPendingLabel(StepCreateShortcuts, ShortcutApplyStepCaption);
    end;

    if (SelectedInstallMode = installModeInstall) and DoInstallTermWrap then
      CheckAndInstallMSTSC;

    // Handle uninstall cleanup
    if SelectedInstallMode = installModeUninstall then
    begin
      StatusOverlay.Caption := 'Preparing uninstallation...';
      WizardForm.ProgressGauge.Style := npbstNormal;
      
      SetStepInProgress(StepStopSvc, TXT_StopSvc);
      StopTermService;
      SetStepDone(StepStopSvc, TXT_StopSvc);
      
      // Remove TermWrap.dll and Zydis.dll
      DeleteFile(AppBin(FILE_TERMWRAP));
      DeleteFile(AppBin(FILE_ZYDIS));
      WaitWithUI(SLEEP_SHORT);
      
      // No TermWrap uninstall step configured: restore defaults and remove payload
      SetStepInProgress(StepRemoveFolder, TXT_RemoveFolder);
      // Everything the changes file describes is put back FIRST: the TermService and
      // UmRdpService hooks, the policy and client values, MaxInstanceCount, the
      // pre-trust entry, the Windows Home extras (two System32 DLLs and three policy
      // values) and the signing certificate. This has to happen before the folder is
      // removed (the changes file lives there) and before the fallback below could
      // overwrite a hook with a stock value. A no-op on a machine nothing was
      // recorded on.
      if not RestoreRecordedChanges(True) then
        LogWarn('Uninstall: the restore was incomplete - the changes file was copied to ' +
          ExpandConstant('{commonappdata}\' + CHANGES_KEEP_BASE) + ' so it survives this folder');
      // Fallback for a machine whose changes file is missing (an install from before
      // the changes file existed, or one somebody deleted): put the stock Windows DLL
      // back ONLY when the ServiceDll still points at the exact file this installer
      // put there. A ServiceDll that points anywhere else is somebody else's decision
      // and is left alone.
      RestoreStockServiceDllIfOurs(REG_TERMSERVICE_PARAMS, AppBin(FILE_TERMWRAP),
        ExpandConstant('{sys}\termsrv.dll'), 'Registry.TermService.ServiceDll');
      RestoreStockServiceDllIfOurs(REG_UMRDPSERVICE_PARAMS, AppBin(FILE_UMWRAP),
        ExpandConstant('{sys}\umrdp.dll'), 'Registry.UmRdpService.ServiceDll');
      // If an old TermWrap folder exists, remove it
      if DirExists(AppRoot) then
        DelTree(AppRoot, True, True, True);
      WaitWithUI(SLEEP_SHORT);
      SetStepDone(StepRemoveFolder, TXT_RemoveFolder);
      
      SetStepInProgress(StepStartSvc, TXT_RestartSvc);
      StartTermService;
      // UmRdpService is only a dependent of TermService, so starting TermService
      // does not start it. It was stopped with TermService at the top of this flow
      // and its DLL was just restored, so bring it back up on that DLL.
      if not SvcStart('UmRdpService', PS_TIMEOUT_QUERY) then
        LogWarn('Uninstall: UmRdpService did not start after the restore - a restart may be needed');
      SetStepDone(StepStartSvc, TXT_RestartSvc);
    end
    // Edit System-wide settings: deferred to ssPostInstall
    else if SelectedInstallMode = installModeEditSystemwideSettings then
    begin
      StatusOverlay.Caption := 'Preparing Create Shortcuts...';
      WizardForm.ProgressGauge.Style := npbstNormal;
    end
    // Tune performance: deferred to ssPostInstall
    else if SelectedInstallMode = installModeShowRDPInfo then
    begin
      StatusOverlay.Caption := 'Preparing to apply Group Policy settings...';
      WizardForm.ProgressGauge.Style := npbstNormal;
    end
    else if SelectedInstallMode = installModeQuickFixes then
    begin
      StatusOverlay.Caption := 'Applying Quick Fix...';
      WizardForm.ProgressGauge.Style := npbstNormal;
    end
    else if SelectedInstallMode = installModeEditShortcuts then
    begin
      StatusOverlay.Caption := 'Applying shortcut settings...';
      WizardForm.ProgressGauge.Style := npbstNormal;
    end
    // Only stop TermService when installing TermWrap
    else if (SelectedInstallMode = installModeInstall) and DoInstallTermWrap then
    begin
      StatusOverlay.Caption := 'Preparing installation...';
      WizardForm.ProgressGauge.Style := npbstNormal;
      
      // Now that UI is visible, safely stop the service (executes first, displays first)
      SetStepInProgress(StepStopSvc, TXT_StopSvc);
      StatusOverlay.Caption := 'Stopping Remote Desktop Services...';
      Log('[CurStepChanged-ssInstall] Stopping TermService for Install TermWrap');
      StopTermService;
      SetStepDone(StepStopSvc, TXT_StopSvc);
      
      // Hide gauge before Inno Setup's internal file copy paints its own progress
      WizardForm.ProgressGauge.Visible := False;
    end;
  end;
  
  if CurStep = ssPostInstall then
  begin
    LogSectionHeader('STEP TRANSITION: ssPostInstall');
    // Restore and show gauge after Inno Setup's internal file copying
    if StepsTotal > 0 then
    begin
      WizardForm.ProgressGauge.Max := StepsTotal;
      WizardForm.ProgressGauge.Position := StepsDone;
      LogDebug('Progress: restored gauge after file copy - ' + IntToStr(StepsDone) + '/' + IntToStr(StepsTotal));
    end;
    WizardForm.ProgressGauge.Visible := True;
    // Handle uninstall completion
    if SelectedInstallMode = installModeUninstall then
    begin
      StatusOverlay.Caption := 'Uninstallation complete! TermWrap has been removed.';
    end
    // Show RDP Info: display-only page, no settings to apply
    else if SelectedInstallMode = installModeShowRDPInfo then
    begin
      SetStepInProgress(StepShowRDPInfo, TXT_ShowRDPInfo);
      SetStepDone(StepShowRDPInfo, TXT_ShowRDPInfo);
      StatusOverlay.Caption := 'Done.';
      WriteInstallerLog('ShowRDPInfo: no-op step complete.');
    end
    // Edit System-wide settings flow (apply queued registry/service changes)
    else if (SelectedInstallMode = installModeEditSystemwideSettings) and DoEditSystemWideSettings then
    begin
      // Apply changes in logical order
      // Enable/Disable Remote Desktop
      if Assigned(chkEnableRDP) and (chkEnableRDP.Checked <> OrigEnableRDP) then
      begin
        SetStepInProgress(StepEnableRDP, 'Applying enable/disable Remote Desktop');
        if chkEnableRDP.Checked then
        begin
          if RegApplyDWord(HKLM, REG_TERMINAL_SERVER, 'fDenyTSConnections', 0, 'core-enable-rdp') then
            WriteInstallerLog('Applied fDenyTSConnections=0 (Enable RDP)')
          else
            WriteInstallerLog('Failed to write fDenyTSConnections');
        end
        else
        begin
          if RegApplyDWord(HKLM, REG_TERMINAL_SERVER, 'fDenyTSConnections', 1, 'user-disable-rdp') then
            WriteInstallerLog('Applied fDenyTSConnections=1 (Disable RDP)')
          else
            WriteInstallerLog('Failed to write fDenyTSConnections');
        end;
        SetStepDone(StepEnableRDP, 'Enable Remote Desktop');
      end;

      // Show users on logon screen
      if Assigned(chkShowUsers) and (chkShowUsers.Checked <> OrigShowUsers) then
      begin
        SetStepInProgress(StepShowUsers, 'Updating Show users on logon screen');
        if chkShowUsers.Checked then
        begin
          if RegApplyDWord(HKLM, REG_SHOW_USERS, 'DontDisplayLastUserName', 0, 'user-show-users') then
            WriteInstallerLog('Applied DontDisplayLastUserName=0 (Show users)')
          else
            WriteInstallerLog('Failed to write DontDisplayLastUserName');
        end
        else
        begin
          if RegApplyDWord(HKLM, REG_SHOW_USERS, 'DontDisplayLastUserName', 1, 'user-hide-users') then
            WriteInstallerLog('Applied DontDisplayLastUserName=1 (Hide users)')
          else
            WriteInstallerLog('Failed to write DontDisplayLastUserName');
        end;
        SetStepDone(StepShowUsers, 'Show users on logon screen');
      end;

      // Prevent duplicate connections per user
      if Assigned(chkPreventDuplicate) and (chkPreventDuplicate.Checked <> OrigPreventDuplicate) then
      begin
        SetStepInProgress(StepPreventDuplicate, 'Updating single-session-per-user setting');
        if chkPreventDuplicate.Checked then
        begin
          if RegApplyDWord(HKLM, REG_TERMINAL_SERVER, 'fSingleSessionPerUser', 1, 'user-single-session') then
            WriteInstallerLog('Applied fSingleSessionPerUser=1 (Single session)')
          else
            WriteInstallerLog('Failed to write fSingleSessionPerUser');
        end
        else
        begin
          if RegApplyDWord(HKLM, REG_TERMINAL_SERVER, 'fSingleSessionPerUser', 0, 'user-multi-session') then
            WriteInstallerLog('Applied fSingleSessionPerUser=0 (Allow multiple sessions)')
          else
            WriteInstallerLog('Failed to write fSingleSessionPerUser');
        end;
        SetStepDone(StepPreventDuplicate, 'Prevent duplicate connections per user');
      end;

      // Disable RDP client UDP transport (fClientDisableUDP): reduces RDP lag/stutter on lossy links
      if Assigned(chkDisableUdpTransport) and (chkDisableUdpTransport.Checked <> OrigDisableUdpTransport) then
      begin
        SetStepInProgress(StepPreventDuplicate, 'Updating RDP client UDP transport policy');
        if chkDisableUdpTransport.Checked then
        begin
          if RegApplyDWord(HKLM, REG_TS_POLICIES + '\Client', 'fClientDisableUDP', 1, 'perf-tweak-tcp-only') then
            WriteInstallerLog('Applied fClientDisableUDP=1 (UDP transport disabled)')
          else
            WriteInstallerLog('Failed to write fClientDisableUDP');
        end
        else
        begin
          if RegApplyDWord(HKLM, REG_TS_POLICIES + '\Client', 'fClientDisableUDP', 0, 'user-udp-enabled') then
            WriteInstallerLog('Applied fClientDisableUDP=0 (UDP transport enabled)')
          else
            WriteInstallerLog('Failed to write fClientDisableUDP');
        end;
        SetStepDone(StepPreventDuplicate, 'RDP Transport: Use TCP instead of UDP');
      end;

      // RDP port change
      if (StrToIntDef(Trim(edtRdpPort.Text), RDP_LISTEN_PORT) <> OrigRdpPort) then
      begin
        SetStepInProgress(StepSetRdpPort, 'Setting RDP listening port');
        if RegApplyDWord(HKLM, REG_RDP_TCP, 'PortNumber',
          StrToIntDef(Trim(edtRdpPort.Text), RDP_LISTEN_PORT), 'user-rdp-port') then
          WriteInstallerLog('Applied new RDP PortNumber=' + edtRdpPort.Text)
        else
          WriteInstallerLog('Failed to write RDP PortNumber');
        SetStepDone(StepSetRdpPort, 'Set RDP listening port');
      end;

      // RemoteFX: image quality drives whether Adaptive Graphics is enabled
      if Assigned(cmbGPImageQuality) then
      begin
        if cmbGPImageQuality.ItemIndex > 0 then
        begin
          RegApplyDWord(HKLM, REG_TS_POLICIES, 'fEnableRemoteFXAdvancedRemoteApp', 1, 'perf-tweak-remotefx');
          RegApplyDWord(HKLM, REG_TS_POLICIES, 'ImageQuality', cmbGPImageQuality.ItemIndex - 1, 'perf-tweak-image-quality');
        end
        else
        begin
          RegDeleteValue(HKLM, REG_TS_POLICIES, 'fEnableRemoteFXAdvancedRemoteApp');
          RegDeleteValue(HKLM, REG_TS_POLICIES, 'ImageQuality');
        end;
      end;
      if Assigned(cmbGPCompression) and (cmbGPCompression.ItemIndex > 0) then
        RegApplyDWord(HKLM, REG_TS_POLICIES, 'MaxCompressionLevel', cmbGPCompression.ItemIndex - 1, 'perf-tweak-compression')
      else if Assigned(cmbGPCompression) and (cmbGPCompression.ItemIndex = 0) then
        RegDeleteValue(HKLM, REG_TS_POLICIES, 'MaxCompressionLevel');

      // Repair a restrictive "Limit number of connections" value
      // (MaxInstanceCount). Deliberately not tied to any checkbox: the symptom is
      // "only one RDP session at a time", which a user cannot fix from this page,
      // and this block runs on every Edit System-wide settings pass. Absent values
      // are left alone here so this mode never creates policy values the user did
      // not ask for.
      UnlimitedSessionsChanged := False;
      // '' = write without recording: this page changes what the USER asked for, so
      // the uninstall must not undo it (only the install flow records).
      EnsureUnlimitedMaxInstanceCount('', CL, REG_TS_POLICIES, 'policy', False,
        'repair-unlimited-sessions', UnlimitedSessionsChanged);
      EnsureUnlimitedMaxInstanceCount('', CL, REG_RDP_TCP, 'listener', False,
        'repair-unlimited-sessions', UnlimitedSessionsChanged);

      // Restart RDP Service if requested
      if Assigned(chkRestartRDP) and chkRestartRDP.Checked then
      begin
        SetStepInProgress(StepRestartRDP, 'Restarting Remote Desktop Services');
        StopTermService;
        StartTermService;
        SetStepDone(StepRestartRDP, 'Restart Remote Desktop Services');
      end
      else if UnlimitedSessionsChanged then
        WriteInstallerLog('Registry: MaxInstanceCount changed, but Remote Desktop ' +
          'Services was not restarted - restart the service or reboot before the ' +
          'new connection limit takes effect');

      StatusOverlay.Caption := 'System changes applied.';
    end
    // Edit System-wide settings fallback (no changes queued): create shortcuts for existing users
    else if SelectedInstallMode = installModeEditSystemwideSettings then
    begin
      SetStepInProgress(StepCreateShortcuts, TXT_CreateShortcuts);
      StatusOverlay.Caption := 'Creating RDP shortcuts...';
      CreateShortcutsForExistingUsers;
      // Create Shortcuts path completed
      SetStepDone(StepCreateShortcuts, TXT_CreateShortcuts);
      SetStepInProgress(StepPreTrust, TXT_PreTrust);
      StatusOverlay.Caption := 'Pre-trusting Remote Desktop certificate...';
      PreTrustRDPCertCurrentUser;
      SetStepDone(StepPreTrust, TXT_PreTrust);
      ClearPasswordsFromMemory;
      StatusOverlay.Caption := 'Create Shortcuts executed.';
    end
    // Quick Fixes execution
    else if SelectedInstallMode = installModeQuickFixes then
    begin
      if Assigned(rbQFRestartRDP) and rbQFRestartRDP.Checked then
      begin
        SetStepInProgress(StepQuickFixes, 'Restarting Remote Desktop Services');
        LogDebug('QuickFixes: Restarting RDP Service');
        StopTermService;
        StartTermService;
        SetStepDone(StepQuickFixes, 'Restart Remote Desktop Services');
        StatusOverlay.Caption := 'RDP Service restarted.';
        WriteInstallerLog('QuickFixes: Restart RDP Service completed.');
      end
      else if Assigned(rbQFAccountNeverExpires) and rbQFAccountNeverExpires.Checked then
      begin
        SetStepInProgress(StepQuickFixes, 'Setting all Local Accounts to Never Expire');
        // Routed through ADSI (see SetAllLocalAccountsPasswordNeverExpires).
        // A Get-LocalUser/Set-LocalUser pipeline fails outright when the
        // LocalAccounts module is absent, which LogCapabilityProbe reports.
        SetAllLocalAccountsPasswordNeverExpires;
        LogDebug('QuickFixes: PasswordNeverExpires PowerShell exit=' + IntToStr(ResultCode));
        WriteInstallerLog('QuickFixes: Set all Local Accounts to Never Expire (exit=' + IntToStr(ResultCode) + ')');
        SetStepDone(StepQuickFixes, 'Set all Local Accounts to Never Expire');
        StatusOverlay.Caption := 'Accounts never expire applied.';
      end
      else if Assigned(rbQFRestoreTermService) and rbQFRestoreTermService.Checked then
      begin
        SetStepInProgress(StepQuickFixes, 'Restoring deleted Remote Desktop Service');
        LogDebug('QuickFixes: Restoring TermService registry keys');
        ExtractTemporaryFile('restore_term_service.reg');
        ResultCode := RunCmdHidden('reg.exe import "' + ExpandConstant('{tmp}\restore_term_service.reg') + '"');
        LogDebug('QuickFixes: reg.exe import exit=' + IntToStr(ResultCode));
        WriteInstallerLog('QuickFixes: Restore TermService (exit=' + IntToStr(ResultCode) + ')');
        SetStepDone(StepQuickFixes, 'Restore deleted Remote Desktop Service');
        StatusOverlay.Caption := 'Remote Desktop Service restored.';
      end
      else if Assigned(rbQFLowFPS) and rbQFLowFPS.Checked then
      begin
        SetStepInProgress(StepQuickFixes, 'Applying Low FPS and Lag troubleshooting settings');
        LogDebug('QuickFixes: Applying Low FPS and Lag troubleshooting settings');
        ApplyLowFPSRecommended;
        SetStepDone(StepQuickFixes, 'Apply Low FPS and Lag troubleshooting settings');
        StatusOverlay.Caption := 'Low FPS and lag settings applied. Reconnect your RDP session.';
      end;
    end
    else if SelectedInstallMode = installModeEditShortcuts then
    begin
      // Apply the deferred shortcut writes HERE, on the Installing page, so the
      // user actually sees the progress page while the .rdp files are written and
      // signed (NextButtonClick only queued the work - see ApplyEditShortcutSettings).
      SetStepInProgress(StepCreateShortcuts, ShortcutApplyStepCaption);
      if EditShortcutApplyPending then
      begin
        StatusOverlay.Caption := 'Applying shortcut settings...';
        WizardForm.Update;
        ApplyEditShortcutSettings;
        EditShortcutApplyPending := False;
      end
      else
        LogDebug('ssPostInstall: no deferred shortcut settings to apply');
      StatusOverlay.Caption := 'Shortcut settings applied.';
      SetStepDone(StepCreateShortcuts, ShortcutApplyStepCaption);
    end
    // Install TermWrap: Download VC++, apply registry, start service
    else if (SelectedInstallMode = installModeInstall) and DoInstallTermWrap then
    begin
      SetStepInProgress(StepEnsureVC, TXT_EnsureVC);
      // Check if VC++ Redistributable is already installed (unless debug mode)
      if DebugMode or (not IsVCRedistInstalled) then
      begin
        LogSectionHeader('VC++ REDIST CHECK/INSTALL');
        LogKeyValue('DebugMode', BoolToStr(DebugMode));
        LogKeyValue('SimulateNoVCRedist', BoolToStr(SimulateNoVCRedist));
        LogKeyValue('Download URL', URL_VCREDIST_X64);
        StatusOverlay.Caption := 'Downloading VC++ Redistributable from Microsoft...';
        
        // Download VC++ Redistributable from Microsoft
        VCRedistPath := TempFile('vc_redist.x64.exe');
        LogKeyValue('Installer temp path', VCRedistPath);
        
        // In-process download: the fetched binary never appears as an argument
        // on a script-host command line.
        if DownloadFileNative(URL_VCREDIST_X64, VCRedistPath, 'vcpp-redist-dependency') then
          ResultCode := 0
        else
          ResultCode := 1;
        LogKeyValue('Download exit code', IntToStr(ResultCode));
        LogKeyValue('Installer file exists after download', BoolToStr(FileExists(VCRedistPath)));
        
        StatusOverlay.Caption := 'Installing VC++ Redistributable (this may take a minute)...';
        WizardForm.Update;
        
        // Validate publisher before running downloaded installer
        if FileExists(VCRedistPath) and IsSignedByMicrosoftCorporation(VCRedistPath) then
        begin
          Exec(VCRedistPath, '/install /quiet /norestart', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
          LogKeyValue('Installer execution exit code', IntToStr(ResultCode));
          if ResultCode <> 0 then
            PromptManualDownload('VC++ Redistributable (2015-2022 x64)', URL_VCREDIST_X64, 'Installer execution failed (exit code ' + IntToStr(ResultCode) + ')');
        end
        else
        begin
          Log('ERROR: VC++ download/signature validation failed.');
          PromptManualDownload('VC++ Redistributable (2015-2022 x64)', URL_VCREDIST_X64, 'Download or signature validation failed (exit code ' + IntToStr(ResultCode) + ')');
        end;
        if FileExists(VCRedistPath) then
          ImportAndDeleteTempFile(VCRedistPath, 'VC++ redistributable download');
      end
      else
      begin
        LogSectionHeader('VC++ REDIST CHECK/INSTALL');
        Log('VC++ Redistributable detected. Skipping download/install.');
        StatusOverlay.Caption := 'VC++ Redistributable already installed, skipping...';
      end;
      // VC++ ensured (installed or skipped)
      SetStepDone(StepEnsureVC, TXT_EnsureVC);

      // Disable the "RDP Wrapper Autoupdate" scheduled task if it was detected
      // at the options page - its autoupdate re-applies RDP Wrapper's hooks and
      // breaks TermWrap.
      if RdpWrapperAutoupdatePresent then
      begin
        SetStepInProgress(StepDisableRdpWrapperTask, TXT_DisableRdpWrapperTask);
        StatusOverlay.Caption := 'Disabling RDP Wrapper autoupdate task...';
        DisableRdpWrapperAutoupdateTask;
        SetStepDone(StepDisableRdpWrapperTask, TXT_DisableRdpWrapperTask);
      end;

      // Install and configure TermWrap
      SetStepInProgress(StepConfigureService, TXT_ConfigureService);
      StatusOverlay.Caption := 'Installing and configuring TermWrap...';
      // TermWrap files are bundled and copied earlier; no external installer to run.
      WaitWithUI(SLEEP_SHORT);
      
      // Every write below goes through RegApplyAndRecord* / the recorded variant of
      // the MaxInstanceCount repair: the value the machine held a moment before is
      // written to {app}\system-changes.ini as the Original, so the uninstall puts
      // back what was really there instead of a hard-coded "stock" value - and a
      // write that changes nothing records nothing.

      // Set ServiceDll to TermWrap
      LogSectionHeader('REGISTRY: TermWrap service configuration');
      CL.Clear;
      AddChangeComment(CL, 'What: the DLL Remote Desktop Services (TermService) loads - its ServiceDll.');
      AddChangeComment(CL, 'Why:  TermWrap works by REPLACING that DLL with its own TermWrap.dll, which');
      AddChangeComment(CL, '      is what allows more than one Remote Desktop session on editions that');
      AddChangeComment(CL, '      are licensed for one. The Original below is what Windows had there');
      AddChangeComment(CL, '      before the install - normally %SystemRoot%\System32\termsrv.dll.');
      AddChangeComment(CL, 'Undo: set ServiceDll back to the Original value, then restart the "Remote');
      AddChangeComment(CL, '      Desktop Services" service in services.msc (or reboot).');
      if RegApplyAndRecordString('Registry.TermService.ServiceDll', CL, HKLM, 'HKLM',
        REG_TERMSERVICE_PARAMS, 'ServiceDll', AppBin(FILE_TERMWRAP), 'core-service-dll-hook') then
        WriteInstallerLog('Registry: Set TermService ServiceDll=' + AppBin(FILE_TERMWRAP))
      else
        WriteInstallerLog('Registry: FAILED to set TermService ServiceDll');

      // Enable RDP connections
      CL.Clear;
      AddChangeComment(CL, 'What: "Remote Desktop" on/off (fDenyTSConnections).');
      AddChangeComment(CL, 'Why:  TermWrap can only accept incoming connections when Remote Desktop is');
      AddChangeComment(CL, '      enabled. 0 = enabled, 1 = disabled.');
      AddChangeComment(CL, 'Undo: set fDenyTSConnections back to the Original value (1 on a machine that');
      AddChangeComment(CL, '      shipped with Remote Desktop off) - Settings > System > Remote Desktop');
      AddChangeComment(CL, '      switches the same value.');
      if RegApplyAndRecordDWord('Registry.TerminalServer.fDenyTSConnections', CL, HKLM, 'HKLM',
        REG_TERMINAL_SERVER, 'fDenyTSConnections', 0, 'core-enable-rdp') then
        WriteInstallerLog('Registry: Set fDenyTSConnections=0 (RDP enabled)')
      else
        WriteInstallerLog('Registry: FAILED to set fDenyTSConnections');

      // Require single session per user (prevents multiple concurrent RDP sessions for same account)
      CL.Clear;
      AddChangeComment(CL, 'What: whether one account may hold more than one Remote Desktop session at a');
      AddChangeComment(CL, '      time (fSingleSessionPerUser).');
      AddChangeComment(CL, 'Why:  the installer limits each account to one session, which is what the');
      AddChangeComment(CL, '      session-per-user model TermWrap is set up for expects. 1 = one session per');
      AddChangeComment(CL, '      user, 0 = an account may log on to several sessions at once.');
      AddChangeComment(CL, 'Undo: set fSingleSessionPerUser back to the Original value.');
      if RegApplyAndRecordDWord('Registry.TerminalServer.fSingleSessionPerUser', CL, HKLM, 'HKLM',
        REG_TERMINAL_SERVER, 'fSingleSessionPerUser', 1, 'core-single-session') then
        WriteInstallerLog('Registry: Set fSingleSessionPerUser=1 (single session per user)')
      else
        WriteInstallerLog('Registry: FAILED to set fSingleSessionPerUser');

      // Allow RDP client to remain connected when minimized
      CL.Clear;
      AddChangeComment(CL, 'What: this machine''s Remote Desktop client behaviour when its window is');
      AddChangeComment(CL, '      minimised (RemoteDesktop_SuppressWhenMinimized), machine-wide.');
      AddChangeComment(CL, 'Why:  2 keeps a session connected while the client window is minimised, so a');
      AddChangeComment(CL, '      connection is not dropped by accident.');
      AddChangeComment(CL, 'Undo: set it back to the Original value (Windows'' own default is unticked in');
      AddChangeComment(CL, '      the client''s Experience tab, which writes a different value).');
      if RegApplyAndRecordDWord('Registry.TerminalServerClient.RemoteDesktop_SuppressWhenMinimized',
        CL, HKLM, 'HKLM', 'Software\Microsoft\Terminal Server Client',
        'RemoteDesktop_SuppressWhenMinimized', 2, 'client-ux-default') then
        WriteInstallerLog('Registry: Set RemoteDesktop_SuppressWhenMinimized=2 (allow minimized RDP)')
      else
        WriteInstallerLog('Registry: FAILED to set RemoteDesktop_SuppressWhenMinimized');

      // Accept RDP launch consent prompt by default
      CL.Clear;
      AddChangeComment(CL, 'What: the "Remote Desktop Connection will connect to..." consent prompt of the');
      AddChangeComment(CL, '      current user (RdpLaunchConsentAccepted, under that user''s own hive).');
      AddChangeComment(CL, 'Why:  the installer launches shortcuts it created for this user; accepting the');
      AddChangeComment(CL, '      prompt once (what clicking "Don''t ask me again" writes) keeps those');
      AddChangeComment(CL, '      launches unimpeded.');
      AddChangeComment(CL, 'Undo: delete the value, or set it back to the Original value - both simply');
      AddChangeComment(CL, '      bring the prompt back.');
      if RegApplyAndRecordDWord('Registry.HKCU.TerminalServerClient.RdpLaunchConsentAccepted',
        CL, HKCU, 'HKCU', 'Software\Microsoft\Terminal Server Client',
        'RdpLaunchConsentAccepted', 1, 'client-ux-default') then
        WriteInstallerLog('Registry: Set RdpLaunchConsentAccepted=1 (consent accepted)')
      else
        WriteInstallerLog('Registry: FAILED to set RdpLaunchConsentAccepted');

      // Unlimited simultaneous RDP connections. MaxInstanceCount is the "Limit
      // number of connections" value: 1 = a single session machine-wide, 999999
      // and 0xFFFFFFFF = unlimited. It exists both as the Terminal Services policy
      // and on the RDP-Tcp listener, and either copy can be left at 1 by a tweak
      // tool, tsconfig.msc or an old GPO - so both are normalised. The policy copy
      // is written even when absent (unchanged behaviour); the listener copy is
      // only raised so the stock 0xFFFFFFFF default is never downgraded to 999999.
      UnlimitedSessionsChanged := False;
      CL.Clear;
      AddChangeComment(CL, 'What: the group policy "Limit number of connections" (MaxInstanceCount).');
      AddChangeComment(CL, 'Why:  1 means ONE Remote Desktop session for the whole machine - the classic');
      AddChangeComment(CL, '      "it only lets me have one session at a time" report. It is raised to ' +
        IntToStr(RDP_MAX_CONNECTIONS_UNLIMITED) + ' (unlimited).');
      AddChangeComment(CL, '      The value did not exist before the install unless Original says otherwise.');
      AddChangeComment(CL, 'Undo: set MaxInstanceCount back to the Original value, or delete it when');
      AddChangeComment(CL, '      Original is ' + CHG_ABSENT + '.');
      EnsureUnlimitedMaxInstanceCount('Registry.TerminalServices.MaxInstanceCount', CL,
        REG_TS_POLICIES, 'policy', True, 'core-unlimited-sessions', UnlimitedSessionsChanged);
      CL.Clear;
      AddChangeComment(CL, 'What: the same "Limit number of connections" value, on the RDP-Tcp listener');
      AddChangeComment(CL, '      (tsconfig.msc -> RDP-Tcp -> Network Adapter -> Maximum connections).');
      AddChangeComment(CL, 'Why:  a connection limit on the listener caps the machine just as the policy');
      AddChangeComment(CL, '      does, so a restrictive value here is raised to ' +
        IntToStr(RDP_MAX_CONNECTIONS_UNLIMITED) + ' as well.');
      AddChangeComment(CL, '      Windows'' own unlimited value is 0xFFFFFFFF, so this normally changes');
      AddChangeComment(CL, '      nothing and is then not recorded at all.');
      AddChangeComment(CL, 'Undo: set it back to the Original value.');
      EnsureUnlimitedMaxInstanceCount('Registry.RdpTcp.MaxInstanceCount', CL,
        REG_RDP_TCP, 'listener', False, 'core-unlimited-sessions', UnlimitedSessionsChanged);

      // Disable RDP client UDP transport by default: prevents RDP lag/stutter in many cases
      CL.Clear;
      AddChangeComment(CL, 'What: the group policy that turns off the RDP client''s UDP transport');
      AddChangeComment(CL, '      (fClientDisableUDP under ...\Terminal Services\Client).');
      AddChangeComment(CL, 'Why:  1 forces the connection over TCP, which removes a common cause of');
      AddChangeComment(CL, '      stutter and dropped frames on lossy or Wi-Fi links.');
      AddChangeComment(CL, 'Undo: set fClientDisableUDP back to the Original value (0 or absent lets the');
      AddChangeComment(CL, '      client use UDP again).');
      if RegApplyAndRecordDWord('Registry.TerminalServices.Client.fClientDisableUDP', CL, HKLM,
        'HKLM', REG_TS_POLICIES + '\Client', 'fClientDisableUDP', 1, 'perf-tweak-tcp-only') then
        WriteInstallerLog('Registry: Set fClientDisableUDP=1 (UDP transport disabled)')
      else
        WriteInstallerLog('Registry: FAILED to set fClientDisableUDP');

      // RemoteFX image quality and compression level. These two are the values the
      // "Low FPS and Lag Troubleshooting" quick fix writes (ApplyLowFPSRecommended),
      // so an install has to leave them at the same recommended values - otherwise a
      // user who installed the product and then runs that quick fix sees "Not set" for
      // both rows and the quick fix reads as if it were fixing something the install
      // should already have done. Both are recorded so the uninstall puts back what
      // this machine really had (an absent value is removed again, see
      // RestoreRegistryFromChanges).
      CL.Clear;
      AddChangeComment(CL, 'What: the group policy that sets the RemoteFX image encoding');
      AddChangeComment(CL, '      quality (ImageQuality under ...\Terminal Services).');
      AddChangeComment(CL, 'Why:  2 - High keeps the encoding quality the RemoteFX Adaptive');
      AddChangeComment(CL, '      Graphics pipeline is normally expected to use, and it is the value');
      AddChangeComment(CL, '      the Low FPS and Lag quick fix recommends.');
      AddChangeComment(CL, 'Undo: set ImageQuality back to the Original value, or delete it when');
      AddChangeComment(CL, '      Original is ' + CHG_ABSENT + ' (absent lets Windows choose).');
      if RegApplyAndRecordDWord('Registry.TerminalServices.ImageQuality', CL, HKLM, 'HKLM',
        REG_TS_POLICIES, 'ImageQuality', 2, 'perf-tweak-image-quality') then
        WriteInstallerLog('Registry: Set ImageQuality=2 (High)')
      else
        WriteInstallerLog('Registry: FAILED to set ImageQuality');

      CL.Clear;
      AddChangeComment(CL, 'What: the group policy that sets the RemoteFX compression level');
      AddChangeComment(CL, '      (MaxCompressionLevel under ...\Terminal Services).');
      AddChangeComment(CL, 'Why:  2 - Balanced is the recommended middle setting (1 - Memory is');
      AddChangeComment(CL, '      the other suitable choice for a same-PC session) and it is the');
      AddChangeComment(CL, '      value the Low FPS and Lag quick fix recommends.');
      AddChangeComment(CL, 'Undo: set MaxCompressionLevel back to the Original value, or delete it');
      AddChangeComment(CL, '      when Original is ' + CHG_ABSENT + ' (absent lets Windows choose).');
      if RegApplyAndRecordDWord('Registry.TerminalServices.MaxCompressionLevel', CL, HKLM,
        'HKLM', REG_TS_POLICIES, 'MaxCompressionLevel', 2, 'perf-tweak-compression') then
        WriteInstallerLog('Registry: Set MaxCompressionLevel=2 (Balanced)')
      else
        WriteInstallerLog('Registry: FAILED to set MaxCompressionLevel');

      // Ensure TermService runs under the expected service account. Recorded too: a
      // service account is a machine setting like any other, and the account this
      // replaces is whatever the service really had (normally NetworkService, in
      // which case nothing is written and nothing is recorded).
      CL.Clear;
      AddChangeComment(CL, 'What: the account the Remote Desktop Services service runs as (ObjectName).');
      AddChangeComment(CL, 'Why:  TermWrap is loaded by that service, and services that log on as a');
      AddChangeComment(CL, '      user account can be denied the privileges it needs; NT AUTHORITY\Network');
      AddChangeComment(CL, '      Service is what Windows itself uses, so this normally changes nothing.');
      AddChangeComment(CL, 'Undo: set ObjectName back to the Original value, then reboot (the Service');
      AddChangeComment(CL, '      Control Manager caches a service account until the next start).');
      SvcEnsureServiceAccountRecorded('Registry.TermService.ObjectName', CL, 'TermService',
        'NT AUTHORITY\NetworkService', 'required-service-account');


      // Windows Home only: UmWrap.dll (camera and USB redirection) and EndpWrap.dll
      // (audio recording redirection) - the two components Home ships without. Runs
      // here because TermService and UmRdpService are stopped by now, so the hooks
      // written here are the ones the services load when they start again below.
      ApplyHomeEditionExtras;

      // Don't start the service yet - wait until all users are created
      SetStepDone(StepConfigureService, TXT_ConfigureService);
    end
    else if SelectedInstallMode = installModeRemoveUsers then
    begin
      SetStepInProgress(StepRemoveUsers, TXT_RemoveUsers);
      StatusOverlay.Caption := 'Removing selected user accounts...';
      LogDebug('ssPostInstall: Removing ' + IntToStr(RemoveUsersSelectedForDeletion.Count) + ' user account(s)');

      RemoveUsersFailedDeletes.Clear;
      for i := 0 to RemoveUsersSelectedForDeletion.Count - 1 do
      begin
        ParseUserEntry(RemoveUsersSelectedForDeletion[i], UserName, Password);
        StatusOverlay.Caption := 'Removing user account (' + IntToStr(i + 1) + ' of ' + IntToStr(RemoveUsersSelectedForDeletion.Count) + '): ' + UserName;
        StatusOverlay.Visible := True;
        WizardForm.Update;
        LogDebug('Removing user account (' + IntToStr(i + 1) + ' of ' + IntToStr(RemoveUsersSelectedForDeletion.Count) + '): ' + UserName);
        if DeleteUserAccount(UserName, Password = 'True', DeleteErrMsg) then
          LogInfo('Removed user account: ' + UserName)
        else
        begin
          RemoveUsersFailedDeletes.Add(UserName + '|' + DeleteErrMsg);
          LogError('DeleteUserAccount failed for ' + UserName + ': ' + DeleteErrMsg);
        end;
      end;

      SetStepDone(StepRemoveUsers, TXT_RemoveUsers);
      if RemoveUsersFailedDeletes.Count > 0 then
        StatusOverlay.Caption := 'Some user accounts could not be removed.'
      else
        StatusOverlay.Caption := 'User accounts removed successfully.';
    end;

    // Create all user accounts and RDP files (skip for uninstall and Create Shortcuts)
    if SelectedInstallMode = installModeInstall then
    begin
      // Create user accounts and RDP shortcuts
      
      if UsersList.Count > 0 then
      begin
        SetStepInProgress(StepCreateUsers, TXT_CreateUsers);
        // Log contents of UsersList to aid debugging when no users are created
        WriteInstallerLog('DEBUG: UsersList.Count=' + IntToStr(UsersList.Count));
        try
          for i := 0 to UsersList.Count - 1 do
            WriteInstallerLog('DEBUG: UsersList[' + IntToStr(i) + ']=' + MaskPasswordInEntry(UsersList[i]));
        except
          // Defensive: avoid crashing installer when logging fails
        end;
        // CreateRDPUsers populates CreatedUsersList with verified accounts only and
        // records every failure (with its reason) in UserCreateFailures.
        CreatedUsersList.Clear;
        CreatedShortcutPaths.Clear;
        UserCreateFailures.Clear;
        CreateRDPUsers;
        SetStepDone(StepCreateUsers, TXT_CreateUsers);
        if UserCreateFailures.Count > 0 then
          StatusOverlay.Caption := 'Some user accounts could not be created correctly.'
        else
          StatusOverlay.Caption := 'User accounts created successfully.';
      end;
      
      // CreatedUsersList was populated inside CreateRDPUsers with the accounts that
      // were created AND verified. Accounts that could not be set up are recorded in
      // UserCreateFailures and are reported on the finish page instead of being
      // listed as successes.
      
      // Clear passwords from memory immediately after use
      ClearPasswordsFromMemory;

      // If shortcuts were requested for existing users, create them now
      if ShortcutsList.Count > 0 then
      begin
        SetStepInProgress(StepCreateShortcuts, TXT_CreateShortcuts);
        CreateShortcutsForExistingUsers;
        SetStepDone(StepCreateShortcuts, TXT_CreateShortcuts);
      end;
    end;

    // === Advanced editing for new single-user shortcut ===
    // If the user checked "Open advanced shortcut options", unsign the created shortcut
    // here (during ssPostInstall). The mstsc /edit launch and re-sign will be handled
    // on Page_CreateShortcutAdvanced (after the Installing page) so the user sees the
    // instruction graphic and can click Next to finalize.
    if DoShowMstscEdit then
    begin
      // Resolve the username for the single shortcut
      if (CreateUserMode = createUserModeNew) and (CreatedUsersList.Count = 1) then
        UserName := CreatedUsersList[0]
      else if (CreateUserMode = createUserModeExisting) and (ShortcutsList.Count = 1) then
        ParseUserEntry(ShortcutsList[0], UserName, Password)
      else
        UserName := '';
      // Use the shared path resolver (same logic as CreateRDPShortcut)
      if UserName <> '' then
        AdvancedEditShortcutPath := GetShortcutPathForUser(UserName);
      // Unsign only — mstsc /edit is launched on the advanced page
      if (AdvancedEditShortcutPath <> '') and FileExists(AdvancedEditShortcutPath) then
      begin
        WriteInstallerLog('Advanced Edit (new shortcut): Un-signing ' + AdvancedEditShortcutPath);
        UnSignRdpFile(AdvancedEditShortcutPath);
        StatusOverlay.Caption := 'Shortcut unsigned, ready for editing.';
      end;
    end;

    // Start TermService (only when TermWrap was installed) - this creates the SSL certificate
    if (SelectedInstallMode = installModeInstall) and DoInstallTermWrap then
    begin
      SetStepInProgress(StepStartSvc, TXT_StartSvc);
      StatusOverlay.Caption := 'Starting Remote Desktop Services...';
      // Start TermService after all files and registry are done
      ResultCode := StartTermServiceEx;
      if ResultCode = 0 then
      begin
        SleepWithUI(SLEEP_EXTRALONG); // Wait for service to fully initialize and create certificate
        SetStepDone(StepStartSvc, TXT_StartSvc);
      end
      else
      begin
        Log('WARNING: TermService failed to start with exit code ' + IntToStr(ResultCode));
        SetStepDone(StepStartSvc, TXT_StartSvc); // Mark as done even if failed (might already be running)
        SleepWithUI(SLEEP_LONG); // Give extra time if service had issues
      end;

      // Windows Home: UmWrap.dll is UmRdpService's ServiceDll, and UmRdpService was
      // stopped together with TermService before that hook was written. Start it again
      // so the hook actually loads (SvcStart treats "already running" as success).
      if UmWrapHooked then
      begin
        if SvcStart('UmRdpService', PS_TIMEOUT_QUERY) then
          LogInfo('HomeExtras: UmRdpService is running with UmWrap.dll (camera and USB redirection active)')
        else
          LogWarn('HomeExtras: UmRdpService did not reach RUNNING after the UmWrap hook was written - a restart may be needed');
      end;
    end;
    
    // Pre-trust for current user in all Install sub-flows (AFTER service starts if applicable)
    if SelectedInstallMode = installModeInstall then
    begin
      SetStepInProgress(StepPreTrust, TXT_PreTrust);
      StatusOverlay.Caption := 'Pre-trusting Remote Desktop certificate...';
      PreTrustRDPCertCurrentUser;
      // Pre-trust is optional - don't fail install if cert doesn't exist yet
      SetStepDone(StepPreTrust, TXT_PreTrust);
    end;

    // Verify RDP is listening (only when TermWrap was installed)
    if (SelectedInstallMode = installModeInstall) and DoInstallTermWrap then
    begin
      SetStepInProgress(StepCheckRDP, TXT_CheckRDP);
      StatusOverlay.Caption := 'Verifying RDP service...';

      // Check for Razer Cortex - its "Boost" feature is known to cause RDP disconnects
      LogSectionHeader('RAZER CORTEX CHECK');
      if IsProcessRunningByName('Cortex') then
        ResultCode := 0
      else
        ResultCode := 1;
      Log('Razer Cortex detection exit code = ' + IntToStr(ResultCode) + ' (0=found, 1=not found)');
      if ResultCode = 0 then
      begin
        MessageBox(0,
          'Razer Cortex "Boost" feature is known to cause RDP disconnects.' + #13#10#13#10 +
          'Here are 3 ways to resolve this:' + #13#10 +
          '  1. Uninstall Razer Cortex if it is not needed' + #13#10 +
          '      OR' + #13#10#13#10 +
          '  2. Open Razer Cortex: In ''Booster'', disable ''Auto-boost''' + #13#10 +
          '      OR' + #13#10#13#10 +
          '  3. Open Razer Cortex: In ''Booster'' > ''Services'', ensure ''TermService'' and ''UmRdpService'' are unchecked',
          'Razer Cortex detected on your device',
          MB_OK + $40);
      end;
      
      // Read the configured listening port from registry
      if RegQueryDWordValue(HKLM, REG_RDP_TCP, 'PortNumber', PortNumber) then
        // PortNumber already set from registry
      else
        PortNumber := RDP_LISTEN_PORT;
      
      // Ask the SAME helper that renders the "Show RDP Info" status line
      // (netstat-based, bounded by the watchdog), so one implementation answers
      // both questions.
      if IsRdpListeningOnPort(PortNumber) then
        ResultCode := 0
      else
        ResultCode := 1;

      if ResultCode = 0 then
      begin
        SetStepDone(StepCheckRDP, TXT_CheckRDP);
      end
      else
      begin
        SetStepDone(StepCheckRDP, TXT_CheckRDP);
        if MsgBox('RDP service is not detected as listening on port ' + IntToStr(PortNumber) + '.' + #13#10#13#10 +
                  'A system restart usually resolves this issue.' + #13#10#13#10 +
                  'Would you like to restart your computer now?', mbConfirmation, MB_YESNO) = IDYES then
        begin
          // User chose to restart now
          Exec('shutdown.exe', '/r /t 5 /c "Restarting to complete TermWrap setup"', '', SW_HIDE, ewNoWait, ResultCode);
        end;
      end;
    end;
  end;
  finally
    CL.Free;
    BusyDepth := BusyDepth - 1;
    if BusyDepth < 0 then BusyDepth := 0;
  end;
end;

// Undo the installer-created authorisation group (see EnsureRdpAuthorisationGroup):
// the logon right is taken off the group's SID and, only when THIS installer
// created the group, the group itself is deleted. A group the installer did not
// create - the built-in "Remote Desktop Users" group on Pro, or one somebody made
// by hand - is never modified or deleted.
procedure RemoveRdpAuthorisationGroup;
var
  GroupName, GroupSid, Created, OutText: string;
  Rc: Integer;
begin
  LogEntry('RemoveRdpAuthorisationGroup');
  if not ChangesFileHasSection(CHG_SECTION_RDP_AUTH_GROUP) then
  begin
    LogDebug('RemoveRdpAuthorisationGroup: no installer-created authorisation group recorded - nothing to undo');
    LogExit('RemoveRdpAuthorisationGroup');
    exit;
  end;

  GroupName := ChangesFileRead(CHG_SECTION_RDP_AUTH_GROUP, CHG_RDPAUTH_GROUP);
  GroupSid := ChangesFileRead(CHG_SECTION_RDP_AUTH_GROUP, CHG_RDPAUTH_SID);
  Created := ChangesFileRead(CHG_SECTION_RDP_AUTH_GROUP, CHG_RDPAUTH_CREATED);

  if GroupSid <> '' then
  begin
    OutText := RunHelperCapture('--remove-rdp-right "' + GroupSid + '"', 'rm_rdp_right', Rc);
    if Pos('RDP_RIGHT|REMOVED', OutText) > 0 then
      LogInfo('Uninstall: SeRemoteInteractiveLogonRight removed from ' + GroupSid + ' ("' + GroupName + '")')
    else
      LogWarn('Uninstall: could not remove SeRemoteInteractiveLogonRight from ' + GroupSid +
        ' (helper exit=' + IntToStr(Rc) + '); the group still carries the right');
  end;

  if CompareText(Created, CHG_YES) = 0 then
  begin
    if GroupName = '' then
      LogWarn('Uninstall: the recorded authorisation group has no name - it cannot be deleted')
    else if RunNetHiddenCapture('localgroup ' + QuoteExeArg(GroupName) + ' /delete',
      'delgrp_rdpauth_uninstall') = 0 then
      LogInfo('Uninstall: deleted the installer-created group "' + GroupName + '"')
    else
      LogWarn('Uninstall: could not delete the installer-created group "' + GroupName + '"');
  end;

  // Undo the listener ACE the Home path added (see GrantRdpListenerAccess). When
  // the installer also created the Security value, deleting it puts Windows' own
  // default descriptor back.
  if CompareText(ChangesFileRead(CHG_SECTION_RDP_AUTH_GROUP, CHG_RDPAUTH_LISTENER_ACE), CHG_YES) = 0 then
  begin
    if GroupSid = '' then
      LogWarn('Uninstall: the recorded listener ACE has no SID - it cannot be removed')
    else
    begin
      if CompareText(ChangesFileRead(CHG_SECTION_RDP_AUTH_GROUP, CHG_RDPAUTH_LISTENER_VALUE), CHG_YES) = 0 then
        OutText := RunHelperCapture('--grant-rdp-listener "' + GroupSid + '" --remove --delete-value',
          'rm_rdp_listener', Rc)
      else
        OutText := RunHelperCapture('--grant-rdp-listener "' + GroupSid + '" --remove',
          'rm_rdp_listener', Rc);
      if (Pos('RDP_LISTENER|ACE_REMOVED', OutText) > 0) or (Pos('RDP_LISTENER|VALUE_DELETED', OutText) > 0) or
         (Pos('RDP_LISTENER|NOTHING_TO_DO', OutText) > 0) then
        LogInfo('Uninstall: the RDP listener ACE for ' + GroupSid + ' was removed')
      else
        LogWarn('Uninstall: could not remove the RDP listener ACE for ' + GroupSid +
          ' (helper exit=' + IntToStr(Rc) + ')');
      // Put back in place: a descriptor change is only read when the listener
      // starts, so a restart is needed for the removal to take effect too.
      StopTermService;
      StartTermService;
    end;
  end;

  ChangesFileRemoveSection(CHG_SECTION_RDP_AUTH_GROUP);
  LogExit('RemoveRdpAuthorisationGroup');
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  // Handle removal when using the standard uninstaller
  if CurUninstallStep = usUninstall then
  begin
    // The authorisation group first: its logon right has to come off the group
    // SID before the group is deleted, and both are recorded in the changes
    // file, so a machine the installer never created a group on is a no-op.
    RemoveRdpAuthorisationGroup;
    // Undo everything {app}\system-changes.ini records: the TermService ServiceDll
    // hook, the policy and client values, MaxInstanceCount, the LocalDevices
    // pre-trust entry, the Windows Home extras (two System32 DLLs, three policy
    // values, the UmRdpService hook) and the signing certificate. The pre-trust entry
    // is restored FROM THE FILE now, instead of the blind delete that used to be here
    // - a value the user already had before the install is put back, not lost.
    //
    // The file still exists at this point (the uninstaller removes the installed
    // files after this step), so a machine nothing was recorded on is a no-op and
    // running it twice is safe.
    //
    // Services are NOT restarted here: dropping somebody's live Remote Desktop
    // session to finish an uninstall is not the uninstaller's call. The restored
    // registry values are picked up the next time the service starts.
    if not RestoreRecordedChanges(False) then
      LogWarn('Uninstall: the restore was incomplete - the changes file was copied to ' +
        ExpandConstant('{commonappdata}\' + CHANGES_KEEP_BASE));
  end;
end;

// Show or hide the shortcut name editing controls (label, edit box, extension).
// When hiding, the multi-shortcut note label is shown in their place.
procedure ShowShortcutNameEdit(const ShowNameEdit: Boolean);
begin
  LogEntry('ShowShortcutNameEdit');
  LogDebug('ShowShortcutNameEdit: ShowNameEdit=' + BoolToStr(ShowNameEdit));
  if Assigned(lblShortcutName) then
    lblShortcutName.Visible := ShowNameEdit;
  if Assigned(edtShortcutName) then
    edtShortcutName.Visible := ShowNameEdit;
  if Assigned(lblShortcutExtension) then
    lblShortcutExtension.Visible := ShowNameEdit;
  if Assigned(lblMultiShortcutEditingNote) then
    lblMultiShortcutEditingNote.Visible := not ShowNameEdit;
  LogExit('ShowShortcutNameEdit');
end;

// Populates the page that has just become visible. Never call this directly: call
// CurPageChanged, which guards against re-entrancy and freezes navigation while
// the populate pass runs.
procedure PopulateCurrentPage(CurPageID: Integer);
var
  i: Integer;
  CompletionText: string;
  Entry: string;
  UserName: string;
  Password: string;
  ParseUser: string;
  ParsePass: string;
  MstscPath: string;
  MstscResultCode: Integer;
  NowTick: Cardinal;
  RemovedCount: Integer;
  FailNames: string;
  ShowShortcutShot: Boolean;
  FinishShortcutLinkWanted: Boolean;
  FinishSentenceBottom: Integer;
  ImgW: Integer;
  ImgH: Integer;
  ImgLeft: Integer;
  ImgTop: Integer;
  IsDuplicatePageEvent: Boolean;
  DeltaMs: Cardinal;
  ServiceStatus: string;
  TermsrvVer: string;
  ServiceDllPath: string;
  WrapperVersion: string;
  PortNumber: Cardinal;
  ListenerStatus: string;
  PageName: string;
  ServiceMissing: Boolean;
  TermWrapMissing: Boolean;
begin
  LogEntry('CurPageChanged');
  PageName := GetPageNameById(CurPageID);
  LogDebug('CurPageChanged: CurPageID=' + IntToStr(CurPageID) + ' (' + PageName + ') SelectedInstallMode=' + IntToStr(SelectedInstallMode));

  // Administrator advisory page uses its own two buttons, so hide the wizard's
  // navigation buttons while it is displayed and restore them when leaving it.
  if Assigned(Page_AdminWarning) and (CurPageID = Page_AdminWarning.ID) then
  begin
    AdminWarningActive := True;
    WizardForm.PageNameLabel.Visible := False;
    WizardForm.PageDescriptionLabel.Visible := False;
    WizardForm.BackButton.Visible := False;
    WizardForm.NextButton.Visible := False;
    WizardForm.CancelButton.Visible := False;
    WizardForm.ActiveControl := AdminWarningContinueButton;
  end
  else if AdminWarningActive then
  begin
    AdminWarningActive := False;
    WizardForm.BackButton.Visible := True;
    WizardForm.NextButton.Visible := True;
    WizardForm.CancelButton.Visible := True;
  end;
  // Suppress grey flash by hiding page content during the VCL style paint cycle.
  if (CurPageID = Page_InstallOptions.ID) or
     (CurPageID = UserPage.ID) or
     (CurPageID = Page_ShortcutSettings.ID) or
     (CurPageID = EditSystemwideSettingsPage.ID) or
     (CurPageID = QuickFixLowFPSPage.ID) or
     (CurPageID = Page_ShowRDPInfo.ID) or
     (CurPageID = Page_CreateShortcutsForExistingUsers.ID) or
     (CurPageID = EditShortcutPage.ID) or
     (CurPageID = Page_EditShortcutAdvanced.ID) then
  begin
    WizardForm.PageNameLabel.Visible := False;
    WizardForm.PageDescriptionLabel.Visible := False;
    if CurPageID = Page_InstallOptions.ID then
      Page_InstallOptions.Surface.Visible := False;
    try
      StatusOverlay.Caption := 'Please wait...';
      StatusOverlay.Visible := True;
      // Plain Sleep + Update, NOT SleepWithUI: pumping the message queue from
      // inside CurPageChanged dispatches paint/input messages back into the VCL
      // while the wizard is still switching pages, which re-enters the script.
      Sleep(50);
      WizardForm.Update;
      StatusOverlay.Visible := False;
    finally
      // Restore the page unconditionally. Without this, any failure between the
      // hide and the reveal leaves Setup on a completely blank page (buttons only).
      StatusOverlay.Visible := False;
      if CurPageID = Page_InstallOptions.ID then
        Page_InstallOptions.Surface.Visible := True;
      WizardForm.PageNameLabel.Visible := True;
      WizardForm.PageDescriptionLabel.Visible := True;
    end;
  end;

  // Ensure status overlay is visible on the Installing page (may have been hidden
  // by the hide-reveal transition from the previous page).
  if CurPageID = wpInstalling then
  begin
    StatusOverlay.Visible := True;
  end;

  NowTick := GetTickCount;
  IsDuplicatePageEvent := (CurPageID = LastLoggedPageId) and ((NowTick - LastLoggedPageTick) <= PAGE_LOG_DEDUPE_MS);

  if IsDuplicatePageEvent then
  begin
    Inc(LastSuppressedPageLogs);
    DeltaMs := (NowTick - LastLoggedPageTick);
    WriteInstallerLog('PAGE REFRESH (deduped): ' + GetPageNameById(CurPageID) +
      ' | delta=' + IntToStr(DeltaMs) + 'ms | repeat=' + IntToStr(LastSuppressedPageLogs));
  end
  else
  begin
    LastSuppressedPageLogs := 0;
    LogSectionHeader('PAGE SHOWN');
    LogPageContext(CurPageID);
    LastLoggedPageId := CurPageID;
    LastLoggedPageTick := NowTick;
  end;

  if CurPageID = EditShortcutPage.ID then
    WizardForm.NextButton.Caption := SetupMessage(msgButtonNext);

  // Ensure Next button is visible on the install options page (it may be hidden
  // on the Show RDP Info page when navigated back from there).
  if CurPageID = Page_InstallOptions.ID then
  begin
    WizardForm.NextButton.Visible := True;

    if not InstallOptionsAutoUserSourceApplied then
    begin
      InstallOptionsAutoUserSourceApplied := True;
      if HasDesktopShortcutTargetingRdpExe then
      begin
        rbUseExistingUsers.Checked := True;
        rbUseExistingUsers.Caption := 'Use existing users';
        if Assigned(rbUseExistingUsersHint) then
          rbUseExistingUsersHint.Visible := True;
        WriteInstallerLog('Install options: detected Desktop .lnk targeting rdp.exe; defaulting to "Use existing users" (first load only).');
      end
      else
      begin
        rbUseExistingUsers.Caption := 'Use existing users';
        if Assigned(rbUseExistingUsersHint) then
          rbUseExistingUsersHint.Visible := False;
        WriteInstallerLog('Install options: no Desktop .lnk targeting rdp.exe found; keeping default user source option.');
      end;

      OnCreateRdpShortcutsClick(nil);
    end;

    // The "use existing users" sub-note may have just been shown or hidden, which
    // changes the shortcut-choice group height, so re-apply the card layout.
    RelayoutInstallOptionsPage();
  end;

  if CurPageID = EditShortcutPage.ID then
  begin
    if not Assigned(DesktopRdpFiles) then
      DesktopRdpFiles := GetDesktopRdpFiles;
    if not EditShortcutControlsBuilt then
      BuildShortcutEditorControls
    else
    begin
      CurrentShortcutPage := 0;
      UpdateShortcutPageDisplay;
    end;
  end;

  // Advanced Editing page: show instructions, screenshot, and launch mstsc editor
  if CurPageID = Page_EditShortcutAdvanced.ID then
  begin
    if not EditShortcutAdvancedControlsBuilt then
      BuildEditShortcutAdvancedControls;

    // Load the screenshot image
    if Assigned(EditShortcutAdvancedImage) then
    begin
      try
        ExtractTemporaryFile(FILE_RDPEDITSAVE_BMP);
        EditShortcutAdvancedImage.Bitmap.LoadFromFile(ExpandConstant(TEMP_RDPEDITSAVE_BMP));
        EditShortcutAdvancedImage.Visible := True;
      except
        EditShortcutAdvancedImage.Visible := False;
      end;
    end;

    // Launch mstsc /edit for the shortcut so the user can make changes while
    // viewing the instructions and screenshot on this page.
    if DoShowMstscEdit and (SelectedShortcutPath <> '') then
    begin
      MstscPath := GetMstscPath;
      MstscResultCode := 0;
      if (MstscPath = '') or (not Exec(MstscPath, '/edit "' + SelectedShortcutPath + '"', '', SW_SHOW, ewNoWait, MstscResultCode)) then
      begin
        MsgBox('Failed to launch Remote Desktop editor. Verify mstsc is available and try again.', mbError, MB_OK);
        WriteInstallerLog('Edit Shortcut Advanced: Exec(mstsc) failed exit=' + IntToStr(MstscResultCode));
      end
      else
        WriteInstallerLog('Edit Shortcut Advanced: mstsc /edit launched for ' + SelectedShortcutPath);
    end;
  end;

  // Create Shortcut Advanced page (install flow): show instructions, screenshot, and launch mstsc editor
  if Assigned(Page_CreateShortcutAdvanced) and (CurPageID = Page_CreateShortcutAdvanced.ID) then
  begin
    if not CreateShortcutAdvancedControlsBuilt then
      BuildCreateShortcutAdvancedControls;

    // Load the screenshot image
    if Assigned(CreateShortcutAdvancedImage) then
    begin
      try
        ExtractTemporaryFile(FILE_RDPEDITSAVE_BMP);
        CreateShortcutAdvancedImage.Bitmap.LoadFromFile(ExpandConstant(TEMP_RDPEDITSAVE_BMP));
        CreateShortcutAdvancedImage.Visible := True;
      except
        CreateShortcutAdvancedImage.Visible := False;
      end;
    end;

    // Launch mstsc /edit for the newly created shortcut
    if DoShowMstscEdit and (AdvancedEditShortcutPath <> '') then
    begin
      MstscPath := GetMstscPath;
      MstscResultCode := 0;
      if (MstscPath = '') or (not Exec(MstscPath, '/edit "' + AdvancedEditShortcutPath + '"', '', SW_SHOW, ewNoWait, MstscResultCode)) then
      begin
        MsgBox('Failed to launch Remote Desktop editor. Verify mstsc is available and try again.', mbError, MB_OK);
        WriteInstallerLog('Create Shortcut Advanced: Exec(mstsc) failed exit=' + IntToStr(MstscResultCode));
      end
      else
        WriteInstallerLog('Create Shortcut Advanced: mstsc /edit launched for ' + AdvancedEditShortcutPath);
    end;
  end;

  // Configure shortcut settings page based on which flow is entering it
  if CurPageID = Page_ShortcutSettings.ID then
  begin
    WizardForm.NextButton.Caption := SetupMessage(msgButtonNext);
    // Prevent cboResolution from receiving initial focus (a stray mouse wheel over
    // the focused combo box silently changed the resolution). The focus itself is
    // applied by CurPageChanged once the navigation buttons are re-enabled - the
    // Next button is disabled during the populate pass, so focusing it here would
    // fail with "Cannot focus a disabled or invisible window".
    FocusNextButtonAfterPopulate := True;

    if SelectedInstallMode = installModeEditShortcuts then
    begin
      if Assigned(lblShortcutSection) then
        lblShortcutSection.Caption := 'Basic Shortcut Settings';

      // Single shortcut: show name editor and Advanced checkbox
      if SelectedShortcutPath <> '' then
      begin
        ShowShortcutNameEdit(True);
        if Assigned(chkShowMoreShortcutOptions) then chkShowMoreShortcutOptions.Visible := True;
        ReadShortcutSettingsFromRdpFile(SelectedShortcutPath);
        if Assigned(edtShortcutName) then
          edtShortcutName.Text := ChangeFileExt(ExtractFileName(SelectedShortcutPath), '');
      end
      else
      begin
        // Multi-edit (2+ shortcuts): hide name editor and Advanced checkbox
        ShowShortcutNameEdit(False);
        if Assigned(chkShowMoreShortcutOptions) then chkShowMoreShortcutOptions.Visible := False;
        if Assigned(lblMultiShortcutEditingNote) then
          lblMultiShortcutEditingNote.Caption := 'These settings will be applied to each selected shortcut';
        // Pre-populate from the first selected shortcut
        if Assigned(SelectedShortcutPaths) and (SelectedShortcutPaths.Count > 0) then
          ReadShortcutSettingsFromRdpFile(SelectedShortcutPaths[0]);
      end;
    end
    else if (SelectedInstallMode = installModeInstall) and (CreateUserMode = createUserModeNew) then
    begin
      if Assigned(lblShortcutSection) then
        lblShortcutSection.Caption := 'Basic Shortcut Settings';
      // CreateUsers path: show Advanced checkbox when single user, show multi-note instead when 2+
      if Assigned(chkShowMoreShortcutOptions) then
        chkShowMoreShortcutOptions.Visible := (UsersList.Count <= 1);
      ShowShortcutNameEdit(UsersList.Count <= 1);
      if (UsersList.Count > 1) and Assigned(lblMultiShortcutEditingNote) then
        lblMultiShortcutEditingNote.Caption := 'These settings will be applied to each shortcut';
      // Set default shortcut name from the first user in the list
      if Assigned(edtShortcutName) and (UsersList.Count > 0) then
      begin
        ParseUser := '';
        ParsePass := '';
        ParseUserEntry(UsersList[0], ParseUser, ParsePass);
        if ParseUser <> '' then
          edtShortcutName.Text := ParseUser;
      end;
    end
    else
    begin
      if Assigned(lblShortcutSection) then
        lblShortcutSection.Caption := 'Basic Shortcut Settings';
      // ExistingUsers path: show Advanced checkbox when single shortcut, show multi-note instead when 2+
      if Assigned(chkShowMoreShortcutOptions) then
        chkShowMoreShortcutOptions.Visible := (ShortcutsList.Count <= 1);
      ShowShortcutNameEdit(ShortcutsList.Count <= 1);
      if (ShortcutsList.Count > 1) and Assigned(lblMultiShortcutEditingNote) then
        lblMultiShortcutEditingNote.Caption := 'These settings will be applied to each shortcut';
      // Set default shortcut name from the first shortcut entry
      if Assigned(edtShortcutName) and (ShortcutsList.Count > 0) then
      begin
        ParseUser := '';
        ParsePass := '';
        ParseUserEntry(ShortcutsList[0], ParseUser, ParsePass);
        if ParseUser <> '' then
          edtShortcutName.Text := ParseUser;
      end;
    end;
  end;

  // Lazy-load the existing-user list the first time the Create Shortcuts page is
  // shown. This used to run inside the Setup Options [Next] handler (where it froze
  // the button for ~1s), and the condition below was accidentally keyed on the
  // wrong page (EditSystemwideSettingsPage), so the list was only ever populated by
  // that click handler. Now the page appears immediately and fills in behind itself.
  if (CurPageID = Page_CreateShortcutsForExistingUsers.ID) and (LocalUsersList.Count = 0) then
  begin
    StatusOverlay.Caption := 'Looking for local user accounts...';
    // The scan blocks this thread, so the wait text has to be on screen before
    // the call starts - otherwise the page looks empty and frozen for its whole
    // duration (the user list controls do not exist yet).
    ShowPageWaitLabel(Page_CreateShortcutsForExistingUsers,
      'Looking for local user accounts,' + #13#10 + 'please wait...');
    try
      LocalUsersList.Clear;
      LocalUserDisplayList.Clear;
      GetLocalUsers(LocalUsersList, LocalUserDisplayList);
      SetLength(UserCheckBoxes, LocalUsersList.Count);
      SetLength(UserPasswordEdits, LocalUsersList.Count);
      SetLength(UserPasswordStatus, LocalUsersList.Count);
      // Build per-user controls on Create Shortcuts page
      BuildCreateShortcutsControls;
    finally
      HidePageWaitLabel;
    end;
    StatusOverlay.Caption := 'Select the users you want RDP shortcuts for.';
  end;

  // Quick Fixes page: no dynamic data to load
  if Assigned(QuickFixesPage) and (CurPageID = QuickFixesPage.ID) then
  begin
    LogDebug('CurPageChanged: Quick Fixes page shown');
  end;

  // Low FPS and Lag Troubleshooting page: read current policy values and colour them
  if Assigned(QuickFixLowFPSPage) and (CurPageID = QuickFixLowFPSPage.ID) then
  begin
    LogDebug('CurPageChanged: Low FPS and Lag Troubleshooting page shown');
    WizardForm.NextButton.Visible := True;
    RefreshLowFPSPage;
  end;

  // Populate Show RDP Info page when shown
  if Assigned(Page_ShowRDPInfo) and (CurPageID = Page_ShowRDPInfo.ID) then
  begin
    // Show RDP Info is a display-only status page — hide the Next button so the
    // user views the info and closes the installer via Cancel when done.
    WizardForm.NextButton.Visible := False;

    // Reset displayed values to indicate loading when page is shown again (e.g. after Back/Next)
    // Also resets the font colour so a red "Unknown"/"Missing" from a previous visit does not linger.
    if Assigned(lblWinVer) then
    begin
      lblWinVer.Caption := '--';
      SetShowRDPInfoValueColor(lblWinVer, '--');
    end;
    if Assigned(lblRDPService) then
    begin
      lblRDPService.Caption := '--';
      SetShowRDPInfoValueColor(lblRDPService, '--');
    end;
    if Assigned(lblWinRDPVer) then
    begin
      lblWinRDPVer.Caption := '--';
      SetShowRDPInfoValueColor(lblWinRDPVer, '--');
    end;
    if Assigned(lblWrapperVer) then
    begin
      lblWrapperVer.Caption := '--';
      SetShowRDPInfoValueColor(lblWrapperVer, '--');
    end;
    if Assigned(lblListener) then
    begin
      lblListener.Caption := '--';
      SetShowRDPInfoValueColor(lblListener, '--');
    end;

    // System Status — refresh live values each time the page is shown.
    // Windows Version: 'Windows 11 Pro 24H2 (10.0.26100.2314) [en-CA]'.
    // GetWindowsVersionText composes it once per session (helper --osinfo with a
    // registry fallback) and caches the result, so the value is the same on every
    // visit to this page and no helper is respawned on Back/Next.
    lblWinVer.Caption := GetWindowsVersionText;
    SetShowRDPInfoValueColor(lblWinVer, lblWinVer.Caption);
    // labelW is the label's natural (AutoSize) width, i.e. the rendered text
    // width, so a caption that no longer fits the value column is visible here
    // rather than showing up as clipped text in a screenshot.
    LogDebug('ShowRDPInfo: Windows Version="' + lblWinVer.Caption +
      '" labelW=' + IntToStr(lblWinVer.Width) +
      ' surfaceW=' + IntToStr(Page_ShowRDPInfo.Surface.Width));

    ServiceStatus := GetTermServiceStatus;
    ServiceMissing := (ServiceStatus = '');
    if ServiceMissing then lblRDPService.Caption := 'Not installed'
    else lblRDPService.Caption := ServiceStatus;
    SetShowRDPInfoValueColor(lblRDPService, lblRDPService.Caption);

    // termsrv.dll exists only in the native System32 directory (SysWOW64 has no
    // counterpart). In 64-bit install mode '{sys}' already resolves to the real
    // System32; '{win}\System32' is the explicit fallback. Read in-process, so
    // every visit to the page costs microseconds.
    TermsrvVer := '';
    if not GetVersionNumbersString(ExpandConstant('{sys}\termsrv.dll'), TermsrvVer) then
    begin
      TermsrvVer := '';
      GetVersionNumbersString(ExpandConstant('{win}\System32\termsrv.dll'), TermsrvVer);
    end;
    if TermsrvVer = '' then lblWinRDPVer.Caption := 'Unknown'
    else lblWinRDPVer.Caption := TermsrvVer;
    SetShowRDPInfoValueColor(lblWinRDPVer, lblWinRDPVer.Caption);

    // Read the actual ServiceDll path from registry to determine what DLL is configured.
    // TermWrap counts as installed only when the configured ServiceDll is a TermWrap.dll
    // that exists on disk. A vanilla termsrv.dll ServiceDll, a legacy RDP Wrapper
    // install, a custom DLL, or a missing TermWrap.dll all leave TermWrapMissing set,
    // because the user still has to install TermWrap from the main setup page.
    TermWrapMissing := True;
    if RegQueryStringValue(HKLM, REG_TERMSERVICE_PARAMS, 'ServiceDll', ServiceDllPath) then
    begin
      // Check if registry path points to TermWrap.dll
      if (Pos('termwrap.dll', Lowercase(ServiceDllPath)) > 0) then
      begin
        // Try registry path first; if it fails (e.g. env vars not expanded), fall back to known install path
        if not FileExists(ServiceDllPath) then
          ServiceDllPath := ExpandConstant('{commonpf64}\RDPWrapKit\TermWrap.dll');
        if FileExists(ServiceDllPath) then
        begin
          TermWrapMissing := False;
          WrapperVersion := FileVersionWithSize(ServiceDllPath);
          if WrapperVersion = '' then lblWrapperVer.Caption := 'TermWrap (unknown version)'
          else lblWrapperVer.Caption := 'TermWrap ' + WrapperVersion;
        end
        else
          lblWrapperVer.Caption := 'TermWrap (file not found)';
      end
      // Check if registry path points to rdpwrap.dll (legacy)
      else if (Pos('rdpwrap.dll', Lowercase(ServiceDllPath)) > 0) then
      begin
        // Try registry path first; if it fails, fall back to known legacy install path
        if not FileExists(ServiceDllPath) then
          ServiceDllPath := ExpandConstant('{commonpf64}\RDP Wrapper\rdpwrap.dll');
        if FileExists(ServiceDllPath) then
        begin
          WrapperVersion := FileVersionWithSize(ServiceDllPath);
          if WrapperVersion = '' then lblWrapperVer.Caption := 'RDPWrap (unknown version)'
          else lblWrapperVer.Caption := 'RDPWrap ' + WrapperVersion;
        end
        else
          lblWrapperVer.Caption := 'RDPWrap (file not found)';
      end
      // Check if registry path points to termsrv.dll (Windows default)
      else if (Pos('termsrv.dll', Lowercase(ServiceDllPath)) > 0) then
      begin
        lblWrapperVer.Caption := 'None (Windows default)';
      end
      // Unknown/custom DLL - show its filename, version, and size
      else
      begin
        if FileExists(ServiceDllPath) then
        begin
          WrapperVersion := FileVersionWithSize(ServiceDllPath);
          if WrapperVersion = '' then lblWrapperVer.Caption := ExtractFileName(ServiceDllPath) + ' (unknown version)'
          else lblWrapperVer.Caption := ExtractFileName(ServiceDllPath) + ' ' + WrapperVersion;
        end
        else
          lblWrapperVer.Caption := ExtractFileName(ServiceDllPath) + ' (file not found)';
      end;
    end
    else
      lblWrapperVer.Caption := 'None (Windows default)';
    // Highlight "(unknown version)" / "(file not found)" wrapper states in red.
    SetShowRDPInfoValueColor(lblWrapperVer, lblWrapperVer.Caption);

    // Check if RDP is currently listening on the configured port
    if RegQueryDWordValue(HKLM, REG_RDP_TCP, 'PortNumber', PortNumber) then
      // PortNumber already set from registry
    else
      PortNumber := RDP_LISTEN_PORT;

    // Answered from netstat under the process watchdog (GetRdpListenerStatus).
    ListenerStatus := GetRdpListenerStatus(PortNumber);
    lblListener.Caption := ListenerStatus;
    SetShowRDPInfoValueColor(lblListener, lblListener.Caption);

    // Show the recovery hints in the empty area under the status rows. Each hint is
    // driven by its own failure state; when both are needed the TermWrap hint is
    // stacked directly beneath the TermService hint so neither message overlaps.
    if Assigned(lblServiceMissingHint) then
    begin
      lblServiceMissingHint.Visible := ServiceMissing;
      lblServiceMissingHint.Top := lblListener.Top + ScaleY(28);
    end;
    if Assigned(lblTermWrapMissingHint) then
    begin
      lblTermWrapMissingHint.Visible := TermWrapMissing;
      if Assigned(lblServiceMissingHint) and lblServiceMissingHint.Visible then
        lblTermWrapMissingHint.Top := lblServiceMissingHint.Top + lblServiceMissingHint.Height + ScaleY(2)
      else
        lblTermWrapMissingHint.Top := lblListener.Top + ScaleY(28);
    end;
    LogDebug('CurPageChanged: Show RDP Info hints - TermService missing=' +
      BoolToStr(ServiceMissing) + ', TermWrap missing=' + BoolToStr(TermWrapMissing));

  end;

  // Populate and capture original values when the Edit System-wide Settings page is shown
  if CurPageID = EditSystemwideSettingsPage.ID then
  begin
    // Load live registry values into controls
    LoadDWordCheckbox(HKLM, REG_TERMINAL_SERVER, 'fDenyTSConnections', 0, chkEnableRDP, False);
    LoadDWordCheckbox(HKLM, REG_SHOW_USERS, 'DontDisplayLastUserName', 0, chkShowUsers, True);
    LoadDWordCheckbox(HKLM, REG_TERMINAL_SERVER, 'fSingleSessionPerUser', 1, chkPreventDuplicate, False);
    // Disable RDP UDP transport: fClientDisableUDP under Policies\...\Terminal Services\Client (1 = on, 0 = off)
    LoadDWordCheckbox(HKLM, REG_TS_POLICIES + '\Client', 'fClientDisableUDP', 1, chkDisableUdpTransport, False);
    if RegQueryDWordValue(HKLM, REG_RDP_TCP, 'PortNumber', PortNumber) then
      edtRdpPort.Text := IntToStr(PortNumber)
    else
      edtRdpPort.Text := IntToStr(RDP_LISTEN_PORT);

    // RemoteFX settings
    LoadDWordCombo(HKLM, REG_TS_POLICIES, 'ImageQuality', cmbGPImageQuality);
    LoadDWordCombo(HKLM, REG_TS_POLICIES, 'MaxCompressionLevel', cmbGPCompression);

    // Capture originals for change detection
    if Assigned(chkEnableRDP) then OrigEnableRDP := chkEnableRDP.Checked else OrigEnableRDP := False;
    if Assigned(chkShowUsers) then OrigShowUsers := chkShowUsers.Checked else OrigShowUsers := True;
    if Assigned(chkPreventDuplicate) then OrigPreventDuplicate := chkPreventDuplicate.Checked else OrigPreventDuplicate := False;
    if Assigned(chkDisableUdpTransport) then OrigDisableUdpTransport := chkDisableUdpTransport.Checked else OrigDisableUdpTransport := False;
    OrigRdpPort := StrToIntDef(Trim(edtRdpPort.Text), RDP_LISTEN_PORT);
    WriteInstallerLog('CurPageChanged: Captured original system settings: EnableRDP=' + BoolToStr(OrigEnableRDP) + ', ShowUsers=' + BoolToStr(OrigShowUsers) + ', SingleSession=' + BoolToStr(OrigPreventDuplicate) + ', Port=' + IntToStr(OrigRdpPort));
  end;

  // Load and display user accounts when Remove Users page is shown
  if CurPageID = Page_RemoveUsers.ID then
  begin
    if not RemoveUsersControlsBuilt then
    begin
      // Same reasoning as the Create Shortcuts page: the page body is empty until
      // the account scan returns, so say that a scan is running.
      StatusOverlay.Caption := 'Looking for local user accounts...';
      ShowPageWaitLabel(Page_RemoveUsers,
        'Loading user accounts,' + #13#10 + 'please wait...');
      try
        BuildRemoveUsersControls;
        RemoveUsersControlsBuilt := True;
      finally
        HidePageWaitLabel;
      end;
      StatusOverlay.Caption := 'Select the accounts you want to remove.';
    end;
  end;
  if CurPageID = RemoveUsersConfirmPage.ID then
  begin
    WizardForm.NextButton.Enabled := True;
    WizardForm.BackButton.Enabled := True;
  end;

  // Ensure pagination resets when Create Shortcuts page is shown (avoid stale page index after Back/Next)
  if CurPageID = Page_CreateShortcutsForExistingUsers.ID then
  begin
    if LocalUsersList.Count > 0 then
    begin
      CurrentUserPage := 0;
      UpdateUsersPageDisplay;
    end;
  end;
  
  // Display completion info on the final page
  if CurPageID = wpFinished then
  begin
    // Reset optional finish-page image controls by default.
    if Assigned(FinishedExampleImage) then FinishedExampleImage.Visible := False;
    if Assigned(FinishedShortcutImage) then FinishedShortcutImage.Visible := False;
    // The "shortcut" link sentence is rebuilt below and only shown when this run
    // created at least one shortcut.
    if Assigned(FinishedShortcutLead) then FinishedShortcutLead.Visible := False;
    if Assigned(FinishedShortcutLink) then FinishedShortcutLink.Visible := False;
    if Assigned(FinishedShortcutTail) then FinishedShortcutTail.Visible := False;
    FinishShortcutLinkWanted := False;
    // Restore the full text width in case a previous visit narrowed it to make
    // room for the desktop-shortcut screenshot.
    if Assigned(FinishedText) then FinishedText.Width := WizardForm.FinishedLabel.Width;

    // Safety net: if the deferred shortcut writes never ran (Installing step
    // skipped or aborted) they must still happen before the Finish page claims the
    // settings were saved.
    if EditShortcutApplyPending then
    begin
      WriteInstallerLog('CurPageChanged: deferred shortcut settings still pending on Finish page - applying now');
      StatusOverlay.Caption := 'Applying shortcut settings...';
      ApplyEditShortcutSettings;
      EditShortcutApplyPending := False;
    end;

    WriteInstallerLog('CurPageChanged: Finish page shown');
    if SelectedInstallMode = installModeUninstall then
    begin
      // Uninstall completion message
      WizardForm.FinishedHeadingLabel.Caption := 'Uninstallation Complete';
      CompletionText := 'TermWrap has been successfully removed.';
      WriteInstallerLog('CurPageChanged: Showing uninstall completion message');
    end
    else if SelectedInstallMode = installModeShowRDPInfo then
    begin
      WizardForm.FinishedHeadingLabel.Caption := 'RDP Settings Applied';
      CompletionText :=
        'RDP settings have been applied.' + #13#10#13#10 +
        'Some settings take effect immediately; others require a restart of the Remote Desktop service or a new RDP session.';
      WriteInstallerLog('CurPageChanged: Showing Show RDP Info completion message');
    end
    else if SelectedInstallMode = installModeQuickFixes then
    begin
      if Assigned(rbQFLowFPS) and rbQFLowFPS.Checked then
      begin
        WizardForm.FinishedHeadingLabel.Caption := 'Low FPS and Lag Settings Applied';
        CompletionText :=
          'The following RDP settings were set to their recommended values:' + #13#10#13#10 +
          '- RDP Transport (TCP only) - UDP transport disabled (fClientDisableUDP=1)' + #13#10 +
          '- Network Auto-Detect - SelectNetworkDetect Not set' + #13#10 +
          '- RemoteFX Image Quality - set to 2 (High)' + #13#10 +
          '- RemoteFX Compression - set to 2 (Balanced)' + #13#10#13#10 +
          'Reconnect your Remote Desktop session for the changes to take effect.';
        WriteInstallerLog('CurPageChanged: Showing Low FPS and Lag completion message');
      end
      else
      begin
        WizardForm.FinishedHeadingLabel.Caption := 'Quick Fix Applied';
        CompletionText := 'The selected quick fix has been applied successfully.';
        WriteInstallerLog('CurPageChanged: Showing Quick Fixes completion message');
      end;
    end
    else if SelectedInstallMode = installModeRemoveUsers then
    begin
      // Summarise the outcome, including any accounts that could not be removed
      RemovedCount := RemoveUsersSelectedForDeletion.Count - RemoveUsersFailedDeletes.Count;

      if RemoveUsersFailedDeletes.Count > 0 then
      begin
        WizardForm.FinishedHeadingLabel.Caption := 'Some User Accounts Were Not Removed';
        CompletionText := 'Removed ' + IntToStr(RemovedCount) + ' of ' + IntToStr(RemoveUsersSelectedForDeletion.Count) + ' user account(s).' + #13#10 + #13#10 +
                          'Could not remove the following ' + IntToStr(RemoveUsersFailedDeletes.Count) + ' account(s):' + #13#10;
        for i := 0 to RemoveUsersFailedDeletes.Count - 1 do
        begin
          ParseUserEntry(RemoveUsersFailedDeletes[i], UserName, Password);
          CompletionText := CompletionText + '- ' + UserName + #13#10;
        end;
      end
      else if RemoveUsersSelectedForDeletion.Count > 0 then
      begin
        WizardForm.FinishedHeadingLabel.Caption := 'User Accounts Removed';
        CompletionText := 'The following ' + IntToStr(RemoveUsersSelectedForDeletion.Count) + ' user account(s) were removed:' + #13#10;
        for i := 0 to RemoveUsersSelectedForDeletion.Count - 1 do
        begin
          ParseUserEntry(RemoveUsersSelectedForDeletion[i], UserName, Password);
          CompletionText := CompletionText + '- ' + UserName + #13#10;
        end;
      end
      else
      begin
        WizardForm.FinishedHeadingLabel.Caption := 'No User Accounts Removed';
        CompletionText := 'No user accounts were removed.';
      end;

      // Surface a popup when one or more deletions failed (shown only once)
      if (RemoveUsersFailedDeletes.Count > 0) and (not RemoveUsersFailureShown) then
      begin
        RemoveUsersFailureShown := True;
        FailNames := '';
        for i := 0 to RemoveUsersFailedDeletes.Count - 1 do
        begin
          ParseUserEntry(RemoveUsersFailedDeletes[i], UserName, Password);
          FailNames := FailNames + '- ' + UserName + #13#10;
        end;
        MsgBox('Some user accounts could not be removed.' + #13#10 + #13#10 +
               'The following account(s) are still present on this computer and may require a restart:' + #13#10 +
               FailNames, mbError, MB_OK);
      end;

      WriteInstallerLog('CurPageChanged: Showing Remove Users completion message');
    end
    else if SelectedInstallMode = installModeEditShortcuts then
    begin
      if DoShowMstscEdit then
      begin
        WizardForm.FinishedHeadingLabel.Caption := 'Advanced Shortcut Editing Complete';
        CompletionText :=
          'Your shortcut has been updated and re-signed.' + #13#10#13#10 +
          'You can now test the connection by double-clicking the shortcut on your Desktop.';
        WriteInstallerLog('CurPageChanged: Showing advanced shortcut editor completion message');
      end
      else
      begin
        // List which shortcuts were updated (single or multi)
        CompletionText := 'Updated shortcut settings for:' + #13#10;
        if (SelectedShortcutPath <> '') then
          CompletionText := CompletionText + '- ' + ExtractFileName(SelectedShortcutPath) + #13#10
        else if Assigned(SelectedShortcutPaths) then
        begin
          for i := 0 to SelectedShortcutPaths.Count - 1 do
            CompletionText := CompletionText + '- ' + ExtractFileName(SelectedShortcutPaths[i]) + #13#10;
        end;
        CompletionText := CompletionText + #13#10 + 'You can now test the connection by double-clicking the shortcut on your Desktop.';

        if Assigned(SelectedShortcutPaths) and (SelectedShortcutPaths.Count > 1) then
        begin
          WizardForm.FinishedHeadingLabel.Caption := 'Shortcut Settings Updated';
          WriteInstallerLog('CurPageChanged: Showing multi-shortcut settings saved message (' + IntToStr(SelectedShortcutPaths.Count) + ' shortcuts)');
        end
        else
        begin
          WizardForm.FinishedHeadingLabel.Caption := 'Shortcut Settings Updated';
          WriteInstallerLog('CurPageChanged: Showing single-shortcut settings saved message');
        end;
      end;
      if Assigned(FinishedExampleImage) then FinishedExampleImage.Visible := False;
    end
    else
    begin
      // When advanced editing was used during new-shortcut creation, show a dedicated message
      if DoShowMstscEdit then
      begin
        WizardForm.FinishedHeadingLabel.Caption := 'Advanced Shortcut Editing Complete';
        CompletionText :=
          'Your shortcut has been updated and re-signed.' + #13#10#13#10 +
          'You can now test the connection by double-clicking the shortcut on your Desktop.';
        WriteInstallerLog('CurPageChanged: Showing advanced shortcut editor completion message (install flow)');
      end
      else
      begin
        // Installation completion message
        WizardForm.FinishedHeadingLabel.Caption := 'Installation Complete';
        CompletionText := '';

        // Indicate whether TermWrap was installed
        if DoInstallTermWrap then
          CompletionText := CompletionText + 'TermWrap has been installed.' + #13#10#13#10;

        // List newly created users (and their shortcuts)
        if CreatedUsersList.Count > 0 then
        begin
          CompletionText := CompletionText + 'Created ' + IntToStr(CreatedUsersList.Count) + ' user account(s) and desktop shortcuts:' + #13#10;
          for i := 0 to CreatedUsersList.Count - 1 do
          begin
            CompletionText := CompletionText + '- ' + CreatedUsersList[i] + #13#10;
          end;
          CompletionText := CompletionText + #13#10;
          WriteInstallerLog('CurPageChanged: Created ' + IntToStr(CreatedUsersList.Count) + ' users');
        end;

        // Report anything that did NOT complete, including the reason, so the wizard
        // can never present a half-finished account as a success again.
        if UserCreateFailures.Count > 0 then
        begin
          WizardForm.FinishedHeadingLabel.Caption := 'Installation Completed With Problems';
          CompletionText := CompletionText +
            'The following user account(s) could NOT be set up correctly:' + #13#10;
          for i := 0 to UserCreateFailures.Count - 1 do
          begin
            ParseUserEntry(UserCreateFailures[i], UserName, Password);
            CompletionText := CompletionText + '- ' + UserName + ': ' + Password + #13#10;
          end;
          CompletionText := CompletionText + #13#10 +
            'These accounts were not added to ' + GroupAdministratorsName + ' and no RDP shortcut was created for them.' + #13#10 +
            'Any account that could not be cleaned up was disabled, so it cannot be used to sign in.' + #13#10#13#10 +
            'Click "Show Install Log" for the full details, then re-run the installer and choose ' +
            '"Create Users Only" once the problem above has been resolved.' + #13#10#13#10;
          WriteInstallerLog('CurPageChanged: Reported ' + IntToStr(UserCreateFailures.Count) + ' failed user account(s) on the finish page');
        end;

        // List shortcuts created for existing users (if any)
        if ShortcutsList.Count > 0 then
        begin
          CompletionText := CompletionText + 'Created ' + IntToStr(ShortcutsList.Count) + ' shortcut(s) for existing user(s):' + #13#10;
          for i := 0 to ShortcutsList.Count - 1 do
          begin
            Entry := ShortcutsList[i];
            ParseUserEntry(Entry, UserName, Password);
            CompletionText := CompletionText + '- ' + UserName + #13#10;
          end;
          CompletionText := CompletionText + #13#10;
          WriteInstallerLog('CurPageChanged: Created ' + IntToStr(ShortcutsList.Count) + ' shortcuts for existing users');
        end;

        // Fallback message when nothing relevant was done
        if (not DoInstallTermWrap) and (CreatedUsersList.Count = 0) and (ShortcutsList.Count = 0) then
        begin
          if SelectedInstallMode = installModeEditSystemwideSettings then
          begin
            CompletionText := 'System-wide RDP settings were updated successfully.';
            WriteInstallerLog('CurPageChanged: System-wide settings updated');
          end
          else
          begin
            CompletionText := 'No user accounts were created during this run.' + #13#10#13#10 +
                              'You can add users later by rerunning this installer and choosing "Create Users Only".';
            WriteInstallerLog('CurPageChanged: No users or shortcuts created');
          end;
        end
        else
        begin
          // Encourage using shortcuts if any were created. The closing sentence
          // is not appended here: it carries the clickable "shortcut" link, so it
          // is built from dedicated labels further down the Finish-page code.
          if (CreatedUsersList.Count + ShortcutsList.Count) > 0 then
            FinishShortcutLinkWanted := True;
        end;
      end;
    end;

    // If Smart App Control is enabled, add guidance and show a popup
    if SmartAppControlIsOn then
    begin
      CompletionText := CompletionText + #13#10#13#10 +
        'IMPORTANT: Smart App Control is enabled on this system which intereferes with normal operation.' + #13#10 +
        'It is highly recommended to set it to Off via: Windows Security app > App & browser control > Smart App Control.';
      MsgBox('Smart App Control is enabled. It is highly recommended to set it to Off under:' + #13#10 +
             'Windows Security app > App & browser control > Smart App Control', mbInformation, MB_OK);
    end;

    // Surface a popup when user creation had problems (shown only once), so a
    // failed account can never be mistaken for a successful installation.
    if (UserCreateFailures.Count > 0) and (not UserCreateFailureShown) then
    begin
      UserCreateFailureShown := True;
      FailNames := '';
      for i := 0 to UserCreateFailures.Count - 1 do
      begin
        ParseUserEntry(UserCreateFailures[i], UserName, Password);
        FailNames := FailNames + '- ' + UserName + ': ' + Password + #13#10;
      end;
      ShowUserCreateFailureDialog(FailNames);
    end;

    WizardForm.FinishedLabel.Caption := CompletionText;
    WizardForm.Update;

    // Shrink the heading label to fit its actual text (removes extra whitespace)
    WizardForm.FinishedHeadingLabel.AutoSize := True;
    // Reposition the status label right below the compact heading
    FinishedText.Top := WizardForm.FinishedHeadingLabel.Top + WizardForm.FinishedHeadingLabel.Height + ScaleY(8);

    WriteInstallerLog('CurPageChanged: Updating FinishedText control');
    // Populate the label if available
    if Assigned(FinishedText) then
    begin
      WriteInstallerLog('CurPageChanged: FinishedText control is assigned');
      // Ensure text color contrasts with page surface
      if IsDarkColor(WizardForm.Color) then
        FinishedText.Font.Color := clWhite
      else
        FinishedText.Font.Color := clBlack;
      FinishedText.Caption := CompletionText;
      // Auto-size height based on content
      FinishedText.AutoSize := True;
      FinishedText.Update;
      WriteInstallerLog('CurPageChanged: FinishedText populated with completion message');
    end
    else
    begin
      WriteInstallerLog('CurPageChanged: ERROR - FinishedText control is NOT assigned!');
    end;

    // Closing sentence: "You can now open RDP connections using the [shortcut]
    // on your Desktop." The middle label is the link, which reveals the first
    // shortcut created by this run in Explorer with the file selected - exactly
    // what the footer's "Show Install Log" link does for the install log. The
    // lead-in wraps on its own line and the link plus its tail sit on the next
    // line so the layout never depends on measuring wrapped text.
    FinishSentenceBottom := FinishedText.Top + FinishedText.Height;
    if FinishShortcutLinkWanted and Assigned(FinishedShortcutLead) and
       Assigned(FinishedShortcutLink) and Assigned(FinishedShortcutTail) then
    begin
      if IsDarkColor(WizardForm.Color) then
      begin
        FinishedShortcutLead.Font.Color := clWhite;
        FinishedShortcutTail.Font.Color := clWhite;
        FinishedShortcutLink.Font.Color := RGBToColor(135, 206, 250);
      end
      else
      begin
        FinishedShortcutLead.Font.Color := clBlack;
        FinishedShortcutTail.Font.Color := clBlack;
        FinishedShortcutLink.Font.Color := clBlue;
      end;

      FinishedShortcutLead.Left := FinishedText.Left;
      FinishedShortcutLead.Width := WizardForm.FinishedLabel.Width;
      FinishedShortcutLead.Top := FinishSentenceBottom + ScaleY(4);
      FinishedShortcutLead.Caption := 'You can now open RDP connections using the';
      FinishedShortcutLead.AutoSize := True;
      FinishedShortcutLead.Update;

      FinishedShortcutLink.Caption := 'shortcut';
      FinishedShortcutLink.Left := FinishedShortcutLead.Left;
      FinishedShortcutLink.Top := FinishedShortcutLead.Top + FinishedShortcutLead.Height;
      FinishedShortcutLink.Update;

      FinishedShortcutTail.Caption := ' on your Desktop.';
      FinishedShortcutTail.Left := FinishedShortcutLink.Left + FinishedShortcutLink.Width;
      FinishedShortcutTail.Top := FinishedShortcutLink.Top;
      FinishedShortcutTail.Update;

      FinishedShortcutLead.Visible := True;
      FinishedShortcutLink.Visible := True;
      FinishedShortcutTail.Visible := True;
      FinishSentenceBottom := FinishedShortcutTail.Top + FinishedShortcutTail.Height;
      WriteInstallerLog('CurPageChanged: Finish page shortcut link shown (target: ' +
        ResolveFirstCreatedShortcutPath + ')');
    end;

    // Show a screenshot of the Desktop shortcut whenever this run created one
    // (new users with shortcuts, or shortcuts created for existing users), so
    // the user immediately knows what to look for on the Desktop.
    ShowShortcutShot := (SelectedInstallMode = installModeInstall) and
      (Assigned(CreatedUsersList) and Assigned(ShortcutsList)) and
      ((CreatedUsersList.Count > 0) or (ShortcutsList.Count > 0));
    if ShowShortcutShot and Assigned(FinishedShortcutImage) and Assigned(FinishedText) then
    begin
      try
        ExtractTemporaryFile(FILE_DESKTOPSHORTCUT_PNG);
        FinishedShortcutImage.PngImage.LoadFromFile(ExpandConstant(TEMP_DESKTOPSHORTCUT_PNG));
        // Re-apply the scaled bounds in case loading resized the control to the
        // raw PNG dimensions.
        ImgW := ScaleX(180);
        ImgH := ScaleY(129);
        FinishedShortcutImage.Width := ImgW;
        FinishedShortcutImage.Height := ImgH;
        ImgLeft := FinishedText.Left + WizardForm.FinishedLabel.Width - ImgW;
        // Positioned below the closing sentence (which may carry the link) so the
        // screenshot never covers it.
        ImgTop := FinishSentenceBottom + ScaleY(10);
        if ImgTop + ImgH <= FinishedText.Parent.Height - ScaleY(8) then
        begin
          // Room below the summary: keep the full text width and simply drop the
          // screenshot underneath it, right-aligned.
          FinishedShortcutImage.Left := ImgLeft;
          FinishedShortcutImage.Top := ImgTop;
        end
        else
        begin
          // Tight page: park the screenshot at the top-right and wrap the text to
          // its left so the two controls never overlap.
          FinishedShortcutImage.Left := ImgLeft;
          FinishedShortcutImage.Top := FinishedText.Top;
          FinishedText.Width := WizardForm.FinishedLabel.Width - ImgW - ScaleX(16);
          FinishedText.AutoSize := True;
          FinishedText.Update;
          // Narrow the closing sentence to the same text column so neither the
          // lead-in text nor the link can slide underneath the screenshot.
          if Assigned(FinishedShortcutLead) and FinishedShortcutLead.Visible and
             Assigned(FinishedShortcutLink) and Assigned(FinishedShortcutTail) then
          begin
            FinishedShortcutLead.Width := FinishedText.Width;
            FinishedShortcutLead.Update;
            FinishedShortcutLink.Top := FinishedShortcutLead.Top + FinishedShortcutLead.Height;
            FinishedShortcutTail.Top := FinishedShortcutLink.Top;
            FinishedShortcutTail.Left := FinishedShortcutLink.Left + FinishedShortcutLink.Width;
          end;
        end;
        FinishedShortcutImage.Visible := True;
        WriteInstallerLog('CurPageChanged: Showing desktop shortcut screenshot on the Finish page (' +
          IntToStr(FinishedShortcutImage.Left) + ',' + IntToStr(FinishedShortcutImage.Top) + ')');
      except
        FinishedShortcutImage.Visible := False;
        WriteInstallerLog('CurPageChanged: WARNING - could not load desktop shortcut screenshot');
      end;
    end;

    if Assigned(ViewLogLink) then
    begin
      WriteInstallerLog('CurPageChanged: ViewLogLink is assigned');
    end
    else
    begin
      WriteInstallerLog('CurPageChanged: ERROR - ViewLogLink is NOT assigned!');
    end;
  end;
end;

// Inno entry point. The PowerShell/cmd watchdogs pump the Windows message queue
// (WaitWithUI -> PumpMessages), so a queued Back/Next click is dispatched while a
// page is still being populated. Two things must therefore be true here:
//   1. a re-entrant call must not start a second populate pass, and
//   2. navigation must be frozen for the duration of the pass, otherwise the click
//      changes pages underneath it and the new page is never populated.
// Ignoring the click instead of freezing the buttons was not enough: the wizard
// still switched pages, leaving that page half-populated.
procedure CurPageChanged(CurPageID: Integer);
var
  PrevBackEnabled, PrevNextEnabled: Boolean;
begin
  if PagePopulateActive then
  begin
    LogDebug('CurPageChanged: re-entrant call for ' + GetPageNameById(CurPageID) +
      ' ignored while the previous page is still being populated');
    exit;
  end;

  PagePopulateActive := True;
  PrevBackEnabled := WizardForm.BackButton.Enabled;
  PrevNextEnabled := WizardForm.NextButton.Enabled;
  WizardForm.BackButton.Enabled := False;
  WizardForm.NextButton.Enabled := False;
  try
    PopulateCurrentPage(CurPageID);
  finally
    // Only undo the change made above: when the page logic deliberately enables or
    // disables a navigation button (e.g. the Remove Users confirmation page), that
    // decision wins.
    if not WizardForm.BackButton.Enabled then
      WizardForm.BackButton.Enabled := PrevBackEnabled;
    if not WizardForm.NextButton.Enabled then
      WizardForm.NextButton.Enabled := PrevNextEnabled;
    PagePopulateActive := False;
  end;

  // Apply any focus request that was made while the navigation buttons were
  // frozen for the populate pass. Doing it here guarantees the target button is
  // enabled and visible again, and that no page is half-populated while it takes
  // focus.
  if FocusNextButtonAfterPopulate then
  begin
    FocusNextButtonAfterPopulate := False;
    if Assigned(WizardForm) and Assigned(WizardForm.NextButton) and
       WizardForm.NextButton.Visible and WizardForm.NextButton.Enabled then
    begin
      try
        WizardForm.ActiveControl := WizardForm.NextButton;
      except
        LogDebug('CurPageChanged: could not focus the Next button after populating ' +
          GetPageNameById(CurPageID));
      end;
    end;
  end;
end;

procedure CheckAndInstallMSTSC;
var
  ResultCode: Integer;
  MSTSCExists: Boolean;
  MstscPath: string;
  InstallerPath: string;
  OpTick: Cardinal;
  DownloadTick: Cardinal;
begin
  LogEntry('CheckAndInstallMSTSC');
  OpTick := GetTickCount;
  LogSectionHeader('MSTSC CHECK/INSTALL');
  // Check if mstsc.exe exists
  SetStepInProgress(StepCheckMSTSC, TXT_CheckMSTSC);
  if SimulateNoMstsc then
  begin
    if not SimLogNoMstscShown then
    begin
      LogSimulationScenario('System doesnt have mstsc');
      SimLogNoMstscShown := True;
    end;
    MstscPath := '';
    MSTSCExists := False;
  end
  else
  begin
    MstscPath := GetMstscPath;
    MSTSCExists := (MstscPath <> '');
  end;
  if MSTSCExists then
  begin
    LogDebug('mstsc.exe found at: ' + MstscPath);
    LogKeyValue('mstsc path', MstscPath);
    SetStepDone(StepCheckMSTSC, TXT_CheckMSTSC);
    SetStepDone(StepInstallMSTSC, TXT_InstallMSTSC); // skipped
  end
  else
  begin
    LogInfo('mstsc.exe missing. Initiating download/install.');
    LogKeyValue('Download URL', URL_RDP_INSTALLER);
    SetStepDone(StepCheckMSTSC, TXT_CheckMSTSC);
    SetStepInProgress(StepInstallMSTSC, TXT_InstallMSTSC);
    InstallerPath := TempFile('mstsc_installer.exe');
    LogDebug('Installer temp path: ' + InstallerPath);
    DownloadTick := GetTickCount;
    // In-process download; the publisher check below is unchanged and remains
    // mandatory before the installer is executed.
    if DownloadFileNative(URL_RDP_INSTALLER, InstallerPath, 'mstsc-client-install') then
      ResultCode := 0
    else
      ResultCode := 1;
    LogDebug('Download exit code=' + IntToStr(ResultCode) + ' [DURATION:' + IntToStr(GetTickCount - DownloadTick) + 'ms]');
    LogDebug('Installer file exists after download: ' + BoolToStr(FileExists(InstallerPath)));
    if (ResultCode = 0) and FileExists(InstallerPath) and IsSignedByMicrosoftCorporation(InstallerPath) then
    begin
      LogDebug('Installer verified as Microsoft-signed, executing...');
      Exec(InstallerPath, '', '', SW_HIDE, ewWaitUntilTerminated, ResultCode);
      LogDebug('Installer execution exit code=' + IntToStr(ResultCode));
      if ResultCode = 0 then
      begin
        LogInfo('Remote Desktop Connection installed successfully.');
        SetStepDone(StepInstallMSTSC, TXT_InstallMSTSC);
      end
      else
      begin
        LogError('mstsc installer execution failed. Exit code: ' + IntToStr(ResultCode));
        PromptManualDownload('Remote Desktop Connection (mstsc)', URL_RDP_INSTALLER, 'Installer execution failed (exit code ' + IntToStr(ResultCode) + ')');
        SetStepDone(StepInstallMSTSC, TXT_InstallMSTSC);
      end;
    end
    else
    begin
      LogError('Failed to download or validate Remote Desktop Connection installer. Exit code: ' + IntToStr(ResultCode));
      PromptManualDownload('Remote Desktop Connection (mstsc)', URL_RDP_INSTALLER, 'Download or signature validation failed (exit code ' + IntToStr(ResultCode) + ')');
      SetStepDone(StepInstallMSTSC, TXT_InstallMSTSC);
    end;
    if FileExists(InstallerPath) then
    begin
      ImportAndDeleteTempFile(InstallerPath, 'mstsc installer download');
      LogDebug('Deleted temp installer: ' + InstallerPath);
    end;
  end;
  LogInfo('CheckAndInstallMSTSC completed [DURATION:' + IntToStr(GetTickCount - OpTick) + 'ms]');
  LogExit('CheckAndInstallMSTSC');
end;
