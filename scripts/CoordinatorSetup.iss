#ifndef CoordinatorDir
  #define CoordinatorDir "{commonpf64}\RDPWrapKit\Coordinator"
#endif

[Files]
Source: "{#ExtractFilePath(__PATHFILENAME__)}..\output\Coordinator.exe"; DestDir: "{#CoordinatorDir}"; Flags: ignoreversion; Check: InstallCoordinatorPayload
Source: "{#ExtractFilePath(__PATHFILENAME__)}..\output\coordinator.json"; DestDir: "{#CoordinatorDir}"; Flags: onlyifdoesntexist; Check: InstallCoordinatorPayload

[Code]
const
  CoordinatorName = 'RDPWrapKitLaunchCoordinator';
  CoordinatorExe = '{#CoordinatorDir}\Coordinator.exe';
  CoordinatorConfig = '{#CoordinatorDir}\coordinator.json';
var
  CoordinatorManager: Variant;
  CoordinatorEnabled, CoordinatorCreate, CoordinatorRestoreRunning, CoordinatorStartFailed: Boolean;
  CoordinatorLock: THandle;
  CoordinatorOutput: string;

function CoordinatorOpenProcess(Access: Cardinal; Inherit: Boolean; PID: Cardinal): THandle;
  external 'OpenProcess@kernel32.dll stdcall';
function CoordinatorWaitProcess(Process: THandle; Timeout: Cardinal): Cardinal;
  external 'WaitForSingleObject@kernel32.dll stdcall';
function CoordinatorCloseProcess(Process: THandle): Boolean;
  external 'CloseHandle@kernel32.dll stdcall';
function CoordinatorCreateFile(Name: string; Access, Share: Cardinal; SA: THandle;
  Mode, Flags: Cardinal; Template: THandle): THandle; external 'CreateFileW@kernel32.dll stdcall';
function CoordinatorDeleteFile(Name: string): Boolean; external 'DeleteFileW@kernel32.dll stdcall';
function CoordinatorGetAttributes(Name: string): Cardinal; external 'GetFileAttributesW@kernel32.dll stdcall';

type
  TCoordinatorFileInfo = record // BY_HANDLE_FILE_INFORMATION
    Attributes: Cardinal;
    Times: array[0..5] of Cardinal;
    Volume, SizeHigh, SizeLow, Links, IndexHigh, IndexLow: Cardinal;
  end;
  TCoordinatorBasicInfo = record // FILE_BASIC_INFO
    Creation, Access, WriteTime, Change: Int64;
    Attributes, Padding: Cardinal;
  end;
  TCoordinatorStatus = record
    ServiceType, State, Controls, Win32Code, SpecificCode, Checkpoint, WaitHint: Cardinal;
  end;
function CoordinatorFileInfo(FileHandle: THandle; var Info: TCoordinatorFileInfo): Boolean;
  external 'GetFileInformationByHandle@kernel32.dll stdcall';
function CoordinatorSetBasicInfo(FileHandle: THandle; InfoClass: Integer; var Info: TCoordinatorBasicInfo; Size: Cardinal): Boolean;
  external 'SetFileInformationByHandle@kernel32.dll stdcall';
function CoordinatorSCM(Machine, Database: THandle; Rights: Cardinal): THandle;
  external 'OpenSCManagerW@advapi32.dll stdcall';
function CoordinatorOpenService(Manager: THandle; Name: string; Rights: Cardinal): THandle;
  external 'OpenServiceW@advapi32.dll stdcall';
function CoordinatorCloseService(Service: THandle): Boolean; external 'CloseServiceHandle@advapi32.dll stdcall';
function CoordinatorStopService(Service: THandle; Control: Cardinal; var Status: TCoordinatorStatus): Boolean;
  external 'ControlService@advapi32.dll stdcall';
function CoordinatorStartService(Service: THandle; Count: Cardinal; Args: THandle): Boolean;
  external 'StartServiceW@advapi32.dll stdcall';
function CoordinatorDeleteService(Service: THandle): Boolean; external 'DeleteService@advapi32.dll stdcall';

procedure CoordinatorNativeError(const Operation: string; Code: Integer);
begin
  RaiseException(Operation + ' failed with Win32 error ' + IntToStr(Code) + ': ' + SysErrorMessage(Code));
end;

function CoordinatorHandle(Rights: Cardinal): THandle;
var
  Manager: THandle;
  Code: Integer;
begin
  Manager := CoordinatorSCM(0, 0, 1);
  if Manager = 0 then CoordinatorNativeError('OpenSCManager', DLLGetLastError);
  try
    Result := CoordinatorOpenService(Manager, CoordinatorName, Rights);
    if Result = 0 then
    begin
      Code := DLLGetLastError;
      if Code <> 1060 then CoordinatorNativeError('OpenService ' + CoordinatorName, Code);
    end;
  finally
    CoordinatorCloseService(Manager);
  end;
end;

function InstallCoordinatorPayload: Boolean;
begin
  Result := SelectedInstallMode = installModeInstall;
end;

procedure CaptureCoordinatorOutput(const Line: string; const Error, FirstLine: Boolean);
begin
  Log(Line);
  CoordinatorOutput := CoordinatorOutput + #13#10 + Line;
end;

procedure RunCoordinatorSC(const Arguments: string);
var
  Code: Integer;
begin
  CoordinatorOutput := '';
  if not ExecAndLogOutput(ExpandConstant('{sys}\sc.exe'), Arguments, '', SW_HIDE,
    ewWaitUntilTerminated, Code, @CaptureCoordinatorOutput) then
    RaiseException('Could not run sc.exe: ' + SysErrorMessage(Code));
  if Code <> 0 then
    RaiseException('sc.exe ' + Arguments + ' returned ' + IntToStr(Code) + CoordinatorOutput);
end;

function CoordinatorQuery(const Filter: string): Variant;
var
  Locator: Variant;
begin
  if VarIsEmpty(CoordinatorManager) then
  begin
#ifdef CoordinatorBeforeConnect
    {#CoordinatorBeforeConnect};
#endif
    Locator := CreateOleObject('WbemScripting.SWbemLocator');
    CoordinatorManager := Locator.ConnectServer('.', 'root\cimv2');
  end;
  Result := CoordinatorManager.ExecQuery('SELECT * FROM Win32_Service WHERE ' + Filter);
end;

// Embed the administrator's read-only checks in Setup and Uninstall. Neither
// executes a script from the installation being inspected.
procedure CoordinatorPreflight(const Options: string);
var
  Script: TStringList;
  Path: string;
  Code: Integer;
begin
  Path := ExpandConstant('{tmp}\RDPWrapKit-CoordinatorPreflight.ps1');
  Script := TStringList.Create;
  try
#define CoordinatorSource FileOpen(ExtractFilePath(__PATHFILENAME__) + "ManageCoordinator.ps1")
#if !CoordinatorSource
  #error Cannot open ManageCoordinator.ps1
#endif
#sub CoordinatorScriptLine
    Script.Add('{#StringChange(FileRead(CoordinatorSource), "'", "''")}');
#endsub
#for {0; !FileEof(CoordinatorSource); 0} CoordinatorScriptLine
#expr FileClose(CoordinatorSource)
    Script.SaveToFile(Path);
  finally
    Script.Free;
  end;
  CoordinatorOutput := '';
  if not ExecAndLogOutput(ExpandConstant('{sys}\WindowsPowerShell\v1.0\powershell.exe'),
    '-NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "' + Path +
    '" -Image "' + ExpandConstant(CoordinatorExe) + '" -ServiceName ' + CoordinatorName + ' ' + Options,
    '', SW_HIDE, ewWaitUntilTerminated, Code, @CaptureCoordinatorOutput) then
    CoordinatorNativeError('Run coordinator preflight', Code);
  if Code <> 0 then RaiseException('Coordinator preflight failed: ' + CoordinatorOutput);
end;

procedure LockCoordinator;
var
  Code: Integer;
begin
  CoordinatorPreflight('-RootOnly');
  // Only our newly created file is eligible for automatic cleanup on exit.
  CoordinatorLock := CoordinatorCreateFile(ExpandConstant('{commonpf64}\RDPWrapKitLaunchCoordinator.lock'),
    $10000, 0, 0, 1, $04200000, 0); // CREATE_NEW, DELETE_ON_CLOSE | OPEN_REPARSE_POINT
  if CoordinatorLock = THandle(-1) then
  begin
    Code := DLLGetLastError;
    if (Code = 80) or (Code = 183) or (Code = 32) or (Code = 5) then
      RaiseException('Another coordinator operation or an existing lock file prevents setup. ' +
        'After active installers exit, inspect ' + ExpandConstant('{commonpf64}\RDPWrapKitLaunchCoordinator.lock') + '. ' + SysErrorMessage(Code));
    CoordinatorNativeError('Acquire coordinator installation lock', Code);
  end;
end;

function OwnedCoordinator: Variant;
var
  Services: Variant;
  Image, Command, Arguments: string;
begin
  Result := Unassigned;
  Services := CoordinatorQuery('Name = ''' + CoordinatorName + '''');
  if Services.Count = 0 then exit;
  Result := Services.ItemIndex(0);
  Image := '"' + ExpandConstant(CoordinatorExe) + '"';
  Command := Result.PathName;
  Command := Trim(Command);
  Arguments := Trim(Copy(Command, Length(Image) + 1, Length(Command)));
  if (CompareText(Result.ServiceType, 'Own Process') <> 0) or
     (CompareText(Result.StartName, 'NT AUTHORITY\LocalService') <> 0) or
     (CompareText(Copy(Command, 1, Length(Image)), Image) <> 0) or
     (Trim(Copy(Command, Length(Image) + 1, 1)) <> '') or
     ((Arguments <> 'service') and (Arguments <> '"service"')) then
    RaiseException('A foreign service is registered as ' + CoordinatorName +
      '. Check its service type, executable, arguments and logon account.');
end;

procedure WaitForCoordinator(const State: string);
var
  I: Integer;
  Service: Variant;
  Code: Integer;
begin
  for I := 0 to 120 do
  begin
    Service := OwnedCoordinator;
    if VarIsEmpty(Service) then
    begin
      if State = 'deleted' then exit;
      RaiseException(CoordinatorName + ' disappeared while waiting for ' + State);
    end;
    if Service.State = State then exit;
    if (State = 'Running') and (Service.State = 'Stopped') then
    begin
      Code := Service.ExitCode;
      RaiseException(CoordinatorName + ' stopped with Win32 error ' + IntToStr(Code) +
        ': ' + SysErrorMessage(Code) + '. Check ' + ExpandConstant(CoordinatorConfig));
    end;
    Sleep(250);
  end;
  RaiseException('Timed out waiting for ' + CoordinatorName + ' to be ' + State +
    '. Last service state: ' + Service.State);
end;

// The caller retains its validated query handle throughout this transition.
procedure StopCoordinator(const Service: Variant);
var
  Process, Control: THandle;
  Code: Integer;
  Status: TCoordinatorStatus;
begin
  if Service.State = 'Stopped' then exit;
  Process := 0;
  if Service.ProcessId <> 0 then
  begin
    Process := CoordinatorOpenProcess($00100000, False, Service.ProcessId); // SYNCHRONIZE
    if Process = 0 then
    begin
      Code := DLLGetLastError;
      if Code <> 87 then RaiseException('Open coordinator process: ' + SysErrorMessage(Code));
    end;
  end;
  try
    if Service.State <> 'Stop Pending' then
    begin
      Control := CoordinatorHandle($20);
      if Control = 0 then RaiseException('Cannot stop missing ' + CoordinatorName);
      try
        if not CoordinatorStopService(Control, 1, Status) then CoordinatorNativeError('Stop coordinator', DLLGetLastError);
      finally
        CoordinatorCloseService(Control);
      end;
    end;
    WaitForCoordinator('Stopped');
    if Process <> 0 then
      if CoordinatorWaitProcess(Process, 30000) <> 0 then
        RaiseException('The coordinator process has not exited. Close running launchers and retry.');
  finally
    if Process <> 0 then CoordinatorCloseProcess(Process);
  end;
end;

// Before stopping the service, check whether a read-only payload can be handled
// without changing another hard link. Recheck on the handle used to clear the bit.
function PrepareCoordinatorDelete(const Path: string; ClearReadOnly: Boolean): Integer;
var
  Attributes, Access, Share: Cardinal;
  FileHandle: THandle;
  Info: TCoordinatorFileInfo;
  Basic: TCoordinatorBasicInfo;
begin
  Result := 0;
  Attributes := CoordinatorGetAttributes(Path);
  if Attributes = $FFFFFFFF then
  begin
    Result := DLLGetLastError;
    if (Result = 2) or (Result = 3) then Result := 0;
    exit;
  end;
  if (Attributes and 1) = 0 then exit;
  Access := $80; // FILE_READ_ATTRIBUTES
  Share := 7;
  if ClearReadOnly then
  begin
    Access := Access or $100; // FILE_WRITE_ATTRIBUTES
    Share := 3; // exclude delete/rename while changing attributes
  end;
  FileHandle := CoordinatorCreateFile(Path, Access, Share, 0, 3, $00200000, 0);
  if FileHandle = THandle(-1) then
  begin
    Result := DLLGetLastError;
    exit;
  end;
  try
    if not CoordinatorFileInfo(FileHandle, Info) then
    begin
      Result := DLLGetLastError;
      exit;
    end;
    if (Info.Attributes and 1) = 0 then exit;
    if (Info.Attributes and $410) <> 0 then RaiseException('Expected a regular coordinator file at ' + Path);
    if Info.Links <> 1 then
      RaiseException('Cannot clear read-only on ' + Path + ' with an unverified or additional hard link. Inspect its links before retrying.');
    if ClearReadOnly then
    begin
      Basic.Attributes := Info.Attributes and (not Cardinal(1));
      if Basic.Attributes = 0 then Basic.Attributes := $80; // FILE_ATTRIBUTE_NORMAL
      if not CoordinatorSetBasicInfo(FileHandle, 0, Basic, SizeOf(Basic)) then Result := DLLGetLastError;
    end;
  finally
    CoordinatorCloseProcess(FileHandle);
  end;
end;

procedure CheckCoordinatorDeletion(const Path: string);
var
  Code: Integer;
begin
  Code := PrepareCoordinatorDelete(Path, False);
  if Code <> 0 then CoordinatorNativeError('Check read-only payload ' + Path, Code);
end;

procedure DeleteCoordinatorPayload(const Path: string);
var
  I, Code: Integer;
begin
  for I := 0 to 60 do
  begin
    Code := PrepareCoordinatorDelete(Path, True);
    if Code = 0 then
    begin
      if CoordinatorDeleteFile(Path) then exit;
      Code := DLLGetLastError;
    end;
    if (Code = 2) or (Code = 3) then exit;
    if (Code <> 5) and (Code <> 32) and (Code <> 33) then break;
    Sleep(250);
  end;
  CoordinatorNativeError('Delete ' + Path, Code);
end;

procedure RemoveCoordinator;
var
  Service: Variant;
  Image, Config: string;
  Handle: THandle;
begin
  LockCoordinator;
  Image := ExpandConstant(CoordinatorExe);
  Config := ExpandConstant(CoordinatorConfig);
  if not FileExists(Image) and not FileExists(Config) and
     not RegKeyExists(HKLM, 'SYSTEM\CurrentControlSet\Services\' + CoordinatorName) then exit;
  CoordinatorPreflight('');
  CheckCoordinatorDeletion(Image);
  CheckCoordinatorDeletion(Config);
  Handle := CoordinatorHandle($10004); // DELETE | QUERY_STATUS
  if Handle <> 0 then
  begin
    try
      Service := OwnedCoordinator;
      if VarIsEmpty(Service) then RaiseException('Cannot verify registration for ' + CoordinatorName);
      StopCoordinator(Service);
      if not CoordinatorDeleteService(Handle) then CoordinatorNativeError('Delete coordinator service', DLLGetLastError);
    finally
      CoordinatorCloseService(Handle);
    end;
    WaitForCoordinator('deleted');
  end;
  // The fixed path can be outside {app}. A preserved pre-existing config also
  // might never have been entered in the standard uninstaller's file log.
  DeleteCoordinatorPayload(Image);
  DeleteCoordinatorPayload(Config);
  RemoveDir(ExtractFileDir(Image));
end;

procedure StartCoordinator(AllowCreate: Boolean);
var
  Service: Variant;
  Handle, Control: THandle;
begin
  CoordinatorPreflight('');
  Handle := CoordinatorHandle(4); // QUERY_STATUS pins the validated registration
  if Handle = 0 then
  begin
    if not AllowCreate then RaiseException('The coordinator registration disappeared during repair. Rerun Setup with /COORDINATOR=1 to opt in.');
    RunCoordinatorSC('create ' + CoordinatorName +
      ' type= own start= auto obj= "NT AUTHORITY\LocalService" binPath= "\"' +
      ExpandConstant(CoordinatorExe) + '\" service"');
    Handle := CoordinatorHandle(4);
    if Handle = 0 then RaiseException('Cannot find newly registered ' + CoordinatorName);
  end;
  try
    if AllowCreate then CoordinatorPreflight('');
    Service := OwnedCoordinator;
    if VarIsEmpty(Service) then RaiseException('Cannot verify registration for ' + CoordinatorName);
    if (Service.StartMode = 'Disabled') or (Service.State = 'Running') then exit;
    Control := CoordinatorHandle($10);
    if Control = 0 then RaiseException('Cannot start missing ' + CoordinatorName);
    try
      if not CoordinatorStartService(Control, 0, 0) then CoordinatorNativeError('Start coordinator', DLLGetLastError);
    finally
      CoordinatorCloseService(Control);
    end;
    WaitForCoordinator('Running');
  finally
    CoordinatorCloseService(Handle);
  end;
end;

procedure CoordinatorError(const Detail: string);
var
  MessageText: string;
begin
  MessageText := 'RDPWrapKit launch coordinator: ' + Detail;
  Log(MessageText);
  SuppressibleMsgBox(MessageText, mbError, MB_OK, IDOK);
end;

// Inno runs event attributes before the main handlers, including TermService
// cleanup in the wizard and removal of the product's registry entries.
<event('CurStepChanged')>
procedure CoordinatorSetupStep(Step: TSetupStep);
var
  Service: Variant;
  Handle: THandle;
begin
  if Step = ssInstall then
  begin
    try
      if SelectedInstallMode = installModeUninstall then RemoveCoordinator
      else if InstallCoordinatorPayload then
      begin
        LockCoordinator;
        CoordinatorPreflight('');
        Handle := CoordinatorHandle(4); // QUERY_STATUS
        CoordinatorCreate := (Handle = 0) and (ExpandConstant('{param:COORDINATOR|0}') = '1');
        CoordinatorEnabled := (Handle <> 0) or CoordinatorCreate;
        if Handle <> 0 then
          try
            Service := OwnedCoordinator;
            if VarIsEmpty(Service) then RaiseException('Cannot verify registration for ' + CoordinatorName);
            CoordinatorRestoreRunning := Service.State = 'Running';
            StopCoordinator(Service);
          finally
            CoordinatorCloseService(Handle);
          end;
      end;
    except
      CoordinatorError(GetExceptionMessage);
      Abort;
    end;
  end;
  if (Step = ssPostInstall) and CoordinatorEnabled then
  begin
    CoordinatorRestoreRunning := False;
    try
      StartCoordinator(CoordinatorCreate);
    except
      CoordinatorStartFailed := True;
      CoordinatorError(GetExceptionMessage + '. Check ' + ExpandConstant(CoordinatorConfig) + ' and rerun Setup.');
    end;
  end;
end;

<event('DeinitializeSetup')>
procedure CoordinatorSetupExit;
begin
  if CoordinatorRestoreRunning then
    try
      // Inno rolled back or canceled its copy after stopping an active service.
      StartCoordinator(False);
    except
      CoordinatorError(GetExceptionMessage);
    end;
end;

<event('GetCustomSetupExitCode')>
function CoordinatorSetupExitCode: Integer;
begin
  if CoordinatorStartFailed then Result := 1 else Result := 0;
end;

<event('CurUninstallStepChanged')>
procedure CoordinatorUninstallStep(Step: TUninstallStep);
begin
  if Step = usUninstall then
    try
      RemoveCoordinator;
    except
      CoordinatorError(GetExceptionMessage);
      Abort;
    end;
end;
