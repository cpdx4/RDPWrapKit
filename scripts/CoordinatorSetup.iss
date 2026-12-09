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
  CoordinatorEnabled, CoordinatorRestoreRunning, CoordinatorStartFailed: Boolean;
  CoordinatorOutput: string;

function CoordinatorOpenProcess(Access: Cardinal; Inherit: Boolean; PID: Cardinal): THandle;
  external 'OpenProcess@kernel32.dll stdcall';
function CoordinatorWaitProcess(Process: THandle; Timeout: Cardinal): Cardinal;
  external 'WaitForSingleObject@kernel32.dll stdcall';
function CoordinatorCloseProcess(Process: THandle): Boolean;
  external 'CloseHandle@kernel32.dll stdcall';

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

// A separately named service can still run our image under another account.
procedure CheckOtherCoordinatorServices;
var
  Services, Service: Variant;
  I: Integer;
  Command, Image: string;
begin
  Image := ExpandConstant(CoordinatorExe);
  Services := CoordinatorQuery('Name <> ''' + CoordinatorName + ''' AND PathName LIKE ''%Coordinator.exe%''');
  for I := 0 to Services.Count - 1 do
  begin
    Service := Services.ItemIndex(I);
    Command := Service.PathName;
    Command := Trim(Command);
    if (CompareText(Copy(Command, 1, Length(Image) + 2), '"' + Image + '"') = 0) or
       ((CompareText(Copy(Command, 1, Length(Image)), Image) = 0) and
        (Trim(Copy(Command, Length(Image) + 1, 1)) = '')) then
      RaiseException('A foreign service uses ' + Image + ': ' + Service.Name);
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

procedure StopCoordinator(const Service: Variant);
var
  Process: THandle;
  Code: Integer;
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
    if Service.State <> 'Stop Pending' then RunCoordinatorSC('stop ' + CoordinatorName);
    WaitForCoordinator('Stopped');
    if Process <> 0 then
      if CoordinatorWaitProcess(Process, 30000) <> 0 then
        RaiseException('The coordinator process has not exited. Close running launchers and retry.');
  finally
    if Process <> 0 then CoordinatorCloseProcess(Process);
  end;
end;

procedure RemoveCoordinator;
var
  Service: Variant;
  Image, Config: string;
begin
  Image := ExpandConstant(CoordinatorExe);
  Config := ExpandConstant(CoordinatorConfig);
  if not FileExists(Image) and not FileExists(Config) and
     not RegKeyExists(HKLM, 'SYSTEM\CurrentControlSet\Services\' + CoordinatorName) then exit;
  CheckOtherCoordinatorServices;
  Service := OwnedCoordinator;
  if not VarIsEmpty(Service) then
  begin
    StopCoordinator(Service);
    RunCoordinatorSC('delete ' + CoordinatorName);
    WaitForCoordinator('deleted');
  end;
  // The fixed path can be outside {app}. A preserved pre-existing config also
  // might never have been entered in the standard uninstaller's file log.
  if FileExists(Image) and not DeleteFile(Image) then RaiseException('Could not delete ' + Image);
  if FileExists(Config) and not DeleteFile(Config) then RaiseException('Could not delete ' + Config);
  RemoveDir(ExtractFileDir(Image));
end;

procedure StartCoordinator;
var
  Service: Variant;
begin
  CheckOtherCoordinatorServices;
  Service := OwnedCoordinator;
  if VarIsEmpty(Service) then
  begin
    RunCoordinatorSC('create ' + CoordinatorName +
      ' type= own start= auto obj= "NT AUTHORITY\LocalService" binPath= "\"' +
      ExpandConstant(CoordinatorExe) + '\" service"');
    Service := OwnedCoordinator;
    if VarIsEmpty(Service) then RaiseException('Cannot verify newly registered ' + CoordinatorName);
  end;
  if (Service.StartMode = 'Disabled') or (Service.State = 'Running') then exit;
  RunCoordinatorSC('start ' + CoordinatorName);
  WaitForCoordinator('Running');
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
begin
  if Step = ssInstall then
  begin
    try
      if SelectedInstallMode = installModeUninstall then RemoveCoordinator
      else if InstallCoordinatorPayload then
      begin
        CheckOtherCoordinatorServices;
        Service := OwnedCoordinator;
        CoordinatorEnabled := ExpandConstant('{param:COORDINATOR|0}') = '1';
        if not VarIsEmpty(Service) then
        begin
          CoordinatorEnabled := True;
          CoordinatorRestoreRunning := Service.State = 'Running';
          StopCoordinator(Service);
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
      StartCoordinator;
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
      if not VarIsEmpty(OwnedCoordinator) then StartCoordinator;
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
