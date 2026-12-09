#ifndef SessionScriptDir
  #define SessionScriptDir "{commonpf64}\RDPWrapKit"
#endif
#ifndef SessionTaskName
  #define SessionTaskName "RDPWrapKit Session Optimization"
#endif
#ifndef SessionSchedulerFactory
  #define SessionSchedulerFactory "CreateOleObject('Schedule.Service')"
#endif

[Files]
; Keep the executable script in Program Files even if Setup receives a custom /DIR.
Source: "{#ExtractFilePath(__PATHFILENAME__)}Optimize-RdpSession.ps1"; DestDir: "{#SessionScriptDir}"; Flags: ignoreversion; Check: ShouldInstallSessionTask

[Code]
const
  SessionTaskName = '{#SessionTaskName}';
  SessionPayload = '{#SessionScriptDir}\Optimize-RdpSession.ps1';
  InteractiveGroupSid = 'S-1-5-4';
var
  SessionTaskInstallFailed: Boolean;
  SessionTaskOutput: string;

function ShouldInstallSessionTask: Boolean;
begin
  Result := SelectedInstallMode = installModeInstall;
end;

// Include disabled and hidden tasks. Absence is normal on a fresh install or removal.
function FindSessionTask(const Root: Variant): Variant;
var
  Tasks, Task: Variant;
  I: Integer;
begin
  Result := Unassigned;
  Tasks := Root.GetTasks(1);
  for I := 1 to Tasks.Count do
  begin
    Task := Tasks.Item(I);
    if CompareText(Task.Name, SessionTaskName) = 0 then
    begin
      Result := Task;
      exit;
    end;
  end;
end;

procedure LogSessionTaskOutput(const Line: string; const Error, FirstLine: Boolean);
begin
  Log(Line);
  if not Error then SessionTaskOutput := SessionTaskOutput + #13#10 + Line;
end;

procedure RegisterSessionTask(const XmlFile: string);
var
  ExitCode: Integer;
begin
  SessionTaskOutput := '';
  if not ExecAndLogOutput(ExpandConstant('{sys}\schtasks.exe'),
    '/Create /TN "' + SessionTaskName + '" /XML "' + XmlFile + '" /F',
    '', SW_HIDE, ewWaitUntilTerminated, ExitCode, @LogSessionTaskOutput) then RaiseException(SysErrorMessage(ExitCode));
  if ExitCode <> 0 then RaiseException('schtasks.exe returned ' + IntToStr(ExitCode) + SessionTaskOutput);
end;

procedure ConfigureSessionTask(Remove: Boolean; var Operation: string);
var
  Service, Root, Existing, Definition, Principal, Settings, Triggers, Trigger, Actions, Action: Variant;
  FileSystem, XmlStream: Variant;
  ScriptPath, HostPath, XmlFile: string;
begin
  Operation := 'connect to Task Scheduler';
  Service := {#SessionSchedulerFactory};
  Service.Connect;
  Operation := 'find the task in the root folder';
  Root := Service.GetFolder('\');
  Existing := FindSessionTask(Root);
  if Remove then
  begin
    Operation := 'delete the registered task';
    if not VarIsEmpty(Existing) then
      Root.DeleteTask(SessionTaskName, 0);
    exit;
  end;

  Operation := 'locate Windows PowerShell and the installed script';
  ScriptPath := ExpandConstant(SessionPayload);
  HostPath := ExpandConstant('{win}\System32\WindowsPowerShell\v1.0\powershell.exe');
  if not FileExists(ScriptPath) then RaiseException('Missing script: ' + ScriptPath);
  if not FileExists(HostPath) then RaiseException('Missing Windows PowerShell: ' + HostPath);
  Operation := 'create the task definition';
  Definition := Service.NewTask(0);
  Operation := 'set the interactive group principal';
  Principal := Definition.Principal;
  Principal.GroupId := InteractiveGroupSid;
  Principal.RunLevel := 0; // TASK_RUNLEVEL_LUA
  Operation := 'set the instance, power and execution settings';
  Settings := Definition.Settings;
  Settings.MultipleInstances := 0; // TASK_INSTANCES_PARALLEL
  Settings.DisallowStartIfOnBatteries := False;
  Settings.StopIfGoingOnBatteries := False;
  Settings.ExecutionTimeLimit := 'PT1M';
  if not VarIsEmpty(Existing) then Settings.Enabled := Existing.Enabled;
  Operation := 'create the logon trigger';
  Triggers := Definition.Triggers;
  Trigger := Triggers.Create(9);  // TASK_TRIGGER_LOGON; no user filter
  Operation := 'create the remote-connect trigger';
  Trigger := Triggers.Create(11); // TASK_TRIGGER_SESSION_STATE_CHANGE
  Trigger.StateChange := 3;       // TASK_REMOTE_CONNECT
  Operation := 'set the PowerShell action';
  Actions := Definition.Actions;
  Action := Actions.Create(0); // TASK_ACTION_EXEC
  Action.Path := HostPath;
  Action.Arguments := '-NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy RemoteSigned -File "' + ScriptPath + '"';
  // schtasks imports the definition using its group principal and default task security.
  Operation := 'write the task definition';
  XmlFile := ExpandConstant('{tmp}\RDPWrapKit-SessionTask.xml');
  try
    FileSystem := CreateOleObject('Scripting.FileSystemObject');
    XmlStream := FileSystem.CreateTextFile(XmlFile, True, True); // UTF-16LE with BOM, matching XmlText.
    try
      XmlStream.Write(Definition.XmlText);
    finally
      XmlStream.Close;
    end;
    Operation := 'register the definition for the interactive group';
    RegisterSessionTask(XmlFile);
  finally
    DeleteFile(XmlFile);
  end;
end;

procedure RemoveSessionTask;
var
  MessageText, Operation: string;
begin
  try
    ConfigureSessionTask(True, Operation);
  except
    // Legacy and maintenance-only installs have neither a payload nor a scheduled task.
    // Check the task store as well, in case someone removed the script by hand.
    if not FileExists(ExpandConstant(SessionPayload)) and
       not FileExists(ExpandConstant('{sys}\Tasks\' + SessionTaskName)) and
       not RegKeyExists(HKLM, 'SOFTWARE\Microsoft\Windows NT\CurrentVersion\Schedule\TaskCache\Tree\' + SessionTaskName) then
      exit;
    MessageText := 'Could not ' + Operation + '. Check Task Scheduler and retry uninstall.' + #13#10 +
      GetExceptionMessage;
    Log(MessageText);
    SuppressibleMsgBox(MessageText, mbError, MB_OK, IDOK);
    Abort; // Both uninstall entry points are still before file removal.
  end;
end;

<event('CurStepChanged')>
procedure SessionTaskSetupStep(Step: TSetupStep);
var
  ScriptPath, MessageText, Operation: string;
begin
  if (Step = ssInstall) and (SelectedInstallMode = installModeUninstall) then
  begin
    RemoveSessionTask;
    ScriptPath := ExpandConstant(SessionPayload);
    if FileExists(ScriptPath) and not DeleteFile(ScriptPath) then
      RaiseException('Could not remove the RDP session optimization script: ' + ScriptPath);
    RemoveDir(ExtractFileDir(ScriptPath)); // Removes an empty dedicated directory after a custom /DIR install.
  end;
  if (Step = ssPostInstall) and ShouldInstallSessionTask then
  begin
    try
      ConfigureSessionTask(False, Operation);
      Log('Registered scheduled task: ' + SessionTaskName);
    except
      SessionTaskInstallFailed := True;
      MessageText := 'RDP session optimization: could not ' + Operation + '. Check Task Scheduler and rerun Setup.' + #13#10 +
        GetExceptionMessage;
      Log(MessageText);
      SuppressibleMsgBox(MessageText, mbError, MB_OK, IDOK);
    end;
  end;
end;

<event('GetCustomSetupExitCode')>
function SessionTaskSetupExitCode: Integer;
begin
  if SessionTaskInstallFailed then Result := 1 else Result := 0;
end;

<event('CurUninstallStepChanged')>
procedure SessionTaskUninstallStep(Step: TUninstallStep);
begin
  if Step = usUninstall then RemoveSessionTask;
end;
