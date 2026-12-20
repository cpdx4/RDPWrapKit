; A test installer for the actual task lifecycle. No TermService or account operations.
#define SessionTaskName "RDPWrapKit Session Optimization Test"
#define SessionScriptDir "{commonpf64}\RDPWrapKit Session Optimization Test"
#define SessionSchedulerFactory "TestTaskScheduler"

[Setup]
AppName=RDPWrapKit Session Optimization Test
AppVersion=1
DefaultDirName={#SessionScriptDir}
OutputBaseFilename=SessionTaskSetup
PrivilegesRequired=admin
ArchitecturesInstallIn64BitMode=x64compatible
UninstallDisplayName=RDPWrapKit Session Optimization Test

[Code]
const
  installModeInstall = 0;
  installModeUninstall = 3;
var
  SelectedInstallMode: Integer;

procedure InitializeWizard;
begin
  SelectedInstallMode := StrToInt(ExpandConstant('{param:Mode|0}'));
end;

function TestTaskScheduler: Variant;
begin
  if ExpandConstant('{param:SchedulerOffline|0}') = '1' then
    RaiseException('Task Scheduler is unavailable in this test.');
  Result := CreateOleObject('Schedule.Service');
end;

#include "..\scripts\RdpSessionTask.iss"

function InitializeSetup: Boolean;
begin
  Result := True;
  if ExpandConstant('{param:RegistrationError|0}') <> '1' then exit;
  try
    RegisterSessionTask(ExpandConstant('{tmp}\Missing-Task.xml'));
  except
    Log('Registration exception: ' + GetExceptionMessage);
    Result := False;
  end;
end;
