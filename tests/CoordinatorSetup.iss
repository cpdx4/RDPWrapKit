; Disposable installer. The production module runs before the simulated product cleanup.
#define CoordinatorDir "{commonpf64}\RDPWrapKit Coordinator Fixture\Coordinator"
#define CoordinatorBeforeConnect "FixtureCheckServiceManager"

[Setup]
AppName=RDPWrapKit Coordinator Fixture
AppVerName=RDPWrapKit Coordinator Fixture
AppVersion=1
DefaultDirName={commonpf64}\RDPWrapKit Coordinator Fixture Product
OutputBaseFilename=CoordinatorSetup
PrivilegesRequired=admin
ArchitecturesInstallIn64BitMode=x64compatible
UsePreviousAppDir=no
CloseApplications=no

[Files]
Source: "..\output\coordinator.json"; DestDir: "{app}"; DestName: "product-fixture.txt"; Flags: ignoreversion; Check: FixtureInstall

[Code]
const
  installModeInstall = 0;
  installModeUninstall = 3;
var
  SelectedInstallMode: Integer;
  DoInstallTermWrap: Boolean;

procedure InitializeWizard;
begin
  SelectedInstallMode := StrToInt(ExpandConstant('{param:Mode|0}'));
  DoInstallTermWrap := ExpandConstant('{param:InstallSubflow|full}') = 'full';
end;

function FixtureInstall: Boolean;
begin
  Result := (SelectedInstallMode = installModeInstall) and DoInstallTermWrap;
end;

procedure FixtureCheckServiceManager;
begin
  if ExpandConstant('{param:SCMOffline|0}') = '1' then
    RaiseException('Service manager unavailable in fixture');
end;

#include "..\scripts\CoordinatorSetup.iss"

procedure CurStepChanged(Step: TSetupStep);
var
  Barrier: string;
  I: Integer;
begin
  Barrier := ExpandConstant('{param:Barrier|}');
  if (Step = ssInstall) and FixtureInstall and (Barrier <> '') then
  begin
    SaveStringToFile(Barrier + '.ready', '', False);
    for I := 1 to 600 do
    begin
      if FileExists(Barrier + '.continue') then break;
      Sleep(100);
    end;
    if not FileExists(Barrier + '.continue') then RaiseException('Fixture barrier timed out');
  end;
  if (Step = ssInstall) and (SelectedInstallMode = installModeUninstall) then
    DeleteFile(ExpandConstant('{app}\product-fixture.txt'));
end;
