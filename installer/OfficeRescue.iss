; OfficeRescue installer, compiled with Inno Setup 6.6 or newer (it reads the wizard pictures as PNG and follows
; the Windows light/dark setting).
;
; Build-Installer.ps1 builds OfficeRescue.exe (the launcher) and OfficeRescue.ps1 (the program) first, puts them
; and the wizard pictures into a stage folder, then runs
;   ISCC.exe /DAppVersion=2.0.1 /DStageDir=...\dist\stage /DOutDir=...\dist installer\OfficeRescue.iss
;
; What it does on the user's PC:
;   * shows the OfficeRescue loading picture for a moment, then a short wizard written for someone who
;     knows nothing about computers (welcome, "before you start", install, what to do next)
;   * copies the program to Program Files. That folder is on purpose: OfficeRescue runs with administrator
;     rights, so nobody without those rights may be able to change the files it runs
;   * adds a Start menu entry, a desktop icon (a box the person can untick) and an entry in Settings > Apps
;   * never touches Office. Nothing about Office changes until the user presses the Fix Office button inside
;     OfficeRescue and confirms
;   * run over an existing copy it updates that copy in place, in the same folder and with the same choices, and
;     it puts back files that went missing or were damaged. Nobody has to uninstall first
;   * on uninstall, asks before deleting OfficeRescue's work folder (logs and downloaded tools)

#ifndef AppVersion
  #define AppVersion "0.0.0"
#endif
#ifndef StageDir
  #define StageDir "..\dist\stage"
#endif
#ifndef OutDir
  #define OutDir "..\dist"
#endif
; The wizard pictures are PNG files, which Setup can only read from Inno Setup 6.6 on. Older compilers
; can be used for trial builds with /DWizardPicExt=bmp and bitmap copies of the pictures.
#ifndef WizardPicExt
  #if Ver < EncodeVer(6, 6, 0)
    #error Inno Setup 6.6 or newer is required (the wizard pictures are PNG files).
  #endif
  #define WizardPicExt "png"
#endif

#define AppName      "OfficeRescue"
#define AppExe       "OfficeRescue.exe"
#define AppPublisher "Zain Raza"
#define AppURL       "https://github.com/pyzain/OfficeRescue"

[Setup]
; AppId identifies the app across versions, so a new installer upgrades the old one. Never change it.
AppId={{5D50803A-EEC3-48C3-BD48-BE529E39C4D6}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
AppPublisher={#AppPublisher}
AppPublisherURL={#AppURL}
AppSupportURL={#AppURL}/issues
AppUpdatesURL={#AppURL}/releases
AppCopyright=Copyright (c) 2026 pyzain
VersionInfoVersion={#AppVersion}
VersionInfoDescription={#AppName} Setup
DefaultDirName={autopf}\{#AppName}
; A setup of any later version finds the installed copy through AppId, installs into the same folder and keeps
; the choices made last time. These two lines are the default, they are written out so nobody turns them off.
UsePreviousAppDir=yes
UsePreviousTasks=yes
DisableWelcomePage=no
DisableDirPage=yes
DisableProgramGroupPage=yes
DisableReadyMemo=yes
; Repairing Office needs administrator rights, and the program must not be changeable by anyone without them.
PrivilegesRequired=admin
ArchitecturesInstallIn64BitMode=x64compatible
MinVersion=10.0
#if Ver >= EncodeVer(6, 6, 0)
; Follows the Windows light/dark setting.
WizardStyle=modern dynamic
#else
WizardStyle=modern
#endif
WizardImageFile={#StageDir}\art\wizard.{#WizardPicExt}
WizardSmallImageFile={#StageDir}\art\wizard-small.{#WizardPicExt}
SetupIconFile=..\assets\officerescue.ico
UninstallDisplayIcon={app}\{#AppExe}
UninstallDisplayName={#AppName}
OutputDir={#OutDir}
OutputBaseFilename=OfficeRescue-Setup
Compression=lzma2/max
SolidCompression=yes
; OfficeRescue.exe holds the first name while it runs, and the repair engine holds the second one while it works.
; Setup and the uninstaller then ask the user to close OfficeRescue, instead of ever closing it themselves,
; because it may be in the middle of repairing Office.
AppMutex=Global\OfficeRescue.Launcher,Global\OfficeRescue.Engine
SetupMutex=OfficeRescueSetup
CloseApplications=no
RestartApplications=no
SetupLogging=yes

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Messages]
SetupAppTitle=Install {#AppName}
SetupWindowTitle=Install %1
WelcomeLabel1=Welcome to {#AppName}
WelcomeLabel2=OfficeRescue fixes Microsoft Office when it will not install, will not open, or got stuck halfway.%n%nIt finds out what is wrong, clears it away, and then installs Office the official way while you watch.%n%nThis setup only puts the OfficeRescue program on your computer. It does not touch Office. Nothing changes until you press the Fix Office button inside OfficeRescue and confirm.
ReadyLabel1=Setup is ready to install {#AppName} on your computer.
ReadyLabel2b=Click Install. It only takes a few seconds.
SetupAppRunningError=OfficeRescue is open on this computer.%n%nIf it is in the middle of fixing Office, let it finish first. Then close the OfficeRescue window and click OK.%n%nClick Cancel to stop.
UninstallAppRunningError=OfficeRescue is open on this computer.%n%nIf it is in the middle of fixing Office, let it finish first. Then close the OfficeRescue window and click OK.%n%nClick Cancel to stop.
WizardSelectTasks=Extra options
SelectTasksDesc=Choose what else Setup should do.
SelectTasksLabel2=Want {#AppName} on your taskbar too? Open it after setup, right-click its icon on the taskbar and choose Pin to taskbar. Windows leaves that choice to you, so Setup cannot do it.%n%nTick or untick the box below, then click Next.
FinishedHeadingLabel={#AppName} is installed
FinishedLabel=You will find {#AppName} in your Start menu, and on your desktop if you chose that.%n%nWhat happens next:%n%n1. Click Finish. OfficeRescue opens.%n2. Press the big button at the bottom right of the window. It says Fix Office.%n%nWhen you open OfficeRescue later from its icon, Windows asks "Do you want to allow this app to make changes?". Click Yes. It may say "Unknown publisher". That is normal for a free tool, and OfficeRescue needs this permission to repair Office.%n%nOfficeRescue tells you what it is doing at every step.

[CustomMessages]
english.BeforeTitle=Before you start
english.BeforeSubtitle=A few things that help when you use OfficeRescue
english.Before1=Save your work and close Word, Excel and any other Office program.
english.Before2=Plug in the charger if this is a laptop.
english.Before3=Stay connected to the internet. Office is a big download.
english.Before4=Keep about 10 GB free on your main drive (C:). OfficeRescue checks this for you.
english.Before5=Leave the computer on until OfficeRescue says it is finished. It can take a while.
english.BeforeNote=OfficeRescue never activates or cracks Office. When it is done, you sign in with your own account or enter your own licence.
english.OpenNow=Open {#AppName} now
english.DesktopIcon=Put an {#AppName} icon on the desktop
english.UpdateTitle=Update {#AppName}
english.UpdateText={#AppName} %1 is already on this computer. This setup updates it to version %2.%n%nYou do not need to uninstall anything first. Only the OfficeRescue program is updated. Office is not touched.
english.RepairTitle=Repair {#AppName}
english.RepairText={#AppName} %1 is already on this computer. This setup puts back anything that is missing or damaged.%n%nYou do not need to uninstall anything first. Office is not touched.
english.ReplaceText=A newer {#AppName} (%1) is already on this computer. This setup replaces it with the older version %2.%n%nOffice is not touched.
english.NewerInstalled=A newer {#AppName} (%1) is already on this computer.%n%nThis setup has the older version %2. Do you want to replace the newer one with it?%n%nClick No to keep the newer one.
english.UpdateReadyTitle=Ready to update
english.UpdateReady=Setup is ready to update {#AppName} from version %1 to %2.
english.UpdateClick=Click Update. It only takes a few seconds.
english.RepairReadyTitle=Ready to repair
english.RepairReady=Setup is ready to repair {#AppName} %1.
english.RepairClick=Click Repair. It only takes a few seconds.
english.ReplaceReady=Setup is ready to replace {#AppName} %1 with the older version %2.
english.ButtonUpdate=&Update
english.ButtonRepair=&Repair
english.UpdateDone={#AppName} is updated
english.RepairDone={#AppName} is repaired
english.RemoveWorkFiles=Also delete OfficeRescue's work files (its logs and tools it downloaded)?%n%nThis frees up disk space. Your reports are not touched.

[Files]
; ignoreversion and overwritereadonly: whatever is on the disk is replaced, so a damaged or read-only copy is
; repaired. restartreplace: if something still holds a file (security software scanning it, say), Setup replaces
; it at the next restart instead of stopping with an error.
Source: "{#StageDir}\{#AppExe}"; DestDir: "{app}"; Flags: ignoreversion overwritereadonly restartreplace
Source: "{#StageDir}\OfficeRescue.ps1"; DestDir: "{app}"; Flags: ignoreversion overwritereadonly restartreplace
Source: "{#StageDir}\LICENSE"; DestDir: "{app}"; Flags: ignoreversion overwritereadonly
Source: "{#StageDir}\art\splash.bmp"; Flags: dontcopy

[Tasks]
Name: "desktopicon"; Description: "{cm:DesktopIcon}"

[Icons]
Name: "{autoprograms}\{#AppName}"; Filename: "{app}\{#AppExe}"; WorkingDir: "{app}"; Comment: "Fix a stuck Microsoft Office install"; AppUserModelID: "pyzain.OfficeRescue"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; WorkingDir: "{app}"; Comment: "Fix a stuck Microsoft Office install"; AppUserModelID: "pyzain.OfficeRescue"; Tasks: desktopicon

[InstallDelete]
; Unticking the desktop icon box on an update removes the icon an earlier version put there.
Type: files; Name: "{autodesktop}\{#AppName}.lnk"; Tasks: not desktopicon

[Run]
; Setup runs with administrator rights, but an entry with postinstall starts its program with the ordinary rights
; the person had before the permission prompt, unless it says otherwise. OfficeRescue.exe asks Windows for
; administrator rights, so without runascurrentuser Windows refuses to start it (error 740, "requires elevation").
Filename: "{app}\{#AppExe}"; Description: "{cm:OpenNow}"; Flags: nowait postinstall skipifsilent runascurrentuser

[UninstallDelete]
Type: dirifempty; Name: "{app}"

[Code]
const
  KindFresh = 0;
  KindUpdate = 1;
  KindRepair = 2;
  KindReplaceNewer = 3;

var
  SplashForm: TForm;
  { What this setup finds on the PC: nothing, an older copy, the same version, or a newer copy. }
  SetupKind: Integer;
  OldVersion: String;

{ True when the command line has the given switch (case does not matter). }
function HasSwitch(const Name: String): Boolean;
var
  I: Integer;
begin
  Result := False;
  for I := 1 to ParamCount do
    if CompareText(ParamStr(I), Name) = 0 then
    begin
      Result := True;
      Exit;
    end;
end;

{ The version of OfficeRescue that is installed now, from the entry in Settings > Apps that the same AppId
  writes. Empty when there is none. }
function InstalledVersion: String;
var
  Key: String;
begin
  Result := '';
  Key := ExpandConstant('Software\Microsoft\Windows\CurrentVersion\Uninstall\{#SetupSetting("AppId")}_is1');
  if not RegQueryStringValue(HKA, Key, 'DisplayVersion', Result) then
    Result := '';
end;

{ Below zero when A is older than B, zero when they are the same, above zero when A is newer. }
function CompareVersions(const A, B: String): Integer;
var
  PackedA, PackedB: Int64;
begin
  if StrToVersion(A, PackedA) and StrToVersion(B, PackedB) then
    Result := ComparePackedVersion(PackedA, PackedB)
  else
    Result := CompareText(A, B);
end;

procedure DetectInstalledCopy;
var
  Order: Integer;
begin
  SetupKind := KindFresh;
  OldVersion := InstalledVersion;
  if OldVersion = '' then
    Exit;
  Order := CompareVersions(OldVersion, '{#AppVersion}');
  if Order < 0 then
    SetupKind := KindUpdate
  else if Order = 0 then
    SetupKind := KindRepair
  else
    SetupKind := KindReplaceNewer;
  Log('Found OfficeRescue ' + OldVersion + ' on this PC; this setup is {#AppVersion}.');
end;

{ The loading picture. It must never stop the installation, so any problem just skips it. }
procedure ShowSplash;
var
  Picture: TBitmapImage;
begin
  try
    ExtractTemporaryFile('splash.bmp');
    SplashForm := TForm.Create(nil);
    SplashForm.BorderStyle := bsNone;
    SplashForm.Position := poScreenCenter;
    SplashForm.ClientWidth := ScaleX(520);
    SplashForm.ClientHeight := ScaleY(300);
    Picture := TBitmapImage.Create(SplashForm);
    Picture.Parent := SplashForm;
    Picture.Align := alClient;
    Picture.Stretch := True;
    Picture.Bitmap.LoadFromFile(ExpandConstant('{tmp}\splash.bmp'));
    SplashForm.Show;
    SplashForm.Update;
    Sleep(1500);
  except
    Log('The loading picture was skipped: ' + GetExceptionMessage);
  end;
  if SplashForm <> nil then
  begin
    SplashForm.Free;
    SplashForm := nil;
  end;
end;

function InitializeSetup: Boolean;
var
  Silent: Boolean;
begin
  Result := True;
  Silent := HasSwitch('/SILENT') or HasSwitch('/VERYSILENT');
  DetectInstalledCopy;
  { Installing an older version over a newer one is allowed, but only after the person has said so. A silent
    setup does what it was told. }
  if (SetupKind = KindReplaceNewer) and not Silent then
    if MsgBox(FmtMessage(CustomMessage('NewerInstalled'), [OldVersion, '{#AppVersion}']), mbConfirmation, MB_YESNO or MB_DEFBUTTON2) = IDNO then
    begin
      Result := False;
      Exit;
    end;
  if not Silent then
    ShowSplash;
end;

{ One numbered line of the checklist: a bold number, and the text beside it. }
procedure AddStep(Page: TWizardPage; const Number, Text: String; var Top: Integer);
var
  Num, Msg: TNewStaticText;
begin
  Num := TNewStaticText.Create(Page);
  Num.Parent := Page.Surface;
  Num.Left := 0;
  Num.Top := Top;
  Num.Font.Style := [fsBold];
  Num.Font.Size := 10;
  Num.Caption := Number;
  Msg := TNewStaticText.Create(Page);
  Msg.Parent := Page.Surface;
  Msg.Left := ScaleX(24);
  Msg.Top := Top;
  Msg.Width := Page.SurfaceWidth - ScaleX(24);
  Msg.WordWrap := True;
  Msg.Font.Size := 10;
  Msg.Caption := Text;
  Msg.AutoSize := True;
  Top := Msg.Top + Msg.Height + ScaleY(9);
end;

procedure InitializeWizard;
var
  Page: TWizardPage;
  Note: TNewStaticText;
  Top: Integer;
begin
  Page := CreateCustomPage(wpWelcome, CustomMessage('BeforeTitle'), CustomMessage('BeforeSubtitle'));
  Top := ScaleY(4);
  AddStep(Page, '1', CustomMessage('Before1'), Top);
  AddStep(Page, '2', CustomMessage('Before2'), Top);
  AddStep(Page, '3', CustomMessage('Before3'), Top);
  AddStep(Page, '4', CustomMessage('Before4'), Top);
  AddStep(Page, '5', CustomMessage('Before5'), Top);
  Note := TNewStaticText.Create(Page);
  Note.Parent := Page.Surface;
  Note.Left := 0;
  Note.Top := Top + ScaleY(8);
  Note.Width := Page.SurfaceWidth;
  Note.WordWrap := True;
  Note.Caption := CustomMessage('BeforeNote');
  Note.AutoSize := True;

  { Over an existing copy the pages say what will really happen, so the person is not left wondering whether
    this adds a second copy or replaces the first. }
  case SetupKind of
    KindUpdate:
      begin
        WizardForm.Caption := CustomMessage('UpdateTitle');
        WizardForm.WelcomeLabel1.Caption := CustomMessage('UpdateTitle');
        WizardForm.WelcomeLabel2.Caption := FmtMessage(CustomMessage('UpdateText'), [OldVersion, '{#AppVersion}']);
      end;
    KindRepair:
      begin
        WizardForm.Caption := CustomMessage('RepairTitle');
        WizardForm.WelcomeLabel1.Caption := CustomMessage('RepairTitle');
        WizardForm.WelcomeLabel2.Caption := FmtMessage(CustomMessage('RepairText'), [OldVersion]);
      end;
    KindReplaceNewer:
      WizardForm.WelcomeLabel2.Caption := FmtMessage(CustomMessage('ReplaceText'), [OldVersion, '{#AppVersion}']);
  end;
end;

procedure CurPageChanged(CurPageID: Integer);
begin
  if CurPageID = wpReady then
  begin
    case SetupKind of
      KindUpdate:
        begin
          WizardForm.PageNameLabel.Caption := CustomMessage('UpdateReadyTitle');
          WizardForm.PageDescriptionLabel.Caption := FmtMessage(CustomMessage('UpdateReady'), [OldVersion, '{#AppVersion}']);
          WizardForm.ReadyLabel.Caption := CustomMessage('UpdateClick');
          WizardForm.NextButton.Caption := CustomMessage('ButtonUpdate');
        end;
      KindRepair:
        begin
          WizardForm.PageNameLabel.Caption := CustomMessage('RepairReadyTitle');
          WizardForm.PageDescriptionLabel.Caption := FmtMessage(CustomMessage('RepairReady'), [OldVersion]);
          WizardForm.ReadyLabel.Caption := CustomMessage('RepairClick');
          WizardForm.NextButton.Caption := CustomMessage('ButtonRepair');
        end;
      KindReplaceNewer:
        WizardForm.PageDescriptionLabel.Caption := FmtMessage(CustomMessage('ReplaceReady'), [OldVersion, '{#AppVersion}']);
    end;
  end
  else if CurPageID = wpFinished then
  begin
    case SetupKind of
      KindUpdate:
        WizardForm.FinishedHeadingLabel.Caption := CustomMessage('UpdateDone');
      KindRepair:
        WizardForm.FinishedHeadingLabel.Caption := CustomMessage('RepairDone');
    end;
  end;
end;

{ OfficeRescue keeps its logs and the tools it downloads in ProgramData. A run that was stopped halfway can
  leave a large download there, so offer to remove it. A silent uninstall keeps it. }
procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
var
  WorkDir: String;
begin
  if CurUninstallStep <> usPostUninstall then
    Exit;
  WorkDir := ExpandConstant('{commonappdata}\{#AppName}');
  if UninstallSilent or not DirExists(WorkDir) then
    Exit;
  if MsgBox(CustomMessage('RemoveWorkFiles'), mbConfirmation, MB_YESNO) = IDYES then
    DelTree(WorkDir, True, True, True);
end;
