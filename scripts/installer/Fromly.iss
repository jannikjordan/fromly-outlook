; Fromly for Outlook per-user installer. Built by Build-Installer.ps1, which passes
; /DAppVersion (YYYY.MM.N), /DTag (file name suffix), /DDllPath (absolute) and /O (output dir).
; The registry work is done by Install.ps1, so the logic exists only once.

#ifndef AppVersion
  #error Pass /DAppVersion=<version>
#endif
#ifndef Tag
  #error Pass /DTag=<tag>
#endif
#ifndef DllPath
  #error Pass /DDllPath=<path to Fromly.dll>
#endif

[Setup]
; Never change AppId: it ties upgrades and the uninstall entry to older installs.
AppId={{5B0E3C52-9F1A-4D7E-8B26-3A6C1F4E9D80}
AppName=Fromly for Outlook
AppVersion={#AppVersion}
VersionInfoVersion={#AppVersion}.0
DefaultDirName={autopf}\Fromly
DisableDirPage=yes
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
CloseApplications=yes
OutputBaseFilename=Fromly-Setup-{#Tag}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern

[Languages]
Name: "en"; MessagesFile: "compiler:Default.isl"
Name: "cs"; MessagesFile: "compiler:Languages\Czech.isl"
Name: "da"; MessagesFile: "compiler:Languages\Danish.isl"
Name: "fr"; MessagesFile: "compiler:Languages\French.isl"
Name: "de"; MessagesFile: "compiler:Languages\German.isl"
Name: "it"; MessagesFile: "compiler:Languages\Italian.isl"
Name: "pl"; MessagesFile: "compiler:Languages\Polish.isl"
Name: "pt"; MessagesFile: "compiler:Languages\Portuguese.isl"
Name: "es"; MessagesFile: "compiler:Languages\Spanish.isl"
Name: "sv"; MessagesFile: "compiler:Languages\Swedish.isl"

[Files]
Source: "{#DllPath}"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\Install.ps1"; DestDir: "{app}"; Flags: ignoreversion

; A folder left by a manual install (Install.ps1 install) predates setup, so Inno would not
; remove it on its own.
[UninstallDelete]
Type: dirifempty; Name: "{app}"

; Install.ps1 writes these keys. If its unregister step fails on uninstall, Inno removes them
; anyway, so Outlook is not left loading a class whose DLL is gone. Values must match Install.ps1.
[Registry]
Root: HKCU; Subkey: "Software\Microsoft\Office\Outlook\Addins\Fromly.Connect"; Flags: uninsdeletekey dontcreatekey
Root: HKCU64; Subkey: "Software\Classes\Fromly.Connect"; Flags: uninsdeletekey dontcreatekey; Check: IsWin64
Root: HKCU64; Subkey: "Software\Classes\CLSID\{{DA7AF085-808F-4F67-A2E9-26DB9DD36609}"; Flags: uninsdeletekey dontcreatekey; Check: IsWin64
Root: HKCU32; Subkey: "Software\Classes\Fromly.Connect"; Flags: uninsdeletekey dontcreatekey
Root: HKCU32; Subkey: "Software\Classes\CLSID\{{DA7AF085-808F-4F67-A2E9-26DB9DD36609}"; Flags: uninsdeletekey dontcreatekey

[Code]
function OutlookRunning: Boolean;
var
  Locator, Service: Variant;
begin
  try
    Locator := CreateOleObject('WbemScripting.SWbemLocator');
    Service := Locator.ConnectServer('.', 'root\CIMV2');
    Result := Service.ExecQuery('SELECT ProcessId FROM Win32_Process WHERE Name = ''OUTLOOK.EXE''').Count > 0;
  except
    // Without WMI there is nothing to check; Outlook then just loads the add-in on its next start.
    Result := False;
  end;
end;

// Retry/Cancel until Outlook is closed. Under /SUPPRESSMSGBOXES the box answers Cancel, so
// unattended runs fail instead of hanging.
function OutlookClosed: Boolean;
begin
  Result := True;
  while OutlookRunning do
    if SuppressibleMsgBox('Outlook is running. Close it, then click Retry.', mbError, MB_RETRYCANCEL, IDCANCEL) = IDCANCEL then
    begin
      Result := False;
      Exit;
    end;
end;

var
  RegisterFailed: Boolean;

// Quiet is for best-effort calls whose failure must not add a second message box.
function RunInstallScript(const Verb: String; Quiet: Boolean): Boolean;
var
  ResultCode: Integer;
begin
  Result := Exec('powershell.exe',
    '-NoProfile -ExecutionPolicy Bypass -File "' + ExpandConstant('{app}\Install.ps1') + '" ' + Verb,
    '', SW_HIDE, ewWaitUntilTerminated, ResultCode) and (ResultCode = 0);
  if not Result and not Quiet then
    SuppressibleMsgBox('Install.ps1 ' + Verb + ' failed.' + #13#10 + 'Setup log: ' + ExpandConstant('{log}') + #13#10 +
      '(empty if setup was not started with /LOG)', mbError, MB_OK, IDOK);
end;

function InitializeSetup: Boolean;
begin
  Result := OutlookClosed;
end;

function InitializeUninstall: Boolean;
begin
  Result := OutlookClosed;
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
    if not RunInstallScript('register', False) then
    begin
      // Abort has no effect in ssPostInstall, so roll back by hand and report through the exit code.
      RegisterFailed := True;
      RunInstallScript('unregister', True);
    end;
end;

function GetCustomSetupExitCode: Integer;
begin
  if RegisterFailed then
    Result := 1
  else
    Result := 0;
end;

// Settings, log and diagnostics reports hold mailbox names and addresses. Ask before deleting
// them; silent uninstalls keep them, so a reinstall by IT does not lose the user's choice.
procedure RemoveUserData;
begin
  if UninstallSilent then
    Exit;
  if MsgBox('Also delete your Fromly settings, log and diagnostics reports?' + #13#10 +
      ExpandConstant('{userappdata}\Fromly') + #13#10 + ExpandConstant('{localappdata}\Fromly'),
      mbConfirmation, MB_YESNO or MB_DEFBUTTON2) = IDYES then
  begin
    DelTree(ExpandConstant('{userappdata}\Fromly'), True, True, True);
    DelTree(ExpandConstant('{localappdata}\Fromly'), True, True, True);
  end;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if CurUninstallStep = usUninstall then
    RunInstallScript('unregister', False);
  if CurUninstallStep = usPostUninstall then
    RemoveUserData;
end;
