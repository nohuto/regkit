#define AppId "4678f42c-c6a2-4df9-bc2a-dddbd2613045"
#define AppName "RegKit"
#define AppExeName "regkit.exe"
#ifndef Arch
  #define Arch "x64"
#endif
#if Arch == "x86"
  #define BuildDir "..\\build\\x86-release\\Release"
#else
  #define BuildDir "..\\build\\x64-release\\Release"
#endif
#define AppVersion GetFileVersionString(AddBackslash(BuildDir) + AppExeName)

[Setup]
AppId={#AppId}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
AppPublisher=nohuto
AppPublisherURL=https://github.com/nohuto/regkit
AppSupportURL=https://discord.noverse.dev
AppUpdatesURL=https://github.com/nohuto/regkit/releases
VersionInfoVersion={#AppVersion}
AppCopyright=(C) 2026 nohuto
DefaultDirName={code:GetDefaultDir}
DisableProgramGroupPage=yes
LicenseFile=..\LICENSE
SetupIconFile=..\assets\icons\regkit.ico
UninstallDisplayName={#AppName}
UninstallDisplayIcon={app}\{#AppExeName}
; custom images avoid the dark default
WizardSmallImageFile=images\small-*.png
WizardImageFile=images\large-*.png
WizardSmallImageFileDynamicDark=images\small-*.png
WizardImageFileDynamicDark=images\large-*.png
SolidCompression=yes
ChangesAssociations=yes
ChangesEnvironment=yes
#if Arch == "x64"
ArchitecturesAllowed=x64os
ArchitecturesInstallIn64BitMode=x64os
#endif
PrivilegesRequiredOverridesAllowed=dialog
WizardStyle=modern dynamic
RestartApplications=no
OutputDir=..\build\dist
OutputBaseFilename=RegKit-Setup-{#AppVersion}-{#Arch}

[Messages]
PrivilegesRequiredOverrideTitle=Install Mode
PrivilegesRequiredOverrideText1=Install %1 for:
PrivilegesRequiredOverrideAllUsersRecommended=&All users
PrivilegesRequiredOverrideCurrentUser=&Only me

[Types]
Name: "full"; Description: "Full installation"
Name: "minimal"; Description: "Minimal installation"
Name: "custom"; Description: "Custom installation"; Flags: iscustom

[Components]
Name: "main"; Description: "RegKit"; Types: full minimal custom; Flags: fixed
Name: "icons"; Description: "Classic toolbar icon set"; Types: full
Name: "comments"; Description: "Default comments"; Types: full
Name: "traces"; Description: "Trace files for the Trace menu"; Types: full
Name: "bitfields"; Description: "Bitfield definitions"; Types: full
Name: "defaults"; Description: "Registry exports for the Default menu"; Types: full
Name: "lang"; Description: "Languages"
Name: "lang\de"; Description: "Deutsch"; Types: full; Check: SystemLanguage(7)
Name: "lang\de_other"; Description: "Deutsch"; Check: not SystemLanguage(7)
Name: "lang\fr"; Description: "Français"; Types: full; Check: SystemLanguage(12)
Name: "lang\fr_other"; Description: "Français"; Check: not SystemLanguage(12)
Name: "lang\ru"; Description: "Русский"; Types: full; Check: SystemLanguage(25)
Name: "lang\ru_other"; Description: "Русский"; Check: not SystemLanguage(25)
Name: "lang\es"; Description: "Español"; Types: full; Check: SystemLanguage(10)
Name: "lang\es_other"; Description: "Español"; Check: not SystemLanguage(10)
Name: "lang\it"; Description: "Italiano"; Types: full; Check: SystemLanguage(16)
Name: "lang\it_other"; Description: "Italiano"; Check: not SystemLanguage(16)
Name: "lang\ja"; Description: "日本語"; Types: full; Check: SystemLanguage(17)
Name: "lang\ja_other"; Description: "日本語"; Check: not SystemLanguage(17)
Name: "lang\pt_BR"; Description: "Português (Brasil)"; Types: full; Check: SystemLanguage(22)
Name: "lang\pt_BR_other"; Description: "Português (Brasil)"; Check: not SystemLanguage(22)
Name: "lang\zh_CN"; Description: "简体中文"; Types: full; Check: SystemLanguage(4)
Name: "lang\zh_CN_other"; Description: "简体中文"; Check: not SystemLanguage(4)
Name: "lang\ko"; Description: "한국어"; Types: full; Check: SystemLanguage(18)
Name: "lang\ko_other"; Description: "한국어"; Check: not SystemLanguage(18)

[Tasks]
Name: "startmenu"; Description: "Start menu shortcut"; GroupDescription: "Shortcuts:"; Flags: checkedonce
Name: "desktopicon"; Description: "Desktop shortcut"; GroupDescription: "Shortcuts:"; Flags: checkedonce
Name: "replace_regedit"; Description: "Replace RegEdit"; GroupDescription: "Integration:"; Check: IsAdminInstallMode
Name: "edit_context_menu"; Description: "Add ""Edit"" context menu"; GroupDescription: "Integration:"; Flags: checkedonce
Name: "add_path"; Description: "Add to PATH"; GroupDescription: "Integration:"; Flags: unchecked
Name: "auto_updates"; Description: "Check for updates automatically"; GroupDescription: "Options:"; Check: not IsUpgrade
Name: "simple_mode"; Description: "Enable simple mode (RegEdit layout)"; GroupDescription: "Options:"; Flags: unchecked; Check: not IsUpgrade

[Files]
Source: "{#BuildDir}\offreg.dll"; DestDir: "{app}"; Flags: ignoreversion; Components: main
Source: "..\redist\pcre2\LICENCE.md"; DestDir: "{app}\licences"; DestName: "PCRE2-LICENCE.md"; Components: main
Source: "{#BuildDir}\assets\icons\classic\*"; DestDir: "{app}\assets\icons\classic"; Components: icons
Source: "{#BuildDir}\assets\comments\*"; DestDir: "{app}\assets\comments"; Flags: recursesubdirs; Components: comments
Source: "{#BuildDir}\assets\records\*"; DestDir: "{app}\assets\records"; Flags: recursesubdirs; Components: traces
Source: "{#BuildDir}\assets\bitfields\*"; DestDir: "{app}\assets\bitfields"; Flags: recursesubdirs; Components: bitfields
Source: "{#BuildDir}\assets\lang\de.po"; DestDir: "{app}\assets\lang"; Components: lang\de lang\de_other
Source: "{#BuildDir}\assets\lang\fr.po"; DestDir: "{app}\assets\lang"; Components: lang\fr lang\fr_other
Source: "{#BuildDir}\assets\lang\ru.po"; DestDir: "{app}\assets\lang"; Components: lang\ru lang\ru_other
Source: "{#BuildDir}\assets\lang\es.po"; DestDir: "{app}\assets\lang"; Components: lang\es lang\es_other
Source: "{#BuildDir}\assets\lang\it.po"; DestDir: "{app}\assets\lang"; Components: lang\it lang\it_other
Source: "{#BuildDir}\assets\lang\ja.po"; DestDir: "{app}\assets\lang"; Components: lang\ja lang\ja_other
Source: "{#BuildDir}\assets\lang\pt-BR.po"; DestDir: "{app}\assets\lang"; Components: lang\pt_BR lang\pt_BR_other
Source: "{#BuildDir}\assets\lang\zh-CN.po"; DestDir: "{app}\assets\lang"; Components: lang\zh_CN lang\zh_CN_other
Source: "{#BuildDir}\assets\lang\ko.po"; DestDir: "{app}\assets\lang"; Components: lang\ko lang\ko_other
Source: "{#BuildDir}\assets\defaults\*"; DestDir: "{app}\assets\defaults"; Flags: recursesubdirs; Components: defaults
Source: "{#BuildDir}\{#AppExeName}"; DestDir: "{app}"; Flags: ignoreversion; Components: main

[InstallDelete]
Type: files; Name: "{app}\is-*.tmp"

[Icons]
Name: "{autoprograms}\RegKit"; Filename: "{app}\{#AppExeName}"; Tasks: startmenu
Name: "{autodesktop}\RegKit"; Filename: "{app}\{#AppExeName}"; Tasks: desktopicon

[Registry]
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExeName}"; Flags: uninsdeletekey
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExeName}\SupportedTypes"; ValueType: string; ValueName: ".reg"; ValueData: ""
Root: HKA; Subkey: "Software\Classes\Applications\{#AppExeName}\shell\open\command"; ValueType: string; ValueData: """{app}\{#AppExeName}"" ""%1"""

[Code]
function SystemLanguage(PrimaryLanguage: Integer): Boolean;
begin
  Result := (GetUILanguage and $3FF) = PrimaryLanguage;
end;

function ConfirmOverride: Boolean;
begin
  Result := False;
  if not WizardSilent then
    Result := MsgBox('RegEdit already has a Debugger entry owned by another program.'#13#10#13#10'Override the existing entry?', mbConfirmation, MB_OKCANCEL or MB_DEFBUTTON2) = IDOK;
end;

procedure InstallRegEditReplacement;
var
  ResultCode: Integer;
begin
  if not WizardIsTaskSelected('replace_regedit') then
    Exit;
  if not Exec(ExpandConstant('{app}\{#AppExeName}'), '--install-regedit-replacement', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
    ResultCode := 1;
  if ResultCode = 2 then begin
    if not ConfirmOverride then
      Exit;
    if not Exec(ExpandConstant('{app}\{#AppExeName}'), '--install-regedit-replacement --override', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
      ResultCode := 1;
  end;
  if ResultCode <> 0 then
    SuppressibleMsgBox('RegEdit replacement couldn''t be installed. Non administrators may be able to modify the install folder.', mbError, MB_OK, IDOK);
end;

procedure RemoveRegEditReplacement;
var
  ResultCode: Integer;
begin
  if not Exec(ExpandConstant('{app}\{#AppExeName}'), '--uninstall-regedit-replacement', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) or (ResultCode <> 0) then begin
    RaiseException('RegEdit replacement couldn''t be removed. Uninstallation was stopped to avoid leaving RegEdit redirected to a deleted file.');
  end;
end;

function EnvironmentKey: String;
begin
  if IsAdminInstallMode then
    Result := 'SYSTEM\CurrentControlSet\Control\Session Manager\Environment'
  else
    Result := 'Environment';
end;

procedure AddToPath;
var
  Paths, App: String;
begin
  if not WizardIsTaskSelected('add_path') then
    Exit;
  App := ExpandConstant('{app}');
  if not RegQueryStringValue(HKA, EnvironmentKey, 'Path', Paths) and RegValueExists(HKA, EnvironmentKey, 'Path') then begin
    SuppressibleMsgBox('RegKit couldn''t be added to PATH.', mbError, MB_OK, IDOK);
    Exit;
  end;
  if (Pos(';' + Uppercase(App) + ';', ';' + Uppercase(Paths) + ';') > 0) or (Pos(';' + Uppercase(App) + '\;', ';' + Uppercase(Paths) + ';') > 0) then
    Exit;
  if (Paths <> '') and (Copy(Paths, Length(Paths), 1) <> ';') then
    Paths := Paths + ';';
  if not RegWriteExpandStringValue(HKA, EnvironmentKey, 'Path', Paths + App) then
    SuppressibleMsgBox('RegKit couldn''t be added to PATH.', mbError, MB_OK, IDOK);
end;

procedure RemoveFromPath;
var
  Paths, App: String;
begin
  if not RegQueryStringValue(HKA, EnvironmentKey, 'Path', Paths) then
    Exit;
  App := ExpandConstant('{app}');
  Paths := ';' + Paths + ';';
  if StringChangeEx(Paths, ';' + App + ';', ';', True) + StringChangeEx(Paths, ';' + App + '\;', ';', True) > 0 then
    RegWriteExpandStringValue(HKA, EnvironmentKey, 'Path', Copy(Paths, 2, Length(Paths) - 2));
end;

const
  UninstallKey = 'Software\Microsoft\Windows\CurrentVersion\Uninstall\{#AppId}_is1';

var
  Upgrade: Boolean;
  AppPath: String;
  SourceProcess: THandle;
  SourceExited: Boolean;

function OpenProcess(Access: Cardinal; Inherit: Boolean; Pid: Cardinal): THandle;
  external 'OpenProcess@kernel32.dll stdcall';
function GetProcessTimes(Handle: THandle; var Created, Exited, Kernel, User: Int64): Boolean;
  external 'GetProcessTimes@kernel32.dll stdcall';
function WaitForSingleObject(Handle: THandle; Timeout: Cardinal): Cardinal;
  external 'WaitForSingleObject@kernel32.dll stdcall';
function CloseHandle(Handle: THandle): Boolean;
  external 'CloseHandle@kernel32.dll stdcall';

procedure RemoveEmptyUninstallLogs;
var
  Folder: String;
  Find: TFindRec;
begin
  Folder := AddBackslash(ExpandConstant('{app}'));
  if not FindFirst(Folder + 'unins???.dat', Find) then
    Exit;
  try
    repeat
      if (Find.SizeHigh = 0) and (Find.SizeLow = 0) and
         (Pos(Find.Name[6], '0123456789') > 0) and (Pos(Find.Name[7], '0123456789') > 0) and
         (Pos(Find.Name[8], '0123456789') > 0) then begin
        Log('removing empty uninstall log ' + Find.Name);
        DeleteFile(Folder + Find.Name);
      end;
    until not FindNext(Find);
  finally
    FindClose(Find);
  end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssInstall then begin
    if (SourceProcess <> 0) or SourceExited then
      AppPath := ExpandConstant('{app}');
    RemoveEmptyUninstallLogs;
  end;
  if CurStep = ssPostInstall then begin
    InstallRegEditReplacement;
    AddToPath;
  end;
end;

procedure DeinitializeSetup;
var
  ResultCode: Integer;
  Args, DataDir: String;
begin
  if SourceProcess <> 0 then begin
    SourceExited := WaitForSingleObject(SourceProcess, 0) = 0;
    CloseHandle(SourceProcess);
  end;
  if (AppPath = '') or not SourceExited then
    Exit;
  Args := '--restore-session --restart-user --restart-from-pid ' + ExpandConstant('{param:FROMPID|0}') +
    ' --restart-from-time ' + ExpandConstant('{param:FROMTIME|0}') + ' --user-sid "' + ExpandConstant('{param:USERSID|}') + '"';
  DataDir := ExpandConstant('{param:DATA|}');
  if DataDir <> '' then
    Args := Args + ' --data-dir "' + DataDir + '"';
  ExecAsOriginalUser(AddBackslash(AppPath) + '{#AppExeName}', Args, '', SW_SHOWNORMAL, ewNoWait, ResultCode);
end;

function DataFolder: String;
begin
  Result := ExpandConstant('{localappdata}\Noverse\RegKit');
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if CurUninstallStep = usUninstall then begin
    RemoveRegEditReplacement;
    RemoveFromPath;
  end;
  if CurUninstallStep <> usPostUninstall then
    Exit;
  if not RemoveDir(DataFolder) and DirExists(DataFolder) and not UninstallSilent then
    if MsgBox('Also remove RegKit''s data? This deletes your settings, favorites, theme presets, custom icons and history.', mbConfirmation, MB_YESNO or MB_DEFBUTTON2) = IDYES then
      DelTree(DataFolder, True, True, True);
  RemoveDir(ExpandConstant('{localappdata}\Noverse'));
end;

function InitializeSetup: Boolean;
var
  Installed: String;
  InstalledVersion, ThisVersion: Int64;
  Expected, Created, Exited, Kernel, User: Int64;
begin
  Result := True;
  if WizardSilent and (ExpandConstant('{param:RELAUNCH|0}') = '1') then begin
    Expected := StrToInt64Def(ExpandConstant('{param:FROMTIME|0}'), 0);
    if Expected > 0 then
      SourceProcess := OpenProcess($00101000, False, StrToIntDef(ExpandConstant('{param:FROMPID|0}'), 0));
    if SourceProcess <> 0 then begin
      if not GetProcessTimes(SourceProcess, Created, Exited, Kernel, User) then
        Created := 0;
      if Created <> Expected then begin
        SourceExited := Created <> 0;
        CloseHandle(SourceProcess);
        SourceProcess := 0;
      end;
    end;
    RegQueryStringValue(HKA, UninstallKey, 'Inno Setup: App Path', AppPath);
  end;
  Upgrade := RegQueryStringValue(HKA, UninstallKey, 'DisplayVersion', Installed);
  if not Upgrade then
    Exit;
  if StrToVersion(Installed, InstalledVersion) and StrToVersion('{#AppVersion}', ThisVersion) then
    if ComparePackedVersion(InstalledVersion, ThisVersion) <= 0 then
      Exit;
  Log('refused: installed version ' + Installed + ' is newer than {#AppVersion} or unreadable');
  if not WizardSilent then
    MsgBox('RegKit ' + Installed + ' is already installed. This setup installs the older version {#AppVersion} and stops.', mbError, MB_OK);
  Result := False;
end;

function IsUpgrade: Boolean;
begin
  Result := Upgrade;
end;

function TaskValue(Task: String): String;
begin
  if WizardIsTaskSelected(Task) then
    Result := '1'
  else
    Result := '0';
end;

function GetDefaultDir(Param: String): String;
begin
  if IsAdminInstallMode then begin
    Result := ExpandConstant('{autopf}\Noverse\RegKit');
  end else begin
    Result := DataFolder;
  end;
end;

[Run]
Filename: "{app}\{#AppExeName}"; Parameters: "--install-edit-context-menu"; Flags: runhidden runasoriginaluser; Tasks: edit_context_menu
Filename: "{app}\{#AppExeName}"; Parameters: "--setting auto_check_updates={code:TaskValue|auto_updates} --setting view_simple_mode={code:TaskValue|simple_mode}"; Flags: runhidden runasoriginaluser; Check: not IsUpgrade
Filename: "{app}\{#AppExeName}"; Description: "Open RegKit"; Flags: nowait postinstall skipifsilent

[UninstallRun]
Filename: "{app}\{#AppExeName}"; Parameters: "--uninstall-edit-context-menu"; RunOnceId: "RemoveEditContextMenu"; Flags: runhidden

[UninstallDelete]
Type: files; Name: "{app}\is-*.tmp"
Type: dirifempty; Name: "{app}"
Type: dirifempty; Name: "{autopf}\Noverse"
