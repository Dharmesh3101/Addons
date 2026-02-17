[Setup]
AppName=Addons v 2.0
AppVersion=2.2
AppPublisher=Manchu Uday
DefaultDirName={localappdata}\FileComparisonTool
DefaultGroupName=Addons v 2.0
OutputDir=D:\Converter\InstallerOutput
OutputBaseFilename=FileComparisonToolInstaller
Compression=lzma
SolidCompression=yes
DisableProgramGroupPage=yes
SetupIconFile=D:\Converter\favicon.ico
PrivilegesRequired=none
CloseApplications=yes
RestartApplications=no

[Files]
Source: "D:\Converter\bin\Release\net9.0-windows\win-x64\publish\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "D:\Converter\bin\Release\net9.0-windows\win-x64\publish\icons\*"; DestDir: "{app}\icons"; Flags: ignoreversion
Source: "D:\Converter\bin\Release\net9.0-windows\win-x64\publish\favicon.ico"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\Addons v 2.0"; Filename: "{app}\Converter.exe"; WorkingDir: "{app}"; IconFilename: "{app}\favicon.ico"
Name: "{userdesktop}\Addons v 2.0"; Filename: "{app}\Converter.exe"; WorkingDir: "{app}"; IconFilename: "{app}\favicon.ico"; Tasks: desktopicon

[Tasks]
Name: "desktopicon"; Description: "Create a &desktop shortcut"; GroupDescription: "Additional icons:"; Flags: checkedonce

[Run]
Filename: "{app}\Converter.exe"; Parameters: "--icononly"; Flags: nowait runhidden postinstall skipifsilent
Filename: "{app}\Converter.exe"; Description: "Launch Addons v 2.0"; Flags: nowait postinstall skipifsilent

[UninstallDelete]
Type: files; Name: "{userdesktop}\Addons v 2.0.lnk"
Type: files; Name: "{userdesktop}\Addons v2.0.lnk"
Type: files; Name: "{userdesktop}\Addons.lnk"
Type: files; Name: "{userdesktop}\Converter.lnk"
Type: files; Name: "{app}\.last_icon_day"
Type: filesandordirs; Name: "{app}\icons"
Type: filesandordirs; Name: "{app}"

[Code]
procedure CurStepChanged(CurStep: TSetupStep);
var
  DayStr: String;
  IconPath: String;
  ShortcutPath: String;
begin
  if CurStep = ssPostInstall then
  begin
    DayStr := GetDateTimeString('d', #0, #0);
    IconPath := ExpandConstant('{app}\icons\') + DayStr + '.ico';
    ShortcutPath := ExpandConstant('{userdesktop}\Addons v 2.0.lnk');

    if not FileExists(IconPath) then
      IconPath := ExpandConstant('{app}\favicon.ico');

    if FileExists(ShortcutPath) then
    begin
      DeleteFile(ShortcutPath);
      Sleep(500);
    end;

    CreateShellLink(
      ShortcutPath,
      'Addons v 2.0',
      ExpandConstant('{app}\Converter.exe'),
      '',
      ExpandConstant('{app}'),
      IconPath,
      0,
      SW_SHOWNORMAL
    );
  end;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
var
  RegistryKey: String;
  CacheDir: String;
  FindRec: TFindRec;
begin
  if CurUninstallStep = usUninstall then
  begin
    RegistryKey := 'SOFTWARE\Microsoft\Windows\CurrentVersion\Run';
    RegDeleteValue(HKEY_CURRENT_USER, RegistryKey, 'AddonsIconUpdater');

    CacheDir := ExpandConstant('{localappdata}\Microsoft\Windows\Explorer');
    if DirExists(CacheDir) then
    begin
      if FindFirst(CacheDir + '\iconcache_*.db', FindRec) then
      begin
        try
          repeat
            DeleteFile(CacheDir + '\' + FindRec.Name);
          until not FindNext(FindRec);
        finally
          FindClose(FindRec);
        end;
      end;
    end;

    if FileExists(ExpandConstant('{userdesktop}\Addons v 2.0.lnk')) then
      DeleteFile(ExpandConstant('{userdesktop}\Addons v 2.0.lnk'));

    if FileExists(ExpandConstant('{userdesktop}\Addons v2.0.lnk')) then
      DeleteFile(ExpandConstant('{userdesktop}\Addons v2.0.lnk'));

    if FileExists(ExpandConstant('{userdesktop}\Addons.lnk')) then
      DeleteFile(ExpandConstant('{userdesktop}\Addons.lnk'));

    if FileExists(ExpandConstant('{userdesktop}\Converter.lnk')) then
      DeleteFile(ExpandConstant('{userdesktop}\Converter.lnk'));

    if FileExists(ExpandConstant('{app}\.last_icon_day')) then
      DeleteFile(ExpandConstant('{app}\.last_icon_day'));
  end;
end;