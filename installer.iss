; -----------------------------------------------------------------------------
;  Stepwise - installer script (Inno Setup 6, https://jrsoftware.org/isinfo.php)
;  build.bat compiles it automatically when Inno Setup is installed.
;  Manually:  ISCC.exe /DAppVersion=1.0.0 installer.iss
;
;  - Installs without admin rights (per user); with admin rights for all users
;  - Start menu entry, optional desktop shortcut
;  - .stepwise project files open in Stepwise on double-click
;  - If "stepwise-central.json" lies next to this file, it is installed as well
;    (organisation-wide defaults: colour, logo, style, export folder ...)
; -----------------------------------------------------------------------------

#ifndef AppVersion
  #define AppVersion "1.0.0"
#endif

[Setup]
AppId={{2BBDE563-9449-49F5-B39A-96EE0755A02A}
AppName=Stepwise
AppVersion={#AppVersion}
AppVerName=Stepwise {#AppVersion}
AppPublisher=Stepwise
DefaultDirName={autopf}\Stepwise
DefaultGroupName=Stepwise
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
OutputDir=dist
OutputBaseFilename=Stepwise-Setup-{#AppVersion}
SetupIconFile=icon.ico
UninstallDisplayIcon={app}\Stepwise.exe
UninstallDisplayName=Stepwise
ChangesAssociations=yes
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
CloseApplications=yes
VersionInfoVersion={#AppVersion}
VersionInfoDescription=Stepwise - record steps, get a guide

[Languages]
Name: "en"; MessagesFile: "compiler:Default.isl"
Name: "de"; MessagesFile: "compiler:Languages\German.isl"

[CustomMessages]
en.ProjectFile=Stepwise project
de.ProjectFile=Stepwise-Projekt
en.AssocTask=Open .stepwise projects with Stepwise
de.AssocTask=.stepwise-Projekte mit Stepwise öffnen

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked
Name: "assoc"; Description: "{cm:AssocTask}"

[Files]
Source: "dist\Stepwise\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "stepwise-central.json"; DestDir: "{app}"; Flags: skipifsourcedoesntexist onlyifdoesntexist uninsneveruninstall
Source: "LICENSE"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist

[Icons]
Name: "{autoprograms}\Stepwise"; Filename: "{app}\Stepwise.exe"
Name: "{autodesktop}\Stepwise"; Filename: "{app}\Stepwise.exe"; Tasks: desktopicon

[Registry]
Root: HKA; Subkey: "Software\Classes\.stepwise"; ValueType: string; ValueName: ""; ValueData: "Stepwise.Project"; Flags: uninsdeletevalue uninsdeletekeyifempty; Tasks: assoc
Root: HKA; Subkey: "Software\Classes\Stepwise.Project"; ValueType: string; ValueName: ""; ValueData: "{cm:ProjectFile}"; Flags: uninsdeletekey; Tasks: assoc
Root: HKA; Subkey: "Software\Classes\Stepwise.Project\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\Stepwise.exe,0"; Tasks: assoc
Root: HKA; Subkey: "Software\Classes\Stepwise.Project\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\Stepwise.exe"" ""%1"""; Tasks: assoc

[Run]
Filename: "{app}\Stepwise.exe"; Description: "{cm:LaunchProgram,Stepwise}"; Flags: nowait postinstall skipifsilent
