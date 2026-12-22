#define MyAppName "Storico Alberi in Cera"
#define MyAppVersion "0.1.0-beta"
#define MyAppPublisher "Mattioli S.p.A."
#define MyAppExeName "StoricoAlberiCera.exe"
[Setup]
AppId={{B1E4F6A2-72F8-4D0A-9C35-71D8C6D13A80}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\Mattioli\Storico Alberi in Cera
DefaultGroupName={#MyAppName}
OutputDir=installer_output
OutputBaseFilename=Setup_Storico_Alberi_Cera
ArchitecturesInstallIn64BitMode=x64
PrivilegesRequired=admin
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
UninstallDisplayIcon={app}\{#MyAppExeName}
[Files]
Source: "dist\StoricoAlberiCera\*"; DestDir: "{app}"; Flags: recursesubdirs ignoreversion
[Icons]
Name: "{autoprograms}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon
[Tasks]
Name: "desktopicon"; Description: "Crea collegamento sul desktop"; GroupDescription: "Collegamenti aggiuntivi:"
[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Avvia {#MyAppName}"; Flags: postinstall nowait skipifsilent
