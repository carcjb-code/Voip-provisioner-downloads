#define MyAppName "VoIP Provisioner"
#define MyAppVersion "3.0.1"
#define MyAppPublisher "VoIP Provisioner"
#define MyAppExeName "VoIPProvisioner.exe"
#define MyShortcutIcon "VoIPProvisioner-Redondeado-v2.ico"
#ifndef MyOutputBase
#define MyOutputBase "VoIPProvisioner-Setup-Windows"
#endif

[Setup]
AppId={{B2C3D4E5-F6A7-8901-BCDE-F12345678901}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\{#MyAppName}
DefaultGroupName={#MyAppName}
OutputDir=installer_output
OutputBaseFilename={#MyOutputBase}
SetupIconFile=static\icono.ico
UninstallDisplayIcon={app}\{#MyAppExeName}
LicenseFile=LICENSE.txt
WizardStyle=modern
Compression=lzma2/ultra64
SolidCompression=yes
PrivilegesRequired=admin
ArchitecturesAllowed=x86 x64
ArchitecturesInstallIn64BitMode=x64
DisableProgramGroupPage=yes
CloseApplications=yes
RestartApplications=no
UsePreviousAppDir=yes
UsePreviousGroup=yes
Uninstallable=yes
VersionInfoCompany={#MyAppPublisher}
VersionInfoDescription=Instalador de VoIP Provisioner
VersionInfoProductName={#MyAppName}
VersionInfoProductVersion={#MyAppVersion}
VersionInfoProductTextVersion={#MyAppVersion}
VersionInfoTextVersion={#MyAppVersion}
VersionInfoCopyright=Copyright (C) 2026 VoIP Provisioner

[Languages]
Name: "spanish"; MessagesFile: "compiler:Languages\Spanish.isl"

[Tasks]
Name: "desktopicon"; Description: "Crear un acceso directo en el Escritorio"; GroupDescription: "Accesos directos:"; Flags: unchecked

[Files]
Source: "static\icono.ico"; DestDir: "{app}"; DestName: "{#MyShortcutIcon}"; Flags: ignoreversion
Source: "dist\VoIPProvisioner\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "README.txt"; DestDir: "{app}"; Flags: ignoreversion
Source: "WINDOWS_DESKTOP.md"; DestDir: "{app}"; Flags: ignoreversion
Source: "LICENSE.txt"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\{#MyShortcutIcon}"; IconIndex: 0
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; IconFilename: "{app}\{#MyShortcutIcon}"; IconIndex: 0; Check: WriteDesktopShortcut
Name: "{group}\Desinstalar {#MyAppName}"; Filename: "{uninstallexe}"

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "Iniciar {#MyAppName} ahora"; Flags: nowait postinstall skipifsilent

[UninstallRun]
Filename: "{sys}\taskkill.exe"; Parameters: "/IM {#MyAppExeName} /F"; Flags: runhidden

; No se abren puertos entrantes: la interfaz local utiliza exclusivamente 127.0.0.1.
; Los datos del usuario están en %APPDATA%\VoIP_Provisioner y no se eliminan aquí.

[Code]
function WriteDesktopShortcut: Boolean;
begin
  { Refresh a shortcut created by a previous installer, or create it when selected. }
  Result := WizardIsTaskSelected('desktopicon') or
    FileExists(ExpandConstant('{autodesktop}\{#MyAppName}.lnk'));
end;
