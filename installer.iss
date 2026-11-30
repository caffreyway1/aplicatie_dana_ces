; Installer Windows pentru Certificate CES -> Excel (se construieste automat, vezi .github/workflows)
#define AppName "Certificate CES - Excel"
#define AppVer "1.0"

[Setup]
AppId={{6B0C3E2A-4C1F-4C8E-9A51-2F1D9C0E7A11}
AppName={#AppName}
AppVersion={#AppVer}
AppPublisher=Certificate CES
DefaultDirName={localappdata}\Programs\CertificateCES
DefaultGroupName={#AppName}
PrivilegesRequired=lowest
OutputDir=Output
OutputBaseFilename=CertificateCES_Setup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
UninstallDisplayIcon={app}\CertificateCES.exe

[Languages]
; traducerea romana nu face parte din pachetul oficial Inno Setup - folosim engleza pentru ferestrele installer-ului
Name: "en"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "Scurtătură pe Desktop"; GroupDescription: "Scurtături:"

[Files]
Source: "dist\CertificateCES\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\CertificateCES.exe"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\CertificateCES.exe"; Tasks: desktopicon

[Run]
Filename: "{app}\CertificateCES.exe"; Description: "Pornește aplicația"; Flags: nowait postinstall skipifsilent
