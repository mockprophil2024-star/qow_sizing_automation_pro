; QOW Sizing Automation Pro - Inno Setup 6 script (compiled by build_installer.bat)
; build_installer.bat passes /DX64 for 64-bit Python builds and /DWIN7 or /DWIN10 to match the Python version.
#define AppName "QOW Sizing Automation Pro"
#define AppExe  "QOWSizingAutomationPro.exe"
#define AppVer  "1.3"

[Setup]
AppId={{6E2B9C14-7A55-4D3E-9F08-5A1C0B7D2E41}
AppName={#AppName}
AppVersion={#AppVer}
AppVerName={#AppName} {#AppVer}
AppPublisher=QOW
AppCopyright=QOW
VersionInfoVersion={#AppVer}.0.0
VersionInfoDescription={#AppName} Setup
DefaultDirName={autopf}\{#AppName}
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
OutputDir=Output
OutputBaseFilename=QOWSizingAutomationPro_Setup
UninstallDisplayIcon={app}\{#AppExe}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
; works fully offline: nothing is downloaded during setup. A running copy of the app is closed for the update.
CloseApplications=yes
RestartApplications=no
; no admin rights needed - installs for the current user unless the user picks "all users"
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
#if defined(WIN7)
MinVersion=6.1sp1
#elif defined(WIN10)
MinVersion=10.0
#else
MinVersion=6.3
#endif
#ifdef X64
ArchitecturesAllowed=x64
ArchitecturesInstallIn64BitMode=x64
#endif

[Tasks]
Name: "desktopicon"; Description: "Create a &desktop shortcut"; GroupDescription: "Shortcuts:"

[Files]
Source: "dist\QOWSizingAutomationPro\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{autoprograms}\{#AppName}"; Filename: "{app}\{#AppExe}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#AppExe}"; Description: "Launch {#AppName}"; Flags: nowait postinstall skipifsilent
