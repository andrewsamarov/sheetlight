; Установщик Sheetlight для Windows (Inno Setup 6).
; Собирается после PyInstaller: ISCC.exe packaging\sheetlight.iss

#define AppName "Sheetlight"
#define AppVersion "0.1.1"
#define AppExe "Sheetlight.exe"

[Setup]
AppId={{8E2B1F5C-4C7A-4D3B-9E57-6E1D2B7A9C41}
AppName={#AppName}
AppVersion={#AppVersion}
AppPublisher=Andrey Samarov
DefaultDirName={autopf}\{#AppName}
DefaultGroupName={#AppName}
UninstallDisplayIcon={app}\{#AppExe}
OutputBaseFilename=Sheetlight-Setup
OutputDir={#SourcePath}\..\dist
Compression=lzma2/normal
SolidCompression=yes
WizardStyle=modern
ArchitecturesInstallIn64BitMode=x64compatible
ArchitecturesAllowed=x64compatible
PrivilegesRequired=lowest
DisableProgramGroupPage=yes

[Languages]
Name: "russian"; MessagesFile: "compiler:Languages\Russian.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; Flags: unchecked

[Files]
Source: "{#SourcePath}\..\dist\Sheetlight\*"; DestDir: "{app}"; Flags: recursesubdirs createallsubdirs ignoreversion

[Icons]
Name: "{autoprograms}\{#AppName}"; Filename: "{app}\{#AppExe}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#AppExe}"; Description: "{cm:LaunchProgram,{#AppName}}"; Flags: nowait postinstall skipifsilent
