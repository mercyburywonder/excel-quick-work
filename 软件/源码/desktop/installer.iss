; DataForge per-user installer. Build dist\DataForge first with desktop\build.ps1,
; then compile this file with Inno Setup 6 (ISCC.exe).
#define MyAppName "DataForge"
#define MyAppVersion "1.2.1"
#define MyAppPublisher "DataForge"
#define MyAppExeName "DataForge.exe"

[Setup]
AppId={{7F0C7E2A-9E1B-4A7A-9A4A-2B4C7E6D8F10}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={localappdata}\Programs\DataForge
DefaultGroupName=DataForge
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputDir=..\..\安装包
OutputBaseFilename=DataForge-Setup-{#MyAppVersion}
SetupIconFile=dataforge.ico
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
UninstallDisplayIcon={app}\{#MyAppExeName}

[Languages]
Name: "chinesesimp"; MessagesFile: "ChineseSimplified.isl"

[Tasks]
Name: "desktopicon"; Description: "创建桌面快捷方式"; GroupDescription: "附加任务："; Flags: unchecked

[Files]
Source: "..\dist\DataForge\*"; DestDir: "{app}"; Flags: recursesubdirs createallsubdirs ignoreversion

[Icons]
Name: "{autoprograms}\DataForge"; Filename: "{app}\{#MyAppExeName}"
Name: "{autodesktop}\DataForge"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "启动 DataForge"; Flags: nowait postinstall skipifsilent
