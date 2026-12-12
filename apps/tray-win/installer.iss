; Inno Setup Script untuk Antigravity for Microsoft Office (Windows)
#define MyAppName "Antigravity for Microsoft Office"
#define MyAppVersion "1.0.0"
#define MyAppPublisher "Antigravity Office"
#define MyAppExeName "AntigravityOfficeTray.exe"

[Setup]
AppId={{E6A3C742-9C8B-4A3E-942C-6F357E1B1001}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={localappdata}\Programs\AntigravityOffice
DefaultGroupName={#MyAppName}
PrivilegesRequired=lowest
OutputDir=..\..\Output
OutputBaseFilename=AntigravityOfficeSetup-{#MyAppVersion}
Compression=lzma
SolidCompression=yes
WizardStyle=modern

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "autostart"; Description: "Jalankan Antigravity Office Tray otomatis saat Windows dimulai"; Flags: checkedonce

[Files]
Source: "..\..\package.json"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\..\node_modules\*"; DestDir: "{app}\node_modules"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\..\packages\shared\dist\*"; DestDir: "{app}\packages\shared\dist"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\..\packages\shared\package.json"; DestDir: "{app}\packages\shared"; Flags: ignoreversion
Source: "..\..\apps\bridge\dist\*"; DestDir: "{app}\apps\bridge\dist"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\..\apps\bridge\package.json"; DestDir: "{app}\apps\bridge"; Flags: ignoreversion
Source: "..\..\apps\addin\dist\*"; DestDir: "{app}\apps\addin\dist"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\..\apps\addin\manifest.xml"; DestDir: "{app}\apps\addin"; Flags: ignoreversion
Source: "*.ps1"; DestDir: "{app}\apps\tray-win"; Flags: ignoreversion
Source: "AntigravityOfficeTray.exe"; DestDir: "{app}\apps\tray-win"; Flags: ignoreversion
Source: "antigravity-office.ico"; DestDir: "{app}\apps\tray-win"; Flags: ignoreversion

[Icons]
Name: "{group}\Antigravity for Office"; Filename: "{app}\apps\tray-win\AntigravityOfficeTray.exe"; Parameters: "--root ""{app}"" --port 3791"; IconFilename: "{app}\apps\tray-win\antigravity-office.ico"
Name: "{userstartup}\Antigravity Office Tray"; Filename: "{app}\apps\tray-win\AntigravityOfficeTray.exe"; Parameters: "--root ""{app}"" --port 3791 --minimized"; IconFilename: "{app}\apps\tray-win\antigravity-office.ico"; Tasks: autostart

[Run]
Filename: "powershell.exe"; Parameters: "-NoProfile -ExecutionPolicy Bypass -File ""{app}\apps\tray-win\setup-windows.ps1"" -RootDir ""{app}"" -StartTray"; Flags: runhidden waituntilterminated; StatusMsg: "Menyiapkan sertifikat HTTPS lokal & mendaftarkan Add-in Office..."
