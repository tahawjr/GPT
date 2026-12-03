; BOM 整併分析 安裝程式 (Inno Setup 6)
; 編譯: ISCC.exe /DAppVersion=1.0.0 installer.iss   (需先以 PyInstaller 產生 dist\BOM整併分析)
; 安裝到使用者自己的 AppData, 不需要系統管理員權限

#ifndef AppVersion
  #define AppVersion "1.0.0"
#endif
#define AppName "BOM整併分析"
#define AppExe "BOM整併分析.exe"

[Setup]
AppId={{8E580A44-11C0-438B-B2CD-521BDF5D1C28}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
AppPublisher=Business Center 4
DefaultDirName={localappdata}\Programs\{#AppName}
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
DisableDirPage=auto
PrivilegesRequired=lowest
OutputDir=Output
OutputBaseFilename=BOM_Analyzer_Setup_{#AppVersion}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
UninstallDisplayIcon={app}\{#AppExe}
UninstallDisplayName={#AppName}
CloseApplications=yes

[Languages]
#if FileExists(AddBackslash(CompilerPath) + "Languages\ChineseTraditional.isl")
Name: "cht"; MessagesFile: "compiler:Languages\ChineseTraditional.isl"
#else
Name: "en"; MessagesFile: "compiler:Default.isl"
#endif

[Tasks]
Name: "desktopicon"; Description: "建立桌面捷徑"; GroupDescription: "捷徑:"

[Files]
Source: "dist\{#AppName}\*"; DestDir: "{app}"; Flags: recursesubdirs createallsubdirs ignoreversion
Source: "使用說明.txt"; DestDir: "{app}"; Flags: ignoreversion

[Dirs]
Name: "{userdocs}\{#AppName}\BOM"

[Icons]
Name: "{autoprograms}\{#AppName}\{#AppName}"; Filename: "{app}\{#AppExe}"; WorkingDir: "{userdocs}\{#AppName}"
Name: "{autoprograms}\{#AppName}\使用說明"; Filename: "{app}\使用說明.txt"
Name: "{autoprograms}\{#AppName}\BOM 資料夾"; Filename: "{userdocs}\{#AppName}\BOM"
Name: "{autoprograms}\{#AppName}\解除安裝 {#AppName}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; WorkingDir: "{userdocs}\{#AppName}"; Tasks: desktopicon

[Run]
Filename: "{app}\使用說明.txt"; Description: "開啟使用說明"; Flags: postinstall shellexec skipifsilent unchecked
Filename: "{app}\{#AppExe}"; Description: "立即執行 {#AppName}"; Flags: postinstall nowait skipifsilent

; 解除安裝時只移除程式本身, 不刪除使用者「文件\BOM整併分析」中的 BOM 與報表
