; CropWat Auto-runner — ตัวติดตั้ง (Inno Setup 6) — v1.5.0
; build ผ่าน backend\build.bat (ส่ง /DAppVersion=x.y.z มาจาก backend\version.py)
;
; - ติดตั้งเฉพาะผู้ใช้คนนี้ ไม่ต้องใช้สิทธิ์ admin: %LOCALAPPDATA%\Programs\CropWat Auto-runner
; - ค่าตั้ง/log ไม่อยู่ในโฟลเดอร์โปรแกรม (อยู่ที่ %LOCALAPPDATA%\CropWatAutoRunner — ดู backend\app_paths.py)
;   ติดตั้งทับ/ถอนการติดตั้งแล้วค่าที่ตั้งไว้ยังอยู่
; - AppId ต้องตรงกับ INNO_APP_ID ใน backend\app_paths.py (ใช้หาโฟลเดอร์ที่ติดตั้งจาก registry)
; - ตัวอัปเดตในโปรแกรมรันไฟล์นี้แบบ /VERYSILENT หลังโปรแกรมปิดสนิท ขั้น [Run] เปิดโปรแกรมใหม่ให้เอง

#ifndef AppVersion
  #error ต้องส่ง /DAppVersion=x.y.z (ใช้ backend\build.bat)
#endif

#define AppName "CropWat Auto-runner"
#define AppExe "CropWatAutoRunner.exe"

[Setup]
AppId={{3BCBD881-DFDD-4C50-A523-045086680F0F}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} {#AppVersion}
AppPublisher={#AppName}
AppPublisherURL=https://github.com/phatwichpp-glitch/autoclickcropwat
AppSupportURL=https://github.com/phatwichpp-glitch/autoclickcropwat/releases
VersionInfoVersion={#AppVersion}
DefaultDirName={autopf}\{#AppName}
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir=..\backend\dist
OutputBaseFilename=CropWatAutoRunner-Setup
SetupIconFile=..\backend\assets\app.ico
UninstallDisplayIcon={app}\{#AppExe}
UninstallDisplayName={#AppName}
WizardStyle=modern
Compression=lzma2/max
SolidCompression=yes
CloseApplications=yes
RestartApplications=no

[Languages]
Name: "thai"; MessagesFile: "compiler:Languages\Thai.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[InstallDelete]
; ไฟล์ของเวอร์ชันก่อนที่เวอร์ชันนี้ไม่มีแล้ว ไม่ให้ค้างปนกัน
Type: filesandordirs; Name: "{app}\_internal"

[Files]
Source: "..\backend\dist\onedir\CropWatAutoRunner\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "CropWatAutoRunner.installed"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\{#AppName}"; Filename: "{app}\{#AppExe}"
Name: "{autodesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#AppExe}"; Description: "{cm:LaunchProgram,{#AppName}}"; Flags: nowait postinstall

[UninstallRun]
; ปิดโปรแกรมตัวที่ติดตั้งไว้ (เฉพาะตัวในโฟลเดอร์นี้ ไม่แตะ .exe แบบไฟล์เดียวที่อื่น) ก่อนลบไฟล์
Filename: "powershell.exe"; Parameters: "-NoProfile -NonInteractive -Command ""Get-Process CropWatAutoRunner -ErrorAction SilentlyContinue | Where-Object {{ $_.Path -like '{app}\*' } | Stop-Process -Force"""; Flags: runhidden; RunOnceId: "StopApp"
