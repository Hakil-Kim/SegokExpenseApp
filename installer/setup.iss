; 세곡사랑의교회 경비지출 자동화 - Inno Setup 6 설치 스크립트

#define MyAppName "세곡사랑의교회 경비지출"
#define MyAppVersion "1.0.0"
#define MyAppPublisher "세곡사랑의교회 유치부"
#define MyAppExeName "run_app.bat"

[Setup]
AppId={{8F5E3A21-6C4D-4B9E-9A72-12B6E4C80F11}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName=C:\SegokExpenseApp
DefaultGroupName={#MyAppName}
DisableDirPage=no
DisableProgramGroupPage=no
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
OutputDir=..\dist
OutputBaseFilename=SegokExpenseApp_Setup
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible

[Languages]
#ifdef USE_KOREAN
Name: "korean"; MessagesFile: "compiler:Languages\Korean.isl"
#else
Name: "english"; MessagesFile: "compiler:Default.isl"
#endif

[Tasks]
Name: "desktopicon"; Description: "바탕화면 바로가기 만들기"; GroupDescription: "추가 아이콘:"

[Dirs]
Name: "{app}\app\data"
Name: "{app}\app\uploads"
Name: "{app}\영수증"
Name: "{app}\output"
Name: "{app}\logs"
Name: "{app}\installer"

[Files]
; Python 백엔드 및 PowerShell 스크립트
Source: "..\app\__init__.py"; DestDir: "{app}\app"; Flags: ignoreversion
Source: "..\app\excel_gen.py"; DestDir: "{app}\app"; Flags: ignoreversion
Source: "..\app\ocr.py"; DestDir: "{app}\app"; Flags: ignoreversion
Source: "..\app\pdf_gen.py"; DestDir: "{app}\app"; Flags: ignoreversion
Source: "..\app\server.py"; DestDir: "{app}\app"; Flags: ignoreversion
Source: "..\app\updater.py"; DestDir: "{app}\app"; Flags: ignoreversion
Source: "..\app\win_ocr.ps1"; DestDir: "{app}\app"; Flags: ignoreversion
Source: "..\app\xlsx_to_pdf.ps1"; DestDir: "{app}\app"; Flags: ignoreversion

; 웹 프론트엔드 정적 파일
Source: "..\app\static\*"; DestDir: "{app}\app\static"; Flags: ignoreversion recursesubdirs createallsubdirs

; 기본 설정 및 엑셀 템플릿 (재설치 시 기존 사용자 파일 보존)
Source: "..\app\data\config.json"; DestDir: "{app}\app\data"; Flags: onlyifdoesntexist
Source: "..\*.xlsx"; DestDir: "{app}"; Excludes: "~$*"; Flags: onlyifdoesntexist

; 패키지 목록, 버전 정보, 실행기, 설치 후 Python/venv/IeumOffice 설정 스크립트
Source: "..\requirements.txt"; DestDir: "{app}"; Flags: ignoreversion
Source: "..\version.json"; DestDir: "{app}"; Flags: ignoreversion
Source: "run_app.bat"; DestDir: "{app}"; Flags: ignoreversion
Source: "run_app.ps1"; DestDir: "{app}\installer"; Flags: ignoreversion
Source: "post_install_setup.ps1"; DestDir: "{app}\installer"; Flags: ignoreversion

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"; IconFilename: "{sys}\shell32.dll"; IconIndex: 13
Name: "{group}\프로그램 제거"; Filename: "{uninstallexe}"; IconFilename: "{sys}\shell32.dll"; IconIndex: 131
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"; IconFilename: "{sys}\shell32.dll"; IconIndex: 13; Tasks: desktopicon

[Run]
; 1) Python 확인/자동 설치 + .venv 생성 + 패키지 설치
Filename: "powershell.exe"; Parameters: "-NoProfile -ExecutionPolicy Bypass -File ""{app}\installer\post_install_setup.ps1"" -InstallDir ""{app}"""; StatusMsg: "Python 확인 및 실행 환경(.venv)을 구성하는 중입니다... (최초 1회 약 1~2분 소요)"; Flags: waituntilterminated
; 2) 완료 화면에서 즉시 실행 옵션
Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"; Description: "{#MyAppName} 지금 실행"; Flags: nowait postinstall skipifsilent

[UninstallDelete]
; 제거 시 가상환경과 캐시만 정리하고, 사용자의 영수증/output/data는 안전하게 보존
Type: filesandordirs; Name: "{app}\.venv"
Type: filesandordirs; Name: "{app}\app\__pycache__"
