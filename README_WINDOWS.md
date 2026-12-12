# 세곡사랑의교회 경비지출 자동화 (Windows 11 배포 및 설치 가이드)

Antigravity 앱 없이 **Windows 11 PC에서 단독 설치·실행**할 수 있는 패키지입니다.

---

## 1. 일반 사용자 배포용 단일 `.exe` 설치 파일 만들기 (관리자 1회 작업)
1. Windows 11 PC에서 이 폴더의 **`build_setup_exe.bat`**을 **더블클릭**합니다.
   - Inno Setup 6가 설치되어 있지 않으면 `winget`으로 자동 설치합니다.
2. 빌드가 완료되면 **`dist\SegokExpenseApp_Setup.exe`** 파일 1개가 생성되고 폴더가 자동으로 열립니다.
3. 일반 사용자에게는 생성된 **`SegokExpenseApp_Setup.exe` 파일 딱 1개만** 전달하면 됩니다!

---

## 2. 일반 사용자 설치 및 실행 방법
1. 전달받은 **`SegokExpenseApp_Setup.exe`**를 **더블클릭**합니다.
   - *(Windows Defender SmartScreen 경고가 뜨면 `추가 정보` → `실행` 클릭)*
2. 설치 마법사에서 **설치 위치** (기본 `C:\SegokExpenseApp`)와 **바탕화면 바로가기** 옵션을 선택합니다.
3. 설치 마지막 단계에서 **Python 3.10+ 확인 및 자동 설치**, 독립 실행 환경(`.venv`) 및 필수 패키지 설치가 자동으로 진행됩니다.
4. 설치 완료 후 **바탕화면** 또는 **시작 메뉴**의 **`세곡사랑의교회 경비지출`** 바로가기로 실행합니다.

### 프로그램 제거 방법
- **Windows 설정 → 앱 → 설치된 앱**에서 `세곡사랑의교회 경비지출`을 선택해 제거하거나, 시작 메뉴의 **`세곡사랑의교회 경비지출 제거`**를 실행합니다.
- *(제거 시 사용자의 `영수증` / `output` / `app\data` 폴더는 안전하게 보존됩니다.)*

---

## 3. 참고: `.exe` 빌드 없이 바로 설치/실행하는 방법
- **GUI 설치 마법사 바로 실행**: 이 폴더 전체를 유지한 상태에서 `install_windows.bat` 더블클릭
- **무설치 임시 실행**: `start_windows.bat` 더블클릭

## Windows 11 주요 동작 방식
- **영수증 OCR**: Windows 11 기본 내장 오프라인 한국어 OCR(`Windows.Media.Ocr`) 사용
- **엑셀 → PDF 변환**: 설치된 Microsoft Excel 백그라운드 자동 변환 (실패 시 IeumOffice / LibreOffice 폴백)
- **한글 폰트**: Windows 기본 `맑은 고딕(malgun.ttf)` 자동 적용
- **폴더 열기**: Windows 탐색기로 `영수증` 폴더 열기 지원
- **HEIC 이미지**: `pillow-heif`로 아이폰 영수증 사진 지원
