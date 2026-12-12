@echo off
chcp 65001 >nul
setlocal EnableDelayedExpansion

cd /d "%~dp0"

set "PORT=8765"
set "URL=http://127.0.0.1:%PORT%"
set "VENV_DIR=%LOCALAPPDATA%\SegokExpenseApp_Win\venv"
set "PYTHON_EXE="

echo ==================================================
echo  세곡사랑의교회 유치부 경비지출 자동화 웹 앱 (Windows)
echo ==================================================

REM 1. Python 3 확인 (py 런처 우선, 없으면 python 명령)
where py >nul 2>&1
if %errorlevel%==0 (
    py -3 --version >nul 2>&1
    if !errorlevel!==0 (
        set "PY_CMD=py -3"
    )
)

if not defined PY_CMD (
    where python >nul 2>&1
    if !errorlevel!==0 (
        python --version >nul 2>&1
        if !errorlevel!==0 (
            set "PY_CMD=python"
        )
    )
)

if not defined PY_CMD (
    echo.
    echo [오류] Python 3가 설치되어 있지 않습니다.
    echo 아래 주소에서 Python 3.11 이상을 설치해 주세요.
    echo   https://www.python.org/downloads/
    echo *(설치 첫 화면 하단의 "Add python.exe to PATH" 를 꼭 체크하세요!)*
    echo.
    pause
    exit /b 1
)

REM 2. Google Drive 동기화 충돌 방지를 위해 로컬 PC(%LOCALAPPDATA%)에 가상환경 생성
if not exist "%VENV_DIR%\Scripts\python.exe" (
    echo [초기 설정] Windows 전용 실행 환경을 생성하는 중입니다...
    %PY_CMD% -m venv "%VENV_DIR%"
    if errorlevel 1 (
        echo [오류] 가상환경 생성에 실패했습니다.
        pause
        exit /b 1
    )
)

set "VENV_PY=%VENV_DIR%\Scripts\python.exe"

REM 3. 필수 패키지 설치 확인
"%VENV_PY%" -c "import fastapi, uvicorn, openpyxl, PIL, pypdf" >nul 2>&1
if errorlevel 1 (
    echo [초기 설정] 필수 패키지를 설치하는 중입니다... (최초 1회, 약 1분 소요)
    "%VENV_PY%" -m pip install --upgrade pip >nul 2>&1
    "%VENV_PY%" -m pip install -r "%~dp0requirements.txt"
    if errorlevel 1 (
        echo [오류] 패키지 설치에 실패했습니다. 인터넷 연결을 확인해 주세요.
        pause
        exit /b 1
    )
)

echo.
echo  주소: %URL%
echo  종료하려면 이 창을 닫거나 Ctrl+C 를 누르세요.
echo ==================================================
echo.

REM 4. 2초 후 기본 브라우저 자동 열기
start "" /b cmd /c "timeout /t 2 /nobreak >nul && start %URL%"

REM 5. FastAPI 로컬 서버 실행
"%VENV_PY%" -m uvicorn app.server:app --host 127.0.0.1 --port %PORT%

if errorlevel 1 (
    echo.
    echo [오류] 서버 실행 중 문제가 발생했습니다. 위 메시지를 확인해 주세요.
    pause
)
