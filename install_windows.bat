@echo off
chcp 65001 >nul
setlocal

cd /d "%~dp0"

echo ==================================================
echo  세곡사랑의교회 경비지출 자동화 설치 마법사 시작
echo ==================================================

powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0installer\install_gui.ps1" -SourceDir "%~dp0"
if errorlevel 1 (
    echo.
    echo [오류] 설치 마법사 실행 중 문제가 발생했습니다.
    pause
)
