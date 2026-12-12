@echo off
cd /d "%~dp0"
echo [Current Dir] %CD%
if not exist "installer\build_setup.ps1" (
    echo [ERROR] installer\build_setup.ps1 not found.
    echo Please wait a few seconds for Google Drive sync and try again.
    pause
    exit /b 1
)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "installer\build_setup.ps1"
echo.
echo [Exit Code] %ERRORLEVEL%
pause
