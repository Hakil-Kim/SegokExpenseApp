@echo off
cd /d "%~dp0"
if not exist "installer\run_app.ps1" (
    echo [ERROR] installer\run_app.ps1 not found in: %CD%
    pause
    exit /b 1
)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "installer\run_app.ps1"
if errorlevel 1 pause
