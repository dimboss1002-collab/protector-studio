@echo off
setlocal
chcp 65001 >nul
title PROTECTOR Studio - Avito
cd /d "%~dp0"
set "AVITO_PYTHON=%~dp0.venv\Scripts\python.exe"
if not exist "%AVITO_PYTHON%" (
    echo ERROR: Create the project .venv and install requirements.txt first.
    pause
    exit /b 1
)
REM avito_daemon.py holds the OS lock for its entire lifetime.
"%AVITO_PYTHON%" "%~dp0avito_daemon.py"
if errorlevel 1 pause
endlocal
