@echo off
chcp 65001 >nul
title PROTECTOR Studio - START ALL
setlocal

set "BASE=%~dp0"
set "KASSA=%BASE%kassa_desktop"
set "VENV=%BASE%.venv"
set "VENV_K=%KASSA%\.venv"

echo ====================================
echo   PROTECTOR Studio - Launching...
echo ====================================
echo.

REM === 1. KASSA (FastAPI + uvicorn, port 8501) ===
echo [1/2] Kassa (FastAPI)...

REM Check if port 8501 is already in use
for /f "tokens=5" %%p in ('netstat -ano 2^>nul ^| findstr ":8501 "') do (
    echo [!] Port 8501 is busy. Kassa is already running.
    goto :kassa_done
)

REM Prepare virtual environment for kassa
if not exist "%VENV_K%\Scripts\python.exe" (
    echo [i] Creating kassa venv...
    python -m venv "%VENV_K%"
)
"%VENV_K%\Scripts\python.exe" -c "import fastapi,uvicorn" >nul 2>nul
if errorlevel 1 "%VENV_K%\Scripts\python.exe" -m pip install -r "%KASSA%\requirements.txt"

start "PROTECTOR Kassa" /D "%KASSA%" "%VENV_K%\Scripts\python.exe" -m uvicorn app:app --host 127.0.0.1 --port 8501

REM Wait for FastAPI to boot, then open browser
timeout /t 4 /nobreak >nul
start "" http://localhost:8501

:kassa_done
echo [OK] Kassa: http://localhost:8501
echo.

REM === 2. AVITO DAEMON (avito_daemon.py) ===
echo [2/2] Avito Daemon...

REM Check if already running
tasklist /fi "imagename eq python.exe" /fo csv 2>nul | findstr /i "avito_daemon" >nul
if not errorlevel 1 (
    echo [!] avito_daemon.py is already running. Skipping.
    goto :avito_done
)

if exist "%VENV%\Scripts\python.exe" (
    start "PROTECTOR Avito Daemon" cmd /k ""%VENV%\Scripts\python.exe" "%BASE%avito_daemon.py""
) else (
    echo [!] %VENV%\Scripts\python.exe not found - avito_daemon.py NOT started
)

:avito_done
echo [OK] Avito daemon started in separate window.
echo.

echo ====================================
echo   All services started!
echo ====================================
echo   Kassa:        http://localhost:8501
echo   Avito daemon: see Avito window
echo.
echo   Two console windows opened.
echo   Close them or press Ctrl+C to stop.
echo ====================================
echo.
pause

endlocal
