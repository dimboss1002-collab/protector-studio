@echo off
chcp 65001 >nul
title PROTECTOR Studio - START ALL
setlocal

set "BASE=%~dp0"
set "KASSA=%BASE%kassa_desktop"
set "BOT=%BASE%tg_bot"
set "VENV=%BASE%.venv"
set "VENV_K=%KASSA%\.venv"

echo ====================================
echo   PROTECTOR Studio - Launching...
echo ====================================
echo.

REM === 1. KASСА (Streamlit, port 8501) ===
echo [1/3] Kassa (Streamlit)...

REM Check if port 8501 is already in use
for /f "tokens=5" %%p in ('netstat -ano 2^>nul ^| findstr ":8501 "') do (
    echo [!] Port 8501 is busy. Kassa is already running.
    goto :kassa_done
)

REM Prepare virtual environment for kassa
if not exist "%VENV_K%\Scripts\activate.bat" (
    echo [i] Creating kassa venv...
    python -m venv "%VENV_K%"
    call "%VENV_K%\Scripts\activate.bat"
    pip install --upgrade pip -q
    pip install streamlit openpyxl pandas requests -q
)

start "PROTECTOR Kassa" cmd /k "cd /d "%KASSA%" && call .venv\Scripts\activate.bat && streamlit run app.py --server.port=8501 --server.headless=true"

REM Wait for Streamlit to boot, then open browser
timeout /t 4 /nobreak >nul
start "" http://localhost:8501

:kassa_done
echo [OK] Kassa: http://localhost:8501
echo.

REM === 2. TELEGRAM BOT (tg_calculator.py) ===
echo [2/3] Telegram bot...

REM Check if already running (more reliable via port or wmic)
for /f "tokens=5" %%p in ('netstat -ano 2^>nul ^| findstr "ESTABLISHED" ^| findstr "api.telegram.org"') do (
    echo [!] Telegram bot process detected. Skipping.
    goto :tg_done
)

REM Use root venv if exists, else try system python
if exist "%VENV%\Scripts\activate.bat" (
    start "PROTECTOR TG Bot" cmd /k "call "%VENV%\Scripts\activate.bat" && python "%BOT%\tg_calculator.py""
) else if exist "%VENV_K%\Scripts\activate.bat" (
    start "PROTECTOR TG Bot" cmd /k "cd /d "%BOT%" && call "%VENV_K%\Scripts\activate.bat" && python tg_calculator.py"
) else (
    start "PROTECTOR TG Bot" cmd /k "cd /d "%BOT%" && python tg_calculator.py"
)

:tg_done
echo [OK] Telegram bot started in separate window.
echo.

REM === 3. AVITO DAEMON (avito_daemon.py) ===
echo [3/3] Avito Daemon...

REM Check if already running
tasklist /fi "imagename eq python.exe" /fo csv 2>nul | findstr /i "avito_daemon" >nul
if not errorlevel 1 (
    echo [!] avito_daemon.py is already running. Skipping.
    goto :avito_done
)

if exist "%VENV%\Scripts\activate.bat" (
    start "PROTECTOR Avito Daemon" cmd /k "call "%VENV%\Scripts\activate.bat" && cd /d "%BASE%" && python avito_daemon.py"
) else if exist "%VENV_K%\Scripts\activate.bat" (
    start "PROTECTOR Avito Daemon" cmd /k "cd /d "%BASE%" && call "%VENV_K%\Scripts\activate.bat" && python avito_daemon.py"
) else (
    start "PROTECTOR Avito Daemon" cmd /k "cd /d "%BASE%" && python avito_daemon.py"
)

:avito_done
echo [OK] Avito daemon started in separate window.
echo.

echo ====================================
echo   All services started!
echo ====================================
echo   Kassa:        http://localhost:8501
echo   Telegram bot: see TG Bot window
echo   Avito daemon: see Avito window
echo.
echo   Three console windows opened.
echo   Close them or press Ctrl+C to stop.
echo ====================================
echo.
pause

endlocal
