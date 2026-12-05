@echo off
chcp 65001 >nul
title PROTECTOR Kassa

echo ====================================
echo   PROTECTOR Kassa - Starting
echo ====================================
echo.

cd /d "%~dp0kassa_desktop"

if not exist ".venv\Scripts\activate.bat" (
    echo [!] Virtual environment not found.
    echo [!] Creating .venv and installing dependencies...
    python -m venv .venv
    call .venv\Scripts\activate.bat
    pip install --upgrade pip
    pip install streamlit openpyxl pandas requests
) else (
    call .venv\Scripts\activate.bat
)

echo.
echo [OK] Starting Streamlit Kassa...
echo.

start /B streamlit run app.py --server.port=8501 --server.headless=true

echo.
echo ====================================
echo   Kassa started!
echo   URL: http://localhost:8501
echo ====================================
echo.
echo Close this window to stop the app.
pause
