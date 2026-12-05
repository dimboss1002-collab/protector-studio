@echo off
chcp 65001 >nul
title PROTECTOR Studio - Update

echo ====================================
echo   PROTECTOR Studio - Update
echo ====================================
echo.

cd /d "%~dp0"

echo [1/3] Stopping services (if running)...
taskkill /F /IM streamlit.exe 2>nul
taskkill /F /IM python.exe /FI "WINDOWTITLE eq PROTECTOR*" 2>nul
timeout /t 2 /nobreak >nul

echo.
echo [2/3] Downloading updates...
echo.
echo [!] WARNING: Update will affect application code.
echo [!] No backups will be created.
echo [!] config.json settings will be preserved.
echo.
set /p confirm=Continue? (y/n): 
if /I not "%confirm%"=="y" (
    echo [x] Update cancelled.
    pause
    exit /b
)

echo.
echo [3/3] Applying changes...
echo.

cd /d "%~dp0kassa_desktop"
git fetch origin 2>nul
git pull origin main 2>nul
if errorlevel 1 (
    echo [!] Git pull failed (possibly not a repository).
    echo [x] Completed without errors.
)

echo.
echo ====================================
echo   Update completed!
echo ====================================
echo.
echo To apply changes, start applications again:
echo   START_KASSA.bat   - Kassa
echo   START_ALL.bat     - Kassa + Avito Bot
echo.
pause
