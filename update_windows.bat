@echo off
setlocal EnableExtensions
chcp 65001 >nul
cd /d "%~dp0"
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
title PROTECTOR - обновление

echo.
echo  PROTECTOR - удалённое обновление
echo  --------------------------------
echo.

if not exist ".venv\Scripts\python.exe" (
    echo [ОШИБКА] Сначала запустите start_windows.bat - он создаст окружение.
    pause
    exit /b 1
)

".venv\Scripts\python.exe" updater.py --apply
if errorlevel 1 (
    echo.
    echo [ОШИБКА] Обновление не установлено. Данные кассы не тронуты.
    pause
    exit /b 1
)

echo.
echo Готово. Закройте окно сервера и запустите start_windows.bat снова.
pause
exit /b 0
