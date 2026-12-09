@echo off
setlocal
chcp 65001 >nul
title PROTECTOR Studio - Kassa
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0launch_kassa.ps1"
if errorlevel 1 pause
endlocal
