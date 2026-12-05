@echo off
setlocal
chcp 65001 >nul
title PROTECTOR Kassa - Приход и расчёт ЗП
cd /d "%~dp0"

REM Проверяем Python
where python >nul 2>nul
if errorlevel 1 (
    echo [x] Python не найден. Установите Python 3.10+ с python.org и отметьте "Add to PATH".
    pause
    exit /b 1
)

REM Виртуальное окружение
if not exist ".venv\Scripts\python.exe" (
    echo [i] Создаю виртуальное окружение...
    python -m venv .venv
)

set PY=.venv\Scripts\python.exe

REM Зависимости
"%PY%" -c "import streamlit, openpyxl, requests" >nul 2>nul
if errorlevel 1 (
    echo [i] Устанавливаю зависимости...
    "%PY%" -m pip install --upgrade pip >nul
    "%PY%" -m pip install -r requirements.txt
)

REM Запуск
echo [i] Запускаю PROTECTOR Kassa...

REM Проверяем, занят ли порт 8501
netstat -ano | findstr ":8501" >nul 2>nul
if errorlevel 1 (
    echo [i] Порт 8501 свободен, запускаю Streamlit...
    start "" http://localhost:8501
    "%PY%" -m streamlit run app.py --server.headless true --server.port 8501
) else (
    echo [i] Порт 8501 уже занят, открываю существующий сервер...
    start "" http://localhost:8501
)

endlocal