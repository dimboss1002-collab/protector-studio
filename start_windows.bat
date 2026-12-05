@echo off
setlocal EnableExtensions EnableDelayedExpansion
chcp 65001 >nul
cd /d "%~dp0"
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
set "PIP_DISABLE_PIP_VERSION_CHECK=1"
title PROTECTOR - студия дисков

echo.
echo  PROTECTOR - студия реставрации дисков и бережного шиномонтажа
echo  -----------------------------------------------------------------
echo.

if not exist ".venv\Scripts\python.exe" (
    echo [1/3] Создаю виртуальное окружение...
    where py >nul 2>nul
    if not errorlevel 1 (
        py -3 -m venv .venv
    ) else (
        python -m venv .venv
    )
    if errorlevel 1 goto :no_python
) else (
    echo [1/3] Виртуальное окружение найдено.
)

".venv\Scripts\python.exe" -c "import streamlit, openai, openpyxl, requests" >nul 2>nul
if errorlevel 1 (
    echo [2/3] Устанавливаю зависимости, это займёт минуту...
    ".venv\Scripts\python.exe" -m pip install --upgrade pip
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt
    if errorlevel 1 goto :install_error
) else (
    echo [2/3] Зависимости уже установлены.
)

echo [3/3] Запускаю панель: http://127.0.0.1:8501
echo      Это окно - сервер приложения. Закройте его, чтобы остановить.
echo.
start "" "http://127.0.0.1:8501"
".venv\Scripts\python.exe" -m streamlit run app.py --server.address 127.0.0.1 --server.port 8501 --server.headless true
if errorlevel 1 goto :run_error
exit /b 0

:no_python
echo.
echo [ОШИБКА] Python не найден. Установите Python 3.10+ с python.org
echo          и при установке включите "Add Python to PATH".
pause
exit /b 1

:install_error
echo.
echo [ОШИБКА] Не удалось установить зависимости. Проверьте интернет и запустите файл снова.
pause
exit /b 1

:run_error
echo.
echo [ОШИБКА] Панель завершилась с ошибкой. Текст ошибки выше.
pause
exit /b 1
