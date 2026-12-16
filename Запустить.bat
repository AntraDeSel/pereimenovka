@echo off
chcp 65001 > nul
cd /d "%~dp0"

if exist ".venv\Scripts\python.exe" (
    set "PY_EXE=.venv\Scripts\python.exe"
) else if exist "venv\Scripts\python.exe" (
    set "PY_EXE=venv\Scripts\python.exe"
) else (
    set "PY_EXE=python"
)

"%PY_EXE%" -c "import tkinterdnd2, openpyxl" 2>nul
if errorlevel 1 (
    echo [ИНФО] Установка необходимых библиотек...
    "%PY_EXE%" -m pip install tkinterdnd2 openpyxl
)

"%PY_EXE%" "main.py"

if errorlevel 1 (
    echo.
    echo [ОШИБКА ЗАПУСКА] Проверьте текст ошибки выше.
    pause
)
