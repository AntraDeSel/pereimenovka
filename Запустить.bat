@echo off
chcp 65001 > nul
cd /d "%~dp0"

python "main.py"

if errorlevel 1 (
    echo.
    echo [ОШИБКА ЗАПУСКА] Проверьте текст ошибки выше.
    pause
)
