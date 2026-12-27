@echo off
chcp 65001 > nul
cd /d "%~dp0"

echo [1/3] Проверка и установка зависимостей для сборки...
python -m pip install --upgrade pip pyinstaller openpyxl tkinterdnd2
if errorlevel 1 (
    echo [ОШИБКА] Не удалось установить библиотеки Python.
    pause
    exit /b 1
)

echo.
echo [2/3] Сборка автономного приложения через PyInstaller...
if exist "build" rmdir /s /q "build"
if exist "dist" rmdir /s /q "dist"
python -m PyInstaller --clean --noconfirm FestivalRenamer.spec
if errorlevel 1 (
    echo [ОШИБКА] Сборка PyInstaller завершилась с ошибкой.
    pause
    exit /b 1
)

echo.
echo [3/3] Создание установочного файла через Inno Setup...
set "ISCC_PATH="
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "ISCC_PATH=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "ISCC_PATH=%ProgramFiles%\Inno Setup 6\ISCC.exe"
if exist "%LocalAppData%\Programs\Inno Setup 6\ISCC.exe" set "ISCC_PATH=%LocalAppData%\Programs\Inno Setup 6\ISCC.exe"

if "%ISCC_PATH%"=="" (
    echo [ВНИМАНИЕ] Компилятор Inno Setup 6 не найден на ПК.
    echo Автономная портативная версия готова в папке: dist\FestivalRenamer\FestivalRenamer.exe
    echo Чтобы собрать единый Setup.exe, установите Inno Setup 6 с официального сайта jrsoftware.org и запустите скрипт снова.
    pause
    exit /b 0
)

"%ISCC_PATH%" "installer.iss"
if errorlevel 1 (
    echo [ОШИБКА] Компиляция установщика Inno Setup не удалась.
    pause
    exit /b 1
)

echo.
echo [ГОТОВО] Установщик успешно создан: release\FestivalRenamer_Setup.exe
pause
