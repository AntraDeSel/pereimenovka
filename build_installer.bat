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
for %%D in ("%ProgramFiles(x86)%" "%ProgramFiles%" "%LocalAppData%\Programs") do (
    if exist "%%~D\Inno Setup 7\ISCC.exe" set "ISCC_PATH=%%~D\Inno Setup 7\ISCC.exe"
    if exist "%%~D\Inno Setup 6\ISCC.exe" set "ISCC_PATH=%%~D\Inno Setup 6\ISCC.exe"
    if exist "%%~D\Inno Setup 5\ISCC.exe" set "ISCC_PATH=%%~D\Inno Setup 5\ISCC.exe"
)
if "%ISCC_PATH%"=="" (
    for /f "delims=" %%I in ('where ISCC.exe 2^>nul') do set "ISCC_PATH=%%I"
)

if "%ISCC_PATH%"=="" (
    echo [ВНИМАНИЕ] Компилятор Inno Setup не найден на ПК.
    echo Автономная портативная версия готова в папке: dist\FestivalRenamer\FestivalRenamer.exe
    echo Вы также можете открыть файл installer.iss в Inno Setup Compiler и нажать Compile ^(Ctrl+F9^).
    pause
    exit /b 0
)

echo Используется компилятор: "%ISCC_PATH%"
"%ISCC_PATH%" "installer.iss"
if errorlevel 1 (
    echo [ОШИБКА] Компиляция установщика Inno Setup не удалась.
    pause
    exit /b 1
)

echo.
echo [ГОТОВО] Установщик успешно создан: release\FestivalRenamer_Setup.exe
pause
