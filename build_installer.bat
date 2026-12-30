echo.
echo [3/3] Создание установочного файла через Inno Setup...
set "ISCC_PATH="
for %%D in ("%ProgramFiles(x86)%" "%ProgramFiles%" "%LocalAppData%\Programs") do (
    if exist "%%~D\Inno Setup 6\ISCC.exe" set "ISCC_PATH=%%~D\Inno Setup 6\ISCC.exe"
    if exist "%%~D\Inno Setup 5\ISCC.exe" set "ISCC_PATH=%%~D\Inno Setup 5\ISCC.exe"
)
if "%ISCC_PATH%"=="" (
    for /f "delims=" %%I in ('where ISCC.exe 2^>nul') do set "ISCC_PATH=%%I"
)

if "%ISCC_PATH%"=="" (
    echo [ВНИМАНИЕ] Компилятор ISCC.exe не найден автоматически.
    echo Откройте файл installer.iss вручную в Inno Setup и нажмите Compile ^(Ctrl+F9^).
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
