@echo off
cd /d "%~dp0"
REM Compila la aplicacion en un .exe portable (carpeta dist\)
python -m pip install -r requirements-dev.txt
if errorlevel 1 (
    echo Error al instalar las dependencias.
    pause
    exit /b 1
)
python -m PyInstaller --noconfirm --clean --workpath "%TEMP%\pyi_comite" ComitePolicial.spec
if errorlevel 1 (
    echo Error al compilar con PyInstaller.
    pause
    exit /b 1
)
copy /Y .env.example dist\.env
if not exist dist\output mkdir dist\output
if not exist dist\plantillas mkdir dist\plantillas
copy /Y plantillas\plantilla_comite.pptx dist\plantillas\
if exist assets\*.ico (
    if not exist dist\assets mkdir dist\assets
    copy /Y assets\*.ico dist\assets\ >nul
)
REM Refresca la cache de iconos del Explorador de Windows para dist\ComitePolicial.exe
ie4uinit.exe -show >nul 2>&1
ie4uinit.exe -ClearIconCache >nul 2>&1
python -c "import ctypes, os; exe = os.path.abspath(r'dist\ComitePolicial.exe'); ctypes.windll.shell32.SHChangeNotify(0x00002000, 0x0005, ctypes.c_wchar_p(exe), None); ctypes.windll.shell32.SHChangeNotify(0x08000000, 0x0000, None, None)" >nul 2>&1
echo.
echo Listo: dist\ComitePolicial.exe  (editar dist\.env para configurar)
pause
