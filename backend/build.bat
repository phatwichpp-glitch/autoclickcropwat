@echo off
REM build.bat - build CropWat Auto-runner (no console window)
REM run from inside backend/  ("cd backend" then "build.bat")
REM
REM v1.5.0 builds 3 files in backend\dist\:
REM   CropWatAutoRunner-Setup.exe  installer (main download, Inno Setup 6 required)
REM   CropWatAutoRunner.exe        single-file exe - still attached to each Release so the
REM                                updater of v1.4.x (which looks for this name) can move over
REM   onedir\CropWatAutoRunner\    folder build that the installer packs

setlocal
set PYI_ARGS=--noconfirm --noconsole --name CropWatAutoRunner ^
    --icon assets\app.ico ^
    --add-data "..\frontend;frontend" ^
    --add-data "assets;assets" ^
    --hidden-import pywinauto ^
    --hidden-import pywinauto.backend ^
    --hidden-import win32timezone ^
    --hidden-import win32com ^
    --hidden-import win32ui ^
    --hidden-import comtypes ^
    --hidden-import comtypes.stream ^
    --hidden-import docx ^
    --hidden-import cropwat_options ^
    --hidden-import system_capacity ^
    --hidden-import app_paths ^
    --hidden-import pystray ^
    --hidden-import pystray._win32 ^
    --collect-all webview ^
    --collect-all pythonnet ^
    --collect-all clr_loader ^
    --hidden-import uvicorn.lifespan.on ^
    --hidden-import uvicorn.protocols.http.auto ^
    --hidden-import uvicorn.protocols.websockets.auto ^
    --hidden-import uvicorn.loops.auto

echo === 1/3 single-file exe ===
.venv\Scripts\pyinstaller.exe --onefile %PYI_ARGS% launcher.py || goto :fail

echo === 2/3 folder build for the installer ===
.venv\Scripts\pyinstaller.exe --onedir --distpath dist\onedir %PYI_ARGS% launcher.py || goto :fail

echo === 3/3 installer ===
for /f %%v in ('.venv\Scripts\python.exe -c "from version import APP_VERSION; print(APP_VERSION)"') do set APPVER=%%v
set ISCC=%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe
if not exist "%ISCC%" set ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe
if not exist "%ISCC%" (
    echo Inno Setup 6 not found - install with: winget install JRSoftware.InnoSetup
    goto :fail
)
"%ISCC%" /Q /DAppVersion=%APPVER% ..\installer\CropWatAutoRunner.iss || goto :fail

echo.
echo done - v%APPVER%
echo   backend\dist\CropWatAutoRunner-Setup.exe
echo   backend\dist\CropWatAutoRunner.exe
exit /b 0

:fail
echo.
echo BUILD FAILED
exit /b 1
