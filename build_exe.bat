@echo off
rem ------------------------------------------------------------------
rem  Builds a single Windows program:  dist\Certificate Name Placer.exe
rem  The .exe runs on any Windows 10/11 PC without installing Python.
rem ------------------------------------------------------------------
setlocal
cd /d "%~dp0"
title Certificate Name Placer - Build .exe
if not exist ".venv\Scripts\python.exe" call setup.bat
if not exist ".venv\Scripts\python.exe" exit /b 1

echo Installing PyInstaller...
".venv\Scripts\python.exe" -m pip install --quiet "pyinstaller>=6.0"
if errorlevel 1 goto failed

echo Building the program (this takes a minute or two)...
".venv\Scripts\python.exe" -m PyInstaller --noconfirm --clean --onefile --windowed ^
    --name "Certificate Name Placer" ^
    --icon "assets\app_icon.ico" ^
    --add-data "assets;assets" ^
    --collect-data customtkinter ^
    main.py
if errorlevel 1 goto failed

echo.
echo  ==============================================================
echo   Done!  Your program is:  dist\Certificate Name Placer.exe
echo   Copy that one file to any Windows computer and double-click it.
echo  ==============================================================
echo.
pause
exit /b 0

:failed
echo.
echo  The build failed. Scroll up to see the error message.
pause
exit /b 1
