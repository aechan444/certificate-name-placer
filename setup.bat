@echo off
rem ------------------------------------------------------------------
rem  Certificate Name Placer - one-time setup
rem  Creates a private Python environment (.venv) and installs everything.
rem ------------------------------------------------------------------
setlocal
cd /d "%~dp0"
title Certificate Name Placer - Setup
echo.
echo  Setting up Certificate Name Placer...
echo.

set "PY="
py -3 --version >nul 2>nul
if not errorlevel 1 set "PY=py -3"
if defined PY goto have_python
python --version >nul 2>nul
if not errorlevel 1 set "PY=python"
if defined PY goto have_python
goto no_python

:have_python
%PY% --version
if exist ".venv\Scripts\python.exe" goto install
echo  Creating a private Python environment (one time only)...
%PY% -m venv .venv
if errorlevel 1 goto failed

:install
echo  Installing the required components (needs internet)...
".venv\Scripts\python.exe" -m pip install --upgrade pip --quiet
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto failed
echo.
echo  ==============================================================
echo   Setup complete!  Double-click  run.bat  to start the app.
echo  ==============================================================
echo.
pause
exit /b 0

:no_python
echo  Python is not installed on this computer.
echo.
echo  1. Download Python 3.10 or newer from https://www.python.org/downloads/
echo  2. During installation tick "Add python.exe to PATH".
echo  3. Run setup.bat again.
echo.
pause
exit /b 1

:failed
echo.
echo  Setup did not finish. Check your internet connection and run setup.bat again.
echo.
pause
exit /b 1
