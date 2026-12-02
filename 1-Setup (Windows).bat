@echo off
REM XProGuard Bulk Email - one-time setup. Double-click once.
cd /d "%~dp0"
title XProGuard Bulk Email - Setup
echo.
echo  === XProGuard Bulk Email: setup ===
echo.
where py >nul 2>nul && (set PY=py -3) || (where python >nul 2>nul && (set PY=python) || (set PY=))
if "%PY%"=="" (
  echo  Python is not installed.
  echo  1. Install Python 3.10 or newer from https://www.python.org/downloads/
  echo  2. During install, TICK "Add python.exe to PATH".
  echo  3. Then double-click this setup file again.
  start https://www.python.org/downloads/
  pause
  exit /b 1
)
echo  Creating private Python environment (.venv) ...
%PY% -m venv .venv || (echo  Could not create .venv & pause & exit /b 1)
echo  Installing requirements (2-3 minutes the first time) ...
".venv\Scripts\python.exe" -m pip install --upgrade pip >nul
".venv\Scripts\python.exe" -m pip install -r requirements.txt || (echo  Install failed. Check internet and try again. & pause & exit /b 1)
echo.
echo  Setup done. From now on just double-click "2-Start (Windows).bat".
echo.
pause
