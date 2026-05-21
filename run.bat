@echo off
setlocal EnableExtensions
title Bank Summary

REM Work from the folder containing this script.
cd /d "%~dp0"

REM Locate Python.
set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY where python >nul 2>nul && set "PY=python"

if not defined PY (
  echo.
  echo Python 3 was not found on your PATH.
  echo Install Python 3.9 or newer from https://www.python.org/downloads/
  echo and tick "Add python.exe to PATH" during installation.
  echo.
  pause
  exit /b 1
)

REM Create the virtual environment on first run.
if not exist ".venv\Scripts\python.exe" (
  echo Creating virtual environment...
  %PY% -m venv .venv
  if errorlevel 1 (
    echo Failed to create virtual environment.
    pause
    exit /b 1
  )
)

REM Install / refresh dependencies.
echo Installing dependencies (first run only takes a minute)...
".venv\Scripts\python.exe" -m pip install --upgrade pip >nul
".venv\Scripts\python.exe" -m pip install -q -r requirements.txt
if errorlevel 1 (
  echo Failed to install dependencies.
  pause
  exit /b 1
)

echo.
echo Starting Bank Summary. A browser tab will open shortly.
echo Press Ctrl+C in this window to stop the server.
echo.

".venv\Scripts\python.exe" app.py

pause
endlocal
