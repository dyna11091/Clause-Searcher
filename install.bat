@echo off
setlocal
cd /d "%~dp0"

set "ANACONDA_PY=D:\Software\Anaconda\python.exe"
if not exist "%ANACONDA_PY%" (
  echo Anaconda Python was not found: %ANACONDA_PY%
  echo Please edit ANACONDA_PY in install.bat, or add python to PATH.
  pause
  exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
  "%ANACONDA_PY%" -m venv .venv
  if errorlevel 1 (
    echo Failed to create virtual environment.
    pause
    exit /b 1
  )
)

".venv\Scripts\python.exe" -m pip install --upgrade pip
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 (
  echo Failed to install dependencies.
  pause
  exit /b 1
)

echo Installation completed. You can double-click run.bat to start the app.
pause
