@echo off
setlocal
cd /d "%~dp0"

set "VENV_PY=%~dp0.venv\Scripts\python.exe"
if exist "%VENV_PY%" (
  "%VENV_PY%" app.py
  exit /b %ERRORLEVEL%
)

set "ANACONDA_PY=D:\Software\Anaconda\python.exe"
if exist "%ANACONDA_PY%" (
  "%ANACONDA_PY%" app.py
  exit /b %ERRORLEVEL%
)

python app.py
