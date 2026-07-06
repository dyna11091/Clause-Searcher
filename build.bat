@echo off
setlocal
cd /d "%~dp0"

set "PYTHON=%~dp0.venv\Scripts\python.exe"
if not exist "%PYTHON%" (
  echo Local virtual environment was not found. Run install.bat first.
  pause
  exit /b 1
)

"%PYTHON%" -m PyInstaller --version >nul 2>nul
if errorlevel 1 (
  "%PYTHON%" -m pip install pyinstaller
  if errorlevel 1 (
    echo Failed to install PyInstaller.
    pause
    exit /b 1
  )
)

taskkill /f /im clause-searcher.exe >nul 2>nul
if exist "dist\clause-searcher.exe" del /f /q "dist\clause-searcher.exe"

"%PYTHON%" -m PyInstaller ^
  --noconsole ^
  --onefile ^
  --clean ^
  --name "clause-searcher" ^
  app.py

if errorlevel 1 (
  echo Build failed.
  pause
  exit /b 1
)

echo Build completed: dist\clause-searcher.exe
pause
