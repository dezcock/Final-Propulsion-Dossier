@echo off
REM Week 4 package launcher
REM 1. Checks that Python is installed and that the libraries are available.
REM 2. Rebuilds the dossier, the numbers, the figures and the preview.
REM 3. Opens the Week 4 preview (presentation and dossier) and the Week 3 software in your browser.

cd /d "%~dp0"

where python >nul 2>nul
if %errorlevel%==0 (set PY=python) else (
  where py >nul 2>nul
  if %errorlevel%==0 (set PY=py) else (
    echo Python 3 was not found. Install it from https://www.python.org and tick "Add Python to PATH".
    pause
    exit /b 1
  )
)

echo Checking required libraries (numpy, matplotlib, python-docx)...
%PY% -c "import numpy, matplotlib, docx" >nul 2>nul
if not %errorlevel%==0 (
  echo Installing missing libraries...
  %PY% -m pip install --quiet numpy matplotlib python-docx
  if not %errorlevel%==0 (
    echo Could not install the libraries. Check your internet connection and try again.
    pause
    exit /b 1
  )
)

echo.
echo ============================================================
echo  Rebuilding the Week 4 package...
echo ============================================================
%PY% run_week4.py
if not %errorlevel%==0 (
  echo The rebuild stopped with an error. Read the message above.
  pause
  exit /b 1
)

echo.
echo Opening the preview, the software and the dossier...
start "" "%~dp0week4_preview.html"
start "" "%~dp0week3.html"
start "" "%~dp0Week4_Final_Propulsion_Dossier.docx"

echo.
pause
