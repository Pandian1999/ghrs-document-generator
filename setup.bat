@echo off
setlocal
cd /d "%~dp0"
where py >nul 2>nul
if errorlevel 1 (
  echo Python 3 is required. Install it from python.org and enable the Python launcher.
  pause
  exit /b 1
)
py -3 -m venv .venv
if errorlevel 1 goto failed
.venv\Scripts\python.exe -m pip install --upgrade pip
if errorlevel 1 goto failed
.venv\Scripts\python.exe -m pip install -r requirements.txt
if errorlevel 1 goto failed
.venv\Scripts\python.exe setup_local.py
if errorlevel 1 goto failed
echo.
echo Setup finished. Read instance\first-login.txt, then double-click start.bat.
pause
exit /b 0
:failed
echo Setup did not finish. Check the message above and try again.
pause
exit /b 1
