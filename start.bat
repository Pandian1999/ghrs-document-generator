@echo off
setlocal
cd /d "%~dp0"
if not exist .venv\Scripts\python.exe (
  echo First run setup.bat, then start the application again.
  pause
  exit /b 1
)
.venv\Scripts\python.exe -m hr_app
pause
