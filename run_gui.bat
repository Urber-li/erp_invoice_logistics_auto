@echo off
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
  echo Please run install.bat first.
  pause
  exit /b 1
)

.venv\Scripts\python.exe gui_main.py

echo.
echo Program exited with code %errorlevel%.
pause
