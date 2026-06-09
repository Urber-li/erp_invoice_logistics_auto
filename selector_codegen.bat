@echo off
cd /d "%~dp0"

if not exist ".venv\Scripts\playwright.exe" (
  echo Please run install.bat first.
  pause
  exit /b 1
)

.venv\Scripts\playwright.exe codegen
pause
