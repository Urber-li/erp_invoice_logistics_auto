@echo off
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
  call install.bat
  if errorlevel 1 exit /b 1
)

call .venv\Scripts\activate.bat
pip install -r requirements.txt

set PLAYWRIGHT_BROWSERS_PATH=0
python -m playwright install chromium

set DIST_ROOT=C:\ERPInvoiceLogisticsAuto_dist
set BUILD_ROOT=C:\ERPInvoiceLogisticsAuto_build

pyinstaller ^
  --noconfirm ^
  --clean ^
  --windowed ^
  --name ERPInvoiceLogisticsAuto ^
  --distpath "%DIST_ROOT%" ^
  --workpath "%BUILD_ROOT%" ^
  --paths src ^
  --collect-all playwright ^
  --hidden-import openpyxl.cell._writer ^
  gui_main.py

if errorlevel 1 (
  echo Build failed.
  pause
  exit /b 1
)

echo.
echo Build finished: %DIST_ROOT%\ERPInvoiceLogisticsAuto\ERPInvoiceLogisticsAuto.exe
pause
