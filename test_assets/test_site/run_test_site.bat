@echo off
cd /d "%~dp0"

set PYTHON_EXE=..\..\.venv\Scripts\python.exe
if not exist "%PYTHON_EXE%" set PYTHON_EXE=python

echo Test site URL: http://127.0.0.1:8765
echo Press Ctrl+C to stop this server.
"%PYTHON_EXE%" -m http.server 8765 --bind 127.0.0.1
