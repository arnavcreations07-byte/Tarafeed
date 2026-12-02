@echo off
cd /d "%~dp0"
echo Installing required package (first time only)...
python -m pip install openpyxl >nul 2>&1 || py -m pip install openpyxl >nul 2>&1
start "" http://localhost:8000
python server.py || py server.py
pause
