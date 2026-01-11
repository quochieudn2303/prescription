@echo off
setlocal
cd /d "%~dp0"

if not exist ".venv\Scripts\python.exe" (
  echo Creating virtual environment with Python 3.8...
  py -3.8 -m venv .venv
)

echo Installing dependencies...
call .venv\Scripts\python.exe -m pip install --upgrade pip
call .venv\Scripts\python.exe -m pip install -r requirements.txt

echo.
echo App running at http://127.0.0.1:5000
echo Press Ctrl+C to stop the server.
echo.

call .venv\Scripts\python.exe backend.py
pause
