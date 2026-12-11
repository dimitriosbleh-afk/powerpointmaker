@echo off
rem Installs the exact Python packages this kit was built with, from the bundled
rem wheels (no internet needed), then checks the computer is ready.
rem Install Python 3.12 and Node.js from SETUP\installers first.
cd /d "%~dp0"
python --version || (echo Python is not installed. Run installers\python-3.12.10-amd64.exe first and tick "Add python.exe to PATH". & pause & exit /b 1)
python -m pip install --no-index --find-links python-wheels -r requirements.txt
echo.
python check_setup.py
pause
