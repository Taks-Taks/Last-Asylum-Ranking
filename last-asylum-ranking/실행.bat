@echo off
setlocal
cd /d "%~dp0"
title Last Asylum Ranking
if exist ".venv\Scripts\python.exe" goto check_deps
where py >nul 2>&1
if errorlevel 1 goto try_python
py -3 -c "import sys;sys.exit(0 if sys.version_info >= (3,10) else 1)" >nul 2>&1
if errorlevel 1 goto try_python
py -3 -m venv .venv
if errorlevel 1 goto install_error
goto check_deps
:try_python
where python >nul 2>&1
if errorlevel 1 goto no_python
python -c "import sys;sys.exit(0 if sys.version_info >= (3,10) else 1)" >nul 2>&1
if errorlevel 1 goto no_python
python -m venv .venv
if errorlevel 1 goto install_error
:check_deps
.venv\Scripts\python.exe -c "import openpyxl, selenium" >nul 2>&1
if not errorlevel 1 goto run_app
echo Installing required packages. Internet access is needed on first run.
.venv\Scripts\python.exe -m pip install -r requirements.txt
if errorlevel 1 goto install_error
:run_app
echo Starting. Keep this window open while using the app.
echo Close it only after collection stops; press Ctrl+C for a clean shutdown.
.venv\Scripts\python.exe local_app.py
if errorlevel 1 goto app_error
echo App stopped.
pause
exit /b 0
:no_python
echo Python 3.10 or newer was not found. Install Python and try again.
echo Download it from https://www.python.org/downloads/ and enable Add Python to PATH.
pause
exit /b 1
:install_error
echo Setup failed. Check the messages above, internet access, and folder permissions.
pause
exit /b 1
:app_error
echo The app could not start or ended with an error. Check the messages above.
pause
exit /b 1
