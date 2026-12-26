@echo off
setlocal EnableExtensions
cd /d "%~dp0"
title Last Asylum Ranking
set "PYVER=3.12.8"
set "PYCMD="
set "PYFILE=python-%PYVER%-amd64.exe"
set "PYSHA=71BD44E6B0E91C17558963557E4CDB80B483DE9B0A0A9717F06CF896F95AB598"
set "CHFILE=ChromeStandaloneSetup64.exe"
if /i not "%PROCESSOR_ARCHITECTURE%"=="x86" goto arch_done
if defined PROCESSOR_ARCHITEW6432 goto arch_done
set "PYFILE=python-%PYVER%.exe"
set "PYSHA=A381547821F589013CBB469CD2A68178810DDB2E7637A2F92262777627B26DEA"
set "CHFILE=ChromeStandaloneSetup.exe"
:arch_done
if not exist "tools\get_installer.ps1" goto missing_tools

rem ---- 1. Python ----
if exist ".venv\Scripts\python.exe" goto check_chrome
call :probe_python
if defined PYCMD goto make_venv
echo.
echo [Python] Python 3.10 or newer was not found on this PC.
echo This tool can download the official installer from python.org and install it
echo for your Windows user only (administrator rights are NOT needed).
echo The installer's publisher signature and checksum are verified before it runs.
choice /c YN /n /m "Install Python %PYVER% now? [Y/N]: "
if errorlevel 2 goto python_declined
:python_dl
set "PYSETUP=%TEMP%\la_%PYFILE%"
echo Downloading Python installer from python.org ...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0tools\get_installer.ps1" -Url "https://www.python.org/ftp/python/%PYVER%/%PYFILE%" -Out "%PYSETUP%" -Signer "Python Software Foundation" -Sha256 "%PYSHA%"
if errorlevel 1 goto python_dl_failed
echo Installing Python. A progress window will appear; this can take a few minutes...
start /wait "" "%PYSETUP%" /passive InstallAllUsers=0 PrependPath=1 Include_launcher=0 Include_test=0 Include_doc=0
set "PYRC=%errorlevel%"
del "%PYSETUP%" >nul 2>&1
call :probe_python
if defined PYCMD goto make_venv
if "%PYRC%"=="1602" goto python_cancelled
goto python_install_failed

:make_venv
echo Creating the program environment (first run only)...
%PYCMD% -m venv .venv
if errorlevel 1 goto install_error

rem ---- 2. Chrome ----
:check_chrome
call :probe_chrome
if defined CHROME_OK goto check_deps
echo.
echo [Chrome] Google Chrome was not found. It is required for collecting data.
echo This tool can download the official installer from Google and install Chrome.
echo Windows will probably show a permission prompt ("Do you want to allow this app
echo to make changes?"). Click Yes to continue. Chrome is installed for all users,
echo which needs administrator approval.
echo The installer's publisher signature is verified before it runs.
choice /c YN /n /m "Install Google Chrome now? [Y/N]: "
if errorlevel 2 goto chrome_declined
:chrome_dl
set "CHSETUP=%TEMP%\la_%CHFILE%"
echo Downloading Chrome installer from Google ...
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0tools\get_installer.ps1" -Url "https://dl.google.com/chrome/install/%CHFILE%" -Out "%CHSETUP%" -Signer "Google LLC"
if errorlevel 1 goto chrome_dl_failed
echo Installing Chrome. Please approve the Windows permission prompt if it appears...
start /wait "" "%CHSETUP%" /silent /install
set "CHRC=%errorlevel%"
del "%CHSETUP%" >nul 2>&1
call :probe_chrome
if defined CHROME_OK goto check_deps
goto chrome_install_failed

rem ---- 3. Packages and run ----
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

rem ---- helpers ----
:probe_python
set "PYCMD="
py -3 -c "import sys;sys.exit(0 if sys.version_info>=(3,10) else 1)" >nul 2>&1
if not errorlevel 1 set "PYCMD=py -3"
if defined PYCMD exit /b 0
python -c "import sys;sys.exit(0 if sys.version_info>=(3,10) else 1)" >nul 2>&1
if not errorlevel 1 set "PYCMD=python"
if defined PYCMD exit /b 0
for %%V in (313 312 311 310) do call :probe_path "%LocalAppData%\Programs\Python\Python%%V\python.exe"
exit /b 0
:probe_path
if defined PYCMD exit /b 0
if not exist %1 exit /b 0
%1 -c "import sys;sys.exit(0 if sys.version_info>=(3,10) else 1)" >nul 2>&1
if not errorlevel 1 set PYCMD=%1
exit /b 0
:probe_chrome
set "CHROME_OK="
reg query "HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe" >nul 2>&1
if not errorlevel 1 set "CHROME_OK=1"
reg query "HKCU\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe" >nul 2>&1
if not errorlevel 1 set "CHROME_OK=1"
set "CP1=%ProgramFiles%\Google\Chrome\Application\chrome.exe"
set "CP2=%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe"
set "CP3=%LocalAppData%\Google\Chrome\Application\chrome.exe"
if exist "%CP1%" set "CHROME_OK=1"
if exist "%CP2%" set "CHROME_OK=1"
if exist "%CP3%" set "CHROME_OK=1"
exit /b 0

rem ---- messages ----
:python_declined
echo.
echo Python is required, so the app cannot start. Install Python 3.10 or newer from
echo https://www.python.org/downloads/ (check "Add Python to PATH"), then run this file again.
pause
exit /b 1
:python_dl_failed
echo.
echo Could not download or verify the Python installer. Check your internet connection
echo (and any proxy or security software). If the message above says the signature or
echo checksum failed, do NOT install it; download Python manually from python.org.
choice /c RQ /n /m "Press R to retry or Q to quit: "
if errorlevel 2 goto quit_fail
goto python_dl
:python_cancelled
echo.
echo The Python installation was cancelled. Run this file again to retry.
pause
exit /b 1
:python_install_failed
echo.
echo Python installation did not finish (code %PYRC%). Run this file again to retry,
echo or install Python 3.10+ manually from https://www.python.org/downloads/ .
echo If Python was just installed, closing this window and running it again also helps.
pause
exit /b 1
:chrome_declined
echo.
echo Chrome is required for collecting data, so the app cannot start.
echo Install Chrome from https://www.google.com/chrome/ and run this file again.
pause
exit /b 1
:chrome_dl_failed
echo.
echo Could not download or verify the Chrome installer. Check your internet connection.
echo If the signature check failed, do NOT install it; get Chrome from google.com/chrome.
choice /c RQ /n /m "Press R to retry or Q to quit: "
if errorlevel 2 goto quit_fail
goto chrome_dl
:chrome_install_failed
echo.
echo Chrome was not detected after installation (code %CHRC%).
echo If you clicked No on the Windows permission prompt, run this file again and click Yes.
echo Otherwise install Chrome manually from https://www.google.com/chrome/ .
pause
exit /b 1
:missing_tools
echo The "tools" folder is missing. Extract the whole ZIP file and run it again.
pause
exit /b 1
:quit_fail
exit /b 1
:install_error
echo Setup failed. Check the messages above, internet access, and folder permissions.
echo If the problem continues, delete the ".venv" folder and run this file again.
pause
exit /b 1
:app_error
echo The app could not start or ended with an error. Check the messages above.
pause
exit /b 1
