@echo off
setlocal

set "WATCH=%USERPROFILE%\Downloads"
set "WORKBOOK=%~dp0Daily_tracker.xlsx"
set "SCRIPT=%~dp0datalog_csvsync.py"

cd /d "%~dp0"

if not exist "%SCRIPT%" (
    echo ERROR: Cannot find datalog_csvsync.py
    pause
    exit /b 1
)

if not exist "%WORKBOOK%" (
    echo ERROR: Cannot find Daily_tracker.xlsx
    pause
    exit /b 1
)

py -m pip install --quiet openpyxl
if errorlevel 1 (
    echo ERROR: Could not install openpyxl.
    pause
    exit /b 1
)

py "%SCRIPT%" --watch "%WATCH%" --workbook "%WORKBOOK%"
pause
