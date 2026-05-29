@echo off
setlocal
cd /d "%~dp0"

where py >nul 2>nul
if %errorlevel%==0 (
    py -3 "indd2hwp.py"
) else (
    python "indd2hwp.py"
)

if errorlevel 1 (
    echo.
    echo Failed to run the converter.
    echo Check whether Python is installed and available in PATH.
    pause
)
