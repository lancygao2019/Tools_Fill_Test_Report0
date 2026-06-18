@echo off
setlocal EnableExtensions
cd /d "%~dp0"

where py >nul 2>nul
if %ERRORLEVEL% equ 0 (
    py -3 -m pip install -r requirements.txt
    exit /b %ERRORLEVEL%
)

where python >nul 2>nul
if %ERRORLEVEL% equ 0 (
    python -m pip install -r requirements.txt
    exit /b %ERRORLEVEL%
)

echo Python 3 not found. Install from https://www.python.org/downloads/
exit /b 1
