@echo off
setlocal EnableExtensions

REM Windows launcher for fill_test_results.py
REM Usage:
REM   fill_test_results.bat -l WPS_3rd.txt -e WLGitHubTests_drop44_0614.xlsx
REM   fill_test_results.bat -l run.log -e template.xlsx -o filled.xlsx -r report.md --run-name 3rd

cd /d "%~dp0"

set "PYTHON_CMD="
where py >nul 2>nul
if %ERRORLEVEL% equ 0 (
    set "PYTHON_CMD=py -3"
) else (
    where python >nul 2>nul
    if %ERRORLEVEL% equ 0 (
        set "PYTHON_CMD=python"
    )
)

if not defined PYTHON_CMD (
    echo Python 3 not found. Install from https://www.python.org/downloads/
    echo Then run: pip install openpyxl
    exit /b 1
)

%PYTHON_CMD% -c "import openpyxl, docx" >nul 2>nul
if %ERRORLEVEL% neq 0 (
    echo Installing dependencies: openpyxl python-docx
    %PYTHON_CMD% -m pip install -r "%~dp0requirements.txt"
    if %ERRORLEVEL% neq 0 (
        echo Failed to install dependencies. Run manually: pip install -r requirements.txt
        exit /b 1
    )
)

%PYTHON_CMD% "%~dp0fill_test_results.py" %*
set "EXIT_CODE=%ERRORLEVEL%"
endlocal & exit /b %EXIT_CODE%
