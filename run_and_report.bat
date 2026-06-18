@echo off
setlocal EnableExtensions
cd /d "%~dp0"

REM One-click: remote pytest -> download log -> Excel + Word report
REM
REM First-time setup:
REM   1. copy run_and_report.config.example run_and_report.config
REM   2. edit run_and_report.config
REM   3. set OPENWRT_SSH_PASSWORD=your_password
REM   4. test SSH: ssh REMOTE_USER@REMOTE_HOST
REM
REM Usage:
REM   run_and_report.bat
REM   run_and_report.bat --skip-test
REM   run_and_report.bat --skip-report

where powershell >nul 2>nul
if %ERRORLEVEL% neq 0 (
    echo PowerShell not found.
    exit /b 1
)

set "PS_ARGS=-NoProfile -ExecutionPolicy Bypass -File "%~dp0run_and_report.ps1""

:parse
if "%~1"=="" goto run
if /I "%~1"=="--skip-test" (
    set "PS_ARGS=%PS_ARGS% -SkipTest"
    shift
    goto parse
)
if /I "%~1"=="--skip-report" (
    set "PS_ARGS=%PS_ARGS% -SkipReport"
    shift
    goto parse
)
if /I "%~1"=="--help" (
    echo Usage: run_and_report.bat [--skip-test] [--skip-report]
    echo.
    echo   --skip-test    Only generate report from existing local log
    echo   --skip-report  Only run remote test and download log
    exit /b 0
)
echo Unknown option: %~1
exit /b 1

:run
powershell %PS_ARGS%
exit /b %ERRORLEVEL%
