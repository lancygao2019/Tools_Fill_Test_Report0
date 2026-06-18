@echo off
REM Example: edit LOG and EXCEL below, then double-click or run from cmd.

setlocal EnableExtensions
cd /d "%~dp0"

set "LOG=WPS_3rd.txt"
set "EXCEL=WLGitHubTests_drop44_0614.xlsx"
set "RUN_NAME=3rd"

call "%~dp0fill_test_results.bat" -l "%LOG%" -e "%EXCEL%" --run-name "%RUN_NAME%"
pause
