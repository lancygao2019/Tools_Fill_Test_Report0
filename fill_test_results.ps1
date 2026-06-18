# Windows PowerShell launcher for fill_test_results.py
#
# Usage:
#   .\fill_test_results.ps1 -l WPS_3rd.txt -e WLGitHubTests_drop44_0614.xlsx
#   .\fill_test_results.ps1 -l run.log -e template.xlsx -o filled.xlsx -r report.md --run-name 3rd

$ErrorActionPreference = "Stop"
Set-Location -Path $PSScriptRoot

function Get-PythonCommand {
    if (Get-Command py -ErrorAction SilentlyContinue) {
        return @("py", "-3")
    }
    if (Get-Command python -ErrorAction SilentlyContinue) {
        return @("python")
    }
    throw "Python 3 not found. Install from https://www.python.org/downloads/ and run: pip install openpyxl"
}

$python = Get-PythonCommand

try {
    & $python[0] @($python[1..($python.Length - 1)]) -c "import openpyxl, docx" 2>$null
    if ($LASTEXITCODE -ne 0) {
        Write-Host "Installing dependencies: openpyxl python-docx"
        & $python[0] @($python[1..($python.Length - 1)]) -m pip install -r (Join-Path $PSScriptRoot "requirements.txt")
    }
} catch {
    Write-Host "Installing dependencies: openpyxl python-docx"
    & $python[0] @($python[1..($python.Length - 1)]) -m pip install -r (Join-Path $PSScriptRoot "requirements.txt")
}

$scriptPath = Join-Path $PSScriptRoot "fill_test_results.py"
& $python[0] @($python[1..($python.Length - 1)]) $scriptPath @args
exit $LASTEXITCODE
