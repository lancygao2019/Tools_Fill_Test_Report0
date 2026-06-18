# One-click: remote pytest on Linux test server -> download log -> fill Excel -> Word report
#
# Usage (PowerShell):
#   $env:OPENWRT_SSH_PASSWORD = "your_password"
#   .\run_and_report.ps1
#   .\run_and_report.ps1 -SkipTest
#   .\run_and_report.ps1 -TestModule tests/network/wifi/test_wps.py

param(
    [string]$ConfigFile = "",
    [string]$TestModule = "",
    [string]$TargetIp = "",
    [string]$RunName = "",
    [switch]$SkipTest,
    [switch]$SkipReport
)

$ErrorActionPreference = "Stop"
Set-Location -Path $PSScriptRoot

function Import-KeyValueConfig {
    param([string]$Path)
    $cfg = @{}
    Get-Content -LiteralPath $Path | ForEach-Object {
        $line = $_.Trim()
        if (-not $line -or $line.StartsWith("#")) { return }
        $idx = $line.IndexOf("=")
        if ($idx -lt 1) { return }
        $key = $line.Substring(0, $idx).Trim()
        $val = $line.Substring($idx + 1).Trim()
        $cfg[$key] = $val
    }
    return $cfg
}

function Require-Command {
    param([string]$Name)
    if (-not (Get-Command $Name -ErrorAction SilentlyContinue)) {
        throw "Required command not found: $Name. Install OpenSSH Client on Windows."
    }
}

function Get-PythonCommand {
    if (Get-Command py -ErrorAction SilentlyContinue) { return @("py", "-3") }
    if (Get-Command python -ErrorAction SilentlyContinue) { return @("python") }
    throw "Python 3 not found. Install from https://www.python.org/downloads/"
}

if (-not $ConfigFile) {
    $ConfigFile = Join-Path $PSScriptRoot "run_and_report.config"
}
if (-not (Test-Path -LiteralPath $ConfigFile)) {
    throw "Config not found: $ConfigFile`nCopy run_and_report.config.example to run_and_report.config and edit it."
}

$cfg = Import-KeyValueConfig -Path $ConfigFile

function Get-Cfg {
    param([string]$Key, [string]$Default = "")
    if ($cfg.ContainsKey($Key) -and $cfg[$Key]) { return $cfg[$Key] }
    return $Default
}

$remoteUser = Get-Cfg "REMOTE_USER"
$remoteHost = Get-Cfg "REMOTE_HOST"
$remoteTestDir = Get-Cfg "REMOTE_TEST_DIR"
$targetIp = if ($TargetIp) { $TargetIp } else { Get-Cfg "TARGET_IP" }
$testModule = if ($TestModule) { $TestModule } else { Get-Cfg "TEST_MODULE" }
$platform = Get-Cfg "PLATFORM" "Engine"
$timeout = Get-Cfg "TIMEOUT" "600"
$logCliLevel = Get-Cfg "LOG_CLI_LEVEL" "DEBUG"
$openwrtUser = Get-Cfg "OPENWRT_SSH_USER" "root"
$logFile = Get-Cfg "LOG_FILE" "WPS_3rd.txt"
$excelFile = Get-Cfg "EXCEL_FILE"
$runName = if ($RunName) { $RunName } else { Get-Cfg "RUN_NAME" "3rd" }
$outputExcel = Get-Cfg "OUTPUT_EXCEL"
$outputReport = Get-Cfg "OUTPUT_REPORT"
$remoteLogDir = Get-Cfg "REMOTE_LOG_DIR" "/tmp/wl_test_logs"

$remoteLogPath = "$($remoteLogDir.TrimEnd('/'))/$logFile"
$localLogPath = Join-Path $PSScriptRoot $logFile
$localExcelPath = Join-Path $PSScriptRoot $excelFile
$remoteScriptLocal = Join-Path $PSScriptRoot "remote/run_tests.sh"
$remoteScriptRemote = "/tmp/wl_run_tests_$PID.sh"

Write-Host "========================================"
Write-Host " run_and_report (Windows PowerShell)"
Write-Host "========================================"
Write-Host "Remote : ${remoteUser}@${remoteHost}"
Write-Host "Target : $targetIp"
Write-Host "Module : $testModule"
Write-Host "Log    : $logFile"
Write-Host "Excel  : $excelFile"
Write-Host "Run    : $runName"
Write-Host "========================================"

function Invoke-RemoteTest {
    Require-Command ssh
    Require-Command scp

    $openwrtPassword = $env:OPENWRT_SSH_PASSWORD
    if (-not $openwrtPassword) {
        throw "OPENWRT_SSH_PASSWORD is not set.`nExample: `$env:OPENWRT_SSH_PASSWORD = 'your_password'"
    }
    if (-not (Test-Path -LiteralPath $remoteScriptLocal)) {
        throw "Missing remote script: $remoteScriptLocal"
    }

    Write-Host "[1/4] Upload remote test script..."
    & scp -q $remoteScriptLocal "${remoteUser}@${remoteHost}:${remoteScriptRemote}"

    Write-Host "[2/4] Run pytest on ${remoteUser}@${remoteHost} (this may take hours)..."
    $remoteCmd = @"
REMOTE_TEST_DIR='$remoteTestDir' \
TEST_MODULE='$testModule' \
TARGET_IP='$targetIp' \
PLATFORM='$platform' \
TIMEOUT='$timeout' \
LOG_CLI_LEVEL='$logCliLevel' \
REMOTE_LOG_PATH='$remoteLogPath' \
OPENWRT_SSH_USER='$openwrtUser' \
OPENWRT_SSH_PASSWORD='$openwrtPassword' \
bash '$remoteScriptRemote'; \
rm -f '$remoteScriptRemote'
"@
    & ssh "${remoteUser}@${remoteHost}" $remoteCmd

    Write-Host "[3/4] Download log to $localLogPath..."
    & scp -q "${remoteUser}@${remoteHost}:${remoteLogPath}" $localLogPath
}

function Invoke-LocalReport {
    if (-not (Test-Path -LiteralPath $localLogPath)) {
        throw "Log file not found: $localLogPath"
    }
    if (-not (Test-Path -LiteralPath $localExcelPath)) {
        throw "Excel template not found: $localExcelPath`nCopy your .xlsx template into: $PSScriptRoot"
    }

    Write-Host "[4/4] Generate Excel + report..."
    $python = Get-PythonCommand
    try {
        & $python[0] @($python[1..($python.Length - 1)]) -c "import openpyxl, docx" 2>$null
        if ($LASTEXITCODE -ne 0) { throw "missing deps" }
    } catch {
        & $python[0] @($python[1..($python.Length - 1)]) -m pip install -r (Join-Path $PSScriptRoot "requirements.txt")
    }

    $argsList = @(
        (Join-Path $PSScriptRoot "fill_test_results.py"),
        "-l", $localLogPath,
        "-e", $localExcelPath,
        "--run-name", $runName
    )
    if ($outputExcel) {
        $argsList += @("-o", (Join-Path $PSScriptRoot $outputExcel))
    }
    if ($outputReport) {
        $argsList += @("-r", (Join-Path $PSScriptRoot $outputReport))
    }

    & $python[0] @($python[1..($python.Length - 1)]) @argsList
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
}

if (-not $SkipTest) {
    Invoke-RemoteTest
} else {
    Write-Host "[skip] Remote test skipped (-SkipTest)"
}

if (-not $SkipReport) {
    Invoke-LocalReport
} else {
    Write-Host "[skip] Report generation skipped (-SkipReport)"
}

Write-Host ""
Write-Host "Done."
Write-Host "  Log   : $localLogPath"
if (-not $SkipReport) {
    if ($outputReport) {
        Write-Host "  Report: $(Join-Path $PSScriptRoot $outputReport)"
    } else {
        $stem = [System.IO.Path]::GetFileNameWithoutExtension($logFile)
        Write-Host "  Report: $(Join-Path $PSScriptRoot "${stem}_${runName}_Test_Report.docx")"
    }
}
