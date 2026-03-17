param(
    [string]$FixtureRoot = "C:\Users\clanphear\Desktop\Client Matcher Testing\test docs",
    [string]$InternalFileName = "KCoe_XO_dataPull_2026-02-02-1230.csv",
    [string]$PtcFileName = "Report Active Customers with Create Date and Address October 2025.csv",
    [string]$PwmFileName = "KCoe_XO_dataPull_PWM_2026-02-02-1342.csv",
    [string]$PrmFileName = "KCoe_XO_dataPull_PRM_2026-02-02-1231.csv",
    [string]$ParityBaselinePath = ".\tests\fixtures\live-golden\parity-baseline-live.json",
    [string]$UatOutputRoot = ".\dist\uat",
    [switch]$ShowExcel = $false
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Resolve-FullPath {
    param([string]$PathValue)
    if ([System.IO.Path]::IsPathRooted($PathValue)) {
        return [System.IO.Path]::GetFullPath($PathValue)
    }
    return [System.IO.Path]::GetFullPath((Join-Path (Get-Location) $PathValue))
}

function Ensure-PathExists {
    param([string]$PathValue, [string]$Description)
    if (-not (Test-Path -LiteralPath $PathValue)) {
        throw "$Description not found: $PathValue"
    }
}

$fixtureFullPath = Resolve-FullPath -PathValue $FixtureRoot
$baselineFullPath = Resolve-FullPath -PathValue $ParityBaselinePath
$uatRootFullPath = Resolve-FullPath -PathValue $UatOutputRoot
Ensure-PathExists -PathValue $fixtureFullPath -Description "FixtureRoot"
Ensure-PathExists -PathValue $baselineFullPath -Description "Parity baseline"

$timestamp = Get-Date -Format "yyyyMMdd-HHmmss"
$sessionDir = Join-Path $uatRootFullPath $timestamp
if (-not (Test-Path -LiteralPath $sessionDir)) {
    New-Item -ItemType Directory -Path $sessionDir -Force | Out-Null
}

Write-Host "[UAT] Running config resolution verification..."
powershell -ExecutionPolicy Bypass -File .\scripts\verify_config_resolution.ps1

Write-Host "[UAT] Running live regression guardrail..."
Write-Host "[UAT] Note: regression output is printed at the end; terminal may appear idle for several minutes."
if ($ShowExcel) {
    Write-Host "[UAT] ShowExcel is enabled for visibility/debugging."
}

$regressionArgs = @(
    "-ExecutionPolicy", "Bypass",
    "-File", ".\scripts\run_regression.ps1",
    "-FixtureRoot", $fixtureFullPath,
    "-InternalFileName", $InternalFileName,
    "-PtcFileName", $PtcFileName,
    "-PwmFileName", $PwmFileName,
    "-PrmFileName", $PrmFileName,
    "-EnableParityChecks",
    "-ParityBaselinePath", $baselineFullPath
)
if ($ShowExcel) {
    $regressionArgs += "-ShowExcel"
}

$regressionTimer = [System.Diagnostics.Stopwatch]::StartNew()
powershell @regressionArgs
$regressionTimer.Stop()
Write-Host ("[UAT] Live regression elapsed: " + [Math]::Round($regressionTimer.Elapsed.TotalMinutes, 2) + " minute(s).")

$summaryPath = Resolve-FullPath -PathValue ".\dist\regression-summary.csv"
Ensure-PathExists -PathValue $summaryPath -Description "Regression summary"

$summarySnapshot = Join-Path $sessionDir "regression-summary.csv"
Copy-Item -Path $summaryPath -Destination $summarySnapshot -Force

$metaPath = Join-Path $sessionDir "session-meta.txt"
@(
    "Timestamp=$timestamp"
    "FixtureRoot=$fixtureFullPath"
    "InternalFileName=$InternalFileName"
    "PtcFileName=$PtcFileName"
    "PwmFileName=$PwmFileName"
    "PrmFileName=$PrmFileName"
    "ParityBaselinePath=$baselineFullPath"
    "SummarySnapshot=$summarySnapshot"
) | Set-Content -Path $metaPath -Encoding UTF8

Write-Host "[UAT] Guardrail run complete."
Write-Host ("[UAT] Evidence folder: " + $sessionDir)
Write-Host ("[UAT] Summary snapshot: " + $summarySnapshot)
