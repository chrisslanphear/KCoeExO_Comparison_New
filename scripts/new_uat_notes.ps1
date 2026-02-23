param(
    [string]$UatOutputRoot = ".\dist\uat",
    [string]$SessionLabel = ""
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

$root = Resolve-FullPath -PathValue $UatOutputRoot
if (-not (Test-Path -LiteralPath $root)) {
    New-Item -ItemType Directory -Path $root -Force | Out-Null
}

$timestamp = Get-Date -Format "yyyyMMdd-HHmmss"
$folderName = $timestamp
if (-not [string]::IsNullOrWhiteSpace($SessionLabel)) {
    $safeLabel = ($SessionLabel -replace '[^a-zA-Z0-9\-_]', '-')
    $folderName = $timestamp + "-" + $safeLabel
}

$sessionDir = Join-Path $root $folderName
New-Item -ItemType Directory -Path $sessionDir -Force | Out-Null

$notesPath = Join-Path $sessionDir "uat-notes.md"
@"
# ClientMatcher UAT Notes

Session
- Date:
- Tester:
- Add-in build/version:
- Fixture root:
- Baseline file:

## Scenario Results

### A. Happy Path (PTC)
- Status:
- RunId:
- Evidence links:
- Notes:

### B. Review-Required Path (PRM)
- Status:
- RunId:
- ReviewRequired:
- ReviewFlagCount:
- ReviewFlagSummary:
- Evidence links:
- Notes:

### C. Validation-Stop Path
- Status:
- Evidence links:
- Notes:

### D. Malformed CSV Path (PWM)
- Status:
- RunId:
- Importer warnings observed:
- Evidence links:
- Notes:

### E. Config Behavior Path
- Add-in config present:
- Add-in missing + workbook fallback:
- Both missing:
- Evidence links:
- Notes:

## Defects
- Severity 1:
- Severity 2:
- Severity 3:

## Session Decision
- Ready for UAT exit criteria?
- Follow-up sprint focus:
"@ | Set-Content -Path $notesPath -Encoding UTF8

Write-Host ("UAT notes template created: " + $notesPath)
