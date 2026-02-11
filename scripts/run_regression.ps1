param(
    [string]$WorkbookPath = ".\templates\matcher_Dev.xlsm",
    [string]$FixtureRoot = "C:\Users\clanphear\Desktop\Client Matcher Testing\test docs",
    [string]$ReportPath = ".\dist\regression-summary.csv",
    [string]$MalformedWorkPath = ".\dist\fixtures\PWM_MALFORMED.csv",
    [int]$ExpectedMatchRows = 50,
    [int]$MatchRowsTolerancePercent = 30,
    [switch]$EnableParityChecks = $false,
    [switch]$ShowExcel = $false,
    [switch]$SyncConfig = $true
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

$workbookFullPath = Resolve-FullPath -PathValue $WorkbookPath
$fixtureFullPath = Resolve-FullPath -PathValue $FixtureRoot
$reportFullPath = Resolve-FullPath -PathValue $ReportPath
$malformedWorkPath = Resolve-FullPath -PathValue $MalformedWorkPath

Ensure-PathExists -PathValue $workbookFullPath -Description "Workbook"
Ensure-PathExists -PathValue $fixtureFullPath -Description "Fixture folder"

$repoRoot = Resolve-FullPath -PathValue "."
$repoConfigPath = Join-Path $repoRoot "config"
$workbookDir = Split-Path -Path $workbookFullPath -Parent
$workbookConfigPath = Join-Path $workbookDir "config"
$reportDir = Split-Path -Path $reportFullPath -Parent
$malformedDir = Split-Path -Path $malformedWorkPath -Parent

if (-not (Test-Path -LiteralPath $reportDir)) {
    New-Item -Path $reportDir -ItemType Directory | Out-Null
}
if (-not (Test-Path -LiteralPath $malformedDir)) {
    New-Item -Path $malformedDir -ItemType Directory | Out-Null
}

if ($SyncConfig) {
    Ensure-PathExists -PathValue $repoConfigPath -Description "Repo config folder"
    if (-not (Test-Path -LiteralPath $workbookConfigPath)) {
        Copy-Item -Path $repoConfigPath -Destination $workbookConfigPath -Recurse
    }
}

$internalFile = Join-Path $fixtureFullPath "KCoe_XO_dataPull_2026-02-02-1230_TESTING.csv"
$cases = @(
    @{ SourceId = "PTC"; File = (Join-Path $fixtureFullPath "PTC_TESTING.csv"); Scenario = "Normal" },
    @{ SourceId = "PWM"; File = (Join-Path $fixtureFullPath "KCoe_XO_dataPull_PWM_2026-02-02-1342_TESTING.csv"); Scenario = "Normal" },
    @{ SourceId = "PRM"; File = (Join-Path $fixtureFullPath "KCoe_XO_dataPull_PRM_2026-02-02-1231_TESTING.csv"); Scenario = "Normal" }
)

function Get-ListObjectByName {
    param([object]$WorkbookObject, [string]$TableName)
    foreach ($ws in $WorkbookObject.Worksheets) {
        foreach ($lo in $ws.ListObjects) {
            if ($lo.Name -eq $TableName) {
                return $lo
            }
        }
    }
    return $null
}

function Get-TableRowCount {
    param([object]$WorkbookObject, [string]$TableName)
    $lo = Get-ListObjectByName -WorkbookObject $WorkbookObject -TableName $TableName
    if ($null -eq $lo) { return 0 }
    if ($null -eq $lo.DataBodyRange) { return 0 }
    return [int]$lo.DataBodyRange.Rows.Count
}

function Get-ColumnIndex {
    param([object]$ListObject, [string]$ColumnName)
    for ($i = 1; $i -le $ListObject.HeaderRowRange.Columns.Count; $i++) {
        if ([string]$ListObject.HeaderRowRange.Cells.Item(1, $i).Value2 -eq $ColumnName) {
            return $i
        }
    }
    return 0
}

function Get-CellText {
    param([object]$DataRange, [int]$RowIndex, [int]$ColIndex)
    if ($ColIndex -le 0) { return "" }
    return [string]$DataRange.Cells.Item($RowIndex, $ColIndex).Value2
}

function Get-LastRunId {
    param([object]$WorkbookObject)
    $lo = Get-ListObjectByName -WorkbookObject $WorkbookObject -TableName "tbl_RunHistory"
    if ($null -eq $lo) { return "" }
    if ($null -eq $lo.DataBodyRange) { return "" }
    $runIdCol = Get-ColumnIndex -ListObject $lo -ColumnName "RunId"
    $rows = [int]$lo.DataBodyRange.Rows.Count
    return Get-CellText -DataRange $lo.DataBodyRange -RowIndex $rows -ColIndex $runIdCol
}

function Count-MatchResultsByRunId {
    param([object]$WorkbookObject, [string]$RunId)
    if ([string]::IsNullOrWhiteSpace($RunId)) { return 0 }
    $lo = Get-ListObjectByName -WorkbookObject $WorkbookObject -TableName "tbl_MatchResults"
    if ($null -eq $lo) { return 0 }
    if ($null -eq $lo.DataBodyRange) { return 0 }
    $runIdCol = Get-ColumnIndex -ListObject $lo -ColumnName "RunId"
    if ($runIdCol -le 0) { return 0 }

    $count = 0
    $rows = [int]$lo.DataBodyRange.Rows.Count
    for ($r = 1; $r -le $rows; $r++) {
        if ((Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $runIdCol) -eq $RunId) {
            $count++
        }
    }
    return $count
}

function Get-LogCountsForRunId {
    param([object]$WorkbookObject, [string]$RunId)
    $output = [PSCustomObject]@{ ErrorCount = 0; WarnCount = 0; ImporterWarnCount = 0 }
    if ([string]::IsNullOrWhiteSpace($RunId)) { return $output }

    $lo = Get-ListObjectByName -WorkbookObject $WorkbookObject -TableName "tbl_Log"
    if ($null -eq $lo -or $null -eq $lo.DataBodyRange) { return $output }

    $runIdCol = Get-ColumnIndex -ListObject $lo -ColumnName "RunId"
    $levelCol = Get-ColumnIndex -ListObject $lo -ColumnName "Level"
    $compCol = Get-ColumnIndex -ListObject $lo -ColumnName "Component"
    $rows = [int]$lo.DataBodyRange.Rows.Count

    for ($r = 1; $r -le $rows; $r++) {
        if ((Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $runIdCol) -eq $RunId) {
            $level = (Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $levelCol).ToUpperInvariant()
            $comp = Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $compCol
            if ($level -eq "ERROR") { $output.ErrorCount++ }
            if ($level -eq "WARN") {
                $output.WarnCount++
                if ($comp -eq "ImporterCsv") { $output.ImporterWarnCount++ }
            }
        }
    }

    return $output
}

function Get-ImporterCsvWarnCount {
    param([object]$WorkbookObject)
    $count = 0
    $lo = Get-ListObjectByName -WorkbookObject $WorkbookObject -TableName "tbl_Log"
    if ($null -eq $lo -or $null -eq $lo.DataBodyRange) { return 0 }

    $levelCol = Get-ColumnIndex -ListObject $lo -ColumnName "Level"
    $compCol = Get-ColumnIndex -ListObject $lo -ColumnName "Component"
    $rows = [int]$lo.DataBodyRange.Rows.Count

    for ($r = 1; $r -le $rows; $r++) {
        $level = (Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $levelCol).ToUpperInvariant()
        $comp = Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $compCol
        if ($level -eq "WARN" -and $comp -eq "ImporterCsv") {
            $count++
        }
    }

    return $count
}

function New-MalformedCsvFromSource {
    param([string]$SourcePath, [string]$DestinationPath)
    $content = Get-Content -Path $SourcePath -Raw
    # Append an unbalanced quote token on the last row to force non-blocking CSV recovery behavior.
    $content = $content.TrimEnd("`r", "`n") + ',"MALFORMED_EOF'
    Set-Content -Path $DestinationPath -Value $content
}

Ensure-PathExists -PathValue $internalFile -Description "Internal fixture file"
foreach ($case in $cases) {
    Ensure-PathExists -PathValue $case.File -Description ("External fixture file (" + $case.SourceId + ")")
}

$pwmSourcePath = Join-Path $fixtureFullPath "KCoe_XO_dataPull_PWM_2026-02-02-1342_TESTING.csv"
New-MalformedCsvFromSource -SourcePath $pwmSourcePath -DestinationPath $malformedWorkPath
$cases += @{ SourceId = "PWM"; File = $malformedWorkPath; Scenario = "Malformed" }

$excel = $null
$workbook = $null
$results = New-Object System.Collections.ArrayList
$parityWarnings = New-Object System.Collections.ArrayList

try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = [bool]$ShowExcel
    $excel.DisplayAlerts = $false
    $excel.AskToUpdateLinks = $false

    $workbook = $excel.Workbooks.Open($workbookFullPath)

    $excel.Run("'" + $workbook.Name + "'!InitializeWorkbook")
    $excel.Run("'" + $workbook.Name + "'!LaunchClientMatcher")

    $launcher = $workbook.Worksheets.Item("ClientMatcher_Launcher")
    $launcher.Range("B6").Value2 = $internalFile
    $excel.Run("'" + $workbook.Name + "'!modLauncher_LoadInternal")

    foreach ($case in $cases) {
        $preRunHistoryCount = Get-TableRowCount -WorkbookObject $workbook -TableName "tbl_RunHistory"
        $preMatchResultsCount = Get-TableRowCount -WorkbookObject $workbook -TableName "tbl_MatchResults"
        $preImporterWarnCount = Get-ImporterCsvWarnCount -WorkbookObject $workbook

        $launcher.Range("B12").Value2 = $case.SourceId
        $launcher.Range("B13").Value2 = $case.File
        $launcher.Range("B14").Value2 = "EXACT"
        $excel.Run("'" + $workbook.Name + "'!modLauncher_Run")

        $statusText = [string]$launcher.Range("B17").Value2
        $postRunHistoryCount = Get-TableRowCount -WorkbookObject $workbook -TableName "tbl_RunHistory"
        $postMatchResultsCount = Get-TableRowCount -WorkbookObject $workbook -TableName "tbl_MatchResults"
        $lastRunId = Get-LastRunId -WorkbookObject $workbook
        $matchRowsForRun = Count-MatchResultsByRunId -WorkbookObject $workbook -RunId $lastRunId
        $logCounts = Get-LogCountsForRunId -WorkbookObject $workbook -RunId $lastRunId
        $postImporterWarnCount = Get-ImporterCsvWarnCount -WorkbookObject $workbook
        $importerWarnDelta = $postImporterWarnCount - $preImporterWarnCount

        $passed = $true
        $failureReason = ""
        $parityDriftPercent = 0
        $parityWarn = ""

        if (-not $statusText.StartsWith("Complete:")) {
            $passed = $false
            $failureReason = "Launcher status did not complete."
        }
        if ($passed -and ($postRunHistoryCount -ne ($preRunHistoryCount + 1))) {
            $passed = $false
            $failureReason = "RunHistory did not increment by 1."
        }
        if ($passed -and ($postMatchResultsCount -le $preMatchResultsCount)) {
            $passed = $false
            $failureReason = "MatchResults did not add rows."
        }
        if ($passed -and ($matchRowsForRun -le 0)) {
            $passed = $false
            $failureReason = "No MatchResults rows found for run id."
        }
        if ($passed -and ($logCounts.ErrorCount -gt 0)) {
            $passed = $false
            $failureReason = "Error logs were recorded for run."
        }
        if ($passed -and ($case.Scenario -eq "Malformed") -and ($importerWarnDelta -le 0)) {
            $passed = $false
            $failureReason = "Malformed case expected new ImporterCsv warnings, none found."
        }

        if ($EnableParityChecks -and $ExpectedMatchRows -gt 0) {
            $parityDriftPercent = [Math]::Round(([Math]::Abs($matchRowsForRun - $ExpectedMatchRows) / [double]$ExpectedMatchRows) * 100, 2)
            if ($parityDriftPercent -gt $MatchRowsTolerancePercent) {
                $parityWarn = "Match row drift exceeded tolerance. Expected " + $ExpectedMatchRows + ", observed " + $matchRowsForRun + ", drift " + $parityDriftPercent + "%."
                $null = $parityWarnings.Add($case.SourceId + " (" + $case.Scenario + "): " + $parityWarn)
            }
        }

        $null = $results.Add([PSCustomObject]@{
            Source = $case.SourceId
            Scenario = $case.Scenario
            File = $case.File
            Status = $statusText
            RunId = $lastRunId
            MatchRowsForRun = $matchRowsForRun
            WarnCount = $logCounts.WarnCount
            ErrorCount = $logCounts.ErrorCount
            ImporterWarnDelta = $importerWarnDelta
            ParityDriftPercent = $parityDriftPercent
            ParityWarn = $parityWarn
            Passed = $passed
            FailureReason = $failureReason
        })
    }

    $workbook.Save()
}
finally {
    if ($workbook -ne $null) {
        $workbook.Close($true)
    }
    if ($excel -ne $null) {
        $excel.Quit()
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

Write-Host "Regression run summary:"
$results |
    Select-Object Source, Scenario, Passed, MatchRowsForRun, WarnCount, ErrorCount, ImporterWarnDelta, ParityDriftPercent |
    Format-Table -Property Source, Scenario, Passed, MatchRowsForRun, WarnCount, ErrorCount, ImporterWarnDelta, ParityDriftPercent -AutoSize

$results | Export-Csv -Path $reportFullPath -NoTypeInformation
Write-Host ("Regression report written: " + $reportFullPath)

$failed = @($results | Where-Object { -not $_.Passed })
if ($failed.Length -gt 0) {
    Write-Host "Failure details:"
    $failed |
        Select-Object Source, Scenario, Status, FailureReason |
        Format-Table -Property Source, Scenario, Status, FailureReason -AutoSize
    throw ("Regression harness failed for source(s): " + (($failed | ForEach-Object { $_.Source }) -join ", "))
}

if ($EnableParityChecks -and $parityWarnings.Count -gt 0) {
    Write-Host "Parity warnings (warn-only):"
    $parityWarnings | ForEach-Object { Write-Host (" - " + $_) }
}

Write-Host "All regression cases completed successfully."
