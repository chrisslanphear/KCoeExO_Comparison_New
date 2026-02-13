param(
    [string]$WorkbookPath = ".\templates\matcher_Dev.xlsm",
    [string]$FixtureRoot = ".\tests\fixtures\synthetic",
    [string]$InternalFileName = "KCoe_XO_dataPull_2026-02-02-1230_TESTING.csv",
    [string]$PtcFileName = "PTC_TESTING.csv",
    [string]$PwmFileName = "KCoe_XO_dataPull_PWM_2026-02-02-1342_TESTING.csv",
    [string]$PrmFileName = "KCoe_XO_dataPull_PRM_2026-02-02-1231_TESTING.csv",
    [string]$ReportPath = ".\dist\regression-summary.csv",
    [string]$MalformedWorkPath = ".\dist\fixtures\PWM_MALFORMED.csv",
    [string]$ParityBaselinePath = ".\tests\fixtures\synthetic\parity-baseline.json",
    [string]$BaselineLabel = "",
    [int]$MatchedCountTolerancePercent = -1,
    [int]$ReasonDistributionTolerancePercent = -1,
    [switch]$EnableParityChecks = $false,
    [switch]$ShowExcel = $false,
    [switch]$SyncConfig = $true,
    [int]$ExpectedMatchRows = 0,
    [int]$MatchRowsTolerancePercent = -1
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

function Get-PropertyValue {
    param(
        [object]$InputObject,
        [string]$PropertyName,
        [object]$DefaultValue = $null
    )
    if ($null -eq $InputObject) { return $DefaultValue }
    $property = $InputObject.PSObject.Properties[$PropertyName]
    if ($null -eq $property) { return $DefaultValue }
    return $property.Value
}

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
    if ($null -eq $lo -or $null -eq $lo.DataBodyRange) { return 0 }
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
                if ($comp.StartsWith("ImporterCsv")) { $output.ImporterWarnCount++ }
            }
        }
    }

    return $output
}

function Get-WarnDetailsForRunId {
    param(
        [object]$WorkbookObject,
        [string]$RunId,
        [int]$TopLimit = 5
    )
    $output = [PSCustomObject]@{
        WarnCountByComponent = ""
        TopWarnings = ""
    }
    if ([string]::IsNullOrWhiteSpace($RunId)) { return $output }

    $lo = Get-ListObjectByName -WorkbookObject $WorkbookObject -TableName "tbl_Log"
    if ($null -eq $lo -or $null -eq $lo.DataBodyRange) { return $output }

    $runIdCol = Get-ColumnIndex -ListObject $lo -ColumnName "RunId"
    $levelCol = Get-ColumnIndex -ListObject $lo -ColumnName "Level"
    $compCol = Get-ColumnIndex -ListObject $lo -ColumnName "Component"
    $msgCol = Get-ColumnIndex -ListObject $lo -ColumnName "Message"
    if ($runIdCol -le 0 -or $levelCol -le 0 -or $compCol -le 0 -or $msgCol -le 0) { return $output }

    $componentCounts = @{}
    $topWarnings = New-Object System.Collections.Generic.List[string]
    $rows = [int]$lo.DataBodyRange.Rows.Count
    for ($r = 1; $r -le $rows; $r++) {
        if ((Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $runIdCol) -ne $RunId) { continue }
        $level = (Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $levelCol).ToUpperInvariant()
        if ($level -ne "WARN") { continue }

        $component = Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $compCol
        if ([string]::IsNullOrWhiteSpace($component)) { $component = "UNKNOWN" }
        if (-not $componentCounts.ContainsKey($component)) {
            $componentCounts[$component] = 0
        }
        $componentCounts[$component]++

        if ($topWarnings.Count -lt $TopLimit) {
            $message = Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $msgCol
            $topWarnings.Add($component + ": " + $message) | Out-Null
        }
    }

    if ($componentCounts.Count -gt 0) {
        $pairs = @()
        foreach ($entry in ($componentCounts.GetEnumerator() | Sort-Object Name)) {
            $pairs += ($entry.Name + "=" + $entry.Value)
        }
        $output.WarnCountByComponent = ($pairs -join "; ")
    }

    if ($topWarnings.Count -gt 0) {
        $output.TopWarnings = ($topWarnings -join " | ")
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
        if ($level -eq "WARN" -and $comp.StartsWith("ImporterCsv")) {
            $count++
        }
    }

    return $count
}

function Get-RunHistoryMetricsForRun {
    param([object]$WorkbookObject, [string]$RunId)
    $output = [PSCustomObject]@{
        MatchedCount = 0
        AmbiguousCount = 0
        NoMatchCount = 0
        ReviewRequired = $false
        ReviewFlagCount = 0
        ReviewFlagSummary = ""
    }

    if ([string]::IsNullOrWhiteSpace($RunId)) { return $output }
    $lo = Get-ListObjectByName -WorkbookObject $WorkbookObject -TableName "tbl_RunHistory"
    if ($null -eq $lo -or $null -eq $lo.DataBodyRange) { return $output }

    $runIdCol = Get-ColumnIndex -ListObject $lo -ColumnName "RunId"
    $matchedCol = Get-ColumnIndex -ListObject $lo -ColumnName "MatchedCount"
    $ambiguousCol = Get-ColumnIndex -ListObject $lo -ColumnName "AmbiguousCount"
    $noMatchCol = Get-ColumnIndex -ListObject $lo -ColumnName "NoMatchCount"
    $reviewRequiredCol = Get-ColumnIndex -ListObject $lo -ColumnName "ReviewRequired"
    $reviewFlagCountCol = Get-ColumnIndex -ListObject $lo -ColumnName "ReviewFlagCount"
    $reviewFlagSummaryCol = Get-ColumnIndex -ListObject $lo -ColumnName "ReviewFlagSummary"

    $rows = [int]$lo.DataBodyRange.Rows.Count
    for ($r = 1; $r -le $rows; $r++) {
        if ((Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $runIdCol) -eq $RunId) {
            $output.MatchedCount = [int](Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $matchedCol)
            $output.AmbiguousCount = [int](Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $ambiguousCol)
            $output.NoMatchCount = [int](Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $noMatchCol)
            if ($reviewRequiredCol -gt 0) {
                $reviewRequiredRaw = (Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $reviewRequiredCol).ToString().Trim().ToUpperInvariant()
                $output.ReviewRequired = ($reviewRequiredRaw -eq "TRUE" -or $reviewRequiredRaw -eq "YES" -or $reviewRequiredRaw -eq "1")
            }
            if ($reviewFlagCountCol -gt 0) {
                $flagCountRaw = Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $reviewFlagCountCol
                if (-not [string]::IsNullOrWhiteSpace($flagCountRaw)) {
                    $output.ReviewFlagCount = [int]$flagCountRaw
                }
            }
            if ($reviewFlagSummaryCol -gt 0) {
                $output.ReviewFlagSummary = Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $reviewFlagSummaryCol
            }
            break
        }
    }

    return $output
}

function Get-ReasonDistributionForRun {
    param([object]$WorkbookObject, [string]$RunId)
    $distribution = @{}
    $total = 0

    if ([string]::IsNullOrWhiteSpace($RunId)) {
        return [PSCustomObject]@{ Counts = $distribution; Total = 0 }
    }

    $lo = Get-ListObjectByName -WorkbookObject $WorkbookObject -TableName "tbl_MatchResults"
    if ($null -eq $lo -or $null -eq $lo.DataBodyRange) {
        return [PSCustomObject]@{ Counts = $distribution; Total = 0 }
    }

    $runIdCol = Get-ColumnIndex -ListObject $lo -ColumnName "RunId"
    $reasonCol = Get-ColumnIndex -ListObject $lo -ColumnName "MatchReason"
    if ($runIdCol -le 0 -or $reasonCol -le 0) {
        return [PSCustomObject]@{ Counts = $distribution; Total = 0 }
    }

    $rows = [int]$lo.DataBodyRange.Rows.Count
    for ($r = 1; $r -le $rows; $r++) {
        if ((Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $runIdCol) -eq $RunId) {
            $reason = (Get-CellText -DataRange $lo.DataBodyRange -RowIndex $r -ColIndex $reasonCol).ToUpperInvariant()
            if (-not $distribution.ContainsKey($reason)) {
                $distribution[$reason] = 0
            }
            $distribution[$reason]++
            $total++
        }
    }

    return [PSCustomObject]@{
        Counts = $distribution
        Total = $total
    }
}

function Get-ReasonDistributionPercentJson {
    param([object]$ReasonStats)
    if ($null -eq $ReasonStats -or $ReasonStats.Total -le 0) {
        return "{}"
    }

    $ordered = [ordered]@{}
    foreach ($reason in ($ReasonStats.Counts.Keys | Sort-Object)) {
        $ordered[$reason] = [Math]::Round(($ReasonStats.Counts[$reason] / [double]$ReasonStats.Total) * 100, 2)
    }
    return ($ordered | ConvertTo-Json -Compress)
}

function New-MalformedCsvFromSource {
    param([string]$SourcePath, [string]$DestinationPath)
    $content = Get-Content -Path $SourcePath -Raw
    # Append an unbalanced quote token on the last row to force non-blocking CSV recovery behavior.
    $content = $content.TrimEnd("`r", "`n") + ',"MALFORMED_EOF'
    Set-Content -Path $DestinationPath -Value $content
}

function Get-ParityBaselineConfig {
    param([string]$BaselineFilePath)

    $defaults = @{
        MatchedCountTolerancePercent = 30
        ReasonDistributionTolerancePercent = 30
    }
    $caseIndex = @{}
    $label = ""

    if (-not (Test-Path -LiteralPath $BaselineFilePath)) {
        return [PSCustomObject]@{
            Label = $label
            Defaults = $defaults
            Cases = $caseIndex
        }
    }

    $raw = Get-Content -Path $BaselineFilePath -Raw | ConvertFrom-Json
    $label = [string](Get-PropertyValue -InputObject $raw -PropertyName "label" -DefaultValue "")
    $rawDefaults = Get-PropertyValue -InputObject $raw -PropertyName "defaults"
    if ($null -ne $rawDefaults) {
        $defaults.MatchedCountTolerancePercent = [int](Get-PropertyValue -InputObject $rawDefaults -PropertyName "matched_count_tolerance_percent" -DefaultValue $defaults.MatchedCountTolerancePercent)
        $defaults.ReasonDistributionTolerancePercent = [int](Get-PropertyValue -InputObject $rawDefaults -PropertyName "reason_distribution_tolerance_percent" -DefaultValue $defaults.ReasonDistributionTolerancePercent)
    }

    $rawCases = @(Get-PropertyValue -InputObject $raw -PropertyName "cases" -DefaultValue @())
    foreach ($item in $rawCases) {
        if ($null -eq $item) { continue }
        $source = ([string](Get-PropertyValue -InputObject $item -PropertyName "source" -DefaultValue "")).ToUpperInvariant()
        $scenario = [string](Get-PropertyValue -InputObject $item -PropertyName "scenario" -DefaultValue "Normal")
        if ([string]::IsNullOrWhiteSpace($source)) { continue }

        $expectedReasons = @{}
        $expectedReasonObject = Get-PropertyValue -InputObject $item -PropertyName "expected_reason_distribution"
        if ($null -ne $expectedReasonObject) {
            foreach ($p in $expectedReasonObject.PSObject.Properties) {
                $expectedReasons[$p.Name.ToUpperInvariant()] = [double]$p.Value
            }
        }

        $expectedMin = -1
        $expectedMax = -1
        $expectedMinRaw = Get-PropertyValue -InputObject $item -PropertyName "expected_matched_count_min"
        $expectedMaxRaw = Get-PropertyValue -InputObject $item -PropertyName "expected_matched_count_max"
        if ($null -ne $expectedMinRaw -and ($expectedMinRaw.ToString().Trim().Length -gt 0)) {
            $expectedMin = [int]$expectedMinRaw
        }
        if ($null -ne $expectedMaxRaw -and ($expectedMaxRaw.ToString().Trim().Length -gt 0)) {
            $expectedMax = [int]$expectedMaxRaw
        }

        $key = $source + "|" + $scenario.ToUpperInvariant()
        $caseIndex[$key] = [PSCustomObject]@{
            ExpectedMatchedCount = [int](Get-PropertyValue -InputObject $item -PropertyName "expected_matched_count" -DefaultValue 0)
            ExpectedMatchedCountMin = $expectedMin
            ExpectedMatchedCountMax = $expectedMax
            ExpectedReasonDistribution = $expectedReasons
            ReasonDistributionTolerancePercent = [int](Get-PropertyValue -InputObject $item -PropertyName "reason_distribution_tolerance_percent" -DefaultValue $defaults.ReasonDistributionTolerancePercent)
        }
    }

    return [PSCustomObject]@{
        Label = $label
        Defaults = $defaults
        Cases = $caseIndex
    }
}

$workbookFullPath = Resolve-FullPath -PathValue $WorkbookPath
$fixtureFullPath = Resolve-FullPath -PathValue $FixtureRoot
$reportFullPath = Resolve-FullPath -PathValue $ReportPath
$malformedWorkPath = Resolve-FullPath -PathValue $MalformedWorkPath
$parityBaselineFullPath = Resolve-FullPath -PathValue $ParityBaselinePath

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

$internalFile = Join-Path $fixtureFullPath $InternalFileName
$cases = @(
    @{ SourceId = "PTC"; File = (Join-Path $fixtureFullPath $PtcFileName); Scenario = "Normal" },
    @{ SourceId = "PWM"; File = (Join-Path $fixtureFullPath $PwmFileName); Scenario = "Normal" },
    @{ SourceId = "PRM"; File = (Join-Path $fixtureFullPath $PrmFileName); Scenario = "Normal" }
)

Ensure-PathExists -PathValue $internalFile -Description "Internal fixture file"
foreach ($case in $cases) {
    Ensure-PathExists -PathValue $case.File -Description ("External fixture file (" + $case.SourceId + ")")
}

$pwmSourcePath = Join-Path $fixtureFullPath $PwmFileName
New-MalformedCsvFromSource -SourcePath $pwmSourcePath -DestinationPath $malformedWorkPath
$cases += @{ SourceId = "PWM"; File = $malformedWorkPath; Scenario = "Malformed" }

$parityBaseline = $null
$baselineLabelToUse = "disabled"
if ($EnableParityChecks) {
    $parityBaseline = Get-ParityBaselineConfig -BaselineFilePath $parityBaselineFullPath
    if (-not [string]::IsNullOrWhiteSpace($BaselineLabel)) {
        $baselineLabelToUse = $BaselineLabel
    } elseif (-not [string]::IsNullOrWhiteSpace($parityBaseline.Label)) {
        $baselineLabelToUse = $parityBaseline.Label
    } else {
        $baselineLabelToUse = [System.IO.Path]::GetFileNameWithoutExtension($parityBaselineFullPath)
    }
} elseif (-not [string]::IsNullOrWhiteSpace($BaselineLabel)) {
    $baselineLabelToUse = $BaselineLabel
}

$matchedToleranceToUse = $MatchedCountTolerancePercent
if ($matchedToleranceToUse -lt 0) {
    if ($MatchRowsTolerancePercent -ge 0) {
        $matchedToleranceToUse = $MatchRowsTolerancePercent
    } elseif ($EnableParityChecks) {
        $matchedToleranceToUse = [int]$parityBaseline.Defaults.MatchedCountTolerancePercent
    } else {
        $matchedToleranceToUse = 30
    }
}

$reasonToleranceToUse = $ReasonDistributionTolerancePercent
if ($reasonToleranceToUse -lt 0) {
    if ($EnableParityChecks) {
        $reasonToleranceToUse = [int]$parityBaseline.Defaults.ReasonDistributionTolerancePercent
    } else {
        $reasonToleranceToUse = 30
    }
}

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
        $runMetrics = Get-RunHistoryMetricsForRun -WorkbookObject $workbook -RunId $lastRunId
        $reasonStats = Get-ReasonDistributionForRun -WorkbookObject $workbook -RunId $lastRunId
        $observedReasonDistribution = Get-ReasonDistributionPercentJson -ReasonStats $reasonStats
        $logCounts = Get-LogCountsForRunId -WorkbookObject $workbook -RunId $lastRunId
        $warnDetails = Get-WarnDetailsForRunId -WorkbookObject $workbook -RunId $lastRunId
        $postImporterWarnCount = Get-ImporterCsvWarnCount -WorkbookObject $workbook
        $importerWarnDelta = $postImporterWarnCount - $preImporterWarnCount

        $passed = $true
        $failureReason = ""
        $matchedCountDriftPercent = 0
        $reasonDistributionDriftPercent = 0
        $parityWarn = ""
        $parityWarnParts = New-Object System.Collections.ArrayList

        if (-not $statusText.StartsWith("Complete")) {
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

        if ($EnableParityChecks) {
            $baselineKey = $case.SourceId.ToUpperInvariant() + "|" + $case.Scenario.ToUpperInvariant()
            $baselineCase = $null
            if ($parityBaseline.Cases.ContainsKey($baselineKey)) {
                $baselineCase = $parityBaseline.Cases[$baselineKey]
            } elseif ($ExpectedMatchRows -le 0) {
                $null = $parityWarnParts.Add("No parity baseline case found for source/scenario.")
            }

            $expectedMatchedCount = 0
            $expectedMatchedCountMin = -1
            $expectedMatchedCountMax = -1
            if ($null -ne $baselineCase) {
                $expectedMatchedCount = [int]$baselineCase.ExpectedMatchedCount
                $expectedMatchedCountMin = [int]$baselineCase.ExpectedMatchedCountMin
                $expectedMatchedCountMax = [int]$baselineCase.ExpectedMatchedCountMax
            } elseif ($ExpectedMatchRows -gt 0) {
                # Backward-compatible fallback for older CLI usage.
                $expectedMatchedCount = $ExpectedMatchRows
            }

            if ($expectedMatchedCountMin -lt 0 -and $expectedMatchedCountMax -lt 0 -and $expectedMatchedCount -gt 0) {
                $expectedMatchedCountMin = $expectedMatchedCount
                $expectedMatchedCountMax = $expectedMatchedCount
            }
            if ($expectedMatchedCountMin -lt 0 -and $expectedMatchedCountMax -ge 0) {
                $expectedMatchedCountMin = $expectedMatchedCountMax
            }
            if ($expectedMatchedCountMax -lt 0 -and $expectedMatchedCountMin -ge 0) {
                $expectedMatchedCountMax = $expectedMatchedCountMin
            }

            if ($expectedMatchedCountMin -ge 0 -and $expectedMatchedCountMax -ge 0) {
                if ($runMetrics.MatchedCount -lt $expectedMatchedCountMin) {
                    $denominator = [Math]::Max(1, $expectedMatchedCountMin)
                    $matchedCountDriftPercent = [Math]::Round(([Math]::Abs($runMetrics.MatchedCount - $expectedMatchedCountMin) / [double]$denominator) * 100, 2)
                } elseif ($runMetrics.MatchedCount -gt $expectedMatchedCountMax) {
                    $denominator = [Math]::Max(1, $expectedMatchedCountMax)
                    $matchedCountDriftPercent = [Math]::Round(([Math]::Abs($runMetrics.MatchedCount - $expectedMatchedCountMax) / [double]$denominator) * 100, 2)
                } else {
                    $matchedCountDriftPercent = 0
                }

                if ($matchedCountDriftPercent -gt $matchedToleranceToUse) {
                    $null = $parityWarnParts.Add("MatchedCount drift exceeded tolerance. Expected range [$expectedMatchedCountMin,$expectedMatchedCountMax], observed $($runMetrics.MatchedCount), drift $matchedCountDriftPercent%.")
                }
            }

            if ($null -ne $baselineCase -and $baselineCase.ExpectedReasonDistribution.Count -gt 0 -and $reasonStats.Total -gt 0) {
                $reasonToleranceForCase = $reasonToleranceToUse
                if ($baselineCase.ReasonDistributionTolerancePercent -ge 0) {
                    $reasonToleranceForCase = [int]$baselineCase.ReasonDistributionTolerancePercent
                }
                $maxReasonDrift = 0
                foreach ($reason in $baselineCase.ExpectedReasonDistribution.Keys) {
                    $expectedPct = [double]$baselineCase.ExpectedReasonDistribution[$reason]
                    $actualPct = 0
                    if ($reasonStats.Counts.ContainsKey($reason)) {
                        $actualPct = [Math]::Round(($reasonStats.Counts[$reason] / [double]$reasonStats.Total) * 100, 2)
                    }
                    $drift = [Math]::Abs($actualPct - $expectedPct)
                    if ($drift -gt $maxReasonDrift) { $maxReasonDrift = $drift }
                }
                foreach ($actualReason in $reasonStats.Counts.Keys) {
                    if (-not $baselineCase.ExpectedReasonDistribution.ContainsKey($actualReason)) {
                        $actualPct = [Math]::Round(($reasonStats.Counts[$actualReason] / [double]$reasonStats.Total) * 100, 2)
                        if ($actualPct -gt $maxReasonDrift) { $maxReasonDrift = $actualPct }
                    }
                }
                $reasonDistributionDriftPercent = [Math]::Round($maxReasonDrift, 2)
                if ($reasonDistributionDriftPercent -gt $reasonToleranceForCase) {
                    $null = $parityWarnParts.Add("Reason distribution drift exceeded tolerance. Max drift $reasonDistributionDriftPercent%.")
                }
            }

            if ($parityWarnParts.Count -gt 0) {
                $parityWarn = ($parityWarnParts -join " ")
                $null = $parityWarnings.Add($case.SourceId + " (" + $case.Scenario + "): " + $parityWarn)
            }
        }

        $null = $results.Add([PSCustomObject]@{
            Source = $case.SourceId
            Scenario = $case.Scenario
            File = $case.File
            Status = $statusText
            RunId = $lastRunId
            BaselineLabel = $baselineLabelToUse
            MatchRowsForRun = $matchRowsForRun
            MatchedCountForRun = $runMetrics.MatchedCount
            AmbiguousCountForRun = $runMetrics.AmbiguousCount
            NoMatchCountForRun = $runMetrics.NoMatchCount
            ReasonCountTotal = $reasonStats.Total
            ObservedReasonDistribution = $observedReasonDistribution
            ReviewRequired = $runMetrics.ReviewRequired
            ReviewFlagCount = $runMetrics.ReviewFlagCount
            ReviewFlagSummary = $runMetrics.ReviewFlagSummary
            WarnCount = $logCounts.WarnCount
            WarnCountByComponent = $warnDetails.WarnCountByComponent
            TopWarnings = $warnDetails.TopWarnings
            ErrorCount = $logCounts.ErrorCount
            ImporterWarnDelta = $importerWarnDelta
            MatchedCountDriftPercent = $matchedCountDriftPercent
            ReasonDistributionDriftPercent = $reasonDistributionDriftPercent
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
    Select-Object Source, Scenario, Passed, MatchedCountForRun, AmbiguousCountForRun, NoMatchCountForRun, ReasonCountTotal, ReviewRequired, ReviewFlagCount, WarnCount, WarnCountByComponent, TopWarnings, ErrorCount, ImporterWarnDelta, MatchedCountDriftPercent, ReasonDistributionDriftPercent, BaselineLabel |
    Format-Table -Property Source, Scenario, Passed, MatchedCountForRun, AmbiguousCountForRun, NoMatchCountForRun, ReasonCountTotal, ReviewRequired, ReviewFlagCount, WarnCount, WarnCountByComponent, TopWarnings, ErrorCount, ImporterWarnDelta, MatchedCountDriftPercent, ReasonDistributionDriftPercent, BaselineLabel -AutoSize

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
