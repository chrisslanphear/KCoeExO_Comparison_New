param(
    [string]$ReportPath = ".\dist\regression-summary.csv",
    [string]$OutputPath = ".\tests\fixtures\live-golden\parity-baseline-live.json",
    [string]$BaselineLabel = "",
    [int]$MatchedCountPaddingPercent = 25,
    [int]$MatchedCountTolerancePercent = 30,
    [int]$ReasonDistributionTolerancePercent = 30,
    [switch]$IncludeReviewRequired = $false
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

function Parse-BoolLike {
    param([string]$RawValue)
    if ([string]::IsNullOrWhiteSpace($RawValue)) { return $false }
    $v = $RawValue.Trim().ToUpperInvariant()
    return ($v -eq "TRUE" -or $v -eq "YES" -or $v -eq "1")
}

function Get-RowValue {
    param(
        [object]$Row,
        [string]$PropertyName,
        [string]$DefaultValue = ""
    )
    if ($null -eq $Row) { return $DefaultValue }
    $prop = $Row.PSObject.Properties[$PropertyName]
    if ($null -eq $prop) { return $DefaultValue }
    if ($null -eq $prop.Value) { return $DefaultValue }
    return [string]$prop.Value
}

function Parse-ReasonDistributionJson {
    param([string]$RawValue)
    $result = [ordered]@{}
    if ([string]::IsNullOrWhiteSpace($RawValue)) {
        return $result
    }

    $trimmed = $RawValue.Trim()
    if ($trimmed -eq "{}") {
        return $result
    }

    try {
        $obj = $trimmed | ConvertFrom-Json
        if ($null -ne $obj) {
            foreach ($prop in ($obj.PSObject.Properties | Sort-Object Name)) {
                $result[$prop.Name.ToUpperInvariant()] = [double]$prop.Value
            }
        }
    }
    catch {
        throw "ObservedReasonDistribution is not valid JSON: $trimmed"
    }
    return $result
}

$reportFullPath = Resolve-FullPath -PathValue $ReportPath
$outputFullPath = Resolve-FullPath -PathValue $OutputPath

if (-not (Test-Path -LiteralPath $reportFullPath)) {
    throw "Regression summary not found: $reportFullPath"
}

$rows = Import-Csv -Path $reportFullPath
if ($null -eq $rows -or $rows.Count -eq 0) {
    throw "Regression summary is empty: $reportFullPath"
}

$eligible = @(
    $rows |
        Where-Object {
            $_.Passed -eq "True" -and
            (($_.Scenario -eq "Normal") -or ($_.Scenario -eq "Malformed")) -and
            ($IncludeReviewRequired -or -not (Parse-BoolLike -RawValue (Get-RowValue -Row $_ -PropertyName "ReviewRequired" -DefaultValue "False")))
        }
)

if ($eligible.Count -eq 0) {
    throw "No eligible regression rows found. Use -IncludeReviewRequired if needed."
}

$caseIndex = @{}
foreach ($row in $eligible) {
    $source = ([string]$row.Source).Trim().ToUpperInvariant()
    $scenario = ([string]$row.Scenario).Trim()
    if ([string]::IsNullOrWhiteSpace($source) -or [string]::IsNullOrWhiteSpace($scenario)) { continue }

    $matched = [int]$row.MatchedCountForRun
    if ($matched -lt 0) { $matched = 0 }
    $pad = [Math]::Abs($MatchedCountPaddingPercent)
    $expectedMin = [int][Math]::Floor($matched * (1 - ($pad / 100.0)))
    if ($expectedMin -lt 0) { $expectedMin = 0 }
    $expectedMax = [int][Math]::Ceiling($matched * (1 + ($pad / 100.0)))
    if ($expectedMax -lt $expectedMin) { $expectedMax = $expectedMin }

    $reasons = Parse-ReasonDistributionJson -RawValue (Get-RowValue -Row $row -PropertyName "ObservedReasonDistribution" -DefaultValue "{}")
    $key = $source + "|" + $scenario.ToUpperInvariant()
    $caseIndex[$key] = [ordered]@{
        source = $source
        scenario = $scenario
        expected_matched_count_min = $expectedMin
        expected_matched_count_max = $expectedMax
        expected_reason_distribution = $reasons
        reason_distribution_tolerance_percent = [Math]::Abs($ReasonDistributionTolerancePercent)
    }
}

if ($caseIndex.Count -eq 0) {
    throw "No baseline cases were produced from the regression summary."
}

$orderedCases = New-Object System.Collections.Generic.List[object]
$preferredOrder = @("PTC|NORMAL", "PWM|NORMAL", "PRM|NORMAL", "PWM|MALFORMED")
foreach ($key in $preferredOrder) {
    if ($caseIndex.ContainsKey($key)) {
        $orderedCases.Add($caseIndex[$key]) | Out-Null
        $null = $caseIndex.Remove($key)
    }
}
foreach ($key in ($caseIndex.Keys | Sort-Object)) {
    $orderedCases.Add($caseIndex[$key]) | Out-Null
}

$label = $BaselineLabel
if ([string]::IsNullOrWhiteSpace($label)) {
    $label = "live-golden-" + (Get-Date -Format "yyyyMMdd-HHmm")
}

$outputCases = @()
foreach ($caseItem in $orderedCases) {
    $outputCases += $caseItem
}

$outputObject = @{
    label = $label
    defaults = @{
        matched_count_tolerance_percent = [Math]::Abs($MatchedCountTolerancePercent)
        reason_distribution_tolerance_percent = [Math]::Abs($ReasonDistributionTolerancePercent)
    }
    cases = $outputCases
}

$outDir = Split-Path -Path $outputFullPath -Parent
if (-not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

$outputObject | ConvertTo-Json -Depth 12 | Set-Content -Path $outputFullPath -Encoding UTF8

Write-Host ("Live baseline written: " + $outputFullPath)
Write-Host ("Cases: " + $orderedCases.Count)
if (-not $IncludeReviewRequired) {
    Write-Host "Review-required runs were excluded. Use -IncludeReviewRequired to include them."
}
