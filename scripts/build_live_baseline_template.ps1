param(
    [string]$OutputPath = ".\tests\fixtures\live-golden\parity-baseline-live.json"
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

$outputFullPath = Resolve-FullPath -PathValue $OutputPath
$outputDir = Split-Path -Path $outputFullPath -Parent
if (-not (Test-Path -LiteralPath $outputDir)) {
    New-Item -ItemType Directory -Path $outputDir -Force | Out-Null
}

$template = [ordered]@{
    label = "live-golden"
    defaults = [ordered]@{
        matched_count_tolerance_percent = 30
        reason_distribution_tolerance_percent = 30
    }
    cases = @(
        [ordered]@{
            source = "PTC"
            scenario = "Normal"
            expected_matched_count_min = 0
            expected_matched_count_max = 0
            expected_reason_distribution = [ordered]@{
                EXACT_COMBINEDKEY = 0
                EXACT_NAME_ZIP = 0
                EXACT_NAME_STATE = 0
                AMBIGUOUS_MULTIPLE_CANDIDATES = 0
                NO_MATCH = 0
            }
        },
        [ordered]@{
            source = "PWM"
            scenario = "Normal"
            expected_matched_count_min = 0
            expected_matched_count_max = 0
            expected_reason_distribution = [ordered]@{
                EXACT_COMBINEDKEY = 0
                EXACT_NAME_ZIP = 0
                EXACT_NAME_STATE = 0
                AMBIGUOUS_MULTIPLE_CANDIDATES = 0
                NO_MATCH = 0
            }
        },
        [ordered]@{
            source = "PRM"
            scenario = "Normal"
            expected_matched_count_min = 0
            expected_matched_count_max = 0
            expected_reason_distribution = [ordered]@{
                EXACT_COMBINEDKEY = 0
                EXACT_NAME_ZIP = 0
                EXACT_NAME_STATE = 0
                AMBIGUOUS_MULTIPLE_CANDIDATES = 0
                NO_MATCH = 0
            }
        },
        [ordered]@{
            source = "PWM"
            scenario = "Malformed"
            expected_matched_count_min = 0
            expected_matched_count_max = 0
            expected_reason_distribution = [ordered]@{
                EXACT_COMBINEDKEY = 0
                EXACT_NAME_ZIP = 0
                EXACT_NAME_STATE = 0
                AMBIGUOUS_MULTIPLE_CANDIDATES = 0
                NO_MATCH = 0
            }
        }
    )
}

$template | ConvertTo-Json -Depth 8 | Set-Content -Path $outputFullPath -Encoding UTF8
Write-Host ("Live parity baseline template written: " + $outputFullPath)
Write-Host "Update expected_matched_count_min/max and expected_reason_distribution using approved live baseline values."
