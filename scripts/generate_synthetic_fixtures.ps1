param(
    [string]$OutputRoot = ".\tests\fixtures\synthetic",
    [int]$InternalRowCount = 200
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

if ($InternalRowCount -le 0 -or ($InternalRowCount % 10) -ne 0) {
    throw "InternalRowCount must be a positive multiple of 10."
}

function Resolve-FullPath {
    param([string]$PathValue)
    if ([System.IO.Path]::IsPathRooted($PathValue)) {
        return [System.IO.Path]::GetFullPath($PathValue)
    }
    return [System.IO.Path]::GetFullPath((Join-Path (Get-Location) $PathValue))
}

function Escape-CsvValue {
    param([string]$Value)
    if ($null -eq $Value) { return "" }
    if ($Value.Contains('"')) {
        $Value = $Value.Replace('"', '""')
    }
    if ($Value.Contains(",") -or $Value.Contains('"') -or $Value.Contains("`r") -or $Value.Contains("`n")) {
        return '"' + $Value + '"'
    }
    return $Value
}

function Convert-RowToCsvLine {
    param([string[]]$Values)
    return (($Values | ForEach-Object { Escape-CsvValue -Value $_ }) -join ",")
}

function Add-ExternalRow {
    param(
        [System.Collections.Generic.List[object]]$Rows,
        [string]$Name,
        [string]$Address,
        [string]$City,
        [string]$State,
        [string]$Zip,
        [string]$RecordId
    )
    $Rows.Add([PSCustomObject]@{
        ClientName = $Name
        Address    = $Address
        City       = $City
        State      = $State
        Zip        = $Zip
        RecordId   = $RecordId
    })
}

$outputFullPath = Resolve-FullPath -PathValue $OutputRoot
if (-not (Test-Path -LiteralPath $outputFullPath)) {
    New-Item -ItemType Directory -Path $outputFullPath -Force | Out-Null
}

$internalRows = New-Object 'System.Collections.Generic.List[object]'
$ptcRows = New-Object 'System.Collections.Generic.List[object]'
$pwmRows = New-Object 'System.Collections.Generic.List[object]'
$prmRows = New-Object 'System.Collections.Generic.List[object]'

for ($i = 1; $i -le $InternalRowCount; $i++) {
    $bucket = $i % 10
    if ($bucket -eq 0) { $bucket = 10 }

    $name = ("CLIENT {0:D4}" -f $i)
    $address = ("{0} MAIN ST" -f (1000 + $i))
    $city = ("CITY{0:D2}" -f (($i % 20) + 1))
    $state = "KS"
    $zip = ("{0:D5}" -f (50000 + $i))
    $internalId = ("INT-{0:D4}" -f $i)

    $internalRows.Add([PSCustomObject]@{
        ClientName = $name
        Address1   = $address
        City       = $city
        State      = $state
        Zip        = $zip
        RecordId   = $internalId
    })

    switch ($bucket) {
        1 { # EXACT_COMBINEDKEY
            Add-ExternalRow -Rows $ptcRows -Name $name -Address $address -City $city -State $state -Zip $zip -RecordId ("PTC-{0:D4}" -f $i)
            Add-ExternalRow -Rows $pwmRows -Name $name -Address $address -City $city -State $state -Zip $zip -RecordId ("PWM-{0:D4}" -f $i)
            Add-ExternalRow -Rows $prmRows -Name $name -Address $address -City $city -State $state -Zip $zip -RecordId ("PRM-{0:D4}" -f $i)
        }
        2 { # EXACT_NAME_ZIP
            Add-ExternalRow -Rows $ptcRows -Name $name -Address ("ALT {0} RD" -f $i) -City ("ALT{0:D2}" -f $bucket) -State $state -Zip $zip -RecordId ("PTC-{0:D4}" -f $i)
            Add-ExternalRow -Rows $pwmRows -Name $name -Address ("ALT {0} RD" -f $i) -City ("ALT{0:D2}" -f $bucket) -State $state -Zip $zip -RecordId ("PWM-{0:D4}" -f $i)
            Add-ExternalRow -Rows $prmRows -Name $name -Address ("ALT {0} RD" -f $i) -City ("ALT{0:D2}" -f $bucket) -State $state -Zip $zip -RecordId ("PRM-{0:D4}" -f $i)
        }
        3 { # EXACT_NAME_STATE
            $zipShifted = ("{0:D5}" -f (60000 + $i))
            Add-ExternalRow -Rows $ptcRows -Name $name -Address ("STATE {0} LN" -f $i) -City ("STATE{0:D2}" -f $bucket) -State $state -Zip $zipShifted -RecordId ("PTC-{0:D4}" -f $i)
            Add-ExternalRow -Rows $pwmRows -Name $name -Address ("STATE {0} LN" -f $i) -City ("STATE{0:D2}" -f $bucket) -State $state -Zip $zipShifted -RecordId ("PWM-{0:D4}" -f $i)
            Add-ExternalRow -Rows $prmRows -Name $name -Address ("STATE {0} LN" -f $i) -City ("STATE{0:D2}" -f $bucket) -State $state -Zip $zipShifted -RecordId ("PRM-{0:D4}" -f $i)
        }
        4 { # AMBIGUOUS_MULTIPLE_CANDIDATES
            Add-ExternalRow -Rows $ptcRows -Name $name -Address $address -City $city -State $state -Zip $zip -RecordId ("PTC-{0:D4}A" -f $i)
            Add-ExternalRow -Rows $ptcRows -Name $name -Address $address -City $city -State $state -Zip $zip -RecordId ("PTC-{0:D4}B" -f $i)
            Add-ExternalRow -Rows $pwmRows -Name $name -Address $address -City $city -State $state -Zip $zip -RecordId ("PWM-{0:D4}A" -f $i)
            Add-ExternalRow -Rows $pwmRows -Name $name -Address $address -City $city -State $state -Zip $zip -RecordId ("PWM-{0:D4}B" -f $i)
            Add-ExternalRow -Rows $prmRows -Name $name -Address $address -City $city -State $state -Zip $zip -RecordId ("PRM-{0:D4}A" -f $i)
            Add-ExternalRow -Rows $prmRows -Name $name -Address $address -City $city -State $state -Zip $zip -RecordId ("PRM-{0:D4}B" -f $i)
        }
        6 { # EXACT_COMBINEDKEY
            Add-ExternalRow -Rows $ptcRows -Name $name -Address $address -City $city -State $state -Zip $zip -RecordId ("PTC-{0:D4}" -f $i)
            Add-ExternalRow -Rows $pwmRows -Name $name -Address $address -City $city -State $state -Zip $zip -RecordId ("PWM-{0:D4}" -f $i)
            Add-ExternalRow -Rows $prmRows -Name $name -Address $address -City $city -State $state -Zip $zip -RecordId ("PRM-{0:D4}" -f $i)
        }
        7 { # EXACT_NAME_ZIP
            Add-ExternalRow -Rows $ptcRows -Name $name -Address ("ALT {0} RD" -f $i) -City ("ALT{0:D2}" -f $bucket) -State $state -Zip $zip -RecordId ("PTC-{0:D4}" -f $i)
            Add-ExternalRow -Rows $pwmRows -Name $name -Address ("ALT {0} RD" -f $i) -City ("ALT{0:D2}" -f $bucket) -State $state -Zip $zip -RecordId ("PWM-{0:D4}" -f $i)
            Add-ExternalRow -Rows $prmRows -Name $name -Address ("ALT {0} RD" -f $i) -City ("ALT{0:D2}" -f $bucket) -State $state -Zip $zip -RecordId ("PRM-{0:D4}" -f $i)
        }
        8 { # EXACT_NAME_STATE
            $zipShifted = ("{0:D5}" -f (60000 + $i))
            Add-ExternalRow -Rows $ptcRows -Name $name -Address ("STATE {0} LN" -f $i) -City ("STATE{0:D2}" -f $bucket) -State $state -Zip $zipShifted -RecordId ("PTC-{0:D4}" -f $i)
            Add-ExternalRow -Rows $pwmRows -Name $name -Address ("STATE {0} LN" -f $i) -City ("STATE{0:D2}" -f $bucket) -State $state -Zip $zipShifted -RecordId ("PWM-{0:D4}" -f $i)
            Add-ExternalRow -Rows $prmRows -Name $name -Address ("STATE {0} LN" -f $i) -City ("STATE{0:D2}" -f $bucket) -State $state -Zip $zipShifted -RecordId ("PRM-{0:D4}" -f $i)
        }
        10 { # EXACT_COMBINEDKEY
            Add-ExternalRow -Rows $ptcRows -Name $name -Address $address -City $city -State $state -Zip $zip -RecordId ("PTC-{0:D4}" -f $i)
            Add-ExternalRow -Rows $pwmRows -Name $name -Address $address -City $city -State $state -Zip $zip -RecordId ("PWM-{0:D4}" -f $i)
            Add-ExternalRow -Rows $prmRows -Name $name -Address $address -City $city -State $state -Zip $zip -RecordId ("PRM-{0:D4}" -f $i)
        }
    }
}

$internalPath = Join-Path $outputFullPath "KCoe_XO_dataPull_2026-02-02-1230_TESTING.csv"
$ptcPath = Join-Path $outputFullPath "PTC_TESTING.csv"
$pwmPath = Join-Path $outputFullPath "KCoe_XO_dataPull_PWM_2026-02-02-1342_TESTING.csv"
$prmPath = Join-Path $outputFullPath "KCoe_XO_dataPull_PRM_2026-02-02-1231_TESTING.csv"

$internalLines = New-Object 'System.Collections.Generic.List[string]'
$internalLines.Add("ClientName,Address1,City,State,Zip,RecordId")
foreach ($row in $internalRows) {
    $internalLines.Add((Convert-RowToCsvLine -Values @($row.ClientName, $row.Address1, $row.City, $row.State, $row.Zip, $row.RecordId)))
}
Set-Content -Path $internalPath -Value $internalLines -Encoding UTF8

$ptcLines = New-Object 'System.Collections.Generic.List[string]'
$ptcLines.Add("Company,Address 1,Address 2,City,State,Zip Code,ID")
foreach ($row in $ptcRows) {
    $ptcLines.Add((Convert-RowToCsvLine -Values @($row.ClientName, $row.Address, "", $row.City, $row.State, $row.Zip, $row.RecordId)))
}
Set-Content -Path $ptcPath -Value $ptcLines -Encoding UTF8

$pwmLines = New-Object 'System.Collections.Generic.List[string]'
$pwmLines.Add("Client Name,Address,City,State,Zip,Client ID")
foreach ($row in $pwmRows) {
    $pwmLines.Add((Convert-RowToCsvLine -Values @($row.ClientName, $row.Address, $row.City, $row.State, $row.Zip, $row.RecordId)))
}
Set-Content -Path $pwmPath -Value $pwmLines -Encoding UTF8

$prmLines = New-Object 'System.Collections.Generic.List[string]'
$prmLines.Add("Client Name,Address,City,State,Zip,Client ID")
foreach ($row in $prmRows) {
    $prmLines.Add((Convert-RowToCsvLine -Values @($row.ClientName, $row.Address, $row.City, $row.State, $row.Zip, $row.RecordId)))
}
Set-Content -Path $prmPath -Value $prmLines -Encoding UTF8

$matchedCount = [int](($InternalRowCount / 10) * 7)
$ambiguousCount = [int](($InternalRowCount / 10) * 1)
$noMatchCount = [int](($InternalRowCount / 10) * 2)

$parityBaselinePath = Join-Path $outputFullPath "parity-baseline.json"
$baseline = [ordered]@{
    label = "synthetic-deterministic"
    defaults = [ordered]@{
        matched_count_tolerance_percent = 0
        reason_distribution_tolerance_percent = 0
    }
    cases = @(
        [ordered]@{
            source = "PTC"
            scenario = "Normal"
            expected_matched_count = $matchedCount
            expected_matched_count_min = $matchedCount
            expected_matched_count_max = $matchedCount
            expected_reason_distribution = [ordered]@{
                EXACT_COMBINEDKEY = 30
                EXACT_NAME_ZIP = 20
                EXACT_NAME_STATE = 20
                AMBIGUOUS_MULTIPLE_CANDIDATES = 10
                NO_MATCH = 20
            }
        },
        [ordered]@{
            source = "PWM"
            scenario = "Normal"
            expected_matched_count = $matchedCount
            expected_matched_count_min = $matchedCount
            expected_matched_count_max = $matchedCount
            expected_reason_distribution = [ordered]@{
                EXACT_COMBINEDKEY = 30
                EXACT_NAME_ZIP = 20
                EXACT_NAME_STATE = 20
                AMBIGUOUS_MULTIPLE_CANDIDATES = 10
                NO_MATCH = 20
            }
        },
        [ordered]@{
            source = "PRM"
            scenario = "Normal"
            expected_matched_count = $matchedCount
            expected_matched_count_min = $matchedCount
            expected_matched_count_max = $matchedCount
            expected_reason_distribution = [ordered]@{
                EXACT_COMBINEDKEY = 30
                EXACT_NAME_ZIP = 20
                EXACT_NAME_STATE = 20
                AMBIGUOUS_MULTIPLE_CANDIDATES = 10
                NO_MATCH = 20
            }
        },
        [ordered]@{
            source = "PWM"
            scenario = "Malformed"
            expected_matched_count = $matchedCount
            expected_matched_count_min = $matchedCount
            expected_matched_count_max = $matchedCount
            expected_reason_distribution = [ordered]@{
                EXACT_COMBINEDKEY = 30
                EXACT_NAME_ZIP = 20
                EXACT_NAME_STATE = 20
                AMBIGUOUS_MULTIPLE_CANDIDATES = 10
                NO_MATCH = 20
            }
        }
    )
}

$baseline | ConvertTo-Json -Depth 6 | Set-Content -Path $parityBaselinePath -Encoding UTF8

Write-Host "Synthetic fixtures generated."
Write-Host "OutputRoot: $outputFullPath"
Write-Host "Internal rows: $InternalRowCount"
Write-Host "Expected MatchedCount: $matchedCount"
Write-Host "Expected AmbiguousCount: $ambiguousCount"
Write-Host "Expected NoMatchCount: $noMatchCount"
