param(
    [string]$WorkspaceRoot = ".\dist\config-resolution-check"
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

function Resolve-ConfigRootLikeVba {
    param(
        [string]$ConfigRootOverride,
        [string]$ThisWorkbookPath,
        [string]$ActiveWorkbookPath
    )

    if (-not [string]::IsNullOrWhiteSpace($ConfigRootOverride)) {
        return $ConfigRootOverride
    }

    $addInConfigRoot = ""
    $activeConfigRoot = ""

    if (-not [string]::IsNullOrWhiteSpace($ThisWorkbookPath)) {
        $addInConfigRoot = Join-Path $ThisWorkbookPath "config"
        if (Test-Path -LiteralPath $addInConfigRoot) {
            return $addInConfigRoot
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($ActiveWorkbookPath)) {
        $activeConfigRoot = Join-Path $ActiveWorkbookPath "config"
        if (Test-Path -LiteralPath $activeConfigRoot) {
            return $activeConfigRoot
        }
    }

    if (-not [string]::IsNullOrWhiteSpace($addInConfigRoot)) {
        return $addInConfigRoot
    }
    if (-not [string]::IsNullOrWhiteSpace($ActiveWorkbookPath)) {
        return (Join-Path $ActiveWorkbookPath "config")
    }
    return (Join-Path $ThisWorkbookPath "config")
}

$workspace = Resolve-FullPath -PathValue $WorkspaceRoot
if (Test-Path -LiteralPath $workspace) {
    Remove-Item -LiteralPath $workspace -Recurse -Force
}

$addinPath = Join-Path $workspace "addin"
$activePath = Join-Path $workspace "active"
$overridePath = Join-Path $workspace "override-config"
New-Item -ItemType Directory -Path $addinPath -Force | Out-Null
New-Item -ItemType Directory -Path $activePath -Force | Out-Null
New-Item -ItemType Directory -Path $overridePath -Force | Out-Null

$scenarios = @(
    @{
        Name = "Add-in config present"
        AddInConfig = $true
        ActiveConfig = $false
        Override = ""
        Expected = (Join-Path $addinPath "config")
    },
    @{
        Name = "Add-in missing, active workbook config present"
        AddInConfig = $false
        ActiveConfig = $true
        Override = ""
        Expected = (Join-Path $activePath "config")
    },
    @{
        Name = "Neither config present"
        AddInConfig = $false
        ActiveConfig = $false
        Override = ""
        Expected = (Join-Path $addinPath "config")
    },
    @{
        Name = "Explicit override path"
        AddInConfig = $true
        ActiveConfig = $true
        Override = $overridePath
        Expected = $overridePath
    }
)

$results = New-Object System.Collections.ArrayList
foreach ($scenario in $scenarios) {
    $addinConfigPath = Join-Path $addinPath "config"
    $activeConfigPath = Join-Path $activePath "config"

    if (Test-Path -LiteralPath $addinConfigPath) { Remove-Item -LiteralPath $addinConfigPath -Recurse -Force }
    if (Test-Path -LiteralPath $activeConfigPath) { Remove-Item -LiteralPath $activeConfigPath -Recurse -Force }

    if ($scenario.AddInConfig) { New-Item -ItemType Directory -Path $addinConfigPath -Force | Out-Null }
    if ($scenario.ActiveConfig) { New-Item -ItemType Directory -Path $activeConfigPath -Force | Out-Null }

    $actual = Resolve-ConfigRootLikeVba -ConfigRootOverride $scenario.Override -ThisWorkbookPath $addinPath -ActiveWorkbookPath $activePath
    $matched = ($actual -eq $scenario.Expected)

    $null = $results.Add([PSCustomObject]@{
        Scenario = $scenario.Name
        Expected = $scenario.Expected
        Actual = $actual
        Passed = $matched
    })
}

Write-Host "Config resolution verification summary:"
$results | Format-Table -AutoSize

$failed = @($results | Where-Object { -not $_.Passed })
if ($failed.Length -gt 0) {
    throw ("Config resolution verification failed for scenario(s): " + (($failed | ForEach-Object { $_.Scenario }) -join ", "))
}

Write-Host "Config resolution verification passed."
