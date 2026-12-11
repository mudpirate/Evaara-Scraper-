# Run all 3 Goa districts (North Goa, South Goa, Kushavati) in strip mode,
# then merge each into <district>_mobile_all.xlsx and <district>_mobile_clean.xlsx.
#
# Usage:
#   .\run_goa_districts.ps1
#   .\run_goa_districts.ps1 -Workers 4 -ParallelTabs 3
#   .\run_goa_districts.ps1 -Only north_goa
#   .\run_goa_districts.ps1 -DryRun

param(
    [int]$Workers = 4,
    [int]$ParallelTabs = 3,
    [string]$Only = '',
    [switch]$DryRun
)

$ErrorActionPreference = 'Continue'
$root = $PSScriptRoot
$python = "$env:LOCALAPPDATA\Programs\Python\Python313\python.exe"
if (-not (Test-Path $python)) { $python = 'python' }

$districts = @('north_goa', 'south_goa', 'kushavati')
if ($Only) {
    $wanted = $Only.Split(',') | ForEach-Object { $_.Trim().ToLower().Replace(' ', '_') } | Where-Object { $_ }
    $districts = @($districts | Where-Object { $wanted -contains $_ })
    if ($districts.Count -eq 0) {
        Write-Error "No Goa districts matched -Only '$Only'. Valid: north_goa, south_goa, kushavati"
        exit 1
    }
}

$dateTag = Get-Date -Format 'yyyyMMdd'

foreach ($d in $districts) {
    $outDir = Join-Path $root "${d}_strips_${dateTag}"
    Write-Host "`n=== Goa District: $d (workers=$Workers, tabs=$ParallelTabs) ===" -ForegroundColor Cyan

    $runArgs = @(
        'run_talukas_5q.py',
        '--district', $d,
        '--workers', $Workers,
        '--parallel-tabs', $ParallelTabs,
        '--out-dir', $outDir
    )
    if ($DryRun) { $runArgs += '--dry-run' }

    & $python @runArgs
    if ($LASTEXITCODE -ne 0 -and -not $DryRun) {
        Write-Warning "District $d finished with exit code $LASTEXITCODE (some strips may need retry); merging available outputs anyway."
    }

    if (-not $DryRun) {
        & $python 'merge_district_delivery.py' `
            --district $d `
            --run-dir $outDir `
            --out "${d}_mobile_all.xlsx" `
            --clean-out "${d}_mobile_clean.xlsx"
    }
}
