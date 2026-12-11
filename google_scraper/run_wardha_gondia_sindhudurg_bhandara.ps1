# Run Wardha, Gondia, Sindhudurg, and Bhandara sequentially in strip mode (5 queries),
# then merge each into <district>_mobile_all.xlsx and <district>_mobile_clean.xlsx.
#
# Usage:
#   run_wardha_gondia_sindhudurg_bhandara.cmd
#   run_wardha_gondia_sindhudurg_bhandara.cmd -Workers 4 -ParallelTabs 3
#   run_wardha_gondia_sindhudurg_bhandara.cmd -Only wardha,gondia
#   run_wardha_gondia_sindhudurg_bhandara.cmd -DryRun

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

$districts = @('wardha', 'gondia', 'sindhudurg', 'bhandara')
if ($Only) {
    $wanted = $Only.Split(',') | ForEach-Object { $_.Trim().ToLower().Replace(' ', '_') } | Where-Object { $_ }
    $districts = @($districts | Where-Object { $wanted -contains $_ })
    if ($districts.Count -eq 0) {
        Write-Error "No districts matched -Only '$Only'. Valid: wardha, gondia, sindhudurg, bhandara"
        exit 1
    }
}

$dateTag = Get-Date -Format 'yyyyMMdd'

foreach ($d in $districts) {
    $outDir = Join-Path $root "${d}_strips_${dateTag}"
    Write-Host "`n=== Maharashtra District: $d (workers=$Workers, tabs=$ParallelTabs) ===" -ForegroundColor Cyan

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
