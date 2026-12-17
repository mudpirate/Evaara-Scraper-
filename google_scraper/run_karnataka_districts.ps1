# Run Karnataka districts (31) in strip mode, then merge each into
# <district>_mobile_all.xlsx and <district>_mobile_clean.xlsx.
#
# Usage:
#   .\run_karnataka_districts.ps1
#   .\run_karnataka_districts.ps1 -Workers 4 -ParallelTabs 2
#   .\run_karnataka_districts.ps1 -Only bengaluru_urban,mysuru
#   .\run_karnataka_districts.ps1 -DryRun
#
# Resumable: finished strips are skipped by the runner, and the merge step
# recomputes each district from the strip workbooks on disk, so it is safe
# to re-run at any time.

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
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'

$districts = @(
    'bagalkot', 'ballari', 'belagavi', 'bengaluru_north', 'bengaluru_south',
    'bengaluru_urban', 'bidar', 'chamarajanagara', 'chikkaballapura',
    'chikkamagaluru', 'chitradurga', 'dakshina_kannada', 'davanagere',
    'dharwad', 'gadag', 'hassan', 'haveri', 'kalaburagi', 'kodagu', 'kolar',
    'koppal', 'mandya', 'mysuru', 'raichur', 'shivamogga', 'tumakuru',
    'udupi', 'uttara_kannada', 'vijayanagara', 'vijayapura', 'yadgir'
)
$aliases = @{
    'bangalore' = 'bengaluru_urban'; 'bangalore_urban' = 'bengaluru_urban'
    'bangalore_rural' = 'bengaluru_north'; 'bangalore_north' = 'bengaluru_north'
    'bengaluru_rural' = 'bengaluru_north'; 'ramanagara' = 'bengaluru_south'
    'ramanagar' = 'bengaluru_south'; 'bangalore_south' = 'bengaluru_south'
    'bellary' = 'ballari'; 'belgaum' = 'belagavi'; 'bijapur' = 'vijayapura'
    'chikmagalur' = 'chikkamagaluru'; 'chikballapur' = 'chikkaballapura'
    'chamarajanagar' = 'chamarajanagara'; 'chamrajnagar' = 'chamarajanagara'
    'coorg' = 'kodagu'; 'davangere' = 'davanagere'; 'gulbarga' = 'kalaburagi'
    'karwar' = 'uttara_kannada'; 'mysore' = 'mysuru'; 'shimoga' = 'shivamogga'
    'south_canara' = 'dakshina_kannada'; 'tumkur' = 'tumakuru'
    'yadgiri' = 'yadgir'; 'vijayanagar' = 'vijayanagara'; 'hosapete' = 'vijayanagara'
}
if ($Only) {
    $wanted = $Only.Split(',') | ForEach-Object {
        $key = $_.Trim().ToLower().Replace(' ', '_')
        if ($aliases.ContainsKey($key)) { $aliases[$key] } else { $key }
    } | Where-Object { $_ }
    $districts = @($districts | Where-Object { $wanted -contains $_ })
    if ($districts.Count -eq 0) {
        Write-Error "No Karnataka districts matched -Only '$Only'."
        exit 1
    }
}

$dateTag = Get-Date -Format 'yyyyMMdd'

foreach ($d in $districts) {
    $outDir = Join-Path $root "${d}_strips_${dateTag}"
    Write-Host "`n=== Karnataka District: $d (workers=$Workers, tabs=$ParallelTabs) ===" -ForegroundColor Cyan

    $runArgs = @(
        (Join-Path $root 'run_talukas_5q.py'),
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
        & $python (Join-Path $root 'merge_district_delivery.py') `
            --district $d `
            --run-dir $outDir `
            --out (Join-Path $root "${d}_mobile_all.xlsx") `
            --clean-out (Join-Path $root "${d}_mobile_clean.xlsx")
    }
}
