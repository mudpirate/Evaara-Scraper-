# Run the 6 remaining districts sequentially in strip mode (5 queries, incl.
# smartphone accessories), then merge each into <district>_mobile_all.xlsx
# and <district>_mobile_clean.xlsx.
#
# Order is smallest-first by clipped cells: mumbai_city (10), mumbai_suburban
# (26), thane (191), kolhapur (341), nagpur (418), chhatrapati_sambhajinagar
# (431). Metros will split far beyond those base counts (120-cap -> z18);
# that is expected. Do NOT raise to z19 as a starting setting (see RUNBOOK /
# audit notes); z19 is only for seeded reruns of cap-limited strips.
#
# Usage:
#   run_mumbai_thane_kolhapur_nagpur_sambhajinagar.cmd
#   run_mumbai_thane_kolhapur_nagpur_sambhajinagar.cmd -Workers 4 -ParallelTabs 3
#   run_mumbai_thane_kolhapur_nagpur_sambhajinagar.cmd -Only mumbai_city,thane
#   run_mumbai_thane_kolhapur_nagpur_sambhajinagar.cmd -DryRun
#
# Notes:
# - Run ONLY ONE scraper instance at a time (captcha risk on shared IP).
# - Keep the window open and the machine awake; closing it stops the run
#   (partials checkpoint per cell, so a rerun resumes where it stopped).
# - On CAPTCHA: solve it in a visible browser, then rerun with -Only <district>.
# - Kolhapur: results are missing on this PC. Before running it, check the
#   laptop's maharashtra_districts\kolhapur_mobile_all.xlsx - if it exists
#   there, copy it over instead of re-scraping (use -Only to skip kolhapur).
# - Progress per district: <district>_strips_<yyyyMMdd>\_logs\status.txt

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

$districts = @('mumbai_city', 'mumbai_suburban', 'thane', 'kolhapur', 'nagpur', 'chhatrapati_sambhajinagar')
if ($Only) {
    $wanted = $Only.Split(',') | ForEach-Object { $_.Trim().ToLower().Replace(' ', '_') } | Where-Object { $_ }
    $districts = @($districts | Where-Object { $wanted -contains $_ })
    if ($districts.Count -eq 0) {
        Write-Error "No districts matched -Only '$Only'. Valid: $((@('mumbai_city', 'mumbai_suburban', 'thane', 'kolhapur', 'nagpur', 'chhatrapati_sambhajinagar')) -join ', ')"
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
