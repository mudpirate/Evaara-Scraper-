# Run three Karnataka districts one by one, then merge each:
#   chamarajanagara -> chikkaballapura -> chikkamagaluru
# 4 workers, 2 parallel tabs, fixed out-dir tag so a restart resumes
# finished strips and partial checkpoints instead of re-scraping.

$ErrorActionPreference = 'Continue'
$root = 'C:\Users\Admin\Evaara-Scraper-\google_scraper'
$py   = "$env:LOCALAPPDATA\Programs\Python\Python313\python.exe"
if (-not (Test-Path $py)) { $py = 'python' }
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
$env:PYTHONUNBUFFERED = '1'

$log = Join-Path $root '_logs\karnataka_3districts_20261219.log'
$tag = '20261219'

function Log([string]$msg) {
    Add-Content -Path $log -Value "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')  $msg" -Encoding UTF8
}

$districts = @('chamarajanagara', 'chikkaballapura', 'chikkamagaluru')

Log "RUN started - districts: $($districts -join ' -> ') (workers=4 tabs=2 tag=$tag)"

foreach ($d in $districts) {
    $merged = Join-Path $root "${d}_mobile_all.xlsx"
    $outDir = Join-Path $root "${d}_strips_$tag"

    if (Test-Path $merged) {
        Log "SKIP $d (merged workbook already exists)"
        continue
    }

    Log "DISTRICT start $d -> $([IO.Path]::GetFileName($outDir))"
    & $py (Join-Path $root 'run_talukas_5q.py') --district $d --workers 4 --parallel-tabs 2 --out-dir $outDir 2>&1 |
        Add-Content -Path $log -Encoding UTF8
    $runCode = $LASTEXITCODE
    Log "DISTRICT scrape finished $d exit=$runCode"

    if ($runCode -eq 2) {
        Log "CAPTCHA in $d - queue stopped. Solve it, then start task EvaaraKarnatakaChain3 again."
        break
    }

    & $py (Join-Path $root 'merge_district_delivery.py') --district $d --run-dir $outDir `
        --out $merged --clean-out (Join-Path $root "${d}_mobile_clean.xlsx") 2>&1 |
        Add-Content -Path $log -Encoding UTF8
    Log "DISTRICT merged $d exit=$LASTEXITCODE"

    Start-Sleep -Seconds 20
}

Log 'RUN finished'
