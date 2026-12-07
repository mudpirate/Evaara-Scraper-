# Waits for the Pune strip queue to finish, then resumes Ahilyanagar
# from the strips that crashed in the 2026-12-06 network-drop run:
#   strip_16, strip_19, strip_20, strip_25, strip_26, strip_27
#
# 19/20/25/26 already have _partial.xlsx checkpoints (auto-seeded by
# run_talukas_5q.py). 16 and 27 only have the older .prev workbook, so it is
# copied to _partial.xlsx first to avoid re-extracting those shops.

$ErrorActionPreference = 'Stop'
$root = 'C:\Users\nom\Evaara-Scraper-\google_scraper'
$out = Join-Path $root 'ahilyanagar_strips_20261204'
$log = Join-Path $out '_logs\resume_20261207.log'
$py = 'C:\Users\Nom\AppData\Local\Programs\Python\Python313\python.exe'
if (-not (Test-Path $py)) { $py = 'python' }

function Say([string]$msg) {
    $line = "[$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')] $msg"
    Write-Host $line
    Add-Content -Path $log -Value $line
}

# 1) Wait until no strip queue is running (the Pune recovery holds the lock).
Say 'waiting for the Pune strip queue to finish...'
while (Get-CimInstance Win32_Process -Filter "Name='python.exe'" |
       Where-Object { $_.CommandLine -like '*run_talukas_5q.py*' }) {
    Start-Sleep -Seconds 30
}
Say 'Pune queue finished; starting Ahilyanagar recovery'

# 2) Seed strips that only have a .prev workbook.
foreach ($n in '16', '27') {
    $partial = Join-Path $out "strip_${n}_mobile_all_partial.xlsx"
    $prev = Join-Path $out "strip_${n}_mobile_all.prev.xlsx"
    if ((Test-Path $prev) -and -not (Test-Path $partial)) {
        Copy-Item $prev $partial
        Say "seeded strip_$n from strip_${n}_mobile_all.prev.xlsx"
    }
}

# 3) Resume the crashed strips (auto-seeds from _partial.xlsx).
Set-Location $root
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
& $py run_talukas_5q.py --district ahilyanagar --out-dir $out --workers 4 `
    --only strip_16,strip_19,strip_20,strip_25,strip_26,strip_27 *>> $log
Say "Ahilyanagar recovery finished (exit code $LASTEXITCODE)"
