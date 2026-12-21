# Chain watcher: waits for Belagavi -> Bidar to finish, then runs the
# remaining 27 Karnataka districts one by one (4 workers, 2 parallel tabs).
#
# - If the Belagavi/Bidar job dies before bidar_mobile_all.xlsx exists, the
#   resume job is re-started (it is resumable from its checkpoints).
# - Every district uses a fixed out-dir (<district>_strips_20261218) so a
#   restart resumes finished strips and partial checkpoints instead of
#   re-scraping.
# - Districts whose merged <district>_mobile_all.xlsx already exists are skipped.
# - Exit code 2 from a district runner = CAPTCHA: the chain stops so it can be
#   solved, then this script can simply be started again.

$ErrorActionPreference = 'Continue'
$root = 'C:\Users\Admin\Evaara-Scraper-\google_scraper'
$py   = "$env:LOCALAPPDATA\Programs\Python\Python313\python.exe"
if (-not (Test-Path $py)) { $py = 'python' }
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
$env:PYTHONUNBUFFERED = '1'

$log = Join-Path $root '_logs\karnataka_remaining_20261218.log'
$tag = '20261218'

function Log([string]$msg) {
    $line = "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')  $msg"
    Add-Content -Path $log -Value $line -Encoding UTF8
}

function Queue-Running {
    $task = Get-ScheduledTask -TaskName 'EvaaraKarnatakaBelagaviBidarResume' -ErrorAction SilentlyContinue
    $taskRunning = $task -and ($task.State -eq 'Running')
    $procs = @(Get-CimInstance Win32_Process -Filter "Name='python.exe'" -ErrorAction SilentlyContinue |
        Where-Object { $_.CommandLine -match 'run_talukas_5q|scrape\.py' })
    return ($taskRunning -or $procs.Count -gt 0)
}

Log 'CHAIN watcher started - waiting for Belagavi -> Bidar to complete'

# ---- Phase 1: wait for Bidar, self-healing the Belagavi/Bidar job ----------
$bidar = Join-Path $root 'bidar_mobile_all.xlsx'
while (-not (Test-Path $bidar)) {
    if (-not (Queue-Running)) {
        Log 'CHAIN belagavi/bidar job is down and Bidar is not merged - restarting resume job'
        try { Start-ScheduledTask -TaskName 'EvaaraKarnatakaBelagaviBidarResume' } catch { Log "CHAIN restart failed: $_" }
        Start-Sleep -Seconds 30
    }
    Start-Sleep -Seconds 60
}
Log 'CHAIN Bidar complete (bidar_mobile_all.xlsx present)'
Start-Sleep -Seconds 60   # let the scraper lock clear

# ---- Phase 2: requested districts, in this exact order -------------------
$districts = @(
    'mysuru', 'kolar', 'koppal', 'mandya'
)

Log "CHAIN starting $($districts.Count) districts: $($districts -join ', ')"

foreach ($d in $districts) {
    $merged = Join-Path $root "${d}_mobile_all.xlsx"
    $outDir = Join-Path $root "${d}_strips_$tag"

    if (Test-Path $merged) {
        Log "SKIP $d (merged workbook already exists)"
        continue
    }

    Log "DISTRICT start $d (workers=4 tabs=2 out=$([IO.Path]::GetFileName($outDir)))"
    & $py (Join-Path $root 'run_talukas_5q.py') --district $d --workers 4 --parallel-tabs 2 --out-dir $outDir 2>&1 |
        Add-Content -Path $log -Encoding UTF8
    $runCode = $LASTEXITCODE
    Log "DISTRICT scrape finished $d exit=$runCode"

    if ($runCode -eq 2) {
        Log "CAPTCHA in $d - chain stopped. Solve it, then start task EvaaraKarnatakaChainRemaining again."
        break
    }

    & $py (Join-Path $root 'merge_district_delivery.py') --district $d --run-dir $outDir `
        --out $merged --clean-out (Join-Path $root "${d}_mobile_clean.xlsx") 2>&1 |
        Add-Content -Path $log -Encoding UTF8
    Log "DISTRICT merged $d exit=$LASTEXITCODE"

    Start-Sleep -Seconds 20
}

Log 'CHAIN finished'
