# Run ONLY strips 11 and 12 of Bengaluru Urban.
# 4 workers, 2 parallel tabs.  This is a partial district selection, so it
# deliberately does NOT create bengaluru_urban_mobile_all.xlsx.
#
# The canonical out-dir is kept so a later run of the remaining strips can
# resume in place and merge the whole district once all 12 strips exist.
# Existing final strip workbooks are skipped by run_talukas_5q.py.

$ErrorActionPreference = 'Continue'
$root = 'C:\Users\Admin\Evaara-Scraper-\google_scraper'
$py   = "$env:LOCALAPPDATA\Programs\Python\Python313\python.exe"
if (-not (Test-Path $py)) { $py = 'python' }
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
$env:PYTHONUNBUFFERED = '1'

$log = Join-Path $root '_logs\karnataka_bengaluru_urban_strips_11_12_20261221.log'
$tag = '20261221'
$verifier = Join-Path $root '_verify_district_strips.py'
$outDir = Join-Path $root "bengaluru_urban_strips_$tag"
$selected = '11,12'

function Log([string]$msg) {
    Add-Content -Path $log -Value "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')  $msg" -Encoding UTF8
}

$runMutex = New-Object System.Threading.Mutex($false, 'EvaaraKarnatakaBengaluruUrbanStrips1112Mutex')
$hasMutex = $false
try {
    $hasMutex = $runMutex.WaitOne(0)
} catch [System.Threading.AbandonedMutexException] {
    $hasMutex = $true
}
if (-not $hasMutex) {
    Log 'Another strips 11/12 runner is already active; this instance exits'
    exit 0
}

function Test-Online {
    try {
        $r = Invoke-WebRequest -Uri 'https://www.google.com/generate_204' -UseBasicParsing -TimeoutSec 15
        return ($r.StatusCode -eq 204 -or $r.StatusCode -eq 200)
    } catch {
        return $false
    }
}

function Wait-Online([int]$maxMinutes = 360) {
    $deadline = (Get-Date).AddMinutes($maxMinutes)
    $nextLog = Get-Date
    while ((Get-Date) -lt $deadline) {
        if (Test-Online) { return $true }
        if ((Get-Date) -ge $nextLog) {
            Log 'NET offline - waiting for connectivity'
            $nextLog = (Get-Date).AddMinutes(5)
        }
        Start-Sleep -Seconds 30
    }
    return $false
}

function Inspect-Selected {
    $json = & $py $verifier --district bengaluru_urban --run-dir $outDir `
        --merged (Join-Path $root 'bengaluru_urban_mobile_all.xlsx') --strips $selected
    if ($LASTEXITCODE -ne 0) { return $null }
    return ($json | ConvertFrom-Json)
}

Log 'RUN started - bengaluru_urban strips 11,12 only (workers=4 tabs=2)'

$active = @(Get-CimInstance Win32_Process -Filter "Name='python.exe'" |
    Where-Object { $_.CommandLine -match 'run_talukas_5q\.py|scrape\.py' })
if ($active.Count -gt 0) {
    Log 'BUSY - another scraper is already running; aborting (task may retry)'
    exit 1
}

$needRetry = $false
$stopAll = $false

for ($round = 1; $round -le 4; $round++) {
    $active = @(Get-CimInstance Win32_Process -Filter "Name='python.exe'" |
        Where-Object { $_.CommandLine -match 'run_talukas_5q\.py|scrape\.py' })
    if ($active.Count -gt 0) {
        Log 'BUSY - another scraper is already active; aborting (task may retry)'
        $needRetry = $true
        break
    }
    Log "RUN round=$round starting"
    if (-not (Wait-Online 360)) {
        Log 'OFFLINE - retry will be handled by the scheduled task restart'
        $needRetry = $true
        break
    }

    & $py (Join-Path $root 'run_talukas_5q.py') --district bengaluru_urban `
        --only strip_11,strip_12 --workers 4 --parallel-tabs 2 --out-dir $outDir 2>&1 |
        Add-Content -Path $log -Encoding UTF8
    $code = $LASTEXITCODE
    Log "RUN round=$round finished exit=$code"

    if ($code -eq 2) {
        Log 'CAPTCHA - stopped. Solve it, then start task EvaaraKarnatakaBengaluruUrbanStrips1112 again.'
        $stopAll = $true
        break
    }

    $info = Inspect-Selected
    if ($null -eq $info -or $info.error) {
        Log "INSPECT error: $($info.error)"
        $needRetry = $true
        break
    }
    $missing = if ($info.missing.Count) { $info.missing -join ',' } else { '-' }
    $corrupt = if ($info.corrupt.Count) { $info.corrupt -join '; ' } else { '-' }
    Log "STATUS strips=11,12 present=$($info.present)/2 rows=$($info.rows_total) missing=[$missing] corrupt=[$corrupt]"
    if ($info.present -eq 2 -and $info.corrupt.Count -eq 0) {
        Log 'STRIPS 11,12 complete - partial selection, NO district merge'
        $needRetry = $false
        break
    }
    $needRetry = $true
    Start-Sleep -Seconds 30
}

if ($stopAll) { exit 0 }
if ($needRetry) {
    Log 'RUN finished with retry needed (exit 1)'
    exit 1
}
Log 'RUN finished'
