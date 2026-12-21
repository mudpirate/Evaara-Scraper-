# Run Bengaluru Rural (canonical slug: bengaluru_north) with 4 workers,
# 2 parallel tabs, fixed out-dir so restarts resume finished strips and
# partial checkpoints instead of re-scraping.
#
# Bengaluru Rural is renamed Bengaluru North in the Karnataka polygon set;
# the runner and merger both accept the old alias, but canonical output names
# are bengaluru_north_*.xlsx.
#
# A merge happens only after every expected strip_XX_mobile_all.xlsx exists
# and opens cleanly. Exit code 1 alone is not enough: it also happens for
# legitimate EMPTY strips, while missing/offline strips must never be merged.

$ErrorActionPreference = 'Continue'
$root = 'C:\Users\Admin\Evaara-Scraper-\google_scraper'
$py   = "$env:LOCALAPPDATA\Programs\Python\Python313\python.exe"
if (-not (Test-Path $py)) { $py = 'python' }
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
$env:PYTHONUNBUFFERED = '1'

$log = Join-Path $root '_logs\karnataka_bengaluru_north_20261220.log'
$tag = '20261220'
$verifier = Join-Path $root '_verify_district_strips.py'
$districts = @('bengaluru_north')

function Log([string]$msg) {
    Add-Content -Path $log -Value "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')  $msg" -Encoding UTF8
}

$runMutex = New-Object System.Threading.Mutex($false, 'EvaaraKarnatakaBengaluruNorth20261220Mutex')
$hasMutex = $false
try {
    $hasMutex = $runMutex.WaitOne(0)
} catch [System.Threading.AbandonedMutexException] {
    $hasMutex = $true
}
if (-not $hasMutex) {
    Log 'Another bengaluru_north runner is already active; this instance exits'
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

function Inspect-District([string]$d) {
    $outDir = Join-Path $root "${d}_strips_$tag"
    $merged = Join-Path $root "${d}_mobile_all.xlsx"
    $json = & $py $verifier --district $d --run-dir $outDir --merged $merged
    if ($LASTEXITCODE -ne 0) {
        Log "INSPECT $d verifier failed exit=$LASTEXITCODE"
        return $null
    }
    return ($json | ConvertFrom-Json)
}

function Quarantine-File([string]$path, [string]$why) {
    if (-not (Test-Path $path)) { return }
    $dst = "$path.incomplete_$why"
    if (Test-Path $dst) {
        $dst = "$path.incomplete_${why}_$(Get-Date -Format HHmmss)"
    }
    Move-Item -LiteralPath $path -Destination $dst
    Log "QUARANTINE $(Split-Path $path -Leaf) -> $(Split-Path $dst -Leaf)"
}

function Describe([object]$info) {
    $missing = if ($info.missing.Count) { $info.missing -join ',' } else { '-' }
    $corrupt = if ($info.corrupt.Count) { $info.corrupt -join '; ' } else { '-' }
    return "expected=$($info.expected) present=$($info.present) rows=$($info.rows_total) missing=[$missing] corrupt=[$corrupt] merged_exists=$($info.merged_exists) merged_ok=$($info.merged_ok) merged_rows=$($info.merged_rows)"
}

Log "RUN started - Bengaluru Rural alias -> bengaluru_north (workers=4 tabs=2 tag=$tag)"

# Never start alongside another scraper.
$active = @(Get-CimInstance Win32_Process -Filter "Name='python.exe'" |
    Where-Object { $_.CommandLine -match 'run_talukas_5q\.py|scrape\.py' })
if ($active.Count -gt 0) {
    Log 'BUSY - another scraper is already running; aborting (task may retry)'
    exit 1
}

$stopAll = $false
$needRetry = $false

foreach ($d in $districts) {
    if ($stopAll) { break }
    $outDir = Join-Path $root "${d}_strips_$tag"
    $merged = Join-Path $root "${d}_mobile_all.xlsx"
    $clean = Join-Path $root "${d}_mobile_clean.xlsx"
    $statusFile = Join-Path $outDir '_logs\status.txt'

    Log "DISTRICT start $d (workers=4 tabs=2 out=$([IO.Path]::GetFileName($outDir)))"

    if (Test-Path $statusFile) {
        $info = Inspect-District $d
        if ($null -ne $info -and -not $info.error -and
            $info.present -eq $info.expected -and $info.corrupt.Count -eq 0 -and $info.merged_ok) {
            Log "SKIP $d (all strips complete and merged workbook valid rows=$($info.merged_rows))"
            continue
        }
        if ($null -ne $info -and -not $info.error -and
            ($info.present -ne $info.expected -or $info.corrupt.Count -gt 0)) {
            Quarantine-File $merged 'partialstrips'
            Quarantine-File $clean 'partialstrips'
        }
    } elseif (Test-Path $merged) {
        Quarantine-File $merged 'partialstrips'
        Quarantine-File $clean 'partialstrips'
    }

    $round = 0
    while ($round -lt 4) {
        $round++
        $active = @(Get-CimInstance Win32_Process -Filter "Name='python.exe'" |
            Where-Object { $_.CommandLine -match 'run_talukas_5q\.py|scrape\.py' })
        if ($active.Count -gt 0) {
            Log "BUSY $d - another scraper is already active; aborting (task may retry)"
            $stopAll = $true
            $needRetry = $true
            break
        }
        Log "DISTRICT scrape $d round=$round starting"
        if (-not (Wait-Online 360)) {
            Log "OFFLINE $d - retry will be handled by the scheduled task restart"
            $needRetry = $true
            break
        }
        & $py (Join-Path $root 'run_talukas_5q.py') --district $d --workers 4 --parallel-tabs 2 --out-dir $outDir 2>&1 |
            Add-Content -Path $log -Encoding UTF8
        $code = $LASTEXITCODE
        Log "DISTRICT scrape finished $d exit=$code round=$round"

        if ($code -eq 2) {
            Log "CAPTCHA in $d - chain stopped. Solve it, then start task EvaaraKarnatakaBengaluruNorth20261220 again."
            $stopAll = $true
            break
        }

        $info = Inspect-District $d
        if ($null -eq $info -or $info.error) {
            Log "DISTRICT $d inspect error after scrape: $($info.error)"
            $needRetry = $true
            break
        }
        Log "STATUS $d $((Describe $info))"
        if ($info.present -eq $info.expected -and $info.corrupt.Count -eq 0) { break }
        Start-Sleep -Seconds 30
    }

    if ($stopAll) { break }

    if ($null -eq $info -or $info.error -or $info.present -ne $info.expected -or $info.corrupt.Count -gt 0) {
        Log "INCOMPLETE $d - not merging; $((Describe $info))"
        $needRetry = $true
        break
    }

    if ($info.merged_ok) {
        Log "MERGED-OK $d already exists rows=$($info.merged_rows)"
        continue
    }
    if ($info.merged_exists) {
        Quarantine-File $merged 'unreadable'
        Quarantine-File $clean 'unreadable'
    }

    Log "DISTRICT merge $d starting"
    & $py (Join-Path $root 'merge_district_delivery.py') --district $d --run-dir $outDir `
        --out $merged --clean-out $clean 2>&1 | Add-Content -Path $log -Encoding UTF8
    $mergeCode = $LASTEXITCODE
    $info = Inspect-District $d
    Log "DISTRICT merged $d exit=$mergeCode verify: $((Describe $info))"
    if ($mergeCode -ne 0 -or $null -eq $info -or -not $info.merged_ok) {
        Log "MERGE-FAILED $d"
        $needRetry = $true
        break
    }
    Log "MERGED-OK $d rows=$($info.merged_rows)"
    Start-Sleep -Seconds 20
}

if ($needRetry) {
    Log 'RUN finished with retry needed (exit 1)'
    exit 1
}
Log 'RUN finished'
