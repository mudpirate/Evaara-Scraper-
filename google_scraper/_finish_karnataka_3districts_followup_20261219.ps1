# Wait for the running 3-district chain to end, then make sure
# chikkaballapura and chikkamagaluru are complete before accepting their
# merged workbooks.  Chikkaballapura was merged while offline with 9/15
# strips missing, and the original chain script merges on exit code 1 too.
#
# For each district:
#   - all expected strip_XX_mobile_all.xlsx files must exist and open;
#   - a merged workbook must not exist unless all strips are present;
#   - resume missing strips with the existing checkpoints, then merge.
# Empties (0 shops, workbook still written) are valid and count as complete.

$ErrorActionPreference = 'Continue'
$root = 'C:\Users\Admin\Evaara-Scraper-\google_scraper'
$py   = "$env:LOCALAPPDATA\Programs\Python\Python313\python.exe"
if (-not (Test-Path $py)) { $py = 'python' }
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
$env:PYTHONUNBUFFERED = '1'

$log = Join-Path $root '_logs\karnataka_3districts_followup_20261219.log'
$tag = '20261219'
$verifier = Join-Path $root '_verify_district_strips.py'
$districts = @('chikkaballapura', 'chikkamagaluru')

function Log([string]$msg) {
    Add-Content -Path $log -Value "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')  $msg" -Encoding UTF8
}

# Only one followup watcher may run, even if both the one-time and logon
# triggers fire close together.
$watcherMutex = New-Object System.Threading.Mutex($false, 'EvaaraKarnatakaChain3FollowupMutex')
$hasMutex = $false
try {
    $hasMutex = $watcherMutex.WaitOne(0)
} catch [System.Threading.AbandonedMutexException] {
    $hasMutex = $true
}
if (-not $hasMutex) {
    Log 'Another followup watcher is already active; this instance exits'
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

Log 'FOLLOWUP watcher started'

# 1) Wait for the currently running chain (chikkamagaluru) to finish.
$chainDone = $false
$waitDeadline = (Get-Date).AddHours(18)
while ((Get-Date) -lt $waitDeadline) {
    $runners = @(Get-CimInstance Win32_Process -Filter "Name='python.exe'" |
        Where-Object { $_.CommandLine -match 'run_talukas_5q\.py' })
    $chains = @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" |
        Where-Object { $_.CommandLine -match '_run_karnataka_3districts_20261219\.ps1' })
    if ($runners.Count -eq 0 -and $chains.Count -eq 0) { $chainDone = $true; break }
    Start-Sleep -Seconds 30
}
if (-not $chainDone) {
    Log 'WAIT TIMEOUT - chain/runner still active after 18h; followup exits without launching'
    exit 0
}
Log 'Previous chain/runner no longer running; waiting 15s for cleanup'
Start-Sleep -Seconds 15

$stopAll = $false
$needRetry = $false

foreach ($d in $districts) {
    if ($stopAll) { break }
    $outDir = Join-Path $root "${d}_strips_$tag"
    $merged = Join-Path $root "${d}_mobile_all.xlsx"
    $clean = Join-Path $root "${d}_mobile_clean.xlsx"

    Log "DISTRICT check $d"
    $info = Inspect-District $d
    if ($null -eq $info -or $info.error) {
        Log "DISTRICT $d inspect error: $($info.error)"
        $needRetry = $true
        break
    }
    Log "STATUS $d $((Describe $info))"

    # If strips are incomplete, any existing merged workbook is partial.
    if ($info.present -ne $info.expected -or $info.corrupt.Count -gt 0) {
        Quarantine-File $merged 'partialstrips'
        Quarantine-File $clean 'partialstrips'
    }

    $round = 0
    while (($info.present -ne $info.expected -or $info.corrupt.Count -gt 0) -and $round -lt 4) {
        $round++
        $active = @(Get-CimInstance Win32_Process -Filter "Name='python.exe'" |
            Where-Object { $_.CommandLine -match 'run_talukas_5q\.py' })
        if ($active.Count -gt 0) {
            Log "BUSY $d - another runner is already active; aborting without launching"
            $stopAll = $true
            $needRetry = $true
            break
        }
        Log "RESUME $d round=$round starting"
        if (-not (Wait-Online 360)) {
            Log "OFFLINE $d - retry will be handled by the scheduled task restart"
            $needRetry = $true
            break
        }
        & $py (Join-Path $root 'run_talukas_5q.py') --district $d --workers 4 --parallel-tabs 2 --out-dir $outDir 2>&1 |
            Add-Content -Path $log -Encoding UTF8
        $code = $LASTEXITCODE
        Log "RESUME $d round=$round finished exit=$code"
        $info = Inspect-District $d
        if ($null -eq $info -or $info.error) {
            Log "DISTRICT $d inspect error after resume: $($info.error)"
            $needRetry = $true
            break
        }
        Log "STATUS $d $((Describe $info))"
        if ($code -eq 2) {
            Log "CAPTCHA $d stopAll=true"
            $stopAll = $true
            break
        }
        if ($info.present -eq $info.expected -and $info.corrupt.Count -eq 0) { break }
        Start-Sleep -Seconds 30
    }

    if ($stopAll) { break }

    if ($null -eq $info -or $info.error -or $info.present -ne $info.expected -or $info.corrupt.Count -gt 0) {
        Log "INCOMPLETE $d - not merging; $((Describe $info))"
        $needRetry = $true
        break
    }

    # All strip workbooks are complete.  Accept an existing valid merged file,
    # otherwise quarantine anything broken and run the normal merge.
    if ($info.merged_ok) {
        Log "MERGED-OK $d already exists rows=$($info.merged_rows)"
        continue
    }
    if ($info.merged_exists) {
        Quarantine-File $merged 'unreadable'
        Quarantine-File $clean 'unreadable'
    }

    Log "MERGE $d starting"
    & $py (Join-Path $root 'merge_district_delivery.py') --district $d --run-dir $outDir `
        --out $merged --clean-out $clean 2>&1 | Add-Content -Path $log -Encoding UTF8
    $mergeCode = $LASTEXITCODE
    $info = Inspect-District $d
    Log "MERGE $d exit=$mergeCode verify: $((Describe $info))"
    if ($mergeCode -ne 0 -or $null -eq $info -or -not $info.merged_ok) {
        Log "MERGE-FAILED $d"
        $needRetry = $true
        break
    } else {
        Log "MERGED-OK $d rows=$($info.merged_rows)"
    }
    Start-Sleep -Seconds 20
}

if ($needRetry) {
    Log 'FOLLOWUP finished with retry needed (exit 1)'
    exit 1
}
Log 'FOLLOWUP finished'
