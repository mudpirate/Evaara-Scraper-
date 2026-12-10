# Yavatmal -> Beed -> Buldhana strip queue (5 queries, 4 workers, resumable).
#
#   .\run_yavatmal_beed_buldhana.ps1                 # run all three, 4 workers
#   .\run_yavatmal_beed_buldhana.ps1 -Workers 3      # share the Wi-Fi
#   .\run_yavatmal_beed_buldhana.ps1 -DryRun         # show the plan, do nothing
#   .\run_yavatmal_beed_buldhana.ps1 -Districts beed # just one district
#   .\run_yavatmal_beed_buldhana.ps1 -RunTag 20261209 -RetryRounds 2
#
# Per district, after the main run:
#   1. retry every strip with no final workbook using a brand-new Chrome
#      profile prefix (a stale profile was the cause of the earlier code=4 wall)
#   2. promote any remaining non-empty *_partial.xlsx to a final workbook so
#      its rows are not lost (same policy used for Chandrapur/Akola)
#   3. merge       -> <district>_mobile_all.xlsx
#      recovery    -> <district>_mobile_recovered.xlsx  (filtered_out harvest)
#      combined    -> <district>_mobile_full.xlsx       (scraped + recovered)
#
# Exit codes: 0 queue finished, 1 setup/network problem, 2 captcha (solve, rerun).
# Everything is resumable: rerun the same command and finished strips are skipped.

param(
    [int]$Workers = 4,
    [string]$RunTag = '20261209',
    [string[]]$Districts = @('yavatmal', 'beed', 'buldhana'),
    [int]$RetryRounds = 2,
    [int]$RetryPauseSeconds = 45,
    [switch]$SkipPost,
    [switch]$DryRun
)

$ErrorActionPreference = 'Continue'

# Accept "-Districts a,b,c" as well as a real array (command-line binding can
# deliver one comma-joined string).
if ($Districts.Count -eq 1 -and $Districts[0] -match ',') {
    $Districts = @($Districts[0].Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
}

$root   = $PSScriptRoot
$python = "$env:LOCALAPPDATA\Programs\Python\Python313\python.exe"
if (-not (Test-Path $python)) { $python = 'python' }

# Task Scheduler starts in System32: every helper below is invoked by a
# relative filename, so pin the working directory first.
Set-Location -LiteralPath $root
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }

$logDir = Join-Path $root '_logs'
if (-not $DryRun) { New-Item -ItemType Directory -Force -Path $logDir | Out-Null }
$logPath = Join-Path $logDir ("next3_{0}.log" -f $RunTag)
$summaryPath = Join-Path $logDir ("next3_{0}_summary.txt" -f $RunTag)

function Write-Log([string]$Message) {
    $line = '{0}  {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
    if (-not $DryRun) { Add-Content -Path $logPath -Value $line -Encoding utf8 }
    Write-Host $line
}

function Invoke-Py {
    param([string[]]$PyArgs, [string]$LogFile)
    Write-Log ('RUN python ' + ($PyArgs -join ' '))
    if ($DryRun) { return 0 }
    & $python @PyArgs 2>&1 | Tee-Object -FilePath $LogFile -Append | Out-Host
    return $LASTEXITCODE
}

function Get-StripCount([string]$District) {
    $out = & $python 'run_talukas_5q.py' '--district' $District '--dry-run' 2>&1 | Out-String
    $m = [regex]::Match($out, 'units=(\d+)')
    if ($m.Success) { return [int]$m.Groups[1].Value }
    return 0
}

function Get-MissingStrips([string]$Dir, [int]$Total) {
    $out = & $python 'finalize_district.py' '--dir' $Dir '--strips' "$Total" 2>&1
    $slugs = @()
    foreach ($line in @($out)) {
        $m = [regex]::Match([string]$line, '^missing (strip_\d+)')
        if ($m.Success) { $slugs += $m.Groups[1].Value }
    }
    return ,$slugs
}

Write-Log '================ next districts queue ================'
Write-Log ("python : {0}" -f $python)
Write-Log ("workers: {0}   tag: {1}   retry rounds: {2}" -f $Workers, $RunTag, $RetryRounds)
Write-Log ("order  : {0}" -f ($Districts -join ' -> '))
if ($DryRun) { Write-Log 'DRY RUN - nothing will be launched' }

$busy = @(Get-CimInstance Win32_Process -Filter "Name='python.exe'" |
    Where-Object { $_.CommandLine -match 'run_talukas_5q|scrape\.py' })
if ($busy.Count -gt 0 -and -not $DryRun) {
    Write-Log ("ABORT: a scraper is already running (PID {0}). Let it finish first." -f $busy[0].ProcessId)
    exit 1
}

$results = @()
$hadFailure = $false

foreach ($district in $Districts) {
    $slug = $district.Trim().ToLower()
    $dir = Join-Path $root ("{0}_strips_{1}" -f $slug, $RunTag)
    $distLogs = Join-Path $dir '_logs'
    $polygon = Join-Path $root ("maharashtra\polygons\{0}.geojson" -f $slug)

    if (-not (Test-Path $polygon)) {
        Write-Log ("SKIP {0}: missing polygon {1}" -f $slug, $polygon)
        continue
    }
    if (-not $DryRun) { New-Item -ItemType Directory -Force -Path $distLogs | Out-Null }

    $total = Get-StripCount $slug
    if ($total -lt 1) {
        Write-Log ("SKIP {0}: could not determine strip count from a dry run" -f $slug)
        continue
    }
    Write-Log ("DISTRICT {0}: {1} strips -> {2}" -f $slug, $total, $dir)

    $mainLog = Join-Path $distLogs 'queue_runner.log'
    $code = Invoke-Py -PyArgs @('run_talukas_5q.py', '--district', $slug,
        '--workers', "$Workers", '--out-dir', $dir) -LogFile $mainLog
    Write-Log ("DISTRICT {0}: main run exit={1}" -f $slug, $code)

    if ($code -eq 2) {
        Write-Log 'CAPTCHA detected - queue stopped. Solve it in a visible browser, then rerun this script (resumable).'
        exit 2
    }

    if (-not $DryRun -and (Test-Path $mainLog)) {
        $tail = Get-Content $mainLog -Tail 60 | Out-String
        if ($tail -match 'Browser network/DNS failure') {
            Write-Log ("DISTRICT {0}: network/DNS failure detected - stopping the queue." -f $slug)
            exit 1
        }
    }

    if ($DryRun) {
        Write-Log ("DRY RUN {0}: would retry missing strips up to {1} round(s) with fresh profiles" -f $slug, $RetryRounds)
        Write-Log ("DRY RUN {0}: would promote checkpoints, merge, recover and build the combined master" -f $slug)
        continue
    }

    $missing = Get-MissingStrips $dir $total
    for ($round = 1; $round -le $RetryRounds -and $missing.Count -gt 0; $round++) {
        Write-Log ("DISTRICT {0}: retry round {1}/{2} for {3}" -f $slug, $round, $RetryRounds, ($missing -join ','))
        Start-Sleep -Seconds $RetryPauseSeconds
        $prefix = "profile_{0}_retry{1}_w" -f $slug, $round
        $retryLog = Join-Path $distLogs ("queue_retry_round{0}.log" -f $round)
        $rcode = Invoke-Py -PyArgs @('run_talukas_5q.py', '--district', $slug,
            '--workers', "$Workers", '--only', ($missing -join ','),
            '--profile-prefix', $prefix, '--out-dir', $dir) -LogFile $retryLog
        Write-Log ("DISTRICT {0}: retry round {1} exit={2}" -f $slug, $round, $rcode)
        if ($rcode -eq 2) {
            Write-Log 'CAPTCHA detected during retry - queue stopped. Solve it, then rerun (resumable).'
            exit 2
        }
        $missing = Get-MissingStrips $dir $total
    }

    $finalizeLog = Join-Path $distLogs 'queue_finalize.log'
    $null = Invoke-Py -PyArgs @('finalize_district.py', '--dir', $dir,
        '--strips', "$total", '--promote') -LogFile $finalizeLog
    $missingAfter = Get-MissingStrips $dir $total
    if ($missingAfter.Count -gt 0) {
        Write-Log ("DISTRICT {0}: WARNING still missing after promotion: {1}" -f $slug, ($missingAfter -join ','))
        $hadFailure = $true
    }

    $scraped = 0
    $recovered = 0
    $shops = 0
    $phone = 0

    if (-not $SkipPost) {
        $postLog = Join-Path $distLogs 'queue_post.log'
        $finalCount = @(Get-ChildItem $dir -Filter 'strip_*_mobile_all.xlsx' -ErrorAction SilentlyContinue).Count
        if ($finalCount -eq 0) {
            Write-Log ("DISTRICT {0}: no final workbooks - skipping merge/recovery" -f $slug)
            $hadFailure = $true
        } else {
            $null = Invoke-Py -PyArgs @('merge_taluka_runs.py', '--dir', $dir,
                '--out', (Join-Path $root ("{0}_mobile_all.xlsx" -f $slug))) -LogFile $postLog
            $null = Invoke-Py -PyArgs @('recover_filtered_mobile.py', '--dir', $dir,
                '--out', (Join-Path $root ("{0}_mobile_recovered.xlsx" -f $slug))) -LogFile $postLog

            Write-Log ('RUN python build_combined_master.py --district ' + $slug)
            $builder = & $python 'build_combined_master.py' '--district' $slug 2>&1
            $builder | Tee-Object -FilePath $postLog -Append | Out-Host
            $bcode = $LASTEXITCODE
            Write-Log ("DISTRICT {0}: combined master exit={1}" -f $slug, $bcode)
            $text = ($builder | Out-String)
            $m = [regex]::Match($text, 'scraped (\d+) \+ recovered (\d+)')
            if ($m.Success) {
                $scraped = [int]$m.Groups[1].Value
                $recovered = [int]$m.Groups[2].Value
            }
            $m = [regex]::Match($text, '= (\d+) shops')
            if ($m.Success) { $shops = [int]$m.Groups[1].Value }
            $m = [regex]::Match($text, 'with phone: (\d+) total')
            if ($m.Success) { $phone = [int]$m.Groups[1].Value }
            if ($bcode -ne 0) { $hadFailure = $true }
        }
    }

    $results += [pscustomobject]@{
        District  = $slug
        Strips    = $total
        Missing   = @($missingAfter).Count
        Scraped   = $scraped
        Recovered = $recovered
        Shops     = $shops
        Phone     = $phone
    }
    Write-Log ("DISTRICT {0}: done (shops={1}, phone={2}, missing={3})" -f
        $slug, $shops, $phone, @($missingAfter).Count)
}

Write-Log '================ queue complete ================'
if ($results.Count -gt 0) {
    $table = $results | Format-Table -AutoSize | Out-String
    if (-not $DryRun) {
        Add-Content -Path $summaryPath -Value $table -Encoding utf8
    }
    Write-Host $table
}
if ($hadFailure) {
    Write-Log 'Some strips or post-processing steps failed - inspect the district _logs folders.'
    exit 1
}
exit 0
