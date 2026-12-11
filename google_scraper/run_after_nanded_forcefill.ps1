# Wait for Nanded to finish, then force-fill the incomplete strips found by
# the 2026-12-11 log audit (promoted strips with unsearched cells):
#
#   dharashiv   (20261210): strip_02, strip_09, strip_13, strip_14, strip_03, strip_10
#   akola       (20261208): strip_15, strip_07, strip_14
#   buldhana    (20261209): strip_16, strip_06
#   chandrapur  (20261208): strip_11 (splits only - runs last)
#
# Per district: force run (resumes from checkpoint + cell journal, so only
# the missing cells are searched) -> one fresh-profile retry pass if needed
# -> promote/upgrade checkpoints -> merge -> recovery -> combined master.
#
#   .\run_after_nanded_forcefill.ps1                # chained, waits for Nanded
#   .\run_after_nanded_forcefill.ps1 -Workers 3     # share the Wi-Fi
#   .\run_after_nanded_forcefill.ps1 -DryRun        # print the plan only
#
# Exit codes: 0 done, 1 problem, 2 captcha (solve, rerun - resumable).

param(
    [int]$Workers = 4,
    [int]$PollSeconds = 60,
    [string]$PrevTask = 'EvaaraAfterChainNanded',
    [switch]$DryRun
)

$root = $PSScriptRoot
Set-Location -LiteralPath $root
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }

$python = "$env:LOCALAPPDATA\Programs\Python\Python313\python.exe"
if (-not (Test-Path $python)) { $python = 'python' }

$jobs = @(
    @{ District = 'dharashiv';   Dir = 'dharashiv_strips_20261210';  Strips = 22; Only = @('strip_02','strip_09','strip_13','strip_14','strip_03','strip_10') },
    @{ District = 'akola';       Dir = 'akola_strips_20261208';      Strips = 20; Only = @('strip_15','strip_07','strip_14') },
    @{ District = 'buldhana';    Dir = 'buldhana_strips_20261209';   Strips = 30; Only = @('strip_16','strip_06') },
    @{ District = 'chandrapur';  Dir = 'chandrapur_strips_20261208'; Strips = 26; Only = @('strip_11') }
)

$logDir = Join-Path $root '_logs'
$logPath = Join-Path $logDir 'after_nanded_forcefill.log'
if (-not $DryRun) { New-Item -ItemType Directory -Force -Path $logDir | Out-Null }

function Write-Log([string]$Message) {
    $line = '{0}  {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
    if (-not $DryRun) { Add-Content -Path $logPath -Value $line -Encoding utf8 }
    Write-Host $line
}

function Invoke-Py {
    param([string[]]$PyArgs, [string]$LogFile)
    Write-Log ('RUN python ' + ($PyArgs -join ' '))
    & $python @PyArgs 2>&1 | Tee-Object -FilePath $LogFile -Append | Out-Host
    return $LASTEXITCODE
}

Write-Log '================ after-nanded force-fill ================'
foreach ($job in $jobs) {
    Write-Log ("plan {0}: force-fill {1}" -f $job.District, ($job.Only -join ','))
}
if ($DryRun) {
    Write-Log 'DRY RUN - not waiting, not launching anything'
    exit 0
}

Write-Log ("waiting for task '{0}' and any running scrapers to finish" -f $PrevTask)
$waits = 0
while ($true) {
    try {
        $taskRunning = $false
        $task = Get-ScheduledTask -TaskName $PrevTask -ErrorAction SilentlyContinue
        if ($null -ne $task -and $task.State -eq 'Running') { $taskRunning = $true }
        $procs = @(Get-CimInstance Win32_Process -Filter "Name='python.exe'" |
            Where-Object { $_.CommandLine -match 'run_talukas_5q|scrape\.py' })
        if (-not $taskRunning -and $procs.Count -eq 0) { break }
        $waits++
        if (($waits % 5) -eq 1) {
            Write-Log ("nanded still running (task={0}, python={1}); waiting..." -f $taskRunning, $procs.Count)
        }
    } catch {
        Write-Log ("poll error (continuing): {0}" -f $_.Exception.Message)
    }
    Start-Sleep -Seconds $PollSeconds
}

Write-Log 'nanded finished; starting force-fill passes'
$hadFailure = $false

foreach ($job in $jobs) {
    $district = $job.District
    $dir = Join-Path $root $job.Dir
    $distLogs = Join-Path $dir '_logs'
    if (-not (Test-Path $dir)) {
        Write-Log ("SKIP {0}: output dir missing ({1})" -f $district, $dir)
        continue
    }
    New-Item -ItemType Directory -Force -Path $distLogs | Out-Null
    $only = $job.Only -join ','
    Write-Log ("DISTRICT {0}: force-fill {1}" -f $district, $only)

    $pass1Log = Join-Path $distLogs 'fill_pass1.log'
    $code = Invoke-Py -PyArgs @('run_talukas_5q.py', '--district', $district,
        '--workers', "$Workers", '--force', '--only', $only,
        '--out-dir', $dir) -LogFile $pass1Log
    Write-Log ("DISTRICT {0}: force pass 1 exit={1}" -f $district, $code)
    if ($code -eq 2) {
        Write-Log 'CAPTCHA detected - stopped. Solve it, then rerun this script (resumable).'
        exit 2
    }

    if ($code -ne 0) {
        $prefix = "profile_{0}_fillretry1_w" -f $district
        $pass2Log = Join-Path $distLogs 'fill_pass2.log'
        $code2 = Invoke-Py -PyArgs @('run_talukas_5q.py', '--district', $district,
            '--workers', "$Workers", '--force', '--only', $only,
            '--profile-prefix', $prefix, '--out-dir', $dir) -LogFile $pass2Log
        Write-Log ("DISTRICT {0}: force pass 2 (fresh profiles) exit={1}" -f $district, $code2)
        if ($code2 -eq 2) {
            Write-Log 'CAPTCHA detected - stopped. Solve it, then rerun this script (resumable).'
            exit 2
        }
    }

    $finLog = Join-Path $distLogs 'fill_finalize.log'
    $null = Invoke-Py -PyArgs @('finalize_district.py', '--dir', $dir,
        '--strips', "$($job.Strips)", '--promote', '--upgrade') -LogFile $finLog

    $postLog = Join-Path $distLogs 'fill_post.log'
    $null = Invoke-Py -PyArgs @('merge_taluka_runs.py', '--dir', $dir,
        '--out', (Join-Path $root ("{0}_mobile_all.xlsx" -f $district))) -LogFile $postLog
    $null = Invoke-Py -PyArgs @('recover_filtered_mobile.py', '--dir', $dir,
        '--out', (Join-Path $root ("{0}_mobile_recovered.xlsx" -f $district))) -LogFile $postLog

    Write-Log ('RUN python build_combined_master.py --district ' + $district)
    $builder = & $python 'build_combined_master.py' '--district' $district 2>&1
    $builder | Tee-Object -FilePath $postLog -Append | Out-Host
    $bcode = $LASTEXITCODE
    $text = ($builder | Out-String)
    $shops = 0; $phone = 0
    $m = [regex]::Match($text, '= (\d+) shops'); if ($m.Success) { $shops = [int]$m.Groups[1].Value }
    $m = [regex]::Match($text, 'with phone: (\d+) total'); if ($m.Success) { $phone = [int]$m.Groups[1].Value }
    Write-Log ("DISTRICT {0}: combined master exit={1} shops={2} phone={3}" -f $district, $bcode, $shops, $phone)
    if ($bcode -ne 0) { $hadFailure = $true }
}

Write-Log '================ force-fill complete ================'
if ($hadFailure) { exit 1 }
exit 0
