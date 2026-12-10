# Wait for Sindhudurg to finish, then run Dharashiv -> Ratnagiri -> Parbhani
# -> Jalna, one district at a time (4 workers, 5 queries, full pipeline per
# district: scrape -> fresh-profile retries -> checkpoint promotion -> merge
# -> filtered_out recovery -> combined master).
#
#   .\run_after_sindhudurg_next4.ps1                # chained, detached-friendly
#   .\run_after_sindhudurg_next4.ps1 -Workers 3     # share the Wi-Fi
#   .\run_after_sindhudurg_next4.ps1 -DryRun        # print the plan, do not wait/run
#
# Resumable: if stopped, rerun it. Finished strips/districts are skipped via
# the existing workbooks and checkpoints. Exit codes come from the queue
# script (0 done, 1 problem, 2 captcha).

param(
    [int]$Workers = 4,
    [string]$RunTag = '20261210',
    [int]$PollSeconds = 60,
    [string]$SindhudurgTask = 'EvaaraSindhudurg',
    [switch]$DryRun
)

$root = $PSScriptRoot
Set-Location -LiteralPath $root
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }

$districts = @('dharashiv', 'ratnagiri', 'parbhani', 'jalna')
$logDir = Join-Path $root '_logs'
$logPath = Join-Path $logDir ("after_sindhudurg_{0}.log" -f $RunTag)
if (-not $DryRun) { New-Item -ItemType Directory -Force -Path $logDir | Out-Null }

function Write-Log([string]$Message) {
    $line = '{0}  {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
    if (-not $DryRun) { Add-Content -Path $logPath -Value $line -Encoding utf8 }
    Write-Host $line
}

Write-Log '================ after-sindhudurg chain ================'
Write-Log ("waiting for task '{0}' and sindhudurg scrapers to finish" -f $SindhudurgTask)
Write-Log ("then queue: {0} (workers={1}, tag={2})" -f ($districts -join ' -> '), $Workers, $RunTag)
if ($DryRun) {
    Write-Log 'DRY RUN - not waiting, not launching anything'
    exit 0
}

# Wait until the Sindhudurg scheduled task is no longer Running AND no
# sindhudurg python process remains (covers post-processing steps too).
$waits = 0
while ($true) {
    $taskRunning = $false
    $task = Get-ScheduledTask -TaskName $SindhudurgTask -ErrorAction SilentlyContinue
    if ($null -ne $task -and $task.State -eq 'Running') { $taskRunning = $true }

    $procs = @(Get-CimInstance Win32_Process -Filter "Name='python.exe'" |
        Where-Object { $_.CommandLine -match 'sindhudurg' })

    if (-not $taskRunning -and $procs.Count -eq 0) { break }

    $waits++
    if (($waits % 5) -eq 1) {
        Write-Log ("sindhudurg still running (task={0}, python={1}); waiting..." -f $taskRunning, $procs.Count)
    }
    Start-Sleep -Seconds $PollSeconds
}

Write-Log 'sindhudurg finished; starting the next four districts'

$queue = Join-Path $root 'run_yavatmal_beed_buldhana.ps1'
$params = @{
    Districts   = $districts
    Workers     = $Workers
    RunTag      = $RunTag
    RetryRounds = 2
}
& $queue @params
if ($null -ne $LASTEXITCODE) { exit $LASTEXITCODE }
exit 0
