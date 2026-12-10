# Wait for Jalna to finish, then rerun the incomplete Dharashiv strips
# (01, 10, 11, 12, 21, 22) through the full pipeline: main run (finished
# strips skipped) -> fresh-profile retries -> checkpoint promotion -> merge
# -> filtered_out recovery -> combined master.
#
# Those 6 strips died on ERR_INTERNET_DISCONNECTED during the outage windows
# of 2026-12-10 morning - they never searched a single cell, so a plain
# rerun picks them up from scratch.
#
#   .\run_after_jalna_dharashiv_rerun.ps1                # chained, waits for Jalna
#   .\run_after_jalna_dharashiv_rerun.ps1 -Workers 3     # share the Wi-Fi
#   .\run_after_jalna_dharashiv_rerun.ps1 -DryRun        # print the plan only
#
# Resumable: if stopped, rerun it. Exit codes come from the queue script
# (0 done, 1 problem, 2 captcha).

param(
    [int]$Workers = 4,
    [string]$RunTag = '20261210',
    [int]$PollSeconds = 60,
    [string]$PrevTask = 'EvaaraAfterSindhudurgNext4',
    [switch]$DryRun
)

$root = $PSScriptRoot
Set-Location -LiteralPath $root
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch { }

$logDir = Join-Path $root '_logs'
$logPath = Join-Path $logDir ("after_jalna_dharashiv_{0}.log" -f $RunTag)
if (-not $DryRun) { New-Item -ItemType Directory -Force -Path $logDir | Out-Null }

function Write-Log([string]$Message) {
    $line = '{0}  {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
    if (-not $DryRun) { Add-Content -Path $logPath -Value $line -Encoding utf8 }
    Write-Host $line
}

Write-Log '================ after-jalna dharashiv rerun chain ================'
Write-Log ("waiting for task '{0}' and jalna scrapers to finish" -f $PrevTask)
Write-Log ("then rerun dharashiv incomplete strips via the queue (workers={0}, tag={1})" -f $Workers, $RunTag)
if ($DryRun) {
    Write-Log 'DRY RUN - not waiting, not launching anything'
    exit 0
}

$waits = 0
while ($true) {
    $taskRunning = $false
    $task = Get-ScheduledTask -TaskName $PrevTask -ErrorAction SilentlyContinue
    if ($null -ne $task -and $task.State -eq 'Running') { $taskRunning = $true }

    $procs = @(Get-CimInstance Win32_Process -Filter "Name='python.exe'" |
        Where-Object { $_.CommandLine -match 'jalna' })

    if (-not $taskRunning -and $procs.Count -eq 0) { break }

    $waits++
    if (($waits % 5) -eq 1) {
        Write-Log ("jalna still running (task={0}, python={1}); waiting..." -f $taskRunning, $procs.Count)
    }
    Start-Sleep -Seconds $PollSeconds
}

Write-Log 'jalna finished; starting dharashiv rerun (strips 01,10,11,12,21,22 incomplete)'

$queue = Join-Path $root 'run_yavatmal_beed_buldhana.ps1'
$params = @{
    Districts   = @('dharashiv')
    Workers     = $Workers
    RunTag      = $RunTag
    RetryRounds = 2
}
& $queue @params
if ($null -ne $LASTEXITCODE) { exit $LASTEXITCODE }
exit 0
