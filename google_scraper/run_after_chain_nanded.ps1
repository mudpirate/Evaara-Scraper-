# Wait for the current chain (Sindhudurg->...->Jalna re-verifications, task
# EvaaraAfterSindhudurgNext4) to finish, then run Nanded through the full
# pipeline: scrape -> fresh-profile retries -> checkpoint promotion -> merge
# -> filtered_out recovery -> combined master.
#
#   .\run_after_chain_nanded.ps1                # chained, waits for current queue
#   .\run_after_chain_nanded.ps1 -Workers 3     # share the Wi-Fi
#   .\run_after_chain_nanded.ps1 -DryRun        # print the plan only
#
# Resumable: if stopped, rerun it. Exit codes come from the queue script
# (0 done, 1 problem, 2 captcha).

param(
    [int]$Workers = 4,
    [string]$RunTag = '20261211',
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
$logPath = Join-Path $logDir ("after_chain_nanded_{0}.log" -f $RunTag)
if (-not $DryRun) { New-Item -ItemType Directory -Force -Path $logDir | Out-Null }

function Write-Log([string]$Message) {
    $line = '{0}  {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
    if (-not $DryRun) { Add-Content -Path $logPath -Value $line -Encoding utf8 }
    Write-Host $line
}

Write-Log '================ after-chain nanded ================'
Write-Log ("waiting for task '{0}' and any running scrapers to finish" -f $PrevTask)
Write-Log ("then queue: nanded (workers={0}, tag={1})" -f $Workers, $RunTag)
if ($DryRun) {
    Write-Log 'DRY RUN - not waiting, not launching anything'
    exit 0
}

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
            Write-Log ("previous chain still running (task={0}, python={1}); waiting..." -f $taskRunning, $procs.Count)
        }
    } catch {
        Write-Log ("poll error (continuing): {0}" -f $_.Exception.Message)
    }
    Start-Sleep -Seconds $PollSeconds
}

Write-Log 'previous chain finished; starting nanded'

$queue = Join-Path $root 'run_yavatmal_beed_buldhana.ps1'
$params = @{
    Districts   = @('nanded')
    Workers     = $Workers
    RunTag      = $RunTag
    RetryRounds = 2
}
& $queue @params
if ($null -ne $LASTEXITCODE) { exit $LASTEXITCODE }
exit 0
