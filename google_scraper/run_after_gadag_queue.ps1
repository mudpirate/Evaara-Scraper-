# Append the next Karnataka districts to the overnight queue.
#
# Waits for the currently running chain (chitradurga -> dakshina_kannada ->
# davanagere -> dharwad -> gadag) to finish, then runs hassan -> haveri ->
# kalaburagi -> kodagu one by one (strip mode, 4 workers, 3 parallel tabs,
# 5 queries with Kannada intents, merge per district), and finally a fill
# pass over the new districts to repair any strips lost to a network drop.
#
#   .\run_after_gadag_queue.ps1
#   .\run_after_gadag_queue.ps1 -Districts hassan,haveri
#   .\run_after_gadag_queue.ps1 -DryRun
#
# Resumable: safe to stop and re-run; finished strips/districts are skipped.

param(
    [string]$Districts = 'hassan,haveri,kalaburagi,kodagu',
    [int]$Workers = 4,
    [int]$ParallelTabs = 3,
    [int]$PollSeconds = 60,
    [string]$RunTag = (Get-Date -Format 'yyyyMMdd'),
    [switch]$DryRun
)

$root = $PSScriptRoot
Set-Location -LiteralPath $root
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'

$logDir = Join-Path $root '_logs'
$logPath = Join-Path $logDir ("after_gadag_{0}.log" -f $RunTag)
if (-not $DryRun) { New-Item -ItemType Directory -Force -Path $logDir | Out-Null }

function Write-Log([string]$Message) {
    $line = '{0}  {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
    if (-not $DryRun) { Add-Content -Path $logPath -Value $line -Encoding utf8 }
    Write-Host $line
}

Write-Log '================ after-gadag chain ================'
Write-Log ("waiting for the current district chain to finish, then queue: {0} (workers={1}, tabs={2}, tag={3})" -f $Districts, $Workers, $ParallelTabs, $RunTag)
if ($DryRun) {
    Write-Log 'DRY RUN - not waiting, not launching anything'
    exit 0
}

$waits = 0
while ($true) {
    $runners = @(Get-CimInstance Win32_Process -Filter "Name='python.exe'" |
        Where-Object { $_.CommandLine -match 'run_talukas_5q\.py' })
    $wrappers = @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" |
        Where-Object { $_.CommandLine -match 'run_karnataka_districts' })

    if ($runners.Count -eq 0 -and $wrappers.Count -eq 0) { break }

    $waits++
    if (($waits % 5) -eq 1) {
        Write-Log ("current chain still running (runners={0}, wrappers={1}); waiting..." -f $runners.Count, $wrappers.Count)
    }
    Start-Sleep -Seconds $PollSeconds
}

Write-Log 'current chain finished; starting the next districts'
& (Join-Path $root 'run_karnataka_districts.ps1') `
    -Only $Districts `
    -Workers $Workers `
    -ParallelTabs $ParallelTabs 2>&1 |
    ForEach-Object { Add-Content -Path $logPath -Value $_ -Encoding utf8; Write-Host $_ }

Write-Log 'district queue finished; starting fill pass'
& (Join-Path $root 'run_fill_karnataka_20261217.ps1') `
    -Districts $Districts `
    -RunTag $RunTag `
    -Workers $Workers `
    -ParallelTabs $ParallelTabs 2>&1 |
    ForEach-Object { Add-Content -Path $logPath -Value $_ -Encoding utf8; Write-Host $_ }

Write-Log 'after-gadag chain finished'
exit 0
