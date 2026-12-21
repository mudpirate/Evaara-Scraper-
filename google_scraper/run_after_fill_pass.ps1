# Second-chance fill: the internet dropped repeatedly on 2026-12-20, so the
# kalaburagi and kodagu strips that were queued during the outages were marked
# GIVE UP (no network) and left missing even after the first fill pass.
#
# This waits for the running fill pass to finish, then runs one more fill for
# kalaburagi and kodagu into their pinned 20261220 folders (finished strips
# skipped, missing ones retried from partials) and re-merges both.
#
#   .\run_after_fill_pass.ps1
#   .\run_after_fill_pass.ps1 -Districts kalaburagi,kodagu -RunTag 20261220
#
# Resumable: safe to run any time; it only re-does what is missing.

param(
    [string]$Districts = 'kalaburagi,kodagu',
    [string]$RunTag = '20261220',
    [int]$Workers = 4,
    [int]$ParallelTabs = 3,
    [int]$PollSeconds = 60,
    [switch]$DryRun
)

$root = $PSScriptRoot
Set-Location -LiteralPath $root
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'

$logDir = Join-Path $root '_logs'
$logPath = Join-Path $logDir ("second_fill_{0}.log" -f $RunTag)
if (-not $DryRun) { New-Item -ItemType Directory -Force -Path $logDir | Out-Null }

function Write-Log([string]$Message) {
    $line = '{0}  {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
    if (-not $DryRun) { Add-Content -Path $logPath -Value $line -Encoding utf8 }
    Write-Host $line
}

Write-Log '================ second fill pass ================'
Write-Log ("waiting for the current fill pass to finish, then filling: {0} (tag={1})" -f $Districts, $RunTag)
if ($DryRun) {
    Write-Log 'DRY RUN - not waiting, not launching anything'
    exit 0
}

$waits = 0
while ($true) {
    $runners = @(Get-CimInstance Win32_Process -Filter "Name='python.exe'" |
        Where-Object { $_.CommandLine -match 'run_talukas_5q\.py' })
    $fills = @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" |
        Where-Object { $_.CommandLine -match 'run_fill_karnataka|run_after_gadag_queue' })

    if ($runners.Count -eq 0 -and $fills.Count -eq 0) { break }

    $waits++
    if (($waits % 5) -eq 1) {
        Write-Log ("fill pass still running (runners={0}, fills={1}); waiting..." -f $runners.Count, $fills.Count)
    }
    Start-Sleep -Seconds $PollSeconds
}

Write-Log 'fill pass finished; starting second fill'
& (Join-Path $root 'run_fill_karnataka_20261217.ps1') `
    -Districts $Districts `
    -RunTag $RunTag `
    -Workers $Workers `
    -ParallelTabs $ParallelTabs 2>&1 |
    ForEach-Object { Add-Content -Path $logPath -Value $_ -Encoding utf8; Write-Host $_ }

Write-Log 'second fill pass finished'
exit 0
