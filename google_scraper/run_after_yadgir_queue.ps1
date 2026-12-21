# Wait for the running yadgir strip queue to finish, merge yadgir, then run
# vijayanagara -> udupi -> uttara_kannada -> tumakuru one by one (strip mode,
# 4 workers, 3 parallel tabs, 5 queries with Kannada intents, merge per district).
#
#   .\run_after_yadgir_queue.ps1
#   .\run_after_yadgir_queue.ps1 -Workers 3
#   .\run_after_yadgir_queue.ps1 -DryRun
#
# Resumable: finished strips/districts are skipped via the existing workbooks
# and checkpoints, so it is safe to stop and re-run at any time.

param(
    [int]$Workers = 4,
    [int]$ParallelTabs = 3,
    [string]$Districts = 'vijayanagara,udupi,uttara_kannada,tumakuru',
    [int]$PollSeconds = 60,
    [string]$RunTag = '20261217',
    [switch]$DryRun
)

$root = $PSScriptRoot
Set-Location -LiteralPath $root
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
$python = "$env:LOCALAPPDATA\Programs\Python\Python313\python.exe"
if (-not (Test-Path $python)) { $python = 'python' }

$logDir = Join-Path $root '_logs'
$logPath = Join-Path $logDir ("after_yadgir_{0}.log" -f $RunTag)
if (-not $DryRun) { New-Item -ItemType Directory -Force -Path $logDir | Out-Null }

function Write-Log([string]$Message) {
    $line = '{0}  {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
    if (-not $DryRun) { Add-Content -Path $logPath -Value $line -Encoding utf8 }
    Write-Host $line
}

Write-Log '================ after-yadgir chain ================'
Write-Log ("waiting for yadgir scrapers to finish, then merge yadgir and queue: {0} (workers={1}, tabs={2})" -f $Districts, $Workers, $ParallelTabs)
if ($DryRun) {
    Write-Log 'DRY RUN - not waiting, not launching anything'
    exit 0
}

# Wait until no python process is still working on yadgir (the raw runner the
# user launched does not merge its strips, so the merge happens here).
$waits = 0
while ($true) {
    $procs = @(Get-CimInstance Win32_Process -Filter "Name='python.exe'" |
        Where-Object { $_.CommandLine -match 'run_talukas_5q\.py' -and $_.CommandLine -match 'yadgir' })

    if ($procs.Count -eq 0) { break }

    $waits++
    if (($waits % 5) -eq 1) {
        Write-Log ("yadgir still running (python={0}); waiting..." -f $procs.Count)
    }
    Start-Sleep -Seconds $PollSeconds
}

Write-Log 'yadgir scrapers finished'

$yadgirRun = Join-Path $root 'yadgir_strips_20261217'
if (Test-Path $yadgirRun) {
    Write-Log 'merging yadgir strips'
    & $python (Join-Path $root 'merge_district_delivery.py') `
        --district yadgir `
        --run-dir $yadgirRun `
        --out (Join-Path $root 'yadgir_mobile_all.xlsx') `
        --clean-out (Join-Path $root 'yadgir_mobile_clean.xlsx') 2>&1 |
        ForEach-Object { Add-Content -Path $logPath -Value $_ -Encoding utf8; Write-Host $_ }
} else {
    Write-Log ("WARN yadgir run folder missing: {0} - skipping merge" -f $yadgirRun)
}

Write-Log ("starting district queue: {0}" -f $Districts)
& (Join-Path $root 'run_karnataka_districts.ps1') `
    -Only $Districts `
    -Workers $Workers `
    -ParallelTabs $ParallelTabs 2>&1 |
    ForEach-Object { Add-Content -Path $logPath -Value $_ -Encoding utf8; Write-Host $_ }

Write-Log ("queue finished with exit code {0}" -f $LASTEXITCODE)
if ($null -ne $LASTEXITCODE) { exit $LASTEXITCODE }
exit 0
