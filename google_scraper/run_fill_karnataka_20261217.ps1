# Fill pass for the overnight Karnataka chain (tag 20261217).
#
# The internet dropped 2026-12-18 00:54-01:21 and the tumakuru runner gave up
# on the strips it had queued during the outage. This script waits for the
# whole after-yadgir chain to finish, then for each district re-runs the strip
# runner into the SAME pinned out-dir (finished strips are skipped, missing /
# gave-up strips are retried from their _partial.xlsx) and re-merges the
# district workbook.
#
#   .\run_fill_karnataka_20261217.ps1
#   .\run_fill_karnataka_20261217.ps1 -DryRun
#
# Safe to run any time; if nothing is missing it only re-merges.

param(
    [int]$Workers = 4,
    [int]$ParallelTabs = 3,
    [string]$RunTag = '20261217',
    [string]$Districts = 'yadgir,tumakuru,udupi,uttara_kannada,vijayanagara',
    [int]$PollSeconds = 60,
    [switch]$DryRun
)

$root = $PSScriptRoot
Set-Location -LiteralPath $root
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
$python = "$env:LOCALAPPDATA\Programs\Python\Python313\python.exe"
if (-not (Test-Path $python)) { $python = 'python' }

$logDir = Join-Path $root '_logs'
$logPath = Join-Path $logDir ("fill_karnataka_{0}.log" -f $RunTag)
if (-not $DryRun) { New-Item -ItemType Directory -Force -Path $logDir | Out-Null }

function Write-Log([string]$Message) {
    $line = '{0}  {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
    if (-not $DryRun) { Add-Content -Path $logPath -Value $line -Encoding utf8 }
    Write-Host $line
}

$list = $Districts.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ }

Write-Log '================ karnataka fill pass ================'
Write-Log ("waiting for the district chain to finish, then filling: {0}" -f ($list -join ' -> '))
if ($DryRun) {
    Write-Log 'DRY RUN - not waiting, not launching anything'
    exit 0
}

# Wait for the queue wrapper and any strip runner to exit.
$waits = 0
while ($true) {
    $runners = @(Get-CimInstance Win32_Process -Filter "Name='python.exe'" |
        Where-Object { $_.CommandLine -match 'run_talukas_5q\.py' })
    $wrappers = @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" |
        Where-Object { $_.CommandLine -match 'run_after_yadgir_queue|run_karnataka_districts' })

    if ($runners.Count -eq 0 -and $wrappers.Count -eq 0) { break }

    $waits++
    if (($waits % 5) -eq 1) {
        Write-Log ("chain still running (runners={0}, wrappers={1}); waiting..." -f $runners.Count, $wrappers.Count)
    }
    Start-Sleep -Seconds $PollSeconds
}

Write-Log 'chain finished; starting fill pass'

foreach ($d in $list) {
    $outDir = Join-Path $root ("{0}_strips_{1}" -f $d, $RunTag)
    Write-Log ("=== fill {0} -> {1} ===" -f $d, (Split-Path $outDir -Leaf))

    & $python (Join-Path $root 'run_talukas_5q.py') `
        --district $d `
        --workers $Workers `
        --parallel-tabs $ParallelTabs `
        --out-dir $outDir 2>&1 |
        ForEach-Object { Add-Content -Path $logPath -Value $_ -Encoding utf8; Write-Host $_ }

    if ($LASTEXITCODE -ne 0) {
        Write-Log ("WARN {0} runner exit code {1}; merging available strips anyway" -f $d, $LASTEXITCODE)
    }

    & $python (Join-Path $root 'merge_district_delivery.py') `
        --district $d `
        --run-dir $outDir `
        --out (Join-Path $root ("{0}_mobile_all.xlsx" -f $d)) `
        --clean-out (Join-Path $root ("{0}_mobile_clean.xlsx" -f $d)) 2>&1 |
        ForEach-Object { Add-Content -Path $logPath -Value $_ -Encoding utf8; Write-Host $_ }
}

Write-Log 'fill pass finished'
exit 0
