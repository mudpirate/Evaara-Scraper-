param(
    [int]$ChainPid = 288
)

$ErrorActionPreference = 'SilentlyContinue'
$root = 'C:\Users\nom\Evaara-Scraper-\google_scraper'
Set-Location $root
$log = Join-Path $root 'rerun_failed_strips.log'
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'

function Write-Log([string]$msg) {
    $line = "{0}  {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $msg
    Add-Content -Path $log -Value $line -Encoding utf8
    Write-Output $line
}

function Akola-Running {
    $procs = Get-CimInstance Win32_Process -Filter "Name = 'python.exe'" |
        Where-Object { $_.CommandLine -match 'run_talukas_5q\.py' -and $_.CommandLine -match 'akola' }
    return [bool]$procs
}

Write-Log "watcher started (chain PID $ChainPid); waiting for Akola to finish"

# Wait for the cmd chain and any Akola queue process to exit.
while ((Get-Process -Id $ChainPid -ErrorAction SilentlyContinue) -or (Akola-Running)) {
    Start-Sleep -Seconds 30
}

Write-Log 'Akola done; scanning Chandrapur and Akola for failed strips'

foreach ($district in @('chandrapur', 'akola')) {
    $dir = Join-Path $root "${district}_strips_20261208"
    if (-not (Test-Path $dir)) { Write-Log "${district}: output dir missing, skipped"; continue }

    $slugs = @()

    # 1) Strips the runner logged as GIVE UP after exhausting retries.
    $status = Join-Path $dir '_logs\status.txt'
    if (Test-Path $status) {
        Select-String -Path $status -Pattern 'GIVE UP\s+Strip\s+(\d+)' -AllMatches |
            ForEach-Object { $_.Matches } |
            ForEach-Object { $slugs += ('strip_{0:d2}' -f [int]$_.Groups[1].Value) }
    }

    # 2) Any checkpoint with no finished workbook (stranded rows).
    Get-ChildItem $dir -Filter '*_partial.xlsx' |
        ForEach-Object {
            $slug = $_.Name -replace '_mobile_all_partial\.xlsx$', ''
            $final = Join-Path $dir ($slug + '_mobile_all.xlsx')
            if (-not (Test-Path $final)) { $slugs += $slug }
        }

    $slugs = @($slugs | Sort-Object -Unique)
    if ($slugs.Count -eq 0) { Write-Log "${district}: no failed strips"; continue }

    Write-Log "${district}: re-running $($slugs -join ',')"
    $only = $slugs -join ','
    $rerunLog = Join-Path $dir '_logs\rerun_failed.log'
    & python run_talukas_5q.py --district $district --workers 4 --only $only --out-dir $dir 2>&1 |
        Tee-Object -FilePath $rerunLog -Append
    Write-Log "${district}: rerun finished exit=$LASTEXITCODE ($($slugs -join ','))"
}

Write-Log 'all reruns complete'
