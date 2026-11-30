# Solapur best-method refinement: dense z14 cells -> z15, 3 keywords.
# Base taluka workbooks already exist; this only adds depth where Google hit
# the 120-result cap with at least 40 in-district results.

$ErrorActionPreference = 'Continue'

$root    = 'C:\Users\Nom\Evaara-Scraper-\google_scraper'
$python  = "$env:LOCALAPPDATA\Programs\Python\Python313\python.exe"
if (-not (Test-Path $python)) { $python = 'python' }

$outDir  = Join-Path $root 'solapur_best'
$logDir  = Join-Path $outDir '_logs'
$plan    = Join-Path $root 'solapur_talukas\_dense_parents.json'
$seed    = Join-Path $root 'maharashtra_districts\solapur_mobile_all.xlsx'
$polygon = Join-Path $root 'maharashtra\polygons\solapur.geojson'
New-Item -ItemType Directory -Force -Path $outDir, $logDir | Out-Null

$statusFile = Join-Path $logDir 'status.txt'
function Log($message) {
    $line = "{0}  {1}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $message
    Add-Content -Path $statusFile -Value $line -Encoding UTF8
    Write-Output $line
}

$env:HEADLESS          = '1'
$env:PYTHONUTF8        = '1'
$env:PYTHONIOENCODING  = 'utf-8'
$env:PYTHONUNBUFFERED  = '1'

$cells = Get-Content $plan -Raw | ConvertFrom-Json
$total = @($cells).Count
Log "REFINE START pid=$PID cells=$total step=0.025 (z15, 3 keywords)"

$index = 0
$failed = @()
foreach ($t in $cells) {
    $index++
    $out = Join-Path $outDir ($t.name + '.xlsx')
    if ((Test-Path $out) -and ((Get-Item $out).Length -gt 5000)) {
        Log "[$index/$total] SKIP $($t.name) (output exists)"
        continue
    }

    $bbox = [string]::Format(
        [Globalization.CultureInfo]::InvariantCulture,
        '{0},{1},{2},{3}',
        $t.south, $t.west, $t.north, $t.east
    )
    $logFile = Join-Path $logDir ($t.name + '.log')
    $done = $false

    for ($attempt = 1; $attempt -le 3; $attempt++) {
        Log "[$index/$total] START $($t.taluka) $($t.name) attempt $attempt bbox=$bbox"
        $sw = [Diagnostics.Stopwatch]::StartNew()
        & $python (Join-Path $root 'scrape.py') `
            'cell phone store, smartphone accessories, mobile phone repair shop' `
            --bbox $bbox --step 0.025 --min-step 0.00125 --max-zoom 15 `
            --zero-yield-window 50 --zero-yield-max 1 `
            --polygon $polygon --seed $seed --yes --out $out `
            2>&1 | Tee-Object -FilePath $logFile -Append
        $code = $LASTEXITCODE
        $sw.Stop()
        $elapsed = $sw.Elapsed.ToString('hh\:mm\:ss')

        if ($code -eq 2) {
            Log "[$index/$total] CAPTCHA $($t.name) - stopping all refinement."
            Log 'REFINE FINISHED (captcha)'
            return
        }
        if ($code -eq 0 -and (Test-Path $out)) {
            Log "[$index/$total] DONE $($t.name) in $elapsed"
            $done = $true
            break
        }
        Log "[$index/$total] FAILED $($t.name) attempt $attempt code=$code after $elapsed"
        if ($attempt -lt 3) {
            $wait = 120 * $attempt
            Log "waiting $wait s before retry"
            Start-Sleep -Seconds $wait
        }
    }
    if (-not $done) { $failed += $t.name }
}

$failedList = if ($failed.Count) { $failed -join ', ' } else { 'none' }
Log "REFINE FINISHED - failed: $failedList"
