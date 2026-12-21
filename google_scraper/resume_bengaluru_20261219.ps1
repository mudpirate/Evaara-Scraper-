# Resume Bengaluru Urban, then Bengaluru North, reusing the 2026-12-18
# strip checkpoints. Runs one district queue at a time.
$ErrorActionPreference = 'Continue'
$root = $PSScriptRoot
$python = "$env:LOCALAPPDATA\Programs\Python\Python313\python.exe"
if (-not (Test-Path $python)) { $python = 'python' }
$env:PYTHONUTF8 = '1'
$env:PYTHONIOENCODING = 'utf-8'
$log = Join-Path $root 'bengaluru_resume_20261219.log'

function Write-Log([string]$msg) {
    $line = "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')  $msg"
    Write-Host $line
    Add-Content -Path $log -Value $line -Encoding utf8
}

$urbanDir = Join-Path $root 'bengaluru_urban_strips_20261218'
$northDir = Join-Path $root 'bengaluru_north_strips_20261218'

Write-Log '=== Bengaluru resume start ==='

# Strip 06 lost its checkpoint rows while its cell journal survived. Keeping
# that journal would make the scraper skip every previously-searched cell and
# produce a nearly empty final workbook, so clear both for strip 06 only.
$s6final = Join-Path $urbanDir 'strip_06_mobile_all.xlsx'
if (-not (Test-Path $s6final)) {
    foreach ($f in @('strip_06_mobile_all.progress.jsonl', 'strip_06_mobile_all_partial.xlsx')) {
        $p = Join-Path $urbanDir $f
        if (Test-Path $p) {
            Remove-Item -LiteralPath $p -Force
            Write-Log "reset strip_06: removed $f"
        }
    }
}

Write-Log '--- Bengaluru Urban ---'
& $python (Join-Path $root 'run_talukas_5q.py') `
    --district bengaluru_urban `
    --workers 4 `
    --parallel-tabs 3 `
    --out-dir $urbanDir 2>&1 | Tee-Object -FilePath $log -Append
$urbanCode = $LASTEXITCODE
Write-Log "Bengaluru Urban runner exit=$urbanCode"

if (-not (Test-Path $s6final) -or $urbanCode -ne 0) {
    Write-Log 'Bengaluru Urban did not finish cleanly; skipping North for now.'
    exit $urbanCode
}

& $python (Join-Path $root 'merge_district_delivery.py') `
    --district bengaluru_urban `
    --run-dir $urbanDir `
    --out (Join-Path $root 'bengaluru_urban_mobile_all.xlsx') `
    --clean-out (Join-Path $root 'bengaluru_urban_mobile_clean.xlsx') 2>&1 |
    Tee-Object -FilePath $log -Append
Write-Log "Bengaluru Urban merge exit=$LASTEXITCODE"

Write-Log '--- Bengaluru North ---'
& $python (Join-Path $root 'run_talukas_5q.py') `
    --district bengaluru_north `
    --workers 4 `
    --parallel-tabs 3 `
    --out-dir $northDir 2>&1 | Tee-Object -FilePath $log -Append
$northCode = $LASTEXITCODE
Write-Log "Bengaluru North runner exit=$northCode"

& $python (Join-Path $root 'merge_district_delivery.py') `
    --district bengaluru_north `
    --run-dir $northDir `
    --out (Join-Path $root 'bengaluru_north_mobile_all.xlsx') `
    --clean-out (Join-Path $root 'bengaluru_north_mobile_clean.xlsx') 2>&1 |
    Tee-Object -FilePath $log -Append
Write-Log "Bengaluru North merge exit=$LASTEXITCODE"

Write-Log '=== Bengaluru resume finished ==='
