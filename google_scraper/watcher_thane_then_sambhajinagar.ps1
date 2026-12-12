# Watcher: wait for Thane (scrape RUN FINISHED + merged file + no python),
# then launch Chhatrapati Sambhajinagar detached via the prepared runner.
# If Thane dies mid-run (no python for 10 min, not finished), do NOT launch.
$root = 'C:\Users\Nom\Evaara-Scraper-\google_scraper'
$log = Join-Path $root 'watcher_thane_sambhajinagar.log'
function WL($m) { "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') $m" | Out-File -FilePath $log -Append -Encoding utf8 }
WL 'watcher started: waiting for Thane RUN FINISHED + merge, then launch Sambhajinagar'
$status = Join-Path $root 'thane_strips_20261212\_logs\status.txt'
$merged = Join-Path $root 'thane_mobile_all.xlsx'
$deadline = (Get-Date).AddHours(12)
$idle = 0
while ((Get-Date) -lt $deadline) {
    $fin = $false
    if (Test-Path $status) { $fin = ((Get-Content $status -Raw) -match 'RUN FINISHED') }
    $hasMerged = Test-Path $merged
    $pyCount = @((Get-Process python* -ErrorAction SilentlyContinue)).Count
    if ($fin -and $hasMerged -and $pyCount -eq 0) {
        $already = Get-CimInstance Win32_Process -Filter "Name='python.exe'" -ErrorAction SilentlyContinue | Where-Object { $_.CommandLine -like '*sambhajinagar*' }
        if ($already) {
            WL 'Sambhajinagar already running; watcher exiting without launching'
            break
        }
        $p = Start-Process powershell -ArgumentList '-NoProfile','-ExecutionPolicy','Bypass','-File',"$root\run_mumbai_thane_kolhapur_nagpur_sambhajinagar.ps1",'-Only','chhatrapati_sambhajinagar' -WorkingDirectory $root -WindowStyle Minimized -PassThru
        WL "Thane finished+merged; launched Sambhajinagar launcher pid=$($p.Id)"
        break
    }
    if ($pyCount -eq 0) { $idle++ } else { $idle = 0 }
    if ($idle -ge 10 -and -not $fin) {
        WL 'Thane python idle 10 min and not finished; NOT launching Sambhajinagar (intervention needed)'
        break
    }
    Start-Sleep -Seconds 60
}
WL 'watcher exiting'
