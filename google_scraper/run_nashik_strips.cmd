@echo off
REM Nashik comparison run: district-wide grid split into 26 horizontal row strips,
REM 5 queries, 4 workers (safe on 16 GB RAM).
REM Strip mode searches each district grid cell once, so the taluka-bbox
REM border overlap (43.5% duplicate rows last night) is gone.
REM z18 + per-keyword zero-yield guard (50) for dense Nashik city; --bounds-margin
REM 0.005 keeps each strip from keeping shops that belong to the neighbouring row.
REM The 120-cap split test stays on in-bounds results (the default): a thin band
REM still splits wherever its own area is dense, while a rural band that merely
REM has a dense neighbouring row is not split all the way to z18.
REM Detached via Task Scheduler (see RUNBOOK.md). Resumable - safe to re-run.
set "ROOT=C:\Users\Nom\Evaara-Scraper-\google_scraper"
set "OUT=%ROOT%\nashik_strips_20261204"
if not exist "%OUT%\_logs" mkdir "%OUT%\_logs"
cd /d "%ROOT%"
"C:\Users\Nom\AppData\Local\Programs\Python\Python313\python.exe" run_talukas_5q.py --district nashik --strips 26 --workers 4 --step 0.05 --min-step 0.00125 --max-zoom 18 --zero-yield-window 50 --bounds-margin 0.005 --profile-prefix profile_nashik_strip_w --out-dir "%OUT%" >> "%OUT%\_logs\runner.log" 2>&1
