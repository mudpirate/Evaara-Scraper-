@echo off
REM Nashik: 15 talukas, 5 queries, 4 workers, district-polygon clipping.
REM z18 + per-keyword zero-yield guard (50) so dense areas move on to the next query.
REM Detached via Task Scheduler (see RUNBOOK.md). Resumable - safe to re-run.
set "ROOT=C:\Users\Nom\Evaara-Scraper-\google_scraper"
set "OUT=%ROOT%\nashik_talukas_20261203"
if not exist "%OUT%\_logs" mkdir "%OUT%\_logs"
cd /d "%ROOT%"
"C:\Users\Nom\AppData\Local\Programs\Python\Python313\python.exe" run_talukas_5q.py --district nashik --talukas --workers 4 --max-zoom 18 --zero-yield-window 50 --out-dir "%OUT%" >> "%OUT%\_logs\runner.log" 2>&1
