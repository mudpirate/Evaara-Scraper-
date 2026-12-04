@echo off
REM Kolhapur: 12 talukas, 5 queries, 4 workers, district-polygon clipping.
REM Detached via Task Scheduler (see RUNBOOK.md). Resumable - safe to re-run.
set "ROOT=C:\Users\Nom\Evaara-Scraper-\google_scraper"
set "OUT=%ROOT%\kolhapur_talukas_20261202"
if not exist "%OUT%\_logs" mkdir "%OUT%\_logs"
cd /d "%ROOT%"
"C:\Users\Nom\AppData\Local\Programs\Python\Python313\python.exe" run_talukas_5q.py --district kolhapur --talukas --workers 4 --out-dir "%OUT%" >> "%OUT%\_logs\runner.log" 2>&1
