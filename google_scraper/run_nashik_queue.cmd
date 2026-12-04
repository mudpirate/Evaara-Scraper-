@echo off
REM Nashik second lane: remaining queued talukas, 4 workers, separate Chrome profiles.
REM Nandgaon is already running under the main task, so it is excluded here.
REM Detached via Task Scheduler. Resumable - safe to re-run.
set "ROOT=C:\Users\Nom\Evaara-Scraper-\google_scraper"
set "OUT=%ROOT%\nashik_talukas_20261203"
if not exist "%OUT%\_logs" mkdir "%OUT%\_logs"
cd /d "%ROOT%"
"C:\Users\Nom\AppData\Local\Programs\Python\Python313\python.exe" run_talukas_5q.py --district nashik --talukas --only yeola,niphad,sinnar --workers 4 --max-zoom 18 --zero-yield-window 50 --profile-prefix profile_nashik_q --out-dir "%OUT%" >> "%OUT%\_logs\queue_runner.log" 2>&1
