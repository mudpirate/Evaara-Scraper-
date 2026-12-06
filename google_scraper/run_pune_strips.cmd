@echo off
setlocal
REM Pune district strip run: 30 horizontal row strips (621 clipped cells),
REM 5 queries, default 4 workers (pass a number as arg 1 to override).
REM --max-zoom 19 enables z19 only in active hotspots, guarded by scrape.py's
REM deep-split guard (z17+ requires >=1 fresh in-band place) and zero-yield-window 50.
REM Pinned --out-dir keeps resumes across midnight in the same folder.
set "WORKERS=%~1"
if "%WORKERS%"=="" set "WORKERS=4"
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
set "ROOT=C:\Users\Nom\Evaara-Scraper-\google_scraper"
set "OUT=%ROOT%\pune_strips_20261205"
if not exist "%OUT%\_logs" mkdir "%OUT%\_logs"
cd /d "%ROOT%"
"C:\Users\Nom\AppData\Local\Programs\Python\Python313\python.exe" run_talukas_5q.py --district pune --workers %WORKERS% --max-zoom 19 --out-dir "%OUT%" >> "%OUT%\_logs\runner.log" 2>&1
