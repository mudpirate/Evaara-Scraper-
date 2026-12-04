@echo off
setlocal
REM Nandurbar district strip run: 21 horizontal row strips (272 clipped cells),
REM 5 queries, default 8 workers (pass a number as arg 1 to override, e.g. 10).
REM Strip mode defaults in run_talukas_5q.py: step=0.05, min-step=0.00125,
REM max-zoom=18, zero-yield-window=50, bounds-margin=0.005, profile_nandurbar_strip_w*.
REM Pinned --out-dir keeps resumes across midnight in the same folder.
set "WORKERS=%~1"
if "%WORKERS%"=="" set "WORKERS=8"
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
set "ROOT=C:\Users\Nom\Evaara-Scraper-\google_scraper"
set "OUT=%ROOT%\nandurbar_strips_20261205"
if not exist "%OUT%\_logs" mkdir "%OUT%\_logs"
cd /d "%ROOT%"
"C:\Users\Nom\AppData\Local\Programs\Python\Python313\python.exe" run_talukas_5q.py --district nandurbar --workers %WORKERS% --out-dir "%OUT%" >> "%OUT%\_logs\runner.log" 2>&1
