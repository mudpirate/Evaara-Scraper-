@echo off
setlocal
REM Sangli district strip run: 19 horizontal row strips (388 clipped cells),
REM 5 queries, default 4 workers (pass a number as arg 1 to override).
REM Fresh start: pinned --out-dir keeps every strip workbook and resume
REM checkpoint in one new folder; existing sangli workbooks are not read.
set "WORKERS=%~1"
if "%WORKERS%"=="" set "WORKERS=4"
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
set "ROOT=C:\Users\Nom\Evaara-Scraper-\google_scraper"
set "OUT=%ROOT%\sangli_strips_20261206"
if not exist "%OUT%\_logs" mkdir "%OUT%\_logs"
cd /d "%ROOT%"
"C:\Users\Nom\AppData\Local\Programs\Python\Python313\python.exe" run_talukas_5q.py --district sangli --workers %WORKERS% --out-dir "%OUT%" >> "%OUT%\_logs\runner.log" 2>&1
