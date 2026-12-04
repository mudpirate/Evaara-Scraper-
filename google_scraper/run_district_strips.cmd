@echo off
setlocal
REM Universal district launcher - disjoint horizontal strips, 5 queries.
REM Usage: run_district_strips.cmd <district> [workers]
REM Example: run_district_strips.cmd kolhapur 8
REM
REM Strip mode is the runner default: one band per grid row, max-zoom 18,
REM bounds-margin 0.005, resumable, one workbook per band.
if "%~1"=="" (
  echo Usage: run_district_strips.cmd ^<district^> [workers]
  exit /b 1
)
set "DISTRICT=%~1"
set "WORKERS=%~2"
if "%WORKERS%"=="" set "WORKERS=8"
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
set "ROOT=C:\Users\Nom\Evaara-Scraper-\google_scraper"
cd /d "%ROOT%"
"C:\Users\Nom\AppData\Local\Programs\Python\Python313\python.exe" run_talukas_5q.py --district "%DISTRICT%" --workers %WORKERS%
