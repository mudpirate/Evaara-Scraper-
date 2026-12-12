@echo off
setlocal
REM Mumbai Suburban district strip run: 6 horizontal row strips (very dense -
REM expect deep splits to max-zoom 18), 5 queries, default 4 workers
REM (pass a number as arg 1 to override).
REM Strip mode defaults in run_talukas_5q.py: step=0.05, min-step=0.00125,
REM max-zoom=18, zero-yield-window=50, bounds-margin=0.005, profile_mumbai_suburban_strip_w*.
REM Pinned --out-dir keeps resumes across midnight in the same folder.
set "WORKERS=%~1"
if "%WORKERS%"=="" set "WORKERS=4"
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
set "ROOT=%~dp0"
if "%ROOT:~-1%"=="\" set "ROOT=%ROOT:~0,-1%"
set "OUT=%ROOT%\mumbai_suburban_strips_20261211"
if not exist "%OUT%\_logs" mkdir "%OUT%\_logs"
cd /d "%ROOT%"
python run_talukas_5q.py --district mumbai_suburban --workers %WORKERS% --out-dir "%OUT%" >> "%OUT%\_logs\runner.log" 2>&1
