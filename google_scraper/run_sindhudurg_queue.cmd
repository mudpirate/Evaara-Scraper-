@echo off
setlocal
REM Sindhudurg full pipeline: scrape all 22 strips, retry failures with fresh
REM Chrome profiles, promote checkpoints, merge, recover, combine.
REM Usage: run_sindhudurg_queue.cmd [workers] [run-tag]
REM   run_sindhudurg_queue.cmd          (4 workers, tag 20261210)
REM   run_sindhudurg_queue.cmd 3        (3 workers)
REM   run_sindhudurg_queue.cmd 4 20261211
set "WORKERS=%~1"
if "%WORKERS%"=="" set "WORKERS=4"
set "TAG=%~2"
if "%TAG%"=="" set "TAG=20261210"
set "ROOT=%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%ROOT%run_sindhudurg_queue.ps1" -Workers %WORKERS% -RunTag %TAG%
