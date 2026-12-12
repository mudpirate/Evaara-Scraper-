@echo off
setlocal
REM Mumbai Suburban full pipeline: scrape all 6 dense strips, retry failures
REM with fresh Chrome profiles, promote checkpoints, merge, recover, combine.
REM Usage: run_mumbai_suburban_queue.cmd [workers] [run-tag]
set "WORKERS=%~1"
if "%WORKERS%"=="" set "WORKERS=4"
set "TAG=%~2"
if "%TAG%"=="" set "TAG=20261211"
set "ROOT=%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%ROOT%run_mumbai_suburban_queue.ps1" -Workers %WORKERS% -RunTag %TAG%
