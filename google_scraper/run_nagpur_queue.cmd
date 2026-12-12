@echo off
setlocal
REM Nagpur full pipeline: scrape all 23 strips, retry failures with fresh
REM Chrome profiles, promote checkpoints, merge, recover, combine.
REM Usage: run_nagpur_queue.cmd [workers] [run-tag]
set "WORKERS=%~1"
if "%WORKERS%"=="" set "WORKERS=4"
set "TAG=%~2"
if "%TAG%"=="" set "TAG=20261212"
set "ROOT=%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%ROOT%run_nagpur_queue.ps1" -Workers %WORKERS% -RunTag %TAG%
