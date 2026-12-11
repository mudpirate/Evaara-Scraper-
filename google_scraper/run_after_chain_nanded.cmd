@echo off
setlocal
REM Chain: wait for the current queue (Parbhani/Jalna re-verifications) to
REM finish, then run Nanded full pipeline.
REM Usage: run_after_chain_nanded.cmd [workers] [run-tag]
set "WORKERS=%~1"
if "%WORKERS%"=="" set "WORKERS=4"
set "TAG=%~2"
if "%TAG%"=="" set "TAG=20261211"
set "ROOT=%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%ROOT%run_after_chain_nanded.ps1" -Workers %WORKERS% -RunTag %TAG%
