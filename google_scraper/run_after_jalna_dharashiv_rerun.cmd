@echo off
setlocal
REM Chain: wait for Jalna to finish, then rerun Dharashiv's incomplete strips
REM (01,10,11,12,21,22) plus merge/recovery/combined rebuild.
REM Usage: run_after_jalna_dharashiv_rerun.cmd [workers] [run-tag]
set "WORKERS=%~1"
if "%WORKERS%"=="" set "WORKERS=4"
set "TAG=%~2"
if "%TAG%"=="" set "TAG=20261210"
set "ROOT=%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%ROOT%run_after_jalna_dharashiv_rerun.ps1" -Workers %WORKERS% -RunTag %TAG%
