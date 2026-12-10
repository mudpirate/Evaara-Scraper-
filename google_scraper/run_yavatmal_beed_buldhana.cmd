@echo off
setlocal
REM One-click queue: Yavatmal -> Beed -> Buldhana, then retry/promote/merge/recover.
REM Usage: run_yavatmal_beed_buldhana.cmd [workers] [run-tag]
REM   run_yavatmal_beed_buldhana.cmd          (4 workers, tag 20261209)
REM   run_yavatmal_beed_buldhana.cmd 3        (3 workers)
REM   run_yavatmal_beed_buldhana.cmd 4 20261210
REM For more options (single district, dry run) call the .ps1 directly.
set "WORKERS=%~1"
if "%WORKERS%"=="" set "WORKERS=4"
set "TAG=%~2"
if "%TAG%"=="" set "TAG=20261209"
set "ROOT=%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%ROOT%run_yavatmal_beed_buldhana.ps1" -Workers %WORKERS% -RunTag %TAG%
