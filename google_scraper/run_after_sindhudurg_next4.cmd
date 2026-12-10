@echo off
setlocal
REM Chain: wait for Sindhudurg to finish, then run Dharashiv -^> Ratnagiri -^> Parbhani -^> Jalna.
REM Usage: run_after_sindhudurg_next4.cmd [workers] [run-tag]
REM   run_after_sindhudurg_next4.cmd          (4 workers, tag 20261210)
REM   run_after_sindhudurg_next4.cmd 3        (3 workers)
REM   run_after_sindhudurg_next4.cmd 4 20261211
set "WORKERS=%~1"
if "%WORKERS%"=="" set "WORKERS=4"
set "TAG=%~2"
if "%TAG%"=="" set "TAG=20261210"
set "ROOT=%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%ROOT%run_after_sindhudurg_next4.ps1" -Workers %WORKERS% -RunTag %TAG%
