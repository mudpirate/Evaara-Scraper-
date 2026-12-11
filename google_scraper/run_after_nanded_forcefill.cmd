@echo off
setlocal
REM Chain: wait for Nanded, then force-fill incomplete strips from the
REM 2026-12-11 log audit (Dharashiv 02/09/13/14/03/10, Akola 15/07/14,
REM Buldhana 16/06, Chandrapur 11) and rebuild those masters.
REM Usage: run_after_nanded_forcefill.cmd [workers]
set "WORKERS=%~1"
if "%WORKERS%"=="" set "WORKERS=4"
set "ROOT=%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%ROOT%run_after_nanded_forcefill.ps1" -Workers %WORKERS%
