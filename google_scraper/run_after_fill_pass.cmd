@echo off
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0run_after_fill_pass.ps1" %*
