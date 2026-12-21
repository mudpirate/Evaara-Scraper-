@echo off
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0run_after_gadag_queue.ps1" %*
