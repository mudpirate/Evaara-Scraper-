@echo off
cd /d "C:\Users\Admin\Evaara-Scraper-\google_scraper"
set PYTHONUTF8=1
set PYTHONIOENCODING=utf-8
set PYTHONUNBUFFERED=1
set HEADLESS=1
echo START %DATE% %TIME% districts=bagalkot,ballari,belagavi,bidar workers=4 parallel-tabs=2 queries=5 >> "_logs\karnataka_queue_20261217.log"
powershell -NoProfile -ExecutionPolicy Bypass -File "C:\Users\Admin\Evaara-Scraper-\google_scraper\run_karnataka_districts.ps1" -Only bagalkot,ballari,belagavi,bidar -Workers 4 -ParallelTabs 2 >> "_logs\karnataka_queue_20261217.log" 2>&1
echo EXITCODE %ERRORLEVEL% %DATE% %TIME% >> "_logs\karnataka_queue_20261217.log"
