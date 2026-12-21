@echo off
cd /d "C:\Users\Admin\Evaara-Scraper-\google_scraper"
set PYTHONUTF8=1
set PYTHONIOENCODING=utf-8
set PYTHONUNBUFFERED=1
set HEADLESS=1
set PY=C:\Users\Admin\AppData\Local\Programs\Python\Python313\python.exe
echo START %DATE% %TIME% districts=belagavi,bidar workers=4 parallel-tabs=2 queries=5 out-tag=20261217 >> "_logs\karnataka_queue_20261218.log"
echo === BELAGAVI resume >> "_logs\karnataka_queue_20261218.log"
"%PY%" "C:\Users\Admin\Evaara-Scraper-\google_scraper\run_talukas_5q.py" --district belagavi --workers 4 --parallel-tabs 2 --out-dir "C:\Users\Admin\Evaara-Scraper-\google_scraper\belagavi_strips_20261217" >> "_logs\karnataka_queue_20261218.log" 2>&1
echo BELAGAVI_RUN_EXITCODE %ERRORLEVEL% %DATE% %TIME% >> "_logs\karnataka_queue_20261218.log"
"%PY%" "C:\Users\Admin\Evaara-Scraper-\google_scraper\merge_district_delivery.py" --district belagavi --run-dir "C:\Users\Admin\Evaara-Scraper-\google_scraper\belagavi_strips_20261217" --out "C:\Users\Admin\Evaara-Scraper-\google_scraper\belagavi_mobile_all.xlsx" --clean-out "C:\Users\Admin\Evaara-Scraper-\google_scraper\belagavi_mobile_clean.xlsx" >> "_logs\karnataka_queue_20261218.log" 2>&1
echo BELAGAVI_MERGE_EXITCODE %ERRORLEVEL% %DATE% %TIME% >> "_logs\karnataka_queue_20261218.log"
echo === BIDAR >> "_logs\karnataka_queue_20261218.log"
"%PY%" "C:\Users\Admin\Evaara-Scraper-\google_scraper\run_talukas_5q.py" --district bidar --workers 4 --parallel-tabs 2 --out-dir "C:\Users\Admin\Evaara-Scraper-\google_scraper\bidar_strips_20261217" >> "_logs\karnataka_queue_20261218.log" 2>&1
echo BIDAR_RUN_EXITCODE %ERRORLEVEL% %DATE% %TIME% >> "_logs\karnataka_queue_20261218.log"
"%PY%" "C:\Users\Admin\Evaara-Scraper-\google_scraper\merge_district_delivery.py" --district bidar --run-dir "C:\Users\Admin\Evaara-Scraper-\google_scraper\bidar_strips_20261217" --out "C:\Users\Admin\Evaara-Scraper-\google_scraper\bidar_mobile_all.xlsx" --clean-out "C:\Users\Admin\Evaara-Scraper-\google_scraper\bidar_mobile_clean.xlsx" >> "_logs\karnataka_queue_20261218.log" 2>&1
echo EXITCODE %ERRORLEVEL% %DATE% %TIME% >> "_logs\karnataka_queue_20261218.log"
