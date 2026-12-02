@echo off
REM Kolhapur: 12 talukas, 5 queries, 4 workers, district-polygon clipping.
REM Detached via Task Scheduler (see RUNBOOK.md). Resumable - safe to re-run.
cd /d "C:\Users\Nom\Evaara-Scraper-\google_scraper"
"C:\Users\Nom\AppData\Local\Programs\Python\Python313\python.exe" run_talukas_5q.py --district kolhapur --workers 4 --out-dir "C:\Users\Nom\Evaara-Scraper-\google_scraper\kolhapur_talukas_20261202" >> "C:\Users\Nom\Evaara-Scraper-\google_scraper\kolhapur_talukas_20261202\_logs\runner.log" 2>&1
