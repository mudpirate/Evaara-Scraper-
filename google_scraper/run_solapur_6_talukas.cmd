@echo off
cd /d "C:\Users\Nom\Evaara-Scraper-\google_scraper"
"C:\Users\Nom\AppData\Local\Programs\Python\Python313\python.exe" run_solapur_talukas_5q.py --limit 6 --workers 4 >> "solapur_talukas_20261202\_logs\runner_console.log" 2>&1
