@echo off
cd /d "C:\Users\nom\Evaara-Scraper-"
python google_scraper\run_talukas_5q.py --district nandurbar --only strip_01,strip_02,strip_03,strip_04,strip_05,strip_07,strip_20,strip_21 --out-dir google_scraper\nandurbar_strips_20261205 --workers 4 > google_scraper\nandurbar_strips_20261205\_logs\resume_run.log 2>&1