@echo off
REM Pune: Khed + the 7 queued talukas (Pune City left for a later z18 pass).
REM 5 queries, 4 workers, z16. Khed resumes from its _partial.xlsx.
set "ROOT=C:\Users\Nom\Evaara-Scraper-\google_scraper"
set "OUT=%ROOT%\pune_talukas_20261203"
if not exist "%OUT%\_logs" mkdir "%OUT%\_logs"
cd /d "%ROOT%"
"C:\Users\Nom\AppData\Local\Programs\Python\Python313\python.exe" run_talukas_5q.py --district pune --talukas --only khed,shirur,daund,indapur,baramati,purandar,bhor,velhe --workers 4 --max-zoom 16 --out-dir "%OUT%" >> "%OUT%\_logs\runner.log" 2>&1
