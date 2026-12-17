# Mobile Shop Scraper — Runbook

Everything needed to run the Google Maps mobile-shop scraper for Maharashtra:
district runs, taluka-wise runs with the 5 queries, overnight jobs, merging,
junk cleanup, and adding a new district (Kolhapur is set up and ready).

Repo root: `C:\Users\Nom\Evaara-Scraper-\google_scraper`
Python: `C:\Users\Nom\AppData\Local\Programs\Python\Python313\python.exe`

---

## 1. TL;DR

| Task | Command |
|---|---|
| **Scrape a district (strips, default)** | `python run_talukas_5q.py --district kolhapur --workers 8` |
| Same, one-command launcher | `run_district_strips.cmd kolhapur 8` |
| Scrape taluka by taluka (legacy/compare) | `python run_talukas_5q.py --district kolhapur --talukas --workers 4` |
| Pin the number of strips | `python run_talukas_5q.py --district nashik --strips 26 --workers 8` |
| Preview the exact commands, no scraping | `python run_talukas_5q.py --district kolhapur --dry-run` |
| Scrape all 36 districts, one workbook each | `.\run_maharashtra_districts.ps1` |
| Scrape Solapur with the older taluka runner | `python run_solapur_talukas_5q.py --all --workers 4` |
| Merge strip/taluka workbooks into one district file | `python merge_taluka_runs.py --dir kolhapur_strips_20261204 --out kolhapur_mobile_all.xlsx` |
| Union two masters (keep shops only one run found) | `python merge_masters.py today.xlsx last_night.xlsx --out union.xlsx` |
| Compare taluka vs strip run | `python compare_runs.py --taluka-dir nashik_talukas_20261203 --strip-dir nashik_strips_20261204 --out nashik_method_comparison.xlsx` |
| Merge per-query files (district method) | `python merge_keyword_runs.py <files> --out <file> --polygon maharashtra/polygons/kolhapur.geojson` |
| Audit non-mobile rows | `python clean_solapur_master.py --in <master> --out <clean>` |
| Live progress table | `python progress_report.py kolhapur_strips_20261204` |
| Queue Yavatmal → Beed → Buldhana (full pipeline) | `run_yavatmal_beed_buldhana.cmd 4 20261209` |
| Recover mobile shops from `filtered_out` | `python recover_filtered_mobile.py --dir <run-dir> --out <district>_mobile_recovered.xlsx` |
| Combined master (scraped + recovered) | `python build_combined_master.py --district <district>` |

---

## 2. Method (what the scraper does)

The **normal method** is now **district strips**:

1. Take the district bbox from `maharashtra/districts.json`.
2. Lay a grid of cells over it (`--step 0.05` ≈ 5.5 km) and clip it to
   `maharashtra/polygons/<district>.geojson`.
3. Cut the clipped grid into horizontal row bands: **one band per grid row**
   by default (`--strips N` merges rows into N balanced bands). Bands tile the
   district, so no base cell is searched twice.
4. Run the 5 queries over every cell in each band, one process per band, one
   workbook per band.
5. Any cell that returns Google's 120-result cap is split into 4 smaller cells,
   down to `--min-step 0.00125` / `--max-zoom 18` (strip default; 15 for
   `--talukas`).
6. A zero-yield guard stops refinement after 50 split cells add 0–1 new shops
   (exit code 3). Base cells always finish.
7. Rows are filtered to mobile/electronics categories (see `MOBILE_CATEGORY_TERMS`
   in `scrape.py`) and deduplicated on the Google place ID.
8. Each run writes `shops` (clean) + `filtered_out` sheets to one workbook.

**Legacy taluka variant (`--talukas`):** one bbox per taluka, and the
**district** polygon is passed with `--polygon` so shops outside the district
are dropped. Taluka bboxes overlap their neighbours, so a border shop can
appear in two taluka files; the merge step deduplicates it. Use this only to
reproduce an old run or to compare methods.

> **Polygon method removed.** Taluka polygons are no longer used for clipping.
> Only `maharashtra/polygons/<district>.geojson` is passed to `--polygon`.
> The old `south_solapur_5q` taluka-polygon runner was deleted.

### The 5 queries

```
cell phone store
smartphone accessories
mobile phone repair shop
मोबाईल दुकान
मोबाईल रिपेयरिंग
```

They are defined in `run_talukas_5q.py`, `run_solapur_talukas_5q.py`,
`run_districts.py`, `maharashtra/districts.json` (`queries`), and
`marathi_queries.txt`.

---

## 3. One-time setup

1. **Python 3.11+** on PATH. The scripts auto-install `patchright`, `rich`,
   `openpyxl` and Chromium on first run.
2. **Chromium** for Patchright: installed automatically by `scrape.py`
   (`ensure_chromium()`), or manually:
   ```powershell
   python -m patchright install chromium
   ```
3. **UTF-8**: files are UTF-8; the Windows console (cp1252) may show Devanagari
   as `??????`. That is display-only — logs and workbooks are correct.
4. **Google session**: the scraper uses a persistent Chrome profile under
   `~/.cache/maps-scraper/profile_*`. First run may ask for consent/cookies;
   run once with `HEADLESS=0` if needed.

---

## 4. Taluka-wise run (recommended for a district)

### 4.1 Ready districts

All three are fetched, verified, and have a detached launcher. Same runner,
same flags, same 5 queries.

| Item | Kolhapur | Sangli | Nashik |
|---|---|---|---|
| Talukas | 12 | 10 | 15 |
| District polygon | `maharashtra/polygons/kolhapur.geojson` | `maharashtra/polygons/sangli.geojson` | `maharashtra/polygons/nashik.geojson` |
| District bbox | `15.743546,73.687277,17.181344,74.700079` | `16.716439,73.691483,17.629053,75.678349` | `19.585891,73.248269,20.864927,74.935126` |
| Area / clipped cells | 7,730.7 km² / 341 | 8,654.4 km² / 388 | 15,621.2 km² / 621 |
| Taluka bboxes | `maharashtra/talukas/kolhapur.json` | `maharashtra/talukas/sangli.json` | `maharashtra/talukas/nashik.json` |
| Launcher | `run_kolhapur_talukas.cmd` | `run_sangli_talukas.cmd` | `run_nashik_talukas.cmd` |
| Output folder | `kolhapur_talukas_20261202\` | `sangli_talukas_20261202\` | `nashik_talukas_20261203\` |
| Taluka bbox cells (×5 searches) | ~540 × 5 | 553 × 5 = 2,765 | ~700 × 5 |
| Expected with 4 workers | 6–9 h | 6–8 h | 10–15 h |

- **Kolhapur:** Karvir, Kagal, Bhudargad, Ajara, Chandgad, Gadhinglaj,
  Hatkanangle, Shirol, Panhala, Radhanagari, Shahuwadi, Bavda (Gaganbavda).
- **Sangli:** Miraj, Tasgaon, Khanapur, Atpadi, Jat, Kavathe Mahankal,
  Kadegaon, Palus, Shirala, Walwa.
- **Nashik:** Nashik, Igatpuri, Trimbakeshwar, Dindori, Peth (Peint), Kalwan,
  Surgana, Chandwad, Deola, Baglan (Satana), Malegaon, Nandgaon, Yeola,
  Niphad, Sinnar. Launcher uses `--max-zoom 18 --zero-yield-window 50`
  because the Nashik city taluka is dense (Pune City needed the same).

Preview:

```powershell
cd C:\Users\Nom\Evaara-Scraper-\google_scraper
python run_talukas_5q.py --district kolhapur --dry-run
python run_talukas_5q.py --district sangli --dry-run
python run_talukas_5q.py --district nashik --dry-run --max-zoom 18 --zero-yield-window 50
```

Run:

```powershell
python run_talukas_5q.py --district kolhapur --workers 4
python run_talukas_5q.py --district sangli --workers 4
python run_talukas_5q.py --district nashik --workers 4 --max-zoom 18 --zero-yield-window 50
```

Options:

| Flag | Meaning |
|---|---|
| `--workers N` | parallel talukas/strips (default 4; each worker gets its own Chrome profile) |
| `--strips N` | strip mode: split the district grid into N horizontal row bands instead of taluka bboxes |
| `--limit N` | only the first N talukas/strips |
| `--only karvir,kagal` | specific taluka/strip slugs |
| `--out-dir PATH` | override output folder |
| `--step / --min-step / --max-zoom` | grid tuning (defaults 0.05 / 0.00125 / 15) |
| `--bounds-margin DEG` | override `scrape.py` bounds margin; strips default to 0.005 |
| `--cap-split-source SRC` | `bounds` (default) or `district`; `district` splits on any in-polygon result and over-splits thin bands, so keep the default |
| `--dry-run` | print commands only |

### 4.2 Solapur (existing runner)

`run_solapur_talukas_5q.py` is the original Solapur-specific runner. Same
behaviour, hardcoded taluka list and output folder
`solapur_talukas_20261202\`.

```powershell
python run_solapur_talukas_5q.py --all --workers 4
python run_solapur_talukas_5q.py --limit 6 --workers 4
python run_solapur_talukas_5q.py --only karmala,barshi
```

### 4.3 Outputs

```
<out-dir>\
  _logs\status.txt                 queue log (START/DONE/SKIP/FAIL)
  _logs\<taluka>.log               full scraper output for that taluka
  <taluka>_mobile_all.xlsx         final workbook (shops + filtered_out)
  <taluka>_mobile_all_partial.xlsx crash checkpoint (safe to delete)
  <taluka>_mobile_all.progress.jsonl  one JSON line per cell search
```

Resumable: finished finals are skipped; a crashed taluka restarts from its
`_partial.xlsx` via `--seed`.

### 4.4 District strip mode (no cross-taluka overlap)

Taluka bboxes overlap at their borders. On the Nashik run, the 15 taluka
workbooks held 3,880 rows for 2,193 unique shops — **1,687 duplicate rows
(43.5%)**, all paid for as extra searches. Strip mode removes the cause:

1. Take the district bbox and lay the same `--step 0.05` grid over it.
2. Clip the grid once to `maharashtra/polygons/<district>.geojson`.
3. Cut the clipped grid into N horizontal row bands. The bands tile the
   district, so every base grid cell is searched **exactly once**.
4. Run one `scrape.py` process per band, all 5 queries, deduped into one
   workbook per band. Bands are disjoint; only a shop within a few hundred
   metres of a seam can appear in two bands.
5. Merge the band workbooks with the normal merge step.

```powershell
# plan only
python run_talukas_5q.py --district nashik --strips 26 --workers 8 `
  --max-zoom 18 --zero-yield-window 50 --dry-run

# real run (detached launcher: run_nashik_strips.cmd)
python run_talukas_5q.py --district nashik --strips 26 --workers 8 `
  --step 0.05 --min-step 0.00125 --max-zoom 18 --zero-yield-window 50 `
  --bounds-margin 0.005 --profile-prefix profile_nashik_strip_w `
  --out-dir nashik_strips_20261204
```

Why `--strips 26`: the district grid is 26 rows tall. One band per row gives
26 independent work units; with 8 workers the heavy rows start first, so the
dense Nashik-city rows do not leave one worker as a long tail.

Why `--bounds-margin 0.005`: at step 0.05 the base cells search at z14, whose
viewport is taller than one row. The default bounds margin (`max(0.02, step)` =
0.05° ≈ 5.5 km) would let a band keep shops from the neighbouring band. A small
margin keeps each band's rows and drops the neighbour's shops; that is safe
because the owning band searches them.

Why the 120-cap test stays on in-bounds results: on a one-row band the z14
viewport reaches into the rows above and below, so many capped results sit
outside the band. Counting them (`--cap-split-source district`) makes every
capped cell look dense and splits it all the way to z18 even where the band
itself has no shops — the pilot burned ~50 low-yield split searches per query
in one empty cell. The default (`bounds`) splits a cell only when at least
`--cap-split-min` (40) of its results are in the band, which is true in the
dense Nashik-city rows and false in the empty rural rows. `district` remains
available for diagnosing a suspected blind spot on a thick multi-row area,
but it should not be used for one-row strips.

Output: `nashik_strips_20261204\strip_01_mobile_all.xlsx` … `strip_26_mobile_all.xlsx`.
Merge:

```powershell
python merge_taluka_runs.py --dir nashik_strips_20261204 --out nashik_strips_merged.xlsx
```

The merge `summary` sheet reports rows, unique shops, duplicates dropped and
the `sourceCount` distribution, so the taluka and strip runs can be compared
directly.

Direct side-by-side comparison (rows, unique shops, duplicate rate, searches,
wall clock):

```powershell
python compare_runs.py `
  --taluka-dir nashik_talukas_20261203 `
  --strip-dir nashik_strips_20261204 `
  --out nashik_method_comparison.xlsx
```

### 4.5 Queued districts: Yavatmal → Beed → Buldhana (ready to run)

Polygons are already in `maharashtra/polygons/`. Strip counts: **Yavatmal 26,
Beed 19, Buldhana 30**.

One command, one district at a time, 4 workers:

```powershell
run_yavatmal_beed_buldhana.cmd 4 20261209
```

`run_yavatmal_beed_buldhana.ps1` runs each district end to end:

1. **Scrape** with the default profiles (`profile_<district>_strip_w`).
2. **Retry** every strip with no final workbook using a *fresh* Chrome profile
   (`profile_<district>_retry1_w`, `...retry2_w`). A stale profile was the
   cause of the earlier `code=4` "result list never appeared" wall.
3. **Promote** any remaining non-empty `_partial.xlsx` to its final workbook so
   checkpoint rows are included (same policy used for Chandrapur/Akola).
4. **Merge** → `<district>_mobile_all.xlsx`.
5. **Recover** → `<district>_mobile_recovered.xlsx` (`filtered_out` harvest:
   `recovered` / `review` / `junk` sheets).
6. **Combine** → `<district>_mobile_full.xlsx` (scraped rows with
   `source=scrape` + recovered rows with `source=filtered_recovered`).

Exit codes: `0` finished, `1` setup/network problem or strips still missing,
`2` captcha (solve it, then rerun — every step is resumable).

Other entry points:

```powershell
.\run_yavatmal_beed_buldhana.ps1 -DryRun          # show the plan only
.\run_yavatmal_beed_buldhana.ps1 -Districts beed  # one district
.\run_yavatmal_beed_buldhana.ps1 -Workers 3       # share the Wi-Fi
run_yavatmal_strips.cmd                           # single-district launchers
run_beed_strips.cmd
run_buldhana_strips.cmd
```

All use `*_strips_20261209` output folders; pass a different `-RunTag` (or the
second `.cmd` argument) to start a new batch. Progress:
`python progress_report.py yavatmal_strips_20261209`.

### 4.6 Sindhudurg (ready to run)

Polygon is already in `maharashtra/polygons/sindhudurg.geojson`. **22 strips**.

```powershell
run_sindhudurg_queue.cmd 4 20261210     # full pipeline (scrape, retry, merge, recover, combine)
run_sindhudurg_strips.cmd               # scrape only, 4 workers
.\run_sindhudurg_queue.ps1 -DryRun      # preview only
python progress_report.py sindhudurg_strips_20261210
```

Outputs: `sindhudurg_mobile_all.xlsx`, `sindhudurg_mobile_recovered.xlsx`,
`sindhudurg_mobile_full.xlsx`. The wrapper reuses
`run_yavatmal_beed_buldhana.ps1 -Districts sindhudurg`, so behaviour (fresh-
profile retries, checkpoint promotion, resumability) is identical.

### 4.7 Chained queue: Dharashiv → Ratnagiri → Parbhani → Jalna (after Sindhudurg)

Polygons are already in `maharashtra/polygons/`. Strip counts: **Dharashiv 22,
Ratnagiri 32, Parbhani 22, Jalna 26** (102 total).

`run_after_sindhudurg_next4.ps1` waits until the `EvaaraSindhudurg` task is no
longer Running and no sindhudurg python process remains, then runs the four
districts one by one with the full pipeline (section 4.4/4.5 steps):

```powershell
run_after_sindhudurg_next4.cmd 4 20261210   # chained, waits for Sindhudurg first
.\run_after_sindhudurg_next4.ps1 -DryRun    # preview only
run_dharashiv_strips.cmd                  # single-district scrape-only launchers
run_ratnagiri_strips.cmd
run_parbhani_strips.cmd
run_jalna_strips.cmd
python progress_report.py dharashiv_strips_20261210
```

Outputs per district: `<district>_mobile_all.xlsx`,
`<district>_mobile_recovered.xlsx`, `<district>_mobile_full.xlsx` (tag
`20261210` folders). Chain log: `_logs\after_sindhudurg_20261210.log`.

### 4.8 Dharashiv incomplete-strip rerun (after Jalna)

Dharashiv strips **01, 10, 11, 12, 21, 22** produced zero rows on
2026-12-10: the browser died at the first navigation
(`ERR_INTERNET_DISCONNECTED`, exit code 1) in the main run and both retry
rounds while the Wi-Fi was down/flapping, so no cell was ever searched
(no journal, no checkpoint).

`run_after_jalna_dharashiv_rerun.ps1` waits for Jalna (task
`EvaaraAfterSindhudurgNext4`) to finish, then reruns Dharashiv through the
queue script: finished strips are skipped, the six missing strips are
scraped (plus fresh-profile retry rounds, promotion, merge, recovery and
combined rebuild as usual):

```powershell
run_after_jalna_dharashiv_rerun.cmd 4 20261210
.\run_after_jalna_dharashiv_rerun.ps1 -DryRun
```

Chain log: `_logs\after_jalna_dharashiv_20261210.log`.

### 4.9 Nanded (chained after the current queue)

Polygon is already in `maharashtra/polygons/nanded.geojson`. **34 strips**,
468 clipped cells — one of the larger districts.

`run_after_chain_nanded.ps1` waits until task `EvaaraAfterSindhudurgNext4`
is no longer Running and no scraper python remains, then runs Nanded with
the full pipeline:

```powershell
run_after_chain_nanded.cmd 4 20261211   # chained, waits for current queue
.\run_after_chain_nanded.ps1 -DryRun    # preview only
run_nanded_strips.cmd                   # scrape only, 4 workers
python progress_report.py nanded_strips_20261211
```

Outputs: `nanded_mobile_all.xlsx`, `nanded_mobile_recovered.xlsx`,
`nanded_mobile_full.xlsx` (tag `20261211` folder). Chain log:
`_logs\after_chain_nanded_20261211.log`.

### 4.10 Force-fill rerun of incomplete strips (after Nanded)

A full log audit (2026-12-11) of every finished district found promoted
strips with unsearched cells. `run_after_nanded_forcefill.ps1` waits for
Nanded (task `EvaaraAfterChainNanded`), then force-fills them — the runner
resumes from each strip's checkpoint + cell journal, so only missing cells
are searched:

| District (folder tag) | Strips |
|---|---|
| Dharashiv (`20261210`) | 02, 09, 13, 14, 03, 10 |
| Akola (`20261208`) | 15, 07, 14 |
| Buldhana (`20261209`) | 16, 06 |
| Chandrapur (`20261208`) | 11 (splits only, runs last) |

Per district: `--force` pass -> fresh-profile retry pass if needed ->
`finalize_district.py --promote --upgrade` (checkpoint wins when it holds
more rows) -> merge/recovery/combined rebuild.

```powershell
run_after_nanded_forcefill.cmd 4
.\run_after_nanded_forcefill.ps1 -DryRun
```

Chain log: `_logs\after_nanded_forcefill.log`; per-district logs:
`fill_pass1.log`, `fill_pass2.log`, `fill_finalize.log`, `fill_post.log`.

### 4.11 Mumbai Suburban (ready to run)

Polygon is already in `maharashtra/polygons/mumbai_suburban.geojson`.
**6 strips** over only 26 base cells (406 km²) — but this is a metro
district, so every cell hits the 120-result cap and splits repeatedly
(strip defaults: max-zoom 18, min-step 0.00125, zero-yield guard 50).
Expect long strips despite the small cell count.

```powershell
run_mumbai_suburban_queue.cmd 4 20261211   # full pipeline
run_mumbai_suburban_strips.cmd             # scrape only, 4 workers
.\run_mumbai_suburban_queue.ps1 -DryRun    # preview only
python progress_report.py mumbai_suburban_strips_20261211
```

Outputs: `mumbai_suburban_mobile_all.xlsx`,
`mumbai_suburban_mobile_recovered.xlsx`, `mumbai_suburban_mobile_full.xlsx`
(tag `20261211` folder).

### 4.12 Nagpur (ready to run)

Polygon is already in `maharashtra/polygons/nagpur.geojson`. **23 strips**,
418 clipped cells, metro district (9,949 km² — city strips split deep).

```powershell
run_nagpur_queue.cmd 4 20261212        # full pipeline
run_nagpur_strips.cmd                  # scrape only, 4 workers
.\run_nagpur_queue.ps1 -DryRun         # preview only
python progress_report.py nagpur_strips_20261212
```

Outputs: `nagpur_mobile_all.xlsx`, `nagpur_mobile_recovered.xlsx`,
`nagpur_mobile_full.xlsx` (tag `20261212` folder). Note: schedule this task
with a far-future trigger (e.g. `New-ScheduledTaskTrigger -Once -At
(Get-Date).AddDays(30)`), **not** `/ST 23:59` — a same-day 23:59 trigger
relaunches the queue after it finishes and rescrapes 0-row strips.


---

## 5. Overnight / detached runs

A plain `Start-Process` dies when the calling shell exits. Use Task Scheduler.

### 5.1 Create and start a ready-district job

Kolhapur:

```powershell
cd C:\Users\Nom\Evaara-Scraper-\google_scraper
$tr = 'cmd /c "C:\Users\Nom\Evaara-Scraper-\google_scraper\run_kolhapur_talukas.cmd"'
schtasks /Create /TN "EvaaraKolhapurTalukas" /TR $tr /SC ONCE /ST 23:59 /F
schtasks /Run /TN "EvaaraKolhapurTalukas"
```

Sangli:

```powershell
cd C:\Users\Nom\Evaara-Scraper-\google_scraper
$tr = 'cmd /c "C:\Users\Nom\Evaara-Scraper-\google_scraper\run_sangli_talukas.cmd"'
schtasks /Create /TN "EvaaraSangliTalukas" /TR $tr /SC ONCE /ST 23:59 /F
schtasks /Run /TN "EvaaraSangliTalukas"
```

Nashik:

```powershell
cd C:\Users\Nom\Evaara-Scraper-\google_scraper
$tr = 'cmd /c "C:\Users\Nom\Evaara-Scraper-\google_scraper\run_nashik_talukas.cmd"'
schtasks /Create /TN "EvaaraNashikTalukas" /TR $tr /SC ONCE /ST 23:59 /F
schtasks /Run /TN "EvaaraNashikTalukas"
```

Check / stop (swap the task name for the district):

```powershell
schtasks /Query /TN "EvaaraSangliTalukas" /FO LIST | Select-String Status
schtasks /End   /TN "EvaaraSangliTalukas"
```

To resume after stopping, run the task again (or run the `.cmd` directly).
Already-finished talukas are skipped.

### 5.2 Generic template for any district

```powershell
$district = "kolhapur"
$root = "C:\Users\Nom\Evaara-Scraper-\google_scraper"
New-Item -ItemType Directory -Force "$root\${district}_talukas\_logs" | Out-Null

$cmdPath = "$root\run_${district}_talukas.cmd"
@"
@echo off
cd /d "$root"
"C:\Users\Nom\AppData\Local\Programs\Python\Python313\python.exe" run_talukas_5q.py --district $district --workers 4 --out-dir "$root\${district}_talukas" >> "$root\${district}_talukas\_logs\runner.log" 2>&1
"@ | Set-Content -Path $cmdPath -Encoding ASCII

$tr = "cmd /c `"$cmdPath`""
schtasks /Create /TN "Evaara_$district" /TR $tr /SC ONCE /ST 23:59 /F
schtasks /Run /TN "Evaara_$district"
```

### 5.3 District-level overnight run (all 36)

```powershell
cd C:\Users\Nom\Evaara-Scraper-\google_scraper
.\run_maharashtra_districts.ps1 -Only kolhapur -DryRun      # preview
.\run_maharashtra_districts.ps1 -Only kolhapur               # one district
.\run_maharashtra_districts.ps1                              # all 36, biggest first
```

Useful switches: `-Limit N`, `-Only a,b`, `-Force`, `-Order name`,
`-PauseSeconds 60`, `-MaxZoom 16`, `-ZeroYieldWindow 50`.

Output: `maharashtra_districts\<slug>_mobile_all.xlsx`,
logs in `maharashtra_districts\_logs\`.

> `run_districts.py` is the older Karnataka runner — `STATE` is hardcoded to
> `karnataka` in that file. Do not use it for Maharashtra.

---

## 6. Monitoring

Live queue:

```powershell
Get-Content 'kolhapur_talukas_20261202\_logs\status.txt' -Tail 20
```

How many workers are actually scraping:

```powershell
(Get-CimInstance Win32_Process -Filter "Name = 'python.exe'" |
  Where-Object { $_.CommandLine -match 'scrape\.py' } | Measure-Object).Count
```

Progress table (searches vs base cells, splits, rows, state):

```powershell
cd C:\Users\Nom\Evaara-Scraper-\google_scraper
python progress_report.py kolhapur_talukas_20261202
python progress_report.py kolhapur_talukas_20261202 --watch 60
```

Finished taluka workbooks:

```powershell
Get-ChildItem 'kolhapur_talukas_20261202' -Filter '*_mobile_all.xlsx' |
  Select-Object Name, @{n='KB';e={[math]::Round($_.Length/1KB,1)}}, LastWriteTime
```

---

## 7. Stopping, resuming, failure codes

| Exit code | Meaning | Action |
|---|---|---|
| 0 | finished | nothing |
| 2 | CAPTCHA | queue stops; solve in a visible browser (`HEADLESS=0`) or wait, then re-run |
| 3 | zero-yield guard | workbook saved; refinement stopped early. Re-run later with `--seed <file>` if you want more, or accept |
| other | crash / network | runner retries once, then gives up |

Stop:

```powershell
schtasks /End /TN "EvaaraKolhapurTalukas"
# plus, if orphan processes remain:
Get-CimInstance Win32_Process -Filter "Name = 'python.exe'" |
  Where-Object { $_.CommandLine -match 'scrape\.py' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }
```

Resume: run the same command again. Finals are skipped, partials are seeded.

---

## 8. Merging results

### 8.1 Taluka workbooks → one district file

```powershell
cd C:\Users\Nom\Evaara-Scraper-\google_scraper
python merge_taluka_runs.py --dir kolhapur_talukas_20261202 --out kolhapur_mobile_all.xlsx
```

- dedupes on Google place ID
- keeps the richest copy, fills blanks from duplicates
- adds `foundIn` (which talukas) and `sourceCount`
- writes `shops`, `duplicates`, `summary`
- `--only Karvir Kagal` to merge a subset

### 8.2 Per-query files → one area file (district method)

```powershell
python merge_keyword_runs.py cell.xlsx accessories.xlsx repair.xlsx `
  --out area_mobile_all.xlsx `
  --polygon maharashtra/polygons/kolhapur.geojson `
  --label "cell phone store" --label "smartphone accessories" --label "mobile phone repair shop"
```

### 8.3 District masters → state master

`merge_solapur_master.py` is the template for multi-workbook dedupe with taluka
attribution. For the state, point `--folder` at a folder of district masters:

```powershell
python merge_solapur_master.py --folder "maharashtra_masters" --out "maharashtra_master_all.xlsx"
```

(It also assigns each shop to a taluka polygon when the polygons exist; that is
reporting only, not clipping.)

### 8.4 Junk audit

```powershell
python clean_solapur_master.py --in "solapur final excel\solapur_master_all.xlsx" `
                               --out "solapur final excel\solapur_master_clean.xlsx"
```

Writes `shops` (confirmed mobile), `review` (electronics category, no phone word
in the name), `junk_removed` (other trade in the name), `summary`.

---

## 9. Adding a new district (checklist)

1. **District polygon** — fetch and cache:
   ```powershell
   python fetch_maharashtra_districts.py --only <district_slug>
   ```
   Writes `maharashtra/polygons/<slug>.geojson` and updates
   `maharashtra/districts.json`. All 36 districts are already fetched.

2. **Taluka list** — add the district's talukas to `TALUKAS` in
   `fetch_talukas.py`, then:
   ```powershell
   python fetch_talukas.py --district "<District>"
   ```
   Writes `maharashtra/talukas/<slug>.json` with one bbox per taluka.
   Include spelling aliases (Nominatim often uses the local spelling, e.g.
   `Ajra` for Ajara, `Gaganbavda` for Bavda).

3. **Verify** the union of taluka bboxes matches the district bbox:
   ```powershell
   python -c "import json; d=json.load(open('maharashtra/talukas/<slug>.json')); b=[list(map(float,t['bbox'].split(','))) for t in d['talukas']]; print(min(x[0] for x in b),min(x[1] for x in b),max(x[2] for x in b),max(x[3] for x in b))"
   ```

4. **Dry-run** then run:
   ```powershell
   python run_talukas_5q.py --district <slug> --dry-run
   python run_talukas_5q.py --district <slug> --workers 4
   ```

5. **Launcher** — copy `run_kolhapur_talukas.cmd`, change district + log path.

---

## 10. State-wide plan

- 36 districts, 13,284 clipped cells, ×5 queries = **66,420 base searches**
  (plus cap splits).
- Order: `run_maharashtra_districts.ps1` sorts by cell count, biggest first.
- Recommended: finish one district completely (scrape → merge → audit) before
  starting the next, so a CAPTCHA only costs one district.
- Suggested taluka-wise order by workload (cells): Pune, Nashik, Nagpur,
  Thane, Ahmednagar/Ahilyanagar, Solapur, Kolhapur, …
- Disk: a taluka workbook is 100–300 KB; a district master 0.3–1 MB. The whole
  state is well under 1 GB.
- Keep one Chrome profile per worker per district
  (`profile_<district>_w0…w3`) so Google sees stable sessions.
- Run overnight; expect a CAPTCHA every few thousand searches. Re-run the same
  command to resume — nothing is lost.

### Karnataka (31 districts)

- Boundaries/plan: `python fetch_karnataka_districts.py` writes
  `karnataka/polygons/*.geojson`, `karnataka/districts.json` and
  `karnataka/INDEX.txt` (31 districts, 8,279 clipped cells, ×5 = 41,395 base
  searches before cap splits).
- `run_talukas_5q.py` finds the district polygon across
  `maharashtra/`, `goa/` and `karnataka/` and picks the query language from the
  state: Marathi for Maharashtra/Goa, Kannada (`ಮೊಬೈಲ್ ಅಂಗಡಿ`, `ಮೊಬೈಲ್ ರಿಪೇರಿ`)
  for Karnataka. Override with `--queries`.
- Queue: `.\run_karnataka_districts.ps1` (`-Only bengaluru_urban,mysuru`,
  `-Workers 4 -ParallelTabs 2`, `-DryRun`). Merge step resolves the Karnataka
  polygon too.
- Bengaluru Rural is now **Bengaluru North** (slug `bengaluru_north`) and
  Ramanagara is now **Bengaluru South** (`bengaluru_south`); the old names are
  accepted as aliases by both the runner and the merger.

---

## 11. Troubleshooting

| Symptom | Cause / fix |
|---|---|
| `??????` in console | cp1252 console. Files are UTF-8; open logs in an editor |
| `code=2` | CAPTCHA. Stop, wait, or run `HEADLESS=0` and solve once |
| `code=3` | zero-yield guard. Workbook saved; rerun with `--seed` to continue |
| `0` searches / instant finish | all cells yielded nothing new, or profile is logged out |
| Chrome processes piling up | kill the profile's chrome.exe, then re-run |
| `PermissionError` on xlsx | file open in Excel — close it |
| Task says `Ready` but nothing ran | check `_logs\runner.log`; the `.cmd` path must be absolute |
| Nominatim 503 | retry; the fetch scripts already retry 3× with backoff |
| Taluka missing from JSON | add the local spelling alias and re-run `--force` |

---

## 12. File map

| File | Purpose |
|---|---|
| `scrape.py` | the scraper (grid, splits, filters, Excel writer) |
| `grid.py` | cell generation, polygon clipping, geometry helpers |
| `run_talukas_5q.py` | **generic** district → talukas → 5 queries runner |
| `run_solapur_talukas_5q.py` | Solapur-specific version of the same |
| `run_kolhapur_talukas.cmd` | detached launcher for Kolhapur |
| `run_sangli_talukas.cmd` | detached launcher for Sangli |
| `run_maharashtra_districts.ps1` | all-36 district queue |
| `fetch_maharashtra_districts.py` | district polygons + `districts.json` |
| `fetch_karnataka_districts.py` | Karnataka district polygons + `karnataka/districts.json` |
| `run_karnataka_districts.ps1` | all-31 Karnataka district queue + merge |
| `karnataka/districts.json` | 31 Karnataka districts, bboxes, cells, queries |
| `karnataka/polygons/*.geojson` | Karnataka district boundaries (clipping) |
| `fetch_talukas.py` | taluka bboxes → `maharashtra/talukas/<district>.json` |
| `merge_keyword_runs.py` | merge per-query files for one area |
| `merge_taluka_runs.py` | merge taluka workbooks → district file (`--dir`) |
| `merge_solapur_master.py` | merge multiple masters → state file |
| `clean_solapur_master.py` | junk audit / clean master |
| `marathi_queries.txt` | the 2 Marathi queries + full 5-query set |
| `maharashtra/districts.json` | 36 districts, bboxes, cells, `queries` |
| `maharashtra/polygons/*.geojson` | district boundaries (clipping) |
| `maharashtra/talukas/*.json` | taluka bboxes per district |

---

## 13. Known limits

- **Zero-yield guard is global per run**, not per query. On a dense taluka it
  can stop queries 3–5 after query 2 (Akkalkot, Solapur run: 2/5 queries).
  Workaround: re-run that taluka with `--seed <taluka>_mobile_all.xlsx`, or
  raise `--zero-yield-window`. A per-query guard is a pending improvement.
- **Devanagari in inline PowerShell** gets mangled to `??????`. Always keep
  query strings in the `.py` files / `marathi_queries.txt` and load them.
- **Taluka bboxes overlap**, so district-clipped taluka runs double-count
  border shops. Dedupe with `merge_taluka_runs.py`.
- **CAPTCHA risk** grows with parallel workers; 4 is the tested sweet spot.
