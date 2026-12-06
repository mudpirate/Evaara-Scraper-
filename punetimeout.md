# Pune Timeout Recovery Setup (`pune_strips_fix`) — Second Machine Guide

This setup recovers shops from the **Pune strips with timeouts (`strip_06`, `strip_14`, `strip_15`, `strip_16`, `strip_17` — plus optional `strip_07`)** on a second machine **without wasting time re-extracting the ~3,558 shops already scraped**.

---

## What Was Pre-Configured in `google_scraper/pune_strips_fix/`

The finished strip workbooks from `google_scraper/pune_strips_20261205/` were copied into `google_scraper/pune_strips_fix/` renamed with `_partial.xlsx`:

| File in `pune_strips_fix/` | Seeded Shops Preserved | Previous Timeouts (`✗ cell` / total TO) |
|---|---:|---|
| `strip_06_mobile_all_partial.xlsx` | `193` | `7` dropped cells (`11` TO) |
| `strip_07_mobile_all_partial.xlsx` | `29` | `0` dropped cells (`0` TO — optional second pass) |
| `strip_14_mobile_all_partial.xlsx` | `1,141` | `5` dropped cells (`15` TO) |
| `strip_15_mobile_all_partial.xlsx` | `998` | `2` dropped cells (`18` TO) |
| `strip_16_mobile_all_partial.xlsx` | `826` | `2` dropped cells (`8` TO) |
| `strip_17_mobile_all_partial.xlsx` | `371` | `7` dropped cells (`17` TO) |

### Why This Saves Hours
When `run_talukas_5q.py` sees `<unit>_mobile_all_partial.xlsx` inside `--out-dir`, it automatically passes it via `--seed` to `scrape.py`:
- It still sweeps all **5 search queries** (`cell phone store`, `smartphone accessories`, `mobile phone repair shop`, `मोबाईल दुकान`, `मोबाईल रिपेयरिंग`) across the strip grid.
- Any shop already saved in `_partial.xlsx` is recognized immediately by Google `place_id` (`already collected`) and **its detail page is not re-opened**, saving hours of extraction time.
- Only genuinely missed shops (from the previously timed-out cells) get extracted and merged cleanly into the final `<unit>_mobile_all.xlsx`.

---

## Step 1 — Get the Folder Onto the Second Machine

- **If syncing via Git:** commit & push `punetimeout.md` and `google_scraper/pune_strips_fix/*_partial.xlsx` from Machine 1, then run `git pull` on the second machine.
- **If copying manually / USB / network share:** copy the repo (or just `google_scraper/pune_strips_fix/`) into `google_scraper/` on the second machine.
- Make sure Python + Playwright Chromium are set up in `google_scraper` (`pip install openpyxl playwright` and `playwright install chromium` if it's a fresh machine).

> **Important:** Do **NOT** run `strip_12` or `strip_13` on the second machine — those are already finishing on Machine 1.

---

## Step 2 — Run on the Second Machine (`4` Workers, `z18`)

Open PowerShell or CMD inside `google_scraper\`:

### Optional Quick Verification (`--dry-run`, launches nothing)
Verify that `--seed ...\pune_strips_fix\strip_XX_mobile_all_partial.xlsx` appears on every command:
```powershell
python run_talukas_5q.py --district pune --out-dir pune_strips_fix --workers 4 --max-zoom 18 --only strip_06,strip_14,strip_15,strip_16,strip_17 --dry-run
```

### Option A — Run All 5 Seeded Timeout Strips (Recommended Full Recovery)
```powershell
python run_talukas_5q.py --district pune --out-dir pune_strips_fix --workers 4 --max-zoom 18 --only strip_06,strip_14,strip_15,strip_16,strip_17
```

### Option B — Metro Strips + `strip_06` & `strip_07`
Includes the 3 dense metro Pune/PCMC strips (`strip_14, strip_15, strip_16`) plus `strip_06` and `strip_07` *(note: `strip_07` had `0` timeouts in the original run; if you meant **`strip_17`** which had `7` dropped cells, use Option A instead)*:
```powershell
python run_talukas_5q.py --district pune --out-dir pune_strips_fix --workers 4 --max-zoom 18 --only strip_06,strip_07,strip_14,strip_15,strip_16
```

Wait until it prints `RUN FINISHED` and `5/5` `strip workbooks written with shops`.

---

## Step 3 — Check Logs After Finishing (Zero-Crash Check)

On the second machine (inside `google_scraper\`):
```powershell
python audit_run_health.py --run-dir pune_strips_fix
```

---

## Step 4 — Bring Files Back to Machine 1 & Run Final Merge

1. Copy the finished `strip_*_mobile_all.xlsx` files from the second machine's `google_scraper\pune_strips_fix\` back into Machine 1's `google_scraper\pune_strips_fix\`.
2. On Machine 1 (once `strip_12` and `strip_13` in `pune_strips_20261205\` have also finished), merge **everything** (all 30 strips in `pune_strips_20261205` + `pune_strips_fix` + `pune_talukas_20261203` + `pune final excel`) into one final deduplicated workbook from `google_scraper\`:

```powershell
python merge_district_delivery.py --district pune --run-dir pune_strips_20261205 --supplement pune_strips_fix\strip_*_mobile_all.xlsx pune_talukas_20261203\*_mobile_all.xlsx "pune final excel\pune_city_area.xlsx" --extra "pune final excel\pune_district_master_all.xlsx" "pune final excel\pune_district_master_clean.xlsx" --out pune_mobile_all.xlsx --clean-out pune_mobile_clean.xlsx --title "Pune Mobile Shops - Final Merged Delivery"
```

This combines every clean pass across both machines, removes all duplicates by Google `place_id`, rescues blank-category mobile rows, keeps electronics/chain stores (`review`) in `shops`, and exports your final Pune Excel.
