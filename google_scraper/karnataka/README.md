# Karnataka mobile-shop run — operating guide

Same method as Maharashtra: one polygon-clipped strip run per district, 5
queries (3 English + 2 Kannada), one workbook per strip, merged into one
district master.

## What is already set up

| File | Purpose |
|---|---|
| `karnataka/districts.json` | 31 districts: bbox, polygon path, area, cell counts |
| `karnataka/polygons/*.geojson` | Cached district boundaries from OSM/Nominatim |
| `karnataka/talukas/*.json` | Taluka bboxes (legacy `--talukas` mode only) |
| `fetch_karnataka_districts.py` | Rebuilds the district plan (safe to re-run; cached) |
| `fetch_karnataka_talukas.py` | Taluka bboxes from Overpass (admin_level 6) |
| `run_karnataka_districts.ps1` / `.cmd` | District queue: scrape → retry → merge → recover → combined |
| `merge_karnataka_districts.py` | Statewide dedupe master |
| `kannada_queries.txt` | The 2 Kannada queries + full 5-query set |
| `run_talukas_5q.py --query-set karnataka` | The shared strip runner, Kannada queries |
| `merge_district_delivery.py` | Merge/clean one district (finds `karnataka/polygons/`) |

Measured plan: **8,279 clipped cells** (from 13,364 rectangle cells) ×
5 queries = **41,395 base searches**, plus cap splits in the metro districts.

## Run it

```powershell
cd C:\Users\Nom\Evaara-Scraper-\google_scraper

# pilot: one mid-size district
.\run_karnataka_districts.ps1 -Only bagalkot

# a few districts
.\run_karnataka_districts.ps1 -Only bagalkot,belagavi,dharwad

# everything, largest first (default)
run_karnataka_districts.cmd

# dry run: print the plan without launching Chrome
.\run_karnataka_districts.ps1 -DryRun

# scrape only (no merge/recovery), 4 workers
python run_talukas_5q.py --district bagalkot --query-set karnataka --workers 4
```

The queue skips districts whose strips are already finished, so re-running
the same command continues where it stopped. A captcha stops the queue with
exit code 2; solve it and re-run — everything is resumable.

## Outputs

```
<district>_strips_<tag>\strip_NN_mobile_all.xlsx     one per strip
<district>_strips_<tag>\_logs\status.txt             queue log
<district>_mobile_all.xlsx                            merged district master
<district>_mobile_recovered.xlsx                      filtered_out harvest
<district>_mobile_full.xlsx                           scraped + recovered
karnataka_districts\karnataka_merged_master.xlsx      statewide master
```

## District boundary filtering

`scrape.py` tests every result's coordinates against the district polygon
before extraction, so shops across a district or state border are skipped.
`countryCode` is Google's **state** code (`KA` = Karnataka, `MA` =
Maharashtra, `GA` = Goa), not a country.

## OSM naming notes

The boundary fetcher already handles these; they matter only if a boundary
is refetched:

- Bagalkot district is **Bagalkote** in OSM (relation 2020666).
- Bengaluru Rural is **Bengaluru North** (2020588); Ramanagara is
  **Bengaluru South** (4458921).
- Chikkaballapur is **Chikkaballapura** (4452723).
- Talukas are `admin_level=6` in Karnataka (districts are level 5).

## Metro districts

`max_zoom` 16 in `districts.json` for bengaluru_urban, bengaluru_rural,
mysuru, belagavi, dakshina_kannada and dharwad. Strip runs always use the
deep split defaults (`max_zoom 18`, `min_step 0.00125`, zero-yield guard 50),
so these are the districts where cap splits cost the most time.

## Speed tuning

Same validated defaults as Maharashtra: `--step 0.05`, `--min-step 0.00125`,
`--bounds-margin 0.005` for strips, `CAP_SPLIT_MIN=40`,
`SCROLL_WAIT_MS=2500`, `SCROLL_POLL_MS=250`, `SCROLL_STALE_LIMIT=3`.
Do not raise `--step` to save time without a coverage test; a 0.07° cell lost
shops in the Maharashtra test (17 vs 48 in the same box).

## Stop conditions

| Exit | Meaning | Action |
|---|---|---|
| 0 | district finished | none |
| 1 | setup/network problem, or strips still missing | check network, rerun |
| 2 | CAPTCHA | solve once with `HEADLESS=0`, then rerun; queue resumes |

## Monitor

```powershell
Get-Content .\_logs\karnataka_20261215.log -Tail 30 -Wait
python progress_report.py bagalkot_strips_20261215
Get-Content .\bagalkot_strips_20261215\_logs\status.txt -Tail 20
```

## Merge

```powershell
python merge_karnataka_districts.py
# -> karnataka_districts\karnataka_merged_master.xlsx
```

Sheets: `shops` (deduped), `duplicates`, `filtered_out`, `summary`.
Dedupe is by Google place ID; the richest copy wins and blanks are filled
from the other copies. Chains are green, missing-phone rows yellow.
Partial merge while a run is going:

```powershell
python merge_karnataka_districts.py --only bagalkot,belagavi
```

## Notes

- One browser set at a time. Do not run two districts in parallel on the
  same IP; captcha risk outweighs the speed gain.
- 4 workers is the tested sweet spot on a 16 GB machine (6+ workers drops
  `PARALLEL_TABS` to 2 automatically).
- Previous Karnataka work used a city-by-city method with English-only
  queries and no polygon clipping (`_run_district_cities.py`,
  `_run_mobile_bagalkot.py`, `_run_google_*.ps1`). The strip method above
  supersedes it.
- To re-fetch a boundary: `python fetch_karnataka_districts.py --only bagalkot --force`.
- To re-fetch talukas: `python fetch_karnataka_talukas.py --only bagalkot`.
