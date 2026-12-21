Maharashtra - 36 districts, universal merged workbooks
Generated 2026-12-17 (updated: recursive source discovery + snapshots included)

CONTENTS
  36 files: <district>_mobile_universal.xlsx
  INDEX.txt: per-district counts (files read, raw rows, unique places, shops rows)
  README.txt: this file

SHEETS IN EACH WORKBOOK
  shops     Deduplicated deliverable list. Includes all positive layers (shops,
            rescued, recovered, recovered_only, review) plus mobile-related places
            that appear only in filtered_out / junk / duplicates / outside_district.
            60,537 rows across all 36 districts.
  all_rows  Every deduplicated place found in any source workbook/sheet, including
            rejected non-mobile rows (filtered_out etc.) with a layer column.
            97,941 rows across all 36 districts.
  sources   Row counts per source file and sheet used for that district.

COLUMNS
  Superset of all source columns (title, phone, street, city, url, latitude,
  longitude, categories/0..10, rating, website, ...) plus metadata at the end:
    district       District name
    layer          Best (most trusted) layer this place was found in:
                   shops > recovered/recovered_only > rescued > review >
                   outside_district > filtered_out > junk > duplicates
    layers         All layers the place appeared in (semicolon separated)
    source_file    File that supplied the best row
    source_sheet   Sheet of that file
    source_count   Number of distinct file::sheet sources containing this place
    sources        Up to 10 file::sheet sources ("+N more" if longer)
    place_key      Google place id parsed from url (0x...:0x... or ChIJ...);
                   blank only when the source row had no usable url

DEDUPE
  Union-find on:
    1. Google place ID (both 0x...:0x... and ChIJ... forms unified)
    2. normalized title + last 10 digits of phone
    3. normalized title + rounded latitude/longitude (4 decimals)
    4. normalized title + street + city
  When duplicate copies merge, blank fields are filled from the other copies and
  the row from the highest-priority layer is kept. Non-snapshot files outrank
  .bak/_backup copies of the same layer.

SOURCES INCLUDED PER DISTRICT
  - every <district>_*.xlsx in google_scraper/ (mobile_all, mobile_clean,
    mobile_full, mobile_recovered, strips_merged/clean, master_all, previews,
    rescrapes, ...)
  - every workbook in every folder starting with <district>_ (recursively),
    including <district>_strips_*, <district>_talukas_*, nested subfolders
    (e.g. solapur_talukas_20261202/south_solapur_5q*), _prev/_partial files,
    and _backup_* subfolders
  - _backups/<district>_*/ and *.bak snapshots (included as lower-priority copies)
  - merged_30_districts/<district>_mobile_all.xlsx
  - maharashtra_districts/<district>_mobile_all.xlsx
  - special folders: "pune final excel", "solapur final excel",
    "mumbai_suburban_deep19"
  Excluded: summary-only sheets with no title header, Goa files
  (north_goa, south_goa, goa folders), kushavati_* (Canacona, South Goa),
  and the generated output folder itself.

AUDIT
  Every xlsx in google_scraper/ mapped to a district was checked:
  all files containing title data are present in their district's sources sheet.
  Files not listed are zero-row / header-only leftovers or non-Maharashtra
  (Goa) files.

TOTALS
  36 districts, 804,714 source rows read, 97,941 unique places,
  60,537 shops-sheet rows.
