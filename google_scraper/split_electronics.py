# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///
"""Strict mobile filter: move electronics-only shops out of `shops`.

Keeps only mobile / phone / accessory / repair categories in `shops` and moves
every row whose Google category contains "electronic" to a new
`electronics_extra` sheet. Duplicates belonging to moved places are removed
from the `duplicates` audit sheet. Formats are reapplied (green chain rows,
yellow no-phone rows) and the summary sheet is updated.

Usage:
    python split_electronics.py [--file PATH]
"""
from __future__ import annotations

import argparse
import re
import shutil
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

from merge_maharashtra_districts import EXTRA_COLS, STD_COLS, write_sheet
from merge_keyword_runs import write_duplicates

PID_HEX = re.compile(r'!1s(0x[0-9a-fA-F]+:0x[0-9a-fA-F]+)')
PID_B64 = re.compile(r'!19s(ChIJ[A-Za-z0-9_\-]+)')
CID = re.compile(r'[?&]cid=(\d+)')


def place_id(url) -> str | None:
    url = str(url or '')
    m = PID_HEX.search(url) or PID_B64.search(url)
    if m:
        return m.group(1).lower()
    m = CID.search(url)
    return 'cid:' + m.group(1) if m else None


def read_rows(ws) -> tuple[list[str], list[dict]]:
    rows = ws.iter_rows(values_only=True)
    header = [str(h).strip() if h is not None else '' for h in next(rows)]
    data = [
        dict(zip(header, values))
        for values in rows
        if values and any(v is not None and str(v).strip() != '' for v in values)
    ]
    return header, data


def is_electronics(row: dict) -> bool:
    return 'electronic' in str(row.get('categoryName') or '').lower()


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument('--file', type=Path,
                    default=Path('solapur_run_20261201/solapur_mobile_all.xlsx'))
    args = ap.parse_args()

    path = args.file
    if not path.exists():
        raise SystemExit(f'missing workbook: {path}')

    stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    backup = path.with_name(f'{path.stem}.backup_pre_strict_{stamp}.xlsx')
    shutil.copy2(path, backup)

    wb = load_workbook(path)
    _, shops = read_rows(wb['shops'])
    _, dupes = read_rows(wb['duplicates'])

    kept = [r for r in shops if not is_electronics(r)]
    moved = [r for r in shops if is_electronics(r)]
    moved_ids = {place_id(r.get('url')) for r in moved}
    moved_ids.discard(None)

    kept_dupes = [
        r for r in dupes
        if place_id(r.get('url')) not in moved_ids
    ]
    for r in kept_dupes:
        r['_file'] = r.get('sourceFile', '')

    # Rebuild shops / electronics_extra / duplicates with fresh formatting.
    for name in ('shops', 'duplicates'):
        if name in wb.sheetnames:
            wb.remove(wb[name])

    ws_shops = wb.create_sheet('shops', 0)
    write_sheet(ws_shops, STD_COLS, kept, EXTRA_COLS)

    ws_elec = wb.create_sheet('electronics_extra', 1)
    write_sheet(ws_elec, STD_COLS, moved, EXTRA_COLS)

    ws_dupes = wb.create_sheet('duplicates', 2)
    write_duplicates(ws_dupes, kept_dupes)

    # Update summary metrics.
    ws_sum = wb['summary']
    metrics = {}
    for r in range(1, ws_sum.max_row + 1):
        name = ws_sum.cell(r, 1).value
        if name is not None and str(name).strip():
            metrics[str(name).strip()] = r

    def set_metric(name: str, value) -> None:
        row = metrics.get(name)
        if row:
            ws_sum.cell(row, 2).value = value

    set_metric('unique shops in merged file', len(kept))
    set_metric('chain-store rows marked green', sum(
        1 for r in kept if str(r.get('chainStore') or '').lower() == 'yes'))
    set_metric('rows with no phone (yellow)', sum(
        1 for r in kept if not str(r.get('phone') or '').strip()))
    set_metric('shops with coordinates', sum(
        1 for r in kept if str(r.get('latitude') or '').strip()))

    ws_sum.append([])
    ws_sum.append(['electronics moved to electronics_extra', len(moved)])
    ws_sum.append(['shops after strict mobile filter', len(kept)])
    ws_sum.append(['duplicates after electronics removal', len(kept_dupes)])

    wb.save(path)
    print(f'backup -> {backup.name}')
    print(f'shops kept        = {len(kept)}')
    print(f'electronics moved = {len(moved)}')
    print(f'duplicates kept   = {len(kept_dupes)} '
          f'(removed {len(dupes) - len(kept_dupes)})')
    print(f'saved -> {path}')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
