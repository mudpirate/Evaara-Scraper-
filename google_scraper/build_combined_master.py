#!/usr/bin/env python
# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///
"""Build a combined per-district master: scraped shops + recovered shops.

`merge_taluka_runs.py` produces `<district>_mobile_all.xlsx` from the strip
workbooks (sheet `shops`). `recover_filtered_mobile.py` then harvests
mobile-named businesses that the category filter dropped, into
`<district>_mobile_recovered.xlsx` (sheet `recovered`).

This script joins the two into one workbook per district:

    shops        scraped rows first, then recovered rows, with two extra
                 columns:
                     source          scrape | filtered_recovered
                     recoveryReason  why the row was recovered (blank for
                                     scraped rows)
    recovered_only  just the recovered rows (same columns as `shops`)
    duplicates   carried over from the master's own `duplicates` sheet
    summary      row counts, phone coverage, duplicate-skips

Deduplication reuses `recover_filtered_mobile.row_key` (place URL, else
title + rounded coordinates) so a recovered business that already exists in
the master is skipped even if the recovery pass missed it.

Usage:
    python build_combined_master.py
    python build_combined_master.py --district latur
"""

from __future__ import annotations

import argparse
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from recover_filtered_mobile import norm, row_key

if sys.platform == 'win32':
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass

DISTRICTS = ('latur', 'chandrapur', 'akola', 'yavatmal', 'beed', 'buldhana', 'sindhudurg', 'dharashiv', 'ratnagiri', 'parbhani', 'jalna', 'nanded', 'mumbai_suburban', 'nagpur')
HEADER_FILL = 'DDDDDD'
RECOVERED_FILL = 'E2EFDA'
BASE = Path(__file__).resolve().parent

WIDTHS = {
    'title': 38, 'totalScore': 10, 'reviewsCount': 12, 'street': 34,
    'city': 18, 'state': 16, 'countryCode': 11, 'website': 32,
    'phone': 18, 'url': 40, 'categoryName': 26, 'latitude': 12,
    'longitude': 12, 'chainStore': 11, 'foundIn': 34, 'sourceCount': 12,
    'recoveryReason': 40, 'source': 18, 'duplicateOf': 18, 'keptIn': 34,
}


def read_sheet(path: Path, sheet: str) -> tuple[list[str], list[dict]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet not in wb.sheetnames:
            return [], []
        rows = wb[sheet].iter_rows(values_only=True)
        header = [str(c or '').strip() for c in next(rows)]
        out = []
        for values in rows:
            if not values or all(v is None or str(v).strip() == '' for v in values):
                continue
            out.append({header[i]: values[i]
                        for i in range(len(header)) if i < len(values)})
        return header, out
    finally:
        wb.close()


def write_sheet(ws, header: list[str], rows: list[dict],
                fill_first: int = 0) -> None:
    if not header:
        ws.append(['(empty)'])
        return
    ws.append(header)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
        cell.alignment = Alignment(horizontal='center')
    for idx, r in enumerate(rows):
        ws.append([r.get(c) if r.get(c) != '' else None for c in header])
        if idx < fill_first:
            for cell in ws[ws.max_row]:
                cell.fill = PatternFill('solid', start_color=RECOVERED_FILL)
    for i, name in enumerate(header, start=1):
        ws.column_dimensions[get_column_letter(i)].width = WIDTHS.get(name, 16)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions


def process(district: str, base: Path) -> None:
    master_path = base / f'{district}_mobile_all.xlsx'
    rec_path = base / f'{district}_mobile_recovered.xlsx'
    for path in (master_path, rec_path):
        if not path.exists():
            raise SystemExit(f'missing input: {path}')

    master_header, shops = read_sheet(master_path, 'shops')
    dup_header, duplicates = read_sheet(master_path, 'duplicates')
    _, rec_rows = read_sheet(rec_path, 'recovered')

    if not master_header:
        raise SystemExit(f'no shops header in {master_path}')

    shop_keys = {row_key(r) for r in shops}
    added: list[dict] = []
    skipped = 0
    for row in rec_rows:
        key = row_key(row)
        if key in shop_keys:
            skipped += 1
            continue
        shop_keys.add(key)
        row = dict(row)
        row['source'] = 'filtered_recovered'
        added.append(row)
    added.sort(key=lambda r: norm(r.get('title')))

    combined_header = master_header + ['recoveryReason', 'source']
    combined: list[dict] = []
    for row in shops:
        row = dict(row)
        row['source'] = 'scrape'
        combined.append(row)
    combined.extend(added)

    recovered_header = [c for c in combined_header]
    recovered_only = [{c: r.get(c) for c in recovered_header} for r in added]

    wb = Workbook()
    ws = wb.active
    ws.title = 'shops'
    write_sheet(ws, combined_header, combined, fill_first=len(added))

    ws = wb.create_sheet('recovered_only')
    write_sheet(ws, recovered_header, recovered_only)

    ws = wb.create_sheet('duplicates')
    write_sheet(ws, dup_header, duplicates)

    total_phone = sum(1 for r in combined if r.get('phone'))
    rec_phone = sum(1 for r in added if r.get('phone'))

    summary = wb.create_sheet('summary')
    summary.append([f'{district} combined master'])
    summary['A1'].font = Font(bold=True, size=14)
    summary.append(['generated', datetime.now().strftime('%Y-%m-%d %H:%M:%S')])
    summary.append(['scraped master', master_path.name])
    summary.append(['recovered source', rec_path.name])
    summary.append([])
    summary.append(['metric', 'rows'])
    for cell in summary[summary.max_row]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
    summary.append(['scraped shops', len(shops)])
    summary.append(['recovered shops added', len(added)])
    summary.append(['recovered rows skipped as duplicates', skipped])
    summary.append(['total shops', len(combined)])
    summary.append(['with a phone number', total_phone])
    summary.append(['recovered with a phone number', rec_phone])
    summary.append([])
    summary.append(['sheet', 'rows'])
    for cell in summary[summary.max_row]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
    summary.append(['shops', len(combined)])
    summary.append(['recovered_only', len(recovered_only)])
    summary.append(['duplicates', len(duplicates)])
    for col, width in zip('AB', [46, 18]):
        summary.column_dimensions[col].width = width

    dst = base / f'{district}_mobile_full.xlsx'
    wb.save(dst)

    print(f'saved {dst.name}')
    print(f'  scraped {len(shops)} + recovered {len(added)} '
          f'(skipped dupes {skipped}) = {len(combined)} shops')
    print(f'  with phone: {total_phone} total, {rec_phone} from recovery')


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--district', action='append', choices=DISTRICTS,
                    help='district to build (repeatable); default all three')
    args = ap.parse_args()
    for district in args.district or DISTRICTS:
        process(district, BASE)
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
