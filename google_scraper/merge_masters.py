# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///
"""Union two district masters by Google place ID.

Use this to combine two partial scrapes of the same district (for example a
taluka-wise run and a strip run). Rows from the first file win when a shop is
in both; rows that exist only in the second file are still kept, so the result
is the most complete set either run produced.

    python merge_masters.py today.xlsx last_night.xlsx --out union.xlsx

The output has a `sourceRun` column: `base`, `extra`, or `both`.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from openpyxl import Workbook

from merge_taluka_runs import (EXTRA_COLS, HEADER_FILL, STD_COLS, place_id,
                               read_sheet, write_sheet)
from openpyxl.styles import Alignment, Font, PatternFill

if sys.platform == 'win32':
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass


def load(path: Path) -> dict[str, dict]:
    rows = {}
    for row in read_sheet(path):
        pid = place_id(row) or 'url:' + str(row.get('url') or '')
        rows[pid] = row
    return rows


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('base', type=Path, help='preferred file (newer run)')
    ap.add_argument('extra', type=Path, help='supplementary file (older run)')
    ap.add_argument('--out', type=Path, required=True)
    ap.add_argument('--base-label', default='base')
    ap.add_argument('--extra-label', default='extra')
    args = ap.parse_args()

    base = load(args.base)
    extra = load(args.extra)
    overlap = set(base) & set(extra)

    merged: list[dict] = []
    for pid, row in base.items():
        row = dict(row)
        row['sourceRun'] = (f'{args.base_label}+{args.extra_label}'
                            if pid in overlap else args.base_label)
        merged.append(row)
    for pid, row in extra.items():
        if pid in base:
            continue
        row = dict(row)
        row['sourceRun'] = args.extra_label
        merged.append(row)

    wb = Workbook()
    ws = wb.active
    ws.title = 'shops'
    write_sheet(ws, STD_COLS, merged, EXTRA_COLS + ['sourceRun'])

    summary = wb.create_sheet('summary')
    summary.append(['metric', 'value'])
    for cell in summary[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
        cell.alignment = Alignment(horizontal='center')
    for label, value in [
        ('base file', args.base.name),
        ('extra file', args.extra.name),
        (f'{args.base_label} unique', len(base)),
        (f'{args.extra_label} unique', len(extra)),
        ('in both', len(overlap)),
        ('only in base', len(base) - len(overlap)),
        ('only in extra', len(extra) - len(overlap)),
        ('union unique', len(merged)),
    ]:
        summary.append([label, value])
    summary.column_dimensions['A'].width = 24
    summary.column_dimensions['B'].width = 40

    args.out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(args.out)
    print(f'base unique : {len(base)}')
    print(f'extra unique: {len(extra)}')
    print(f'in both     : {len(overlap)}')
    print(f'only in base: {len(base) - len(overlap)}')
    print(f'only in extra: {len(extra) - len(overlap)}')
    print(f'union unique: {len(merged)}')
    print(f'saved {args.out}')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
