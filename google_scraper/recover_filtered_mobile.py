# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///

"""Recover mobile shops that the scraper put in a workbook's `filtered_out` sheet.

The scraper keeps a row only when Google's structured category matches the
mobile/electronics allowlist. Businesses whose *name* is clearly a mobile shop
but whose Google category is something else (or missing) end up in
`filtered_out`. Those are real leads and are usually worth recovering.

This script reads every `strip_*_mobile_all.xlsx` in a run folder and writes:

    recovered   mobile-named shops not already present in any `shops` sheet
    review      possible shops that need a human look (electronics category
                with no phone word, or a weak signal such as telecom/recharge)
    junk        dropped rows (another trade in the name, or no mobile signal
                at all) with the reason
    summary     counts and the source folder

Deduplication is by Google place URL, falling back to
(title, latitude, longitude), so a business found in two overlapping strips or
already in the main master is not added twice.

Usage:
    python recover_filtered_mobile.py --dir latur_strips_20261208 ^
        --out latur_mobile_recovered.xlsx
"""

from __future__ import annotations

import argparse
import re
import sys
from collections import Counter
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from clean_solapur_master import (CORE_CATEGORIES, ELEC_CATEGORIES,
                                  junk_hits)

if sys.platform == 'win32':
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass

# A name matching this is treated as a mobile shop even if the category is
# generic. Word boundaries keep "automobile" out.
MOBILE_RX = re.compile(
    r'\bmobiles?\b|\bmobail\b|मोबाईल|मोबाइल|मोबाईल्स|मोबाइल्स|'
    r'cell ?phone|smart ?phone|\bphone\b|फोन', re.I)

# Weaker signals: relevant, but not enough on their own to auto-recover.
MEDIUM_RX = re.compile(r'\btelecom\b|\brecharge\b|\bsim\b|digital', re.I)

HEADER_FILL = 'DDDDDD'
FLAG_FILL = 'FFF2CC'

WIDTHS = {
    'title': 38, 'totalScore': 10, 'reviewsCount': 12, 'street': 34,
    'city': 18, 'state': 16, 'countryCode': 11, 'website': 32,
    'phone': 18, 'url': 40, 'categoryName': 26, 'latitude': 12,
    'longitude': 12, 'recoveryReason': 40, 'junkReason': 28,
}


def norm(value) -> str:
    return re.sub(r'\s+', ' ', str(value or '')).strip().lower()


def row_key(row: dict) -> str:
    """Stable identity for dedupe: place URL, else title + rounded coords."""
    url = norm(row.get('url'))
    if url:
        return 'u:' + re.sub(r'[?#].*$', '', url).rstrip('/')
    try:
        lat = round(float(row.get('latitude')), 5)
        lon = round(float(row.get('longitude')), 5)
    except (TypeError, ValueError):
        lat = lon = ''
    return 't:%s|%s|%s' % (norm(row.get('title')), lat, lon)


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


def classify(row: dict) -> tuple[str, str]:
    """Return (bucket, reason) for one filtered row."""
    title = str(row.get('title') or '')
    category = str(row.get('categoryName') or '').strip()

    if MOBILE_RX.search(title):
        return 'recovered', 'mobile word in name'

    hits = junk_hits(title)
    if hits:
        return 'junk', 'other trade: ' + ', '.join(hits)

    if category in CORE_CATEGORIES:
        return 'recovered', 'core mobile category'

    if category in ELEC_CATEGORIES:
        return 'review', 'electronics category, no mobile word in name'

    if MEDIUM_RX.search(title):
        return 'review', 'weak mobile signal: ' + MEDIUM_RX.search(title).group(0)

    return 'junk', 'no mobile name/category' + (': ' + category if category else '')


def write_sheet(ws, header: list[str], rows: list[dict]) -> None:
    ws.append(header)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
        cell.alignment = Alignment(horizontal='center')
    for r in rows:
        ws.append([r.get(c, '') for c in header])
    for idx, name in enumerate(header, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = WIDTHS.get(name, 16)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions


def process(src: Path, dst: Path) -> None:
    files = sorted(src.glob('strip_*_mobile_all.xlsx'))
    if not files:
        raise SystemExit(f'no strip workbooks in {src}')

    shop_keys: set[str] = set()
    header: list[str] = []
    candidates: dict[str, dict] = {}

    for path in files:
        h, shops = read_sheet(path, 'shops')
        header = header or h
        for row in shops:
            shop_keys.add(row_key(row))

        _, filtered = read_sheet(path, 'filtered_out')
        for row in filtered:
            key = row_key(row)
            if key in shop_keys or key in candidates:
                continue
            candidates[key] = row

    buckets: dict[str, list[dict]] = {'recovered': [], 'review': [], 'junk': []}
    for row in candidates.values():
        bucket, reason = classify(row)
        row = dict(row)
        if bucket == 'junk':
            row['junkReason'] = reason
        else:
            row['recoveryReason'] = reason
        buckets[bucket].append(row)

    for group in buckets.values():
        group.sort(key=lambda r: norm(r.get('title')))

    base_header = header or ['title', 'categoryName', 'phone', 'url',
                             'latitude', 'longitude']
    wb = Workbook()
    write_sheet(wb.active, base_header + ['recoveryReason'],
                buckets['recovered'])
    wb.active.title = 'recovered'
    write_sheet(wb.create_sheet('review'), base_header + ['recoveryReason'],
                buckets['review'])
    write_sheet(wb.create_sheet('junk'), base_header + ['junkReason'],
                buckets['junk'])

    summary = wb.create_sheet('summary')
    summary.append([f'{src.name} - filtered_out mobile recovery'])
    summary['A1'].font = Font(bold=True, size=14)
    summary.append(['generated', datetime.now().strftime('%Y-%m-%d %H:%M:%S')])
    summary.append(['source', str(src)])
    summary.append(['strip workbooks', len(files)])
    summary.append(['existing shops (deduped)', len(shop_keys)])
    summary.append(['filtered rows considered (deduped)', len(candidates)])
    summary.append([])
    summary.append(['sheet', 'rows'])
    for cell in summary[summary.max_row]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
    for name in ('recovered', 'review', 'junk'):
        summary.append([name, len(buckets[name])])
    summary.append(['recovered with a phone number',
                    sum(1 for r in buckets['recovered'] if r.get('phone'))])
    summary.append([])
    summary.append(['recovered reason', 'rows'])
    for cell in summary[summary.max_row]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
    for reason, n in Counter(r.get('recoveryReason')
                             for r in buckets['recovered']).most_common():
        summary.append([reason, n])
    for col, width in zip('ABC', [48, 16, 16]):
        summary.column_dimensions[col].width = width

    dst.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dst)

    print(f'saved {dst}')
    print('  existing shops:', len(shop_keys),
          '| filtered considered:', len(candidates))
    print('  recovered:', len(buckets['recovered']),
          '(with phone:', sum(1 for r in buckets['recovered'] if r.get('phone')),
          ') | review:', len(buckets['review']),
          '| junk:', len(buckets['junk']))


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--dir', dest='src', type=Path, required=True,
                    help='run folder containing strip_*_mobile_all.xlsx')
    ap.add_argument('--out', dest='dst', type=Path, required=True)
    args = ap.parse_args()
    process(args.src.resolve(), args.dst.resolve())
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
