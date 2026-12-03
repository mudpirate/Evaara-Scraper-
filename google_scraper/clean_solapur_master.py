# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///
"""Audit the Solapur master for rows that are not mobile shops.

The scraper already filters on Google's structured `categoryName`, so every row
in the master is either a phone shop or an electronics shop. Two kinds of
non-mobile rows still get through:

  * miscategorised businesses whose *name* is another trade (hardware, kirana,
    furniture, tyre, xerox, solar, battery, welding, computer ...)
  * generic "Electronics store" listings that may sell TVs/appliances rather
    than phones

This script splits the master into:

    shops          rows kept (with a `relevance` column: core / electronics / review)
    junk_removed   rows dropped, with the matched junk word
    review         kept but flagged: electronics category with no phone word in
                   the name, i.e. worth a manual look

Usage:
    python clean_solapur_master.py
    python clean_solapur_master.py --in "solapur final excel/solapur_master_all.xlsx" \
        --out "solapur final excel/solapur_master_clean.xlsx"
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

ROOT = Path(__file__).resolve().parent
DEFAULT_IN = ROOT / 'solapur final excel' / 'solapur_master_all.xlsx'
DEFAULT_OUT = ROOT / 'solapur final excel' / 'solapur_master_clean.xlsx'

CORE_CATEGORIES = {
    'Cell phone store', 'Mobile phone repair shop', 'Cell phone accessory store',
    'Phone repair service', 'Cell phone charging station',
    'Telecommunications service provider',
}
ELEC_CATEGORIES = {
    'Electronics store', 'Electronics repair shop', 'Electronics wholesaler',
    'Electronics Accessories Wholesaler', 'Electronics Company',
    'Electrical & Electronics Stores',
}

# Words that mean the business is another trade entirely. Only used when the
# name has no phone signal at all.
JUNK_NAME_TERMS = [
    'furniture', 'hardware', 'solar', 'battery', 'batteries', 'tyre', 'tire',
    'car rental', 'xerox', 'photocopy', 'kirana', 'general store', 'welding',
    'machin', 'agro', 'fruit', 'music system', 'light house', 'plumbing',
    'paint', 'tiles', 'cement', 'computer', 'laptop', 'mobile home', 'caterer',
    'borewell', 'pump', 'auto parts', 'garage', 'salon', 'bakery', 'medical',
    'pharmacy', 'cloth', 'garment', 'tailor', 'grocery', 'supermarket', 'hotel',
    'restaurant', 'travel', 'insurance', 'bank',
    'bhaji', 'mandai', 'oil mill', 'scale', 'substation', 'spring',
    'engg', 'alignment', 'watch',
]

# A name containing one of these is a phone shop even if it also says
# "electrical" or "general store".
PHONE_SIGNALS = [
    'mobile', 'mobail', 'mob', 'cell', 'phone', 'telecom', 'smartphone',
    'recharge', 'sim', 'digital',
]
# Devanagari names never reach the [a-z] word splitter above.
PHONE_SIGNALS_DEVANAGARI = ('मोबाईल', 'मोबाइल', 'मोबाईल्स', 'फोन', 'सेल')

HEADER_FILL = 'DDDDDD'
CHAIN_FILL = 'C6EFCE'
NO_PHONE_FILL = 'FFEB9C'
FLAG_FILL = 'FFF2CC'


def words(text: str) -> set[str]:
    return set(re.findall(r'[a-z]+', text.lower()))


def has_phone_signal(title: str) -> bool:
    if any(sig in title for sig in PHONE_SIGNALS_DEVANAGARI):
        return True
    ws = words(title)
    return any(w.startswith(sig) for w in ws for sig in PHONE_SIGNALS)


def junk_hits(title: str) -> list[str]:
    low = title.lower()
    ws = words(title)
    hits = []
    for term in JUNK_NAME_TERMS:
        if ' ' in term:
            if term in low:
                hits.append(term)
        elif any(w.startswith(term) for w in ws):
            hits.append(term)
    return hits


def read_rows(path: Path) -> tuple[list[str], list[dict]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb['shops']
        rows = ws.iter_rows(values_only=True)
        header = [str(c or '').strip() for c in next(rows)]
        out = []
        for values in rows:
            if not values or all(v is None or str(v).strip() == '' for v in values):
                continue
            out.append({c: values[i] if i < len(values) else None
                        for i, c in enumerate(header)})
        return header, out
    finally:
        wb.close()


def write_sheet(ws, header: list[str], rows: list[dict], widths: dict) -> None:
    ws.append(header)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
        cell.alignment = Alignment(horizontal='center')
    for r in rows:
        ws.append([r.get(c, '') for c in header])
    for idx, name in enumerate(header, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = widths.get(name, 16)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument('--in', dest='src', type=Path, default=DEFAULT_IN)
    ap.add_argument('--out', dest='dst', type=Path, default=DEFAULT_OUT)
    ap.add_argument('--title', default='',
                    help='summary heading (default: from the input filename)')
    args = ap.parse_args()
    heading = args.title or f'{args.src.stem} - mobile relevance audit'

    header, rows = read_rows(args.src)
    header = header + ['relevance'] if 'relevance' not in header else header

    kept: list[dict] = []
    junk: list[dict] = []
    review: list[dict] = []

    for r in rows:
        title = str(r.get('title') or '')
        category = str(r.get('categoryName') or '').strip()
        phone = has_phone_signal(title)
        hits = junk_hits(title) if not phone else []

        if hits:
            d = dict(r)
            d['junkReason'] = ', '.join(hits)
            junk.append(d)
            continue

        if category in CORE_CATEGORIES:
            r['relevance'] = 'core'
            kept.append(r)
        elif category in ELEC_CATEGORIES:
            if phone:
                r['relevance'] = 'electronics'
                kept.append(r)
            else:
                r['relevance'] = 'review'
                r['reviewReason'] = 'electronics category, no phone word in name'
                review.append(r)
        else:
            r['relevance'] = 'other'
            kept.append(r)

    wb = Workbook()
    widths = {
        'title': 38, 'totalScore': 10, 'reviewsCount': 12, 'street': 34,
        'city': 18, 'state': 16, 'countryCode': 11, 'website': 32,
        'phone': 18, 'url': 40, 'categoryName': 26, 'latitude': 12,
        'longitude': 12, 'chainStore': 11, 'taluka': 18, 'foundIn': 44,
        'sourceCount': 12, 'relevance': 12, 'junkReason': 24,
    }
    write_sheet(wb.active, header, kept, widths)
    wb.active.title = 'shops'

    write_sheet(wb.create_sheet('junk_removed'),
                header + (['junkReason'] if 'junkReason' not in header else []),
                junk, widths)

    write_sheet(wb.create_sheet('review'),
                header + (['reviewReason'] if 'reviewReason' not in header else []),
                [dict(r) for r in review], widths)

    summary = wb.create_sheet('summary')
    summary.append([heading])
    summary['A1'].font = Font(bold=True, size=14)
    summary.append(['generated', datetime.now().strftime('%Y-%m-%d %H:%M:%S')])
    summary.append(['source', str(args.src)])
    summary.append([])

    def head(values):
        summary.append(values)
        for cell in summary[summary.max_row]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill('solid', start_color=HEADER_FILL)

    head(['metric', 'rows'])
    summary.append(['master rows (input)', len(rows)])
    summary.append(['shops sheet (confirmed mobile)', len(kept)])
    summary.append(['  core mobile categories',
                    sum(1 for r in kept if r['relevance'] == 'core')])
    summary.append(['  electronics category, name mentions phone',
                    sum(1 for r in kept if r['relevance'] == 'electronics')])
    summary.append(['review sheet (kept, needs a look)', len(review)])
    summary.append(['junk_removed sheet (dropped)', len(junk)])

    summary.append([])
    head(['category', 'shops', 'review', 'junk removed'])
    kept_c = Counter(str(r.get('categoryName') or '') for r in kept)
    review_c = Counter(str(r.get('categoryName') or '') for r in review)
    junk_c = Counter(str(r.get('categoryName') or '') for r in junk)
    for cat in sorted(set(kept_c) | set(junk_c) | set(review_c),
                      key=lambda c: -(kept_c[c] + junk_c[c] + review_c[c])):
        summary.append([cat, kept_c.get(cat, 0), review_c.get(cat, 0),
                        junk_c.get(cat, 0)])

    summary.append([])
    head(['junk word matched', 'rows'])
    reason_c = Counter()
    for r in junk:
        for term in str(r['junkReason']).split(', '):
            reason_c[term] += 1
    for term, n in reason_c.most_common():
        summary.append([term, n])

    for col, width in zip('ABC', [48, 12, 14]):
        summary.column_dimensions[col].width = width

    args.dst.parent.mkdir(parents=True, exist_ok=True)
    wb.save(args.dst)

    print(f'saved {args.dst}')
    print(f'input rows={len(rows)}  kept={len(kept)}  junk={len(junk)}  '
          f'review={len(review)}')
    print('relevance:', dict(Counter(r['relevance'] for r in kept)))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
