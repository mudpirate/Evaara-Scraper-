# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///
"""Merge the Solapur taluka workbooks from the 6-taluka run into one master.

Reads the `shops` sheet of each per-taluka final, deduplicates on the Google
place ID in the Maps URL, keeps the richest copy of each shop, fills blank
fields from the other copies, and records which taluka workbooks a shop came
from in `foundIn` / `sourceCount`.

Because those runs were clipped to the district polygon, the same shop shows
up in several taluka files. The merged master keeps one row per shop; the
`duplicates` sheet lists every dropped copy and where it came from.

Usage:
    python merge_taluka_runs.py --out merged.xlsx
    python merge_taluka_runs.py --only Pandharpur Malshiras --out five.xlsx
"""

from __future__ import annotations

import argparse
import re
from collections import Counter, OrderedDict
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parent / 'solapur_talukas_20261202'

# Known taluka workbooks and their display names. `--dir` also accepts a
# Kolhapur-style folder and discovers every *_mobile_all.xlsx in it.
TALUKAS: list[tuple[str, str]] = [
    ('Pandharpur', 'pandharpur_mobile_all.xlsx'),
    ('Malshiras',  'malshiras_mobile_all.xlsx'),
    ('Sangola',    'sangola_mobile_all.xlsx'),
    ('Akkalkot',   'akkalkot_mobile_all.xlsx'),
    ('Madha',      'madha_mobile_all.xlsx'),
    ('Mohol',      'mohol_mobile_all.xlsx'),
]

SUFFIX = '_mobile_all.xlsx'


def discover(base: Path) -> list[tuple[str, str]]:
    """Every <slug>_mobile_all.xlsx in a run folder, title-cased."""
    found = []
    for path in sorted(base.glob(f'*{SUFFIX}')):
        slug = path.name[:-len(SUFFIX)]
        name = ' '.join(part.capitalize() for part in slug.split('_'))
        found.append((name, path.name))
    return found


STD_COLS = [
    'title', 'totalScore', 'reviewsCount', 'street', 'city', 'state',
    'countryCode', 'website', 'phone',
] + [f'categories/{i}' for i in range(11)] + [
    'url', 'categoryName', 'latitude', 'longitude',
]
EXTRA_COLS = ['chainStore', 'foundIn', 'sourceCount']

FIELDS_FOR_RICHNESS = (
    'phone', 'website', 'street', 'url', 'totalScore', 'reviewsCount',
    'categoryName', 'latitude', 'longitude',
)

PID_HEX = re.compile(r'!1s(0x[0-9a-fA-F]+:0x[0-9a-fA-F]+)')
PID_B64 = re.compile(r'!19s(ChIJ[A-Za-z0-9_\-]+)')
CID = re.compile(r'[?&]cid=(\d+)')

CHAIN_FILL = 'C6EFCE'
NO_PHONE_FILL = 'FFEB9C'
HEADER_FILL = 'DDDDDD'


def norm(value) -> str:
    return re.sub(r'[^\w]+', ' ', str(value or '').strip().lower()).strip()


def place_id(row: dict) -> str | None:
    url = str(row.get('url') or '')
    m = PID_HEX.search(url) or PID_B64.search(url)
    if m:
        return m.group(1).lower()
    m = CID.search(url)
    if m:
        return 'cid:' + m.group(1)
    return None


def read_sheet(path: Path, sheet: str = 'shops') -> list[dict]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet not in wb.sheetnames:
            return []
        ws = wb[sheet]
        rows = ws.iter_rows(values_only=True)
        try:
            header = next(rows)
        except StopIteration:
            return []
        cols = [str(c or '').strip() for c in header]
        if 'title' not in cols:
            return []
        out = []
        for values in rows:
            if not values or all(v is None or str(v).strip() == '' for v in values):
                continue
            out.append({c: values[i] if i < len(values) else None
                        for i, c in enumerate(cols)})
        return out
    finally:
        wb.close()


def richness(row: dict) -> int:
    return sum(1 for f in FIELDS_FOR_RICHNESS if str(row.get(f) or '').strip())


def is_chain(title) -> bool:
    text = str(title or '').lower()
    return any(name in text for name in (
        'phonewale', 'phone wale', 'croma', 'reliance digital', 'vijay sales',
        'poorvika', 'sangeetha', 'lot mobile', 'mobile store', 'myg',
        'the mobile store', 'univercell', 'bajaj electronics',
    ))


def merge(rows: list[dict]) -> tuple[list[dict], list[dict]]:
    groups: 'OrderedDict[str, list[dict]]' = OrderedDict()
    for r in rows:
        pid = r.get('_pid')
        key = pid or 'text:' + '|'.join((
            norm(r.get('title')), norm(r.get('street')), norm(r.get('city'))))
        groups.setdefault(key, []).append(r)

    shops: list[dict] = []
    dupes: list[dict] = []
    for _key, group in groups.items():
        group.sort(key=richness, reverse=True)
        base = dict(group[0])
        sources: list[str] = []
        for row in group:
            src = row['_source']
            if src not in sources:
                sources.append(src)
            for field in STD_COLS:
                if str(base.get(field) or '').strip() == '' and \
                        str(row.get(field) or '').strip() != '':
                    base[field] = row[field]
        base['foundIn'] = '; '.join(sources)
        base['sourceCount'] = len(sources)
        base['chainStore'] = 'Yes' if is_chain(base.get('title')) else ''
        shops.append(base)

        for row in group[1:]:
            d = dict(row)
            d['duplicateOf'] = base.get('title')
            d['keptIn'] = base['foundIn']
            dupes.append(d)
    return shops, dupes


def apply_row_style(ws, row_num: int, values: list, chain: bool,
                    phone_idx: int) -> None:
    green = PatternFill('solid', start_color=CHAIN_FILL)
    yellow = PatternFill('solid', start_color=NO_PHONE_FILL)
    if chain:
        for idx in range(len(values)):
            if idx != phone_idx:
                ws.cell(row=row_num, column=idx + 1).fill = green
    phone_val = str(values[phone_idx] or '').strip()
    if phone_val:
        if chain:
            ws.cell(row=row_num, column=phone_idx + 1).fill = green
    else:
        ws.cell(row=row_num, column=phone_idx + 1).fill = yellow


def write_sheet(ws, cols: list[str], rows: list[dict], extra: list[str]) -> None:
    header = cols + extra
    ws.append(header)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
        cell.alignment = Alignment(horizontal='center')
    phone_idx = header.index('phone')
    for r in rows:
        values = [r.get(c, '') for c in header]
        ws.append(values)
        chain = str(r.get('chainStore') or '').strip().lower() == 'yes'
        apply_row_style(ws, ws.max_row, values, chain, phone_idx)

    widths = {
        'title': 38, 'totalScore': 10, 'reviewsCount': 12, 'street': 34,
        'city': 18, 'state': 16, 'countryCode': 11, 'website': 32,
        'phone': 18, 'url': 40, 'categoryName': 26, 'latitude': 12,
        'longitude': 12, 'chainStore': 11, 'foundIn': 44, 'sourceCount': 12,
    }
    for idx, name in enumerate(header, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = widths.get(name, 16)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions


def write_duplicates(ws, dupes: list[dict]) -> None:
    cols = STD_COLS + ['foundIn', 'duplicateOf', 'keptIn']
    ws.append(cols)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
        cell.alignment = Alignment(horizontal='center')
    for r in dupes:
        ws.append([r.get(c, '') for c in cols])
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument('--out', type=Path, required=True)
    ap.add_argument('--dir', type=Path, default=None,
                    help='run folder to read (default: solapur_talukas_20261202)')
    ap.add_argument('--only', nargs='*', default=None,
                    help='taluka names to include (default: all)')
    args = ap.parse_args()

    base = args.dir.resolve() if args.dir else BASE
    if args.dir:
        sources = [(n, base / f) for n, f in discover(base)]
    else:
        sources = [(n, base / f) for n, f in TALUKAS]
    if args.only:
        wanted = {n.lower() for n in args.only}
        sources = [(n, p) for n, p in sources if n.lower() in wanted]
        missing = wanted - {n.lower() for n, _ in sources}
        if missing:
            raise SystemExit(f'unknown taluka(s): {", ".join(sorted(missing))}')
    if not sources:
        raise SystemExit(f'no *_mobile_all.xlsx inputs in {base}')

    rows: list[dict] = []
    per_source: dict[str, dict] = {}
    for name, path in sources:
        if not path.exists():
            raise SystemExit(f'missing input: {path}')
        sheet_rows = read_sheet(path)
        ids = set()
        for r in sheet_rows:
            pid = place_id(r) or 'url:' + str(r.get('url') or '')
            ids.add(pid)
            r['_pid'] = pid
            r['_source'] = name
            rows.append(r)
        per_source[name] = {'file': path.name, 'rows': len(sheet_rows),
                            'unique': len(ids), 'ids': ids}
        print(f'{name:12s} rows={len(sheet_rows):4d} unique={len(ids):4d}')

    shops, dupes = merge(rows)

    pid_count = Counter()
    for info in per_source.values():
        for pid in info['ids']:
            pid_count[pid] += 1

    wb = Workbook()
    write_sheet(wb.active, STD_COLS, shops, EXTRA_COLS)
    wb.active.title = 'shops'
    write_duplicates(wb.create_sheet('duplicates'), dupes)

    summary = wb.create_sheet('summary')
    summary.append([f'{base.name} merge'])
    summary['A1'].font = Font(bold=True, size=14)
    summary.append(['generated', datetime.now().strftime('%Y-%m-%d %H:%M:%S')])
    summary.append([])
    summary.append(['source', 'file', 'shops rows', 'distinct places',
                    'also in other sources', 'only in this source'])
    for cell in summary[4]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
        cell.alignment = Alignment(horizontal='center')
    for name, info in per_source.items():
        ids = info['ids']
        shared = sum(1 for p in ids if pid_count[p] > 1)
        summary.append([name, info['file'], info['rows'], len(ids), shared,
                        len(ids) - shared])

    summary.append([])
    summary.append(['metric', 'value'])
    for cell in summary[summary.max_row]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
    summary.append(['taluka workbooks', len(sources)])
    summary.append(['rows across inputs', len(rows)])
    summary.append(['unique shops (merged)', len(shops)])
    summary.append(['duplicate rows dropped', len(dupes)])
    summary.append(['shops in 2+ talukas',
                    sum(1 for s in shops if int(s.get('sourceCount') or 0) > 1)])

    dist = Counter(int(s.get('sourceCount') or 0) for s in shops)
    summary.append([])
    summary.append(['shops found in N talukas', 'shops'])
    for cell in summary[summary.max_row]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
    for k in sorted(dist):
        summary.append([k, dist[k]])

    for col, width in zip('ABCDEF', [14, 34, 12, 16, 20, 20]):
        summary.column_dimensions[col].width = width

    args.out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(args.out)

    print(f'\nsaved {args.out}')
    print(f'inputs={len(sources)} rows={len(rows)} unique={len(shops)} '
          f'dupes={len(dupes)}')
    print('by sourceCount:', dict(sorted(dist.items())))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
