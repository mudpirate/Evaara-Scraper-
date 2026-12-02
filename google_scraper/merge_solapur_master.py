# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///
"""Merge every workbook in `solapur final excel` into one district master.

Inputs are already-deduplicated taluka/area merges, so this step only has to
remove the overlap *between* them:

  * solapur_4_talukas_merged_master.xlsx  -> Karmala, North Solapur, Barshi,
                                             Mangalwedha
  * solapur_6_talukas_merged.xlsx         -> Pandharpur, Malshiras, Sangola,
                                             Akkalkot, Madha, Mohol
  * south_solapur_mobile_all.xlsx         -> South Solapur (older district run)

Shops are matched on the Google place ID in the Maps URL. The richest copy of
each shop is kept and blank fields are filled from the other copies.

Each shop also gets a `taluka` column resolved from the 11 taluka polygons in
maharashtra/polygons/solapur_talukas, so border spill is attributed to the
taluka that actually contains the coordinates.

Output sheets:
    shops        one row per unique shop
    duplicates   every dropped copy, with the row it was merged into
    summary      per-input stats, per-taluka counts, overlap matrix

Usage:
    python merge_solapur_master.py
    python merge_solapur_master.py --folder "solapur final excel" --out master.xlsx
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from collections import Counter, OrderedDict
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import grid

ROOT = Path(__file__).resolve().parent
DEFAULT_FOLDER = ROOT / 'solapur final excel'
POLY_DIR = ROOT / 'maharashtra' / 'polygons' / 'solapur_talukas'
DEFAULT_OUT = 'solapur_master_all.xlsx'

STD_COLS = [
    'title', 'totalScore', 'reviewsCount', 'street', 'city', 'state',
    'countryCode', 'website', 'phone',
] + [f'categories/{i}' for i in range(11)] + [
    'url', 'categoryName', 'latitude', 'longitude',
]
EXTRA_COLS = ['chainStore', 'taluka', 'foundIn', 'sourceCount']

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


def load_taluka_shapes() -> list[tuple[str, list[grid.PolygonShape]]]:
    index = json.loads((POLY_DIR / 'index.json').read_text(encoding='utf-8'))
    shapes = []
    for entry in index['talukas']:
        path = POLY_DIR / entry['file']
        if not path.exists():
            continue
        data = json.loads(path.read_text(encoding='utf-8'))
        shapes.append((entry['name'], grid.parse_polygon_geojson(data)))
    return shapes


def taluka_at(lat, lon, shapes) -> str:
    if not isinstance(lat, (int, float)) or not isinstance(lon, (int, float)):
        return ''
    for name, polys in shapes:
        if grid.polygon_contains_any(float(lat), float(lon), polys):
            return name
    return ''


def talukas_from_foundin(row: dict, known: set[str]) -> list[str]:
    raw = str(row.get('foundIn') or '').strip()
    tokens = [t.strip() for t in raw.split(';') if t.strip()]
    if tokens and all(t in known for t in tokens):
        return tokens
    return []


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
        found: list[str] = []
        for row in group:
            if row['_source'] not in sources:
                sources.append(row['_source'])
            for tal in row.get('_talukas') or []:
                if tal not in found:
                    found.append(tal)
            for field in STD_COLS:
                if str(base.get(field) or '').strip() == '' and \
                        str(row.get(field) or '').strip() != '':
                    base[field] = row[field]
        base['foundIn'] = '; '.join(sources)
        base['sourceCount'] = len(sources)
        base['chainStore'] = 'Yes' if is_chain(base.get('title')) else ''
        base['_found'] = found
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
        'longitude': 12, 'chainStore': 11, 'taluka': 18, 'foundIn': 44,
        'sourceCount': 12,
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


def header_row(ws, values: list) -> None:
    ws.append(values)
    for cell in ws[ws.max_row]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
        cell.alignment = Alignment(horizontal='center')


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument('--folder', type=Path, default=DEFAULT_FOLDER)
    ap.add_argument('--out', type=Path, default=None,
                    help='output path (default: <folder>/solapur_master_all.xlsx)')
    ap.add_argument('--no-polygon', action='store_true',
                    help='skip taluka polygon attribution')
    args = ap.parse_args()

    folder = args.folder.resolve()
    out = (args.out or folder / DEFAULT_OUT).resolve()
    if not folder.is_dir():
        raise SystemExit(f'missing folder: {folder}')

    inputs = sorted(p for p in folder.glob('*.xlsx')
                    if p.resolve() != out and not p.name.startswith('~$'))
    if not inputs:
        raise SystemExit(f'no .xlsx inputs in {folder}')

    shapes: list[tuple[str, list[grid.PolygonShape]]] = []
    if not args.no_polygon:
        shapes = load_taluka_shapes()
        print(f'taluka polygons: {len(shapes)}')
    known_talukas = {name for name, _ in shapes}

    rows: list[dict] = []
    per_source: dict[str, dict] = {}
    for path in inputs:
        sheet_rows = read_sheet(path)
        label = path.stem
        ids: set[str] = set()
        for r in sheet_rows:
            pid = place_id(r) or 'url:' + str(r.get('url') or '')
            ids.add(pid)
            r['_pid'] = pid
            r['_source'] = label
            r['_talukas'] = talukas_from_foundin(r, known_talukas)
            rows.append(r)
        per_source[label] = {'file': path.name, 'rows': len(sheet_rows),
                             'ids': ids}
        print(f'{label:40s} rows={len(sheet_rows):5d} distinct={len(ids):5d}')

    shops, dupes = merge(rows)

    # Taluka attribution: polygon first, then the foundIn tags of the copies.
    missing_coords = 0
    outside = 0
    for s in shops:
        tal = taluka_at(s.get('latitude'), s.get('longitude'), shapes) \
            if shapes else ''
        if not tal and shapes:
            if not isinstance(s.get('latitude'), (int, float)):
                missing_coords += 1
            else:
                outside += 1
            found = s.get('_found') or []
            tal = found[0] if len(found) == 1 else ''
        s['taluka'] = tal

    pid_count = Counter()
    for info in per_source.values():
        for pid in info['ids']:
            pid_count[pid] += 1

    wb = Workbook()
    write_sheet(wb.active, STD_COLS, shops, EXTRA_COLS)
    wb.active.title = 'shops'
    write_duplicates(wb.create_sheet('duplicates'), dupes)

    summary = wb.create_sheet('summary')
    summary.append(['Solapur district master'])
    summary['A1'].font = Font(bold=True, size=14)
    summary.append(['generated', datetime.now().strftime('%Y-%m-%d %H:%M:%S')])
    summary.append(['folder', str(folder)])
    summary.append([])

    header_row(summary, ['source', 'file', 'rows', 'distinct places',
                         'also in other sources', 'only in this source'])
    for label, info in per_source.items():
        ids = info['ids']
        shared = sum(1 for p in ids if pid_count[p] > 1)
        summary.append([label, info['file'], info['rows'], len(ids), shared,
                        len(ids) - shared])

    summary.append([])
    header_row(summary, ['metric', 'value'])
    summary.append(['input workbooks', len(inputs)])
    summary.append(['rows across inputs', len(rows)])
    summary.append(['unique shops (master)', len(shops)])
    summary.append(['duplicate rows removed', len(dupes)])
    summary.append(['duplicate rate',
                    f'{len(dupes) / len(rows) * 100:.1f}%' if rows else '0%'])
    summary.append(['shops in 2+ inputs',
                    sum(1 for s in shops if int(s.get('sourceCount') or 0) > 1)])
    summary.append(['shops with coordinates',
                    sum(1 for s in shops
                        if isinstance(s.get('latitude'), (int, float)))])
    summary.append(['shops with phone',
                    sum(1 for s in shops if str(s.get('phone') or '').strip())])
    summary.append(['chain-store rows', sum(
        1 for s in shops if s.get('chainStore') == 'Yes')])
    if shapes:
        summary.append(['no coordinates (taluka from tags)', missing_coords])
        summary.append(['coordinates outside all talukas', outside])

    dist = Counter(int(s.get('sourceCount') or 0) for s in shops)
    summary.append([])
    header_row(summary, ['shops found in N input workbooks', 'shops'])
    for k in sorted(dist):
        summary.append([k, dist[k]])

    if shapes:
        tal_counts = Counter(s.get('taluka') or '(unassigned)' for s in shops)
        summary.append([])
        header_row(summary, ['taluka (polygon)', 'shops'])
        for name, _ in shapes:
            summary.append([name, tal_counts.get(name, 0)])
        if tal_counts.get('(unassigned)'):
            summary.append(['(unassigned)', tal_counts['(unassigned)']])
        summary.append(['TOTAL', len(shops)])

    summary.append([])
    header_row(summary, ['input'] + [p.stem for p in inputs])
    for a in per_source:
        summary.append([a] + [
            '' if a == b else len(per_source[a]['ids'] & per_source[b]['ids'])
            for b in per_source])

    for col, width in zip('ABCDEF', [42, 40, 10, 16, 20, 20]):
        summary.column_dimensions[col].width = width

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)

    print(f'\nsaved {out}')
    print(f'inputs={len(inputs)} rows={len(rows)} unique={len(shops)} '
          f'dupes={len(dupes)}')
    print('by sourceCount:', dict(sorted(dist.items())))
    if shapes:
        tc = Counter(s.get('taluka') or '(unassigned)' for s in shops)
        print('by taluka:', dict(sorted(tc.items(), key=lambda kv: -kv[1])))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
