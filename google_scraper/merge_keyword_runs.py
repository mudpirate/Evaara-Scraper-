# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///
"""Merge parallel keyword-run workbooks into one district workbook.

Rows are deduplicated on the Google place ID in the Maps URL, with the
richest copy kept and blank fields filled from duplicates. Unlike the
statewide merger, this keeps `outside_district` rows in a separate sheet and
can verify coordinates against the district polygon.

Usage:
    python merge_keyword_runs.py kw1.xlsx kw2.xlsx accessories.xlsx \
        --out district_mobile_all.xlsx \
        --label "kw1: cell phone store" \
        --label "kw2: mobile phone repair shop" \
        --label "accessories: smartphone accessories" \
        --polygon maharashtra/polygons/district.geojson
"""
from __future__ import annotations

import argparse
import json
import re
import shutil
from collections import Counter, OrderedDict
from copy import copy
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from merge_maharashtra_districts import (
    CHAIN_FILL,
    EXTRA_COLS,
    HEADER_FILL,
    NO_PHONE_FILL,
    STD_COLS,
    merge,
    norm,
    place_id,
    read_sheet,
    richness,
    write_sheet,
)
from scrape import is_chain_match, save_workbook

ALLOWED_CODES = {'', 'MA', 'MH', 'MAHARASHTRA'}


def default_label(path: Path) -> str:
    name = path.stem.lower()
    if 'kw1' in name:
        return 'kw1: cell phone store'
    if 'kw2' in name:
        return 'kw2: mobile phone repair shop'
    if 'accessories' in name:
        return 'accessories: smartphone accessories'
    return path.stem


def load_ring(path: Path | None) -> list[tuple[float, float]] | None:
    if path is None:
        return None
    data = json.loads(path.read_text(encoding='utf-8'))
    geom = data.get('geometry', data)
    if geom.get('type') == 'Polygon':
        return [(float(x), float(y)) for x, y in geom['coordinates'][0]]
    if geom.get('type') == 'MultiPolygon':
        outer = max(geom['coordinates'], key=lambda p: len(p[0]))[0]
        return [(float(x), float(y)) for x, y in outer]
    return None


def point_in_ring(lon: float, lat: float,
                  ring: list[tuple[float, float]]) -> bool:
    inside = False
    prev = ring[-1]
    for cur in ring:
        x1, y1 = prev
        x2, y2 = cur
        if ((y1 > lat) != (y2 > lat)) and \
                (lon < (x2 - x1) * (lat - y1) / (y2 - y1) + x1):
            inside = not inside
        prev = cur
    return inside


def text_key(row: dict) -> str:
    return 'text:' + '|'.join(
        norm(row.get(k)) for k in ('title', 'street', 'city')
    )


def dedupe_simple(rows: list[dict]) -> list[dict]:
    """Dedupe already-rejected/outside rows without filling from duplicates."""
    groups: OrderedDict[str, list[dict]] = OrderedDict()
    for row in rows:
        key = row.get('_pid') or text_key(row)
        groups.setdefault(key, []).append(row)

    out: list[dict] = []
    for group in groups.values():
        group.sort(key=richness, reverse=True)
        base = dict(group[0])
        sources: list[str] = []
        for row in group:
            if row.get('_source') and row['_source'] not in sources:
                sources.append(row['_source'])
        base['foundIn'] = '; '.join(sources)
        base['sourceCount'] = len(sources)
        base['chainStore'] = 'Yes' if is_chain_match(
            base.get('title', '')) else ''
        out.append(base)
    return out


def write_duplicates(ws, dupes: list[dict]) -> None:
    header = STD_COLS + ['sourceFile', 'duplicateOf', 'keptIn']
    ws.append(header)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
        cell.alignment = Alignment(horizontal='center')

    phone_idx = header.index('phone')
    for row in dupes:
        values = [
            row.get('_file', '') if c == 'sourceFile' else row.get(c, '')
            for c in header
        ]
        ws.append(values)
        chain = str(row.get('chainStore') or '').lower() == 'yes'
        if chain:
            for idx in range(len(values)):
                if idx != phone_idx:
                    ws.cell(row=ws.max_row, column=idx + 1).fill = PatternFill(
                        'solid', start_color=CHAIN_FILL)
        if not str(values[phone_idx] or '').strip():
            ws.cell(row=ws.max_row, column=phone_idx + 1).fill = PatternFill(
                'solid', start_color=NO_PHONE_FILL)

    widths = {
        'title': 38, 'street': 34, 'city': 18, 'phone': 18, 'url': 40,
        'categoryName': 26, 'sourceFile': 40, 'duplicateOf': 38,
        'keptIn': 44, 'latitude': 12, 'longitude': 12, 'website': 32,
    }
    for idx, name in enumerate(header, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = widths.get(name, 16)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument('inputs', nargs='+', type=Path)
    ap.add_argument('--out', required=True, type=Path)
    ap.add_argument('--label', action='append', default=[])
    ap.add_argument('--polygon', type=Path, default=None)
    args = ap.parse_args()

    labels = list(args.label)
    sources: list[tuple[str, Path]] = []
    for idx, path in enumerate(args.inputs):
        if not path.exists():
            raise SystemExit(f'missing input: {path}')
        label = labels[idx] if idx < len(labels) else default_label(path)
        sources.append((label, path))

    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    if out.exists():
        stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        backup = out.with_name(f'{out.stem}.backup_{stamp}.xlsx')
        shutil.copy2(out, backup)
        print(f'backed up existing -> {backup.name}')

    ring = load_ring(args.polygon)

    all_shops: list[dict] = []
    all_filtered: list[dict] = []
    all_outside: list[dict] = []
    per_source: OrderedDict[str, dict] = OrderedDict()

    for label, path in sources:
        shops = read_sheet(path, 'shops')
        bad = read_sheet(path, 'filtered_out')
        outside = read_sheet(path, 'outside_district')
        for rows in (shops, bad, outside):
            for row in rows:
                row['_source'] = label
                row['_file'] = path.name
                row['_pid'] = place_id(row)
        all_shops.extend(shops)
        all_filtered.extend(bad)
        all_outside.extend(outside)
        per_source[label] = {
            'file': path.name,
            'rows': len(shops),
            'filtered': len(bad),
            'outside': len(outside),
        }
        print(f'+ {label:40s} shops={len(shops):4d} '
              f'filtered={len(bad):3d} outside={len(outside):3d}')

    if not all_shops:
        raise SystemExit('no shop rows found in inputs')

    merged, dupes = merge(all_shops)

    moved: list[dict] = []
    kept: list[dict] = []
    moved_state = 0
    moved_polygon = 0
    for row in merged:
        code = str(row.get('countryCode') or '').strip().upper()
        lat, lon = row.get('latitude'), row.get('longitude')
        has_coords = isinstance(lat, (int, float)) and isinstance(lon, (int, float))
        if code not in ALLOWED_CODES:
            moved_state += 1
            moved.append(row)
            continue
        if ring and has_coords and not point_in_ring(float(lon), float(lat), ring):
            moved_polygon += 1
            moved.append(row)
            continue
        kept.append(row)

    shops = kept
    moved_keys = {r.get('_pid') or text_key(r) for r in moved}
    dupes = [d for d in dupes
             if (d.get('_pid') or text_key(d)) not in moved_keys]
    all_outside.extend(moved)

    kept_ids = {r['_pid'] for r in shops if r.get('_pid')}
    filtered = [
        r for r in dedupe_simple(all_filtered)
        if (r.get('_pid') or text_key(r)) not in kept_ids
    ]
    outside = dedupe_simple(all_outside)

    pid_count: Counter[str] = Counter()
    per_ids: dict[str, set[str]] = {}
    for row in all_shops:
        pid = row.get('_pid')
        if pid:
            pid_count[pid] += 1
            per_ids.setdefault(row['_source'], set()).add(pid)

    wb = Workbook()
    ws = wb.active
    ws.title = 'shops'
    write_sheet(ws, STD_COLS, shops, EXTRA_COLS)
    write_duplicates(wb.create_sheet('duplicates'), dupes)
    write_sheet(wb.create_sheet('filtered_out'), STD_COLS, filtered,
                EXTRA_COLS)
    write_sheet(wb.create_sheet('outside_district'), STD_COLS, outside,
                EXTRA_COLS)

    summary = wb.create_sheet('summary')
    summary.append([
        'source', 'file', 'shops rows', 'filtered rows', 'outside rows',
        'distinct places', 'also in other sources', 'only in this source',
    ])
    for cell in summary[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
        cell.alignment = Alignment(horizontal='center')

    for label, info in per_source.items():
        ids = per_ids.get(label, set())
        summary.append([
            label, info['file'], info['rows'], info['filtered'],
            info['outside'], len(ids),
            sum(1 for p in ids if pid_count.get(p, 0) > 1),
            sum(1 for p in ids if pid_count.get(p, 0) == 1),
        ])

    summary.append([
        'TOTAL', '', len(all_shops), len(all_filtered),
        sum(i['outside'] for i in per_source.values()) + len(moved),
        len(pid_count), len(dupes),
        sum(1 for n in pid_count.values() if n == 1),
    ])
    summary.append([])
    summary.append(['metric', 'value'])
    metrics = [
        ('sources merged', len(sources)),
        ('input shop rows', len(all_shops)),
        ('duplicate rows removed', len(dupes)),
        ('duplicate rate',
         f'{len(dupes) / max(len(all_shops), 1) * 100:.1f}%'),
        ('unique shops in merged file', len(shops)),
        ('rows moved outside (state code)', moved_state),
        ('rows moved outside (polygon)', moved_polygon),
        ('filtered_out rows (deduped)', len(filtered)),
        ('outside_district rows (deduped)', len(outside)),
        ('chain-store rows marked green',
         sum(1 for r in shops if r.get('chainStore') == 'Yes')),
        ('rows with no phone (yellow)',
         sum(1 for r in shops if not str(r.get('phone') or '').strip())),
        ('shops with coordinates',
         sum(1 for r in shops if str(r.get('latitude') or '').strip())),
    ]
    for key, value in metrics:
        summary.append([key, value])

    for col, width in {'A': 42, 'B': 40, 'C': 14, 'D': 14,
                       'E': 14, 'F': 18, 'G': 24, 'H': 22}.items():
        summary.column_dimensions[col].width = width
    summary.freeze_panes = 'A2'

    saved = save_workbook(wb, out)
    print(f'\ninput rows = {len(all_shops)}')
    print(f'unique shops = {len(shops)}')
    print(f'duplicates removed = {len(dupes)}')
    print(f'filtered_out = {len(filtered)}')
    print(f'outside_district = {len(outside)}')
    print(f'moved outside = {len(moved)} '
          f'(state={moved_state}, polygon={moved_polygon})')
    print(f'saved -> {saved}')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
