# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///
"""Build the Maharashtra taluka coverage summary from taluka_coverage_result.json.

Outputs:
  TALUKA_COVERAGE_SUMMARY.md
  taluka_coverage.csv
  Maharashtra_Taluka_Coverage_Audit.xlsx

Status meanings:
  OK              at least one shop was assigned to the taluka
  ZERO            boundary available, but no shop assigned
  NO_POLYGON      boundary unavailable, so coverage cannot be verified
  OK (COLUMN)     no boundary, but the Excel taluka column supplied shops
  N/A             district has no talukas in the canonical list (Mumbai City)
"""

from __future__ import annotations

import csv
import json
import re
from collections import Counter
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent
EXCEL_DIR = ROOT / 'Maharashtra_36_Districts'
RESULT_JSON = EXCEL_DIR / 'taluka_coverage_result.json'
OUT_MD = ROOT / 'TALUKA_COVERAGE_SUMMARY.md'
OUT_CSV = ROOT / 'taluka_coverage.csv'
OUT_XLSX = ROOT / 'Maharashtra_Taluka_Coverage_Audit.xlsx'

TALUKA_COLUMNS = [
    'district', 'taluka', 'shops', 'status', 'boundary',
    'district_shops_rows', 'district_covered', 'district_expected',
    'polygon_source',
]
DISTRICT_COLUMNS = [
    'district', 'slug', 'expected_talukas', 'covered', 'zero_verified',
    'zero_unverified', 'missing_polygons', 'shops_rows', 'with_coords',
    'polygon_assigned', 'col_only_assigned', 'unassigned_with_coords',
    'no_coords', 'taluka_col_filled', 'polygon_source',
]


def load_results() -> dict:
    if not RESULT_JSON.exists():
        raise SystemExit(f'Missing {RESULT_JSON}; run _taluka_coverage_check.py first.')
    return json.loads(RESULT_JSON.read_text(encoding='utf-8'))


def missing_polygons(res: dict) -> list[str]:
    missing: list[str] = []
    for line in res.get('fetch_log') or []:
        if line.startswith('FETCH_FAILED:'):
            name = line.split(':', 1)[1].strip()
            if name and name not in missing:
                missing.append(name)
        elif line.startswith('NO_POLYGON'):
            tail = line.split(':', 1)[1] if ':' in line else ''
            for name in tail.split(','):
                name = name.strip()
                if name and name not in missing:
                    missing.append(name)
    return missing


def status_for(taluka: str, count: int, missing: set[str], expected: int) -> str:
    if expected == 0:
        return 'N/A'
    if count > 0:
        return 'OK' if taluka not in missing else 'OK (COLUMN)'
    if taluka in missing:
        return 'NO_POLYGON'
    return 'ZERO'


def build_rows(results: dict):
    district_rows = []
    taluka_rows = []
    ordered = sorted(
        results.items(),
        key=lambda kv: (kv[1].get('district') or kv[0]).casefold())
    for slug, res in ordered:
        district = res.get('district') or slug
        expected = int(res.get('expected_talukas') or 0)
        counts = res.get('counts') or {}
        talukas = list(counts.keys())
        missing = missing_polygons(res)
        missing_set = set(missing)
        covered = sum(1 for t in talukas if counts.get(t, 0) > 0)
        zero_verified = [t for t in talukas
                         if counts.get(t, 0) == 0 and t not in missing_set]
        zero_unverified = [t for t in talukas
                           if counts.get(t, 0) == 0 and t in missing_set]
        district_rows.append({
            'district': district,
            'slug': slug,
            'expected_talukas': expected,
            'covered': covered,
            'zero_verified': '; '.join(zero_verified),
            'zero_unverified': '; '.join(zero_unverified),
            'missing_polygons': '; '.join(missing),
            'shops_rows': int(res.get('shops_rows') or 0),
            'with_coords': int(res.get('with_coords') or 0),
            'polygon_assigned': int(res.get('polygon_assigned') or 0),
            'col_only_assigned': int(res.get('col_only_assigned') or 0),
            'unassigned_with_coords': int(res.get('unassigned_with_coords') or 0),
            'no_coords': int(res.get('no_coords') or 0),
            'taluka_col_filled': int(res.get('taluka_col_filled') or 0),
            'polygon_source': res.get('polygon_source') or '',
        })
        for taluka in talukas:
            count = int(counts.get(taluka) or 0)
            taluka_rows.append({
                'district': district,
                'taluka': taluka,
                'shops': count,
                'status': status_for(taluka, count, missing_set, expected),
                'boundary': 'no' if taluka in missing_set else 'yes',
                'district_shops_rows': int(res.get('shops_rows') or 0),
                'district_covered': covered,
                'district_expected': expected,
                'polygon_source': res.get('polygon_source') or '',
            })
    return district_rows, taluka_rows


def totals(district_rows, taluka_rows):
    total_talukas = sum(r['expected_talukas'] for r in district_rows)
    total_covered = sum(r['covered'] for r in district_rows)
    total_zero_verified = sum(
        1 for r in taluka_rows if r['status'] == 'ZERO')
    total_no_polygon = sum(
        1 for r in taluka_rows if r['status'] == 'NO_POLYGON')
    total_col_only = sum(
        1 for r in taluka_rows if r['status'] == 'OK (COLUMN)')
    return {
        'districts': len(district_rows),
        'talukas': total_talukas,
        'covered': total_covered,
        'zero_verified': total_zero_verified,
        'no_polygon': total_no_polygon,
        'col_only': total_col_only,
        'shops_rows': sum(r['shops_rows'] for r in district_rows),
        'with_coords': sum(r['with_coords'] for r in district_rows),
        'polygon_assigned': sum(r['polygon_assigned'] for r in district_rows),
        'col_only_assigned': sum(r['col_only_assigned'] for r in district_rows),
        'unassigned_with_coords': sum(r['unassigned_with_coords'] for r in district_rows),
        'no_coords': sum(r['no_coords'] for r in district_rows),
        'districts_full': sum(
            1 for r in district_rows
            if r['expected_talukas'] == 0 or r['covered'] == r['expected_talukas']),
        'districts_with_zero': sum(
            1 for r in district_rows if r['zero_verified']),
        'districts_with_missing': sum(
            1 for r in district_rows if r['missing_polygons']),
    }


def md_table(headers, rows):
    out = ['| ' + ' | '.join(headers) + ' |',
           '|' + '|'.join(['---'] * len(headers)) + '|']
    for row in rows:
        out.append('| ' + ' | '.join(str(v).replace('|', '\\|') for v in row) + ' |')
    return '\n'.join(out)


def write_markdown(results, district_rows, taluka_rows, tot):
    lines = []
    lines.append('# Maharashtra taluka coverage audit')
    lines.append('')
    lines.append(f'Generated: {datetime.now():%Y-%m-%d %H:%M}')
    lines.append('')
    lines.append('## What this checks')
    lines.append('')
    lines.append(
        'Every shop in the `shops` sheet of each of the 36 district workbooks '
        'is assigned to a taluka by point-in-polygon using OSM taluka '
        'boundaries. The workbook `taluka` column is used as a cross-check '
        'and as a fallback when a boundary is unavailable.')
    lines.append('')
    lines.append('A taluka is **OK** when at least one shop falls inside it. '
                 '**ZERO** means the boundary exists but no shop was assigned. '
                 '**NO_POLYGON** means the boundary could not be fetched, so '
                 'coverage cannot be confirmed either way.')
    lines.append('')
    lines.append('## Statewide totals')
    lines.append('')
    lines.append(f'- Districts audited: **{tot["districts"]}**')
    lines.append(f'- Talukas in the canonical list: **{tot["talukas"]}**')
    lines.append(f'- Talukas with at least one shop: **{tot["covered"]}**')
    lines.append(f'- Talukas verified with zero shops: **{tot["zero_verified"]}**')
    lines.append(f'- Talukas with no boundary (unverified): **{tot["no_polygon"]}**')
    lines.append(f'- Talukas covered only by the Excel taluka column: **{tot["col_only"]}**')
    lines.append(f'- Districts with every taluka covered: **{tot["districts_full"]}/{tot["districts"]}**')
    lines.append(f'- Districts with at least one verified zero-shop taluka: **{tot["districts_with_zero"]}**')
    lines.append(f'- Districts with at least one missing boundary: **{tot["districts_with_missing"]}**')
    lines.append('')
    lines.append('Shop assignment:')
    lines.append('')
    lines.append(f'- Shops rows checked: **{tot["shops_rows"]:,}**')
    lines.append(f'- Assigned by polygon: **{tot["polygon_assigned"]:,}**')
    lines.append(f'- Assigned from taluka column only: **{tot["col_only_assigned"]:,}**')
    lines.append(f'- With coordinates but unassigned: **{tot["unassigned_with_coords"]:,}**')
    lines.append(f'- Without coordinates: **{tot["no_coords"]:,}**')
    lines.append('')

    gaps = [r for r in district_rows
            if r['zero_verified'] or r['zero_unverified'] or r['missing_polygons']]
    lines.append('## Districts with gaps')
    lines.append('')
    if gaps:
        lines.append(md_table(
            ['District', 'Expected', 'Covered', 'Zero (verified)',
             'Zero (no boundary)', 'Missing boundaries', 'Shops rows'],
            [[r['district'], r['expected_talukas'], r['covered'],
              r['zero_verified'] or '-', r['zero_unverified'] or '-',
              r['missing_polygons'] or '-', f"{r['shops_rows']:,}"]
             for r in gaps]))
    else:
        lines.append('No gaps: every taluka with a boundary has at least one shop.')
    lines.append('')

    zero_rows = [r for r in taluka_rows if r['status'] == 'ZERO']
    lines.append('## Talukas verified with zero shops')
    lines.append('')
    if zero_rows:
        lines.append(md_table(
            ['District', 'Taluka', 'Shops', 'Boundary'],
            [[r['district'], r['taluka'], r['shops'], r['boundary']]
             for r in zero_rows]))
    else:
        lines.append('None.')
    lines.append('')

    no_poly_rows = [r for r in taluka_rows if r['status'] == 'NO_POLYGON']
    lines.append('## Talukas that could not be verified (no boundary)')
    lines.append('')
    if no_poly_rows:
        lines.append(md_table(
            ['District', 'Taluka', 'Shops', 'Status'],
            [[r['district'], r['taluka'], r['shops'], r['status']]
             for r in no_poly_rows]))
    else:
        lines.append('None.')
    lines.append('')

    lines.append('## All districts')
    lines.append('')
    lines.append(md_table(
        ['District', 'Expected', 'Covered', 'Zero', 'No boundary',
         'Shops rows', 'Polygon assigned', 'Column only', 'Unassigned'],
        [[r['district'], r['expected_talukas'], r['covered'],
          r['zero_verified'] or '-', r['missing_polygons'] or '-',
          f"{r['shops_rows']:,}", f"{r['polygon_assigned']:,}",
          f"{r['col_only_assigned']:,}", f"{r['unassigned_with_coords']:,}"]
         for r in district_rows]))
    lines.append('')

    lines.append('## Full per-taluka table')
    lines.append('')
    lines.append(md_table(
        ['District', 'Taluka', 'Shops', 'Status', 'Boundary'],
        [[r['district'], r['taluka'], r['shops'], r['status'], r['boundary']]
         for r in taluka_rows]))
    lines.append('')
    lines.append('## Notes')
    lines.append('')
    lines.append('- Mumbai City has no talukas in the canonical LGD list; its '
                 'workbook is included in the district totals but contributes '
                 'no taluka rows.')
    lines.append('- A shop can be assigned to a neighbouring taluka if the '
                 'point falls outside all fetched boundaries; these appear in '
                 'the `Unassigned` column instead of being forced into a taluka.')
    lines.append('- `NO_POLYGON` is a data gap, not proof that a taluka has no '
                 'shops. Re-run `_taluka_coverage_check.py --only <district>` '
                 'after fixing the boundary to resolve it.')
    lines.append('')
    OUT_MD.write_text('\n'.join(lines), encoding='utf-8')


def write_csv(taluka_rows):
    with OUT_CSV.open('w', newline='', encoding='utf-8') as fh:
        writer = csv.DictWriter(fh, fieldnames=TALUKA_COLUMNS)
        writer.writeheader()
        writer.writerows(taluka_rows)


def write_excel(district_rows, taluka_rows, tot):
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Summary'
    summary = [
        ('Generated', f'{datetime.now():%Y-%m-%d %H:%M}'),
        ('Districts audited', tot['districts']),
        ('Talukas in canonical list', tot['talukas']),
        ('Talukas with >=1 shop', tot['covered']),
        ('Talukas verified zero shops', tot['zero_verified']),
        ('Talukas with no boundary', tot['no_polygon']),
        ('Talukas covered by column only', tot['col_only']),
        ('Districts fully covered', tot['districts_full']),
        ('Districts with zero-shop talukas', tot['districts_with_zero']),
        ('Districts with missing boundaries', tot['districts_with_missing']),
        ('Shops rows checked', tot['shops_rows']),
        ('Assigned by polygon', tot['polygon_assigned']),
        ('Assigned from taluka column only', tot['col_only_assigned']),
        ('With coordinates but unassigned', tot['unassigned_with_coords']),
        ('Without coordinates', tot['no_coords']),
    ]
    ws.append(['Metric', 'Value'])
    for k, v in summary:
        ws.append([k, v])

    def add_sheet(name, columns, rows):
        sheet = wb.create_sheet(name)
        sheet.append(columns)
        for row in rows:
            sheet.append([row.get(c, '') for c in columns])
        for cell in sheet[1]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill('solid', fgColor='D9E1F2')
            cell.alignment = Alignment(horizontal='center')
        sheet.freeze_panes = 'A2'
        sheet.auto_filter.ref = sheet.dimensions
        for i, col in enumerate(columns, 1):
            width = max(len(str(col)), 10)
            for row in rows[:200]:
                width = max(width, len(str(row.get(col, ''))) + 2)
            sheet.column_dimensions[get_column_letter(i)].width = min(width, 55)
        return sheet

    add_sheet('Districts', DISTRICT_COLUMNS, district_rows)
    add_sheet('Talukas', TALUKA_COLUMNS, taluka_rows)
    gaps = [r for r in taluka_rows
            if r['status'] in ('ZERO', 'NO_POLYGON', 'OK (COLUMN)')]
    add_sheet('Gaps', TALUKA_COLUMNS, gaps)
    notes = wb.create_sheet('Notes')
    for line in [
        'Status OK: at least one shop assigned to the taluka.',
        'Status ZERO: boundary exists, but no shop assigned.',
        'Status NO_POLYGON: boundary unavailable, so coverage is unverified.',
        'Status OK (COLUMN): no boundary, but the Excel taluka column supplied shops.',
        'Status N/A: district has no talukas in the canonical list.',
        '',
        'Assignment is point-in-polygon on shop latitude/longitude using OSM',
        'taluka boundaries. The Excel taluka column is a cross-check/fallback.',
    ]:
        notes.append([line])
    notes.column_dimensions['A'].width = 90

    wb.save(OUT_XLSX)


def build_report():
    results = load_results()
    district_rows, taluka_rows = build_rows(results)
    tot = totals(district_rows, taluka_rows)
    write_markdown(results, district_rows, taluka_rows, tot)
    write_csv(taluka_rows)
    write_excel(district_rows, taluka_rows, tot)
    print(f'Wrote {OUT_MD}')
    print(f'Wrote {OUT_CSV}')
    print(f'Wrote {OUT_XLSX}')
    print(f"Districts={tot['districts']} talukas={tot['talukas']} "
          f"covered={tot['covered']} zero={tot['zero_verified']} "
          f"no_polygon={tot['no_polygon']}")
    return 0


if __name__ == '__main__':
    raise SystemExit(build_report())
