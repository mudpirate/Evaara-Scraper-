# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///
"""Compare a taluka-wise run with a district-strip run.

Both runs are read from their `*_mobile_all.xlsx` workbooks:

    python compare_runs.py \
        --taluka-dir nashik_talukas_20261203 \
        --strip-dir nashik_strips_20261204 \
        --out nashik_method_comparison.xlsx

The report answers the two questions that matter:

* did strip mode remove duplicate rows (same shop found by several workbooks)?
* did it remove searches / wall-clock time?

Duplicate identity is the Google place ID in the Maps URL, the same rule used
by merge_taluka_runs.py. Search counts come from the `cell N:` lines in the
per-unit logs; the initial cell count comes from each log's `Grid:` line.
"""

from __future__ import annotations

import argparse
import re
import sys
from collections import Counter
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from merge_taluka_runs import place_id, read_sheet

if sys.platform == 'win32':
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass

CELL_LINE = re.compile(r'^\s*cell (\d+):', re.MULTILINE)
GRID_LINE = re.compile(r'Grid:\s*(\d+)\s+initial cells')
STAMP = re.compile(r'^(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2})\s+(.*)$')


def scan_run(folder: Path) -> dict:
    files = sorted(folder.glob('*_mobile_all.xlsx'))
    rows = 0
    ids_by_file: dict[str, set[str]] = {}
    file_rows: list[tuple[str, int, int]] = []

    for path in files:
        sheet_rows = read_sheet(path)
        ids: set[str] = set()
        for row in sheet_rows:
            pid = place_id(row) or 'url:' + str(row.get('url') or '')
            ids.add(pid)
        ids_by_file[path.stem] = ids
        rows += len(sheet_rows)
        file_rows.append((path.stem, len(sheet_rows), len(ids)))

    id_count: Counter[str] = Counter()
    for ids in ids_by_file.values():
        for pid in ids:
            id_count[pid] += 1
    unique = len(id_count)
    duplicates = rows - unique
    source_dist = Counter(id_count.values())

    logs = sorted((folder / '_logs').glob('*.log')) if (folder / '_logs').exists() else []
    searches = 0
    initial_cells = 0
    for log in logs:
        if log.name in ('runner.log', 'queue_runner.log'):
            continue
        text = log.read_text(encoding='utf-8', errors='replace')
        searches += len(CELL_LINE.findall(text))
        grid_cells = [int(n) for n in GRID_LINE.findall(text)]
        if grid_cells:
            # A restarted run appends another banner. The last one is the
            # final attempt and describes the grid that was actually used.
            initial_cells += grid_cells[-1]

    started = finished = None
    status = folder / '_logs' / 'status.txt'
    if status.exists():
        for line in status.read_text(encoding='utf-8', errors='replace').splitlines():
            match = STAMP.match(line)
            if not match:
                continue
            stamp = datetime.strptime(match.group(1), '%Y-%m-%d %H:%M:%S')
            message = match.group(2)
            if 'RUN START' in message or message.startswith('START '):
                started = stamp if started is None else min(started, stamp)
            if 'RUN FINISHED' in message or message.startswith('DONE '):
                finished = stamp if finished is None else max(finished, stamp)

    hours = ((finished - started).total_seconds() / 3600
             if started and finished else None)
    return {
        'folder': folder.name,
        'workbooks': len(files),
        'rows': rows,
        'unique': unique,
        'duplicates': duplicates,
        'duplicate_rate': (duplicates / rows if rows else 0.0),
        'initial_cells': initial_cells,
        'base_searches': initial_cells * 5,
        'searches': searches,
        'split_searches': searches - initial_cells * 5,
        'hours': hours,
        'source_dist': dict(sorted(source_dist.items())),
        'file_rows': file_rows,
    }


def fmt_hours(hours: float | None) -> str:
    if hours is None:
        return 'n/a'
    whole = int(hours)
    return f'{whole}h {round((hours - whole) * 60):02d}m'


def pct(value: float) -> str:
    return f'{value * 100:.1f}%'


def write_report(taluka: dict, strips: dict, out: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = 'comparison'

    metrics = [
        ('run folder', taluka['folder'], strips['folder']),
        ('workbooks', taluka['workbooks'], strips['workbooks']),
        ('rows across workbooks', taluka['rows'], strips['rows']),
        ('unique shops', taluka['unique'], strips['unique']),
        ('duplicate rows', taluka['duplicates'], strips['duplicates']),
        ('duplicate rate', pct(taluka['duplicate_rate']),
         pct(strips['duplicate_rate'])),
        ('initial grid cells', taluka['initial_cells'],
         strips['initial_cells']),
        ('base searches (cells x 5 queries)', taluka['base_searches'],
         strips['base_searches']),
        ('total cell searches', taluka['searches'], strips['searches']),
        ('split searches', taluka['split_searches'],
         strips['split_searches']),
        ('wall clock', fmt_hours(taluka['hours']),
         fmt_hours(strips['hours'])),
    ]
    ws.append(['metric', 'taluka method', 'strip method'])
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color='DDDDDD')
    for row in metrics:
        ws.append(list(row))

    ws.append([])
    ws.append(['shops found in N workbooks', 'taluka method', 'strip method'])
    for cell in ws[ws.max_row]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color='DDDDDD')
    for n in range(1, max(taluka['workbooks'], strips['workbooks']) + 1):
        ws.append([n, taluka['source_dist'].get(n, 0),
                   strips['source_dist'].get(n, 0)])

    for col, width in zip('ABC', [38, 22, 22]):
        ws.column_dimensions[col].width = width

    detail = wb.create_sheet('per_workbook')
    detail.append(['method', 'workbook', 'rows', 'unique places'])
    for cell in detail[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color='DDDDDD')
    for label, run in (('taluka', taluka), ('strip', strips)):
        for name, rows, unique in run['file_rows']:
            detail.append([label, name, rows, unique])
    for col, width in zip('ABCD', [12, 34, 10, 16]):
        detail.column_dimensions[col].width = width

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)


def print_table(taluka: dict, strips: dict) -> None:
    print(f"{'metric':38s} {'taluka':>16s} {'strips':>16s}")
    print('-' * 72)
    rows = [
        ('workbooks', taluka['workbooks'], strips['workbooks']),
        ('rows across workbooks', taluka['rows'], strips['rows']),
        ('unique shops', taluka['unique'], strips['unique']),
        ('duplicate rows', taluka['duplicates'], strips['duplicates']),
        ('duplicate rate', pct(taluka['duplicate_rate']),
         pct(strips['duplicate_rate'])),
        ('initial grid cells', taluka['initial_cells'],
         strips['initial_cells']),
        ('base searches', taluka['base_searches'], strips['base_searches']),
        ('total cell searches', taluka['searches'], strips['searches']),
        ('split searches', taluka['split_searches'],
         strips['split_searches']),
        ('wall clock', fmt_hours(taluka['hours']),
         fmt_hours(strips['hours'])),
    ]
    for label, a, b in rows:
        print(f'{label:38s} {str(a):>16s} {str(b):>16s}')
    print()
    print('shops found in N workbooks:')
    for n in range(1, max(taluka['workbooks'], strips['workbooks']) + 1):
        print(f'  {n}: taluka={taluka["source_dist"].get(n, 0):4d}  '
              f'strips={strips["source_dist"].get(n, 0):4d}')


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--taluka-dir', type=Path,
                    default=Path('nashik_talukas_20261203'))
    ap.add_argument('--strip-dir', type=Path,
                    default=Path('nashik_strips_20261204'))
    ap.add_argument('--out', type=Path, default=None,
                    help='optional Excel report path')
    args = ap.parse_args()

    if not args.taluka_dir.exists():
        raise SystemExit(f'missing taluka run folder: {args.taluka_dir}')
    if not args.strip_dir.exists():
        raise SystemExit(f'missing strip run folder: {args.strip_dir}')

    taluka = scan_run(args.taluka_dir)
    strips = scan_run(args.strip_dir)
    print_table(taluka, strips)
    if args.out:
        write_report(taluka, strips, args.out)
        print(f'\nsaved {args.out}')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
