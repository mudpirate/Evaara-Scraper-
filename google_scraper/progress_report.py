# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///
"""Print progress for a taluka run folder.

    python progress_report.py kolhapur_talukas_20261202
    python progress_report.py kolhapur_talukas_20261202 --watch

Reads the runner's `_logs/status.txt`, each taluka's `_logs/<taluka>.log`
(for the base cell count) and `<taluka>_mobile_all.progress.jsonl` (one line
per completed cell search). Also reports the shops row count of the final or
partial workbook.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import time
from pathlib import Path

from openpyxl import load_workbook

if sys.platform == 'win32':
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass

CELLS = re.compile(r'Cells: (\d+) x (\d+) = (\d+) of (\d+)')
CELL_PROGRESS = re.compile(r'cell (\d+): .*?\| (\d+) queued')


def row_count(path: Path) -> int:
    if not path.exists():
        return 0
    try:
        wb = load_workbook(path, read_only=True)
        rows = max(0, wb['shops'].max_row - 1) if 'shops' in wb.sheetnames else 0
        wb.close()
        return rows
    except Exception:
        return 0


def report(folder: Path) -> None:
    logs = folder / '_logs'
    status = logs / 'status.txt'
    print(f'run: {folder}')
    if status.exists():
        lines = status.read_text(encoding='utf-8', errors='replace').splitlines()
        for line in lines[-4:]:
            print(f'  {line}')

    print(f'\n{"taluka":18s} {"searches":>8s} {"terms":>5s} {"term%":>6s} '
          f'{"splits":>6s} {"rows":>6s}  state')
    print('-' * 76)

    finals = 0
    slugs = set()
    for p in folder.glob('*.progress.jsonl'):
        slug = p.name[:-len('.progress.jsonl')]
        if slug.endswith('_mobile_all'):
            slug = slug[:-len('_mobile_all')]
        slugs.add(slug)
    for p in folder.glob('*_mobile_all.xlsx'):
        slugs.add(p.name[:-len('_mobile_all.xlsx')])
    for p in folder.glob('*_mobile_all_partial.xlsx'):
        slugs.add(p.name[:-len('_mobile_all_partial.xlsx')])
    if logs.exists():
        for p in logs.glob('*.log'):
            if p.stem in ('status', 'merge') or p.stem.endswith('_runner'):
                continue
            text = p.read_text(encoding='utf-8', errors='replace')
            if 'Cells:' in text:
                slugs.add(p.stem)

    for slug in sorted(slugs):
        prog = folder / f'{slug}_mobile_all.progress.jsonl'
        if not prog.exists():
            prog = folder / f'{slug}.progress.jsonl'
        events = []
        if prog.exists():
            events = [json.loads(l) for l in
                      prog.read_text(encoding='utf-8').splitlines() if l.strip()]
        searches = len(events)
        splits = sum(1 for e in events if e.get('split'))

        terms: list[str] = []
        for e in events:
            term = str(e.get('term') or '')
            if not terms or terms[-1] != term:
                terms.append(term)

        log = logs / f'{slug}.log'
        term_pct = 0.0
        if log.exists():
            text = log.read_text(encoding='utf-8', errors='replace')
            cells = CELL_PROGRESS.findall(text)
            if cells:
                done, queued = int(cells[-1][0]), int(cells[-1][1])
                total = done + queued
                if total:
                    term_pct = done / total * 100

        final = folder / f'{slug}_mobile_all.xlsx'
        partial = folder / f'{slug}_mobile_all_partial.xlsx'
        rows = row_count(final) if final.exists() else row_count(partial)
        if final.exists():
            state = 'FINAL'
        else:
            stamp = prog if prog.exists() else partial
            idle = time.time() - stamp.stat().st_mtime if stamp.exists() else 1e9
            state = 'paused' if idle > 600 else 'running'
        finals += 1 if final.exists() else 0

        show_pct = 100.0 if final.exists() else term_pct
        print(f'{slug:18s} {searches:8d} {len(terms):5d} {show_pct:5.0f}% '
              f'{splits:6d} {rows:6d}  {state}')

    print(f'\nfinals written: {finals}')


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument('folder', type=Path)
    ap.add_argument('--watch', type=float, default=0,
                    help='refresh every N seconds')
    args = ap.parse_args()

    folder = args.folder
    if not folder.is_dir():
        raise SystemExit(f'not a folder: {folder}')

    if args.watch <= 0:
        report(folder)
        return 0
    try:
        while True:
            print('\033[2J\033[H', end='')
            report(folder)
            time.sleep(args.watch)
    except KeyboardInterrupt:
        return 0


if __name__ == '__main__':
    raise SystemExit(main())
