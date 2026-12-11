# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///
"""Report and optionally promote strip checkpoints for one district run folder.

A strip run is finished when every expected `strip_NN_mobile_all.xlsx` exists.
When a strip gives up, the runner leaves a `strip_NN_mobile_all_partial.xlsx`
checkpoint with the rows scraped so far. This script:

  * lists the strips that still have no final workbook (`missing ...`),
  * with `--promote`, copies a non-empty checkpoint to the final name so the
    merge and recovery passes include its rows instead of losing them,
  * reports how many rows each checkpoint holds.

Usage:
    python finalize_district.py --dir yavatmal_strips_20261209 --strips 26
    python finalize_district.py --dir beed_strips_20261209 --strips 19 --promote
"""

from __future__ import annotations

import argparse
import shutil
import sys
from pathlib import Path

from openpyxl import load_workbook

if sys.platform == 'win32':
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass


def shop_rows(path: Path) -> int:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb['shops'] if 'shops' in wb.sheetnames else wb.worksheets[0]
        return max(0, (ws.max_row or 1) - 1)
    finally:
        wb.close()


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--dir', dest='run_dir', type=Path, required=True,
                    help='run folder containing strip_*_mobile_all.xlsx')
    ap.add_argument('--strips', type=int, default=0,
                    help='expected strip count (0 = infer from the files)')
    ap.add_argument('--promote', action='store_true',
                    help='copy each non-empty checkpoint to its final name')
    ap.add_argument('--upgrade', action='store_true',
                    help='copy a checkpoint over an existing final when it holds more rows')
    ap.add_argument('--all', action='store_true',
                    help='also print strips that are already present')
    args = ap.parse_args()

    run_dir: Path = args.run_dir.resolve()
    if not run_dir.is_dir():
        raise SystemExit(f'not a directory: {run_dir}')

    finals = {p.name.replace('_mobile_all.xlsx', ''): p
              for p in run_dir.glob('strip_*_mobile_all.xlsx')}
    partials = {p.name.replace('_mobile_all_partial.xlsx', ''): p
                for p in run_dir.glob('strip_*_mobile_all_partial.xlsx')}

    total = args.strips
    if total < 1:
        numbers = []
        for slug in list(finals) + list(partials):
            tail = slug.rsplit('_', 1)[-1]
            if tail.isdigit():
                numbers.append(int(tail))
        total = max(numbers) if numbers else 0
    if total < 1:
        raise SystemExit(f'no strip workbooks in {run_dir}')

    missing: list[str] = []
    present = 0
    for i in range(1, total + 1):
        slug = f'strip_{i:02d}'
        final = finals.get(slug)
        partial = partials.get(slug)
        if final is not None and final.exists():
            present += 1
            if args.all:
                print(f'present {slug} rows={shop_rows(final)}')
            continue
        rows = shop_rows(partial) if partial is not None else 0
        missing.append(slug)
        suffix = ' (partial)' if partial is not None else ''
        print(f'missing {slug} rows={rows}{suffix}')

    promoted = 0
    stuck: list[str] = []
    if args.promote and missing:
        for slug in missing:
            partial = partials.get(slug)
            if partial is None:
                stuck.append(slug)
                continue
            rows = shop_rows(partial)
            if rows < 1:
                stuck.append(slug)
                continue
            shutil.copyfile(partial, finals.get(slug, run_dir / f'{slug}_mobile_all.xlsx'))
            promoted += 1
            print(f'promoted {slug} rows={rows}')

    upgraded = 0
    if args.upgrade:
        for i in range(1, total + 1):
            slug = f'strip_{i:02d}'
            final = finals.get(slug)
            partial = partials.get(slug)
            if final is None or partial is None:
                continue
            if not final.exists() or not partial.exists():
                continue
            final_rows = shop_rows(final)
            partial_rows = shop_rows(partial)
            if isinstance(partial_rows, int) and isinstance(final_rows, int) \
                    and partial_rows > final_rows:
                shutil.copyfile(partial, final)
                upgraded += 1
                print(f'upgraded {slug} rows={partial_rows} (was {final_rows})')

    print(f'total={total} present={present} missing={len(missing)} '
          f'promoted={promoted} upgraded={upgraded} stuck={len(stuck)}')
    if stuck:
        print('stuck ' + ','.join(stuck))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
