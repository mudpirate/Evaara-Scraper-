#!/usr/bin/env python3
"""Inspect one Karnataka strip run directory and its merged workbook.

Prints a JSON summary and exits 0 when the inspection itself succeeded.
Missing/corrupt strip files are reported in the JSON, not via exit code.
"""
import argparse
import json
import re
import sys
from pathlib import Path

import openpyxl


def count_rows(path: Path) -> int:
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.active
        return max(0, (ws.max_row or 0) - 1)
    finally:
        wb.close()


def expected_units(run_dir: Path) -> int:
    status = run_dir / '_logs' / 'status.txt'
    text = status.read_text(encoding='utf-8', errors='replace')
    matches = re.findall(r'RUN START[^\r\n]*\bunits=(\d+)', text)
    if not matches:
        raise RuntimeError(f'no "RUN START ... units=" line in {status}')
    return int(matches[-1])


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument('--district', required=True)
    ap.add_argument('--run-dir', required=True, type=Path)
    ap.add_argument('--merged', required=True, type=Path)
    ap.add_argument('--strips', default='',
                    help='comma-separated strip numbers to verify (default: all from status)')
    args = ap.parse_args()

    result = {
        'district': args.district,
        'run_dir': str(args.run_dir),
        'expected': 0,
        'present': 0,
        'missing': [],
        'corrupt': [],
        'rows_by_strip': {},
        'rows_total': 0,
        'merged_exists': args.merged.exists(),
        'merged_ok': False,
        'merged_rows': None,
        'error': None,
    }
    try:
        if args.strips.strip():
            expected_strips = [int(x.strip()) for x in args.strips.split(',') if x.strip()]
            result['expected'] = len(expected_strips)
        else:
            expected = expected_units(args.run_dir)
            result['expected'] = expected
            expected_strips = list(range(1, expected + 1))

        for i in expected_strips:
            path = args.run_dir / f'strip_{i:02d}_mobile_all.xlsx'
            if not path.exists():
                result['missing'].append(f'{i:02d}')
                continue
            try:
                rows = count_rows(path)
            except Exception as exc:  # noqa: BLE001 - report exact corruption
                result['corrupt'].append(f'{i:02d}: {exc}')
                continue
            result['present'] += 1
            result['rows_by_strip'][f'{i:02d}'] = rows
            result['rows_total'] += rows

        if args.merged.exists():
            try:
                result['merged_rows'] = count_rows(args.merged)
                result['merged_ok'] = True
            except Exception as exc:  # noqa: BLE001
                result['error'] = f'merged workbook unreadable: {exc}'
    except Exception as exc:  # noqa: BLE001
        result['error'] = str(exc)

    print(json.dumps(result, ensure_ascii=False))
    return 0


if __name__ == '__main__':
    sys.exit(main())
