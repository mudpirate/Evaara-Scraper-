# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///
"""Merge the 8 new Solapur taluka workbooks with the 3 new area runs.

Sources (and only these):
  solapur_run_20261201/incoming_8_talukas/*.xlsx   (8 new talukas, other machine)
  solapur_run_20261201/sources/barshi_mobile_all.xlsx
  solapur_run_20261201/sources/north_solapur_mobile_all.xlsx
  solapur_run_20261201/sources/south_solapur_mobile_all.xlsx

Dedupe is by Google place ID; output is clipped to the Solapur polygon.
The previous final workbook and old taluka files are never used.

Usage:
    python merge_solapur_run.py
    python merge_solapur_run.py --incoming PATH --out PATH
"""
from __future__ import annotations

import argparse
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
RUN = HERE / 'solapur_run_20261201'

TALUKA_LABELS = {
    'akkalkot': 'Akkalkot',
    'karmala': 'Karmala',
    'madha': 'Madha',
    'malshiras': 'Malshiras',
    'mangalwedha': 'Mangalwedha',
    'mohol': 'Mohol',
    'pandharpur': 'Pandharpur',
    'sangola': 'Sangola',
}

AREA_FILES = [
    ('Barshi', 'barshi_mobile_all.xlsx'),
    ('North Solapur', 'north_solapur_mobile_all.xlsx'),
    ('South Solapur', 'south_solapur_mobile_all.xlsx'),
]


def label_for(path: Path) -> str:
    stem = path.stem.lower()
    for key, label in TALUKA_LABELS.items():
        if key in stem:
            return label
    return path.stem


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument('--incoming', type=Path,
                    default=RUN / 'incoming_8_talukas')
    ap.add_argument('--out', type=Path,
                    default=RUN / 'solapur_mobile_all.xlsx')
    ap.add_argument('--polygon', type=Path,
                    default=HERE / 'maharashtra' / 'polygons' / 'solapur.geojson')
    args = ap.parse_args()

    incoming = sorted(
        p for p in args.incoming.glob('*.xlsx')
        if not p.name.startswith('~$')
    )
    if len(incoming) != 8:
        print(f'! expected 8 taluka workbooks in {args.incoming}, '
              f'found {len(incoming)}:')
        for p in incoming:
            print(f'    {p.name}')
        return 2

    missing = [name for _label, name in AREA_FILES
               if not (RUN / 'sources' / name).exists()]
    if missing:
        print(f'! missing area sources: {", ".join(missing)}')
        return 2

    inputs: list[Path] = []
    labels: list[str] = []
    for path in incoming:
        inputs.append(path)
        labels.append(label_for(path))
    for label, name in AREA_FILES:
        inputs.append(RUN / 'sources' / name)
        labels.append(label)

    print('merge inputs:')
    for label, path in zip(labels, inputs):
        print(f'  + {label:16s} {path.name}')

    cmd = [sys.executable, str(HERE / 'merge_keyword_runs.py')]
    cmd += [str(p) for p in inputs]
    cmd += ['--out', str(args.out), '--polygon', str(args.polygon)]
    for label in labels:
        cmd += ['--label', label]

    print()
    return subprocess.call(cmd)


if __name__ == '__main__':
    raise SystemExit(main())
