# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Run the 5-query Solapur taluka scrape with 4 parallel workers.

Each taluka gets one workbook containing all 5 queries (deduped inside the
run). Workers use separate Chrome profiles. Resumable: finished finals are
skipped, crashed runs continue from their _partial.xlsx checkpoint.

Usage:
    python run_solapur_talukas_5q.py --dry-run
    python run_solapur_talukas_5q.py --limit 6 --workers 4
    python run_solapur_talukas_5q.py --all --workers 4
"""
from __future__ import annotations

import argparse
import itertools
import os
import subprocess
import sys
import threading
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path

if sys.platform == 'win32':
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding='utf-8', errors='replace')
        except Exception:
            pass

ROOT = Path(__file__).resolve().parent
OUT_DIR = ROOT / 'solapur_talukas_20261202'
LOG_DIR = OUT_DIR / '_logs'
POLYGON = ROOT / 'maharashtra' / 'polygons' / 'solapur.geojson'
SCRAPE = ROOT / 'scrape.py'

QUERIES = [
    'cell phone store',
    'smartphone accessories',
    'mobile phone repair shop',
    'मोबाईल दुकान',
    'मोबाईल रिपेयरिंग',
]

# Old runner order (8 rural talukas + Barshi + North/South Solapur).
TALUKAS = [
    {'name': 'Pandharpur', 'slug': 'pandharpur',
     'bbox': '17.5200631,75.0953292,17.9341523,75.5724620'},
    {'name': 'Malshiras', 'slug': 'malshiras',
     'bbox': '17.5880669,74.6082682,18.0308931,75.2136468'},
    {'name': 'Sangola', 'slug': 'sangola',
     'bbox': '17.1463676,74.8485017,17.6757141,75.3375434'},
    {'name': 'Akkalkot', 'slug': 'akkalkot',
     'bbox': '17.3027059,75.8905485,17.7276394,76.4277000'},
    {'name': 'Madha', 'slug': 'madha',
     'bbox': '17.8793089,75.0204634,18.2632616,75.7041263'},
    {'name': 'Mohol', 'slug': 'mohol',
     'bbox': '17.5299461,75.3573703,18.0112227,75.8230376'},
    {'name': 'Karmala', 'slug': 'karmala',
     'bbox': '18.0878108,74.7958660,18.5537936,75.4035178'},
    {'name': 'Mangalwedha', 'slug': 'mangalwedha',
     'bbox': '17.1865101,75.2798652,17.6169466,75.6571769'},
    {'name': 'Barshi', 'slug': 'barshi',
     'bbox': '17.9281910,75.5419708,18.4399309,76.0186716'},
    {'name': 'North Solapur', 'slug': 'north_solapur',
     'bbox': '17.5604920,75.7321071,17.9921215,75.9655761'},
    {'name': 'South Solapur', 'slug': 'south_solapur',
     'bbox': '17.3682532,75.6253767,17.8435888,76.1746312'},
]

_print_lock = threading.Lock()
_stop = threading.Event()
_local = threading.local()
_worker_ids = itertools.count()


def log(message: str) -> None:
    line = f'{datetime.now():%Y-%m-%d %H:%M:%S}  {message}'
    with _print_lock:
        print(line, flush=True)
        with open(LOG_DIR / 'status.txt', 'a', encoding='utf-8') as fh:
            fh.write(line + '\n')


def init_worker() -> None:
    _local.id = next(_worker_ids)


def command_for(taluka: dict, out: Path, seed: Path | None) -> list[str]:
    cmd = [
        sys.executable, str(SCRAPE), ', '.join(QUERIES),
        '--bbox', taluka['bbox'],
        '--step', '0.05', '--min-step', '0.00125', '--max-zoom', '15',
        '--zero-yield-window', '50', '--zero-yield-max', '1',
        '--polygon', str(POLYGON),
        '--yes', '--out', str(out),
    ]
    if seed is not None:
        cmd += ['--seed', str(seed)]
    return cmd


def run_taluka(taluka: dict) -> None:
    if _stop.is_set():
        log(f"SKIP {taluka['name']} (queue stopped)")
        return

    out = OUT_DIR / f"{taluka['slug']}_mobile_all.xlsx"
    partial = OUT_DIR / f"{taluka['slug']}_mobile_all_partial.xlsx"
    log_path = LOG_DIR / f"{taluka['slug']}.log"

    if out.exists() and out.stat().st_size > 5000:
        log(f"SKIP {taluka['name']} (final exists)")
        return

    worker = _local.id
    profile = Path.home() / '.cache' / 'maps-scraper' / f'profile_solapur_t5_w{worker}'
    env = os.environ.copy()
    env.update({
        'PROFILE_DIR': str(profile),
        'HEADLESS': '1',
        'KEEP_ALL': '0',
        'PYTHONUTF8': '1',
        'PYTHONIOENCODING': 'utf-8',
        'PYTHONUNBUFFERED': '1',
    })

    for attempt in (1, 2):
        if _stop.is_set():
            log(f"STOP {taluka['name']} before attempt {attempt}")
            return
        seed = partial if partial.exists() and partial.stat().st_size > 5000 else None
        cmd = command_for(taluka, out, seed)
        log(f"START {taluka['name']} attempt {attempt} worker {worker} "
            f"seed={'partial' if seed else 'none'} -> {out.name}")
        with open(log_path, 'a', encoding='utf-8') as fh:
            code = subprocess.call(cmd, env=env, stdout=fh, stderr=subprocess.STDOUT)

        if code == 0:
            log(f"DONE  {taluka['name']} code=0")
            return
        if code == 3:
            log(f"DONE  {taluka['name']} code=3 (zero-yield stop, saved)")
            return
        if code == 2:
            _stop.set()
            log(f"CAPTCHA {taluka['name']} code=2 - stopping queue")
            return
        log(f"FAIL  {taluka['name']} code={code} attempt {attempt}")
        if attempt == 2:
            log(f"GIVE UP {taluka['name']} after 2 attempts")


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument('--limit', type=int, default=6,
                    help='number of talukas from the start (default 6)')
    ap.add_argument('--all', action='store_true', help='run all 11 talukas')
    ap.add_argument('--workers', type=int, default=4)
    ap.add_argument('--only', default='', help='comma-separated slugs')
    ap.add_argument('--dry-run', action='store_true')
    args = ap.parse_args()

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    LOG_DIR.mkdir(parents=True, exist_ok=True)

    if args.only:
        wanted = {s.strip().lower() for s in args.only.split(',') if s.strip()}
        selected = [t for t in TALUKAS if t['slug'] in wanted]
    else:
        selected = TALUKAS if args.all else TALUKAS[:max(1, args.limit)]

    log('=' * 70)
    log(f"RUN START workers={args.workers} talukas={len(selected)} "
        f"queries={len(QUERIES)}")
    for t in selected:
        log(f"  {t['name']:14s} {t['bbox']}")
    log(f"queries: {' | '.join(QUERIES)}")

    if args.dry_run:
        for t in selected:
            out = OUT_DIR / f"{t['slug']}_mobile_all.xlsx"
            partial = OUT_DIR / f"{t['slug']}_mobile_all_partial.xlsx"
            seed = partial if partial.exists() and partial.stat().st_size > 5000 else None
            cmd = command_for(t, out, seed)
            log('CMD ' + subprocess.list2cmdline(cmd))
        log('DRY RUN - nothing launched')
        return 0

    with ThreadPoolExecutor(max_workers=max(1, args.workers),
                            initializer=init_worker) as pool:
        futures = [pool.submit(run_taluka, t) for t in selected]
        for future in futures:
            future.result()

    log('RUN FINISHED')
    for t in selected:
        out = OUT_DIR / f"{t['slug']}_mobile_all.xlsx"
        state = 'OK' if out.exists() and out.stat().st_size > 5000 else 'MISSING'
        log(f"  {state:7s} {t['name']}")
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
