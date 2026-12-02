# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Run the 5-query taluka scrape for any Maharashtra district.

Normal method (the one used for the district runs):

    * one bbox per taluka  -> targets that taluka's area
    * one district polygon -> drops shops outside the district
    * 5 queries per taluka, deduped into one workbook per taluka

No taluka polygons are involved. A cell that touches the taluka bbox but sits
in a neighbouring taluka still returns shops; the district polygon keeps the
result inside the district and the per-taluka merge/report step attributes
each shop to its taluka by coordinates.

Inputs (must exist):
    maharashtra/talukas/<district>.json      taluka bboxes
    maharashtra/polygons/<district>.geojson  district boundary

Output:
    <out-dir>/<taluka>_mobile_all.xlsx           final, one per taluka
    <out-dir>/<taluka>_mobile_all_partial.xlsx   crash checkpoint
    <out-dir>/_logs/status.txt                   queue log
    <out-dir>/_logs/<taluka>.log                 scraper output

Resumable: existing finals are skipped; crashed runs continue from their
_partial.xlsx. Safe to stop and re-run at any time.

Usage:
    python run_talukas_5q.py --district kolhapur --dry-run
    python run_talukas_5q.py --district kolhapur --workers 4
    python run_talukas_5q.py --district kolhapur --only karvir,kagal
    python run_talukas_5q.py --district solapur --limit 6 --workers 4
"""

from __future__ import annotations

import argparse
import itertools
import json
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
TALUKA_DIR = ROOT / 'maharashtra' / 'talukas'
POLY_DIR = ROOT / 'maharashtra' / 'polygons'
SCRAPE = ROOT / 'scrape.py'

QUERIES = [
    'cell phone store',
    'smartphone accessories',
    'mobile phone repair shop',
    'मोबाईल दुकान',
    'मोबाईल रिपेयरिंग',
]

_print_lock = threading.Lock()
_stop = threading.Event()
_local = threading.local()
_worker_ids = itertools.count()


class Settings:
    out_dir: Path
    log_dir: Path
    polygon: Path
    profile_prefix: str
    step: str
    min_step: str
    max_zoom: str
    zero_window: str
    zero_max: str


S = Settings()


def log(message: str) -> None:
    line = f'{datetime.now():%Y-%m-%d %H:%M:%S}  {message}'
    with _print_lock:
        print(line, flush=True)
        with open(S.log_dir / 'status.txt', 'a', encoding='utf-8') as fh:
            fh.write(line + '\n')


def init_worker() -> None:
    _local.id = next(_worker_ids)


def command_for(taluka: dict, out: Path, seed: Path | None) -> list[str]:
    cmd = [
        sys.executable, str(SCRAPE), ', '.join(QUERIES),
        '--bbox', taluka['bbox'],
        '--step', S.step, '--min-step', S.min_step,
        '--max-zoom', S.max_zoom,
        '--zero-yield-window', S.zero_window,
        '--zero-yield-max', S.zero_max,
        '--polygon', str(S.polygon),
        '--yes', '--out', str(out),
    ]
    if seed is not None:
        cmd += ['--seed', str(seed)]
    return cmd


def run_taluka(taluka: dict) -> None:
    name = taluka['name']
    slug = taluka['slug']
    if _stop.is_set():
        log(f'SKIP {name} (queue stopped)')
        return

    out = S.out_dir / f'{slug}_mobile_all.xlsx'
    partial = S.out_dir / f'{slug}_mobile_all_partial.xlsx'
    log_path = S.log_dir / f'{slug}.log'

    if out.exists() and out.stat().st_size > 5000:
        log(f'SKIP {name} (final exists)')
        return

    worker = _local.id
    profile = Path.home() / '.cache' / 'maps-scraper' / f'{S.profile_prefix}{worker}'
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
            log(f'STOP {name} before attempt {attempt}')
            return
        seed = partial if partial.exists() and partial.stat().st_size > 5000 else None
        cmd = command_for(taluka, out, seed)
        log(f'START {name} attempt {attempt} worker {worker} '
            f'seed={"partial" if seed else "none"} -> {out.name}')
        with open(log_path, 'a', encoding='utf-8') as fh:
            code = subprocess.call(cmd, env=env, stdout=fh, stderr=subprocess.STDOUT)

        if code == 0:
            log(f'DONE  {name} code=0')
            return
        if code == 3:
            log(f'DONE  {name} code=3 (zero-yield stop, saved)')
            return
        if code == 2:
            _stop.set()
            log(f'CAPTCHA {name} code=2 - stopping queue')
            return
        log(f'FAIL  {name} code={code} attempt {attempt}')
        if attempt == 2:
            log(f'GIVE UP {name} after 2 attempts')


def load_talukas(district: str) -> tuple[dict, list[dict]]:
    slug = district.strip().lower().replace(' ', '_')
    path = TALUKA_DIR / f'{slug}.json'
    if not path.exists():
        raise SystemExit(
            f'missing taluka file: {path}\n'
            f'Run: python fetch_talukas.py --district "{district}"')
    data = json.loads(path.read_text(encoding='utf-8'))
    talukas = data.get('talukas') or []
    if not talukas:
        raise SystemExit(f'no talukas in {path}')
    return data, talukas


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--district', required=True,
                    help='district name or slug, e.g. kolhapur')
    ap.add_argument('--workers', type=int, default=4)
    ap.add_argument('--limit', type=int, default=0,
                    help='only the first N talukas (0 = all)')
    ap.add_argument('--only', default='', help='comma-separated taluka slugs')
    ap.add_argument('--out-dir', type=Path, default=None)
    ap.add_argument('--step', default='0.05')
    ap.add_argument('--min-step', default='0.00125')
    ap.add_argument('--max-zoom', default='15')
    ap.add_argument('--zero-yield-window', default='50')
    ap.add_argument('--zero-yield-max', default='1')
    ap.add_argument('--dry-run', action='store_true')
    args = ap.parse_args()

    data, talukas = load_talukas(args.district)
    district = data.get('district') or args.district
    slug = district.strip().lower().replace(' ', '_')

    S.polygon = POLY_DIR / f'{slug}.geojson'
    if not S.polygon.exists():
        raise SystemExit(
            f'missing district polygon: {S.polygon}\n'
            f'Run: python fetch_maharashtra_districts.py --only {slug}')

    S.out_dir = (args.out_dir or
                 ROOT / f'{slug}_talukas_{datetime.now():%Y%m%d}').resolve()
    S.log_dir = S.out_dir / '_logs'
    S.profile_prefix = f'profile_{slug}_w'
    S.step = args.step
    S.min_step = args.min_step
    S.max_zoom = args.max_zoom
    S.zero_window = args.zero_yield_window
    S.zero_max = args.zero_yield_max

    if args.only:
        wanted = {s.strip().lower() for s in args.only.split(',') if s.strip()}
        selected = [t for t in talukas if t['slug'] in wanted]
        missing = wanted - {t['slug'] for t in selected}
        if missing:
            raise SystemExit(f'unknown taluka slug(s): {", ".join(sorted(missing))}')
    elif args.limit > 0:
        selected = talukas[:args.limit]
    else:
        selected = talukas

    S.out_dir.mkdir(parents=True, exist_ok=True)
    S.log_dir.mkdir(parents=True, exist_ok=True)

    log('=' * 70)
    log(f'RUN START district={district} workers={args.workers} '
        f'talukas={len(selected)} queries={len(QUERIES)}')
    log(f'polygon: {S.polygon}')
    log(f'out: {S.out_dir}')
    for t in selected:
        log(f'  {t["name"]:16s} {t["bbox"]}')
    log(f'queries: {" | ".join(QUERIES)}')

    if args.dry_run:
        for t in selected:
            out = S.out_dir / f'{t["slug"]}_mobile_all.xlsx'
            partial = S.out_dir / f'{t["slug"]}_mobile_all_partial.xlsx'
            seed = partial if partial.exists() and partial.stat().st_size > 5000 else None
            log('CMD ' + subprocess.list2cmdline(command_for(t, out, seed)))
        log('DRY RUN - nothing launched')
        return 0

    with ThreadPoolExecutor(max_workers=max(1, args.workers),
                            initializer=init_worker) as pool:
        futures = [pool.submit(run_taluka, t) for t in selected]
        for future in futures:
            future.result()

    log('RUN FINISHED')
    ok = 0
    for t in selected:
        out = S.out_dir / f'{t["slug"]}_mobile_all.xlsx'
        state = 'OK' if out.exists() and out.stat().st_size > 5000 else 'MISSING'
        ok += state == 'OK'
        log(f'  {state:7s} {t["name"]}')
    log(f'{ok}/{len(selected)} taluka workbooks written')
    return 0 if ok == len(selected) else 1


if __name__ == '__main__':
    raise SystemExit(main())
