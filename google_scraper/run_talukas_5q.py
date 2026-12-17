# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Run the 5-query district scrape using disjoint grid strips (default).

Default method - strip mode:

    * one bbox for the whole district, cut into horizontal row bands
    * one band per grid row by default (`--strips N` merges rows into N bands)
    * every band uses the same district polygon and grid row boundaries
    * bands are disjoint, so no base grid cell is searched twice
    * 5 queries per band, one workbook per band

   Only the seams between bands can still return a border shop twice, and a
   small `--bounds-margin 0.005` keeps that to a minimum. Bands are balanced
   by clipped-cell count and heavy bands start first.

Taluka mode (`--talukas`) is the original method, kept for comparison and
for districts where an administrative split is wanted:

    * one bbox per taluka  -> targets that taluka's area
    * one district polygon -> drops shops outside the district
    * 5 queries per taluka, deduped into one workbook per taluka

   Taluka bboxes overlap at borders, so border shops are searched (and
   extracted) two or more times. The overlap is removed only at merge time.

No taluka polygons are involved in either method.

Inputs (must exist):
    <state>/polygons/<district>.geojson      district boundary
    <state>/districts.json                   district bbox (strip mode)
    maharashtra/talukas/<district>.json      taluka bboxes (taluka mode only)

    <state> is one of STATE_DIRS below (maharashtra, goa, karnataka).
    Queries follow the state: Marathi for Maharashtra/Goa, Kannada for
    Karnataka, or override with --queries.

Output:
    <out-dir>/<slug>_mobile_all.xlsx           final, one per strip/taluka
    <out-dir>/<slug>_mobile_all_partial.xlsx   crash checkpoint
    <out-dir>/_logs/status.txt                 queue log
    <out-dir>/_logs/<slug>.log                 scraper output

Resumable: existing finals are skipped; crashed runs continue from their
_partial.xlsx. Safe to stop and re-run at any time.

Usage:
    python run_talukas_5q.py --district kolhapur --dry-run
    python run_talukas_5q.py --district kolhapur --workers 4
    python run_talukas_5q.py --district nashik --strips 26 --workers 4
    python run_talukas_5q.py --district kolhapur --only strip_10,strip_11
    python run_talukas_5q.py --district kolhapur --talukas --workers 4
"""

from __future__ import annotations

import argparse
import hashlib
import itertools
import json
import os
import subprocess
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.request
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path

from grid import (cell_touches_polygons, grid_shape, load_polygon_geojson,
                  make_cells)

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

# State folders searched for polygons and district bbox plans.
STATE_DIRS = ('maharashtra', 'goa', 'karnataka')

QUERIES_MARATHI = [
    'cell phone store',
    'smartphone accessories',
    'mobile phone repair shop',
    'मोबाईल दुकान',
    'मोबाईल रिपेयरिंग',
]

QUERIES_KANNADA = [
    'cell phone store',
    'smartphone accessories',
    'mobile phone repair shop',
    'ಮೊಬೈಲ್ ಅಂಗಡಿ',
    'ಮೊಬೈಲ್ ರಿಪೇರಿ',
]

QUERIES_BY_STATE = {
    'maharashtra': QUERIES_MARATHI,
    'goa': QUERIES_MARATHI,
    'karnataka': QUERIES_KANNADA,
}

# Module default; main() replaces it from the district's state or --queries.
QUERIES = QUERIES_MARATHI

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
    bounds_margin: str
    cap_split_source: str
    deep_split_zoom: str
    deep_split_min_fresh: str
    parallel_tabs: str = '3'
    force: bool = False


S = Settings()

# One district queue at a time by default. Two concurrent queues can launch
# 16 Chromium processes (with 3 tabs each) and OOM a 16 GB machine. The lock
# lives in the temp folder so it never shows up as a repo change.
_LOCK_TAG = hashlib.md5(str(ROOT).encode('utf-8')).hexdigest()[:12]
LOCK_PATH = Path(tempfile.gettempdir()) / f'evaara_scraper_{_LOCK_TAG}.lock'
HOLDER_PATH = Path(tempfile.gettempdir()) / f'evaara_scraper_{_LOCK_TAG}.holder'


def acquire_run_lock(metadata: dict) -> object:
    """Take an OS-level lock so two strip queues cannot run concurrently.

    Returns the open file handle that owns the lock. The lock is released by
    the OS automatically if the process dies, so a stale lock file is harmless.
    """
    handle = open(LOCK_PATH, 'a+', encoding='utf-8')
    try:
        if os.name == 'nt':
            import msvcrt
            handle.seek(0)
            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        # Reading through the handle that just failed to lock raises
        # PermissionError on Windows, so close it and read the holder metadata
        # through a fresh handle instead.
        try:
            handle.close()
        except Exception:
            pass
        holder = '(another queue is running)'
        try:
            # The lock covers byte 0 of LOCK_PATH, so Windows denies reads of
            # that file from another process; the owner metadata lives beside
            # it in a normal, unlocked file.
            holder = (HOLDER_PATH.read_text(encoding='utf-8').strip()
                      or holder)
        except OSError:
            pass
        raise SystemExit(
            'another district strip queue is already running:\n  '
            f'{holder}\n'
            'Wait for it to finish, or pass --allow-concurrent only if this '
            'machine has RAM for two browsers sets (16 GB does not).'
        )
    HOLDER_PATH.write_text(json.dumps(metadata) + '\n', encoding='utf-8')
    return handle


def release_run_lock(handle) -> None:
    try:
        HOLDER_PATH.unlink()
    except OSError:
        pass
    try:
        handle.seek(0)
        if os.name == 'nt':
            import msvcrt
            msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
        else:
            import fcntl
            fcntl.flock(handle.fileno(), fcntl.LOCK_UN)
    except Exception:
        pass
    try:
        handle.close()
    except Exception:
        pass


_DRY_RUN = False


def log(message: str) -> None:
    line = f'{datetime.now():%Y-%m-%d %H:%M:%S}  {message}'
    with _print_lock:
        print(line, flush=True)
        if _DRY_RUN:
            return
        with open(S.log_dir / 'status.txt', 'a', encoding='utf-8') as fh:
            fh.write(line + '\n')


def init_worker() -> None:
    _local.id = next(_worker_ids)


def workbook_rows(path: Path) -> int:
    """Data rows in a workbook's shops sheet, ignoring the header.

    File size is useless as a completeness test: an empty scrape.py output
    (header only, zero shops) is already ~5 KB, which used to look "done".
    """
    if not path.exists():
        return 0
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb['shops'] if 'shops' in wb.sheetnames else wb.worksheets[0]
            return max(0, (ws.max_row or 1) - 1)
        finally:
            wb.close()
    except Exception:
        return 0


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
    if S.bounds_margin:
        cmd += ['--bounds-margin', S.bounds_margin]
    if S.cap_split_source:
        cmd += ['--cap-split-source', S.cap_split_source]
    if S.deep_split_zoom:
        cmd += ['--deep-split-zoom', S.deep_split_zoom]
    if S.deep_split_min_fresh:
        cmd += ['--deep-split-min-fresh', S.deep_split_min_fresh]
    if seed is not None:
        cmd += ['--seed', str(seed)]
    return cmd


_MAX_ATTEMPTS = 4
_NET_PROBE = 'https://www.google.com/generate_204'


def network_ready(timeout: float = 10.0) -> bool:
    """True when this machine can actually reach Google right now."""
    req = urllib.request.Request(_NET_PROBE, method='HEAD',
                                 headers={'User-Agent': 'Mozilla/5.0'})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return 200 <= resp.status < 400
    except Exception:
        return False


def wait_for_network(max_wait: float = 900.0) -> bool:
    """Block until Google is reachable again (e.g. after a Wi-Fi drop).

    A dropped connection used to burn both attempts in a couple of seconds
    and mark the strip GIVE UP, even though the machine was back online soon
    after. Waiting here lets a transient outage cost one retry, not a strip.
    """
    if network_ready():
        return True
    log(f'NET   offline - waiting up to {int(max_wait)}s for connectivity')
    deadline = time.time() + max_wait
    delay = 5.0
    while time.time() < deadline:
        time.sleep(delay)
        if network_ready():
            log('NET   back online - retrying')
            return True
        delay = min(delay * 1.5, 60.0)
    log('NET   still offline after wait')
    return False


def run_taluka(taluka: dict) -> None:
    name = taluka['name']
    slug = taluka['slug']
    if _stop.is_set():
        log(f'SKIP {name} (queue stopped)')
        return

    out = S.out_dir / f'{slug}_mobile_all.xlsx'
    partial = S.out_dir / f'{slug}_mobile_all_partial.xlsx'
    log_path = S.log_dir / f'{slug}.log'

    if not S.force and workbook_rows(out) > 0:
        log(f'SKIP {name} (final exists)')
        return
    if S.force and out.exists():
        # Keep the old workbook next to the new one: a failed forced re-run
        # must not destroy the only copy of the previous (possibly good) data.
        keep = out.with_name(out.stem + '.prev.xlsx')
        try:
            out.replace(keep)
            log(f'RESET {name} (old workbook kept as {keep.name})')
        except OSError as exc:
            log(f'RESET {name} failed: {exc}')

    worker = _local.id
    profile = Path.home() / '.cache' / 'maps-scraper' / f'{S.profile_prefix}{worker}'
    env = os.environ.copy()
    env.update({
        'PROFILE_DIR': str(profile),
        'HEADLESS': '1',
        'KEEP_ALL': '0',
        'PARALLEL_TABS': str(S.parallel_tabs),
        'PYTHONUTF8': '1',
        'PYTHONIOENCODING': 'utf-8',
        'PYTHONUNBUFFERED': '1',
    })

    for attempt in range(1, _MAX_ATTEMPTS + 1):
        if _stop.is_set():
            log(f'STOP {name} before attempt {attempt}')
            return
        seed = partial if workbook_rows(partial) > 0 else None
        cmd = command_for(taluka, out, seed)
        log(f'START {name} attempt {attempt}/{_MAX_ATTEMPTS} worker {worker} '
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
        log(f'FAIL  {name} code={code} attempt {attempt}/{_MAX_ATTEMPTS}')
        if attempt == _MAX_ATTEMPTS:
            log(f'GIVE UP {name} after {_MAX_ATTEMPTS} attempts')
            return
        # Codes 1 (browser/network) and 4 (feed never rendered) are transient:
        # wait for connectivity and back off before spending another attempt.
        if not wait_for_network():
            log(f'GIVE UP {name} (no network)')
            return
        time.sleep(min(30 * attempt, 120))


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


# Old / alternate district names accepted by --district.
DISTRICT_ALIASES = {
    'bangalore': 'bengaluru_urban',
    'bangalore_urban': 'bengaluru_urban',
    'bangalore_rural': 'bengaluru_north',
    'bangalore_north': 'bengaluru_north',
    'bangalore_south': 'bengaluru_south',
    'bengaluru_rural': 'bengaluru_north',
    'ramanagara': 'bengaluru_south',
    'ramanagar': 'bengaluru_south',
    'bellary': 'ballari',
    'belgaum': 'belagavi',
    'bijapur': 'vijayapura',
    'chikmagalur': 'chikkamagaluru',
    'chikballapur': 'chikkaballapura',
    'chikkaballapur': 'chikkaballapura',
    'chamarajanagar': 'chamarajanagara',
    'chamrajnagar': 'chamarajanagara',
    'coorg': 'kodagu',
    'davangere': 'davanagere',
    'gulbarga': 'kalaburagi',
    'karwar': 'uttara_kannada',
    'mysore': 'mysuru',
    'shimoga': 'shivamogga',
    'south_canara': 'dakshina_kannada',
    'tumkur': 'tumakuru',
    'yadgiri': 'yadgir',
    'vijayanagar': 'vijayanagara',
    'hosapete': 'vijayanagara',
}


def find_polygon(slug: str) -> tuple[Path | None, str | None]:
    """Return (polygon path, state folder) for a district slug."""
    for state_dir in STATE_DIRS:
        candidate = ROOT / state_dir / 'polygons' / f'{slug}.geojson'
        if candidate.exists():
            return candidate, state_dir
    return None, None


def district_bbox(slug: str, polygons) -> tuple[float, float, float, float]:
    """District bbox from districts.json, falling back to the polygon bbox."""
    for state_dir in STATE_DIRS:
        plan_path = ROOT / state_dir / 'districts.json'
        if plan_path.exists():
            try:
                plan = json.loads(plan_path.read_text(encoding='utf-8'))
                for entry in plan.get('districts') or []:
                    if entry.get('slug') == slug and entry.get('bbox'):
                        return tuple(float(v) for v in entry['bbox'])  # type: ignore[return-value]
            except (OSError, ValueError, TypeError):
                pass
    lats = [p.bbox[0] for p in polygons] + [p.bbox[2] for p in polygons]
    lons = [p.bbox[1] for p in polygons] + [p.bbox[3] for p in polygons]
    return min(lats), min(lons), max(lats), max(lons)


def partition_rows(weights: list[int], groups: int) -> list[tuple[int, int]]:
    """Split a contiguous list of row weights into `groups` contiguous bands.

    Minimises the heaviest band's total weight (dynamic programming, so the
    result is optimal for the supplied weights). Returns half-open index
    ranges into `weights`.
    """
    n = len(weights)
    groups = max(1, min(groups, n))
    prefix = [0]
    for weight in weights:
        prefix.append(prefix[-1] + weight)

    inf = float('inf')
    best = [[inf] * (n + 1) for _ in range(groups + 1)]
    cut = [[0] * (n + 1) for _ in range(groups + 1)]
    best[0][0] = 0
    for g in range(1, groups + 1):
        for end in range(1, n + 1):
            for start in range(g - 1, end):
                value = max(best[g - 1][start], prefix[end] - prefix[start])
                if value < best[g][end]:
                    best[g][end] = value
                    cut[g][end] = start

    bands: list[tuple[int, int]] = []
    end = n
    for g in range(groups, 0, -1):
        start = cut[g][end]
        bands.append((start, end))
        end = start
    bands.reverse()
    return bands


def build_strips(slug: str, count: int, step: str) -> list[dict]:
    """Cut the district grid into horizontal bands.

    `count` = 0 means auto: one band per clipped grid row (the finest split).
    """
    polygons = load_polygon_geojson(S.polygon)
    bbox = district_bbox(slug, polygons)
    lat_min, lon_min, lat_max, lon_max = bbox
    rows, _cols = grid_shape(bbox, float(step))
    lat_size = (lat_max - lat_min) / rows

    raw = make_cells(bbox, float(step))
    clipped = [c for c in raw if cell_touches_polygons(c, polygons)]
    row_counts = [0] * rows
    for cell in clipped:
        index = int(round((cell.south - lat_min) / lat_size))
        row_counts[min(rows - 1, max(0, index))] += 1

    present = [(index, cells) for index, cells in enumerate(row_counts) if cells]
    if not present:
        raise SystemExit('strip mode: polygon clipping removed every cell')
    if count < 1:
        count = len(present)
    bands = partition_rows([cells for _index, cells in present], count)

    strips: list[dict] = []
    for number, (start, end) in enumerate(bands, start=1):
        first_row = present[start][0]
        last_row = present[end - 1][0]
        south = lat_min + first_row * lat_size
        north = lat_min + (last_row + 1) * lat_size
        if last_row == rows - 1:
            north = lat_max
        strips.append({
            'name': f'Strip {number:02d}',
            'slug': f'strip_{number:02d}',
            'bbox': f'{south:.6f},{lon_min:.6f},{north:.6f},{lon_max:.6f}',
            'cells': sum(present[i][1] for i in range(start, end)),
            'rows': f'{first_row + 1}-{last_row + 1}',
        })
    return strips


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--district', required=True,
                    help='district name or slug, e.g. kolhapur')
    ap.add_argument('--workers', type=int, default=4)
    ap.add_argument('--parallel-tabs', type=int, default=None,
                    help='extraction tabs per worker (default: 3, or 2 when '
                         '--workers >= 6; honours PARALLEL_TABS if set)')
    ap.add_argument('--strips', type=int, default=None,
                    help='number of horizontal bands (default: one band per '
                         'grid row). Strip mode is the default method.')
    ap.add_argument('--talukas', action='store_true',
                    help='use the legacy taluka-by-taluka method instead of '
                         'the default district strips')
    ap.add_argument('--limit', type=int, default=0,
                    help='only the first N talukas/strips (0 = all)')
    ap.add_argument('--only', default='',
                    help='comma-separated taluka/strip slugs')
    ap.add_argument('--out-dir', type=Path, default=None)
    ap.add_argument('--profile-prefix', default='',
                    help='Chrome profile prefix (default profile_<slug>_w); '
                         'set this when running a second lane for the same district')
    ap.add_argument('--step', default='0.05')
    ap.add_argument('--min-step', default='0.00125')
    ap.add_argument('--max-zoom', default='',
                    help='deepest split zoom (default 18 for strips, 15 for '
                         'talukas)')
    ap.add_argument('--zero-yield-window', default='50')
    ap.add_argument('--zero-yield-max', default='1')
    ap.add_argument('--bounds-margin', default='',
                    help='override scrape.py bounds margin in degrees; strips '
                         'default to 0.005 so neighbouring bands do not keep '
                         'each other\'s border shops')
    ap.add_argument('--cap-split-source', default='', choices=['', 'bounds', 'district'],
                    help='decide 120-cap splits by in-bbox or in-polygon results '
                         '(default bounds); district splits thin bands too '
                         'aggressively, so it is for diagnosis only')
    ap.add_argument('--deep-split-zoom', default='',
                    help='require fresh results before splitting cells at or '
                         'above this zoom (scrape.py default 17; 0 disables)')
    ap.add_argument('--deep-split-min-fresh', default='',
                    help='minimum fresh in-band places needed to split at '
                         '--deep-split-zoom+ (scrape.py default 1)')
    ap.add_argument('--force', action='store_true',
                    help='re-run selected strips even if a workbook already '
                         'exists (use after fixing a partial/bad run)')
    ap.add_argument('--allow-concurrent', action='store_true',
                    help='skip the single-queue lock (only for a machine with '
                         'enough RAM for two browser sets)')
    ap.add_argument('--queries', default='',
                    help='comma-separated search queries; default depends on '
                         'the district state (Marathi for Maharashtra/Goa, '
                         'Kannada for Karnataka)')
    ap.add_argument('--dry-run', action='store_true')
    args = ap.parse_args()

    global _DRY_RUN, QUERIES
    _DRY_RUN = args.dry_run

    slug = args.district.strip().lower().replace(' ', '_')
    slug = DISTRICT_ALIASES.get(slug, slug)
    S.polygon, state_dir = find_polygon(slug)
    if S.polygon is None:
        hint = ''
        for candidate in STATE_DIRS:
            plan_path = ROOT / candidate / 'districts.json'
            if not plan_path.exists():
                continue
            try:
                plan = json.loads(plan_path.read_text(encoding='utf-8'))
            except (OSError, ValueError, TypeError):
                continue
            if any(d.get('slug') == slug for d in plan.get('districts') or []):
                hint = (f'\nRun: python fetch_{candidate}_districts.py '
                        f'--only {slug}')
                break
        if not hint:
            hint = ('\nRun the district fetcher for your state first '
                    '(fetch_maharashtra_districts.py, fetch_goa_districts.py, '
                    'fetch_karnataka_districts.py)')
        raise SystemExit(
            f'missing district polygon: {slug}.geojson in any of '
            f'{", ".join(STATE_DIRS)}/polygons{hint}')

    if args.queries:
        QUERIES = [q.strip() for q in args.queries.split(',') if q.strip()]
        if not QUERIES:
            raise SystemExit('--queries is empty')
    else:
        QUERIES = QUERIES_BY_STATE.get(state_dir, QUERIES_MARATHI)

    if args.talukas and args.strips is not None:
        raise SystemExit('choose one: --talukas or --strips N')
    use_strips = not args.talukas
    strip_count = 0
    if args.strips is not None:
        if args.strips < 1:
            raise SystemExit('--strips must be at least 1')
        use_strips = True
        strip_count = args.strips

    if use_strips:
        district = args.district
        selected = build_strips(slug, strip_count, args.step)
    else:
        data, talukas = load_talukas(args.district)
        district = data.get('district') or args.district
        slug = district.strip().lower().replace(' ', '_')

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

    if use_strips:
        if args.only:
            wanted = {s.strip().lower() for s in args.only.split(',') if s.strip()}
            selected = [s for s in selected if s['slug'] in wanted]
        if args.limit > 0:
            selected = selected[:args.limit]
        if not selected:
            raise SystemExit('strip selection is empty')

    kind = 'strips' if use_strips else 'talukas'
    S.out_dir = (args.out_dir or
                 ROOT / f'{slug}_{kind}_{datetime.now():%Y%m%d}').resolve()
    S.log_dir = S.out_dir / '_logs'
    if args.profile_prefix:
        S.profile_prefix = args.profile_prefix
    elif use_strips:
        S.profile_prefix = f'profile_{slug}_strip_w'
    else:
        S.profile_prefix = f'profile_{slug}_w'
    S.step = args.step
    S.min_step = args.min_step
    S.max_zoom = args.max_zoom or ('18' if use_strips else '15')
    S.zero_window = args.zero_yield_window
    S.zero_max = args.zero_yield_max
    S.bounds_margin = (args.bounds_margin
                       or ('0.005' if use_strips else ''))
    S.cap_split_source = args.cap_split_source
    S.deep_split_zoom = args.deep_split_zoom
    S.deep_split_min_fresh = args.deep_split_min_fresh
    S.force = args.force

    # 16 GB RAM guidance: 6+ workers x 3 tabs is 18+ live Maps pages and has
    # repeatedly OOM-killed Chromium. Drop to 2 tabs unless the caller set an
    # explicit value (CLI or PARALLEL_TABS env).
    env_tabs = os.getenv('PARALLEL_TABS')
    if args.parallel_tabs is not None:
        S.parallel_tabs = str(max(1, args.parallel_tabs))
    elif env_tabs:
        S.parallel_tabs = env_tabs
    elif args.workers >= 6:
        S.parallel_tabs = '2'
    else:
        S.parallel_tabs = '3'

    if not args.dry_run:
        S.out_dir.mkdir(parents=True, exist_ok=True)
        S.log_dir.mkdir(parents=True, exist_ok=True)

    log('=' * 70)
    log(f'RUN START district={district} method={kind} workers={args.workers} '
        f'parallel-tabs={S.parallel_tabs} units={len(selected)} '
        f'queries={len(QUERIES)}')
    if args.workers > 4:
        log(f'WARN  workers={args.workers} on a 16 GB machine; '
            f'4 workers is the safe default (using PARALLEL_TABS='
            f'{S.parallel_tabs})')
    log(f'polygon: {S.polygon}')
    log(f'out: {S.out_dir}')
    for t in selected:
        suffix = (f' rows={t["rows"]} cells={t["cells"]}'
                  if 'cells' in t else '')
        log(f'  {t["name"]:16s} {t["bbox"]}{suffix}')
    log(f'queries: {" | ".join(QUERIES)}')

    if args.dry_run:
        for t in selected:
            out = S.out_dir / f'{t["slug"]}_mobile_all.xlsx'
            partial = S.out_dir / f'{t["slug"]}_mobile_all_partial.xlsx'
            seed = partial if workbook_rows(partial) > 0 else None
            log('CMD ' + subprocess.list2cmdline(command_for(t, out, seed)))
        log('DRY RUN - nothing launched')
        return 0

    # Heaviest bands first: with more bands than workers this keeps every
    # worker busy to the end instead of leaving one dense band as the tail.
    run_order = (sorted(selected, key=lambda unit: unit.get('cells', 0),
                        reverse=True)
                 if use_strips else selected)
    run_lock = None
    if not args.allow_concurrent:
        run_lock = acquire_run_lock({
            'pid': os.getpid(),
            'district': district,
            'out_dir': str(S.out_dir),
            'started': datetime.now().isoformat(timespec='seconds'),
        })
        log(f'LOCK  acquired {LOCK_PATH.name}')
    try:
        with ThreadPoolExecutor(max_workers=max(1, args.workers),
                                initializer=init_worker) as pool:
            futures = [pool.submit(run_taluka, t) for t in run_order]
            for future in futures:
                future.result()
    finally:
        if run_lock is not None:
            release_run_lock(run_lock)
            log('LOCK  released')

    log('RUN FINISHED')
    ok = 0
    for t in selected:
        out = S.out_dir / f'{t["slug"]}_mobile_all.xlsx'
        rows = workbook_rows(out)
        state = 'OK' if rows > 0 else ('EMPTY' if out.exists() else 'MISSING')
        ok += rows > 0
        log(f'  {state:7s} {t["name"]:16s} rows={rows}')
    log(f'{ok}/{len(selected)} {kind[:-1]} workbooks written with shops')
    return 0 if ok == len(selected) else 1


if __name__ == '__main__':
    raise SystemExit(main())
