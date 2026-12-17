# /// script
# requires-python = ">=3.11"
# ///
"""Fetch Karnataka district boundaries and build the district run plan.

One Nominatim request per district (cached in karnataka/_raw/), then writes:

    karnataka/polygons/<slug>.geojson   boundary geometry for --polygon
    karnataka/districts.json            name, bbox, area, cell counts
    karnataka/INDEX.txt                 human-readable district table

Run once, then use run_karnataka_districts.ps1.

    python fetch_karnataka_districts.py
    python fetch_karnataka_districts.py --force
    python fetch_karnataka_districts.py --only bengaluru_urban,mysuru
"""

import argparse
import json
import sys
import time
import urllib.parse
import urllib.request
from datetime import datetime, timezone
from pathlib import Path

from grid import (bbox_size_km, cell_touches_polygons, make_cells,
                  parse_polygon_geojson, polygon_area_km2)

ROOT = Path(__file__).resolve().parent
OUT_DIR = ROOT / 'karnataka'
POLY_DIR = OUT_DIR / 'polygons'
RAW_DIR = OUT_DIR / '_raw'
PLAN_FILE = OUT_DIR / 'districts.json'

NOMINATIM = 'https://nominatim.openstreetmap.org/search'
USER_AGENT = ('KarnatakaMobileShopMapper/1.0 '
              '(local research; boundaries cached locally)')
STATE = 'Karnataka'

# Official 31 districts (Vijayanagara carved out of Ballari in 2021).
# Aliases cover older spellings that Nominatim still indexes.
DISTRICTS = [
    ('Bagalkot', ['Bagalkot district', 'Bagalkote district']),
    ('Ballari', ['Ballari district', 'Bellary district']),
    ('Belagavi', ['Belagavi district', 'Belgaum district']),
    # Bengaluru Rural was renamed Bengaluru North (LGD 526); Ramanagara was
    # renamed Bengaluru South (LGD 631). Old names stay as lookup aliases.
    ('Bengaluru North', ['Bengaluru North district', 'Bengaluru Rural district',
                         'Bangalore North district', 'Bangalore Rural district']),
    ('Bengaluru South', ['Bengaluru South district', 'Ramanagara district',
                         'Ramanagar district', 'Bangalore South district']),
    ('Bengaluru Urban', ['Bengaluru Urban district', 'Bangalore Urban district',
                         'Bangalore district']),
    ('Bidar', ['Bidar district']),
    ('Chamarajanagara', ['Chamarajanagara district', 'Chamarajanagar district',
                         'Chamrajnagar district']),
    ('Chikkaballapura', ['Chikkaballapura district', 'Chikkaballapur district',
                         'Chikballapur district']),
    ('Chikkamagaluru', ['Chikkamagaluru district', 'Chikmagalur district']),
    ('Chitradurga', ['Chitradurga district']),
    ('Dakshina Kannada', ['Dakshina Kannada district', 'South Canara district',
                          'Mangalore district']),
    ('Davanagere', ['Davanagere district', 'Davangere district']),
    ('Dharwad', ['Dharwad district']),
    ('Gadag', ['Gadag district']),
    ('Hassan', ['Hassan district']),
    ('Haveri', ['Haveri district']),
    ('Kalaburagi', ['Kalaburagi district', 'Gulbarga district']),
    ('Kodagu', ['Kodagu district', 'Coorg district']),
    ('Kolar', ['Kolar district']),
    ('Koppal', ['Koppal district']),
    ('Mandya', ['Mandya district']),
    ('Mysuru', ['Mysuru district', 'Mysore district']),
    ('Raichur', ['Raichur district']),
    ('Shivamogga', ['Shivamogga district', 'Shimoga district']),
    ('Tumakuru', ['Tumakuru district', 'Tumkur district']),
    ('Udupi', ['Udupi district']),
    ('Uttara Kannada', ['Uttara Kannada district', 'North Canara district',
                        'Karwar district']),
    ('Vijayapura', ['Vijayapura district', 'Bijapur district']),
    ('Yadgir', ['Yadgir district', 'Yadgiri district']),
    ('Vijayanagara', ['Vijayanagara district', 'Vijayanagar district',
                      'Hosapete district']),
]

# Old district names accepted by --only after renames.
ONLY_ALIASES = {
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

# Dense urban districts: cap splits at a deeper zoom than rural districts.
METRO = {'bengaluru_urban', 'bengaluru_north', 'bengaluru_south',
         'mysuru', 'dakshina_kannada'}


def slugify(text: str) -> str:
    return '_'.join(text.lower().replace('-', ' ').split())


def fetch(query: str, retries: int = 3) -> list[dict]:
    params = urllib.parse.urlencode({
        'q': query,
        'format': 'json',
        'limit': 8,
        'polygon_geojson': 1,
        'addressdetails': 1,
        'countrycodes': 'in',
    })
    request = urllib.request.Request(
        f'{NOMINATIM}?{params}', headers={'User-Agent': USER_AGENT})
    last_error = None
    for attempt in range(1, retries + 1):
        try:
            with urllib.request.urlopen(request, timeout=45) as response:
                return json.loads(response.read().decode('utf-8'))
        except Exception as exc:  # network hiccup, rate limit, etc.
            last_error = exc
            if attempt < retries:
                time.sleep(5 * attempt)
    raise RuntimeError(f'Nominatim failed for {query!r}: {last_error}')


def pick_boundary(results: list[dict], name: str):
    """Choose the best administrative polygon among Nominatim results."""
    scored = []
    for item in results:
        geometry = item.get('geojson')
        if not geometry:
            continue
        display = (item.get('display_name') or '').lower()
        if STATE.lower() not in display:
            continue
        try:
            shapes = parse_polygon_geojson(geometry)
            area = polygon_area_km2(shapes)
        except Exception:
            continue
        is_admin = (item.get('class') == 'boundary'
                    and item.get('type') == 'administrative')
        # Districts are 2,000-14,000 km2 in Karnataka. Reject city nodes,
        # talukas and the state boundary.
        if not (500 <= area <= 25_000):
            continue
        scored.append((is_admin, area, item, shapes))
    if not scored:
        return None, None, None
    # Administrative boundary first, then largest area (a district polygon is
    # always bigger than a municipal corporation polygon).
    scored.sort(key=lambda row: (row[0], row[1]), reverse=True)
    _, area, item, shapes = scored[0]
    return item, shapes, area


def build_district(name: str, aliases: list[str], force: bool,
                   step: float = 0.05) -> dict | None:
    slug = slugify(name)
    poly_file = POLY_DIR / f'{slug}.geojson'
    raw_file = RAW_DIR / f'{slug}.json'

    if poly_file.exists() and not force:
        data = json.loads(poly_file.read_text(encoding='utf-8'))
        shapes = parse_polygon_geojson(data)
        area = polygon_area_km2(shapes)
        props = data.get('properties') or {}
        osm = (props.get('osm_type'), props.get('osm_id'))
    else:
        results = None
        chosen = None
        for alias in aliases:
            query = f'{alias}, {STATE}, India'
            print(f'  query: {query}')
            results = fetch(query)
            item, shapes, area = pick_boundary(results, name)
            if item is not None:
                chosen = (alias, item, shapes, area)
                break
            time.sleep(1.2)
        if chosen is None:
            print(f'  [FAIL] no district boundary found for {name}')
            return None
        alias, item, shapes, area = chosen
        RAW_DIR.mkdir(parents=True, exist_ok=True)
        raw_file.write_text(json.dumps(results, ensure_ascii=False),
                            encoding='utf-8')
        feature = {
            'type': 'Feature',
            'properties': {
                'name': name,
                'display_name': item.get('display_name'),
                'osm_type': item.get('osm_type'),
                'osm_id': item.get('osm_id'),
                'query': alias,
                'area_km2': round(area, 1),
            },
            'geometry': item['geojson'],
        }
        poly_file.parent.mkdir(parents=True, exist_ok=True)
        poly_file.write_text(json.dumps(feature, ensure_ascii=False),
                             encoding='utf-8')
        osm = (item.get('osm_type'), item.get('osm_id'))

    # Recompute bbox from the saved geometry so the grid always matches it.
    lats = [lat for shape in shapes for ring in shape.rings for _, lat in ring]
    lons = [lon for shape in shapes for ring in shape.rings for lon, _ in ring]
    bbox = (min(lats), min(lons), max(lats), max(lons))
    height_km, width_km = bbox_size_km(bbox)

    raw_cells = make_cells(bbox, step)
    cells = [c for c in raw_cells if cell_touches_polygons(c, shapes)]

    print(f'  boundary: {len(shapes)} polygon(s), '
          f'{len(raw_cells)} -> {len(cells)} cells '
          f'({height_km:.0f} x {width_km:.0f} km, {area:.0f} km2)')
    return {
        'name': name,
        'slug': slug,
        'bbox': [round(v, 6) for v in bbox],
        'polygon': f'polygons/{slug}.geojson',
        'area_km2': round(area, 1),
        'cells_total': len(raw_cells),
        'cells_clipped': len(cells),
        'height_km': round(height_km, 1),
        'width_km': round(width_km, 1),
        'osm_type': osm[0],
        'osm_id': osm[1],
        'metro': slug in METRO,
        'max_zoom': 18 if slug in METRO else 17,
    }


def write_index(plan: dict) -> None:
    rows = sorted(plan['districts'], key=lambda d: d['name'].lower())
    lines = [
        f"{STATE} district plan - generated {plan['generated']}",
        f"districts: {len(rows)}  grid step: {plan['step']} deg",
        '',
        f"{'District':22s} {'Slug':22s} {'Area km2':>9s} {'Cells':>6s} "
        f"{'HxW km':>12s} {'OSM':>12s}",
        '-' * 92,
    ]
    for d in rows:
        lines.append(
            f"{d['name']:22s} {d['slug']:22s} {d['area_km2']:9.1f} "
            f"{d['cells_clipped']:6d} "
            f"{d['height_km']:5.1f}x{d['width_km']:<6.1f} "
            f"{str(d['osm_type'] or '') + ' ' + str(d['osm_id'] or ''):>12s}")
    lines.append('')
    lines.append(f"total area: {sum(d['area_km2'] for d in rows):.1f} km2")
    lines.append('')
    lines.append('Run:  .\\run_karnataka_districts.ps1')
    lines.append('One district:  python run_talukas_5q.py --district bengaluru_urban --dry-run')
    (OUT_DIR / 'INDEX.txt').write_text('\n'.join(lines) + '\n', encoding='utf-8')
    print('\n'.join(lines))


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument('--force', action='store_true',
                        help='ignore cached polygons and refetch')
    parser.add_argument('--only', default='',
                        help='comma-separated district names or slugs')
    parser.add_argument('--step', type=float, default=0.05,
                        help='grid cell size in degrees (default 0.05)')
    args = parser.parse_args()

    only = set()
    for part in args.only.split(','):
        key = part.strip().lower().replace(' ', '_')
        if not key:
            continue
        only.add(ONLY_ALIASES.get(key, key))

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    POLY_DIR.mkdir(parents=True, exist_ok=True)

    selected = []
    for name, aliases in DISTRICTS:
        slug = slugify(name)
        if only and slug not in only and name.lower() not in only:
            continue
        selected.append((name, aliases))

    if not selected:
        print('No districts matched --only.')
        sys.exit(1)

    print(f'Fetching {len(selected)} district boundaries from Nominatim ...')
    districts = []
    failures = []
    for index, (name, aliases) in enumerate(selected, 1):
        print(f'\n[{index}/{len(selected)}] {name}')
        record = build_district(name, aliases, args.force, args.step)
        if record:
            districts.append(record)
        else:
            failures.append(name)
        time.sleep(1.2)

    if only:
        # Partial refresh: keep the other districts already in the plan.
        previous = {}
        if PLAN_FILE.exists():
            try:
                old = json.loads(PLAN_FILE.read_text(encoding='utf-8'))
                previous = {d['slug']: d for d in old.get('districts') or []}
            except (OSError, ValueError, TypeError):
                previous = {}
        for record in districts:
            previous[record['slug']] = record
        districts = sorted(previous.values(), key=lambda d: d['name'].lower())

    plan = {
        'state': STATE,
        'generated': datetime.now(timezone.utc).isoformat(timespec='seconds'),
        'keywords': [
            'cell phone store',
            'smartphone accessories',
            'mobile phone repair shop',
            'ಮೊಬೈಲ್ ಅಂಗಡಿ',
            'ಮೊಬೈಲ್ ರಿಪೇರಿ',
        ],
        'step': args.step,
        'min_step': 0.00125,
        'max_zoom': 18,
        'districts': sorted(districts, key=lambda d: d['name'].lower()),
    }
    PLAN_FILE.write_text(json.dumps(plan, indent=2, ensure_ascii=False),
                         encoding='utf-8')

    if failures:
        print(f'\n[WARN] {len(failures)} district(s) failed: {", ".join(failures)}')
        print('Re-run with --only <slug> after fixing the lookup.')
    if not only:
        write_index(plan)
    print(f'\nPlan: {PLAN_FILE}')
    if failures:
        sys.exit(1)


if __name__ == '__main__':
    main()
