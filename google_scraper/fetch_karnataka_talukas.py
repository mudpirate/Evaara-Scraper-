# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Fetch taluka bounding boxes for Karnataka districts from OpenStreetMap.

The normal strip-mode scrape needs only the district polygon; taluka bboxes
are for the legacy `--talukas` mode of run_talukas_5q.py. This script
discovers talukas automatically: one Overpass query per district returns
every boundary=administrative relation at admin_level=6 (taluka level in
the Karnataka OSM scheme, where districts are level 5) inside the district
bbox, and those whose centre falls inside the district polygon are kept.

Writes karnataka/talukas/<district_slug>.json in the same format as
fetch_talukas.py (Maharashtra):

    {"district": "Bagalkot", "state": "Karnataka", "generated": "...",
     "talukas": [{"name": "Badami", "slug": "badami",
                  "bbox": "15.85,75.60,16.05,75.95", "size_km": "22 x 38",
                  "osm_type": "relation", "osm_id": 12345, ...}]}

Usage:
    python fetch_karnataka_talukas.py                 # all 31 districts
    python fetch_karnataka_talukas.py --only bagalkot,bengaluru_urban
    python fetch_karnataka_talukas.py --admin-level 6 # taluka level (default)
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import time
import urllib.parse
import urllib.request
from datetime import datetime, timezone
from pathlib import Path

from grid import (bbox_size_km, load_polygon_geojson, polygon_contains_any)

ROOT = Path(__file__).resolve().parent
OUT_DIR = ROOT / 'karnataka'
TALUKA_DIR = OUT_DIR / 'talukas'
PLAN_FILE = OUT_DIR / 'districts.json'
OVERPASS = 'https://overpass-api.de/api/interpreter'
USER_AGENT = 'KarnatakaMobileShopMapper/1.0 (local research; boundaries cached locally)'


def slugify(text: str) -> str:
    slug = re.sub(r'[^\w\s-]', '', text.lower())
    return re.sub(r'[-\s]+', '_', slug).strip('_')


def overpass_district_talukas(bbox, admin_level: int, timeout: int = 240) -> list[dict]:
    south, west, north, east = bbox
    query = (
        f'[out:json][timeout:{timeout}];\n'
        f'relation[boundary=administrative][admin_level={admin_level}]'
        f'({south},{west},{north},{east});\n'
        f'out geom;\n'
    )
    data = urllib.parse.urlencode({'data': query}).encode('utf-8')
    request = urllib.request.Request(
        OVERPASS, data=data,
        headers={'User-Agent': USER_AGENT,
                 'Content-Type': 'application/x-www-form-urlencoded'})
    last_error = None
    for attempt in range(1, 4):
        try:
            with urllib.request.urlopen(request, timeout=timeout + 30) as resp:
                return json.loads(resp.read().decode('utf-8')).get('elements', [])
        except Exception as exc:
            last_error = exc
            if attempt < 3:
                time.sleep(15 * attempt)
    raise RuntimeError(f'Overpass failed: {last_error}')


def relation_bbox(element: dict) -> tuple[float, float, float, float] | None:
    lats: list[float] = []
    lons: list[float] = []
    for member in element.get('members', []):
        for node in member.get('geometry', []) or []:
            lats.append(float(node['lat']))
            lons.append(float(node['lon']))
    if not lats:
        # Fallback: relation bounds if Overpass provided them.
        bounds = element.get('bounds')
        if bounds:
            return (float(bounds['minlat']), float(bounds['minlon']),
                    float(bounds['maxlat']), float(bounds['maxlon']))
        return None
    return (min(lats), min(lons), max(lats), max(lons))


def fetch_district(record: dict, admin_level: int) -> list[dict]:
    slug = record['slug']
    bbox = tuple(float(v) for v in record['bbox'])
    polygon_path = OUT_DIR / 'polygons' / f'{slug}.geojson'
    shapes = load_polygon_geojson(polygon_path) if polygon_path.exists() else []

    elements = overpass_district_talukas(bbox, admin_level)
    talukas: list[dict] = []
    seen_ids: set[int] = set()
    used_slugs: set[str] = set()
    for element in elements:
        rel_id = element.get('id')
        if rel_id in seen_ids:
            continue
        seen_ids.add(rel_id)
        tags = element.get('tags', {}) or {}
        name = (tags.get('name') or '').strip()
        if not name:
            continue
        box = relation_bbox(element)
        if box is None:
            continue
        clat, clon = (box[0] + box[2]) / 2.0, (box[1] + box[3]) / 2.0
        if shapes and not polygon_contains_any(clat, clon, shapes):
            continue  # bbox overlap from a neighbouring district
        tslug = slugify(name) or f'taluka_{rel_id}'
        base_slug, n = tslug, 2
        while tslug in used_slugs:
            tslug = f'{base_slug}_{n}'
            n += 1
        used_slugs.add(tslug)
        h_km, w_km = bbox_size_km(box)
        talukas.append({
            'name': name,
            'slug': tslug,
            'bbox': f'{box[0]:.6f},{box[1]:.6f},{box[2]:.6f},{box[3]:.6f}',
            'size_km': f'{h_km:.0f} x {w_km:.0f}',
            'display': tags.get('name:en') or name,
            'osm_type': 'relation',
            'osm_id': rel_id,
            'admin_level': tags.get('admin_level'),
        })
    talukas.sort(key=lambda t: t['name'].lower())
    return talukas


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--only', default='',
                        help='comma-separated district slugs (default: all 31)')
    parser.add_argument('--admin-level', type=int, default=6,
                        help='OSM admin level for talukas (default 6; '
                             'Karnataka districts are level 5)')
    args = parser.parse_args()

    if not PLAN_FILE.exists():
        raise SystemExit(f'missing {PLAN_FILE}; run fetch_karnataka_districts.py first')
    plan = json.loads(PLAN_FILE.read_text(encoding='utf-8'))
    only = {s.strip().lower().replace(' ', '_') for s in args.only.split(',') if s.strip()}
    selected = [d for d in plan['districts'] if not only or d['slug'] in only]
    if not selected:
        print('No districts matched --only.')
        sys.exit(1)

    TALUKA_DIR.mkdir(parents=True, exist_ok=True)
    failures = []
    for index, record in enumerate(selected, 1):
        slug = record['slug']
        print(f'\n[{index}/{len(selected)}] {record["name"]} ({slug}) ...', flush=True)
        try:
            talukas = fetch_district(record, args.admin_level)
        except Exception as exc:
            print(f'  [FAIL] {exc}')
            failures.append(slug)
            continue
        if not talukas:
            print('  [WARN] no talukas found (admin_level '
                  f'{args.admin_level}); file not written')
            failures.append(slug)
            continue
        boxes = [list(map(float, t['bbox'].split(','))) for t in talukas]
        union = (min(b[0] for b in boxes), min(b[1] for b in boxes),
                 max(b[2] for b in boxes), max(b[3] for b in boxes))
        dist_bbox = record['bbox']
        drift = max(abs(union[0] - dist_bbox[0]), abs(union[1] - dist_bbox[1]),
                    abs(union[2] - dist_bbox[2]), abs(union[3] - dist_bbox[3]))
        out = {
            'district': record['name'],
            'state': 'Karnataka',
            'generated': datetime.now(timezone.utc).isoformat(timespec='seconds'),
            'talukas': talukas,
        }
        path = TALUKA_DIR / f'{slug}.json'
        path.write_text(json.dumps(out, indent=2, ensure_ascii=False), encoding='utf-8')
        names = ', '.join(t['name'] for t in talukas)
        print(f'  {len(talukas)} talukas -> {path.name} '
              f'(union bbox drift vs district: {drift:.3f} deg)')
        print(f'  {names}')

    if failures:
        print(f'\n[WARN] no talukas for: {", ".join(failures)}')


if __name__ == '__main__':
    main()
