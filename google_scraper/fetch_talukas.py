# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Fetch taluka bounding boxes from Nominatim for a district.

The normal (district-clipping) scrape method needs one bbox per taluka plus the
district polygon for clipping. This script fills in the bboxes.

Writes maharashtra/talukas/<district_slug>.json:

    {
      "district": "Kolhapur",
      "state": "Maharashtra",
      "generated": "...",
      "talukas": [
        {"name": "Karvir", "slug": "karvir",
         "bbox": "16.60,74.10,17.05,74.45",
         "size_km": "50 x 39", "display": "...",
         "osm_type": "relation", "osm_id": 123, "query": "..."}
      ]
    }

Nominatim policy: one request per second, so 12 talukas take ~20 s.

Usage:
    python fetch_talukas.py --district Kolhapur
    python fetch_talukas.py --district Kolhapur --force
"""

from __future__ import annotations

import argparse
import json
import sys
import time
import urllib.parse
import urllib.request
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parent
OUT_DIR = ROOT / 'maharashtra' / 'talukas'
NOMINATIM = 'https://nominatim.openstreetmap.org/search'
USER_AGENT = ('MaharashtraMobileShopMapper/1.0 '
              '(local research; boundaries cached locally)')

# Talukas per district, with the spellings Nominatim usually knows.
TALUKAS: dict[str, list[tuple[str, list[str]]]] = {
    'Kolhapur': [
        ('Karvir', ['Karvir', 'Karveer']),
        ('Kagal', ['Kagal']),
        ('Bhudargad', ['Bhudargad', 'Budargad']),
        ('Ajara', ['Ajra', 'Ajara']),
        ('Chandgad', ['Chandgad']),
        ('Gadhinglaj', ['Gadhinglaj', 'Gadhinglaj Taluka']),
        ('Hatkanangle', ['Hatkanangle', 'Hatkanangale']),
        ('Shirol', ['Shirol']),
        ('Panhala', ['Panhala']),
        ('Radhanagari', ['Radhanagari']),
        ('Shahuwadi', ['Shahuwadi']),
        ('Bavda', ['Gaganbavda', 'Gaganbawada', 'Bavda']),
    ],
    'Sangli': [
        ('Miraj', ['Miraj', 'Miraj Taluka']),
        ('Tasgaon', ['Tasgaon', 'Tasgaon Taluka']),
        ('Khanapur', ['Khanapur', 'Khanapur Taluka']),
        ('Atpadi', ['Atpadi']),
        ('Jat', ['Jat', 'Jat Taluka']),
        ('Kavathe Mahankal', ['Kavathe Mahankal', 'Kavathemahankal',
                              'Kavathe-Mahankal']),
        ('Kadegaon', ['Kadegaon']),
        ('Palus', ['Palus', 'Palus Taluka']),
        ('Shirala', ['Shirala']),
        ('Walwa', ['Walwa', 'Walva', 'Walwa Taluka']),
    ],
    'Solapur': [
        ('Pandharpur', ['Pandharpur']),
        ('Malshiras', ['Malshiras']),
        ('Sangola', ['Sangola']),
        ('Akkalkot', ['Akkalkot']),
        ('Madha', ['Madha']),
        ('Mohol', ['Mohol']),
        ('Karmala', ['Karmala']),
        ('Mangalwedha', ['Mangalvedhe', 'Mangalwedha']),
        ('Barshi', ['Barshi']),
        ('North Solapur', ['North Solapur', 'Solapur North']),
        ('South Solapur', ['South Solapur', 'Solapur South']),
    ],
    'Satara': [
        ('Satara', ['Satara', 'Satara Taluka']),
        ('Karad', ['Karad', 'Karad Taluka']),
        ('Wai', ['Wai', 'Wai Taluka']),
        ('Mahabaleshwar', ['Mahabaleshwar', 'Mahabaleshwar Taluka']),
        ('Phaltan', ['Phaltan', 'Phaltan Taluka']),
        ('Man', ['Man', 'Maan', 'Man Taluka', 'Dahiwadi']),
        ('Khatav', ['Khatav', 'Khatav Taluka', 'Vaduj']),
        ('Koregaon', ['Koregaon', 'Koregaon Taluka']),
        ('Patan', ['Patan', 'Patan Taluka']),
        ('Jaoli', ['Jaoli', 'Jawali', 'Jaoli Taluka', 'Medha']),
        ('Khandala', ['Khandala', 'Khandala Taluka']),
    ],
    'Pune': [
        ('Pune City', ['Pune City Subdistrict', 'Pune City', 'Pune City Taluka', 'Pune']),
        ('Haveli', ['Haveli', 'Haveli Taluka']),
        ('Maval', ['Maval', 'Mawal', 'Maval Taluka']),
        ('Mulshi', ['Mulshi', 'Mulshi Taluka']),
        ('Khed', ['Khed', 'Khed Taluka', 'Rajgurunagar']),
        ('Ambegaon', ['Ambegaon', 'Ambegaon Taluka']),
        ('Junnar', ['Junnar', 'Junnar Taluka']),
        ('Shirur', ['Shirur', 'Shirur Taluka']),
        ('Daund', ['Daund', 'Daund Taluka']),
        ('Indapur', ['Indapur', 'Indapur Taluka']),
        ('Baramati', ['Baramati', 'Baramati Taluka']),
        ('Purandar', ['Purandar', 'Purandhar', 'Purandar Taluka']),
        ('Bhor', ['Bhor', 'Bhor Taluka']),
        ('Velhe', ['Velhe', 'Velhe Taluka', 'Rajgad']),
    ],
    'Nashik': [
        ('Nashik', ['Nashik Subdistrict', 'Nashik Taluka', 'Nashik']),
        ('Igatpuri', ['Igatpuri Subdistrict', 'Igatpuri Taluka', 'Igatpuri']),
        ('Trimbakeshwar', ['Trimbakeshwar Subdistrict', 'Trimbakeshwar Taluka',
                           'Trimbak Taluka', 'Trimbak']),
        ('Dindori', ['Dindori Taluka', 'Dindori']),
        ('Peth', ['Peth Taluka', 'Peint Taluka', 'Peint', 'Peth']),
        ('Kalwan', ['Kalwan Taluka', 'Kalwan']),
        ('Surgana', ['Surgana Taluka', 'Surgana']),
        ('Chandwad', ['Chandwad Taluka', 'Chandwad']),
        ('Deola', ['Deola Taluka', 'Deola']),
        ('Baglan', ['Baglan Taluka', 'Satana Taluka', 'Baglan', 'Satana']),
        ('Malegaon', ['Malegaon Taluka', 'Malegaon']),
        ('Nandgaon', ['Nandgaon Taluka', 'Nandgaon']),
        ('Yeola', ['Yeola Taluka', 'Yeola', 'Yevla']),
        ('Niphad', ['Niphad Taluka', 'Niphad']),
        ('Sinnar', ['Sinnar Taluka', 'Sinnar']),
    ],
}


def slugify(text: str) -> str:
    return '_'.join(text.lower().replace('-', ' ').split())


def fetch(query: str, retries: int = 3) -> list[dict]:
    params = urllib.parse.urlencode({
        'q': query,
        'format': 'json',
        'limit': 8,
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


def bbox_km(bbox: tuple[float, float, float, float]) -> tuple[float, float]:
    lat1, lon1, lat2, lon2 = bbox
    height = abs(lat2 - lat1) * 110.57
    width = abs(lon2 - lon1) * 111.32 * abs(__import__('math').cos(
        __import__('math').radians((lat1 + lat2) / 2)))
    return height, width


def pick(results: list[dict], district: str) -> dict | None:
    """Pick the administrative boundary whose box looks like a taluka."""
    best = None
    for item in results:
        display = (item.get('display_name') or '')
        if district.lower() not in display.lower():
            continue
        box = item.get('boundingbox')
        if not box or len(box) != 4:
            continue
        try:
            south, north, west, east = (float(v) for v in box)
        except ValueError:
            continue
        height, width = bbox_km((south, west, north, east))
        # Talukas run from ~15 km (city talukas) to ~90 km across.
        if not (8 <= height <= 150 and 8 <= width <= 150):
            continue
        is_admin = (item.get('class') == 'boundary'
                    and item.get('type') == 'administrative')
        score = (is_admin, height * width)
        if best is None or score > best[0]:
            best = (score, item, (south, west, north, east))
    if best is None:
        return None
    _, item, box = best
    return {'item': item, 'bbox': box}


def build(district: str, state: str, force: bool) -> dict | None:
    slug = slugify(district)
    out_file = OUT_DIR / f'{slug}.json'
    if out_file.exists() and not force:
        print(f'[skip] {out_file} already exists (use --force to refetch)')
        return json.loads(out_file.read_text(encoding='utf-8'))

    entries = TALUKAS.get(district)
    if not entries:
        print(f'[fail] no taluka list configured for {district!r}. '
              f'Add it to TALUKAS in this script.')
        return None

    talukas = []
    for index, (name, aliases) in enumerate(entries, 1):
        print(f'[{index}/{len(entries)}] {name}')
        found = None
        for alias in aliases:
            query = f'{alias}, {district}, {state}, India'
            try:
                results = fetch(query)
            except Exception as exc:
                print(f'  error: {exc}')
                results = []
            picked = pick(results, district)
            if picked:
                found = (alias, query, picked)
                break
            time.sleep(1.2)
        if not found:
            print(f'  [FAIL] no taluka boundary found for {name}')
            continue
        alias, query, picked = found
        item = picked['item']
        south, west, north, east = picked['bbox']
        height, width = bbox_km(picked['bbox'])
        talukas.append({
            'name': name,
            'slug': slugify(name),
            'bbox': f'{south:.6f},{west:.6f},{north:.6f},{east:.6f}',
            'size_km': f'{height:.0f} x {width:.0f}',
            'display': item.get('display_name'),
            'osm_type': item.get('osm_type'),
            'osm_id': item.get('osm_id'),
            'query': query,
        })
        print(f'  ok: {talukas[-1]["bbox"]}  ({talukas[-1]["size_km"]} km)')
        time.sleep(1.2)

    if not talukas:
        print('[fail] nothing fetched')
        return None

    data = {
        'district': district,
        'state': state,
        'generated': datetime.now(timezone.utc).isoformat(timespec='seconds'),
        'source': 'OpenStreetMap via Nominatim',
        'talukas': talukas,
    }
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    out_file.write_text(json.dumps(data, indent=2, ensure_ascii=False),
                        encoding='utf-8')
    print(f'\nWrote {out_file}  ({len(talukas)}/{len(entries)} talukas)')
    return data


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument('--district', default='Kolhapur')
    ap.add_argument('--state', default='Maharashtra')
    ap.add_argument('--force', action='store_true')
    args = ap.parse_args()

    if args.district not in TALUKAS:
        print(f'Known districts: {", ".join(sorted(TALUKAS))}')
    data = build(args.district, args.state, args.force)
    return 0 if data else 1


if __name__ == '__main__':
    raise SystemExit(main())
