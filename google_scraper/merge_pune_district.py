# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///

"""Merge every Pune-district taluka workbook into one clean master.

The taluka runs were clipped to the district polygon, so the same shop shows up
in several neighbouring talukas. This script:

  * reads the `shops` sheet of every `<taluka>_mobile_all.xlsx`
  * deduplicates on the Google place id in the Maps URL (fallback: normalised
    title + street + city)
  * keeps the richest copy of each shop and fills blanks from the copies
  * records the talukas a shop was found in (`taluka`, `foundIn`, `sourceCount`)
  * drops rows whose name is clearly another trade (hardware, kirana, furniture,
    tyre, computer, ...) unless the name also says mobile/phone
  * flags generic "Electronics store" rows with no phone word in the name for a
    quick manual look instead of silently counting them

Outputs two workbooks next to each other:

    pune_district_master_all.xlsx     deduplicated, no relevance filtering
    pune_district_master_clean.xlsx   junk removed, plus review/city sheets

Usage:
    python merge_pune_district.py
    python merge_pune_district.py --dir pune_talukas_20261203 \
        --out-dir "pune final excel"
"""

from __future__ import annotations

import argparse
import re
from collections import Counter, OrderedDict
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
DEFAULT_DIR = ROOT / 'pune_talukas_20261203'
DEFAULT_OUT_DIR = ROOT / 'pune final excel'
SUFFIX = '_mobile_all.xlsx'

# Pune City taluka bbox from maharashtra/talukas/pune.json (lat_min, lng_min,
# lat_max, lng_max). The city was not scraped on its own; its shops sit inside
# the Haveli run. This box lets us pull them back out for a city view.
PUNE_CITY_BBOX = (18.429497, 73.749847, 18.620870, 74.020214)

STD_COLS = [
    'title', 'totalScore', 'reviewsCount', 'street', 'city', 'state',
    'countryCode', 'website', 'phone',
] + [f'categories/{i}' for i in range(11)] + [
    'url', 'categoryName', 'latitude', 'longitude',
]
EXTRA_COLS = ['primaryTaluka', 'chainStore', 'foundIn', 'sourceCount']

FIELDS_FOR_RICHNESS = (
    'phone', 'website', 'street', 'url', 'totalScore', 'reviewsCount',
    'categoryName', 'latitude', 'longitude',
)

PID_HEX = re.compile(r'!1s(0x[0-9a-fA-F]+:0x[0-9a-fA-F]+)')
PID_B64 = re.compile(r'!19s(ChIJ[A-Za-z0-9_\-]+)')
CID = re.compile(r'[?&]cid=(\d+)')

CHAIN_FILL = 'C6EFCE'
NO_PHONE_FILL = 'FFEB9C'
HEADER_FILL = 'DDDDDD'
FLAG_FILL = 'FFF2CC'

CORE_CATEGORIES = {
    'Cell phone store', 'Mobile phone repair shop', 'Cell phone accessory store',
    'Phone repair service', 'Cell phone charging station',
    'Telecommunications service provider',
}
ELEC_CATEGORIES = {
    'Electronics store', 'Electronics repair shop', 'Electronics wholesaler',
    'Electronics Accessories Wholesaler', 'Electronics Company',
    'Electrical & Electronics Stores',
}

# Words that mean the business is another trade entirely. Only used when the
# name has no phone signal at all.
JUNK_NAME_TERMS = [
    'furniture', 'hardware', 'solar', 'battery', 'batteries', 'tyre', 'tire',
    'car rental', 'xerox', 'photocopy', 'kirana', 'general store', 'welding',
    'machin', 'agro', 'fruit', 'music system', 'light house', 'plumbing',
    'paint', 'tiles', 'cement', 'computer', 'laptop', 'mobile home', 'caterer',
    'borewell', 'pump', 'auto parts', 'garage', 'salon', 'bakery', 'medical',
    'pharmacy', 'cloth', 'garment', 'tailor', 'grocery', 'supermarket', 'hotel',
    'restaurant', 'travel', 'insurance', 'bank',
    'bhaji', 'mandai', 'oil mill', 'scale', 'substation', 'spring',
    'engg', 'alignment', 'watch',
]
PHONE_SIGNALS = [
    'mobile', 'mobail', 'mob', 'cell', 'phone', 'telecom', 'smartphone',
    'recharge', 'sim', 'digital',
]
PHONE_SIGNALS_DEVANAGARI = ('मोबाईल', 'मोबाइल', 'मोबाईल्स', 'फोन', 'सेल')


def display_name(slug: str) -> str:
    return ' '.join(part.capitalize() for part in slug.split('_'))


def norm(value) -> str:
    return re.sub(r'[^\w]+', ' ', str(value or '').strip().lower()).strip()


def place_id(row: dict) -> str | None:
    url = str(row.get('url') or '')
    m = PID_HEX.search(url) or PID_B64.search(url)
    if m:
        return m.group(1).lower()
    m = CID.search(url)
    if m:
        return 'cid:' + m.group(1)
    return None


def read_sheet(path: Path, sheet: str = 'shops') -> list[dict]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet not in wb.sheetnames:
            return []
        ws = wb[sheet]
        rows = ws.iter_rows(values_only=True)
        try:
            header = next(rows)
        except StopIteration:
            return []
        cols = [str(c or '').strip() for c in header]
        if 'title' not in cols:
            return []
        out = []
        for values in rows:
            if not values or all(v is None or str(v).strip() == '' for v in values):
                continue
            out.append({c: values[i] if i < len(values) else None
                        for i, c in enumerate(cols)})
        return out
    finally:
        wb.close()


def richness(row: dict) -> int:
    return sum(1 for f in FIELDS_FOR_RICHNESS if str(row.get(f) or '').strip())


def is_chain(title) -> bool:
    text = str(title or '').lower()
    return any(name in text for name in (
        'phonewale', 'phone wale', 'croma', 'reliance digital', 'vijay sales',
        'poorvika', 'sangeetha', 'lot mobile', 'mobile store', 'myg',
        'the mobile store', 'univercell', 'bajaj electronics',
    ))


def merge(rows: list[dict]) -> tuple[list[dict], list[dict]]:
    groups: 'OrderedDict[str, list[dict]]' = OrderedDict()
    for r in rows:
        pid = r.get('_pid')
        key = pid or 'text:' + '|'.join((
            norm(r.get('title')), norm(r.get('street')), norm(r.get('city'))))
        groups.setdefault(key, []).append(r)

    shops: list[dict] = []
    dupes: list[dict] = []
    for _key, group in groups.items():
        group.sort(key=richness, reverse=True)
        base = dict(group[0])
        sources: list[str] = []
        for row in group:
            src = row['_source']
            if src not in sources:
                sources.append(src)
            for field in STD_COLS:
                if str(base.get(field) or '').strip() == '' and \
                        str(row.get(field) or '').strip() != '':
                    base[field] = row[field]
        base['primaryTaluka'] = base.get('_source') or sources[0]
        base['foundIn'] = '; '.join(sources)
        base['sourceCount'] = len(sources)
        base['chainStore'] = 'Yes' if is_chain(base.get('title')) else ''
        shops.append(base)

        for row in group[1:]:
            d = dict(row)
            d['duplicateOf'] = base.get('title')
            d['keptIn'] = base['foundIn']
            dupes.append(d)
    return shops, dupes


def words(text: str) -> set[str]:
    return set(re.findall(r'[a-z]+', text.lower()))


def has_phone_signal(title: str) -> bool:
    if any(sig in title for sig in PHONE_SIGNALS_DEVANAGARI):
        return True
    ws = words(title)
    return any(w.startswith(sig) for w in ws for sig in PHONE_SIGNALS)


def junk_hits(title: str) -> list[str]:
    low = title.lower()
    ws = words(title)
    hits = []
    for term in JUNK_NAME_TERMS:
        if ' ' in term:
            if term in low:
                hits.append(term)
        elif any(w.startswith(term) for w in ws):
            hits.append(term)
    return hits


def classify(shop: dict) -> tuple[str, str]:
    """Return (bucket, reason) where bucket is keep / review / junk."""
    title = str(shop.get('title') or '')
    category = str(shop.get('categoryName') or '').strip()
    phone = has_phone_signal(title)
    hits = junk_hits(title) if not phone else []

    if hits:
        return 'junk', ', '.join(hits)
    if category in CORE_CATEGORIES:
        return 'keep', 'core'
    if category in ELEC_CATEGORIES:
        if phone:
            return 'keep', 'electronics'
        return 'review', 'electronics category, no phone word in name'
    return 'keep', 'other'


def in_pune_city(shop: dict) -> bool:
    try:
        lat = float(shop.get('latitude'))
        lng = float(shop.get('longitude'))
    except (TypeError, ValueError):
        return False
    lat_min, lng_min, lat_max, lng_max = PUNE_CITY_BBOX
    return lat_min <= lat <= lat_max and lng_min <= lng <= lng_max


def write_sheet(ws, cols: list[str], rows: list[dict], widths: dict,
                chain_style: bool = True) -> None:
    ws.append(cols)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
        cell.alignment = Alignment(horizontal='center')
    phone_idx = cols.index('phone') if 'phone' in cols else None
    for r in rows:
        ws.append([r.get(c, '') for c in cols])
        row_num = ws.max_row
        if not chain_style or phone_idx is None:
            continue
        if str(r.get('chainStore') or '').strip().lower() == 'yes':
            for idx in range(len(cols)):
                ws.cell(row=row_num, column=idx + 1).fill = \
                    PatternFill('solid', start_color=CHAIN_FILL)
        if not str(r.get('phone') or '').strip():
            ws.cell(row=row_num, column=phone_idx + 1).fill = \
                PatternFill('solid', start_color=NO_PHONE_FILL)
    for idx, name in enumerate(cols, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = widths.get(name, 16)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument('--dir', type=Path, default=DEFAULT_DIR,
                    help='folder with <taluka>_mobile_all.xlsx files')
    ap.add_argument('--out-dir', type=Path, default=DEFAULT_OUT_DIR)
    args = ap.parse_args()

    base = args.dir.resolve()
    sources = []
    for path in sorted(base.glob(f'*{SUFFIX}')):
        slug = path.name[:-len(SUFFIX)]
        sources.append((display_name(slug), path))
    if not sources:
        raise SystemExit(f'no *{SUFFIX} inputs in {base}')

    rows: list[dict] = []
    per_source: dict[str, dict] = {}
    for name, path in sources:
        sheet_rows = read_sheet(path)
        ids = set()
        for r in sheet_rows:
            pid = place_id(r) or 'url:' + str(r.get('url') or '')
            ids.add(pid)
            r['_pid'] = pid
            r['_source'] = name
            rows.append(r)
        per_source[name] = {'file': path.name, 'rows': len(sheet_rows),
                            'unique': len(ids), 'ids': ids}
        print(f'{name:12s} rows={len(sheet_rows):4d} unique={len(ids):4d}')

    shops, dupes = merge(rows)
    print(f'\nmerged: {len(rows)} rows -> {len(shops)} unique shops '
          f'({len(dupes)} duplicate copies dropped)')

    pid_count = Counter()
    for info in per_source.values():
        for pid in info['ids']:
            pid_count[pid] += 1

    widths = {
        'title': 38, 'totalScore': 10, 'reviewsCount': 12, 'street': 34,
        'city': 18, 'state': 16, 'countryCode': 11, 'website': 32,
        'phone': 18, 'url': 40, 'categoryName': 26, 'latitude': 12,
        'longitude': 12, 'primaryTaluka': 18, 'chainStore': 11, 'foundIn': 44,
        'sourceCount': 12, 'relevance': 12, 'junkReason': 24,
        'reviewReason': 32,
    }

    # ---------------------------------------------------------------- all file
    all_cols = STD_COLS + EXTRA_COLS
    wb = Workbook()
    write_sheet(wb.active, all_cols, shops, widths)
    wb.active.title = 'shops'

    write_sheet(wb.create_sheet('duplicates'),
                STD_COLS + ['foundIn', 'duplicateOf', 'keptIn'], dupes, widths,
                chain_style=False)

    summary = wb.create_sheet('summary')
    summary.append([f'{base.name} - Pune district merge'])
    summary['A1'].font = Font(bold=True, size=14)
    summary.append(['generated', datetime.now().strftime('%Y-%m-%d %H:%M:%S')])
    summary.append(['source folder', str(base)])
    summary.append([])
    summary.append(['taluka', 'file', 'shops rows', 'distinct places',
                    'also in other talukas', 'only in this taluka'])
    for cell in summary[summary.max_row]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
    for name, info in per_source.items():
        ids = info['ids']
        shared = sum(1 for p in ids if pid_count[p] > 1)
        summary.append([name, info['file'], info['rows'], len(ids), shared,
                        len(ids) - shared])
    summary.append([])
    summary.append(['metric', 'value'])
    for cell in summary[summary.max_row]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
    summary.append(['taluka workbooks', len(sources)])
    summary.append(['rows across inputs', len(rows)])
    summary.append(['unique shops (merged)', len(shops)])
    summary.append(['duplicate copies dropped', len(dupes)])
    summary.append(['shops in 2+ talukas',
                    sum(1 for s in shops if int(s.get('sourceCount') or 0) > 1)])
    summary.append(['NOTE: Pune City taluka was not scraped separately; '
                    'its shops are inside the Haveli run'])
    dist = Counter(int(s.get('sourceCount') or 0) for s in shops)
    summary.append([])
    summary.append(['shops found in N talukas', 'shops'])
    for cell in summary[summary.max_row]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
    for k in sorted(dist):
        summary.append([k, dist[k]])
    for col, width in zip('ABCDEF', [20, 40, 12, 16, 22, 20]):
        summary.column_dimensions[col].width = width

    args.out_dir.mkdir(parents=True, exist_ok=True)
    all_path = args.out_dir / 'pune_district_master_all.xlsx'
    wb.save(all_path)
    print(f'saved {all_path}')

    # -------------------------------------------------------------- clean file
    kept: list[dict] = []
    junk: list[dict] = []
    review: list[dict] = []
    for shop in shops:
        bucket, reason = classify(shop)
        if bucket == 'junk':
            d = dict(shop)
            d['junkReason'] = reason
            junk.append(d)
        elif bucket == 'review':
            # Not junk, just an electronics shop with no phone word in the
            # name. Keep it in the main sheet but flag it for a quick look.
            d = dict(shop)
            d['relevance'] = 'review'
            d['reviewReason'] = reason
            review.append(d)
            kept.append(d)
        else:
            d = dict(shop)
            d['relevance'] = reason
            kept.append(d)

    clean_cols = all_cols + ['relevance']
    wb = Workbook()
    write_sheet(wb.active, clean_cols, kept, widths)
    wb.active.title = 'shops'

    write_sheet(wb.create_sheet('duplicates'),
                STD_COLS + ['foundIn', 'duplicateOf', 'keptIn'], dupes, widths,
                chain_style=False)
    write_sheet(wb.create_sheet('junk_removed'),
                clean_cols + ['junkReason'], junk, widths, chain_style=False)
    write_sheet(wb.create_sheet('review'),
                clean_cols + ['reviewReason'], review, widths, chain_style=False)

    city = [dict(s) for s in kept if in_pune_city(s)]
    write_sheet(wb.create_sheet('pune_city_area'), clean_cols, city, widths,
                chain_style=False)

    summary = wb.create_sheet('summary')
    summary.append(['Pune district - clean mobile-shop master'])
    summary['A1'].font = Font(bold=True, size=14)
    summary.append(['generated', datetime.now().strftime('%Y-%m-%d %H:%M:%S')])
    summary.append([])

    def head(values):
        summary.append(values)
        for cell in summary[summary.max_row]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill('solid', start_color=HEADER_FILL)

    head(['metric', 'shops'])
    summary.append(['rows across taluka inputs', len(rows)])
    summary.append(['unique shops after de-duplication', len(shops)])
    summary.append(['junk removed', len(junk)])
    summary.append(['clean shops (junk removed, main sheet)', len(kept)])
    summary.append(['  core mobile categories',
                    sum(1 for r in kept if r['relevance'] == 'core')])
    summary.append(['  electronics category, name mentions phone',
                    sum(1 for r in kept if r['relevance'] == 'electronics')])
    summary.append(['  other category',
                    sum(1 for r in kept if r['relevance'] == 'other')])
    summary.append(['  flagged for review (still counted)',
                    len(review)])
    summary.append(['pune city area (inside Pune City bbox)', len(city)])

    summary.append([])
    head(['taluka', 'primary taluka count',
          'shops found in taluka (incl. shared)'])
    primary_c = Counter(str(r.get('primaryTaluka') or '') for r in kept)
    found_c = Counter()
    for r in kept:
        for t in str(r.get('foundIn') or '').split('; '):
            if t:
                found_c[t] += 1
    for name, _path in sources:
        summary.append([name, primary_c.get(name, 0), found_c.get(name, 0)])
    summary.append(['NOTE: talukas overlap at their borders, so the right '
                    'column adds up to more than the district total']) 

    summary.append([])
    head(['category', 'clean shops'])
    cat_c = Counter(str(r.get('categoryName') or '') for r in kept)
    for cat, n in cat_c.most_common():
        summary.append([cat, n])

    summary.append([])
    head(['junk word matched', 'rows'])
    reason_c = Counter()
    for r in junk:
        for term in str(r['junkReason']).split(', '):
            reason_c[term] += 1
    for term, n in reason_c.most_common():
        summary.append([term, n])

    for col, width in zip('ABC', [52, 14, 14]):
        summary.column_dimensions[col].width = width

    city_path = args.out_dir / 'pune_city_area.xlsx'
    city_wb = Workbook()
    write_sheet(city_wb.active, clean_cols, city, widths)
    city_wb.active.title = 'shops'
    cs = city_wb.create_sheet('summary')
    cs.append(['Pune City area - shops inside the Pune City taluka bbox'])
    cs['A1'].font = Font(bold=True, size=14)
    cs.append(['generated', datetime.now().strftime('%Y-%m-%d %H:%M:%S')])
    cs.append(['note', 'Pune City taluka was not scraped separately; these '
                       'shops come from the Haveli/Khed runs'])
    cs.append(['bbox', ', '.join(str(v) for v in PUNE_CITY_BBOX)])
    cs.append([])
    cs.append(['shops', len(city)])
    cs.append(['  core', sum(1 for r in city if r['relevance'] == 'core')])
    cs.append(['  electronics with phone word',
               sum(1 for r in city if r['relevance'] == 'electronics')])
    cs.append(['  flagged for review',
               sum(1 for r in city if r['relevance'] == 'review')])
    for col, width in zip('AB', [20, 70]):
        cs.column_dimensions[col].width = width
    city_wb.save(city_path)
    print(f'saved {city_path}')

    clean_path = args.out_dir / 'pune_district_master_clean.xlsx'
    wb.save(clean_path)
    print(f'saved {clean_path}')
    print(f'unique={len(shops)} kept={len(kept)} junk={len(junk)} '
          f'review={len(review)} pune_city_area={len(city)}')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
