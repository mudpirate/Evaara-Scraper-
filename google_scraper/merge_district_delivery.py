# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl"]
# ///
"""Merge, rescue and clean a district's scraper outputs for delivery.

This is the reusable replacement for the one-off Solapur/Nandurbar merge
scripts. It is deliberately conservative about completeness:

  * reads every `<unit>_mobile_all.xlsx` final workbook in a run folder
  * also reads `<unit>_mobile_all_partial.xlsx` (raw crash checkpoints) and
    `<unit>_mobile_all.prev.xlsx` (kept copies from a forced re-run)
  * reads city-rescrape / taluka supplement workbooks and their `filtered_out`
  * deduplicates on the Google place ID, keeps the richest copy and fills
    blank fields from the other copies
  * rescues rows whose `categoryName` is blank/corrupt (None, `\\ue52e\\nDirections`,
    `Overview`, `Store`, ...) when the title is clearly a mobile/phone shop
  * keeps mobile-relevant `review` rows (major multi-brand chains and
    electronics stores with no phone word in the name) in the client-facing
    `shops` sheet, flagged with `relevance = review`
  * resolves `taluka` from `maharashtra/polygons/<district>_talukas` when that
    directory exists, and drops coordinates outside the district polygon
  * writes an audit-friendly workbook: shops / duplicates / rescued /
    review / filtered_out / outside_district / summary

Usage:
    python merge_district_delivery.py --district nandurbar \
        --run-dir nandurbar_strips_20261205 \
        --supplement nandurbar_city_rescrape.xlsx \
        --extra nandurbar_mobile_clean.xlsx nandurbar_mobile_all_rescued.xlsx \
        --out nandurbar_mobile_all.xlsx \
        --clean-out nandurbar_mobile_clean.xlsx

    # Any district run, auto-discovering the newest run folder:
    python merge_district_delivery.py --district pune \
        --out pune_mobile_all.xlsx --clean-out pune_mobile_clean.xlsx
"""

from __future__ import annotations

import argparse
import json
import re
import unicodedata
from collections import Counter, OrderedDict
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

import grid

ROOT = Path(__file__).resolve().parent
POLY_DIR = ROOT / 'maharashtra' / 'polygons'
STATE_DIRS = ('maharashtra', 'goa', 'karnataka')
# Alternate district names accepted by --district (Karnataka renames).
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
RUN_SUFFIX = '_mobile_all'
PARTIAL_SUFFIX = '_mobile_all_partial'
PREV_SUFFIX = '_mobile_all.prev'

STD_COLS = [
    'title', 'totalScore', 'reviewsCount', 'street', 'city', 'state',
    'countryCode', 'website', 'phone',
] + [f'categories/{i}' for i in range(11)] + [
    'url', 'categoryName', 'latitude', 'longitude',
]
EXTRA_COLS = [
    'chainStore', 'taluka', 'foundIn', 'sourceCount', 'relevance',
    'reviewReason', 'rescuedFrom',
]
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
RESCUE_FILL = 'DDEBF7'

# --- classification ------------------------------------------------------
# Mobile/phone categories that are core to the client deliverable.
CORE_CATEGORY_TERMS = (
    'cell phone', 'cellphone', 'cell-phone',
    'mobile phone', 'mobile store', 'mobile shop', 'mobile accessory',
    'mobile accessories', 'phone store', 'phone shop', 'phone accessory',
    'phone accessories', 'phone repair', 'mobile repair', 'smartphone',
    'telecommunication', 'telecommunications', 'telecom service',
    'telephone company', 'cell phone repair', 'phone service',
    'mobile phone repair',
)
# Electronics/appliance categories: kept, but without a phone word in the
# title they are flagged for review instead of being silently hidden.
ELEC_CATEGORY_TERMS = (
    'electronic store', 'electronics store', 'electrical & electronics',
    'electronics repair', 'electronic repair', 'electronics wholesaler',
    'electronic wholesaler', 'electronics accessor', 'electronic accessor',
    'electronics company', 'electronic company', 'appliance store',
    'home appliance store', 'computer store', 'computer accessor',
    'computer repair', 'electronics hire', 'electrical store',
)
# Categories that are clearly another trade. Only used when the title itself
# carries no phone signal.
JUNK_CATEGORY_TERMS = (
    'insur', 'waterwork', 'water work', 'water utility', 'water supply',
    'plumb', 'restaurant', 'cafe', 'cafeteria', 'food court', 'caterer',
    'food truck', 'bank', 'atm', 'financ', 'loan', 'real estate',
    'property dealer', 'travel agency', 'mobile home', 'oldsmobile',
    'snowmobile', 'auto parts', 'car dealer', 'automobile dealer',
    'motorcycle dealer', 'atv dealer', 'atv repair', 'chauffeur',
    'taxi service', 'notary', 'attorney', 'lawyer', 'doctor', 'physician',
    'hospital', 'clinic', 'pharmac', 'school', 'college', 'tuition',
    'pet grooming', 'veterinar', 'hindu temple', 'indoor lodging',
    'photographer',
)
# Junk words in a business name. A phone signal in the title overrides these
# (a repair shop may legitimately be called "Mobile Hospital" or sit next to
# a Xerox centre), and addresses are never checked.
JUNK_NAME_TERMS = (
    'insurance', 'waterworks', 'water works', 'plumber', 'plumbing',
    'restaurant', 'cafe', 'bank', 'mobile home', 'mobile caterer',
    'oldsmobile', 'snowmobile', 'auto parts', 'car dealer',
    'furniture', 'hardware', 'solar', 'battery', 'batteries', 'tyre', 'tire',
    'car rental', 'xerox', 'photocopy', 'kirana', 'general store', 'welding',
    'machin', 'agro', 'fruit', 'music system', 'light house', 'paint',
    'tiles', 'cement', 'computer', 'laptop', 'borewell', 'pump', 'garage',
    'salon', 'bakery', 'medical', 'pharmacy', 'cloth', 'garment', 'tailor',
    'grocery', 'supermarket', 'hotel', 'travel', 'bhaji', 'mandai',
    'oil mill', 'substation', 'spring', 'engg', 'alignment', 'watch',
)
PHONE_SIGNAL_WORDS = (
    'mobile', 'mobail', 'moble', 'moblie', 'mob', 'cell',
    'phone', 'fone', 'telecom', 'telcom', 'telecommunication',
    'smartphone', 'recharge',
)
PHONE_SIGNAL_DEVANAGARI = ('मोबाईल', 'मोबाइल', 'मोबाईल्स', 'फोन', 'सेल')
# A generic "mobile" in a name can be a street ("Mobile Avenue Insurance")
# or an auto trade ("Auto Mobile"). These phrases are unambiguous phone-shop
# signals that may still override a junk-looking category or name.
STRONG_PHONE_PHRASES = (
    'mobile shop', 'mobile store', 'mobile repairing', 'mobile repair',
    'mobile service', 'mobile accessor', 'mobile world', 'mobile zone',
    'mobile hub', 'mobile point', 'mobile centre', 'mobile center',
    'mobile gallery', 'mobile mall', 'mobiles', 'cell phone', 'phone shop',
    'phone store', 'phone repair', 'phone accessor', 'telecom', 'recharge',
    'smartphone', 'mobile selling', 'mobile sale',
)
PHONE_BRANDS = (
    'realme', 'vivo', 'oppo', 'oneplus', 'one plus', 'xiaomi', 'redmi',
    'samsung', 'nokia', 'motorola', 'infinix', 'tecno', 'lava', 'iqoo',
    'itel', 'nothing phone', 'pixel', 'iphone',
)
# Major mobile/electronics chains. Kept in `shops` even when Google's
# category is a generic "Electronics store" and the title has no phone word.
CHAIN_NAMES = (
    'croma', 'ivenus', 'vijay sales', 'reliance digital', 'reliance resq',
    'mi store', 'mi home', 'my jio store', 'jio store', 'jio mart',
    'sangeetha', 'poorvika', 'univercell', 'the mobile store', 'phonewale',
    'phone wale', 'lot mobile', 'bajaj electronics', 'samsung store',
    'realme smart store', 'oppo', 'vivo', 'apple store', 'authorised service',
    'authorized service',
)
RELEVANCE_PRIORITY = {
    'core': 5, 'electronics': 4, 'rescued': 3, 'review': 2, 'other': 1,
}

CATEGORY_CORRUPT = {
    '', 'none', 'null', 'directions', 'restaurants', 'overview', 'store',
    'shopping mall', 'e-commerce service', 'corporate office',
    'prepaid sim card store', 'electronics hire shop', 'photographer',
}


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


def clean_category(value) -> str:
    text = str(value or '').strip()
    # Icon-font garbage from Maps templates (\\ue52e\\nDirections), control
    # characters and format characters never belong in a category.
    text = ''.join(
        ch for ch in text
        if unicodedata.category(ch) not in ('Co', 'Cc', 'Cf')
    )
    text = re.sub(r'\s+', ' ', text).strip()
    if text.lower() in CATEGORY_CORRUPT:
        return ''
    return text


def category_is_corrupt(category: str) -> bool:
    return category.strip().lower() in CATEGORY_CORRUPT


def words(text: str) -> set[str]:
    return set(re.findall(r'[a-z]+', (text or '').lower()))


def has_phone_signal(title: str) -> bool:
    text = str(title or '')
    if any(sig in text for sig in PHONE_SIGNAL_DEVANAGARI):
        return True
    ws = words(text)
    if any(w.startswith(sig) for w in ws for sig in PHONE_SIGNAL_WORDS):
        return True
    low = text.lower()
    return any(brand in low for brand in PHONE_BRANDS)


def has_strong_phone_signal(title: str) -> bool:
    """True when the name itself unmistakably describes a phone business.

    Used to keep a real shop that happens to sit in a junk-looking Google
    category (a kirana that repairs phones) while still rejecting an insurance
    agency on "Mobile Avenue".
    """
    text = str(title or '')
    if any(sig in text for sig in PHONE_SIGNAL_DEVANAGARI):
        return True
    low = text.lower()
    if any(phrase in low for phrase in STRONG_PHONE_PHRASES):
        return True
    return any(brand in low for brand in PHONE_BRANDS)


def junk_hits(title: str) -> list[str]:
    low = str(title or '').lower()
    ws = words(title)
    hits = []
    for term in JUNK_NAME_TERMS:
        if ' ' in term:
            if term in low:
                hits.append(term)
        elif any(w.startswith(term) for w in ws):
            hits.append(term)
    return hits


def is_auto_vehicle(title: str) -> bool:
    ws = words(title)
    auto_words = {'auto', 'automobile', 'automobiles', 'car', 'cars', 'bike',
                  'bikes', 'motorcycle', 'motorcycles', 'tyre', 'tire',
                  'tractor', 'tempo', 'truck'}
    if not (ws & auto_words or any(w.startswith('auto') for w in ws)):
        return False
    # "Auto mobile shop" is ambiguous; a phone/cell/telecom signal makes it a
    # phone shop, while bare "mobile" next to auto/battery words does not.
    low = str(title or '').lower()
    strong = any(s in low for s in ('phone', 'cell', 'telecom', 'telcom',
                                    'smartphone', 'recharge', 'मोबाईल',
                                    'मोबाइल', 'फोन'))
    return not strong


def is_chain(title: str) -> bool:
    low = str(title or '').lower()
    return any(name in low for name in CHAIN_NAMES)


def category_matches(category: str, terms) -> bool:
    text = category.lower()
    ws = set(re.findall(r'[a-z]+', text))
    for term in terms:
        if ' ' in term or '-' in term:
            if term in text:
                return True
        elif any(w.startswith(term) for w in ws):
            return True
    return False


def classify(row: dict, origin_sheet: str) -> tuple[str | None, str, str]:
    """Return (relevance | None, reason, rescued_from).

    None means the row is not mobile-relevant and belongs in filtered_out.
    """
    title = str(row.get('title') or '')
    category = clean_category(row.get('categoryName') or row.get('categories/0'))
    phone = has_phone_signal(title)
    strong = has_strong_phone_signal(title)
    junk = junk_hits(title)
    auto = is_auto_vehicle(title)
    junk_category = category_matches(category, JUNK_CATEGORY_TERMS)

    # A specific Google category beats a suspicious-looking title. A shop
    # called "Shiv Hotel ..." or "Alfa Auto Mobile" can genuinely be a cell
    # phone store, and these rows existed in the previous masters.
    if category_matches(category, CORE_CATEGORY_TERMS):
        return 'core', '', ''

    if category_matches(category, ELEC_CATEGORY_TERMS):
        if phone:
            return 'electronics', '', ''
        if is_chain(title):
            return 'review', 'major mobile/electronics chain', ''
        return 'review', 'electronics category, no phone word in name', ''

    # Trust Google when it names another trade, unless the name is clearly a
    # phone business ("Dimpal kirana & mobile Repairing Store").
    if junk_category and not phone:
        return None, 'junk category: ' + (category or '(blank)'), ''
    if junk_category and junk and not strong:
        return None, 'junk name in junk category: ' + ', '.join(junk), ''
    if auto and not strong:
        return None, 'auto/vehicle name without a phone signal', ''

    if is_chain(title):
        return 'review', 'major mobile/electronics chain', ''

    if phone:
        source = origin_sheet or 'input'
        return 'rescued', 'title is mobile/phone; category missing or corrupt', source

    return None, 'no mobile category or title signal', ''


def read_sheet(path: Path, sheet: str) -> list[dict]:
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
            row = {c: values[i] if i < len(values) else None
                   for i, c in enumerate(cols) if c}
            row['categoryName'] = clean_category(
                row.get('categoryName') or row.get('categories/0'))
            out.append(row)
        return out
    finally:
        wb.close()


def richness(row: dict) -> int:
    return sum(1 for f in FIELDS_FOR_RICHNESS
               if str(row.get(f) or '').strip())


def run_units(run_dir: Path) -> dict[str, dict[str, Path]]:
    """Group a run folder's final/partial/prev workbooks by unit name."""
    units: dict[str, dict[str, Path]] = {}
    if not run_dir.is_dir():
        return units
    for path in sorted(run_dir.glob('*.xlsx')):
        name = path.name
        if name.startswith('~$'):
            continue
        if name.endswith(PARTIAL_SUFFIX + '.xlsx'):
            unit, kind = name[:-len(PARTIAL_SUFFIX + '.xlsx')], 'partial'
        elif name.endswith(PREV_SUFFIX + '.xlsx'):
            unit, kind = name[:-len(PREV_SUFFIX + '.xlsx')], 'prev'
        elif name.endswith(RUN_SUFFIX + '.xlsx'):
            unit, kind = name[:-len(RUN_SUFFIX + '.xlsx')], 'final'
        else:
            continue
        units.setdefault(unit, {})[kind] = path
    return units


def discover_run_dir(slug: str) -> Path | None:
    candidates = sorted(
        [p for p in ROOT.glob(f'{slug}_strips_*') if p.is_dir()]
        + [p for p in ROOT.glob(f'{slug}_talukas_*') if p.is_dir()],
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    return candidates[0] if candidates else None


def find_district_polygon(slug: str) -> Path | None:
    """District boundary in any state folder (maharashtra, goa, karnataka)."""
    for state_dir in STATE_DIRS:
        candidate = ROOT / state_dir / 'polygons' / f'{slug}.geojson'
        if candidate.exists():
            return candidate
    return None


def load_taluka_shapes(slug: str):
    folder = POLY_DIR / f'{slug}_talukas'
    if not folder.is_dir():
        return []
    index = folder / 'index.json'
    entries = []
    if index.exists():
        try:
            data = json.loads(index.read_text(encoding='utf-8'))
            entries = [(e['name'], folder / e['file'])
                       for e in data.get('talukas') or []]
        except (OSError, ValueError, KeyError, TypeError):
            entries = []
    if not entries:
        entries = [(p.stem.replace('_', ' ').title(), p)
                   for p in sorted(folder.glob('*.geojson'))]
    shapes = []
    for name, path in entries:
        if not path.exists():
            continue
        try:
            data = json.loads(path.read_text(encoding='utf-8'))
            shapes.append((name, grid.parse_polygon_geojson(data)))
        except (OSError, ValueError, TypeError):
            continue
    return shapes


def load_taluka_names(slug: str) -> set[str]:
    """Taluka names from the bbox JSON, used only for taluka-mode runs.

    A strip-run unit name (`strip_09`) or a supplement filename is not a
    taluka. Without a polygon set or a matching taluka name the honest answer
    is a blank taluka, not a made-up one.
    """
    path = ROOT / 'maharashtra' / 'talukas' / f'{slug}.json'
    if not path.exists():
        return set()
    try:
        data = json.loads(path.read_text(encoding='utf-8'))
    except (OSError, ValueError):
        return set()
    entries = data.get('talukas') if isinstance(data, dict) else data
    names: set[str] = set()
    for entry in entries or []:
        if isinstance(entry, dict):
            name = entry.get('name') or entry.get('taluka') or ''
        else:
            name = str(entry or '')
        if name.strip():
            names.add(name.strip().lower())
    return names


def taluka_at(lat, lon, shapes) -> str:
    if not isinstance(lat, (int, float)) or not isinstance(lon, (int, float)):
        return ''
    for name, polys in shapes:
        if grid.polygon_contains_any(float(lat), float(lon), polys):
            return name
    return ''


def group_key(row: dict) -> str:
    pid = place_id(row)
    if pid:
        return pid
    title = norm(row.get('title'))
    phone = norm(row.get('phone'))
    if title and phone:
        return f'text:{title}|{phone}'
    return 'text:' + '|'.join((
        title, norm(row.get('street')), norm(row.get('city'))))


def merge_rows(rows: list[dict]) -> tuple[list[dict], list[dict], list[dict]]:
    groups: 'OrderedDict[str, list[dict]]' = OrderedDict()
    for row in rows:
        groups.setdefault(group_key(row), []).append(row)

    shops: list[dict] = []
    dupes: list[dict] = []
    for group in groups.values():
        group.sort(key=lambda r: (
            RELEVANCE_PRIORITY.get(str(r.get('relevance') or ''), 0),
            richness(r),
        ), reverse=True)
        base = dict(group[0])
        sources: list[str] = []
        rescued: list[str] = []
        review_reasons: list[str] = []
        for row in group:
            src = str(row.get('_source') or '')
            if src and src not in sources:
                sources.append(src)
            if row.get('rescuedFrom'):
                rescued.append(str(row['rescuedFrom']))
            if row.get('reviewReason'):
                review_reasons.append(str(row['reviewReason']))
            for field in STD_COLS:
                if str(base.get(field) or '').strip() == '' and \
                        str(row.get(field) or '').strip() != '':
                    base[field] = row[field]
        base['foundIn'] = '; '.join(sources)
        base['sourceCount'] = len(sources)
        base['chainStore'] = 'Yes' if is_chain(base.get('title')) else ''
        base['rescuedFrom'] = '; '.join(dict.fromkeys(rescued))
        base['reviewReason'] = '; '.join(dict.fromkeys(review_reasons))
        shops.append(base)
        for row in group[1:]:
            duplicate = dict(row)
            duplicate['duplicateOf'] = base.get('title')
            duplicate['keptIn'] = base['foundIn']
            dupes.append(duplicate)
    return shops, dupes, []


def write_sheet(ws, header: list[str], rows: list[dict], widths: dict) -> None:
    ws.append(header)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', start_color=HEADER_FILL)
        cell.alignment = Alignment(horizontal='center')
    phone_idx = header.index('phone') if 'phone' in header else None
    green = PatternFill('solid', start_color=CHAIN_FILL)
    yellow = PatternFill('solid', start_color=NO_PHONE_FILL)
    blue = PatternFill('solid', start_color=RESCUE_FILL)
    for row_num, row in enumerate(rows, start=2):
        values = [row.get(c, '') for c in header]
        ws.append(values)
        relevance = str(row.get('relevance') or '')
        chain = str(row.get('chainStore') or '').lower() == 'yes'
        if relevance == 'rescued':
            for idx in range(len(values)):
                ws.cell(row=row_num, column=idx + 1).fill = blue
        elif chain:
            for idx in range(len(values)):
                if idx != phone_idx:
                    ws.cell(row=row_num, column=idx + 1).fill = green
        if phone_idx is not None:
            phone = str(values[phone_idx] or '').strip()
            if phone:
                if chain and relevance != 'rescued':
                    ws.cell(row=row_num, column=phone_idx + 1).fill = green
            else:
                ws.cell(row=row_num, column=phone_idx + 1).fill = yellow
    for idx, name in enumerate(header, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = widths.get(name, 16)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions


def write_workbook(path: Path, shops: list[dict], dupes: list[dict],
                   filtered: list[dict], outside: list[dict],
                   sources: list[dict], warnings: list[str],
                   taluka_counts: Counter, title: str) -> None:
    header = STD_COLS + [c for c in EXTRA_COLS if c not in STD_COLS]
    widths = {
        'title': 38, 'totalScore': 10, 'reviewsCount': 12, 'street': 34,
        'city': 18, 'state': 16, 'countryCode': 11, 'website': 32,
        'phone': 18, 'url': 40, 'categoryName': 26, 'latitude': 12,
        'longitude': 12, 'chainStore': 11, 'taluka': 18, 'foundIn': 44,
        'sourceCount': 12, 'relevance': 12, 'reviewReason': 30,
        'rescuedFrom': 28, 'filterReason': 30, 'duplicateOf': 34,
        'keptIn': 44, 'sourceSheet': 14,
    }
    wb = Workbook()
    ws = wb.active
    ws.title = 'shops'
    write_sheet(ws, header, shops, widths)

    review = [r for r in shops if str(r.get('relevance')) == 'review']
    rescued = [r for r in shops if str(r.get('rescuedFrom') or '').strip()]
    write_sheet(wb.create_sheet('review'), header, review, widths)
    write_sheet(wb.create_sheet('rescued'), header, rescued, widths)

    dupe_cols = header + ['duplicateOf', 'keptIn']
    write_sheet(wb.create_sheet('duplicates'), dupe_cols, dupes, widths)

    filt_header = header + (['filterReason'] if 'filterReason' not in header else [])
    write_sheet(wb.create_sheet('filtered_out'), filt_header, filtered, widths)

    if outside:
        out_header = header + (['sourceSheet']
                               if 'sourceSheet' not in header else [])
        write_sheet(wb.create_sheet('outside_district'), out_header,
                    outside, widths)

    summary = wb.create_sheet('summary')
    summary.append([title])
    summary['A1'].font = Font(bold=True, size=14)
    summary.append(['generated', datetime.now().strftime('%Y-%m-%d %H:%M:%S')])
    summary.append(['workspace', str(ROOT)])
    summary.append([])

    def head(values):
        summary.append(values)
        for cell in summary[summary.max_row]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill('solid', start_color=HEADER_FILL)
            cell.alignment = Alignment(horizontal='center')

    head(['metric', 'value'])
    summary.append(['shops (client-facing)', len(shops)])
    summary.append(['  core mobile category',
                    sum(1 for r in shops if r.get('relevance') == 'core')])
    summary.append(['  electronics + phone name',
                    sum(1 for r in shops
                        if r.get('relevance') == 'electronics')])
    summary.append(['  rescued from blank/corrupt category',
                    sum(1 for r in shops if r.get('relevance') == 'rescued')])
    summary.append(['  review rows kept in shops', len(review)])
    summary.append(['duplicate rows removed', len(dupes)])
    summary.append(['filtered_out rows', len(filtered)])
    summary.append(['outside-district rows', len(outside)])
    summary.append(['shops with phone',
                    sum(1 for r in shops if str(r.get('phone') or '').strip())])
    summary.append(['chain-store rows',
                    sum(1 for r in shops if r.get('chainStore') == 'Yes')])

    head(['relevance', 'shops'])
    for relevance, n in sorted(
            Counter(str(r.get('relevance') or '') for r in shops).items(),
            key=lambda kv: -kv[1]):
        summary.append([relevance, n])

    if taluka_counts:
        head(['taluka (polygon)', 'shops'])
        for name, n in sorted(taluka_counts.items(), key=lambda kv: -kv[1]):
            summary.append([name or '(unassigned)', n])

    head(['source', 'rows read', 'rows kept', 'note'])
    for info in sources:
        summary.append([info['label'], info['rows'], info['kept'],
                        info['note']])

    if warnings:
        summary.append([])
        head(['WARNING', 'detail'])
        for warning in warnings:
            summary.append(['unfinalized/incomplete input', warning])

    summary.column_dimensions['A'].width = 46
    for col in 'BC':
        summary.column_dimensions[col].width = 18

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--district', required=True)
    ap.add_argument('--run-dir', type=Path, default=None,
                    help='strip/taluka run folder (default: newest '
                         '<district>_strips_* or <district>_talukas_*)')
    ap.add_argument('--supplement', type=Path, action='extend', nargs='+',
                    default=[],
                    help='city-rescrape or taluka supplement workbook(s); '
                         'shops + filtered_out are read')
    ap.add_argument('--extra', type=Path, action='extend', nargs='+',
                    default=[],
                    help='additional master/clean workbook(s) to merge; '
                         'shops/review/filtered_out are read')
    ap.add_argument('--out', type=Path, default=None,
                    help='merged output (default: <district>_mobile_all.xlsx)')
    ap.add_argument('--clean-out', type=Path, default=None,
                    help='optional second copy for the cleaned delivery name')
    ap.add_argument('--title', default='')
    ap.add_argument('--no-partials', action='store_true',
                    help='ignore _partial.xlsx checkpoints')
    ap.add_argument('--no-prev', action='store_true',
                    help='ignore .prev.xlsx workbooks')
    ap.add_argument('--no-polygon', action='store_true',
                    help='do not drop coordinates outside the district polygon')
    args = ap.parse_args()

    slug = args.district.strip().lower().replace(' ', '_')
    slug = DISTRICT_ALIASES.get(slug, slug)
    run_dir = args.run_dir
    if run_dir is None:
        run_dir = discover_run_dir(slug)
    out = args.out or (ROOT / f'{slug}_mobile_all.xlsx')

    warnings: list[str] = []
    sources_info: list[dict] = []
    collected: list[dict] = []
    source_index = 0

    def add_rows(path: Path, sheet: str, kind: str,
                 unit: str = '', sheet_label: str = '') -> None:
        nonlocal source_index
        rows = read_sheet(path, sheet)
        if not rows:
            return
        source_index += 1
        label = path.stem + (f'[{sheet}]' if sheet != 'shops' else '')
        note_parts = []
        for row in rows:
            relevance, reason, rescued = classify(row, sheet)
            row['_source'] = label
            row['_origin'] = sheet
            row['_unit'] = unit
            if relevance is None:
                row['filterReason'] = reason
                # Keep a copy of the rejection for the audit sheet.
                filtered.append(row)
                continue
            row['relevance'] = relevance
            if reason:
                row['reviewReason'] = reason
            if rescued:
                row['rescuedFrom'] = f'{rescued}:{label}'
            collected.append(row)
        note_parts.append(f'{len(rows)} rows')
        if sheet == 'filtered_out':
            note_parts.append('rescue pass applied')
        sources_info.append({
            'label': label,
            'rows': len(rows),
            'kept': sum(1 for r in collected if r.get('_source') == label),
            'note': ', '.join(note_parts),
        })

    filtered: list[dict] = []
    outside: list[dict] = []

    if run_dir is not None:
        if not run_dir.is_dir():
            raise SystemExit(f'missing run folder: {run_dir}')
        units = run_units(run_dir)
        if not units:
            raise SystemExit(f'no *_mobile_all*.xlsx workbooks in {run_dir}')
        print(f'run folder: {run_dir}')
        for unit, kinds in sorted(units.items()):
            final = kinds.get('final')
            partial = kinds.get('partial')
            prev = kinds.get('prev')
            final_rows = len(read_sheet(final, 'shops')) if final else 0
            partial_rows = len(read_sheet(partial, 'shops')) if partial else 0
            prev_rows = len(read_sheet(prev, 'shops')) if prev else 0
            if final is None:
                warnings.append(
                    f'{unit}: final workbook is missing '
                    f'(partial={partial_rows}, prev={prev_rows})')
            elif (partial_rows > final_rows or prev_rows > final_rows):
                warnings.append(
                    f'{unit}: unfinalized checkpoint has more rows than the '
                    f'final ({final_rows}); partial={partial_rows}, '
                    f'prev={prev_rows}')
            if final:
                add_rows(final, 'shops', 'final', unit)
                add_rows(final, 'filtered_out', 'final-filtered', unit)
            if partial and not args.no_partials:
                add_rows(partial, 'shops', 'partial', unit)
            if prev and not args.no_prev:
                add_rows(prev, 'shops', 'prev', unit)
                add_rows(prev, 'filtered_out', 'prev-filtered', unit)

    for path in args.supplement:
        if not path.exists():
            warnings.append(f'supplement missing: {path}')
            continue
        print(f'supplement: {path}')
        add_rows(path, 'shops', 'supplement', path.stem)
        add_rows(path, 'filtered_out', 'supplement-filtered', path.stem)
        add_rows(path, 'review', 'supplement-review', path.stem)

    for path in args.extra:
        if not path.exists():
            warnings.append(f'extra input missing: {path}')
            continue
        print(f'extra: {path}')
        for sheet in ('shops', 'review', 'filtered_out'):
            add_rows(path, sheet, 'extra', path.stem)

    if not collected and not filtered:
        raise SystemExit('no rows read from any input')

    # Optional district-polygon filter. Coordinates outside the district are
    # kept in their own sheet instead of being silently mixed into delivery.
    if not args.no_polygon:
        polygon_path = find_district_polygon(slug)
        if polygon_path is not None:
            polygons = grid.load_polygon_geojson(polygon_path)
            kept = []
            for row in collected:
                try:
                    lat = float(row['latitude'])
                    lon = float(row['longitude'])
                except (KeyError, TypeError, ValueError):
                    kept.append(row)
                    continue
                if grid.polygon_contains_any(lat, lon, polygons):
                    kept.append(row)
                else:
                    row['sourceSheet'] = row.get('_origin') or ''
                    outside.append(row)
            dropped = len(collected) - len(kept)
            if dropped:
                print(f'outside district polygon: {dropped} row(s) moved to '
                      'outside_district')
            collected = kept

    shops, dupes, _ = merge_rows(collected)

    shapes = [] if args.no_polygon else load_taluka_shapes(slug)
    taluka_names = set() if args.no_polygon else load_taluka_names(slug)
    if shapes:
        print(f'taluka polygons: {len(shapes)}')
    taluka_counts: Counter = Counter()
    for shop in shops:
        taluka = taluka_at(shop.get('latitude'), shop.get('longitude'), shapes)
        if not taluka:
            unit = str(shop.get('_unit') or '')
            if unit.lower() in taluka_names:
                taluka = unit.replace('_', ' ').title()
            else:
                taluka = ''
        shop['taluka'] = taluka
        taluka_counts[taluka or '(unassigned)'] += 1

    order = {'core': 0, 'electronics': 1, 'rescued': 2, 'review': 3,
             'other': 4}
    shops.sort(key=lambda r: (
        order.get(str(r.get('relevance') or ''), 9),
        str(r.get('taluka') or ''),
        str(r.get('title') or '').lower(),
    ))

    title = args.title or f'{args.district} mobile shops - merged delivery'
    print('\nsummary:')
    print(f'  sources read        : {len(sources_info)}')
    print(f'  rows collected      : {len(collected)}')
    print(f'  unique shops        : {len(shops)}')
    print(f'  duplicates removed  : {len(dupes)}')
    print(f'  filtered_out        : {len(filtered)}')
    print(f'  outside district    : {len(outside)}')
    print('  relevance           :',
          dict(Counter(str(r.get("relevance")) for r in shops)))
    if warnings:
        print('  unfinalized inputs  :')
        for warning in warnings:
            print('   ! ' + warning)

    write_workbook(out, shops, dupes, filtered, outside, sources_info,
                   warnings, taluka_counts, title)
    print(f'\nsaved {out}')
    if args.clean_out:
        write_workbook(args.clean_out, shops, dupes, filtered, outside,
                       sources_info, warnings, taluka_counts, title)
        print(f'saved {args.clean_out}')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
