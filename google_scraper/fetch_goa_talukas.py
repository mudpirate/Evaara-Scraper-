import json
import time
import urllib.parse
import urllib.request
from datetime import datetime, timezone
from pathlib import Path

from grid import bbox_size_km, cell_touches_polygons, make_cells, parse_polygon_geojson, polygon_area_km2, polygon_contains_any

ROOT = Path(r"C:\Users\Nom\Evaara-Scraper-\google_scraper")
POLY_DIR = ROOT / "maharashtra" / "polygons"
TALUKA_DIR = ROOT / "maharashtra" / "talukas"
GOA_DIR = ROOT / "goa"
GOA_RAW = GOA_DIR / "_raw"
UA = "GoaMobileShopMapper/1.0 (local research; boundaries cached locally)"

DISTRICTS = [
    ("North Goa", "north_goa", "R1997193"),
    ("South Goa", "south_goa", "R1997194"),
    ("Kushavati", "kushavati", "R20712447"),
]

GOA_TALUKAS = [
    ("Bardez", ["Bardez, Goa, India", "Bardez Taluka, Goa, India"]),
    ("Bicholim", ["Bicholim, Goa, India", "Bicholim Taluka, Goa, India"]),
    ("Pernem", ["Pernem, Goa, India", "Pernem Taluka, Goa, India"]),
    ("Sattari", ["Sattari, Goa, India", "Satari, Goa, India"]),
    ("Tiswadi", ["Tiswadi, Goa, India", "Tiswadi Taluka, Goa, India"]),
    ("Ponda", ["Ponda, Goa, India", "Ponda Taluka, Goa, India"]),
    ("Mormugao", ["Mormugao, Goa, India", "Mormugao Taluka, Goa, India"]),
    ("Salcete", ["Salcete, Goa, India", "Salcete Taluka, Goa, India"]),
    ("Quepem", ["Quepem, Goa, India", "Quepem Taluka, Goa, India"]),
    ("Sanguem", ["Sanguem, Goa, India", "Sanguem Taluka, Goa, India"]),
    ("Dharbandora", ["Dharbandora, Goa, India", "Dharbandora Taluka, Goa, India"]),
    ("Canacona", ["Canacona, Goa, India", "Canacona Taluka, Goa, India"]),
]


def search_nominatim(query: str) -> list[dict]:
    params = urllib.parse.urlencode({
        "q": query,
        "format": "json",
        "limit": 8,
        "polygon_geojson": 1,
        "addressdetails": 1,
        "countrycodes": "in",
    })
    url = f"https://nominatim.openstreetmap.org/search?{params}"
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=45) as resp:
        return json.loads(resp.read().decode("utf-8"))


def pick_taluka(results: list[dict]):
    scored = []
    for item in results:
        geom = item.get("geojson")
        if not geom:
            continue
        disp = (item.get("display_name") or "").lower()
        if "goa" not in disp:
            continue
        try:
            shapes = parse_polygon_geojson(geom)
            area = polygon_area_km2(shapes)
        except Exception:
            continue
        is_admin = item.get("class") == "boundary" and item.get("type") == "administrative"
        # Goa talukas are roughly 50-900 km2
        if not (30 <= area <= 1200):
            continue
        scored.append((is_admin, area, item, shapes))
    if not scored:
        return None
    scored.sort(key=lambda r: (r[0], r[1]), reverse=True)
    return scored[0]


def main():
    # Load the 3 district polygons we already fetched
    dist_shapes = {}
    for _, slug, _ in DISTRICTS:
        data = json.loads((POLY_DIR / f"{slug}.geojson").read_text(encoding="utf-8"))
        dist_shapes[slug] = parse_polygon_geojson(data)

    talukas_by_dist: dict[str, list[dict]] = {slug: [] for _, slug, _ in DISTRICTS}

    for tname, queries in GOA_TALUKAS:
        chosen = None
        used_q = ""
        for q in queries:
            res = search_nominatim(q)
            picked = pick_taluka(res)
            if picked:
                chosen = picked
                used_q = q
                break
            time.sleep(1.1)
        if not chosen:
            print(f"  [WARN] Could not fetch polygon for taluka {tname}")
            continue
        _, area, item, shapes = chosen
        lats = [lat for s in shapes for ring in s.rings for _, lat in ring]
        lons = [lon for s in shapes for ring in s.rings for lon, _ in ring]
        bbox = (min(lats), min(lons), max(lats), max(lons))
        clat = (bbox[0] + bbox[2]) / 2.0
        clon = (bbox[1] + bbox[3]) / 2.0

        # Match taluka to its parent district polygon
        parent_slug = None
        for dslug, dpolys in dist_shapes.items():
            if polygon_contains_any(clat, clon, dpolys):
                parent_slug = dslug
                break
        if not parent_slug:
            # fallback check display_name
            disp = (item.get("display_name") or "").lower()
            for dname, dslug, _ in DISTRICTS:
                if dname.lower() in disp:
                    parent_slug = dslug
                    break
        if not parent_slug:
            print(f"  [WARN] Could not match {tname} to a Goa district ({item.get('display_name')})")
            continue

        tslug = tname.lower().replace(" ", "_")
        tpoly_dir = POLY_DIR / f"{parent_slug}_talukas"
        tpoly_dir.mkdir(parents=True, exist_ok=True)
        feature = {
            "type": "Feature",
            "properties": {
                "name": tname,
                "district": parent_slug,
                "display_name": item.get("display_name"),
                "osm_type": item.get("osm_type"),
                "osm_id": item.get("osm_id"),
                "area_km2": round(area, 1),
            },
            "geometry": item["geojson"],
        }
        (tpoly_dir / f"{tslug}.geojson").write_text(json.dumps(feature, ensure_ascii=False), encoding="utf-8")

        h_km, w_km = bbox_size_km(bbox)
        talukas_by_dist[parent_slug].append({
            "name": tname,
            "slug": tslug,
            "bbox": f"{bbox[0]:.6f},{bbox[1]:.6f},{bbox[2]:.6f},{bbox[3]:.6f}",
            "size_km": f"{h_km:.0f} x {w_km:.0f}",
            "area_km2": round(area, 1),
            "display": item.get("display_name"),
            "osm_type": item.get("osm_type"),
            "osm_id": item.get("osm_id"),
            "query": used_q,
        })
        print(f"  {tname:12s} -> {parent_slug:10s} (area={area:.1f} km2, {h_km:.0f}x{w_km:.0f} km)", flush=True)
        time.sleep(1.1)

    TALUKA_DIR.mkdir(parents=True, exist_ok=True)
    for dname, dslug, _ in DISTRICTS:
        tlist = talukas_by_dist[dslug]
        out = {
            "district": dname,
            "state": "Goa",
            "generated": datetime.now(timezone.utc).isoformat(timespec="seconds"),
            "talukas": tlist,
        }
        (TALUKA_DIR / f"{dslug}.json").write_text(json.dumps(out, indent=2, ensure_ascii=False), encoding="utf-8")
        print(f"Wrote {len(tlist)} talukas for {dname} -> {TALUKA_DIR / (dslug + '.json')}")


if __name__ == "__main__":
    main()
