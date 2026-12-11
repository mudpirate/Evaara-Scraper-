import json
import time
import urllib.parse
import urllib.request
from pathlib import Path

from grid import bbox_size_km, cell_touches_polygons, make_cells, parse_polygon_geojson, polygon_area_km2

ROOT = Path(r"C:\Users\Nom\Evaara-Scraper-\google_scraper")
POLY_DIR = ROOT / "maharashtra" / "polygons"
GOA_DIR = ROOT / "goa"
GOA_RAW = GOA_DIR / "_raw"
UA = "GoaMobileShopMapper/1.0 (local research; boundaries cached locally)"

DISTRICTS = [
    ("North Goa", "north_goa", "R1997193"),
    ("South Goa", "south_goa", "R1997194"),
    ("Kushavati", "kushavati", "R20712447"),
]


def lookup_osm(osm_id: str) -> dict:
    params = urllib.parse.urlencode({
        "osm_ids": osm_id,
        "format": "json",
        "polygon_geojson": 1,
        "addressdetails": 1,
    })
    url = f"https://nominatim.openstreetmap.org/lookup?{params}"
    req = urllib.request.Request(url, headers={"User-Agent": UA})
    with urllib.request.urlopen(req, timeout=45) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    if not data:
        raise RuntimeError(f"Empty lookup for {osm_id}")
    return data[0]


def main():
    GOA_DIR.mkdir(parents=True, exist_ok=True)
    GOA_RAW.mkdir(parents=True, exist_ok=True)
    POLY_DIR.mkdir(parents=True, exist_ok=True)

    plan_entries = []
    for name, slug, osm_id in DISTRICTS:
        print(f"Fetching {name} ({osm_id})...", flush=True)
        item = lookup_osm(osm_id)
        (GOA_RAW / f"{slug}.json").write_text(json.dumps(item, ensure_ascii=False), encoding="utf-8")

        shapes = parse_polygon_geojson(item["geojson"])
        area = polygon_area_km2(shapes)
        lats = [lat for shape in shapes for ring in shape.rings for _, lat in ring]
        lons = [lon for shape in shapes for ring in shape.rings for lon, _ in ring]
        bbox = (min(lats), min(lons), max(lats), max(lons))
        h_km, w_km = bbox_size_km(bbox)
        raw_cells = make_cells(bbox, 0.05)
        clipped = [c for c in raw_cells if cell_touches_polygons(c, shapes)]

        feature = {
            "type": "Feature",
            "properties": {
                "name": name,
                "display_name": item.get("display_name"),
                "osm_type": item.get("osm_type"),
                "osm_id": item.get("osm_id"),
                "area_km2": round(area, 1),
            },
            "geometry": item["geojson"],
        }
        poly_path = POLY_DIR / f"{slug}.geojson"
        poly_path.write_text(json.dumps(feature, ensure_ascii=False), encoding="utf-8")
        # Also mirror in goa/polygons for clarity
        (GOA_DIR / "polygons").mkdir(parents=True, exist_ok=True)
        (GOA_DIR / "polygons" / f"{slug}.geojson").write_text(json.dumps(feature, ensure_ascii=False), encoding="utf-8")

        print(
            f"  {name}: {len(shapes)} polygon(s), area={area:.1f} km2, "
            f"size={h_km:.1f}x{w_km:.1f} km, cells={len(raw_cells)} -> {len(clipped)} clipped",
            flush=True,
        )
        plan_entries.append({
            "name": name,
            "slug": slug,
            "bbox": [round(v, 6) for v in bbox],
            "polygon": f"polygons/{slug}.geojson",
            "area_km2": round(area, 1),
            "cells_total": len(raw_cells),
            "cells_clipped": len(clipped),
            "height_km": round(h_km, 1),
            "width_km": round(w_km, 1),
            "osm_type": item.get("osm_type"),
            "osm_id": item.get("osm_id"),
            "metro": False,
            "max_zoom": 15,
        })
        time.sleep(1.2)

    plan = {
        "state": "Goa",
        "step": 0.05,
        "min_step": 0.00125,
        "max_zoom": 15,
        "districts": plan_entries,
    }
    (GOA_DIR / "districts.json").write_text(json.dumps(plan, indent=2, ensure_ascii=False), encoding="utf-8")
    print(f"\nTotal Goa area across 3 districts: {sum(d['area_km2'] for d in plan_entries):.1f} km2")


if __name__ == "__main__":
    main()
