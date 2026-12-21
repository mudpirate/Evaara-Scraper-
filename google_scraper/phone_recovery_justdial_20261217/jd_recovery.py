"""
JustDial missing-phone recovery for Evaara Maharashtra district workbooks.

Phase 1 (requests): search JustDial by exact shop name, parse SSR listData results,
match candidates by normalized name + distance/district, capture direct phone if present
(listData VNumber).

Phase 2 (browser, optional): for matched listings that only have a "Show Number"
button (cancall=1, VNumber empty), click via Playwright/clearcote to reveal the
JustDial virtual number (0794...).

Resume-safe JSONL outputs.
"""
import argparse
import glob
import io
import json
import math
import os
import random
import re
import sys
import time
from difflib import SequenceMatcher
from urllib.parse import quote

import requests

BASE = r"C:\Users\Nom\Evaara-Scraper-\google_scraper\Maharashtra_36_Districts"
OUT_DIR = r"C:\Users\Nom\Evaara-Scraper-\google_scraper\phone_recovery_justdial_20261217"
MISSING_CACHE = os.path.join(OUT_DIR, "missing_rows.jsonl")
RESULTS_JSONL = os.path.join(OUT_DIR, "pilot_results.jsonl")

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/115.0.0.0 Safari/537.36",
    "Accept-Language": "en-IN,en;q=0.9",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
}

# workbook district -> JustDial city slug candidates (first working one used)
DISTRICT_SLUGS = {
    "ahilyanagar": ["Ahmednagar", "Ahilyanagar"],
    "akola": ["Akola"],
    "amravati": ["Amravati"],
    "beed": ["Beed"],
    "bhandara": ["Bhandara"],
    "buldhana": ["Buldhana"],
    "chandrapur": ["Chandrapur"],
    "chhatrapati_sambhajinagar": ["Aurangabad-Maharashtra", "Aurangabad"],
    "dharashiv": ["Osmanabad", "Dharashiv"],
    "dhule": ["Dhule"],
    "gadchiroli": ["Gadchiroli"],
    "gondia": ["Gondia"],
    "hingoli": ["Hingoli"],
    "jalgaon": ["Jalgaon"],
    "jalna": ["Jalna"],
    "kolhapur": ["Kolhapur"],
    "latur": ["Latur"],
    "mumbai_city": ["Mumbai"],
    "mumbai_suburban": ["Mumbai"],
    "nagpur": ["Nagpur"],
    "nanded": ["Nanded"],
    "nandurbar": ["Nandurbar"],
    "nashik": ["Nashik"],
    "palghar": ["Palghar"],
    "parbhani": ["Parbhani"],
    "pune": ["Pune"],
    "raigad": ["Alibaug", "Raigad"],
    "ratnagiri": ["Ratnagiri"],
    "sangli": ["Sangli"],
    "satara": ["Satara"],
    "sindhudurg": ["Sindhudurg"],
    "solapur": ["Solapur"],
    "thane": ["Thane"],
    "wardha": ["Wardha"],
    "washim": ["Washim"],
    "yavatmal": ["Yavatmal"],
}

# aliases accepted when checking JustDial dcity / district text
DISTRICT_ALIASES = {
    "ahilyanagar": {"ahilyanagar", "ahmednagar", "ahmadnagar", "nagar"},
    "chhatrapati_sambhajinagar": {"chhatrapati_sambhajinagar", "sambhajinagar", "aurangabad"},
    "dharashiv": {"dharashiv", "osmanabad"},
    "mumbai_city": {"mumbai", "mumbai_city", "south mumbai", "mumbai city"},
    "mumbai_suburban": {"mumbai", "mumbai_suburban", "mumbai suburban", "suburban mumbai"},
    "raigad": {"raigad", "alibag", "alibaug"},
    "sindhudurg": {"sindhudurg", "sawantwadi", "kudal", "oros"},
}


def out(msg):
    print(msg, flush=True)


def norm_name(s: str) -> str:
    s = (s or "").lower().replace("&", " and ")
    s = re.sub(r"[^a-z0-9\u0900-\u097f]+", " ", s)
    return " ".join(s.split())


def name_sim(a: str, b: str) -> float:
    na, nb = norm_name(a), norm_name(b)
    if not na or not nb:
        return 0.0
    if na == nb:
        return 1.0
    return SequenceMatcher(None, na, nb).ratio()


def haversine_km(lat1, lon1, lat2, lon2):
    try:
        lat1, lon1, lat2, lon2 = map(float, (lat1, lon1, lat2, lon2))
    except (TypeError, ValueError):
        return None
    if not (-90 <= lat1 <= 90 and -90 <= lat2 <= 90):
        return None
    r = 6371.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = p2 - p1
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * r * math.asin(math.sqrt(a))


def clean_phone(raw: str):
    """Return (phone10, kind, raw) from a JustDial phone string."""
    d = re.sub(r"\D", "", str(raw or ""))
    if not d:
        return "", "", ""
    if len(d) == 12 and d.startswith("91"):
        d = d[2:]
    if len(d) == 11 and d.startswith("0"):
        d = d[1:]
    if len(d) == 10 and d.startswith("794"):
        return d, "jd_virtual", str(raw)
    if len(d) == 10 and d[0] in "6789":
        return d, "real_mobile", str(raw)
    if len(d) >= 10:
        # landline-like 10 digits; keep last 10
        d10 = d[-10:]
        if d10.startswith("794"):
            return d10, "jd_virtual", str(raw)
        return d10, "real_other", str(raw)
    return "", "", str(raw)


def parse_next_data(html: str):
    m = re.search(r'<script id="__NEXT_DATA__" type="application/json">(.*?)</script>', html, re.S)
    if not m:
        return None
    try:
        data = json.loads(m.group(1))
    except Exception:
        return None
    return data.get("props", {}).get("pageProps", {})


def search_jd(session: requests.Session, city_slug: str, title: str):
    url = f"https://www.justdial.com/{city_slug}/search?q={quote(title)}"
    r = session.get(url, timeout=35)
    if r.status_code != 200:
        return None, [], url, r.status_code
    pp = parse_next_data(r.text)
    if not pp:
        return None, [], url, r.status_code
    ld = pp.get("listData") or {}
    res = ld.get("results") or {}
    cols = res.get("columns") or []
    rows = res.get("data") or []
    cands = []
    for row_i, row in enumerate(rows):
        try:
            d = dict(zip(cols, row))
        except Exception:
            continue
        ev = d.get("event_data") or {}
        cands.append({
            "idx": row_i,
            "docid": d.get("docid", ""),
            "name": d.get("name", ""),
            "address": d.get("NewAddress", "") or "",
            "area": d.get("area", "") or "",
            "loccity": d.get("loccity", "") or "",
            "dcity": (ev.get("dcity") or d.get("city") or ""),
            "city": d.get("city", "") or "",
            "lat": d.get("lat", "") or "",
            "lon": d.get("lon", "") or "",
            "VNumber": d.get("VNumber", "") or "",
            "cancall": d.get("cancall", 0),
            "callalocation": d.get("callalocation", "") or "",
            "hcatid": (d.get("hcatarr") or {}).get("id") if isinstance(d.get("hcatarr"), dict) else "",
            "ask_mobile": d.get("ask_mobile", 1),
            "weburl": d.get("weburl", "") or "",
            "pincode": d.get("pincode", "") or "",
        })
    return pp, cands, url, r.status_code


def load_missing_rows(per_district: int, seed: int, tag: str):
    """Load missing-phone rows from all 36 workbooks, sample N per district deterministically."""
    import openpyxl
    files = sorted(glob.glob(os.path.join(BASE, "*_mobile_universal.xlsx")))
    rng = random.Random(seed)
    rows = []
    for f in files:
        district = os.path.basename(f).replace("_mobile_universal.xlsx", "")
        wb = openpyxl.load_workbook(f, read_only=True)
        ws = wb["shops"]
        it = ws.iter_rows(values_only=True)
        hdr = list(next(it))
        idx = {h: i for i, h in enumerate(hdr) if h}
        # handle duplicate column names: use first occurrence not important for needed fields
        miss = []
        for r in it:
            phone = r[idx["phone"]] if "phone" in idx and idx["phone"] < len(r) else None
            if phone is None or str(phone).strip() == "":
                def g(k):
                    i = idx.get(k)
                    return r[i] if i is not None and i < len(r) else None
                miss.append({
                    "district": district,
                    "title": (g("title") or "").strip(),
                    "phone": "",
                    "state": (g("state") or ""),
                    "city": (g("city") or ""),
                    "street": (g("street") or ""),
                    "taluka": (g("taluka") or ""),
                    "primaryTaluka": (g("primaryTaluka") or ""),
                    "latitude": g("latitude"),
                    "longitude": g("longitude"),
                    "url": (g("url") or ""),
                    "place_key": (g("place_key") or ""),
                    "layer": (g("layer") or ""),
                    "category": (g("categoryName") or g("categories/0") or ""),
                    "website": (g("website") or ""),
                })
        wb.close()
        if per_district and len(miss) > per_district:
            sampled = rng.sample(miss, per_district)
        else:
            sampled = miss
        for s in sampled:
            s["sample_tag"] = tag
        rows.extend(sampled)
        out(f"[load] {district}: missing={len(miss)} sampled={len(sampled)}")
    return rows


def load_done(path: str):
    done = set()
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            for line in f:
                try:
                    d = json.loads(line)
                    done.add((d.get("district"), d.get("place_key"), d.get("title")))
                except Exception:
                    pass
    return done


def match_candidate(row, cands):
    """Return (best_cand, confidence, match_note, exact_bool)."""
    title = row["title"]
    district = row["district"]
    aliases = DISTRICT_ALIASES.get(district, {district})
    # also add slug names lowercased
    for sl in DISTRICT_SLUGS.get(district, []):
        aliases.add(sl.lower().replace("-", "_"))
    best = None
    best_score = -1
    for c in cands:
        sim = name_sim(title, c["name"])
        exact = norm_name(title) == norm_name(c["name"])
        dcity = norm_name(c.get("dcity", "")).replace(" ", "_")
        same_district = dcity in aliases or any(a in norm_name(c.get("city", "")).replace(" ", "_") for a in aliases)
        dist = haversine_km(row.get("latitude"), row.get("longitude"), c.get("lat"), c.get("lon"))
        locality_tokens = set(norm_name(" ".join(str(row.get(k) or "") for k in ("state", "city", "street", "taluka", "primaryTaluka"))).split())
        cand_tokens = set(norm_name(" ".join(str(c.get(k) or "") for k in ("address", "area", "loccity", "city"))).split())
        loc_hit = bool(locality_tokens & cand_tokens)
        # Skip candidates that are clearly another district and far away
        far_other = (not same_district) and (dist is not None and dist > 25)
        if far_other:
            continue
        # scoring
        score = sim * 100
        if exact:
            score += 50
        if same_district:
            score += 15
        if dist is not None:
            if dist <= 2:
                score += 25
            elif dist <= 10:
                score += 15
            elif dist <= 25:
                score += 5
            else:
                score -= 25
        if loc_hit:
            score += 5
        if c.get("VNumber") or c.get("cancall"):
            score += 2
        if score > best_score:
            best_score = score
            best = (c, sim, exact, same_district, dist, loc_hit)
    if not best:
        return None, "no_candidate", False
    c, sim, exact, same_district, dist, loc_hit = best
    # confidence rules
    loc_ok = same_district or (dist is not None and dist <= 15) or loc_hit
    if exact and loc_ok:
        if dist is not None and dist > 25:
            return c, "low_far_exact", True
        return c, "high_exact", True
    if sim >= 0.88 and (dist is not None and dist <= 3) and loc_ok:
        return c, "high_fuzzy_near", False
    if sim >= 0.85 and same_district and loc_hit:
        return c, "medium_fuzzy_locality", False
    if sim >= 0.8 and same_district:
        return c, "low_fuzzy_same_district", False
    return None, f"rejected_best_sim_{sim:.2f}", exact


def run_search_phase(args):
    os.makedirs(OUT_DIR, exist_ok=True)
    tag = args.tag
    results_path = os.path.join(OUT_DIR, f"results_{tag}.jsonl")
    done = load_done(results_path)
    out(f"[phase1] tag={tag} already_done={len(done)}")

    cache_path = os.path.join(OUT_DIR, f"missing_rows_{tag}.jsonl")
    if os.path.exists(cache_path):
        rows = []
        with open(cache_path, "r", encoding="utf-8") as f:
            for line in f:
                rows.append(json.loads(line))
        out(f"[phase1] loaded {len(rows)} cached rows from {cache_path}")
    else:
        rows = load_missing_rows(args.per_district, args.seed, tag)
        with open(cache_path, "w", encoding="utf-8") as f:
            for r in rows:
                f.write(json.dumps(r, ensure_ascii=False) + "\n")
        out(f"[phase1] cached {len(rows)} rows to {cache_path}")

    # Interleave by district so any --limit covers all districts evenly
    groups = {}
    for r in rows:
        groups.setdefault(r.get("district"), []).append(r)
    inter = []
    maxlen = max((len(v) for v in groups.values()), default=0)
    for k in range(maxlen):
        for d in sorted(groups):
            if k < len(groups[d]):
                inter.append(groups[d][k])
    rows = inter
    if getattr(args, "limit", 0):
        rows = rows[: args.limit]
        out(f"[phase1] limited to first {len(rows)} interleaved rows")

    random.seed(args.seed + 7)
    session = requests.Session()
    session.headers.update(HEADERS)
    # warm session cookies
    try:
        session.get("https://www.justdial.com/", timeout=25)
    except Exception:
        pass

    processed = 0
    recovered_real = 0
    matched_total = 0
    matched_virtual_available = 0
    no_number = 0
    t0 = time.time()
    with open(results_path, "a", encoding="utf-8") as fout:
        for i, row in enumerate(rows):
            key = (row.get("district"), row.get("place_key"), row.get("title"))
            if key in done:
                continue
            title = row["title"]
            district = row["district"]
            if not title or len(norm_name(title)) < 2:
                rec = {"key": key, "row": row, "status": "skip_empty_title", "candidates": 0}
                fout.write(json.dumps(rec, ensure_ascii=False) + "\n")
                continue
            slugs = DISTRICT_SLUGS.get(district, [district.replace("_", " ").title().replace(" ", "-")])
            cands = []
            pp = None
            used_slug = slugs[0]
            for slug in slugs:
                try:
                    pp, cands, u, status = search_jd(session, slug, title)
                except Exception as e:
                    pp, cands, u, status = None, [], "", f"err:{e}"
                if cands:
                    used_slug = slug
                    break
                time.sleep(0.5)
            if not cands:
                rec = {
                    "key": key, "row": row, "status": "no_jd_results",
                    "used_slug": used_slug, "candidates": 0,
                    "at": time.strftime("%Y-%m-%d %H:%M:%S"),
                }
                fout.write(json.dumps(rec, ensure_ascii=False) + "\n")
                processed += 1
                time.sleep(random.uniform(args.delay_min, args.delay_max))
                if processed % 20 == 0:
                    out(f"[phase1] {i+1}/{len(rows)} processed={processed} exact_matched={matched_total} real={recovered_real} virt_avail={matched_virtual_available} elapsed={(time.time()-t0)/60:.1f}m")
                continue

            cand, conf, exact = match_candidate(row, cands)
            if cand is None or not conf.startswith("high"):
                # store weak/no match reasons with top candidate preview for analysis
                rec = {
                    "key": key, "row": row, "status": "unmatched" if cand is None else "weak_match",
                    "reason": conf,
                    "used_slug": used_slug,
                    "candidates": len(cands),
                    "top_candidates": [
                        {"name": c["name"], "area": c["area"], "city": c["dcity"], "lat": c["lat"], "lon": c["lon"], "V": c["VNumber"], "call": c["cancall"]}
                        for c in cands[:4]
                    ],
                    "at": time.strftime("%Y-%m-%d %H:%M:%S"),
                }
                fout.write(json.dumps(rec, ensure_ascii=False) + "\n")
                processed += 1
                time.sleep(random.uniform(args.delay_min, args.delay_max))
                if processed % 20 == 0:
                    out(f"[phase1] {i+1}/{len(rows)} processed={processed} exact_matched={matched_total} real={recovered_real} virt_avail={matched_virtual_available} elapsed={(time.time()-t0)/60:.1f}m")
                continue

            matched_total += 1
            vraw = cand.get("VNumber") or ""
            phone10, kind, raw = clean_phone(vraw) if vraw else ("", "", "")
            callable_ = bool(cand.get("cancall"))
            if phone10 and kind.startswith("real"):
                status = "recovered_real"
                recovered_real += 1
            elif phone10:
                status = "recovered_virtual_direct"
                matched_virtual_available += 1
            elif callable_:
                status = "matched_virtual_click_needed"
                matched_virtual_available += 1
            else:
                status = "matched_no_number"
                no_number += 1
            rec = {
                "key": key, "row": row, "status": status,
                "confidence": conf, "exact": exact, "used_slug": used_slug,
                "jd": {
                    "idx": cand.get("idx", 0),
                    "name": cand["name"], "docid": cand["docid"], "weburl": cand["weburl"],
                    "area": cand["area"], "loccity": cand["loccity"], "dcity": cand["dcity"],
                    "lat": cand["lat"], "lon": cand["lon"],
                    "VNumber_raw": vraw, "cancall": cand["cancall"],
                    "callalocation": cand["callalocation"], "hcatid": cand["hcatid"],
                    "ask_mobile": cand["ask_mobile"],
                },
                "recovered_phone": phone10,
                "phone_kind": kind,
                "recovered_raw": raw,
                "at": time.strftime("%Y-%m-%d %H:%M:%S"),
            }
            fout.write(json.dumps(rec, ensure_ascii=False) + "\n")
            processed += 1
            time.sleep(random.uniform(args.delay_min, args.delay_max))
            if processed % 10 == 0 or status == "recovered_real":
                out(f"[phase1] {i+1}/{len(rows)} processed={processed} exact_matched={matched_total} real={recovered_real} virt_avail={matched_virtual_available} last={status} | {district} | {title[:40]} | {phone10}")
    out(f"[phase1] DONE processed={processed} exact_matched={matched_total} recovered_real={recovered_real} virt_avail={matched_virtual_available} no_number={no_number} elapsed={(time.time()-t0)/60:.1f}m")


def run_reveal_phase(args):
    """Browser pass: click 'Show Number' on matched JD listings to reveal virtual numbers."""
    from clearcote import launch
    from urllib.parse import quote

    tag = args.tag
    results_path = os.path.join(OUT_DIR, f"results_{tag}.jsonl")
    reveal_path = os.path.join(OUT_DIR, f"revealed_{tag}.jsonl")
    recs = []
    with open(results_path, "r", encoding="utf-8") as f:
        for line in f:
            try:
                recs.append(json.loads(line))
            except Exception:
                pass
    done = set()
    if os.path.exists(reveal_path):
        with open(reveal_path, "r", encoding="utf-8") as f:
            for line in f:
                try:
                    d = json.loads(line)
                    if d.get("recovered_phone"):
                        done.add((d.get("district"), d.get("place_key"), d.get("title")))
                except Exception:
                    pass
    todo = []
    for r in recs:
        if r.get("status") != "matched_virtual_click_needed":
            continue
        row = r.get("row", {})
        key = (row.get("district"), row.get("place_key"), row.get("title"))
        if key in done:
            continue
        todo.append(r)
    out(f"[reveal] tag={tag} matched_need_click={sum(1 for r in recs if r.get('status')=='matched_virtual_click_needed')} todo={len(todo)}")

    if not todo:
        out("[reveal] nothing to do")
        return

    browser = launch(headless=False, args=["--disable-blink-features=AutomationControlled", "--disable-dev-shm-usage", "--no-sandbox"])
    ctx = browser.new_context(
        user_agent=("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/115.0.0.0 Safari/537.36"),
        viewport={"width": 1366, "height": 768}, locale="en-IN", timezone_id="Asia/Kolkata",
    )
    page = ctx.new_page()
    phone_re = re.compile(r"(?<!\d)(?:\+?91[\s-]?)?(0?794\d{7}|[6-9]\d{9})(?!\d)")
    t0 = time.time()
    got = 0
    with open(reveal_path, "a", encoding="utf-8") as fout:
        for n, rec in enumerate(todo, 1):
            row = rec["row"]
            jd = rec.get("jd", {})
            title = row.get("title", "")
            slug = rec.get("used_slug", "Mumbai")
            url = f"https://www.justdial.com/{slug}/search?q={quote(title)}"
            phone10, kind, raw = "", "", ""
            note = ""
            try:
                page.goto(url, wait_until="domcontentloaded", timeout=60000)
                time.sleep(5.5)
                try:
                    page.wait_for_selector(".resultbox_info", timeout=8000)
                except Exception:
                    pass
                loc = page.locator(".resultbox")
                cnt = loc.count()
                card = None
                docid = jd.get("docid", "")
                if docid:
                    byid = page.locator(f'.resultbox[id="{docid}"]')
                    if byid.count() > 0:
                        card = byid.first
                if card is None and cnt > 0:
                    want = norm_name(jd.get("name", title))
                    for i in range(cnt):
                        try:
                            nm = loc.nth(i).locator(".resultbox_title_anchor").first.inner_text(timeout=1500)
                            if norm_name(nm) == want:
                                card = loc.nth(i)
                                break
                        except Exception:
                            continue
                if card is None and cnt > 0:
                    target_i = int(jd.get("idx", 0))
                    if target_i >= cnt:
                        target_i = 0
                    card = loc.nth(target_i)
                if cnt == 0 or card is None:
                    note = "no_cards"
                else:
                    card.scroll_into_view_if_needed(timeout=5000)
                    time.sleep(0.5)
                    try:
                        card_text = card.inner_text(timeout=2500)
                    except Exception:
                        card_text = ""
                    m0 = phone_re.search(card_text)
                    if m0:
                        phone10, kind, raw = clean_phone(m0.group(1))
                    else:
                        try:
                            el = card.locator(".callcontent").first
                            el.click(timeout=5000)
                        except Exception as e:
                            note = f"click_err:{str(e)[:80]}"
                        time.sleep(3.5)
                        try:
                            card_text = card.inner_text(timeout=2500)
                        except Exception:
                            card_text = ""
                        m = phone_re.search(card_text)
                        if m:
                            phone10, kind, raw = clean_phone(m.group(1))
                        else:
                            # also check any modal
                            try:
                                body = page.locator("body").inner_text(timeout=1500)
                                m = phone_re.search(body)
                                if m:
                                    phone10, kind, raw = clean_phone(m.group(1))
                            except Exception:
                                pass
                    if not phone10 and not note:
                        note = "no_phone_revealed"
            except Exception as e:
                note = f"error:{str(e)[:120]}"
            outp = {
                "district": row.get("district"), "place_key": row.get("place_key"),
                "title": title, "jd_name": jd.get("name"), "docid": jd.get("docid"),
                "weburl": jd.get("weburl"), "recovered_phone": phone10, "phone_kind": kind,
                "recovered_raw": raw, "note": note, "at": time.strftime("%Y-%m-%d %H:%M:%S"),
            }
            fout.write(json.dumps(outp, ensure_ascii=False) + "\n")
            if phone10:
                got += 1
            out(f"[reveal] {n}/{len(todo)} {row.get('district')} | {title[:35]} -> {phone10 or note} ({kind}) elapsed={(time.time()-t0)/60:.1f}m")
            time.sleep(random.uniform(1.2, 2.5))
    try:
        browser.close()
    except Exception:
        pass
    out(f"[reveal] DONE got={got}/{len(todo)} elapsed={(time.time()-t0)/60:.1f}m")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--phase", choices=["search", "reveal"], default="search")
    ap.add_argument("--per-district", type=int, default=5)
    ap.add_argument("--seed", type=int, default=20261217)
    ap.add_argument("--tag", default="pilot5")
    ap.add_argument("--limit", type=int, default=0)
    ap.add_argument("--delay-min", type=float, default=0.7)
    ap.add_argument("--delay-max", type=float, default=1.4)
    args = ap.parse_args()
    if args.phase == "search":
        run_search_phase(args)
    elif args.phase == "reveal":
        run_reveal_phase(args)


if __name__ == "__main__":
    main()
