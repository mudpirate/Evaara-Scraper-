"""Parallel batch runner for JustDial missing-phone recovery (resume-safe)."""
import argparse
import glob
import json
import os
import random
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import jd_recovery as jd

BASE = jd.BASE
OUT = jd.OUT_DIR


def load_all_done_keys():
    done = set()
    for p in glob.glob(os.path.join(OUT, "results_*.jsonl")):
        try:
            for line in open(p, "r", encoding="utf-8"):
                if not line.strip():
                    continue
                d = json.loads(line)
                r = d.get("row", {})
                done.add((r.get("district"), r.get("place_key"), r.get("title")))
        except Exception:
            pass
    return done


def load_missing_excluding(per_district, seed, exclude_keys, cache_path):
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
        miss = []
        for r in it:
            phone = r[idx["phone"]] if "phone" in idx and idx["phone"] < len(r) else None
            if phone is None or str(phone).strip() == "":
                def g(k):
                    i = idx.get(k)
                    return r[i] if i is not None and i < len(r) else None
                title = (g("title") or "").strip()
                pk = (g("place_key") or "")
                if (district, pk, title) in exclude_keys:
                    continue
                miss.append({
                    "district": district, "title": title, "phone": "",
                    "state": (g("state") or ""), "city": (g("city") or ""),
                    "street": (g("street") or ""), "taluka": (g("taluka") or ""),
                    "primaryTaluka": (g("primaryTaluka") or ""),
                    "latitude": g("latitude"), "longitude": g("longitude"),
                    "url": (g("url") or ""), "place_key": pk,
                    "layer": (g("layer") or ""),
                    "category": (g("categoryName") or g("categories/0") or ""),
                    "website": (g("website") or ""),
                })
        wb.close()
        picked = rng.sample(miss, min(per_district, len(miss))) if per_district else miss
        rows.extend(picked)
        jd.out(f"[load] {district}: available_missing={len(miss)} picked={len(picked)}")
    # interleave by district
    groups = {}
    for r in rows:
        groups.setdefault(r["district"], []).append(r)
    inter = []
    for k in range(max((len(v) for v in groups.values()), default=0)):
        for d in sorted(groups):
            if k < len(groups[d]):
                inter.append(groups[d][k])
    with open(cache_path, "w", encoding="utf-8") as f:
        for r in inter:
            f.write(json.dumps(r, ensure_ascii=False) + "\n")
    return inter


def process_row(row, session, delay_min, delay_max):
    title = row["title"]
    district = row["district"]
    if not title or len(jd.norm_name(title)) < 2:
        return {"key": (district, row.get("place_key"), title), "row": row, "status": "skip_empty_title", "candidates": 0}
    slugs = jd.DISTRICT_SLUGS.get(district, [district.replace("_", " ").title().replace(" ", "-")])
    cands = []
    used_slug = slugs[0]
    for slug in slugs:
        try:
            pp, cands, u, status = jd.search_jd(session, slug, title)
        except Exception as e:
            pp, cands, u, status = None, [], "", f"err:{e}"
        if cands:
            used_slug = slug
            break
        time.sleep(0.4)
    now = time.strftime("%Y-%m-%d %H:%M:%S")
    if not cands:
        return {"key": (district, row.get("place_key"), title), "row": row, "status": "no_jd_results",
                "used_slug": used_slug, "candidates": 0, "at": now}
    cand, conf, exact = jd.match_candidate(row, cands)
    if cand is None or not conf.startswith("high"):
        return {
            "key": (district, row.get("place_key"), title), "row": row,
            "status": "unmatched" if cand is None else "weak_match",
            "reason": conf, "used_slug": used_slug, "candidates": len(cands),
            "top_candidates": [
                {"name": c["name"], "area": c["area"], "city": c["dcity"], "lat": c["lat"], "lon": c["lon"], "V": c["VNumber"], "call": c["cancall"]}
                for c in cands[:4]
            ],
            "at": now,
        }
    vraw = cand.get("VNumber") or ""
    phone10, kind, raw = jd.clean_phone(vraw) if vraw else ("", "", "")
    callable_ = bool(cand.get("cancall"))
    if phone10 and kind.startswith("real"):
        status = "recovered_real"
    elif phone10:
        status = "recovered_virtual_direct"
    elif callable_:
        status = "matched_virtual_click_needed"
    else:
        status = "matched_no_number"
    return {
        "key": (district, row.get("place_key"), title), "row": row, "status": status,
        "confidence": conf, "exact": exact, "used_slug": used_slug,
        "jd": {
            "idx": cand.get("idx", 0), "name": cand["name"], "docid": cand["docid"],
            "weburl": cand["weburl"], "area": cand["area"], "loccity": cand["loccity"],
            "dcity": cand["dcity"], "lat": cand["lat"], "lon": cand["lon"],
            "VNumber_raw": vraw, "cancall": cand["cancall"],
            "callalocation": cand["callalocation"], "hcatid": cand["hcatid"],
            "ask_mobile": cand["ask_mobile"],
        },
        "recovered_phone": phone10, "phone_kind": kind, "recovered_raw": raw, "at": now,
    }


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--tag", default="batch1000")
    ap.add_argument("--per-district", type=int, default=28)
    ap.add_argument("--limit", type=int, default=1000)
    ap.add_argument("--seed", type=int, default=20261218)
    ap.add_argument("--workers", type=int, default=2)
    ap.add_argument("--delay-min", type=float, default=0.8)
    ap.add_argument("--delay-max", type=float, default=1.5)
    args = ap.parse_args()
    os.makedirs(OUT, exist_ok=True)
    cache = os.path.join(OUT, f"missing_rows_{args.tag}.jsonl")
    if os.path.exists(cache):
        rows = [json.loads(l) for l in open(cache, encoding="utf-8") if l.strip()]
        jd.out(f"[batch] loaded cached {len(rows)} rows")
    else:
        done = load_all_done_keys()
        jd.out(f"[batch] excluding {len(done)} previously processed rows")
        rows = load_missing_excluding(args.per_district, args.seed, done, cache)
        jd.out(f"[batch] sampled {len(rows)} rows -> {cache}")
    if args.limit:
        rows = rows[:args.limit]
    results_path = os.path.join(OUT, f"results_{args.tag}.jsonl")
    done_keys = jd.load_done(results_path)
    todo = []
    for r in rows:
        key = (r.get("district"), r.get("place_key"), r.get("title"))
        if key not in done_keys:
            todo.append(r)
    jd.out(f"[batch] tag={args.tag} rows={len(rows)} already_done={len(rows)-len(todo)} todo={len(todo)} workers={args.workers}")

    tls = threading.local()
    def get_session():
        s = getattr(tls, "session", None)
        if s is None:
            s = requests.Session()
            s.headers.update(jd.HEADERS)
            try:
                s.get("https://www.justdial.com/", timeout=25)
            except Exception:
                pass
            tls.session = s
        return s

    lock = threading.Lock()
    counts = {"done": 0, "matched": 0, "real": 0, "virt": 0, "none": 0, "err": 0}
    t0 = time.time()

    def worker(row):
        s = get_session()
        try:
            rec = process_row(row, s, args.delay_min, args.delay_max)
        except Exception as e:
            rec = {"key": (row.get("district"), row.get("place_key"), row.get("title")), "row": row,
                   "status": "error", "error": str(e), "at": time.strftime("%Y-%m-%d %H:%M:%S")}
        time.sleep(random.uniform(args.delay_min, args.delay_max))
        return rec

    with open(results_path, "a", encoding="utf-8") as fout:
        if args.workers <= 1:
            for row in todo:
                rec = worker(row)
                fout.write(json.dumps(rec, ensure_ascii=False) + "\n")
                fout.flush()
                with lock:
                    counts["done"] += 1
                    st = rec.get("status", "")
                    if st in ("recovered_real", "recovered_virtual_direct") or rec.get("recovered_phone"):
                        counts["matched"] += 1
                        if str(rec.get("phone_kind", "")).startswith("real"):
                            counts["real"] += 1
                        else:
                            counts["virt"] += 1
                    elif st in ("matched_virtual_click_needed", "matched_no_number"):
                        counts["matched"] += 1
                    if st == "error":
                        counts["err"] += 1
                    if counts["done"] % 25 == 0:
                        jd.out(f"[batch] done={counts['done']}/{len(todo)} matched={counts['matched']} real={counts['real']} virt_direct={counts['virt']} elapsed={(time.time()-t0)/60:.1f}m")
        else:
            with ThreadPoolExecutor(max_workers=args.workers) as ex:
                futs = {ex.submit(worker, row): row for row in todo}
                for fut in as_completed(futs):
                    rec = fut.result()
                    fout.write(json.dumps(rec, ensure_ascii=False) + "\n")
                    fout.flush()
                    with lock:
                        counts["done"] += 1
                        st = rec.get("status", "")
                        if st in ("recovered_real", "recovered_virtual_direct") or rec.get("recovered_phone"):
                            counts["matched"] += 1
                            if str(rec.get("phone_kind", "")).startswith("real"):
                                counts["real"] += 1
                            else:
                                counts["virt"] += 1
                        elif st in ("matched_virtual_click_needed", "matched_no_number"):
                            counts["matched"] += 1
                        if st == "error":
                            counts["err"] += 1
                        if counts["done"] % 25 == 0 or counts["done"] == len(todo):
                            jd.out(f"[batch] done={counts['done']}/{len(todo)} matched={counts['matched']} real={counts['real']} virt_direct={counts['virt']} err={counts['err']} elapsed={(time.time()-t0)/60:.1f}m")
    jd.out(f"[batch] SEARCH DONE {counts} elapsed={(time.time()-t0)/60:.1f}m")


if __name__ == "__main__":
    main()
