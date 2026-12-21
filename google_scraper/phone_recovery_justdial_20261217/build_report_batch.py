import json, os, sys, argparse
import pandas as pd

OUT = r"C:\Users\Nom\Evaara-Scraper-\google_scraper\phone_recovery_justdial_20261217"

COLS = ["district", "title", "recovered_phone", "phone_kind", "phone_source", "status", "confidence",
        "jd_name", "jd_area", "jd_city", "jd_lat", "jd_lon", "jd_url", "google_url", "google_lat", "google_lon",
        "locality", "note", "attempted_at"]


def build(tag: str, label: str):
    results_p = os.path.join(OUT, f"results_{tag}.jsonl")
    reveal_p = os.path.join(OUT, f"revealed_{tag}.jsonl")
    results = [json.loads(l) for l in open(results_p, encoding="utf-8") if l.strip()]
    reveals = {}
    if os.path.exists(reveal_p):
        for l in open(reveal_p, encoding="utf-8"):
            if l.strip():
                d = json.loads(l)
                reveals[(d.get("district"), d.get("place_key"), d.get("title"))] = d
    rows = []
    for r in results:
        row = r.get("row", {})
        jd = r.get("jd", {}) or {}
        key = (row.get("district"), row.get("place_key"), row.get("title"))
        rev = reveals.get(key, {})
        phone = r.get("recovered_phone") or rev.get("recovered_phone") or ""
        kind = r.get("phone_kind") or rev.get("phone_kind") or ""
        status = r.get("status", "")
        if phone:
            final_status = "recovered_real" if kind.startswith("real") else "recovered_jd_virtual"
        elif status == "matched_virtual_click_needed":
            final_status = "matched_number_not_revealed"
        else:
            final_status = status
        rows.append({
            "district": row.get("district", ""), "title": row.get("title", ""),
            "recovered_phone": phone, "phone_kind": kind,
            "phone_source": "justdial" if phone else "", "status": final_status,
            "confidence": r.get("confidence", ""),
            "jd_name": jd.get("name", "") or rev.get("jd_name", ""),
            "jd_area": jd.get("area", ""),
            "jd_city": jd.get("loccity", "") or jd.get("dcity", ""),
            "jd_lat": jd.get("lat", ""), "jd_lon": jd.get("lon", ""),
            "jd_url": ("https://www.justdial.com/" + jd.get("weburl", "")) if jd.get("weburl") else "",
            "google_url": row.get("url", ""), "google_lat": row.get("latitude", ""),
            "google_lon": row.get("longitude", ""), "locality": row.get("state", ""),
            "note": rev.get("note", "") or r.get("reason", ""), "attempted_at": r.get("at", ""),
        })
    df = pd.DataFrame(rows)
    rec = df[df["recovered_phone"] != ""].copy()
    rec = rec[COLS].sort_values(["district", "title"])
    df = df[COLS].sort_values(["district", "title"])
    print(f"[{tag}] attempted={len(df)} recovered={len(rec)} kinds={rec['phone_kind'].value_counts().to_dict()}")
    print("status:", df["status"].value_counts().to_dict())

    combined = os.path.join(OUT, f"JustDial_Recovered_{label}.xlsx")
    with pd.ExcelWriter(combined, engine="openpyxl") as xw:
        rec.to_excel(xw, sheet_name="recovered", index=False)
        df.to_excel(xw, sheet_name=f"attempted_{len(df)}", index=False)
    with open(os.path.join(OUT, f"recovered_phones_{label}.jsonl"), "w", encoding="utf-8") as f:
        for _, x in rec.iterrows():
            f.write(json.dumps(x.to_dict(), ensure_ascii=False) + "\n")

    by_dir = os.path.join(OUT, f"by_district_{label}")
    os.makedirs(by_dir, exist_ok=True)
    for d in sorted(set(df["district"])):
        rec[rec["district"] == d].to_excel(os.path.join(by_dir, f"{d}_justdial_recovered.xlsx"), index=False)

    summary = df.groupby("district").apply(lambda g: pd.Series({
        "attempted": len(g),
        "matched": int((g["status"].str.startswith("matched") | g["status"].str.startswith("recovered")).sum()),
        "recovered": int((g["recovered_phone"] != "").sum()),
        "real": int(g["phone_kind"].str.startswith("real").sum()),
        "jd_virtual": int(g["phone_kind"].str.startswith("jd_virtual").sum()),
        "no_number": int((g["status"] == "matched_no_number").sum()),
        "unmatched_or_none": int((g["status"].isin(["unmatched", "no_jd_results", "weak_match"])).sum()),
    }), include_groups=False).reset_index()
    summary.to_excel(os.path.join(OUT, f"per_district_summary_{label}.xlsx"), index=False)

    md = [f"# JustDial Missing-Phone Recovery — {label} batch\n",
          f"- Shops attempted: **{len(df)}**",
          f"- Exact JustDial matches: **{int((df['status'].isin(['recovered_real','recovered_jd_virtual','matched_no_number','matched_number_not_revealed'])).sum())}**",
          f"- Phone numbers recovered: **{len(rec)}**",
          f"- Direct real mobiles: **{int(rec['phone_kind'].str.startswith('real').sum())}**",
          f"- JustDial virtual numbers (0794...): **{int(rec['phone_kind'].str.startswith('jd_virtual').sum())}**",
          f"- Matched but no number shown: **{int((df['status']=='matched_no_number').sum())}**",
          f"- Not recovered: **{int((df['recovered_phone']=='').sum())}**\n",
          "> Virtual numbers are JustDial call-routing numbers, not direct shop mobiles.\n",
          "## Recovered numbers\n",
          rec[["district", "title", "recovered_phone", "phone_kind", "jd_name", "jd_area"]].to_markdown(index=False),
          "\n## Files\n",
          f"- `JustDial_Recovered_{label}.xlsx` — recovered + all attempted rows",
          f"- `recovered_phones_{label}.jsonl` — raw recovered rows",
          f"- `per_district_summary_{label}.xlsx` — per-district counts",
          f"- `by_district_{label}/<district>_justdial_recovered.xlsx` — per-district recovered numbers"]
    with open(os.path.join(OUT, f"JustDial_Recovery_Summary_{label}.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(md))
    print(f"wrote {combined} and summary md")
    return rec, df


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--tag", default="batch1000")
    ap.add_argument("--label", default="1000")
    a = ap.parse_args()
    build(a.tag, a.label)
