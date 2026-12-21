import json, os, sys, io
import pandas as pd

OUT = r"C:\Users\Nom\Evaara-Scraper-\google_scraper\phone_recovery_justdial_20261217"
TAG = "pilot3"
results_p = os.path.join(OUT, f"results_{TAG}.jsonl")
reveal_p = os.path.join(OUT, f"revealed_{TAG}.jsonl")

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
        "district": row.get("district", ""),
        "title": row.get("title", ""),
        "recovered_phone": phone,
        "phone_kind": kind,
        "phone_source": "justdial" if phone else "",
        "status": final_status,
        "confidence": r.get("confidence", ""),
        "jd_name": jd.get("name", "") or rev.get("jd_name", ""),
        "jd_area": jd.get("area", ""),
        "jd_city": jd.get("loccity", "") or jd.get("dcity", ""),
        "jd_lat": jd.get("lat", ""),
        "jd_lon": jd.get("lon", ""),
        "jd_url": ("https://www.justdial.com/" + jd.get("weburl", "")) if jd.get("weburl") else "",
        "google_url": row.get("url", ""),
        "google_lat": row.get("latitude", ""),
        "google_lon": row.get("longitude", ""),
        "locality": row.get("state", ""),
        "note": rev.get("note", "") or r.get("reason", ""),
        "attempted_at": r.get("at", ""),
    })

df = pd.DataFrame(rows)
rec = df[df["recovered_phone"] != ""].copy()
print("attempted", len(df), "recovered", len(rec), "by kind", rec["phone_kind"].value_counts().to_dict())
print("status counts", df["status"].value_counts().to_dict())
print(rec[["district", "title", "recovered_phone", "phone_kind", "jd_name", "jd_area"]].to_string(index=False))

cols = ["district", "title", "recovered_phone", "phone_kind", "phone_source", "status", "confidence",
        "jd_name", "jd_area", "jd_city", "jd_lat", "jd_lon", "jd_url", "google_url", "google_lat", "google_lon", "locality", "note", "attempted_at"]
rec = rec[cols].sort_values(["district", "title"])
df = df[cols].sort_values(["district", "title"])

# Combined workbook
combined = os.path.join(OUT, "JustDial_Recovered_100.xlsx")
with pd.ExcelWriter(combined, engine="openpyxl") as xw:
    rec.to_excel(xw, sheet_name="recovered", index=False)
    df.to_excel(xw, sheet_name="attempted_100", index=False)
print("wrote", combined)

# Raw jsonl of recovered
with open(os.path.join(OUT, "recovered_phones_100.jsonl"), "w", encoding="utf-8") as f:
    for _, x in rec.iterrows():
        f.write(json.dumps(x.to_dict(), ensure_ascii=False) + "\n")

# Per-district workbooks for all 36 districts
by_dir = os.path.join(OUT, "by_district")
os.makedirs(by_dir, exist_ok=True)
districts = sorted(set(df["district"]))
for d in districts:
    dd = rec[rec["district"] == d]
    p = os.path.join(by_dir, f"{d}_justdial_recovered.xlsx")
    dd.to_excel(p, index=False)

# per district summary
summary = df.groupby("district").apply(lambda g: pd.Series({
    "attempted": len(g),
    "matched": int((g["status"].str.startswith("matched") | g["status"].str.startswith("recovered")).sum()),
    "recovered": int((g["recovered_phone"] != "").sum()),
    "no_number": int((g["status"] == "matched_no_number").sum()),
    "unmatched": int((g["status"] == "unmatched").sum()),
    "real": int(g["phone_kind"].str.startswith("real").sum()),
    "jd_virtual": int(g["phone_kind"].str.startswith("jd_virtual").sum()),
}), include_groups=False).reset_index()
summary.to_excel(os.path.join(OUT, "per_district_summary_100.xlsx"), index=False)
print(summary.to_string(index=False))

md = []
md.append("# JustDial Missing-Phone Recovery — Pilot (100 shops, all 36 districts)\n")
md.append(f"- Shops attempted: **{len(df)}**")
md.append(f"- Exact JustDial matches: **{int((df['status'].isin(['recovered_jd_virtual','recovered_real','matched_no_number','matched_number_not_revealed'])).sum())}**")
md.append(f"- Phone numbers recovered and saved: **{len(rec)}**")
md.append(f"- Recovered real/direct mobiles: **{int(rec['phone_kind'].str.startswith('real').sum())}**")
md.append(f"- Recovered JustDial virtual numbers (0794...): **{int(rec['phone_kind'].str.startswith('jd_virtual').sum())}**")
md.append(f"- Matched but no number shown: **{int((df['status']=='matched_no_number').sum())}**")
md.append(f"- No JustDial match: **{int((df['status']=='unmatched').sum())}**\n")
md.append("> Note: Most JustDial listings only expose a JustDial call-routing/virtual number (starts with 0794), not the shop's direct mobile. Real numbers appear rarely in the search payload.\n")
md.append("## Recovered numbers\n")
md.append(rec[["district", "title", "recovered_phone", "phone_kind", "jd_name", "jd_area"]].to_markdown(index=False))
md.append("\n## Files\n")
md.append("- `JustDial_Recovered_100.xlsx` — recovered + all 100 attempted rows")
md.append("- `recovered_phones_100.jsonl` — raw recovered rows")
md.append("- `per_district_summary_100.xlsx` — per-district attempt/recovery counts")
md.append("- `by_district/<district>_justdial_recovered.xlsx` — per-district recovered numbers")
with open(os.path.join(OUT, "JustDial_Recovery_Summary_100.md"), "w", encoding="utf-8") as f:
    f.write("\n".join(md))
print("wrote summary md")
