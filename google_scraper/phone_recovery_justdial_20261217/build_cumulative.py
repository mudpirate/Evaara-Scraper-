import json, os
import pandas as pd

OUT = r"C:\Users\Nom\Evaara-Scraper-\google_scraper\phone_recovery_justdial_20261217"
TAGS = [("pilot3", "100"), ("batch1000", "1000")]
COLS = ["batch", "district", "title", "recovered_phone", "phone_kind", "phone_source", "status", "confidence",
        "jd_name", "jd_area", "jd_city", "jd_url", "google_url", "locality", "note", "attempted_at"]

rows = []
seen = set()
for tag, label in TAGS:
    res = [json.loads(l) for l in open(os.path.join(OUT, f"results_{tag}.jsonl"), encoding="utf-8") if l.strip()]
    rev = {}
    rp = os.path.join(OUT, f"revealed_{tag}.jsonl")
    if os.path.exists(rp):
        for l in open(rp, encoding="utf-8"):
            if l.strip():
                d = json.loads(l)
                rev[(d.get("district"), d.get("place_key"), d.get("title"))] = d
    for r in res:
        row = r.get("row", {})
        jd = r.get("jd", {}) or {}
        key = (row.get("district"), row.get("place_key"), row.get("title"))
        if key in seen:
            continue
        seen.add(key)
        rv = rev.get(key, {})
        phone = r.get("recovered_phone") or rv.get("recovered_phone") or ""
        kind = r.get("phone_kind") or rv.get("phone_kind") or ""
        status = r.get("status", "")
        if phone:
            status = "recovered_real" if kind.startswith("real") else "recovered_jd_virtual"
        rows.append({
            "batch": label, "district": row.get("district", ""), "title": row.get("title", ""),
            "recovered_phone": phone, "phone_kind": kind, "phone_source": "justdial" if phone else "",
            "status": status, "confidence": r.get("confidence", ""),
            "jd_name": jd.get("name", "") or rv.get("jd_name", ""), "jd_area": jd.get("area", ""),
            "jd_city": jd.get("loccity", "") or jd.get("dcity", ""),
            "jd_url": ("https://www.justdial.com/" + jd.get("weburl", "")) if jd.get("weburl") else "",
            "google_url": row.get("url", ""), "locality": row.get("state", ""),
            "note": rv.get("note", "") or r.get("reason", ""), "attempted_at": r.get("at", ""),
        })
df = pd.DataFrame(rows)[COLS].sort_values(["district", "title"])
rec = df[df["recovered_phone"] != ""].copy()
print("cumulative attempted", len(df), "recovered", len(rec), rec["phone_kind"].value_counts().to_dict())

with pd.ExcelWriter(os.path.join(OUT, "JustDial_Recovered_Combined.xlsx"), engine="openpyxl") as xw:
    rec.to_excel(xw, sheet_name="recovered", index=False)
    df.to_excel(xw, sheet_name="all_attempted", index=False)

by_dir = os.path.join(OUT, "by_district_combined")
os.makedirs(by_dir, exist_ok=True)
for d in sorted(set(df["district"])):
    rec[rec["district"] == d].to_excel(os.path.join(by_dir, f"{d}_justdial_recovered.xlsx"), index=False)

summary = df.groupby("district").apply(lambda g: pd.Series({
    "attempted": len(g),
    "matched": int(g["status"].str.startswith(("matched", "recovered")).sum()),
    "recovered": int((g["recovered_phone"] != "").sum()),
    "real": int(g["phone_kind"].str.startswith("real").sum()),
    "jd_virtual": int(g["phone_kind"].str.startswith("jd_virtual").sum()),
}), include_groups=False).reset_index()
summary.to_excel(os.path.join(OUT, "per_district_summary_combined.xlsx"), index=False)
print(summary.to_string(index=False))
