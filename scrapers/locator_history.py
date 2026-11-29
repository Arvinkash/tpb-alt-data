"""
Locator history (month, brand, total listings, FRE in-stock) from every source available, plus locator / Nielsen ratios.

Sources (reference/ is read-only, never modified):
  - ALP website locator, weekly Mar 29 - Jun 28 2026 (tracked by Needham), and Nielsen-tracked store series
    (Needham quarter averages Q3'25-Q2'26): reference/model/TPB_Final_Pitch_MODL_V2.xlsx, 'Store Data Raw'
  - Nov 6 2026 store-level file: reference/alt_data/part2/tpb_store_overlap_2026-11-06.csv
  - Our scrapes: data/locator/{fre,alp}/<date>.csv (raw listing counts, Rite Aid included)
  - Wayback snapshots, if `python -m scrapers.wayback fre|alp` has been run: data/wayback/locator_history_wayback.csv
Monthly value = last reading in the month.  Ratio = locator quarter average / Nielsen quarter average (same quarter only).

Run:  python -m scrapers.locator_history
Output: data/wayback/locator_history.csv, data/wayback/locator_vs_nielsen.csv
"""
import glob
import openpyxl, pandas as pd
from .common import DATA, ROOT

def main():
    rows = []
    ws = openpyxl.load_workbook(ROOT / "reference/model/TPB_Final_Pitch_MODL_V2.xlsx", read_only=True, data_only=True)["Store Data Raw"]
    sd = list(ws.iter_rows(values_only=True))
    for r in sd[5:40]:
        if hasattr(r[5], "year") and isinstance(r[7], (int, float)):
            rows.append({"date": r[5].date(), "brand": "ALP", "listings": r[7], "fre_in_stock": None,
                         "source": "ALP website locator via Needham (model Store Data Raw)"})
    nov = pd.read_csv(ROOT / "reference/alt_data/part2/tpb_store_overlap_2026-11-06.csv", dtype=str)
    d6 = pd.Timestamp("2026-11-06").date()
    rows += [{"date": d6, "brand": "FRE", "listings": int(nov.fre_url.notna().sum()), "fre_in_stock": int((nov.fre_in_stock == "Y").sum()),
              "source": "Nov 6 store file (Rite Aid removed, duplicates merged)"},
             {"date": d6, "brand": "ALP", "listings": int(nov.alp_store_id.notna().sum()), "fre_in_stock": None, "source": "Nov 6 store file"}]
    for b in ["fre", "alp"]:
        for f in sorted(glob.glob(str(DATA / f"locator/{b}/20*.csv"))):
            d = pd.read_csv(f, dtype=str)
            rows.append({"date": pd.Timestamp(f.split("/")[-1][:10]).date(), "brand": b.upper(), "listings": len(d),
                         "fre_in_stock": int((d.in_stock == "Y").sum()) if "in_stock" in d else None, "source": "our scrape (raw)"})
    wb = DATA / "wayback/locator_history_wayback.csv"
    if wb.exists():
        w = pd.read_csv(wb)
        rows += [{"date": pd.Timestamp(m + "-28").date(), "brand": b, "listings": s, "fre_in_stock": i, "source": "Wayback"}
                 for m, b, s, i in zip(w.month, w.brand, w.stores, w.get("in_stock", [None] * len(w)))]
    h = pd.DataFrame(rows).sort_values(["brand", "date"])
    h["month"] = pd.to_datetime(h.date).dt.to_period("M").astype(str)
    monthly = h.groupby(["brand", "month"]).tail(1)[["month", "brand", "listings", "fre_in_stock", "source", "date"]]
    (DATA / "wayback").mkdir(parents=True, exist_ok=True)
    monthly.to_csv(DATA / "wayback/locator_history.csv", index=False)

    # Nielsen quarter averages (Needham) from the model sheet
    hdr = sd[4]; qcols = {j: hdr[j] for j in range(len(hdr)) if isinstance(hdr[j], str) and "'" in hdr[j]}
    niel = {}
    start = next(i for i, r in enumerate(sd) if isinstance(r[15], str) and r[15].startswith("NEEDHAM"))
    for r in sd[start:]:
        if r[15] in ("FRE - quarter average", "ALP - quarter average") and niel.get(r[15][:3]) is None:
            niel[r[15][:3]] = {qcols[j]: r[j] for j in qcols if isinstance(r[j], (int, float))}
    h["q"] = pd.to_datetime(h.date).dt.to_period("Q").map(lambda p: f"Q{p.quarter}'{str(p.year)[2:]}")
    out = []
    for b in ["FRE", "ALP"]:
        for q, g in h[h.brand == b].groupby("q"):
            n = niel.get(b, {}).get(q)
            out.append({"brand": b, "quarter": q, "locator_avg": round(g.listings.mean()), "locator_readings": len(g),
                        "fre_in_stock_avg": round(g.fre_in_stock.dropna().mean()) if g.fre_in_stock.notna().any() else None,
                        "nielsen_avg": n, "locator_to_nielsen": round(g.listings.mean() / n, 2) if n else None})
        for q, n in niel.get(b, {}).items():
            if not any(o["brand"] == b and o["quarter"] == q for o in out):
                out.append({"brand": b, "quarter": q, "locator_avg": None, "locator_readings": 0, "fre_in_stock_avg": None,
                            "nielsen_avg": n, "locator_to_nielsen": None})
    r = pd.DataFrame(out)
    r["qsort"] = r.quarter.str[-2:] + r.quarter.str[1]
    r = r.sort_values(["brand", "qsort"]).drop(columns="qsort")
    r.to_csv(DATA / "wayback/locator_vs_nielsen.csv", index=False)
    print("Monthly locator history:\n", monthly.drop(columns="date").to_string(index=False))
    print("\nLocator vs Nielsen (Needham) by quarter:\n", r.to_string(index=False))

if __name__ == "__main__":
    main()
