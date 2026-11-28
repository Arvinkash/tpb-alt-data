"""
Locator panel: compare two store-locator snapshots and log adds / drops / stock flips.

Works on the CSVs your existing scrapers write (fre_store_snapshot.py, alp_store_snapshot.py).
Save each run as data/locator/<brand>/<YYYY-MM-DD>.csv. Needs a stable ID column
(default 'location_id'); optional 'in_stock' column (Y/N) and 'state'.

Run:  python -m scrapers.locator_diff fre          # diffs the two newest snapshots
      python -m scrapers.locator_diff alp --id store_id
Appends a summary row to data/locator/<brand>/panel.csv for charting.
"""
import argparse
import pandas as pd
from .common import DATA

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("brand")
    ap.add_argument("--id", default="location_id")
    a = ap.parse_args()
    d = DATA / "locator" / a.brand
    snaps = sorted(p for p in d.glob("20*.csv"))
    if len(snaps) < 2:
        print(f"Need 2+ snapshots in {d}; nothing to diff yet."); return
    old, new = (pd.read_csv(p, dtype=str) for p in snaps[-2:])
    k = a.id
    adds = new[~new[k].isin(old[k])]
    drops = old[~old[k].isin(new[k])]
    both = old.merge(new, on=k, suffixes=("_old", "_new"))
    flips_out = flips_in = pd.DataFrame()
    if "in_stock_old" in both:
        flips_out = both[(both.in_stock_old == "Y") & (both.in_stock_new != "Y")]
        flips_in = both[(both.in_stock_old != "Y") & (both.in_stock_new == "Y")]
    tag = f"{snaps[-2].stem}_to_{snaps[-1].stem}"
    for name, frame in [("adds", adds), ("drops", drops), ("out_of_stock", flips_out), ("back_in_stock", flips_in)]:
        if len(frame): frame.to_csv(d / f"{name}_{tag}.csv", index=False)
    row = {"from": snaps[-2].stem, "to": snaps[-1].stem, "stores_old": len(old), "stores_new": len(new),
           "adds": len(adds), "drops": len(drops), "churn_rate": len(drops) / max(len(old), 1),
           "to_out_of_stock": len(flips_out), "to_in_stock": len(flips_in)}
    if "in_stock" in new: row["in_stock_new"] = int((new.in_stock == "Y").sum())
    panel = d / "panel.csv"
    pd.DataFrame([row]).to_csv(panel, mode="a", header=not panel.exists(), index=False)
    print(row)
    if "state" in new and len(adds):
        print("Top states for adds:\n", adds.state.value_counts().head(10).to_string())

if __name__ == "__main__":
    main()
