"""
Store-level change report: today's locator snapshots vs the Nov 6, 2026 store-overlap file.

Baseline: reference/alt_data/part2/tpb_store_overlap_2026-11-06.csv (read-only; never modified).
Keys: FRE = locator page URL path (stable per store); ALP = Stockist location id.
Like-for-like cleaning applied to today's FRE data, matching the baseline's notes: Rite Aid listings
dropped (chain closed) and listings sharing one URL collapsed (in stock if any copy is in stock).
Chain names for both dates come from the same rules (fre_locator.chain), so chain changes are consistent.
Re-listings: a new key within 100 m of a store of the same brand already listed on Nov 6 is a re-listing (same store
under a new id; the old id usually stays), not a new location. ALP re-listed ~1,350 stores this way in Nov 2026.

Run:  python -m scrapers.changes_vs_baseline [today_date]
Output: data/locator/changes_vs_nov6_<date>.xlsx (summary, by state, by chain) and
        data/locator/{fre,alp}/{adds,drops,flips}_vs_nov6_<date>.csv (store lists)
"""
import sys, glob
import pandas as pd
from .common import DATA, ROOT
from .fre_locator import chain
from .alp_locator import norm_state
from .universe import nearest_within

BASE = ROOT / "reference/alt_data/part2/tpb_store_overlap_2026-11-06.csv"

def latest(brand, date=None):
    return sorted(glob.glob(str(DATA / f"locator/{brand}/{date or '20'}*.csv")))[-1]

def main():
    date = sys.argv[1] if len(sys.argv) > 1 else None
    nov = pd.read_csv(BASE, dtype=str)
    # ---- FRE
    nf = nov[nov.fre_url.notna()].copy()
    nf["key"] = nf.fre_url.str.replace(r"^https?://[^/]+", "", regex=True).str.rstrip("/")
    nf = nf.assign(name=nf.fre_name, in_stock=nf.fre_in_stock, lat=nf.map_lat, lon=nf.map_lon)[["key", "name", "state", "city", "street", "in_stock", "lat", "lon"]]
    tf_path = latest("fre", date); tf = pd.read_csv(tf_path, dtype=str)
    rite = tf.name.str.upper().str.contains("RITE AID", na=False)
    n_rite = int(rite.sum()); tf = tf[~rite].copy()
    tf["key"] = tf.url.str.rstrip("/")
    tf["y"] = (tf.in_stock == "Y")
    tf = tf.sort_values("y", ascending=False).drop_duplicates("key")   # any copy in stock => in stock
    tf = tf.rename(columns={"address": "street"})[["key", "name", "state", "city", "street", "in_stock", "lat", "lon"]]
    # ---- ALP
    na = nov[nov.alp_store_id.notna()].copy()
    na = na.assign(key=na.alp_store_id, name=na.alp_name, lat=na.map_lat, lon=na.map_lon)[["key", "name", "state", "city", "street", "lat", "lon"]]
    ta = pd.read_csv(latest("alp", date), dtype=str).rename(columns={"location_id": "key", "address": "street"})
    ta["state"] = ta.state.map(norm_state)
    ta = ta[["key", "name", "state", "city", "street", "lat", "lon"]]
    tag = tf_path.split("/")[-1][:10]
    out_rows, states, chains = [], [], []
    for brand, old, new in [("FRE", nf, tf), ("ALP", na, ta)]:
        for d in (old, new): d["chain"] = d.name.map(chain)
        adds = new[~new.key.isin(old.key)].copy(); drops = old[~old.key.isin(new.key)]
        j = nearest_within(pd.to_numeric(adds.lat, errors="coerce").values, pd.to_numeric(adds.lon, errors="coerce").values,
                           pd.to_numeric(old.lat, errors="coerce").values, pd.to_numeric(old.lon, errors="coerce").values, 100)
        adds["relisting"] = j >= 0
        adds["relisting_of"] = [old.name.values[k] if k >= 0 else None for k in j]
        relist = adds[adds.relisting]; adds_new = adds[~adds.relisting]
        m = old.merge(new, on="key", suffixes=("_nov", "_now"))
        row = {"brand": brand, "nov_listings": len(old), "today_listings": len(new), "net_change": len(new) - len(old),
               "new_keys": len(adds), "relistings (within 100 m of a Nov 6 store)": len(relist),
               "new_locations": len(adds_new), "drops": len(drops),
               "net_new_locations": len(adds_new) - len(drops),
               "net_new_locations_%": round(100 * (len(adds_new) - len(drops)) / len(old), 2),
               "churn_% (drops/nov)": round(100 * len(drops) / len(old), 2)}
        frames = {"adds": adds, "drops": drops}
        adds = adds_new   # state / chain tables count new locations only
        if brand == "FRE":
            out_ = m[(m.in_stock_nov == "Y") & (m.in_stock_now != "Y")]; in_ = m[(m.in_stock_nov != "Y") & (m.in_stock_now == "Y")]
            row.update({"nov_in_stock": int((old.in_stock == "Y").sum()), "today_in_stock": int((new.in_stock == "Y").sum()),
                        "flips_to_out_of_stock": len(out_), "flips_to_in_stock": len(in_),
                        "new_locations_in_stock": int((adds.in_stock == "Y").sum()),
                        "drops_were_in_stock": int((drops.in_stock == "Y").sum())})
            frames["flips"] = pd.concat([out_.assign(flip="to_out_of_stock"), in_.assign(flip="to_in_stock")])
            st_extra = {"to_out": out_.groupby("state_nov").size(), "to_in": in_.groupby("state_nov").size()}
            ch_extra = {"to_out": out_.groupby("chain_nov").size(), "to_in": in_.groupby("chain_nov").size()}
        else:
            st_extra = ch_extra = {}
        out_rows.append(row)
        for name, f in frames.items():
            f.to_csv(DATA / f"locator/{brand.lower()}/{name}_vs_nov6_{tag}.csv", index=False)
        for dim, extra, acc in [("state", st_extra, states), ("chain", ch_extra, chains)]:
            t = pd.DataFrame({"nov": old.groupby(dim).size(), "today_listings": new.groupby(dim).size(),
                              "relistings": relist.groupby(dim).size(),
                              "adds": adds.groupby(dim).size(), "drops": drops.groupby(dim).size(),
                              **{f"flips_{k}": v.rename_axis(dim) for k, v in extra.items()}}).fillna(0).astype(int)
            t["net"] = t.adds - t.drops
            t["net_%"] = (100 * t.net / t.nov.where(t.nov > 0)).round(1)
            acc.append(t.assign(brand=brand).reset_index().rename(columns={"index": dim}))
    summ = pd.DataFrame(out_rows)
    st = pd.concat(states); ch = pd.concat(chains)
    out = DATA / f"locator/changes_vs_nov6_{tag}.xlsx"
    with pd.ExcelWriter(out) as w:
        summ.to_excel(w, sheet_name="summary", index=False)
        st.sort_values(["brand", "adds"], ascending=[True, False]).to_excel(w, sheet_name="by_state", index=False)
        ch.sort_values(["brand", "today_listings"], ascending=[True, False]).to_excel(w, sheet_name="by_chain", index=False)
    pd.set_option("display.width", 200)
    print(f"Rite Aid listings excluded from today's FRE (closed chain, also excluded in Nov): {n_rite}\n")
    print(summ.T.to_string(header=False))
    for b in ["FRE", "ALP"]:
        cols = ["state", "nov", "relistings", "adds", "drops", "net", "net_%"] + (["flips_to_out", "flips_to_in"] if b == "FRE" else [])
        s = st[st.brand == b]
        print(f"\n{b} by state - top 12 by net change:\n", s.sort_values("net", ascending=False)[cols].head(12).to_string(index=False))
        print(f"{b} states with most drops:\n", s.sort_values("drops", ascending=False)[cols].head(5).to_string(index=False))
        c = ch[ch.brand == b]
        cc = ["chain", "nov", "relistings", "adds", "drops", "net"] + (["flips_to_out", "flips_to_in"] if b == "FRE" else [])
        print(f"\n{b} by chain - top 10 by new locations:\n", c.sort_values("adds", ascending=False)[cc].head(10).to_string(index=False))
    print("\nsaved", out)

if __name__ == "__main__":
    main()
