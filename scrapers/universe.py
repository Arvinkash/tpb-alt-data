"""
Outlet universe (Nov 6, 2026) loader, validator and today-flag updater.

reference/alt_data/tpb_universe_outlets_2026-11-06_csv.gz is read-only; nothing here writes to reference/.
Linking: universe.tpb_location_ids -> Nov 6 store file location_id -> FRE page URL / ALP Stockist id -> today's
locator files.  Stores added since Nov 6 are matched to an outlet by normalized street + zip, else the nearest core
outlet within 50 m; unmatched adds become new outlets (channel 'convenience_gas', core) so they still count.

Run:  python -m scrapers.universe      (validation report -> data/saturation/universe_validation.txt)
"""
import glob, re
import numpy as np, pandas as pd
from .common import DATA, ROOT

UNI = ROOT / "reference/alt_data/tpb_universe_outlets_2026-11-06_csv.gz"
NOV = ROOT / "reference/alt_data/part2/tpb_store_overlap_2026-11-06.csv"
SUB = [(r"\bSTREET\b", "ST"), (r"\bAVENUE\b", "AVE"), (r"\bROAD\b", "RD"), (r"\bHIGHWAY\b", "HWY"), (r"\bBOULEVARD\b", "BLVD"),
       (r"\bDRIVE\b", "DR"), (r"\bNORTH\b", "N"), (r"\bSOUTH\b", "S"), (r"\bEAST\b", "E"), (r"\bWEST\b", "W"), (r"\bLANE\b", "LN"),
       (r"\bPARKWAY\b", "PKWY"), (r"\b(SUITE|STE|UNIT)\b.*$", "")]

def addr_key(street, zip_):
    a = street.fillna("").str.upper().str.replace(r"[.,#]", " ", regex=True)
    for k, v in SUB: a = a.str.replace(k, v, regex=True)
    return a.str.split().str.join(" ") + "|" + zip_.fillna("").str[:5]

def load():
    u = pd.read_csv(UNI, dtype=str, compression="gzip")
    u["lat"] = pd.to_numeric(u.lat, errors="coerce"); u["lon"] = pd.to_numeric(u.lon, errors="coerce")
    u["core"] = u.core.str.upper().eq("TRUE")
    return u

def nearest_within(lat, lon, plat, plon, max_m):
    """For each point, index into plat/plon of the nearest point within max_m (grid search), else -1."""
    cells = {}
    for i, (a, b) in enumerate(zip(plat, plon)):
        if not np.isnan(a): cells.setdefault((int(a * 1000), int(b * 1000)), []).append(i)
    out = []
    for a, b in zip(lat, lon):
        best, bd = -1, max_m
        if not (np.isnan(a) or np.isnan(b)):
            ka, kb = int(a * 1000), int(b * 1000); cl = np.cos(np.radians(a))
            for da in (-1, 0, 1):
                for db in (-1, 0, 1):
                    for j in cells.get((ka + da, kb + db), []):
                        d = np.hypot((plat[j] - a) * 111000, (plon[j] - b) * 111000 * cl)
                        if d < bd: best, bd = j, d
        out.append(best)
    return np.array(out)

def today_flags(u, date=None):
    """Return u with fre_now, fre_in_stock_now, alp_now flags (+ appended outlets for unmatched new stores), and a stats dict."""
    nov = pd.read_csv(NOV, dtype=str)
    nov["fre_key"] = nov.fre_url.str.replace(r"^https?://[^/]+", "", regex=True).str.rstrip("/")
    link = u[["outlet_id", "tpb_location_ids"]].dropna().assign(loc=lambda d: d.tpb_location_ids.str.split("|")).explode("loc")
    link = link.merge(nov[["location_id", "fre_key", "alp_store_id"]], left_on="loc", right_on="location_id")
    pick = lambda b: sorted(glob.glob(str(DATA / f"locator/{b}/{date or '20'}*.csv")))[-1]
    tf = pd.read_csv(pick("fre"), dtype=str); tf = tf[~tf.name.str.upper().str.contains("RITE AID", na=False)]
    tf["key"] = tf.url.str.rstrip("/"); tf["y"] = tf.in_stock.eq("Y")
    tf = tf.sort_values("y", ascending=False).drop_duplicates("key")
    ta = pd.read_csv(pick("alp"), dtype=str); ta = ta[~ta.get("dup_of_other_id", pd.Series(False, index=ta.index)).astype(str).eq("True")]
    for d in (tf, ta): d["lat"] = pd.to_numeric(d.lat, errors="coerce"); d["lon"] = pd.to_numeric(d.lon, errors="coerce")
    st = {}
    u = u.copy(); u["fre_now"] = False; u["fre_in_stock_now"] = False; u["alp_now"] = False
    fre_known = link.dropna(subset=["fre_key"]).merge(tf[["key", "y"]], left_on="fre_key", right_on="key")
    alp_known = link.dropna(subset=["alp_store_id"]).merge(ta[["location_id"]].rename(columns={"location_id": "aid"}), left_on="alp_store_id", right_on="aid")
    u.loc[u.outlet_id.isin(fre_known.outlet_id), "fre_now"] = True
    u.loc[u.outlet_id.isin(fre_known[fre_known.y].outlet_id), "fre_in_stock_now"] = True
    u.loc[u.outlet_id.isin(alp_known.outlet_id), "alp_now"] = True
    new_f = tf[~tf.key.isin(nov.fre_key)]; new_a = ta[~ta.location_id.isin(nov.alp_store_id)]
    st["fre_today"] = len(tf); st["alp_today"] = len(ta)
    st["fre_today_via_nov_link"] = int(tf.key.isin(fre_known.fre_key).sum()); st["alp_today_via_nov_link"] = int(ta.location_id.isin(alp_known.alp_store_id).sum())
    u["akey"] = addr_key(u.street, u.zip)
    core_idx = np.where(u.core.values)[0]
    extra = []; u["alp_added_since_nov6"] = False
    for brand, new in [("FRE", new_f), ("ALP", new_a)]:
        nk = addr_key(new.address, new["zip"])
        amap = u.drop_duplicates("akey").set_index("akey").index
        by_addr = nk.isin(amap)
        hit = pd.Series(index=new.index, dtype=object)
        hit[by_addr] = u.drop_duplicates("akey").set_index("akey").loc[nk[by_addr], "outlet_id"].values
        rest = new[~by_addr]
        j = nearest_within(rest.lat.values, rest.lon.values, u.lat.values[core_idx], u.lon.values[core_idx], 50)
        hit[rest.index[j >= 0]] = u.outlet_id.values[core_idx[j[j >= 0]]]
        st[f"{brand.lower()}_new_since_nov6"] = len(new); st[f"{brand.lower()}_new_matched_addr"] = int(by_addr.sum())
        st[f"{brand.lower()}_new_matched_50m"] = int((j >= 0).sum()); st[f"{brand.lower()}_new_unmatched"] = int(hit.isna().sum())
        ids = hit.dropna()
        col = "fre_now" if brand == "FRE" else "alp_now"
        u.loc[u.outlet_id.isin(ids), col] = True
        if brand == "FRE":
            u.loc[u.outlet_id.isin(ids[new.loc[ids.index, "y"]]), "fre_in_stock_now"] = True
        else:
            u.loc[u.outlet_id.isin(ids), "alp_added_since_nov6"] = True
        um = new[hit.isna()]
        extra.append(pd.DataFrame({"outlet_id": [f"NEW-{brand}-{k}" for k in (um.key if brand == "FRE" else um.location_id)],
            "source": f"new {brand} store since Nov 6", "tpb_status": "Neither", "name": um.name.values, "chain": um.chain.values,
            "channel": "convenience_gas", "core": True, "state": um.state.values, "lat": um.lat.values, "lon": um.lon.values,
            "fre_now": brand == "FRE", "fre_in_stock_now": (um.y.values if brand == "FRE" else False), "alp_now": brand == "ALP",
            "alp_added_since_nov6": brand == "ALP"}))
    u = pd.concat([u] + extra, ignore_index=True)
    for c in ["fre_now", "fre_in_stock_now", "alp_now", "alp_added_since_nov6", "core"]: u[c] = u[c].fillna(False).astype(bool)
    st["outlets_fre_now"] = int(u.fre_now.sum()); st["outlets_alp_now"] = int(u.alp_now.sum())
    return u, st

def validate():
    u = load(); nov = pd.read_csv(NOV, dtype=str)
    lines = [f"Rows: {len(u):,} (expected 447,234)", f"Columns ({len(u.columns)}): {', '.join(u.columns)}",
             f"Core outlets: {int(u.core.sum()):,} (expected 236,412)", f"Duplicate outlet_id: {int(u.outlet_id.duplicated().sum())}",
             f"Missing lat/lon: {int(u.lat.isna().sum())}, missing county_fips: {int(u.county_fips.isna().sum())}", "",
             "Channel mix (outlets / FRE / ALP / Both):"]
    u["fre"] = u.tpb_status.isin(["FRE only", "Both"]); u["alp"] = u.tpb_status.isin(["ALP only", "Both"])
    cm = u.groupby("channel").agg(outlets=("outlet_id", "size"), fre=("fre", "sum"), alp=("alp", "sum"),
                                  both=("tpb_status", lambda s: (s == "Both").sum()), core=("core", "first"))
    lines += [cm.sort_values("outlets", ascending=False).to_string(), "",
              f"Source: {u.source.value_counts().to_dict()}", f"channel_source: {u.channel_source.value_counts().to_dict()}",
              f"geo_source: {u.geo_source.value_counts(dropna=False).to_dict()}", ""]
    # flags vs the Nov 6 store file
    link = u[["outlet_id", "tpb_status", "fre_in_stock", "tpb_location_ids"]].dropna(subset=["tpb_location_ids"]) \
        .assign(loc=lambda d: d.tpb_location_ids.str.split("|")).explode("loc")
    m = link.merge(nov[["location_id", "status", "fre_in_stock"]], left_on="loc", right_on="location_id", how="left", suffixes=("_u", "_n"))
    lines += [f"Outlets carrying a TPB location id: {link.outlet_id.nunique():,}; location ids linked: {len(link):,} of {len(nov):,} in the Nov 6 file",
              f"Location ids not found in Nov 6 file: {int(m.location_id.isna().sum())}",
              f"Nov 6 location ids with no outlet: {int((~nov.location_id.isin(link['loc'])).sum())}",
              f"Status agrees with Nov 6 file: {(m.tpb_status == m.status).mean():.2%} of linked ids",
              f"FRE in-stock agrees (where FRE): {(m.fre_in_stock_u == m.fre_in_stock_n)[m.fre_in_stock_n.notna()].mean():.2%}",
              f"Universe totals FRE {int(u.fre.sum()):,} / ALP {int(u.alp.sum()):,} / in stock {int((u.fre_in_stock == 'Y').sum()):,} "
              f"vs Nov 6 file 74,013 / 29,496 / 49,367", ""]
    _, st = today_flags(u.drop(columns=["fre", "alp"]))
    lines += ["Today's locator (Nov 28) matched to outlets:"] + [f"  {k}: {v:,}" for k, v in st.items()]
    txt = "\n".join(lines); (DATA / "saturation").mkdir(exist_ok=True, parents=True)
    (DATA / "saturation/universe_validation.txt").write_text(txt); print(txt)

if __name__ == "__main__":
    validate()
