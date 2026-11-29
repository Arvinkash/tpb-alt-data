"""
Store saturation model, outlet-level backtest and chain whitespace (FRE, ALP).

Inputs (reference/ is read-only; never modified, never committed):
  reference/alt_data/tpb_universe_outlets_2026-11-06_csv.gz  447,234 outlets, six channels, Nov 6 FRE/ALP flags
  reference/alt_data/part2/tpb_store_overlap_2026-11-06.csv  links outlets to locator keys (via scrapers.universe)
  data/locator/{fre,alp}/<latest>.csv                         today's locator -> today's flags (scrapers.universe)
  reference/model/TPB_Final_Pitch_MODL_V2.xlsx 'Revenue Build' FY30E store counts (rows 81 FRE, 48 ALP)
  Census ACS 2022 county population; data/manual/flavor_bans.csv

1. CEILING (core outlets = convenience/gas + tobacco/vape).  Logistic model of P(outlet carries brand) fit on core
   outlets in mature states (top decile of states by TPB core penetration, Nov 6), using today's flags.  Features:
   outlet channel (tobacco/vape vs c-store), chain size (independent / 2-49 outlets / 50+ nationally), county outlet
   density, outlets per 1,000 people, log population, county chain share, county tobacco/vape share, and distance to the
   nearest store of the brand.  For the ceiling, distance is set to the mature-state median (a "covered like a mature
   state" counterfactual).  Outlet ceiling = max(predicted p, 1 if carried); flavor-ban states scaled by the brand's
   observed ban/non-ban penetration ratio.  Non-core channels (drug, grocery, liquor, dollar) held at today's stores.
2. BACKTEST (ALP).  Propensity model fit on ALL core outlets with Nov 6 flags only (carried vs not), same features plus
   FRE carried / FRE in stock at the outlet, the chain's ALP rate elsewhere (leave-one-out), and county ALP penetration.
   Scored on un-carried Nov 6 core outlets; target = ALP added since Nov 6 (matched to the outlet).  Not tuned to the test.
3. CHAIN WHITESPACE.  30 largest chains by outlets: FRE / ALP stores today, penetration, ALP whitespace = outlets
   carrying FRE but not ALP.

Run:  python -m scrapers.saturation_model
Out:  data/saturation/{national_ceiling,ceiling_by_state,backtest_outlet,coefficients}.csv, method_note.md
      data/whitespace/chain_whitespace.csv
"""
import os
import numpy as np, pandas as pd, openpyxl
from sklearn.linear_model import LogisticRegression
from sklearn.neighbors import BallTree
from .common import DATA, ROOT, get
from .universe import load, today_flags

OUT = DATA / "saturation"; WS = DATA / "whitespace"
R = 6371.0  # km

def dist_to(points_lat, points_lon, ref_lat, ref_lon, exclude_self=False):
    ref = np.radians(np.column_stack([ref_lat, ref_lon])); q = np.radians(np.column_stack([points_lat, points_lon]))
    k = 2 if exclude_self else 1
    d, _ = BallTree(ref, metric="haversine").query(q, k=k)
    return d[:, k - 1] * R * 0.621371  # miles

def population():
    js = get("https://api.census.gov/data/2022/acs/acs5", params={"get": "B01003_001E,NAME", "for": "county:*",
             "key": os.getenv("CENSUS_API_KEY")}).json()
    d = pd.DataFrame(js[1:], columns=js[0]); d["county_fips"] = d.state + d.county
    return d.assign(pop=d.B01003_001E.astype(float))[["county_fips", "pop"]]

def features(c, brand_flag, county):
    """Outlet feature matrix for core outlets c (DataFrame) given the brand carry flag used for distances."""
    X = pd.DataFrame(index=c.index)
    X["tobacco_vape"] = (c.channel == "tobacco_vape").astype(int)
    X["chain_small"] = c.chain_size.between(2, 49).astype(int)
    X["chain_large"] = (c.chain_size >= 50).astype(int)
    cc = c[["county_fips"]].merge(county, on="county_fips", how="left").set_index(c.index)
    for f in ["x_density", "x_percap", "x_logpop", "chain_share", "tv_share"]:
        X[f] = cc[f].fillna(county[f].median())
    carried = c[brand_flag].values
    d = np.full(len(c), 50.0); ok = c.lat.notna().values
    ref = c[carried & ok]
    d_all = dist_to(c.lat[ok], c.lon[ok], ref.lat, ref.lon)
    d_self = dist_to(c.lat[ok & carried], c.lon[ok & carried], ref.lat, ref.lon, exclude_self=True)
    d[ok] = d_all; d[ok & carried] = d_self
    X["log_dist"] = np.log1p(np.minimum(d, 50))
    return X

def main():
    OUT.mkdir(parents=True, exist_ok=True); WS.mkdir(parents=True, exist_ok=True)
    u0 = load()
    u, st = today_flags(u0)
    u["fre_nov"] = u.tpb_status.isin(["FRE only", "Both"]); u["alp_nov"] = u.tpb_status.isin(["ALP only", "Both"])
    u["fre_in_stock_nov"] = u.fre_in_stock.eq("Y")
    u["chain_size"] = u.groupby("chain").outlet_id.transform("size").where(u.chain.notna(), 1).fillna(1)
    core = u[u.core].copy()
    # county features from the outlet universe
    pop = population()
    county = core.groupby("county_fips").agg(core_n=("outlet_id", "size"), chain_share=("chain", lambda s: s.notna().mean()),
                                              tv_share=("channel", lambda s: (s == "tobacco_vape").mean()),
                                              alp_pen_nov=("alp_nov", "mean")).reset_index()
    # land area from Census county boundaries cached by the earlier county model
    import zipfile, io, shapefile
    zf = zipfile.ZipFile(OUT / "_geo/county.zip"); base = [n[:-4] for n in zf.namelist() if n.endswith(".shp")][0]
    rd = shapefile.Reader(dbf=io.BytesIO(zf.read(base + ".dbf")))
    land = pd.DataFrame([{"county_fips": r["GEOID"], "sqmi": r["ALAND"] / 2.59e6} for r in rd.records()])
    county = county.merge(land, on="county_fips", how="left").merge(pop, on="county_fips", how="left")
    county["x_density"] = np.log((county.core_n + 1) / county.sqmi.clip(lower=1))
    county["x_percap"] = np.log((county.core_n + 1) / (county["pop"].clip(lower=100) / 1000))
    county["x_logpop"] = np.log(county["pop"].clip(lower=100))
    bans = set(pd.read_csv(DATA / "manual/flavor_bans.csv").query("covers_pouches == 'yes'").state)
    core["ban"] = core.state.isin(bans)
    stp = core.assign(tpb=core.fre_nov | core.alp_nov).groupby("state").agg(n=("tpb", "size"), pen=("tpb", "mean"))
    stp = stp[stp.n >= 500]
    mature = stp.pen.sort_values(ascending=False).head(max(3, round(len(stp) * 0.10))).index.tolist()

    # ---------------- 1. ceiling (today's flags)
    coef_rows, nat, by_state = [], [], []
    fy = openpyxl.load_workbook(ROOT / "reference/model/TPB_Final_Pitch_MODL_V2.xlsx", read_only=True, data_only=True)["Revenue Build"]
    rr = {i + 1: r for i, r in enumerate(fy.iter_rows(min_row=1, max_row=90, values_only=True))}
    fy30 = {"FRE": rr[81][38], "ALP": rr[48][38]}
    # today's stores = outlets carrying the brand (re-listed duplicates collapse onto one outlet)
    listings_today = {"FRE": st["outlets_fre_now"], "ALP": st["outlets_alp_now"]}
    for B, flag in [("FRE", "fre_now"), ("ALP", "alp_now")]:
        X = features(core, flag, county)
        y = core[flag].astype(int)
        tr = core.state.isin(mature)
        m = LogisticRegression(max_iter=2000, C=1.0).fit(X[tr], y[tr])
        coef_rows += [{"model": f"ceiling_{B}", "feature": f, "coef": round(c, 3)} for f, c in zip(X.columns, m.coef_[0])]
        Xc = X.copy(); Xc["log_dist"] = X.loc[tr, "log_dist"].median()  # covered like a mature state
        p = m.predict_proba(Xc)[:, 1]
        nb, bb = core[~core.ban], core[core.ban]
        ratio = bb[flag].mean() / nb[flag].mean() if len(bb) else 1.0
        p = np.where(core.ban, p * ratio, p)
        core[f"{B}_p"] = p
        # county ceiling = expected carriers at maturity, never below current stores (no double counting)
        cc = core.assign(_y=y.values).groupby(core.county_fips.fillna("NA")).agg(p=(f"{B}_p", "sum"), y=("_y", "sum"))
        cc["ceil"] = np.maximum(cc.p, cc.y)
        scale = (cc.ceil / cc.p.where(cc.p > 0)).fillna(1.0)
        core[f"{B}_ceil"] = core[f"{B}_p"] * core.county_fips.fillna("NA").map(scale).values
        noncore_now = int(u[~u.core][flag].sum())
        ceil_all = cc.ceil.sum() + noncore_now
        mature_check = (core.loc[tr, f"{B}_ceil"].sum(), int(y[tr].sum()))
        print(f"{B}: mature-state core ceiling {mature_check[0]:,.0f} vs actual {mature_check[1]:,} stores (sanity: should be close)")
        nat.append({"brand": B, "core_stores_today": int(y.sum()), "core_ceiling": int(cc.ceil.sum()), "core_pen_today": round(y.mean(), 3), "core_pen_ceiling": round(cc.ceil.sum() / len(core), 3),
                    "noncore_stores_today (held)": noncore_now, "ceiling_all_channels": int(ceil_all),
                    "stores_today (outlets carrying)": listings_today[B], "today_vs_ceiling": round(listings_today[B] / ceil_all, 2),
                    "ceiling / 1.2 (Nielsen basis)": int(ceil_all / 1.2), "ceiling / 2.0 (Nielsen basis)": int(ceil_all / 2.0),
                    "model_FY30E (Nielsen basis)": int(round(fy30[B])),
                    "FY30E / (ceiling/1.2)": round(fy30[B] / (ceil_all / 1.2), 2),
                    "FY30E / (ceiling/2.0)": round(fy30[B] / (ceil_all / 2.0), 2),
                    "ban_ratio": round(ratio, 2)})
        s = core.groupby("state").agg(core_outlets=("outlet_id", "size"), now=(flag, "sum"), ceiling=(f"{B}_ceil", "sum"))
        by_state.append(s.assign(brand=B, whitespace=s.ceiling - s.now, pen_now=s.now / s.core_outlets, pen_ceiling=s.ceiling / s.core_outlets))
    nat = pd.DataFrame(nat)
    bs = pd.concat(by_state).reset_index().round(3).sort_values(["brand", "whitespace"], ascending=[True, False])
    bs.to_csv(OUT / "ceiling_by_state.csv", index=False); nat.to_csv(OUT / "national_ceiling.csv", index=False)

    # ---------------- 2. outlet-level ALP backtest (Nov 6 flags only)
    base = core[~core.outlet_id.str.startswith("NEW-")].copy()   # outlets that existed in the Nov 6 universe
    Xb = features(base, "alp_nov", county)
    Xb["fre_nov"] = base.fre_nov.astype(int).values; Xb["fre_in_stock_nov"] = base.fre_in_stock_nov.astype(int).values
    g = base.groupby("chain").alp_nov.agg(["sum", "count"])
    cs, cn = base.chain.map(g["sum"]), base.chain.map(g["count"])
    loo = ((cs - base.alp_nov) / (cn - 1)).where(cn > 1)
    Xb["chain_alp_rate_loo"] = loo.fillna(base.alp_nov.mean()).values
    Xb["chain_alp_rate_known"] = loo.notna().astype(int).values
    cty_alp = base.groupby("county_fips").alp_nov.transform("sum"); cty_n = base.groupby("county_fips").alp_nov.transform("size")
    Xb["county_alp_pen_loo"] = ((cty_alp - base.alp_nov) / (cty_n - 1).clip(lower=1)).fillna(base.alp_nov.mean()).values
    Xb["ban"] = base.ban.astype(int).values
    Xb = Xb.fillna(Xb.median())
    yb = base.alp_nov.astype(int)
    pm = LogisticRegression(max_iter=3000, C=1.0).fit(Xb, yb)
    coef_rows += [{"model": "backtest_ALP_propensity", "feature": f, "coef": round(c, 3)} for f, c in zip(Xb.columns, pm.coef_[0])]
    cand = ~base.alp_nov.values
    sc = pd.DataFrame({"p": pm.predict_proba(Xb[cand])[:, 1], "added": base.alp_added_since_nov6.values[cand],
                       "ceiling_p": base.loc[cand, "ALP_ceil"].values if "ALP_ceil" in base else np.nan})
    n_add = int(sc.added.sum()); outside = int(core.outlet_id.str.startswith("NEW-ALP").sum())
    rows = []
    for name, col in [("propensity model (Nov 6 data)", "p")]:
        r = sc.sort_values(col, ascending=False).reset_index(drop=True)
        row = {"score": name, "candidates": len(r), "adds_among_candidates": n_add}
        for q in (0.10, 0.25):
            k = int(q * len(r)); row[f"share_of_adds_top{int(q*100)}%"] = round(r.added[:k].sum() / n_add, 3)
            row[f"lift_top{int(q*100)}%"] = round(r.added[:k].sum() / n_add / q, 1)
        rows.append(row)
    rows.append({"score": "random", "candidates": len(sc), "adds_among_candidates": n_add,
                 "share_of_adds_top10%": 0.10, "lift_top10%": 1.0, "share_of_adds_top25%": 0.25, "lift_top25%": 1.0})
    bt = pd.DataFrame(rows)
    bt["note"] = (f"target = un-carried Nov 6 outlets that gained ALP; new ALP ids at outlets already carrying ALP are "
                  f"re-listings and excluded; {outside} ALP stores with no Nov 6 outlet cannot be scored")
    bt.to_csv(OUT / "backtest_outlet.csv", index=False)
    pd.DataFrame(coef_rows).to_csv(OUT / "coefficients.csv", index=False)

    # ---------------- 3. chain whitespace (30 largest chains, all channels, today's flags)
    ch = u[u.chain.notna()].groupby("chain").agg(outlets=("outlet_id", "size"), channel=("channel", lambda s: s.mode().iat[0]),
            fre=("fre_now", "sum"), fre_in_stock=("fre_in_stock_now", "sum"), alp=("alp_now", "sum"),
            alp_ws_in_fre_stores=("outlet_id", lambda s: int((u.loc[s.index, "fre_now"] & ~u.loc[s.index, "alp_now"]).sum())))
    top = ch.sort_values("outlets", ascending=False).head(30).copy()
    top["fre_pen"] = (top.fre / top.outlets).round(3); top["alp_pen"] = (top.alp / top.outlets).round(3)
    top["alp_share_of_fre_stores"] = (top.alp / top.fre.where(top.fre > 0)).round(3)
    top["carries_fre"] = top.fre >= 10
    top = top.sort_values(["carries_fre", "alp_ws_in_fre_stores"], ascending=[False, False])
    top.to_csv(WS / "chain_whitespace.csv")

    note = f"""# Saturation model (outlet level) - method note
Data: Nov 6 2026 outlet universe (447,234 outlets; 236,412 core = convenience/gas + tobacco/vape), FRE/ALP flags updated
to the Nov 28 locator ({st['fre_new_since_nov6']:,} FRE and {st['alp_new_since_nov6']:,} ALP stores added since Nov 6; those
not matching an outlet are added as new core outlets). Ceiling: logistic model of whether a core outlet carries the brand,
fit on mature states ({', '.join(mature)}) with outlet channel, chain size, county density / outlets per capita /
population / chain share / tobacco-vape share, and distance to the nearest brand store (set to the mature-state median when
predicting, i.e. "if covered like a mature state"). County ceiling = sum of outlet probabilities (expected carriers at maturity), floored at the county's current stores. Flavor-ban states
({', '.join(sorted(bans))}) are scaled by the observed ban/non-ban ratio. Non-core channels are held at today's stores.
The model's FY30E store rows are on a Nielsen basis; locator/Nielsen was 1.19x for ALP in Q2'26 and ~2x for FRE in Nov,
so ceilings are also shown divided by 1.2 and 2.0. Backtest: a propensity model fit on Nov 6 flags only (adds outlet-level
FRE presence/in-stock, the chain's ALP rate elsewhere and county ALP penetration, both leave-one-out) scores every
un-carried Nov 6 core outlet; we report the share of actual ALP adds since Nov 6 in the top 10% / 25% of scores. No
parameters were chosen by looking at the test. Caveats: 3 weeks of adds; locator listings are not sales; ~29% of TPB
stores were missing from Overture and were imputed (channel/geo); chain names come from Overture and are not cleaned.
"""
    (OUT / "method_note.md").write_text(note)
    pd.set_option("display.width", 250)
    print("Mature states:", mature)
    print("\n== National ceiling\n", nat.set_index("brand").T.to_string())
    print("\n== Top states by whitespace\n", bs.groupby("brand").head(8)[["brand", "state", "core_outlets", "now", "ceiling", "whitespace", "pen_now", "pen_ceiling"]].to_string(index=False))
    print("\n== Outlet-level backtest (ALP adds since Nov 6)\n", bt.to_string(index=False))
    print("\n== Chain whitespace (30 largest chains)\n", top[["channel", "outlets", "fre", "fre_in_stock", "alp", "fre_pen", "alp_pen", "alp_share_of_fre_stores", "alp_ws_in_fre_stores"]].to_string())
    print("\n== Coefficients\n", pd.DataFrame(coef_rows).to_string(index=False))

if __name__ == "__main__":
    main()
