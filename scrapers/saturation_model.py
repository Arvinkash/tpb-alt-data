"""
Store saturation model + backtest (FRE, ALP, TPB = FRE or ALP), US county level.

Inputs (all already in the repo; reference/ is read-only and never modified):
  reference/alt_data/part1/TPB_Penetration_2026-11-06.xlsx  'By County'  core outlets (Overture convenience/gas +
      tobacco/vape) and core-channel FRE / ALP / TPB store counts per county, Nov 6 2026
  reference/alt_data/part2/tpb_store_overlap_2026-11-06.csv store-level Nov 6 file (coords, nearest-rival distances)
  data/locator/alp/adds_vs_nov6_*.csv                         actual ALP adds since Nov 6 (backtest target)
  data/locator/{fre,alp}/<latest>.csv                         today's listings (for "today" counts)
  reference/model/TPB_Final_Pitch_MODL_V2.xlsx 'Revenue Build' FY30E store counts (read only)
  Census: 2023 cartographic county boundaries (downloaded, cached in data/saturation/_geo/) and ACS 2022 county population.

Method
  penetration p = brand core stores / core outlets.  Fit logit(p) by weighted least squares (weights = core outlets)
  on counties in "mature" states (top decile of states by TPB core penetration) with >= 20 core outlets.
  Features: log outlets per sq mi, log outlets per 1,000 people, log population.  Ceiling = max(predicted, current).
  Flavor-ban states (data/manual/flavor_bans.csv) cannot be fit from mature states (none have bans), so their ceiling
  is scaled by the brand's observed ban-state / non-ban penetration ratio.  Whitespace = ceiling x outlets - stores.
  Not available in the reference data: outlet-level chain vs independent flags (only county totals were shared).
  Distance to nearest FRE/ALP store is not used for the ceiling (it reflects current coverage, not potential);
  it is used in the backtest's second score.
Backtest: everything above is fit on Nov 6 data only; rank counties by predicted ALP whitespace and check what share of
  actual ALP adds since Nov 6 fall in the top 10% / 25% of counties, against naive rankings.

Run:  python -m scrapers.saturation_model
Output: data/saturation/{ceiling_by_state,whitespace_by_state,county_model,backtest}.csv, method_note.md
"""
import glob, io, math, os, zipfile
import numpy as np, pandas as pd, requests, shapefile
from shapely.geometry import shape, Point
from shapely.strtree import STRtree
from .common import DATA, ROOT, get
from .alp_locator import norm_state

REF = ROOT / "reference"
OUT = DATA / "saturation"; GEO = OUT / "_geo"
TIGER = "https://www2.census.gov/geo/tiger/GENZ2023/shp/cb_2023_us_county_20m.zip"
MIN_CORE = 20

def counties():
    GEO.mkdir(parents=True, exist_ok=True)
    z = GEO / "county.zip"
    if not z.exists(): z.write_bytes(get(TIGER, timeout=120).content)
    zf = zipfile.ZipFile(z); base = [n[:-4] for n in zf.namelist() if n.endswith(".shp")][0]
    r = shapefile.Reader(shp=io.BytesIO(zf.read(base + ".shp")), dbf=io.BytesIO(zf.read(base + ".dbf")),
                         shx=io.BytesIO(zf.read(base + ".shx")))
    geoms, rows = [], []
    for sr in r.iterShapeRecords():
        d = sr.record.as_dict(); geoms.append(shape(sr.shape.__geo_interface__))
        rows.append({"fips": d["GEOID"], "aland_sqmi": d["ALAND"] / 2.59e6})
    return geoms, pd.DataFrame(rows)

def assign(lat, lon, geoms, fips, tree):
    out = []
    for la, lo in zip(lat, lon):
        if pd.isna(la) or pd.isna(lo): out.append(None); continue
        p = Point(float(lo), float(la)); hit = None
        for i in tree.query(p):
            if geoms[i].contains(p): hit = fips[i]; break
        out.append(hit)
    return out

def population():
    key = os.getenv("CENSUS_API_KEY")
    js = get("https://api.census.gov/data/2022/acs/acs5", params={"get": "B01003_001E", "for": "county:*", "key": key}).json()
    d = pd.DataFrame(js[1:], columns=js[0]); d["fips"] = d.state + d.county
    return d.assign(pop=d.B01003_001E.astype(float))[["fips", "pop"]]

def wls(X, y, w):
    W = np.sqrt(w)[:, None]
    beta, *_ = np.linalg.lstsq(X * W, y * W[:, 0], rcond=None)
    return beta

def main():
    OUT.mkdir(parents=True, exist_ok=True)
    cty = pd.read_excel(REF / "alt_data/part1/TPB_Penetration_2026-11-06.xlsx", sheet_name="By County", header=7, dtype={"County FIPS": str})
    cty = cty.rename(columns={"County FIPS": "fips", "Core outlets": "core", "FRE": "fre", "ALP": "alp", "TPB (FRE or ALP)": "tpb", "State": "state", "County": "county"})
    cty = cty[cty.fips.str.fullmatch(r"\d{5}", na=False)][["fips", "county", "state", "core", "fre", "alp", "tpb"]]
    for c in ["core", "fre", "alp", "tpb"]: cty[c] = pd.to_numeric(cty[c], errors="coerce").fillna(0)
    geoms, gdf = counties(); fips = gdf.fips.tolist(); tree = STRtree(geoms)
    cty = cty.merge(gdf, on="fips", how="left").merge(population(), on="fips", how="left")
    bans = set(pd.read_csv(DATA / "manual/flavor_bans.csv").query("covers_pouches == 'yes'").state)
    cty["ban"] = cty.state.isin(bans)

    # store-level Nov 6 file -> county; distance features (used in backtest score 2)
    nov = pd.read_csv(REF / "alt_data/part2/tpb_store_overlap_2026-11-06.csv", dtype=str)
    for c in ["map_lat", "map_lon", "nearest_alp_mi"]: nov[c] = pd.to_numeric(nov[c], errors="coerce")
    nov["fips"] = assign(nov.map_lat, nov.map_lon, geoms, fips, tree)
    fre_only = nov[nov.status == "FRE only"]
    fo = fre_only.groupby("fips").agg(fre_only=("location_id", "size"), fre_only_far=("nearest_alp_mi", lambda s: int((s > 2).sum())))
    cty = cty.merge(fo, on="fips", how="left").fillna({"fre_only": 0, "fre_only_far": 0})

    # features
    cty["x_density"] = np.log((cty.core + 1) / cty.aland_sqmi.clip(lower=1))
    cty["x_percap"] = np.log((cty.core + 1) / (cty["pop"].clip(lower=100) / 1000))
    cty["x_logpop"] = np.log(cty["pop"].clip(lower=100))
    feats = ["x_density", "x_percap", "x_logpop"]
    st = cty.groupby("state")[["core", "tpb"]].sum(); st["pen"] = st.tpb / st.core
    st = st[st.core >= 500]
    mature = st.pen.sort_values(ascending=False).head(max(3, round(len(st) * 0.10))).index.tolist()
    train = cty[cty.state.isin(mature) & (cty.core >= MIN_CORE)].dropna(subset=feats)
    rep = cty.dropna(subset=feats).copy()
    X_all = np.column_stack([np.ones(len(rep))] + [rep[f] for f in feats])
    coefs = {}
    for b in ["fre", "alp", "tpb"]:
        y = np.log((train[b] + 0.5) / (train.core - train[b] + 0.5))
        beta = wls(np.column_stack([np.ones(len(train))] + [train[f] for f in feats]), y.values, train.core.values)
        coefs[b] = beta
        pred = 1 / (1 + np.exp(-(X_all @ beta)))
        nonban = rep[~rep.ban]; banr = rep[rep.ban]
        ratio = (banr[b].sum() / banr.core.sum()) / (nonban[b].sum() / nonban.core.sum()) if len(banr) else 1
        pred = np.where(rep.ban, pred * ratio, pred)
        cur = rep[b] / rep.core.clip(lower=1)
        rep[f"{b}_ceiling_pen"] = np.maximum(pred, cur)
        rep[f"{b}_ceiling"] = rep[f"{b}_ceiling_pen"] * rep.core
        rep[f"{b}_whitespace"] = (rep[f"{b}_ceiling"] - rep[b]).clip(lower=0)
        coefs[b + "_ban_ratio"] = ratio
    rep.to_csv(OUT / "county_model.csv", index=False)

    # by state
    agg = {c: "sum" for c in ["core", "fre", "alp", "tpb", "fre_ceiling", "alp_ceiling", "tpb_ceiling",
                              "fre_whitespace", "alp_whitespace", "tpb_whitespace"]}
    bys = rep.groupby("state").agg(agg)
    for b in ["fre", "alp", "tpb"]:
        bys[f"{b}_pen_now"] = bys[b] / bys.core; bys[f"{b}_pen_ceiling"] = bys[f"{b}_ceiling"] / bys.core
    bys[[c for c in bys.columns if "pen" in c or c in ["core", "fre_ceiling", "alp_ceiling", "tpb_ceiling"]]].round(3) \
        .sort_values("tpb_ceiling", ascending=False).to_csv(OUT / "ceiling_by_state.csv")
    bys[["core", "fre", "alp", "tpb", "fre_whitespace", "alp_whitespace", "tpb_whitespace"]].round(0) \
        .sort_values("tpb_whitespace", ascending=False).to_csv(OUT / "whitespace_by_state.csv")

    # national: core-channel ceiling, plus today's non-core listings held flat, vs today and the model's FY30
    import openpyxl
    rb = openpyxl.load_workbook(REF / "model/TPB_Final_Pitch_MODL_V2.xlsx", read_only=True, data_only=True)["Revenue Build"]
    r = {i + 1: row for i, row in enumerate(rb.iter_rows(min_row=1, max_row=90, values_only=True))}
    fy30 = {"FRE": r[81][38], "ALP": r[48][38]}
    today = {"FRE": len(pd.read_csv(sorted(glob.glob(str(DATA / "locator/fre/20*.csv")))[-1], usecols=["location_id"])),
             "ALP": len(pd.read_csv(sorted(glob.glob(str(DATA / "locator/alp/20*.csv")))[-1], usecols=["location_id"]))}
    nov_all = {"FRE": int(nov.fre_url.notna().sum()), "ALP": int(nov.alp_store_id.notna().sum())}
    nat = []
    for B, b in [("FRE", "fre"), ("ALP", "alp")]:
        core_now = rep[b].sum(); noncore = nov_all[B] - core_now
        ceil_all = rep[f"{b}_ceiling"].sum() + noncore
        nat.append({"brand": B, "core_stores_nov6": int(core_now), "core_ceiling": int(rep[f"{b}_ceiling"].sum()),
                    "core_whitespace": int(rep[f"{b}_whitespace"].sum()), "noncore_listings_nov6": int(noncore),
                    "all_channel_ceiling": int(ceil_all), "listings_today": today[B], "model_FY30E": int(round(fy30[B])),
                    "FY30E_vs_ceiling": round(fy30[B] / ceil_all, 2), "today_vs_ceiling": round(today[B] / ceil_all, 2)})
    nat = pd.DataFrame(nat)

    # backtest: ALP adds since Nov 6 by county
    adds = pd.read_csv(sorted(glob.glob(str(DATA / "locator/alp/adds_vs_nov6_*.csv")))[-1], dtype=str)
    adds["fips"] = assign(pd.to_numeric(adds.lat, errors="coerce"), pd.to_numeric(adds.lon, errors="coerce"), geoms, fips, tree)
    a = adds.groupby("fips").size().rename("alp_adds")
    bt = rep.merge(a, on="fips", how="left").fillna({"alp_adds": 0})
    bt = bt[bt.core >= 1]
    total = bt.alp_adds.sum(); located = len(adds); unplaced = int(adds.fips.isna().sum())
    scores = {"model: ALP whitespace": bt.alp_whitespace,
              "model: ALP whitespace x FRE-only stores >2 mi from ALP (cross-sell)": bt.alp_whitespace * (1 + bt.fre_only_far) ** 0.5,
              "naive: core outlets (county size)": bt.core,
              "naive: ALP stores already there": bt.alp,
              "random (expected)": None}
    res = []
    for name, s in scores.items():
        row = {"ranking": name}
        for q in (0.10, 0.25):
            if s is None:
                row[f"share_of_adds_top{int(q*100)}%"] = q
            else:
                top = bt.loc[s.rank(ascending=False, method="first") <= q * len(bt)]
                row[f"share_of_adds_top{int(q*100)}%"] = round(top.alp_adds.sum() / total, 3)
        res.append(row)
    res = pd.DataFrame(res)
    res.to_csv(OUT / "backtest.csv", index=False)
    nat.to_csv(OUT / "national_ceiling.csv", index=False)

    note = f"""# Store saturation model - method note
County-level model of how far FRE and ALP store counts can grow. Penetration is a brand's core-channel stores divided by
core outlets (convenience/gas + tobacco/vape, Overture universe, Nov 6 2026). We fit logit penetration by weighted least
squares on counties with at least {MIN_CORE} core outlets in the most-penetrated states ({', '.join(mature)}), using outlet
density per square mile, outlets per capita and log population, then predict a ceiling for every county (never below its
current level). Flavor-ban states ({', '.join(sorted(bans))}) get the brand's observed ban/non-ban penetration ratio
(FRE {coefs['fre_ban_ratio']:.2f}, ALP {coefs['alp_ban_ratio']:.2f}). Whitespace is ceiling x outlets minus current stores.
Non-core listings (drug, grocery, liquor; mostly Walgreens for FRE) are held at Nov 6 levels. Outlet-level chain flags were
not in the shared data, so chain share is not a feature. Backtest: fit on Nov 6 only, ranked {len(bt):,} counties by
predicted ALP whitespace, and checked where the {int(total):,} ALP stores added since Nov 6 landed ({unplaced} could not be
placed in a county). Caveats: the ceiling assumes other states can reach mature-state penetration at equal density;
the Overture universe misses ~29% of TPB stores, which were added back as outlets; three weeks of adds is a short test.
"""
    (OUT / "method_note.md").write_text(note)
    pd.set_option("display.width", 220)
    print("Mature states used for the fit:", mature)
    print("\nNational ceiling vs today vs model FY30E:\n", nat.T.to_string(header=False))
    print("\nTop 12 states by TPB whitespace:\n", pd.read_csv(OUT / "whitespace_by_state.csv").head(12).to_string(index=False))
    print(f"\nBacktest ({int(total)} ALP adds since Nov 6 placed in counties, {unplaced} unplaced, {len(bt)} counties):\n", res.to_string(index=False))
    print("\n" + note)

if __name__ == "__main__":
    main()
