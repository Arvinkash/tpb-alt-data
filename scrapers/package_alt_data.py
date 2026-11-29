"""
Alt data package: raw-data zip, synthesis workbook and comparison workbook in outputs/<YYYY-MM-DD>/.

  python -m scrapers.package_alt_data            # build today's package
  python -m scrapers.package_alt_data --no-recalc  # skip LibreOffice recalculation (faster, values blank until Excel opens)

Outputs (outputs/ is gitignored):
  tpb_alt_data_raw_<date>.zip         everything under data/ (no caches) + README.txt manifest
  TPB_Alt_Data_Synthesis_<date>.xlsx  README, Key Findings, one tab per source, Counter-Evidence, Model Implications,
                                      Source Register (modeled on reference/alt_data/TPB_Alt_Data_Synthesis*.xlsx)
  TPB_Alt_Data_Comparison_<date>.xlsx this scrape vs the most recent prior package in outputs/ (if any) and the
                                      Nov 6, 2026 baseline in reference/alt_data
  metrics.json                        headline metrics, read by the next run for its comparison

reference/ is read-only: it is only ever opened for reading. Findings text is generated from the current numbers;
the judgment fields (thesis, direction, confidence) are fixed in this file and should be reviewed each run.
Inputs the user reported in chat (IR-call confirmation, Boston store walk) are in USER_INPUTS below; replace them
with data/manual/store_checks.csv rows when those are logged.
"""
import argparse, datetime as dt, glob, json, re, subprocess, sys, zipfile
from pathlib import Path
import numpy as np, pandas as pd, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter as L
from .common import DATA, ROOT, TODAY
from .fre_locator import chain

REF = ROOT / "reference"
OUTROOT = ROOT / "outputs"
NOV6 = "2026-11-06"
PRIOR_SYNTH = sorted(glob.glob(str(REF / "alt_data/TPB_Alt_Data_Synthesis*.xlsx")))
USER_INPUTS = {  # reported by the user in chat; not scraped
    "boston_stores_low": 10, "boston_stores_high": 12, "boston_fre_carrying": 3, "boston_alp_carrying": 1,
    "boston_note": "Boston store walk reported by the user (Nov 2026); replace with data/manual/store_checks.csv rows",
    "ir_alp_growth_confirmed": "ALP door growth Jun -> Nov 2026 confirmed by management on the Q3 2026 IR call (user-reported)",
    "guidance_q4_low": 65.0, "guidance_q4_high": 75.0,
}
FONT = "Arial"
F_IN = Font(name=FONT, color="0000FF"); F_TX = Font(name=FONT); F_B = Font(name=FONT, bold=True)
F_H1 = Font(name=FONT, bold=True, size=14); F_H2 = Font(name=FONT, bold=True, size=11, color="1F3864")
F_IT = Font(name=FONT, italic=True, color="595959"); F_HDR = Font(name=FONT, bold=True, color="FFFFFF")
FILL_HDR = PatternFill("solid", fgColor="1F3864")
DIR_FILL = {"Supports": "C6EFCE", "Undercuts": "FFC7CE", "Mixed": "FFEB9C", "Neutral": "EDEDED"}
WRAP = Alignment(wrap_text=True, vertical="top")
THIN = Border(bottom=Side(style="thin", color="D9D9D9"))

# ----------------------------------------------------------------------------------------------- helpers
def latest(pattern, exclude=None):
    files = sorted(f for f in glob.glob(str(DATA / pattern)) if not (exclude and re.search(exclude, f)))
    return Path(files[-1]) if files else None

def fdate(p):
    m = re.search(r"(20\d\d-\d\d-\d\d)", str(p)); return m.group(1) if m else ""

def dir_fill(d):
    for k, v in DIR_FILL.items():
        if str(d).startswith(k): return PatternFill("solid", fgColor=v)
    return None

class Sheet:
    """Sequential writer for one worksheet: titles, key/value blocks, text tables, numeric tables with formulas and charts."""
    def __init__(self, wb, name, widths=(5, 34, 22, 22, 22, 18, 16, 16, 16, 16, 16, 16, 16, 16)):
        self.ws = wb.create_sheet(name[:31]); self.r = 1; self.name = name[:31]
        for i, w in enumerate(widths, 1): self.ws.column_dimensions[L(i)].width = w
    def title(self, t, sub=None):
        self.ws.cell(self.r, 1, t).font = F_H1; self.r += 1
        if sub: self.ws.cell(self.r, 1, sub).font = F_IT; self.r += 1
        self.r += 1
    def heading(self, t):
        self.r += 1; self.ws.cell(self.r, 1, t).font = F_H2; self.r += 1
    def note(self, t, font=F_IT):
        self.ws.cell(self.r, 1, t).font = font; self.r += 1
    def kv(self, pairs):
        for k, v in pairs:
            self.ws.cell(self.r, 1, k).font = F_B
            c = self.ws.cell(self.r, 2, v); c.font = F_TX; c.alignment = Alignment(wrap_text=False)
            self.r += 1
    def text_table(self, headers, rows, dir_col=None, number=True, wrap=True):
        hs = (["#"] if number else []) + list(headers)
        for j, h in enumerate(hs, 1):
            c = self.ws.cell(self.r, j, h); c.font = F_HDR; c.fill = FILL_HDR; c.alignment = WRAP
        self.r += 1
        for i, row in enumerate(rows, 1):
            vals = ([i] if number else []) + list(row)
            for j, v in enumerate(vals, 1):
                c = self.ws.cell(self.r, j, v); c.font = F_TX; c.border = THIN
                if wrap: c.alignment = WRAP
                if dir_col is not None and j == dir_col + (2 if number else 1):
                    f = dir_fill(v)
                    if f: c.fill = f
            self.r += 1
        return self.r - 1
    def num_table(self, title, how, df, formulas=(), fmts=None, chart=None, label_cols=1, input_note=None,
                  col_offset=1):
        """df columns -> values (first label_cols black, rest blue inputs); formulas: [(header, template)].
        Template tokens: {Header} -> column letter of that header, {r} -> row. Returns layout dict."""
        fmts = fmts or {}
        self.ws.cell(self.r, col_offset, title).font = F_B; self.r += 1
        self.ws.cell(self.r, col_offset, f"How calculated: {how}").font = F_IT; self.r += 1
        headers = list(df.columns) + [h for h, _ in formulas]
        col = {h: L(col_offset + j) for j, h in enumerate(headers)}
        hr = self.r
        for j, h in enumerate(headers):
            c = self.ws.cell(hr, col_offset + j, h); c.font = F_HDR; c.fill = FILL_HDR; c.alignment = WRAP
        r0 = hr + 1
        for i, rec in enumerate(df.itertuples(index=False)):
            rr = r0 + i
            for j, v in enumerate(rec):
                if isinstance(v, (np.floating, float)) and (np.isnan(v) if isinstance(v, float) else False): v = None
                if isinstance(v, np.generic): v = v.item()
                c = self.ws.cell(rr, col_offset + j, v)
                c.font = F_TX if j < label_cols else F_IN
                h = headers[j]
                if h in fmts: c.number_format = fmts[h]
            for k, (h, tmpl) in enumerate(formulas):
                f = re.sub(r"\{([^{}]+)\}", lambda m: str(rr) if m.group(1) == "r" else col[m.group(1)], tmpl)
                c = self.ws.cell(rr, col_offset + len(df.columns) + k, f); c.font = F_TX
                if h in fmts: c.number_format = fmts[h]
        r1 = r0 + len(df) - 1
        self.r = r1 + 1
        if input_note: self.ws.cell(self.r, col_offset, input_note).font = F_IT; self.r += 1
        lay = {"col": col, "hr": hr, "r0": r0, "r1": r1, "ws": self.ws}
        if chart and len(df):
            self.add_chart(lay, **chart)
            self.r = max(self.r, hr + 16)
        self.r += 1
        return lay
    def add_chart(self, lay, kind, cats, vals, title, y_title=None, anchor_col=None, width=16, height=7.5, y_fmt=None):
        ch = BarChart() if kind == "bar" else LineChart()
        if kind == "bar": ch.type = "col"
        if kind == "barh": ch = BarChart(); ch.type = "bar"
        col, ws = lay["col"], lay["ws"]
        for v in vals:
            c = openpyxl.utils.column_index_from_string(col[v])
            ch.add_data(Reference(ws, min_col=c, min_row=lay["hr"], max_row=lay["r1"]), titles_from_data=True)
        cc = openpyxl.utils.column_index_from_string(col[cats])
        ch.set_categories(Reference(ws, min_col=cc, min_row=lay["r0"], max_row=lay["r1"]))
        ch.title = title; ch.width = width; ch.height = height; ch.roundedCorners = False
        ch.legend.position = "b"; ch.legend.overlay = False
        ch.x_axis.delete = False; ch.y_axis.delete = False
        if y_title: ch.y_axis.title = y_title
        if y_fmt: ch.y_axis.number_format = y_fmt
        if kind == "line":
            for ser in ch.series: ser.smooth = False
        last = max(openpyxl.utils.column_index_from_string(x) for x in col.values())
        ws.add_chart(ch, f"{L(anchor_col or last + 2)}{lay['hr']}")
    def assumptions(self, title, items):
        """items: [(label, value, unit, source)] -> returns {label: absolute cell ref}."""
        self.ws.cell(self.r, 1, title).font = F_B; self.r += 1
        for j, h in enumerate(["Input", "Value", "Unit", "Source / note"], 1):
            c = self.ws.cell(self.r, j + 1, h); c.font = F_HDR; c.fill = FILL_HDR
        self.r += 1; refs = {}
        for lab, val, unit, src in items:
            self.ws.cell(self.r, 2, lab).font = F_TX
            c = self.ws.cell(self.r, 3, val)
            if isinstance(val, str) and val.startswith("="): c.font = F_TX
            else: c.font = F_IN
            self.ws.cell(self.r, 4, unit).font = F_TX; self.ws.cell(self.r, 5, src).font = F_IT
            refs[lab] = f"$C${self.r}"; self.r += 1
        self.r += 1
        return refs

def source_tab(wb, name, title, meta, findings, limits, nxt):
    s = Sheet(wb, name)
    s.title(title)
    s.kv(meta)
    s.heading("Findings")
    s.text_table(["Finding (insight)", "Evidence", "Implication for deck / theses", "Thesis", "Direction", "Confidence"],
                 findings, dir_col=4)
    s.heading("Limitations and biases")
    s.text_table(["Bias / limitation", "What it skews toward", "Effect on findings", "How to mitigate"], limits)
    s.heading("What to pull next")
    s.text_table(["Data", "What it would prove", "How to get it"], nxt)
    s.heading("Supporting numbers")
    s.note("Blue = input (scraped/reported value; source in the How calculated line). Black = formula.")
    return s

# ----------------------------------------------------------------------------------------------- metrics
def current_metrics():
    M = {"date": TODAY}
    # Census
    q = pd.read_csv(latest("census/quarterly_*.csv")); mo = pd.read_csv(latest("census/monthly_*.csv"))
    M["census_file_date"] = fdate(latest("census/quarterly_*.csv"))
    M["census_latest_month"] = mo.dropna(subset=["GEN_VAL_MO"]).time.max()
    M["census_q"] = q[q.quarter >= "2025Q1"].copy()
    M["census_m"] = mo.dropna(subset=["GEN_VAL_MO"]).sort_values("time").tail(12)
    log = pd.read_csv(DATA / "census/nowcast_log.csv"); M["nowcast"] = log.iloc[-1].to_dict()
    q3 = q.set_index("quarter").loc["2026Q3"]
    M["landed_q3"] = (q3.cif + q3.duty) / (q3.cans_m * 1e6); M["customs_q3"] = q3.value / (q3.cans_m * 1e6)
    M["cans_q3"] = q3.cans_m; M["ratio_q3"] = q3.sales_to_import_ratio
    M["ratio_q2"] = q.set_index("quarter").loc["2026Q2", "sales_to_import_ratio"]
    # Locators
    ch = pd.read_excel(latest("locator/changes_vs_nov6_*.xlsx"), sheet_name=None)
    summ = ch["summary"].set_index("brand"); M["loc_summary"] = summ
    M["loc_by_state"] = ch["by_state"]; M["loc_by_chain"] = ch["by_chain"]
    M["loc_date"] = fdate(latest("locator/changes_vs_nov6_*.xlsx"))
    for b in ["FRE", "ALP"]:
        for k in ["nov_listings", "today_listings", "new_keys", "relistings (within 100 m of a Nov 6 store)",
                  "new_locations", "drops", "net_new_locations", "net_new_locations_%", "churn_% (drops/nov)"]:
            M[f"{b}_{k}"] = float(summ.loc[b, k])
    M["FRE_nov_in_stock"] = float(summ.loc["FRE", "nov_in_stock"]); M["FRE_today_in_stock"] = float(summ.loc["FRE", "today_in_stock"])
    M["FRE_flips_out"] = float(summ.loc["FRE", "flips_to_out_of_stock"]); M["FRE_flips_in"] = float(summ.loc["FRE", "flips_to_in_stock"])
    nov = pd.read_csv(REF / "alt_data/part2/tpb_store_overlap_2026-11-06.csv", dtype=str)
    nf = nov[nov.fre_url.notna()].copy(); nf["chain"] = nf.fre_name.map(chain)
    tf = pd.read_csv(latest("locator/fre/20*.csv"), dtype=str); tf = tf[~tf.name.str.upper().str.contains("RITE AID", na=False)]
    tf["key"] = tf.url.str.rstrip("/"); tf["y"] = tf.in_stock.eq("Y")
    tf = tf.sort_values("y", ascending=False).drop_duplicates("key")
    rows = []
    for c in tf.chain.value_counts().head(12).index:
        a, b = nf[nf.chain == c], tf[tf.chain == c]
        rows.append([c, len(a), int((a.fre_in_stock == "Y").sum()), len(b), int(b.y.sum())])
    M["instock_chains"] = pd.DataFrame(rows, columns=["Chain", "Nov 6 listings", "Nov 6 in stock", "Today listings", "Today in stock"])
    w = M["instock_chains"].set_index("Chain").loc["WALGREENS"]
    M["walgreens_nov_rate"] = w["Nov 6 in stock"] / w["Nov 6 listings"]; M["walgreens_now_rate"] = w["Today in stock"] / w["Today listings"]
    hist = pd.read_csv(DATA / "wayback/locator_history.csv")
    ah = hist[hist.brand == "ALP"][["month", "listings", "source"]].copy()
    ah = pd.concat([ah[ah.month < "2026-11"], pd.DataFrame([{"month": "2026-11 (Nov 6)", "listings": M["ALP_nov_listings"], "source": "Nov 6 store file"},
                    {"month": f"2026-11 ({M['loc_date'][5:]})", "listings": M["ALP_nov_listings"] + M["ALP_net_new_locations"],
                     "source": "Nov 6 + net new locations (re-listings removed)"}])])
    M["alp_hist"] = ah
    # Saturation / whitespace
    M["sat_nat"] = pd.read_csv(DATA / "saturation/national_ceiling.csv")
    M["sat_bt"] = pd.read_csv(DATA / "saturation/backtest_outlet.csv")
    cs = pd.read_csv(DATA / "saturation/ceiling_by_state.csv"); M["sat_state_alp"] = cs[cs.brand == "ALP"].sort_values("whitespace", ascending=False).head(12)
    M["sat_state_fre"] = cs[cs.brand == "FRE"].sort_values("whitespace", ascending=False).head(12)
    M["chain_ws"] = pd.read_csv(DATA / "whitespace/chain_whitespace.csv")
    # Per-variant reviews
    pvf = latest("per_variant/reviews_*.csv"); pv = pd.read_csv(pvf, low_memory=False); M["pv_date"] = fdate(pvf)
    k = pv[pv.mg.notna()].copy()
    M["pv_mg"] = k.groupby(["brand", "mg"]).size().unstack(0).fillna(0).astype(int)
    k["q"] = pd.to_datetime(k.date, errors="coerce", utc=True, format="ISO8601").dt.tz_localize(None).dt.to_period("Q").astype(str)
    k.loc[k.q == "NaT", "q"] = ""  # undated reviews: excluded from quarterly cuts
    alpq = k[(k.brand == "ALP") & (k.q != "")].groupby("q").agg(n=("mg", "size"), hi=("mg", lambda s: int((s >= 12).sum())))
    M["alp_12_by_q"] = alpq[alpq.index >= "2025Q1"].reset_index()
    freq = k[(k.brand == "FRE") & (k.q != "")].groupby("q").agg(n=("mg", "size"), hi=("mg", lambda s: int((s >= 12).sum())))
    M["fre_12_by_q"] = freq[freq.index >= "2025Q1"].reset_index()
    since = k[(k.brand == "ALP") & (k.q >= "2026Q2")]
    M["alp_12plus_since_q2"] = (since.mg >= 12).mean(); M["fre_12plus_all"] = (k[k.brand == "FRE"].mg >= 12).mean()
    M["alp_12plus_all"] = (k[k.brand == "ALP"].mg >= 12).mean()
    fl = pv.groupby(["brand", "flavor"]).agg(reviews=("review_id", "size"), stars=("stars", "mean"),
                                            one_star=("stars", lambda s: int((s == 1).sum())),
                                            known=("mg", lambda s: int(s.notna().sum())), hi=("mg", lambda s: int((s >= 12).sum()))).reset_index()
    M["flavors"] = fl.sort_values(["brand", "reviews"], ascending=[True, False])
    # Haypp
    hf = latest("haypp/20*.csv"); h = pd.read_csv(hf); M["haypp_date"] = fdate(hf)
    h["d"] = pd.to_datetime(h.date, errors="coerce"); win = h[(h.d >= "2025-04-01") & (h.d < "2026-04-01")]
    M["haypp_window"] = win.groupby("brand").size().sort_values(ascending=False)
    M["haypp_total"] = len(h); M["haypp_q"] = pd.read_csv(latest("haypp/share_by_quarter_*.csv"))
    fn = h[(h.brand == "FRE") & (h.site == "nicokick") & h.mg.notna()]
    M["fre_nk_12plus"] = (fn.mg >= 12).mean(); M["fre_nk_n"] = len(fn)
    # Sentiment
    M["sent_v2"] = pd.read_csv(latest("sentiment/scorecard_*_haypp_v2.csv"))
    M["sent_v1"] = pd.read_csv(latest("sentiment/scorecard_20*.csv", exclude="haypp"))
    M["sent_date"] = fdate(latest("sentiment/scorecard_*_haypp_v2.csv"))
    # Review counts
    fv = pd.read_csv(latest("review_counts/flow_vs_nov6_*.csv")); M["flow"] = fv
    M["rc_date"] = fdate(latest("review_counts/20*.csv"))
    days = (pd.Timestamp(M["rc_date"]) - pd.Timestamp(NOV6)).days; M["flow_days"] = days
    for b in ["FRE", "ALP"]:
        g = fv[fv.Brand == b]; M[f"{b}_flow_per_day"] = g.new.sum() / days; M[f"{b}_reviews_now"] = g.reviews.sum()
    # Shopify
    sf = latest("shopify/20*.csv"); s = pd.read_csv(sf); M["shop_date"] = fdate(sf); p = s[s.is_pouch]
    p5 = p[p.variant.astype(str).str.contains(r"5 Pack|5-Can Roll", case=False) & ~p["product"].str.contains("Bundle|Combo|Pack Nicotine", case=False)]
    M["price5"] = (p5.price / 5).groupby(p5.brand).median().to_dict()
    created = pd.to_datetime(p.created_at, errors="coerce", utc=True)
    M["shop"] = p.assign(post=created > pd.Timestamp("2025-09-01", tz="UTC")).groupby("brand").agg(
        products=("product", "nunique"), skus=("variant", "size"), available=("available", "sum"),
        post_sep25_products=("product", lambda x: x[p.loc[x.index].assign(post=created[x.index] > pd.Timestamp("2025-09-01", tz="UTC")).post].nunique())).reset_index()
    for b in ["FRE", "ALP"]:
        r = M["shop"].set_index("brand").loc[b]; M[f"{b}_skus"] = int(r.skus); M[f"{b}_products"] = int(r.products)
    M["shop_launches"] = p[created > pd.Timestamp("2025-09-01", tz="UTC")].drop_duplicates("product")[["brand", "product", "created_at"]]
    # Jobs, FDA, Trends
    jf = latest("jobs/20*.csv"); j = pd.read_csv(jf); M["jobs"] = j; M["jobs_date"] = fdate(jf)
    M["jobs_total"] = len(j); M["jobs_sales"] = int(j.is_sales.sum()); M["jobs_lou_plant"] = int((j.is_plant & j.is_louisville).sum())
    ff = latest("fda/20*.csv"); f = pd.read_csv(ff); M["fda"] = f; M["fda_date"] = fdate(ff); M["fda_count"] = len(f)
    M["fda_tpb"] = int(f["product"].str.contains(r"\bFRE\b|\bALP\b", case=False).sum())
    tw = pd.read_csv(latest("trends/weekly_*.csv")); tw["q"] = pd.to_datetime(tw.date).dt.to_period("Q").astype(str)
    M["trends_q"] = tw.groupby("q")[["FRE pouches", "ALP pouches"]].mean().round(1).tail(10).reset_index()
    M["trends_date"] = fdate(latest("trends/weekly_*.csv"))
    sv = pd.read_csv(latest("trends/state_vs_locator_*.csv")); M["trends_states"] = sv
    M["manual_rows"] = len(pd.read_csv(DATA / "manual/store_checks.csv"))
    return M

def nov6_baseline():
    B = {"date": NOV6}
    nov = pd.read_csv(REF / "alt_data/part2/tpb_store_overlap_2026-11-06.csv", dtype=str)
    B["FRE_listings"] = int(nov.fre_url.notna().sum()); B["FRE_in_stock"] = int((nov.fre_in_stock == "Y").sum())
    B["ALP_listings"] = int(nov.alp_store_id.notna().sum()); B["both"] = int((nov.status == "Both").sum())
    B["alp_share_of_fre"] = B["both"] / B["FRE_listings"]
    nf = nov[nov.fre_url.notna()].copy(); nf["chain"] = nf.fre_name.map(chain); w = nf[nf.chain == "WALGREENS"]
    B["walgreens_rate"] = (w.fre_in_stock == "Y").mean()
    B["fre_by_state"] = nf.groupby("state").size(); B["alp_by_state"] = nov[nov.alp_store_id.notna()].groupby("state").size()
    rc = pd.read_excel(REF / "alt_data/part1/TPB_Reviews_Combined.xlsx", sheet_name="Page Review Counts", nrows=21)
    rc = rc[pd.to_numeric(rc["Nov 6 count"], errors="coerce").notna()]
    B["review_pages"] = rc
    lines = rc.assign(new=pd.to_numeric(rc["New since model"], errors="coerce"), days=pd.to_numeric(rc["Days"], errors="coerce"))
    B["ALP_flow_per_day"] = (lines[lines.Brand == "ALP"].new / lines[lines.Brand == "ALP"].days).sum()
    B["FRE_flow_per_day"] = (lines[lines.Brand == "FRE"].new / lines[lines.Brand == "FRE"].days).sum()
    B["ALP_reviews"] = pd.to_numeric(rc[rc.Brand == "ALP"]["Nov 6 count"]).sum(); B["FRE_reviews"] = pd.to_numeric(rc[rc.Brand == "FRE"]["Nov 6 count"]).sum()
    hy = pd.read_excel(REF / "alt_data/part1/TPB_Haypp_Reviews_2026-11-06.xlsx", sheet_name="Reviews", header=4)
    hy["d"] = pd.to_datetime(hy["Review date"], errors="coerce")
    B["haypp_window"] = hy[(hy.d >= "2025-04-01") & (hy.d < "2026-04-01")].groupby("Brand").size()
    B["haypp_total"] = len(hy)
    B.update({"fre_nk_12plus": 0.66, "census_latest_month": "2026-09", "landed_q3": 1.329, "cans_q3": 21.305,
              "q3_nowcast_import": 77.6, "q3_nowcast_avg": 73.3, "model_3q26e": 88.8,
              "price5": {"FRE": 5.29, "ALP": 5.29}, "retail_price": {"ALP": 4.89, "FRE (low)": 5.59, "FRE (high)": 5.79}})
    return B

def prior_package(today):
    cands = sorted(p for p in OUTROOT.glob("20*/metrics.json") if p.parent.name < today)
    if not cands: return None, None
    return json.loads(cands[-1].read_text()), cands[-1].parent.name

def model_values():
    wb = openpyxl.load_workbook(REF / "model/TPB_Final_Pitch_MODL_V2.xlsx", read_only=True, data_only=True)
    rb = {i + 1: r for i, r in enumerate(wb["Revenue Build"].iter_rows(min_row=1, max_row=116, values_only=True))}
    c = {str(h): j for j, h in enumerate(rb[3]) if h}
    sd = {i + 1: r for i, r in enumerate(wb["Scenarios & Drivers"].iter_rows(min_row=60, max_row=70, values_only=True), start=59)}
    g = lambda row, col: rb[row][c[col]]
    return {"fre_fy30": g(81, "FY30E"), "alp_fy30": g(48, "FY30E"), "fre_4q26": g(81, "4Q26E"), "alp_4q26": g(48, "4Q26E"),
            "mo_4q26": g(98, "4Q26E") / 1000, "mo_3q26a": g(98, "3Q26A") / 1000, "mo_fy26": g(98, "FY26E") / 1000,
            "fre_cps_3q26a": g(89, "3Q26A"), "fre_cps_4q26": g(89, "4Q26E"), "alp_cps": g(56, "4Q26E"),
            "store_price": g(77, "4Q26E"), "sd_q65": sd[65][16] if len(sd[65]) > 16 else None}

# ----------------------------------------------------------------------------------------------- zip
SCRAPER_OF = {"census": "census_imports.py", "locator": "fre_locator.py, alp_locator.py, changes_vs_baseline.py, locator_diff.py",
              "saturation": "saturation_model.py, universe.py", "whitespace": "saturation_model.py",
              "per_variant": "per_variant_reviews.py", "haypp": "haypp_reviews.py", "sentiment": "sentiment.py",
              "review_counts": "review_counts.py", "shopify": "shopify_feed.py", "jobs": "jobs.py",
              "fda": "fda_authorizations.py", "trends": "trends.py", "wayback": "locator_history.py, wayback.py",
              "manual": "(manual templates - filled by hand)", "": "(user-maintained input)"}
EXCLUDE = re.compile(r"(/cache/|/_geo/|\.env$|__pycache__)")

def build_zip(out, date):
    files = sorted(p for p in DATA.rglob("*") if p.is_file() and not EXCLUDE.search(str(p)))
    lines = [f"TPB alt data - raw scraped data, packaged {date}", "=" * 60,
             "Everything under data/ (all sources, dated snapshots, change reports, logs, manual templates).",
             "Excluded: .env, reference/ (third-party / internal baselines), caches (data/per_variant/cache, data/saturation/_geo).", ""]
    by_dir = {}
    for p in files: by_dir.setdefault(str(p.parent.relative_to(DATA)), []).append(p)
    for d, ps in sorted(by_dir.items()):
        top = d.split("/")[0] if d != "." else ""
        dates = sorted({fdate(p) for p in ps if fdate(p)})
        lines += [f"data/{d}/".replace("/./", "/"), f"  Scraper: {SCRAPER_OF.get(top, '?')}",
                  f"  Collection date(s): {', '.join(dates) if dates else 'n/a'}"]
        for p in ps:
            rows = ""
            try:
                if p.suffix == ".csv": rows = f"{len(pd.read_csv(p, low_memory=False)):,} rows"
                elif p.suffix == ".xlsx": rows = "; ".join(f"{k}: {len(v):,} rows" for k, v in pd.read_excel(p, sheet_name=None).items())
            except Exception: rows = "rows n/a"
            lines.append(f"    {p.name:58s} {p.stat().st_size / 1024:9.1f} KB   {rows}")
        lines.append("")
    zp = out / f"tpb_alt_data_raw_{date}.zip"
    with zipfile.ZipFile(zp, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("README.txt", "\n".join(lines))
        for p in files: z.write(p, "data/" + str(p.relative_to(DATA)))
    return zp, len(files)

# ----------------------------------------------------------------------------------------------- synthesis
def build_synthesis(M, B, MV, out, date):
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    fmt_pct, fmt_int, fmt_d2, fmt_d3 = "0.0%", "#,##0;(#,##0);-", "0.00", "0.000"
    nc = M["nowcast"]; S = M["loc_summary"]
    fre_net, alp_net = M["FRE_net_new_locations"], M["ALP_net_new_locations"]
    sv2 = M["sent_v2"].set_index("brand"); nat = M["sat_nat"].set_index("brand")
    hist = M["alp_hist"]; jun = hist[hist.month == "2026-06"].listings.iloc[0]
    ws_top = M["chain_ws"].sort_values("alp_ws_in_fre_stores", ascending=False)
    gated = ws_top[(ws_top.fre >= 500) & (ws_top.alp_share_of_fre_stores < 0.05)]
    fl = M["flavors"]; frontier = fl[fl.flavor.str.contains("frontier")]
    sn = fl[fl.flavor.str.contains("sweet-nectar")].iloc[0]
    bt = M["sat_bt"].iloc[0]
    rank_v2 = sv2.net_sentiment.sort_values(ascending=False)
    moist = sv2.moisture_score.sort_values(ascending=False)
    pr = M["price5"]

    # ---------- README
    s = Sheet(wb, "README", widths=(28, 100))
    s.title(f"TPB Alt Data Synthesis - {date}", "SVF Equity Research | Turning Point Brands (TPB) | built by scrapers/package_alt_data.py")
    s.kv([("Key Findings", "The ~20 most important findings, ranked by importance to the pitch"),
          ("One tab per source", "Each: source and dates, what it represents, coverage; findings; limitations; what to pull next; supporting numbers with formulas and charts"),
          ("Counter-Evidence", "Findings that cut against the theses, with a suggested response and severity"),
          ("Model Implications", "Findings that should change the model: sheet/driver, current model value, what the data supports, suggested change"),
          ("Source Register", "Every dataset: source/URL, scraper, date range, what it measures, skew, mitigation"),
          ("Baseline", f"Previous synthesis: {Path(PRIOR_SYNTH[-1]).name if PRIOR_SYNTH else 'n/a'} (Nov 6, 2026); see TPB_Alt_Data_Comparison_{date}.xlsx")])
    s.heading("Colour key")
    for k, v in [("Supports", "Green fill = supports the thesis"), ("Undercuts", "Red fill = undercuts the thesis"), ("Mixed", "Yellow fill = mixed / two-sided")]:
        s.ws.cell(s.r, 1, k).fill = dir_fill(k); s.ws.cell(s.r, 1).font = F_B; s.ws.cell(s.r, 2, v).font = F_TX; s.r += 1
    s.ws.cell(s.r, 1, "Blue font").font = F_IN; s.ws.cell(s.r, 2, "Input: scraped, reported or model value (source given)").font = F_TX; s.r += 1
    s.ws.cell(s.r, 1, "Black font").font = F_TX; s.ws.cell(s.r, 2, "Formula").font = F_TX; s.r += 1
    s.heading("Confidence")
    for k, v in [("High", "Direct, large-sample measurement; checked against a second source"),
                 ("Medium", "Direct measurement with a known bias or a single source; or a modelled estimate with stated assumptions"),
                 ("Low", "Small sample, indirect proxy, or user-reported / anecdotal")]:
        s.ws.cell(s.r, 1, k).font = F_B; s.ws.cell(s.r, 2, v).font = F_TX; s.r += 1
    s.heading("Corrections carried into this synthesis")
    for t in [f"ALP Nov 6 -> {M['loc_date']} 'adds' are mostly re-listings of existing stores: {int(M['ALP_relistings (within 100 m of a Nov 6 store)']):,} of {int(M['ALP_new_keys']):,} new Stockist IDs sit within 100 m of a Nov 6 store; real net new = {alp_net:+,.0f}.",
              f"ALP's Jun -> Nov 2026 locator growth ({jun:,.0f} -> {M['ALP_nov_listings']:,.0f}) is real: {USER_INPUTS['ir_alp_growth_confirmed']}.",
              "Sentiment uses the Haypp-only v2 scorecard (retailer/shipping comments neutral), so all brands are compared on one source.",
              "The 'moister' claim is not supported by reviews (moisture is rarely mentioned and ALP's moisture score is below most rivals).",
              f"Locator counts overstate shelf presence: {USER_INPUTS['boston_note']} - FRE on shelf in {USER_INPUTS['boston_fre_carrying']} of ~{USER_INPUTS['boston_stores_low']}-{USER_INPUTS['boston_stores_high']} stores, ALP in {USER_INPUTS['boston_alp_carrying']}."]:
        s.ws.cell(s.r, 2, t).font = F_TX; s.ws.cell(s.r, 2).alignment = WRAP; s.r += 1

    # ---------- source tabs
    tabs = {}
    # Census
    cq = M["census_q"]
    t = source_tab(wb, "Census Imports & Nowcast", "India-origin nicotine pouch imports (HTS 2404.91) and the Q4 nowcast",
        [("Source", "US Census International Trade API (imports/hs), HTS 2404910000, India (CTY 5330) and all origins"),
         ("Collected", f"Pulled {M['census_file_date']}; monthly data Jan 2022 - {M['census_latest_month']}"),
         ("What it represents", "Customs value, CIF value, duty and kilograms of pouches entering the US from India (TPB's contract-manufacturing origin)"),
         ("Coverage", "India line and US total 2404.91; quarterly roll-up with cans at an assumed 12.5 g/can")],
        [(f"India pouch imports stepped up from Q2'26 and kept growing in Q3", f"Customs value $1.0M (Q1'26) -> ${cq.set_index('quarter').loc['2026Q2','value']/1e6:.1f}M (Q2) -> ${cq.set_index('quarter').loc['2026Q3','value']/1e6:.1f}M (Q3); India share of US 2404.91 imports {cq.set_index('quarter').loc['2026Q3','india_share_us']:.1%} in Q3", "Independent monthly read on TPB's supply; volume rose ~13% QoQ", "Thesis 1", "Supports", "Medium"),
         (f"Census confirms the ~$1.30/can landed cost behind the margin case", f"Q3'26 landed ${M['landed_q3']:.2f}/can (customs ${M['customs_q3']:.2f} + freight/insurance + duty {cq.set_index('quarter').loc['2026Q3','duty_rate']:.1%}); model store price $3.50/can", "Margin bridge: cost line is externally verifiable", "Thesis 2", "Supports", "Medium"),
         (f"Q3 import nowcast landed close to the reported number; model was far above", f"Q3 reported $74.4M vs import nowcast ${B['q3_nowcast_import']}M (+4%) and model 3Q26E ${B['model_3q26e']}M (+19%)", "Validates the import method; supports using it to check Q4", "Nowcast", "Supports", "High"),
         (f"Q4 baseline nowcast is ${nc['nowcast_a_q3_ratio_musd']:.1f}-{nc['nowcast_b_avg_q2q3_ratio_musd']:.1f}M vs model ${MV['mo_4q26']:.1f}M", f"Q4 cans held at Q3 ({nc['runrate_cans_m']:.1f}M, 0 months of Q4 data); ratio Q3 {nc['ratio_q3']:.3f} / avg {nc['ratio_avg_q2_q3']:.3f}; guidance-implied ${USER_INPUTS['guidance_q4_low']:.0f}-{USER_INPUTS['guidance_q4_high']:.0f}M", "Model 4Q26E is ~20% above alt data and guidance", "Nowcast / Thesis 1", "Undercuts", "Medium")],
        [("Can weight assumed 12.5 g", "Cans scale inversely with the assumption", "Absolute cans uncertain; ratios and QoQ trends unaffected", "Use the sales-to-import ratio, not absolute cans"),
         ("India origin only", "Misses Louisville production and other origins", "Understates supply as onshoring ramps", "Track Louisville hiring; add other origins"),
         ("Import timing leads sales", "Inventory build shows up as imports first", "A quarter's ratio can swing", "Average two quarters (method b)"),
         ("Ratio calibrated on two quarters", "Small sample", "Nowcast error of several $M", "Re-calibrate each quarter; log every nowcast")],
        [("October and November Census data", "First Q4 read (replace the run-rate)", "Rerun census_imports (prints when a new month lands)"),
         ("India export bills of lading (Panjiva/Volza)", "TPB's share of India->US pouch volume by consignee", "Library database or trial; see reference/exports_india/")])
    a = t.assumptions("A. Assumptions", [("Grams per can", 12.5, "g", "Teammate range 10-15 g; TPB_India_Imports.xlsx"),
                                         ("Net sales per can", 3.00, "$", "Assumption (IR: c-stores buy at ~$3-4)")])
    qd = cq[["quarter", "months", "value", "cif", "duty", "kg", "us_total", "modern_oral_net_sales_musd"]].copy()
    qd.columns = ["Quarter", "Months", "Customs value ($)", "CIF ($)", "Duty ($)", "Weight (kg)", "US total 2404.91 ($)", "Reported Modern Oral ($M)"]
    lay = t.num_table("B. India-origin 2404.91 by quarter", "Census monthly rows summed by quarter; cans = kg x 1000 / grams per can; landed = (CIF + duty) / cans; TPB cans = reported Modern Oral / net sales per can", qd,
        formulas=[("Cans (M)", f"={{Weight (kg)}}{{r}}*1000/{a['Grams per can']}/1000000"),
                  ("Customs $/can", "=IFERROR({Customs value ($)}{r}/({Cans (M)}{r}*1000000),\"\")"),
                  ("Landed $/can", "=IFERROR(({CIF ($)}{r}+{Duty ($)}{r})/({Cans (M)}{r}*1000000),\"\")"),
                  ("Duty rate", "=IFERROR({Duty ($)}{r}/{Customs value ($)}{r},\"\")"),
                  ("India share of US", "=IFERROR({Customs value ($)}{r}/{US total 2404.91 ($)}{r},\"\")"),
                  ("TPB cans (M)", f"=IF({{Reported Modern Oral ($M)}}{{r}}=\"\",\"\",{{Reported Modern Oral ($M)}}{{r}}/{a['Net sales per can']})"),
                  ("Sales-to-import ratio", "=IFERROR({TPB cans (M)}{r}/{Cans (M)}{r},\"\")")],
        fmts={"Customs value ($)": fmt_int, "CIF ($)": fmt_int, "Duty ($)": fmt_int, "Weight (kg)": fmt_int, "US total 2404.91 ($)": fmt_int,
              "Cans (M)": fmt_d2, "Customs $/can": "$0.00", "Landed $/can": "$0.00", "Duty rate": fmt_pct, "India share of US": fmt_pct,
              "TPB cans (M)": fmt_d2, "Sales-to-import ratio": "0.00x", "Reported Modern Oral ($M)": "0.0"},
        chart=dict(kind="bar", cats="Quarter", vals=["Cans (M)", "TPB cans (M)"], title="India import cans vs TPB cans sold (M)"))
    cmap, rq3 = lay["col"], lay["r0"] + list(qd.Quarter).index("2026Q3"); rq2 = rq3 - 1
    nowc = t.assumptions("C. Q4'26 nowcast (0 months of Q4 data; run-rate = Q3)", [
        ("Q4 run-rate cans (M)", f"={cmap['Cans (M)']}{rq3}", "M cans", "Q3 India import cans (Table B)"),
        ("Ratio, Q3", f"={cmap['Sales-to-import ratio']}{rq3}", "x", "Table B"),
        ("Ratio, avg Q2-Q3", f"=AVERAGE({cmap['Sales-to-import ratio']}{rq2}:{cmap['Sales-to-import ratio']}{rq3})", "x", "Table B"),
        ("Guidance-implied Q4 low ($M)", USER_INPUTS["guidance_q4_low"], "$M", "Guidance-implied range (user input)"),
        ("Guidance-implied Q4 high ($M)", USER_INPUTS["guidance_q4_high"], "$M", "Guidance-implied range (user input)"),
        ("Model 4Q26E Modern Oral ($M)", round(MV["mo_4q26"], 2), "$M", "reference/model Revenue Build row 98, 4Q26E")])
    t.ws.cell(t.r - 1, 2, "Nowcast (a) Q3 ratio ($M)").font = F_TX
    for lab, f in [("Nowcast (a) Q3 ratio ($M)", f"={nowc['Q4 run-rate cans (M)']}*{nowc['Ratio, Q3']}*{a['Net sales per can']}"),
                   ("Nowcast (b) avg Q2-Q3 ratio ($M)", f"={nowc['Q4 run-rate cans (M)']}*{nowc['Ratio, avg Q2-Q3']}*{a['Net sales per can']}")]:
        t.ws.cell(t.r - 1, 2, lab).font = F_TX; c = t.ws.cell(t.r - 1, 3, f); c.font = F_TX; c.number_format = "0.0"
        nowc[lab] = f"$C${t.r - 1}"; t.r += 1
    for lab, f in [("Model vs nowcast (b)", f"={nowc['Model 4Q26E Modern Oral ($M)']}/{nowc['Nowcast (b) avg Q2-Q3 ratio ($M)']}-1"),
                   ("Nowcast (b) vs guidance", f"=IF({nowc['Nowcast (b) avg Q2-Q3 ratio ($M)']}>{nowc['Guidance-implied Q4 high ($M)']},\"above\",IF({nowc['Nowcast (b) avg Q2-Q3 ratio ($M)']}<{nowc['Guidance-implied Q4 low ($M)']},\"below\",\"inside\"))")]:
        t.ws.cell(t.r - 1, 2, lab).font = F_TX; c = t.ws.cell(t.r - 1, 3, f); c.font = F_TX
        if "vs nowcast" in lab: c.number_format = fmt_pct
        t.r += 1
    t.r += 1
    md = M["census_m"][["time", "GEN_VAL_MO", "kg", "us_total_value"]].copy(); md.columns = ["Month", "Customs value ($)", "Weight (kg)", "US total ($)"]
    t.num_table("D. Last 12 months", "Census monthly India rows; $/kg = value / kg", md,
        formulas=[("$ per kg", "=IFERROR({Customs value ($)}{r}/{Weight (kg)}{r},\"\")"), ("India share", "=IFERROR({Customs value ($)}{r}/{US total ($)}{r},\"\")")],
        fmts={"Customs value ($)": fmt_int, "Weight (kg)": fmt_int, "US total ($)": fmt_int, "$ per kg": "$0.00", "India share": fmt_pct},
        chart=dict(kind="line", cats="Month", vals=["Customs value ($)"], title="Monthly India 2404.91 customs value ($)", y_fmt="#,##0"))

    # Store locators
    t = source_tab(wb, "Store Locators & Changes", "FRE and ALP store locators: Nov 6 baseline vs today",
        [("Source", "FRE: local.frepouch.com map tiles (fre_locator.py). ALP: Stockist search API, tag map_pqkj57y3 (alp_locator.py). Baseline: Nov 6 store file"),
         ("Collected", f"Nov 6, 2026 (baseline) and {M['loc_date']}; ALP website readings Mar-Jun 2026 from the model's Store Data Raw"),
         ("What it represents", "Stores each brand lists on its locator (FRE adds an in-stock flag); not sales and not shelf checks"),
         ("Coverage", f"FRE {M['FRE_today_listings']:,.0f} listings (Rite Aid removed, duplicates merged); ALP {M['ALP_today_listings']:,.0f} Stockist IDs")],
        [("FRE is still adding doors, slowly, with almost no churn", f"Net new locations {fre_net:+,.0f} ({M['FRE_net_new_locations_%']:.1f}%) Nov 6 -> {M['loc_date']}; drops {M['FRE_drops']:.0f} (churn {M['FRE_churn_% (drops/nov)']:.2f}%)", "Distribution still expanding; no sign of delistings", "Thesis 1", "Supports", "High"),
         ("Walgreens explains FRE's in-stock decline", f"Walgreens FRE in-stock {M['walgreens_nov_rate']:.1%} -> {M['walgreens_now_rate']:.1%}; FRE in-stock {M['FRE_nov_in_stock']:,.0f} -> {M['FRE_today_in_stock']:,.0f}; outside Walgreens flips are roughly balanced", "Chain-wide change: supply issue, delisting or a feed change; must be checked before citing in-stock counts", "Thesis 1", "Undercuts", "Medium"),
         ("ALP Nov 6 -> today 'adds' are re-listings, not new doors (correction)", f"{M['ALP_new_keys']:,.0f} new Stockist IDs; {M['ALP_relistings (within 100 m of a Nov 6 store)']:,.0f} within 100 m of an existing store; real net new {alp_net:+,.0f} ({M['ALP_net_new_locations_%']:.1f}%)", "Do not cite +5% ALP growth for November; ALP doors flat over three weeks", "Thesis 1", "Mixed", "High"),
         ("ALP's Jun -> Nov door growth is real", f"ALP locator {jun:,.0f} (Jun 28) -> {M['ALP_nov_listings']:,.0f} (Nov 6), +{M['ALP_nov_listings']/jun-1:.0%}; {USER_INPUTS['ir_alp_growth_confirmed']}", "Supports the ALP distribution story through Q3; momentum flattened in November", "Thesis 1", "Supports", "High"),
         ("Locator listings overstate shelf presence", f"{USER_INPUTS['boston_note']}: FRE on shelf in {USER_INPUTS['boston_fre_carrying']} of ~{USER_INPUTS['boston_stores_low']}-{USER_INPUTS['boston_stores_high']} stores, ALP in {USER_INPUTS['boston_alp_carrying']}", "Treat locator counts as an upper bound; size revenue on in-stock or Nielsen counts", "Thesis 1", "Undercuts", "Low")],
        [("Listings are not sales", "Overstates distribution", "Penetration reads high", "Use the in-stock flag and Nielsen; field checks"),
         ("ALP re-lists stores under new IDs", "Inflates ALP adds", "False growth signal", "Count new locations >100 m from existing stores"),
         ("FRE in-stock flag source unknown (retailer feed?)", "Chain feed changes move it", "Walgreens swing may be a data change", "Store walks at Walgreens; ask management"),
         ("Short window (22 days)", "Noisy", "Small net changes", "Keep the biweekly cadence")],
        [("Walgreens shelf checks (10-20 stores)", "Whether the in-stock drop is real", "Manual walk; log in data/manual/store_checks.csv"),
         ("Biweekly locator reruns", "Door trend into Q1'27", "fre_locator + alp_locator + changes_vs_baseline"),
         ("Wayback snapshots", "Pre-June ALP / pre-Nov FRE history", "Run wayback.py from a non-cloud machine")])
    sd = pd.DataFrame([["FRE", B["FRE_listings"], M["FRE_today_listings"], M["FRE_new_locations"], M["FRE_drops"], M["FRE_relistings (within 100 m of a Nov 6 store)"], M["FRE_nov_in_stock"], M["FRE_today_in_stock"]],
                       ["ALP", B["ALP_listings"], M["ALP_today_listings"], M["ALP_new_locations"], M["ALP_drops"], M["ALP_relistings (within 100 m of a Nov 6 store)"], None, None]],
                      columns=["Brand", "Nov 6 listings", "Today listings (raw keys)", "New locations", "Drops", "Re-listings", "Nov 6 in stock", "Today in stock"])
    t.num_table("A. Listings and real net change", f"changes_vs_baseline.py; new location = new key >100 m from any Nov 6 store of the brand; today = {M['loc_date']}", sd,
        formulas=[("Real net new", "={New locations}{r}-{Drops}{r}"), ("Real net new %", "=IFERROR({Real net new}{r}/{Nov 6 listings}{r},\"\")"),
                  ("Raw key change", "={Today listings (raw keys)}{r}-{Nov 6 listings}{r}"), ("In-stock change", "=IF({Nov 6 in stock}{r}=\"\",\"\",{Today in stock}{r}-{Nov 6 in stock}{r})")],
        fmts={c: fmt_int for c in sd.columns[1:]} | {"Real net new": fmt_int, "Real net new %": fmt_pct, "Raw key change": fmt_int, "In-stock change": fmt_int},
        chart=dict(kind="bar", cats="Brand", vals=["Raw key change", "Real net new"], title="Raw key change vs real net new stores"))
    t.num_table("B. FRE in-stock rate by chain (12 largest FRE chains)", "Locator in-stock flag; rate = in stock / listings (chain names grouped by fre_locator.chain)", M["instock_chains"],
        formulas=[("Nov 6 rate", "=IFERROR({Nov 6 in stock}{r}/{Nov 6 listings}{r},\"\")"), ("Today rate", "=IFERROR({Today in stock}{r}/{Today listings}{r},\"\")"), ("Change (pts)", "=IFERROR({Today rate}{r}-{Nov 6 rate}{r},\"\")")],
        fmts={"Nov 6 listings": fmt_int, "Nov 6 in stock": fmt_int, "Today listings": fmt_int, "Today in stock": fmt_int, "Nov 6 rate": fmt_pct, "Today rate": fmt_pct, "Change (pts)": fmt_pct},
        chart=dict(kind="bar", cats="Chain", vals=["Nov 6 rate", "Today rate"], title="FRE in-stock rate by chain", y_fmt="0%"))
    bs = M["loc_by_state"]; fs = bs[bs.brand == "FRE"].sort_values("adds", ascending=False).head(15)[["state", "nov", "relistings", "adds", "drops", "flips_to_out", "flips_to_in"]]
    fs.columns = ["State", "Nov 6 listings", "Re-listings", "New locations", "Drops", "Flips to out", "Flips to in"]
    t.num_table("C. FRE by state (15 states with most new locations)", "changes_vs_baseline.py by_state", fs,
        formulas=[("Net new", "={New locations}{r}-{Drops}{r}"), ("Net new %", "=IFERROR({Net new}{r}/{Nov 6 listings}{r},\"\")"), ("Net in-stock flips", "={Flips to in}{r}-{Flips to out}{r}")],
        fmts={c: fmt_int for c in fs.columns[1:]} | {"Net new": fmt_int, "Net new %": fmt_pct, "Net in-stock flips": fmt_int},
        chart=dict(kind="bar", cats="State", vals=["Net new"], title="FRE net new locations by state"))
    ahd = hist[["month", "listings"]].rename(columns={"month": "Reading", "listings": "ALP listings"})
    t.num_table("D. ALP locator history", "ALP website readings via Needham (model Store Data Raw, Mar-Jun 2026), Nov 6 store file, Nov 6 + real net new", ahd,
        fmts={"ALP listings": fmt_int}, chart=dict(kind="line", cats="Reading", vals=["ALP listings"], title="ALP locator listings", y_fmt="#,##0"))

    # Saturation
    t = source_tab(wb, "Saturation Model & Backtest", "Store ceiling (outlet-level logistic model) and backtest",
        [("Source", "saturation_model.py on the Nov 6 outlet universe (447,234 outlets; 236,412 core) with today's FRE/ALP flags"),
         ("Collected", f"Universe Nov 6, 2026; flags {M['loc_date']}"), ("What it represents", "How many core outlets each brand could reach at mature-state penetration (TN, KY, AR, MT, NE)"),
         ("Coverage", "All US counties; core = convenience/gas + tobacco/vape; non-core held at today's stores")],
        [("The model's FY30 store counts are above the saturation ceiling", f"Ceiling FRE {nat.loc['FRE','ceiling_all_channels']:,.0f} / ALP {nat.loc['ALP','ceiling_all_channels']:,.0f} (locator basis); FY30E {MV['fre_fy30']:,.0f} / {MV['alp_fy30']:,.0f} = {nat.loc['FRE','FY30E / (ceiling/1.2)']:.1f}x / {nat.loc['ALP','FY30E / (ceiling/1.2)']:.1f}x the ceiling at locator/Nielsen 1.2", "Cap the FY30 store path; ALP most at risk", "Thesis 1", "Undercuts", "Medium"),
         ("FRE is ~70% and ALP ~60% of the way to the ceiling", f"Today vs ceiling: FRE {nat.loc['FRE','today_vs_ceiling']:.0%}, ALP {nat.loc['ALP','today_vs_ceiling']:.0%}; core penetration FRE {nat.loc['FRE','core_pen_today']:.1%} -> {nat.loc['FRE','core_pen_ceiling']:.1%}, ALP {nat.loc['ALP','core_pen_today']:.1%} -> {nat.loc['ALP','core_pen_ceiling']:.1%}", "Runway exists but is finite; ALP has more room", "Thesis 1", "Mixed", "Medium"),
         ("Whitespace does not predict where the next ALP doors land", f"Outlet-level backtest: {bt['share_of_adds_top10%']:.0%} of real ALP adds in the top 10% of scores (random 10%), {bt['share_of_adds_top25%']:.0%} in the top 25%; n = {int(bt['adds_among_candidates'])} real adds", "Near-term adds follow distributors/chains, not whitespace", "Thesis 1", "Mixed", "Low")],
        [("Ceiling fit on five rural mature states", "May understate urban potential", "Ceiling could be low in dense metros", "Compare with chain-level penetration"),
         ("Overture misses ~29% of TPB stores (imputed)", "Channel/geo noise", "County-level noise", "Use state totals"),
         ("Backtest: 3 weeks, 137 real adds", "Small sample", "Wide uncertainty", "Re-run monthly")],
        [("Nielsen store counts by state", "Ceiling on the Nielsen basis directly", "Model Store Data Raw / Needham"), ("Chain head-office decisions", "Whether gated chains open up", "Management question")])
    nd = M["sat_nat"][["brand", "core_stores_today", "core_ceiling", "noncore_stores_today (held)", "stores_today (outlets carrying)", "model_FY30E (Nielsen basis)"]].copy()
    nd.columns = ["Brand", "Core stores today", "Core ceiling", "Non-core stores (held)", "Stores today", "Model FY30E (Nielsen basis)"]
    ra = t.assumptions("A. Locator-to-Nielsen ratios", [("Ratio low", 1.2, "x", "ALP Q2'26 locator/Nielsen 1.19 (locator_vs_nielsen.csv)"), ("Ratio high", 2.0, "x", "FRE Nov locator vs Q2 Nielsen ~2x")])
    t.num_table("B. National ceiling vs today vs model FY30", "Ceiling = core ceiling + non-core held; Nielsen basis = ceiling / ratio", nd,
        formulas=[("Ceiling (all channels)", "={Core ceiling}{r}+{Non-core stores (held)}{r}"), ("Today vs ceiling", "={Stores today}{r}/{Ceiling (all channels)}{r}"),
                  ("Ceiling / ratio low", f"={{Ceiling (all channels)}}{{r}}/{ra['Ratio low']}"), ("Ceiling / ratio high", f"={{Ceiling (all channels)}}{{r}}/{ra['Ratio high']}"),
                  ("FY30E / (ceiling/low)", "={Model FY30E (Nielsen basis)}{r}/{Ceiling / ratio low}{r}"), ("FY30E / (ceiling/high)", "={Model FY30E (Nielsen basis)}{r}/{Ceiling / ratio high}{r}")],
        fmts={c: fmt_int for c in nd.columns[1:]} | {"Ceiling (all channels)": fmt_int, "Today vs ceiling": fmt_pct, "Ceiling / ratio low": fmt_int, "Ceiling / ratio high": fmt_int, "FY30E / (ceiling/low)": "0.00x", "FY30E / (ceiling/high)": "0.00x"},
        chart=dict(kind="bar", cats="Brand", vals=["Stores today", "Ceiling (all channels)", "Model FY30E (Nielsen basis)"], title="Stores today vs ceiling vs model FY30E", y_fmt="#,##0"))
    sa = M["sat_state_alp"][["state", "core_outlets", "now", "ceiling"]].copy(); sa.columns = ["State", "Core outlets", "ALP stores", "ALP ceiling"]
    t.num_table("C. ALP whitespace by state (top 12)", "Ceiling = sum of outlet probabilities, floored at current stores", sa,
        formulas=[("Whitespace", "={ALP ceiling}{r}-{ALP stores}{r}"), ("Penetration now", "={ALP stores}{r}/{Core outlets}{r}"), ("Penetration ceiling", "={ALP ceiling}{r}/{Core outlets}{r}")],
        fmts={"Core outlets": fmt_int, "ALP stores": fmt_int, "ALP ceiling": fmt_int, "Whitespace": fmt_int, "Penetration now": fmt_pct, "Penetration ceiling": fmt_pct},
        chart=dict(kind="bar", cats="State", vals=["Whitespace"], title="ALP whitespace by state"))
    btd = M["sat_bt"][["score", "candidates", "adds_among_candidates", "share_of_adds_top10%", "share_of_adds_top25%"]].copy()
    btd.columns = ["Ranking", "Candidate outlets", "Real adds", "Share of adds in top 10%", "Share of adds in top 25%"]
    t.num_table("D. Outlet-level backtest (ALP, fit on Nov 6 data only)", "Lift = share of adds / share of outlets ranked", btd,
        formulas=[("Lift top 10%", "={Share of adds in top 10%}{r}/0.1"), ("Lift top 25%", "={Share of adds in top 25%}{r}/0.25")],
        fmts={"Candidate outlets": fmt_int, "Real adds": fmt_int, "Share of adds in top 10%": fmt_pct, "Share of adds in top 25%": fmt_pct, "Lift top 10%": "0.0x", "Lift top 25%": "0.0x"},
        chart=dict(kind="bar", cats="Ranking", vals=["Share of adds in top 10%", "Share of adds in top 25%"], title="Backtest: share of real adds captured", y_fmt="0%"))

    # Chain whitespace
    t = source_tab(wb, "Chain Whitespace", "ALP whitespace inside chains that already carry FRE",
        [("Source", "Outlet universe chain field (Overture) with today's FRE/ALP flags"), ("Collected", f"Universe Nov 6; flags {M['loc_date']}"),
         ("What it represents", "For the 30 largest chains: outlets, FRE and ALP stores, and FRE stores without ALP"), ("Coverage", "All channels; chain names as in Overture (not cleaned)")],
        [("ALP whitespace is gated by a few head offices", f"{', '.join(gated.chain.head(6))}: {int(gated.fre.sum()):,} FRE stores, ALP in {int(gated.alp.sum())}", "Most ALP whitespace needs chain-level decisions, not rep calls", "Thesis 1 / ALP brand risk", "Mixed", "High"),
         ("Branded-fuel dealers already carry ALP widely", "Shell, bp, Chevron, Marathon: ALP in ~50-60% of FRE stores", "Independent operators adopt ALP; chain-owned formats lag", "ALP brand risk", "Mixed", "Medium"),
         (f"Circle K is the largest open ALP opportunity among chains that carry both", f"Circle K: {int(ws_top.set_index('chain').loc['Circle K','fre']):,} FRE stores, ALP in {int(ws_top.set_index('chain').loc['Circle K','alp']):,} ({ws_top.set_index('chain').loc['Circle K','alp_share_of_fre_stores']:.0%})", "Track Circle K ALP penetration as a lead indicator", "Thesis 1", "Supports", "Medium")],
        [("Overture chain names unclean", "Split brands", "Counts per chain understated", "Map chain aliases"), ("Locator listings, not shelf", "Overstates", "Penetration high", "Spot-check chains in store walks")],
        [("Chain-level distribution announcements", "Which gated chains open", "News / management"), ("Store walks at Walgreens and Casey's", "Shelf reality", "Manual checks")])
    cw = ws_top.head(20)[["chain", "channel", "outlets", "fre", "alp", "alp_ws_in_fre_stores"]].copy(); cw.columns = ["Chain", "Channel", "Outlets", "FRE stores", "ALP stores", "ALP whitespace in FRE stores"]
    t.num_table("A. 20 largest chains by ALP whitespace", "Whitespace = outlets carrying FRE but not ALP; penetration = stores / outlets", cw,
        formulas=[("FRE penetration", "={FRE stores}{r}/{Outlets}{r}"), ("ALP penetration", "={ALP stores}{r}/{Outlets}{r}"), ("ALP share of FRE stores", "=IFERROR({ALP stores}{r}/{FRE stores}{r},\"\")")],
        fmts={"Outlets": fmt_int, "FRE stores": fmt_int, "ALP stores": fmt_int, "ALP whitespace in FRE stores": fmt_int, "FRE penetration": fmt_pct, "ALP penetration": fmt_pct, "ALP share of FRE stores": fmt_pct},
        label_cols=2, chart=dict(kind="bar", cats="Chain", vals=["FRE stores", "ALP stores"], title="FRE vs ALP stores by chain", width=22))

    # Per-variant reviews
    t = source_tab(wb, "Per-Variant Reviews", "Brand-site reviews: strength purchased and flavor ratings",
        [("Source", "FRE: Yotpo storefront API (frepouch.com). ALP: Loox widget (loox.io), product IDs from alppouch.com/products.json"),
         ("Collected", f"{M['pv_date']}"), ("What it represents", "Every brand-site review with the variant purchased (ALP ~100%, FRE ~29%) and stars"),
         ("Coverage", f"ALP {int(M['pv_mg'].get('ALP', pd.Series()).sum()):,} and FRE {int(M['pv_mg'].get('FRE', pd.Series()).sum()):,} reviews with known strength")],
        [("FRE buyers skew high-strength; ALP buyers centre on 6mg", f"12mg+ share: FRE {M['fre_12plus_all']:.0%} (brand site), FRE {M['fre_nk_12plus']:.0%} on Nicokick; ALP {M['alp_12plus_all']:.0%} overall, {M['alp_12plus_since_q2']:.0%} since 12mg launched (Q2'26)", "FRE's differentiation is strength (PMTA exposure); ALP is a mainstream-strength brand", "Thesis 1 / PMTA risk", "Mixed", "High"),
         ("ALP Frontier is the weakest-rated line", f"Frontier stars {frontier.stars.min():.1f}-{frontier.stars.max():.1f} on {int(frontier.reviews.sum()):,} reviews vs core 4.3-4.7", "New lines are not automatically accretive; watch repeat", "Thesis 1", "Undercuts", "High"),
         ("Sweet Nectar has a heavy 1-star tail", f"{sn.one_star:,.0f} of {sn.reviews:,.0f} reviews are 1-star ({sn.one_star/sn.reviews:.0%}); avg {sn.stars:.1f}", "Flavor-level quality issue; counter-evidence for 'quality' pitch", "Counter-evidence", "Undercuts", "Medium"),
         ("Drifters is ALP's high-strength line", "Drifters flavors 36-43% of reviews at 12mg vs core 2-6%", "ALP's 12mg demand comes from Drifters", "Thesis 1", "Mixed", "Medium")],
        [("Reviewers are not all buyers", "Engaged/loyal buyers", "Strength mix approximate", "Compare with Haypp SKU mix"), ("FRE strength tagged on ~29% only", "Recent reviews", "FRE mix from 2025+", "Use Nicokick SKU data"),
         ("Incentivized reviews (loyalty points)", "Positive", "Stars inflated", "Use relative comparisons")],
        [("Monthly rerun", "Strength mix trend after 12mg launches", "per_variant_reviews.py (~2.5 h; resumes from cache)")])
    mg = M["pv_mg"].reset_index().rename(columns={"mg": "Strength (mg)"}); mg["Strength (mg)"] = mg["Strength (mg)"].astype(int)
    for b in ["ALP", "FRE"]:
        if b not in mg: mg[b] = 0
    mg = mg[["Strength (mg)", "ALP", "FRE"]].rename(columns={"ALP": "ALP reviews", "FRE": "FRE reviews"})
    n = len(mg); lay = t.num_table("A. Reviews by strength purchased", "Count of reviews with a known variant; share = count / brand total", mg,
        formulas=[("ALP share", f"={{ALP reviews}}{{r}}/SUM({{ALP reviews}}$__R0__:{{ALP reviews}}$__R1__)"), ("FRE share", f"={{FRE reviews}}{{r}}/SUM({{FRE reviews}}$__R0__:{{FRE reviews}}$__R1__)")],
        fmts={"ALP reviews": fmt_int, "FRE reviews": fmt_int, "ALP share": fmt_pct, "FRE share": fmt_pct},
        chart=dict(kind="bar", cats="Strength (mg)", vals=["ALP share", "FRE share"], title="Share of reviews by strength", y_fmt="0%"))
    fix_ranges(lay)
    aq = M["alp_12_by_q"].rename(columns={"q": "Quarter", "n": "ALP reviews (known mg)", "hi": "ALP 12mg+ reviews"})
    fq = M["fre_12_by_q"].rename(columns={"q": "Quarter", "n": "FRE reviews (known mg)", "hi": "FRE 12mg+ reviews"})
    qq = aq.merge(fq, on="Quarter", how="outer").fillna(0)
    t.num_table("B. 12mg+ share by quarter", "12mg+ reviews / reviews with known strength", qq,
        formulas=[("ALP 12mg+ share", "=IFERROR({ALP 12mg+ reviews}{r}/{ALP reviews (known mg)}{r},\"\")"), ("FRE 12mg+ share", "=IFERROR({FRE 12mg+ reviews}{r}/{FRE reviews (known mg)}{r},\"\")")],
        fmts={"ALP 12mg+ share": fmt_pct, "FRE 12mg+ share": fmt_pct, "ALP reviews (known mg)": fmt_int, "ALP 12mg+ reviews": fmt_int, "FRE reviews (known mg)": fmt_int, "FRE 12mg+ reviews": fmt_int},
        chart=dict(kind="line", cats="Quarter", vals=["ALP 12mg+ share", "FRE 12mg+ share"], title="12mg+ share of reviews by quarter", y_fmt="0%"))
    fld = fl[["brand", "flavor", "reviews", "stars", "one_star", "known", "hi"]].copy(); fld.columns = ["Brand", "Flavor page", "Reviews", "Avg stars", "1-star reviews", "Known strength", "12mg+ reviews"]
    fld["Avg stars"] = fld["Avg stars"].round(2)
    t.num_table("C. Flavor ratings and strength mix", "Brand-site reviews per flavor page", fld,
        formulas=[("1-star share", "=IFERROR({1-star reviews}{r}/{Reviews}{r},\"\")"), ("12mg+ share", "=IFERROR({12mg+ reviews}{r}/{Known strength}{r},\"\")")],
        fmts={"Reviews": fmt_int, "1-star reviews": fmt_int, "Known strength": fmt_int, "12mg+ reviews": fmt_int, "Avg stars": "0.00", "1-star share": fmt_pct, "12mg+ share": fmt_pct},
        label_cols=2, chart=dict(kind="bar", cats="Flavor page", vals=["Avg stars"], title="Average stars by flavor page", width=24, height=9))

    # Haypp
    hw = M["haypp_window"]; tot = hw.sum()
    t = source_tab(wb, "Haypp", "Third-party online retailer reviews (Nicokick, Northerner)",
        [("Source", "haypp_reviews.py: nicokick.com/us (Yotpo v1 API with per-review origin product) and northerner.com/us (page HTML)"),
         ("Collected", f"{M['haypp_date']} (baseline Nov 6, 2026)"), ("What it represents", "Unique reviews per brand; strength from the product each review was written on (Nicokick)"),
         ("Coverage", f"{M['haypp_total']:,} unique reviews across 10 brands; usable window Q2'25-Q1'26 ({int(tot):,} reviews)")],
        [("TPB holds ~15% of challenger-brand online reviews", f"Q2'25-Q1'26 shares: FRE {hw.get('FRE',0)/tot:.1%}, ALP {hw.get('ALP',0)/tot:.1%}; leaders {', '.join(f'{b} {v/tot:.0%}' for b, v in hw.head(3).items())}", "#3-4 challenger online; not a market share", "Thesis 1", "Supports", "Medium"),
         ("FRE's Nicokick buyers are high-strength", f"FRE 12mg+ share on Nicokick {M['fre_nk_12plus']:.1%} (n = {M['fre_nk_n']}), vs 66% in the Nov 6 synthesis", "Strength differentiation confirmed with de-duplicated data", "Thesis 1 / PMTA risk", "Mixed", "High"),
         ("Review collection broke in May 2026 on both sites", "Quarterly reviews ~1,800 -> ~150 across every brand", "No usable Haypp read for Q2-Q4'26", "Method", "Neutral", "High")],
        [("Reviews pooled across strengths on both sites", "Duplicate counting", "Fixed: de-duplicated; Nicokick origin product used", "Use unique reviews"), ("Online enthusiasts", "Higher strengths", "Not market share", "Pair with Nielsen"),
         ("ALP sells mostly direct", "Understates ALP", "ALP share low", "Combine with brand-site flow")],
        [("Re-scrape when volume recovers", "Restores the quarterly series", "haypp_reviews.py monthly")])
    hd = pd.DataFrame({"Brand": hw.index, "Reviews Q2'25-Q1'26 (today)": hw.values, "Reviews Q2'25-Q1'26 (Nov 6)": [int(B["haypp_window"].get(b, 0)) for b in hw.index]})
    lay = t.num_table("A. Review share by brand, Q2'25-Q1'26", "Unique reviews dated Apr 2025-Mar 2026; share = brand / total. Nov 6 counts used the earlier method (one row per brand per site)", hd,
        formulas=[("Share (today)", "={Reviews Q2'25-Q1'26 (today)}{r}/SUM({Reviews Q2'25-Q1'26 (today)}$__R0__:{Reviews Q2'25-Q1'26 (today)}$__R1__)"),
                  ("Share (Nov 6)", "=IFERROR({Reviews Q2'25-Q1'26 (Nov 6)}{r}/SUM({Reviews Q2'25-Q1'26 (Nov 6)}$__R0__:{Reviews Q2'25-Q1'26 (Nov 6)}$__R1__),\"\")")],
        fmts={"Reviews Q2'25-Q1'26 (today)": fmt_int, "Reviews Q2'25-Q1'26 (Nov 6)": fmt_int, "Share (today)": fmt_pct, "Share (Nov 6)": fmt_pct},
        chart=dict(kind="bar", cats="Brand", vals=["Share (today)", "Share (Nov 6)"], title="Haypp review share by brand", y_fmt="0%"))
    fix_ranges(lay)
    hq = M["haypp_q"]; hq = hq[(hq.quarter >= "2025Q1")][["quarter", "total_reviews"]].rename(columns={"quarter": "Quarter", "total_reviews": "Reviews"})
    t.num_table("B. Review volume by quarter (collection break)", "Unique reviews per quarter, all brands", hq, fmts={"Reviews": fmt_int},
        chart=dict(kind="bar", cats="Quarter", vals=["Reviews"], title="Haypp reviews per quarter"))

    # Sentiment
    t = source_tab(wb, "Sentiment Scorecard", "Cross-brand sentiment, Haypp-only, retailer comments neutral (v2)",
        [("Source", "sentiment.py (Claude Sonnet 5.5, one rubric) on Haypp reviews Q2'25-Q1'26"), ("Collected", M["sent_date"]),
         ("What it represents", "Net brand sentiment (-1..1) and theme scores; retailer/shipping comments neutral and excluded from themes"),
         ("Coverage", "FRE and ALP: all Haypp reviews in window; 5 rivals: 300 sampled each; ZYN too few")],
        [("FRE and ALP are mid-pack; on! is the only clear laggard", f"Net sentiment: {', '.join(f'{b} {v:.2f}' for b, v in rank_v2.items())}", "No sentiment edge to claim; also no weakness", "Thesis 1", "Mixed", "Medium"),
         ("The 'moister' claim is not supported by reviews", f"Moisture mentioned in {sv2.loc['ALP','moisture_mention_rate']:.0%} (ALP) / {sv2.loc['FRE','moisture_mention_rate']:.0%} (FRE) of reviews; score ALP {sv2.loc['ALP','moisture_score']:.2f}, FRE {sv2.loc['FRE','moisture_score']:.2f} vs ZONE {sv2.loc['ZONE','moisture_score']:.2f}, VELO {sv2.loc['VELO','moisture_score']:.2f}", "Drop 'moister' from the deck or support it with product data", "Thesis 1", "Undercuts", "Medium"),
         ("FRE leads on strength; ALP is flavor-led but weak on value", f"Strength FRE {sv2.loc['FRE','strength_score']:.2f} ({sv2.loc['FRE','strength_mention_rate']:.0%} mention); ALP value {sv2.loc['ALP','value_score']:.2f}", "Matches the strength-mix data", "Thesis 1", "Mixed", "Medium")],
        [("LLM scoring", "Rubric drift", "Small score shifts", "Spot-checked 30 reviews; keep one model"), ("~300 reviews per brand", "Sampling noise ~0.04", "Mid-pack order not significant", "Report on! only as a difference"),
         ("Haypp buyers", "Online enthusiasts", "Not all buyers", "Pair with brand-site reviews")],
        [("Brand-site sentiment for FRE/ALP (v2 rules)", "Direct-buyer view", "sentiment.py --rules v2 on per_variant text (~$1)")])
    sd2 = M["sent_v2"][["brand", "n", "net_sentiment", "pct_positive", "pct_negative", "strength_score", "moisture_score", "flavor_score", "flavor_duration_score", "value_score", "quality_score", "comfort_score", "moisture_mention_rate"]].copy()
    sd2.columns = ["Brand", "Reviews", "Net sentiment", "% positive", "% negative", "Strength", "Moisture", "Flavor", "Flavor duration", "Value", "Quality", "Comfort", "Moisture mention rate"]
    for c in sd2.columns[2:]: sd2[c] = sd2[c].round(3)
    t.num_table("A. Scorecard (v2, Haypp only)", "Mean of per-review scores; retailer-only reviews scored 0", sd2.sort_values("Net sentiment", ascending=False),
        formulas=[("Net vs category avg", "={Net sentiment}{r}-AVERAGE({Net sentiment}$__R0__:{Net sentiment}$__R1__)")],
        fmts={"Reviews": fmt_int, "% positive": fmt_pct, "% negative": fmt_pct, "Moisture mention rate": fmt_pct, "Net vs category avg": "+0.00;-0.00;0.00"} | {c: "0.00" for c in ["Net sentiment", "Strength", "Moisture", "Flavor", "Flavor duration", "Value", "Quality", "Comfort"]},
        chart=dict(kind="bar", cats="Brand", vals=["Net sentiment", "Moisture"], title="Net sentiment and moisture score by brand"))

    # Brand-site review counts
    t = source_tab(wb, "Brand-Site Review Counts", "Review flow on frepouch.com and alppouch.com",
        [("Source", "review_counts.py (product-page review counts)"), ("Collected", f"Nov 6 (baseline) and {M['rc_date']}"),
         ("What it represents", "Cumulative reviews per flavor page; new reviews per day proxy direct-to-consumer demand"), ("Coverage", "All single-flavor pages")],
        [("Review flow slowed for both brands", f"ALP {B['ALP_flow_per_day']:.1f}/day (model date -> Nov 6) -> {M['ALP_flow_per_day']:.1f}/day; FRE {B['FRE_flow_per_day']:.1f} -> {M['FRE_flow_per_day']:.1f}/day", "Online demand cooling (or seasonal); consistent with the Nov 6 finding", "Thesis 1", "Undercuts", "Medium"),
         ("ALP gets ~25x FRE's online review flow", f"{M['ALP_flow_per_day']:.1f} vs {M['FRE_flow_per_day']:.1f} reviews/day", "ALP is the DTC brand", "Thesis 1", "Mixed", "High")],
        [("Reviews lag purchases; incentives", "Promo timing", "Flow is noisy", "Use 2+ windows"), ("Thanksgiving in window", "Seasonal dip", "Overstates slowdown", "Compare year-on-year")],
        [("Biweekly reruns", "Trend into Q1", "review_counts.py")])
    fvd = M["flow"][["Brand", "Line", "Flavor page", "Nov 6 count", "reviews"]].rename(columns={"reviews": f"{M['rc_date']} count"})
    t.num_table("A. Reviews per flavor page", f"New = today - Nov 6; per day = new / days ({M['flow_days']} days)", fvd,
        formulas=[("New reviews", "={" + f"{M['rc_date']} count" + "}{r}-{Nov 6 count}{r}"), ("Per day", f"={{New reviews}}{{r}}/{M['flow_days']}")],
        fmts={"Nov 6 count": fmt_int, f"{M['rc_date']} count": fmt_int, "New reviews": fmt_int, "Per day": "0.0"}, label_cols=3,
        chart=dict(kind="bar", cats="Flavor page", vals=["New reviews"], title="New reviews since Nov 6 by flavor page", width=22, height=9))

    # Shopify
    sh = M["shop"]
    t = source_tab(wb, "Shopify Products & Pricing", "Brand-site products, SKUs and prices",
        [("Source", "shopify_feed.py (/products.json)"), ("Collected", M["shop_date"]), ("What it represents", "Every product/variant with price and availability; pouch flag separates pouches from merch"),
         ("Coverage", f"FRE {M['FRE_products']} pouch products / {M['FRE_skus']} SKUs; ALP {M['ALP_products']} / {M['ALP_skus']}")],
        [("Direct online prices: ALP unchanged, FRE slightly below the Nov 6 figure", f"5-pack price per can: FRE ${pr.get('FRE',0):.2f}, ALP ${pr.get('ALP',0):.2f} (Nov 6 synthesis: $5.29 / $5.29). FRE 5-can rolls list at $25.99 ($5.20/can); the Nov 6 basis may have differed", "No price increase; no pricing power exercised online", "Thesis 1", "Mixed", "Medium"),
         ("Many products launched after the Sep 2025 PMTA filings", f"{len(M['shop_launches'])} pouch products created since 2025-09-01 (Drifters, Frontier, FRE Ice line, bundles)", "Share of sales outside pending PMTAs is growing", "PMTA risk", "Undercuts", "Medium")],
        [("List prices, not transaction prices", "Ignores promos", "Net price overstated", "Track promos"), ("created_at resets when a listing is recreated", "Old SKUs look new", "Launch count high", "Check by hand")],
        [("Weekly reruns", "Price changes and stock-outs", "shopify_feed.py")])
    shd = sh.rename(columns={"brand": "Brand", "products": "Pouch products", "skus": "SKUs", "available": "SKUs available", "post_sep25_products": "Products created after Sep 2025"})
    shd["5-pack price per can ($)"] = shd.Brand.map(pr).round(2)
    t.num_table("A. Pouch products and prices", "is_pouch products; 5-pack price / 5 (median across flavors)", shd,
        formulas=[("Availability", "={SKUs available}{r}/{SKUs}{r}")], fmts={"Availability": fmt_pct, "5-pack price per can ($)": "$0.00"},
        chart=dict(kind="bar", cats="Brand", vals=["Pouch products", "Products created after Sep 2025"], title="Pouch products and post-Sep-2025 launches"))

    # Jobs
    j = M["jobs"]
    t = source_tab(wb, "Job Postings", "TPB job postings (ClearCompany feed)",
        [("Source", "jobs.py: tpbi.clearcompany.com/api/v1/careers/jobs"), ("Collected", M["jobs_date"]), ("What it represents", "Open postings with title, location, department, posting date"),
         ("Coverage", f"{M['jobs_total']} open postings")],
        [("Sales build-out continues at a modest pace", f"{M['jobs_sales']} of {M['jobs_total']} open postings are sales (Territory Business Sales Managers in Peoria, Reno, Beaumont, Omaha; Wholesale Account Manager)", "Consistent with continued door adds; far below a 330-350 rep target pace", "Thesis 1", "Mixed", "Medium"),
         ("No Louisville plant postings on TPB's own board", f"Louisville production/QA/maintenance postings: {M['jobs_lou_plant']}", "Plant hiring likely via staffing agencies; onshoring signal not visible here", "Thesis 2 / onshoring", "Neutral", "Low")],
        [("Only TPB's ClearCompany board", "Misses agency/other boards", "Plant hiring undercounted", "Add Indeed/agency searches")],
        [("Weekly reruns", "Posting flow and time-to-fill", "jobs.py"), ("Staffing-agency postings for Louisville", "Onshoring ramp", "Manual search")])
    jd = j[["posted", "title", "location", "department"]].copy(); jd.columns = ["Posted", "Title", "Location", "Department"]
    t.note("A. Open postings (feed as scraped; counts below are formulas over this list)", F_B)
    last_ = t.text_table(["Posted", "Title", "Location", "Department"], jd.values.tolist(), number=False); first = last_ - len(jd) + 1
    t.r += 1
    t.ws.cell(t.r, 1, "Open postings").font = F_TX; t.ws.cell(t.r, 2, f"=COUNTA(B{first}:B{last_})").font = F_TX; t.r += 1
    t.ws.cell(t.r, 1, "Sales (title has Sales/Account Manager)").font = F_TX; t.ws.cell(t.r, 2, f'=COUNTIF(B{first}:B{last_},"*Sales*")+COUNTIF(B{first}:B{last_},"*Account Manager*")').font = F_TX; t.r += 1
    t.ws.cell(t.r, 1, "Louisville postings").font = F_TX; t.ws.cell(t.r, 2, f'=COUNTIF(C{first}:C{last_},"*Louisville*")').font = F_TX; t.r += 1

    # FDA
    fd = M["fda"]
    t = source_tab(wb, "FDA Authorizations", "FDA list of authorized nicotine pouch products",
        [("Source", "fda_authorizations.py: FDA 'Nicotine Pouch Products Authorized by the FDA' page"), ("Collected", M["fda_date"]), ("What it represents", "Every authorized pouch product (marketing granted orders)"),
         ("Coverage", f"{M['fda_count']} products")],
        [("No TPB product is authorized", f"{M['fda_count']} authorized products, all ZYN, on! and Velo; TPB products on the list: {M['fda_tpb']}", "FRE/ALP rely on pending PMTAs; incumbents hold the authorizations", "PMTA risk", "Undercuts", "High")],
        [("List shows grants only", "Misses denials/pending", "No read on TPB's queue", "Track FDA press releases")],
        [("Monthly reruns", "New grants/denials (alerts on changes)", "fda_authorizations.py")])
    md2 = fd.groupby("manufacturer").size().reset_index(); md2.columns = ["Manufacturer", "Products"]
    t.num_table("A. Authorized products by manufacturer", "Count of products on the FDA list", md2, formulas=[("Share", "={Products}{r}/SUM({Products}$__R0__:{Products}$__R1__)")],
        fmts={"Products": fmt_int, "Share": fmt_pct}, chart=dict(kind="bar", cats="Manufacturer", vals=["Products"], title="Authorized pouch products by manufacturer"))

    # Trends
    tq = M["trends_q"].rename(columns={"q": "Quarter"}); svs = M["trends_states"]
    t = source_tab(wb, "Google Trends", "Search interest (FRE, ALP and small rivals, no ZYN)",
        [("Source", "trends.py (pytrends), terms: FRE / ALP / Rogue / ZONE / Lucy pouches"), ("Collected", M["trends_date"]), ("What it represents", "Relative search interest (0-100, scaled to the peak of all terms), weekly and by state"),
         ("Coverage", "US, last 5 years")],
        [("ALP search runs ~2.5-3x FRE's; both peaked in Q2'26", f"Latest quarter: ALP {tq['ALP pouches'].iloc[-1]:.0f} vs FRE {tq['FRE pouches'].iloc[-1]:.0f}", "ALP is the consumer brand; interest cooled after Q2", "Thesis 1", "Mixed", "Medium"),
         ("ALP search interest is unrelated to its store footprint", "Spearman rank correlation ALP search vs ALP stores per 100k = 0.06 (state level)", "ALP demand is online/national; stores lag in high-search states (DC, NJ, IA, MD)", "Thesis 1", "Mixed", "Medium")],
        [("Relative index", "Rescaled each pull", "Only within-pull comparisons", "Keep terms fixed"), ("Google rate-limits cloud IPs", "Missing runs", "Gaps", "Run locally")],
        [("Monthly local runs", "Trend continuity", "trends.py from a home/campus network")])
    t.num_table("A. Search interest by quarter", "Mean weekly index per quarter", tq, formulas=[("ALP / FRE", "=IFERROR({ALP pouches}{r}/{FRE pouches}{r},\"\")")],
        fmts={"FRE pouches": "0.0", "ALP pouches": "0.0", "ALP / FRE": "0.0x"},
        chart=dict(kind="line", cats="Quarter", vals=["FRE pouches", "ALP pouches"], title="Search interest by quarter"))
    cols = [c for c in ["geoName", "ALP pouches", "FRE pouches", "alp_stores", "fre_stores", "pop"] if c in svs.columns or c == "geoName"]
    svd = svs.reset_index() if "geoName" not in svs.columns else svs
    svd = svd[["geoName", "ALP pouches", "FRE pouches", "alp_stores", "fre_stores", "pop"]].sort_values("ALP pouches", ascending=False).head(20)
    svd.columns = ["State", "ALP search", "FRE search", "ALP stores", "FRE stores", "Population"]
    lay = t.num_table("B. Search vs footprint (top 20 states by ALP search)", "Stores per 100k = stores / population x 100,000; CORREL over these 20 states", svd,
        formulas=[("ALP stores per 100k", "={ALP stores}{r}/{Population}{r}*100000"), ("FRE stores per 100k", "={FRE stores}{r}/{Population}{r}*100000")],
        fmts={"ALP stores": fmt_int, "FRE stores": fmt_int, "Population": fmt_int, "ALP stores per 100k": "0.0", "FRE stores per 100k": "0.0"})
    c = lay["col"]; t.ws.cell(t.r, 1, "Correlation, ALP search vs ALP stores per 100k (these states)").font = F_TX
    t.ws.cell(t.r, 3, f"=CORREL({c['ALP search']}{lay['r0']}:{c['ALP search']}{lay['r1']},{c['ALP stores per 100k']}{lay['r0']}:{c['ALP stores per 100k']}{lay['r1']})").number_format = "0.00"; t.r += 2

    # Manual checks
    t = source_tab(wb, "Manual Checks (Store Walk)", "In-store checks vs the locators",
        [("Source", f"{USER_INPUTS['boston_note']}; data/manual/store_checks.csv ({M['manual_rows']} logged rows)"), ("Collected", "Nov 2026 (user-reported)"),
         ("What it represents", "Whether FRE/ALP are actually on shelf in stores near Boston"), ("Coverage", f"~{USER_INPUTS['boston_stores_low']}-{USER_INPUTS['boston_stores_high']} stores, one metro")],
        [("Locators overstate shelf presence", f"FRE on shelf in {USER_INPUTS['boston_fre_carrying']} of ~{USER_INPUTS['boston_stores_low']}-{USER_INPUTS['boston_stores_high']} stores; ALP in {USER_INPUTS['boston_alp_carrying']}", "Use locator counts as an upper bound; MA is a flavor-ban state", "Thesis 1", "Undercuts", "Low")],
        [("One metro in a flavor-ban state (MA)", "Low presence", "Understates national shelf rate", "Sample high-penetration states"), ("User-reported, not logged per store", "Unverifiable", "Low confidence", "Log each store in store_checks.csv")],
        [("~30-ZIP delivery-app / store sample", "Shelf rate by state group and prices", "Manual; log in data/manual/store_checks.csv")])
    mi = t.assumptions("A. Boston store walk (user-reported)", [("Stores visited, low", USER_INPUTS["boston_stores_low"], "stores", "User-reported"), ("Stores visited, high", USER_INPUTS["boston_stores_high"], "stores", "User-reported"),
                       ("Stores carrying FRE", USER_INPUTS["boston_fre_carrying"], "stores", "User-reported"), ("Stores carrying ALP", USER_INPUTS["boston_alp_carrying"], "stores", "User-reported")])
    for lab, f in [("FRE shelf rate, range high", f"={mi['Stores carrying FRE']}/{mi['Stores visited, low']}"), ("FRE shelf rate, range low", f"={mi['Stores carrying FRE']}/{mi['Stores visited, high']}"),
                   ("ALP shelf rate, range high", f"={mi['Stores carrying ALP']}/{mi['Stores visited, low']}"), ("ALP shelf rate, range low", f"={mi['Stores carrying ALP']}/{mi['Stores visited, high']}")]:
        t.ws.cell(t.r, 2, lab).font = F_TX; c2 = t.ws.cell(t.r, 3, f); c2.number_format = fmt_pct; t.r += 1

    # ---------- Key Findings
    kf = [
        ("Model FY30 store counts exceed the saturation ceiling", f"FY30E {MV['fre_fy30']:,.0f} FRE / {MV['alp_fy30']:,.0f} ALP vs ceiling {nat.loc['FRE','ceiling_all_channels']:,.0f} / {nat.loc['ALP','ceiling_all_channels']:,.0f} (locator basis; {nat.loc['FRE','FY30E / (ceiling/1.2)']:.1f}x / {nat.loc['ALP','FY30E / (ceiling/1.2)']:.1f}x at ratio 1.2)", "Saturation Model & Backtest", "Thesis 1 revenue", "Undercuts", "Medium", "Cap the FY30 store path; show ceiling chart"),
        ("Model Q4 Modern Oral is ~20% above alt data and guidance", f"4Q26E ${MV['mo_4q26']:.1f}M vs nowcast ${nc['nowcast_a_q3_ratio_musd']:.1f}-{nc['nowcast_b_avg_q2q3_ratio_musd']:.1f}M and guidance-implied $65-75M", "Census Imports & Nowcast", "Thesis 1 revenue", "Undercuts", "Medium", "Lower 4Q26E; pre-register the nowcast"),
        ("Import nowcast called Q3 within 4%; model missed by 19%", f"Q3 actual $74.4M vs nowcast ${B['q3_nowcast_import']}M and model ${B['model_3q26e']}M", "Census Imports & Nowcast", "Thesis 1 revenue", "Supports", "High", "Credibility slide for the alt-data method"),
        ("ALP Nov 'adds' are re-listings; real ALP doors flat in Nov", f"{M['ALP_relistings (within 100 m of a Nov 6 store)']:,.0f} of {M['ALP_new_keys']:,.0f} new IDs are re-listings; real net {alp_net:+,.0f}", "Store Locators & Changes", "Thesis 1 revenue", "Mixed", "High", "Correct any '+5% ALP' claim"),
        ("ALP Jun -> Nov door growth confirmed real", f"{jun:,.0f} -> {M['ALP_nov_listings']:,.0f} (+{M['ALP_nov_listings']/jun-1:.0%}); confirmed on the Q3 IR call", "Store Locators & Changes", "Thesis 1 revenue", "Supports", "High", "ALP distribution upside through Q3"),
        ("Walgreens FRE in-stock collapsed", f"{M['walgreens_nov_rate']:.0%} -> {M['walgreens_now_rate']:.0%} in-stock; drives the whole FRE in-stock decline", "Store Locators & Changes", "Thesis 1 revenue", "Undercuts", "Medium", "Management question; verify in store"),
        ("FRE still adding doors with negligible churn", f"Net new {fre_net:+,.0f} ({M['FRE_net_new_locations_%']:.1f}%) in {M['flow_days']} days; churn {M['FRE_churn_% (drops/nov)']:.2f}%", "Store Locators & Changes", "Thesis 1 revenue", "Supports", "High", "Distribution momentum"),
        ("Census confirms ~$1.33/can landed cost", f"Q3 landed ${M['landed_q3']:.2f}/can; duty ~16%", "Census Imports & Nowcast", "Thesis 2 margins", "Supports", "Medium", "Margin bridge cost line"),
        ("No TPB product is FDA-authorized", f"{M['fda_count']} authorized pouches, all ZYN/on!/Velo", "FDA Authorizations", "PMTA risk", "Undercuts", "High", "Risk slide"),
        ("Many products launched after the PMTA filings", f"{len(M['shop_launches'])} pouch products created since Sep 2025", "Shopify Products & Pricing", "PMTA risk", "Undercuts", "Medium", "Risk slide; management question"),
        ("FRE is the high-strength brand", f"FRE 12mg+ {M['fre_12plus_all']:.0%} (brand site), {M['fre_nk_12plus']:.0%} (Nicokick); ALP {M['alp_12plus_since_q2']:.0%} since 12mg launch", "Per-Variant Reviews", "PMTA risk", "Mixed", "High", "Differentiation + partial-denial scenario"),
        ("ALP whitespace is gated by a few head offices", f"Walgreens, Casey's, QuikTrip, Wawa etc.: {int(gated.fre.sum()):,} FRE stores with ~no ALP", "Chain Whitespace", "ALP brand risk", "Mixed", "High", "Ask: whitespace or chain refusal?"),
        ("Locator counts overstate shelf presence", f"Boston walk: FRE {USER_INPUTS['boston_fre_carrying']} / ~{USER_INPUTS['boston_stores_low']}-{USER_INPUTS['boston_stores_high']}, ALP {USER_INPUTS['boston_alp_carrying']}", "Manual Checks (Store Walk)", "Thesis 1 revenue", "Undercuts", "Low", "Use in-stock / Nielsen counts"),
        ("Sentiment: FRE/ALP mid-pack, no edge", f"Net sentiment {', '.join(f'{b} {v:.2f}' for b, v in rank_v2.items())}", "Sentiment Scorecard", "Competition", "Mixed", "Medium", "Avoid 'best-loved brand' claims"),
        ("'Moister' is not supported by reviews", f"ALP moisture {sv2.loc['ALP','moisture_score']:.2f} vs ZONE {sv2.loc['ZONE','moisture_score']:.2f}, VELO {sv2.loc['VELO','moisture_score']:.2f}; mentioned in {sv2.loc['ALP','moisture_mention_rate']:.0%} of ALP reviews", "Sentiment Scorecard", "Competition", "Undercuts", "Medium", "Drop or substantiate the claim"),
        ("ALP Frontier is poorly rated", f"{frontier.stars.min():.1f}-{frontier.stars.max():.1f} stars on {int(frontier.reviews.sum()):,} reviews", "Per-Variant Reviews", "ALP brand risk", "Undercuts", "High", "New-line risk"),
        ("Brand-site review flow slowed", f"ALP {B['ALP_flow_per_day']:.0f} -> {M['ALP_flow_per_day']:.0f}/day; FRE {B['FRE_flow_per_day']:.1f} -> {M['FRE_flow_per_day']:.1f}/day", "Brand-Site Review Counts", "Thesis 1 revenue", "Undercuts", "Medium", "Temper online growth"),
        ("Whitespace does not predict near-term doors", f"Backtest: {bt['share_of_adds_top10%']:.0%} of adds in top 10% (random 10%)", "Saturation Model & Backtest", "Thesis 1 revenue", "Mixed", "Low", "Use whitespace for size, not timing"),
        ("ALP search ~2.5-3x FRE, unrelated to footprint", f"ALP {tq['ALP pouches'].iloc[-1]:.0f} vs FRE {tq['FRE pouches'].iloc[-1]:.0f}; state correlation ~0", "Google Trends", "Thesis 1 revenue", "Mixed", "Medium", "ALP is a national online brand"),
        ("Sales build-out modest; no plant postings", f"{M['jobs_sales']} of {M['jobs_total']} postings sales; {M['jobs_lou_plant']} Louisville plant", "Job Postings", "Thesis 1 revenue", "Mixed", "Medium", "Ask about rep target and plant staffing"),
    ]
    s = Sheet(wb, "Key Findings", widths=(5, 46, 52, 26, 18, 13, 12, 36)); s.title("Key Findings (ranked by importance to the pitch)", f"Built {date} from data/; directions: green supports, red undercuts, yellow mixed")
    s.text_table(["Finding", "Key numbers", "Source tab", "Thesis", "Direction", "Confidence", "Deck use"], kf, dir_col=4)
    wb.move_sheet("Key Findings", offset=-(len(wb.sheetnames) - 2))

    # ---------- Counter-Evidence
    ce = [
        ("Model FY30 stores 1.5-2.2x the ceiling", "Saturation Model", "Show the ceiling; argue chain wins (Walgreens/Casey's ALP) as upside path", "High"),
        ("Q4 model 20% above nowcast and guidance", "Census Imports & Nowcast", "Pre-register the nowcast; present model as bull case or lower 4Q26E", "High"),
        ("Walgreens FRE in-stock 93% -> 57%", "Store Locators", "Verify in store; if real, frame as one-chain issue (flips balanced elsewhere)", "High"),
        ("ALP doors flat in November", "Store Locators", "Three-week window; Jun-Nov growth confirmed by IR", "Medium"),
        ("No TPB FDA authorizations; launches after filings", "FDA / Shopify", "Size a partial-denial scenario; incumbents' authorizations are flavor-limited", "High"),
        ("Moister claim unsupported", "Sentiment", "Drop the claim or cite product moisture data", "Medium"),
        ("Locators overstate shelf presence", "Manual Checks", "Use in-stock / Nielsen counts for revenue; locator only for reach", "Medium"),
        ("ALP Frontier and Sweet Nectar poorly rated", "Per-Variant Reviews", "Limited-release lines; core flavors rated 4.4-4.7", "Low"),
        ("Online review flow slowing", "Brand-Site Review Counts", "Seasonality (Thanksgiving); growth shifting to retail doors", "Medium"),
        ("Whitespace gated by head offices", "Chain Whitespace", "Name it as upside optionality, not base case", "Medium"),
    ]
    s = Sheet(wb, "Counter-Evidence", widths=(5, 44, 26, 60, 12)); s.title("Counter-Evidence", "Findings that cut against the theses")
    s.text_table(["Finding", "Source tab", "Suggested response", "Severity"], ce)

    # ---------- Model Implications
    mi_rows = [
        ("Revenue Build row 81 / FY30E", "FRE store count (Nielsen basis)", MV["fre_fy30"], f"Ceiling {nat.loc['FRE','ceiling_all_channels']:,.0f} locator = {nat.loc['FRE','ceiling / 1.2 (Nielsen basis)']:,.0f}-{nat.loc['FRE','ceiling / 2.0 (Nielsen basis)']:,.0f} Nielsen", "Cap FY30 FRE stores near 88k (ratio 1.2) or lower"),
        ("Revenue Build row 48 / FY30E", "ALP store count (Nielsen basis)", MV["alp_fy30"], f"Ceiling {nat.loc['ALP','ceiling_all_channels']:,.0f} locator = {nat.loc['ALP','ceiling / 1.2 (Nielsen basis)']:,.0f}-{nat.loc['ALP','ceiling / 2.0 (Nielsen basis)']:,.0f} Nielsen", "Cap FY30 ALP stores near 40k unless chain wins are modelled"),
        ("Revenue Build row 98 / 4Q26E", "Modern Oral net sales ($M)", round(MV["mo_4q26"], 1), f"Nowcast ${nc['nowcast_a_q3_ratio_musd']:.1f}-{nc['nowcast_b_avg_q2q3_ratio_musd']:.1f}M; guidance $65-75M", "Lower 4Q26E toward $75M"),
        ("Revenue Build row 89 / Scenarios & Drivers Q65", "FRE cans per store, 4Q26E+", round(MV["fre_cps_4q26"], 1), f"3Q26A actual {MV['fre_cps_3q26a']:.1f}; in-stock rate falling", "Use 109.7 (3Q26A), optionally +2%/qtr"),
        ("Revenue Build row 48 / 4Q26E", "ALP store count, 4Q26E (Nielsen basis)", round(MV["alp_4q26"]), f"Locator {M['ALP_nov_listings']+alp_net:,.0f} / 1.19 = {(M['ALP_nov_listings']+alp_net)/1.19:,.0f} Nielsen-equivalent; flat in Nov", "Model may understate ALP doors near term; hold growth flat for Nov-Dec"),
        ("Revenue Build row 77", "Store price per can ($)", MV["store_price"], f"Census landed cost ${M['landed_q3']:.2f}/can", "No change; implies ~62% unit gross margin before other costs"),
    ]
    s = Sheet(wb, "Model Implications", widths=(5, 34, 34, 18, 52, 46)); s.title("Model Implications", "Current values read from reference/model/TPB_Final_Pitch_MODL_V2.xlsx (read-only); blue = model value")
    end = s.text_table(["Sheet / driver", "What", "Current model value", "What the data supports", "Suggested change"], mi_rows)
    for rr in range(end - len(mi_rows) + 1, end + 1):
        c = s.ws.cell(rr, 4); c.font = F_IN; c.number_format = "#,##0.0"

    # ---------- Source Register
    sr = [("Census imports", "api.census.gov intltrade imports HS10 2404910000", "census_imports.py", f"2022-01 to {M['census_latest_month']}", "India-origin pouch imports", "Can-weight assumption", "Use ratios"),
          ("FRE locator", "local.frepouch.com map tiles", "fre_locator.py", f"Nov 6, {M['loc_date']}", "FRE listings + in-stock", "Listings not shelf", "In-stock flag; walks"),
          ("ALP locator", "stockist.co API (tag map_pqkj57y3)", "alp_locator.py", f"Mar-Jun 2026 (via model), Nov 6, {M['loc_date']}", "ALP listings", "Re-listings inflate", "100 m rule"),
          ("Outlet universe", "Overture Maps (reference, Nov 6)", "universe.py", "Nov 6, 2026", "All US outlets by channel", "Misses 29% of TPB stores", "Imputed"),
          ("Saturation model", "Universe + locators", "saturation_model.py", M["loc_date"], "Store ceiling", "Mature-state fit", "Two methods agree"),
          ("Brand-site reviews (variant)", "Yotpo (FRE), Loox (ALP)", "per_variant_reviews.py", M["pv_date"], "Strength mix, stars", "Incentivized", "Relative use"),
          ("Haypp reviews", "nicokick.com/us, northerner.com/us", "haypp_reviews.py", M["haypp_date"], "Third-party reviews", "Enthusiasts; May-26 break", "Window Q2'25-Q1'26"),
          ("Sentiment", "Claude Sonnet 5.5 on Haypp text", "sentiment.py", M["sent_date"], "Brand sentiment/themes", "LLM rubric", "Spot-checks; v2 rules"),
          ("Review counts", "frepouch.com, alppouch.com", "review_counts.py", f"Nov 6, {M['rc_date']}", "DTC demand proxy", "Promos, seasonality", "Multiple windows"),
          ("Shopify products", "/products.json", "shopify_feed.py", M["shop_date"], "SKUs, prices", "List prices", "Track promos"),
          ("Job postings", "tpbi.clearcompany.com", "jobs.py", M["jobs_date"], "Open roles", "Own board only", "Add agencies"),
          ("FDA authorizations", "fda.gov authorized pouch list", "fda_authorizations.py", M["fda_date"], "Authorized products", "Grants only", "Press releases"),
          ("Google Trends", "trends.google.com (pytrends)", "trends.py", M["trends_date"], "Search interest", "Relative index", "Fixed terms"),
          ("Store walk", "User-reported (Boston)", "manual", "Nov 2026", "Shelf presence", "One metro", "Log per store")]
    s = Sheet(wb, "Source Register", widths=(5, 24, 34, 24, 30, 26, 26, 22)); s.title("Source Register")
    s.text_table(["Dataset", "Source / URL", "Scraper", "Date range", "What it measures", "Skew", "Mitigation"], sr)

    for w in wb.worksheets: w.sheet_view.showGridLines = False
    p = out / f"TPB_Alt_Data_Synthesis_{date}.xlsx"; wb.save(p); return p

def fix_ranges(lay):
    """Replace $__R0__/$__R1__ placeholders (absolute first/last data row) in a table's formulas."""
    if not lay: return
    ws = lay["ws"]
    for row in ws.iter_rows(min_row=lay["r0"], max_row=lay["r1"]):
        for c in row:
            if isinstance(c.value, str) and "__R" in c.value:
                c.value = c.value.replace("$__R0__", f"${lay['r0']}").replace("$__R1__", f"${lay['r1']}")

# make num_table fix placeholders automatically
_orig_num_table = Sheet.num_table
def _num_table(self, *a, **k):
    lay = _orig_num_table(self, *a, **k); fix_ranges(lay); return lay
Sheet.num_table = _num_table

# ----------------------------------------------------------------------------------------------- comparison
def headline(M, B):
    """Flat metric dict (also saved to metrics.json for the next run)."""
    nc = M["nowcast"]; hw = M["haypp_window"]; tot = hw.sum()
    return {
        "FRE listings (clean)": M["FRE_today_listings"], "FRE in stock": M["FRE_today_in_stock"], "ALP listings (Stockist IDs)": M["ALP_today_listings"],
        "FRE real net new stores (vs Nov 6)": M["FRE_net_new_locations"], "ALP real net new stores (vs Nov 6)": M["ALP_net_new_locations"],
        "FRE churn % (drops / Nov 6)": M["FRE_churn_% (drops/nov)"] / 100, "Walgreens FRE in-stock rate": M["walgreens_now_rate"],
        "ALP 12mg+ share (brand site, since Q2'26)": M["alp_12plus_since_q2"], "FRE 12mg+ share (Nicokick)": M["fre_nk_12plus"],
        "ALP review flow per day (incl. Drifters)": M["ALP_flow_per_day"], "FRE review flow per day": M["FRE_flow_per_day"],
        "ALP brand-site reviews (total)": float(M["ALP_reviews_now"]), "FRE brand-site reviews (total)": float(M["FRE_reviews_now"]),
        "FRE Haypp share Q2'25-Q1'26": hw.get("FRE", 0) / tot, "ALP Haypp share Q2'25-Q1'26": hw.get("ALP", 0) / tot,
        "Census latest month": M["census_latest_month"], "Q4'26 nowcast (a) $M": nc["nowcast_a_q3_ratio_musd"], "Q4'26 nowcast (b) $M": nc["nowcast_b_avg_q2q3_ratio_musd"],
        "Landed $/can (Q3'26)": M["landed_q3"], "Open job postings": M["jobs_total"], "Sales postings": M["jobs_sales"], "Louisville plant postings": M["jobs_lou_plant"],
        "FDA authorized pouch products": M["fda_count"], "FRE pouch SKUs": M["FRE_skus"], "ALP pouch SKUs": M["ALP_skus"],
        "FRE 5-pack price per can": M["price5"].get("FRE"), "ALP 5-pack price per can": M["price5"].get("ALP"),
    }

def nov6_headline(B):
    tot = B["haypp_window"].sum()
    return {"FRE listings (clean)": B["FRE_listings"], "FRE in stock": B["FRE_in_stock"], "ALP listings (Stockist IDs)": B["ALP_listings"],
            "Walgreens FRE in-stock rate": B["walgreens_rate"], "FRE 12mg+ share (Nicokick)": B["fre_nk_12plus"],
            "ALP review flow per day (incl. Drifters)": B["ALP_flow_per_day"], "FRE review flow per day": B["FRE_flow_per_day"],
            "ALP brand-site reviews (total)": float(B["ALP_reviews"]), "FRE brand-site reviews (total)": float(B["FRE_reviews"]),
            "FRE Haypp share Q2'25-Q1'26": B["haypp_window"].get("FRE", 0) / tot, "ALP Haypp share Q2'25-Q1'26": B["haypp_window"].get("ALP", 0) / tot,
            "Census latest month": B["census_latest_month"], "Landed $/can (Q3'26)": B["landed_q3"],
            "FRE 5-pack price per can": B["price5"]["FRE"], "ALP 5-pack price per can": B["price5"]["ALP"]}

INTERP = {
    "FRE listings (clean)": "FRE doors still growing slowly", "FRE in stock": "Driven by the Walgreens in-stock drop",
    "ALP listings (Stockist IDs)": "Raw IDs inflated by re-listings; see real net new", "ALP real net new stores (vs Nov 6)": "ALP doors flat in November",
    "FRE real net new stores (vs Nov 6)": "Steady FRE door adds", "Walgreens FRE in-stock rate": "Chain-wide drop; verify in store",
    "FRE 12mg+ share (Nicokick)": "Method now de-duplicated; strength skew confirmed", "ALP review flow per day (incl. Drifters)": "Online demand cooling (part seasonal)",
    "FRE review flow per day": "Small base; slowing", "FRE Haypp share Q2'25-Q1'26": "Method change (de-duplication); same window",
    "ALP Haypp share Q2'25-Q1'26": "Method change (de-duplication); same window", "Census latest month": "No new Census month yet (Oct due early Dec)",
    "Landed $/can (Q3'26)": "Same Census data", "FRE 5-pack price per can": "5-can roll $25.99 = $5.20/can; Nov 6 basis may differ (no price rise)", "ALP 5-pack price per can": "No price change",
}

def build_comparison(M, B, P, pdate, out, date):
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    cur = headline(M, B); nov = nov6_headline(B)
    s = Sheet(wb, "Summary", widths=(5, 40, 14, 12, 18, 14, 12, 14, 12, 14, 14, 12, 46))
    s.title(f"TPB alt data: this scrape ({date}) vs prior", f"Prior = most recent prior package in outputs/ ({pdate or 'none yet'}); Nov 6, 2026 baseline always shown")
    hdr = ["Metric", "Prior value", "Prior date", "Prior source", "Current value", "Current date", "Abs change", "% change", "Nov 6 baseline", "Abs vs Nov 6", "% vs Nov 6", "Interpretation"]
    for j, h in enumerate(hdr, 2):
        c = s.ws.cell(s.r, j, h); c.font = F_HDR; c.fill = FILL_HDR; c.alignment = WRAP
    s.r += 1; r0 = s.r
    for k, v in cur.items():
        pv, psrc, pd_ = (P.get(k), "prior package", pdate) if P and k in P else (nov.get(k), "Nov 6 baseline" if k in nov else "n/a (first measured)", NOV6 if k in nov else "")
        row = [k, pv, pd_, psrc, v, date]
        for j, x in enumerate(row, 2):
            c = s.ws.cell(s.r, j, x); c.font = F_IN if j in (3, 6) else F_TX
        num = isinstance(v, (int, float)) and isinstance(pv, (int, float))
        s.ws.cell(s.r, 8, f"=F{s.r}-C{s.r}" if num else "")
        s.ws.cell(s.r, 9, f"=IFERROR(F{s.r}/C{s.r}-1,\"\")" if num else "")
        nv = nov.get(k); c = s.ws.cell(s.r, 10, nv); c.font = F_IN
        numn = isinstance(v, (int, float)) and isinstance(nv, (int, float))
        s.ws.cell(s.r, 11, f"=F{s.r}-J{s.r}" if numn else ""); s.ws.cell(s.r, 12, f"=IFERROR(F{s.r}/J{s.r}-1,\"\")" if numn else "")
        s.ws.cell(s.r, 13, INTERP.get(k, "")).font = F_TX
        is_rate = any(x in k for x in ["share", "rate", "churn"]); is_money = "$" in k or "price" in k
        for col in (3, 6, 8, 10, 11):
            s.ws.cell(s.r, col).number_format = "0.0%" if is_rate else ("$0.00" if is_money and "M" not in k else "#,##0.0;(#,##0.0);-")
        for col in (9, 12): s.ws.cell(s.r, col).number_format = "+0.0%;-0.0%;0.0%"
        s.r += 1
    r1 = s.r - 1
    for rng in (f"I{r0}:I{r1}", f"L{r0}:L{r1}"):
        s.ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["0"], fill=PatternFill("solid", fgColor="C6EFCE")))
        s.ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor="FFC7CE")))
    s.r += 1; s.note("Blue = recorded value (prior package metrics.json, Nov 6 reference files, or this run). Black = formula. Green/red = increase/decrease.")
    s.note("Nov 6 Haypp shares and FRE Nicokick 12mg+ used the earlier (non-de-duplicated) method; treat those changes as method changes.")

    def detail(name, title, how, df, formulas, fmts, chart=None, label_cols=1, hl=None):
        d = Sheet(wb, name); d.title(title)
        lay = d.num_table(title, how, df, formulas=formulas, fmts=fmts, chart=chart, label_cols=label_cols)
        for col in (hl or []):
            L_ = lay["col"][col]; rng = f"{L_}{lay['r0']}:{L_}{lay['r1']}"
            d.ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=["0"], fill=PatternFill("solid", fgColor="C6EFCE")))
            d.ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor="FFC7CE")))
        return d
    bs = M["loc_by_state"]
    for b in ["FRE", "ALP"]:
        x = bs[bs.brand == b][["state", "nov", "relistings", "adds", "drops"] + (["flips_to_out", "flips_to_in"] if b == "FRE" else [])].copy()
        x.columns = ["State", "Nov 6 listings", "Re-listings", "New locations", "Drops"] + (["Flips to out", "Flips to in"] if b == "FRE" else [])
        x = x.sort_values("Nov 6 listings", ascending=False)
        f = [("Net new", "={New locations}{r}-{Drops}{r}"), ("Net new %", "=IFERROR({Net new}{r}/{Nov 6 listings}{r},\"\")")]
        if b == "FRE": f.append(("Net in-stock flips", "={Flips to in}{r}-{Flips to out}{r}"))
        detail(f"{b} by State", f"{b} locator by state: Nov 6 vs {M['loc_date']}", "changes_vs_baseline.py; new location = new key >100 m from any Nov 6 store", x, f,
               {c: "#,##0;(#,##0);-" for c in x.columns[1:]} | {"Net new": "#,##0;(#,##0);-", "Net new %": "0.0%", "Net in-stock flips": "#,##0;(#,##0);-"},
               chart=dict(kind="bar", cats="State", vals=["Net new"], title=f"{b} net new locations by state", width=26), hl=["Net new"] + (["Net in-stock flips"] if b == "FRE" else []))
        y = M["loc_by_chain"]; y = y[y.brand == b].sort_values("nov", ascending=False).head(40)
        y = y[["chain", "nov", "relistings", "adds", "drops"] + (["flips_to_out", "flips_to_in"] if b == "FRE" else [])]
        y.columns = ["Chain", "Nov 6 listings", "Re-listings", "New locations", "Drops"] + (["Flips to out", "Flips to in"] if b == "FRE" else [])
        detail(f"{b} by Chain", f"{b} locator by chain (40 largest): Nov 6 vs {M['loc_date']}", "changes_vs_baseline.py by_chain", y, f,
               {c: "#,##0;(#,##0);-" for c in y.columns[1:]} | {"Net new": "#,##0;(#,##0);-", "Net new %": "0.0%", "Net in-stock flips": "#,##0;(#,##0);-"}, hl=["Net new"])
    ic = M["instock_chains"]
    detail("FRE In-Stock by Chain", "FRE in-stock rate by chain: Nov 6 vs today", "Locator in-stock flag", ic,
           [("Nov 6 rate", "=IFERROR({Nov 6 in stock}{r}/{Nov 6 listings}{r},\"\")"), ("Today rate", "=IFERROR({Today in stock}{r}/{Today listings}{r},\"\")"), ("Change (pts)", "=IFERROR({Today rate}{r}-{Nov 6 rate}{r},\"\")")],
           {"Nov 6 rate": "0.0%", "Today rate": "0.0%", "Change (pts)": "+0.0%;-0.0%;0.0%"}, chart=dict(kind="bar", cats="Chain", vals=["Nov 6 rate", "Today rate"], title="FRE in-stock rate by chain", y_fmt="0%"), hl=["Change (pts)"])
    fv = M["flow"][["Brand", "Line", "Flavor page", "Nov 6 count", "reviews"]].rename(columns={"reviews": "Current count"})
    detail("Review Counts by Flavor", f"Brand-site review counts: Nov 6 vs {M['rc_date']}", f"Per day over {M['flow_days']} days", fv,
           [("New reviews", "={Current count}{r}-{Nov 6 count}{r}"), ("Per day", f"={{New reviews}}{{r}}/{M['flow_days']}"), ("% change", "=IFERROR({Current count}{r}/{Nov 6 count}{r}-1,\"\")")],
           {"Nov 6 count": "#,##0", "Current count": "#,##0", "New reviews": "#,##0", "Per day": "0.0", "% change": "0.0%"}, label_cols=3,
           chart=dict(kind="bar", cats="Flavor page", vals=["New reviews"], title="New reviews since Nov 6", width=24), hl=["New reviews"])
    hw = M["haypp_window"]; brands = sorted(set(hw.index) | set(B["haypp_window"].index))
    hd = pd.DataFrame({"Brand": brands, "Nov 6 reviews (window)": [int(B["haypp_window"].get(b, 0)) for b in brands], "Current reviews (window)": [int(hw.get(b, 0)) for b in brands]})
    d = detail("Haypp by Brand", "Haypp reviews Q2'25-Q1'26: Nov 6 vs current", "Nov 6 = one row per brand per site; current = unique reviews (de-duplicated)", hd,
               [("Nov 6 share", "={Nov 6 reviews (window)}{r}/SUM({Nov 6 reviews (window)}$__R0__:{Nov 6 reviews (window)}$__R1__)"),
                ("Current share", "={Current reviews (window)}{r}/SUM({Current reviews (window)}$__R0__:{Current reviews (window)}$__R1__)"),
                ("Share change (pts)", "={Current share}{r}-{Nov 6 share}{r}")],
               {"Nov 6 reviews (window)": "#,##0", "Current reviews (window)": "#,##0", "Nov 6 share": "0.0%", "Current share": "0.0%", "Share change (pts)": "+0.0%;-0.0%;0.0%"},
               chart=dict(kind="bar", cats="Brand", vals=["Nov 6 share", "Current share"], title="Haypp share, Nov 6 vs current", y_fmt="0%"), hl=["Share change (pts)"])
    pr = pd.DataFrame([["FRE", B["price5"]["FRE"], M["price5"].get("FRE"), None, M["FRE_skus"]], ["ALP", B["price5"]["ALP"], M["price5"].get("ALP"), None, M["ALP_skus"]]],
                      columns=["Brand", "Nov 6 5-pack $/can", "Current 5-pack $/can", "Nov 6 SKUs", "Current SKUs"])
    detail("Pricing & SKUs", "Direct online price per can and pouch SKUs", "5-pack price / 5; Nov 6 prices from the prior synthesis (SKU count not recorded then)", pr.drop(columns=["Nov 6 SKUs"]),
           [("Price change", "={Current 5-pack $/can}{r}-{Nov 6 5-pack $/can}{r}"), ("Price % change", "=IFERROR({Current 5-pack $/can}{r}/{Nov 6 5-pack $/can}{r}-1,\"\")")],
           {"Nov 6 5-pack $/can": "$0.00", "Current 5-pack $/can": "$0.00", "Price change": "$0.00", "Price % change": "0.0%", "Current SKUs": "#,##0"}, hl=["Price change"])
    cq = M["census_q"][["quarter", "cans_m", "modern_oral_net_sales_musd"]].copy(); cq.columns = ["Quarter", "Current cans (M)", "Reported Modern Oral ($M)"]
    prior_c = {"2025Q1": 8.003, "2025Q2": 9.507, "2025Q3": 2.409, "2025Q4": 3.059, "2026Q1": 1.777, "2026Q2": 18.779, "2026Q3": 21.305}
    cq.insert(1, "Nov 6 cans (M)", cq.Quarter.map(prior_c))
    detail("Census Quarterly", "India import cans by quarter: Nov 6 synthesis vs current pull", "Nov 6 values from the prior synthesis India Imports tab", cq,
           [("Revision (M cans)", "=IFERROR({Current cans (M)}{r}-{Nov 6 cans (M)}{r},\"\")")], {"Nov 6 cans (M)": "0.000", "Current cans (M)": "0.000", "Revision (M cans)": "+0.000;-0.000;0.000", "Reported Modern Oral ($M)": "0.0"},
           chart=dict(kind="bar", cats="Quarter", vals=["Nov 6 cans (M)", "Current cans (M)"], title="India import cans: Nov 6 vs current"), hl=["Revision (M cans)"])
    # earlier dated snapshots in data/
    snap = []
    for p in sorted(DATA.rglob("*20??-??-??*.*")):
        if EXCLUDE.search(str(p)) or p.suffix not in (".csv", ".xlsx"): continue
        key = re.sub(r"_?20\d\d-\d\d-\d\d", "", str(p.relative_to(DATA)))
        try: rows = sum(1 for _ in open(p, encoding="utf-8", errors="ignore")) - 1 if p.suffix == ".csv" else sum(len(v) for v in pd.read_excel(p, sheet_name=None).values())
        except Exception: rows = None
        snap.append([key, fdate(p), rows])
    sd = pd.DataFrame(snap, columns=["Dataset", "Date", "Rows"])
    multi = sd.groupby("Dataset").filter(lambda g: len(g) > 1)
    s2 = Sheet(wb, "Dated Snapshots", widths=(48, 14, 14, 14, 14, 14)); s2.title("Every dated snapshot in data/", "Datasets with more than one dated file are compared latest vs previous below")
    s2.text_table(["Dataset", "Date", "Rows"], sd.values.tolist(), number=False, wrap=False)
    if len(multi):
        cmp_rows = []
        for k, g in multi.groupby("Dataset"):
            g = g.sort_values("Date"); cmp_rows.append([k, g.Date.iloc[-2], g.Rows.iloc[-2], g.Date.iloc[-1], g.Rows.iloc[-1]])
        cdf = pd.DataFrame(cmp_rows, columns=["Dataset", "Previous date", "Previous rows", "Latest date", "Latest rows"])
        s2.r += 1; s2.num_table("Latest vs previous snapshot", "Row counts per dated file", cdf, formulas=[("Row change", "={Latest rows}{r}-{Previous rows}{r}")],
                                 fmts={"Previous rows": "#,##0", "Latest rows": "#,##0", "Row change": "+#,##0;-#,##0;0"})
    pv0 = sorted(DATA.glob("per_variant/reviews_*.csv"))
    if len(pv0) >= 2:
        a0, a1 = pd.read_csv(pv0[-2], low_memory=False), pd.read_csv(pv0[-1], low_memory=False)
        t = pd.DataFrame({"Brand": ["ALP", "FRE"], f"Reviews {fdate(pv0[-2])}": [int((a0.brand == b).sum()) for b in ["ALP", "FRE"]], f"Reviews {fdate(pv0[-1])}": [int((a1.brand == b).sum()) for b in ["ALP", "FRE"]]})
        s2.r += 1; s2.num_table("Per-variant reviews: previous vs latest file", "Reviews per brand in each file", t, formulas=[("Change", "={" + t.columns[2] + "}{r}-{" + t.columns[1] + "}{r}")], fmts={t.columns[1]: "#,##0", t.columns[2]: "#,##0", "Change": "+#,##0;-#,##0;0"})
    # What changed
    jun = M["alp_hist"][M["alp_hist"].month == "2026-06"].listings.iloc[0]
    wc = [
        ("ALP Circle K / Northeast 'adds' reclassified as re-listings", "Reversal", f"Interim scrape read +{M['ALP_new_keys']:,.0f} ALP IDs (+5%), Circle K +498", f"{M['ALP_relistings (within 100 m of a Nov 6 store)']:,.0f} are re-listings; real net {M['ALP_net_new_locations']:+,.0f} (+{M['ALP_net_new_locations_%']:.1f}%)", "Store Locators"),
        ("ALP Jun -> Nov growth confirmed", "Confirmation", f"Nov 6: 'ALP doors growing faster than modelled' (Nielsen exit Q2 11,165)", f"Locator {jun:,.0f} -> {M['ALP_nov_listings']:,.0f}; confirmed on the Q3 IR call", "Store Locators"),
        ("Walgreens FRE in-stock collapse", "New", f"Nov 6 in-stock {B['walgreens_rate']:.1%}", f"Today {M['walgreens_now_rate']:.1%}", "Store Locators"),
        ("Q3 reported vs nowcast", "Confirmation", f"Nov 6 nowcast ${B['q3_nowcast_import']}M (import), ${B['q3_nowcast_avg']}M (average); model ${B['model_3q26e']}M", "Reported $74.4M: nowcast within 4%, model 19% high", "Census"),
        ("Q4 nowcast logged", "New", "None (Q3 not reported at Nov 6)", f"${M['nowcast']['nowcast_a_q3_ratio_musd']:.1f}-{M['nowcast']['nowcast_b_avg_q2q3_ratio_musd']:.1f}M vs model ${model_values()['mo_4q26']:.1f}M", "Census"),
        ("FY30 store path vs ceiling", "Update", "Nov 6: model FY30 implies FRE in 57% of core outlets", "Outlet-level ceiling: FY30E is 1.5x (FRE) / 2.2x (ALP) the ceiling at ratio 1.2", "Saturation Model"),
        ("FRE strength skew", "Update (method)", "Nov 6: 66% of FRE Nicokick reviews 12-15mg", f"De-duplicated: {M['fre_nk_12plus']:.1%}; brand-site 12mg+ share fell from ~65% (2025) to ~55% (2026)", "Per-Variant Reviews / Haypp"),
        ("ALP strength mix measured", "New", "Not measured", f"ALP 12mg+ {M['alp_12plus_since_q2']:.0%} since 12mg launch; Drifters 36-43%", "Per-Variant Reviews"),
        ("Sentiment scorecard", "New", "Keyword theme tags only", "FRE/ALP mid-pack on Haypp v2; on! laggard; 'moister' claim unsupported", "Sentiment"),
        ("Locator vs shelf", "New", "Locator listings treated as distribution", f"Boston walk: FRE {USER_INPUTS['boston_fre_carrying']}/~{USER_INPUTS['boston_stores_low']}-{USER_INPUTS['boston_stores_high']}, ALP {USER_INPUTS['boston_alp_carrying']}", "Manual Checks"),
        ("ALP whitespace gated by head offices", "Update", "Nov 6: ALP missing from QuikTrip, Sheetz, Casey's, Wawa, Maverik, Walgreens", "Quantified: ~8,100 FRE stores in gated chains with ~no ALP", "Chain Whitespace"),
        ("Review flow", "Update", "Nov 6: ALP online momentum slowing", f"Slowed further: ALP {B['ALP_flow_per_day']:.0f} -> {M['ALP_flow_per_day']:.0f}/day", "Brand-Site Review Counts"),
    ]
    if P:
        for k, v in cur.items():
            pvv = P.get(k)
            if isinstance(v, (int, float)) and isinstance(pvv, (int, float)) and pvv and abs(v / pvv - 1) > 0.05:
                wc.append((f"{k} moved {v / pvv - 1:+.0%} since {pdate}", "Change vs prior package", f"{pvv:,.3g}", f"{v:,.3g}", "Summary"))
    s3 = Sheet(wb, "What Changed", widths=(5, 46, 20, 44, 52, 24)); s3.title("What changed since the prior synthesis", f"Prior synthesis: Nov 6, 2026{f'; prior package {pdate}' if pdate else ''}")
    s3.text_table(["Finding", "Type", "Prior synthesis said", "Now", "Source tab"], wc)
    for w in wb.worksheets: w.sheet_view.showGridLines = False
    p = out / f"TPB_Alt_Data_Comparison_{date}.xlsx"; wb.save(p); return p, cur, wc

# ----------------------------------------------------------------------------------------------- recalc / checks
def recalc(path):
    r = subprocess.run([sys.executable, str(ROOT / "tools/xlsx_recalc/recalc.py"), str(path), "180"], capture_output=True, text=True, cwd=ROOT / "tools/xlsx_recalc")
    try: return json.loads(r.stdout[r.stdout.find("{"):])
    except Exception: return {"error": (r.stdout + r.stderr)[-500:]}

def chart_count(path):
    with zipfile.ZipFile(path) as z: return sum(1 for n in z.namelist() if n.startswith("xl/charts/chart"))

def render_check(path, outdir):
    r = subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(outdir), str(path)], capture_output=True, text=True, timeout=300)
    pdf = Path(outdir) / (Path(path).stem + ".pdf"); return pdf if pdf.exists() else None

def main():
    ap = argparse.ArgumentParser(); ap.add_argument("--no-recalc", action="store_true"); a = ap.parse_args()
    if not PRIOR_SYNTH:
        raise SystemExit("Prior synthesis not found in reference/alt_data/ (TPB_Alt_Data_Synthesis*.xlsx). Add it and rerun.")
    date = TODAY; out = OUTROOT / date; out.mkdir(parents=True, exist_ok=True)
    M = current_metrics(); B = nov6_baseline(); MV = model_values(); P, pdate = prior_package(date)
    zp, nfiles = build_zip(out, date); print(f"zip: {zp.name} ({nfiles} files, {zp.stat().st_size/1e6:.1f} MB)")
    sp = build_synthesis(M, B, MV, out, date); print(f"synthesis: {sp.name}")
    cp, cur, wc = build_comparison(M, B, P, pdate, out, date); print(f"comparison: {cp.name} (prior package: {pdate or 'none'})")
    (out / "metrics.json").write_text(json.dumps({k: (v if not isinstance(v, (np.generic,)) else v.item()) for k, v in cur.items()}, indent=1, default=float))
    if not a.no_recalc:
        for p in (sp, cp):
            res = recalc(p); print(f"recalc {p.name}: " + json.dumps({k: res.get(k) for k in ("status", "total_formulas", "total_errors", "error_summary", "not_computed", "error") if k in res})[:800])
            print(f"  charts: {chart_count(p)}")
    print("\nWhat changed:"); [print(f" - [{t}] {f}: {n}") for f, t, _, n, _ in wc]

if __name__ == "__main__":
    main()
