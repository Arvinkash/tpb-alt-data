"""
Deck-ready charts (PNG 1600x900, white background) from data/ and reference/model (read-only).

  python -m scrapers.charts      # writes charts/*.png and charts/sources.md

Every chart reads the latest dated file for its source, so rerunning after a new scrape
(Census month, locator rerun, review counts) refreshes the charts. Titles are generated
from the numbers, so check that each title's takeaway still holds after a rerun.

Colour scheme: FRE blue, ALP orange, competitors gray, model / Street / management dashed black.
"""
import glob, re
from pathlib import Path
import numpy as np, pandas as pd, openpyxl
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Patch
from .common import DATA, ROOT

OUT = ROOT / "charts"; REF = ROOT / "reference"
FRE, ALP, GRAY, MODEL, INK, INK2 = "#257de0", "#f47230", "#9e9e9e", "#191919", "#191919", "#666666"
GRID = "#e6e6e6"
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 13, "axes.edgecolor": "#bdbdbd", "axes.labelcolor": INK,
                     "xtick.color": INK2, "ytick.color": INK2, "axes.spines.top": False, "axes.spines.right": False,
                     "axes.grid": True, "grid.color": GRID, "grid.linewidth": 0.8, "axes.axisbelow": True,
                     "figure.facecolor": "white", "axes.facecolor": "white", "legend.frameon": False})
SOURCES = []

def latest(pat):
    f = sorted(glob.glob(str(DATA / pat))); return Path(f[-1]) if f else None

def fdate(p): m = re.search(r"20\d\d-\d\d-\d\d", str(p)); return m.group(0) if m else ""

def fig(n=1, m=1, **kw):
    f, ax = plt.subplots(n, m, figsize=(16, 9), dpi=100, **kw); return f, ax

def finish(f, name, title, foot, source_line, sub=None, left=0.07, wspace=None, right=0.97):
    f.suptitle(title, x=0.04, y=0.975, ha="left", fontsize=22 if len(title) <= 80 else 19, fontweight="bold", color=INK, parse_math=False)
    if sub: f.text(0.04, 0.915, sub, ha="left", fontsize=14, color=INK2, parse_math=False)
    f.text(0.04, 0.02, foot, ha="left", va="bottom", fontsize=10.5, color=INK2, wrap=True, parse_math=False)
    f.subplots_adjust(left=left, wspace=wspace, right=right, top=0.84 if sub else 0.87, bottom=0.17)
    f.savefig(OUT / f"{name}.png", dpi=100, facecolor="white"); plt.close(f)
    SOURCES.append((name, source_line))

def bar_labels(ax, bars, fmt, inside=False, color=INK, size=12):
    for b in bars:
        h = b.get_height()
        if np.isnan(h): continue
        ax.annotate(fmt(h), (b.get_x() + b.get_width() / 2, h), xytext=(0, 4), textcoords="offset points",
                    ha="center", va="bottom", fontsize=size, color=color)

# ---------------------------------------------------------------- model (read-only)
def model():
    wb = openpyxl.load_workbook(REF / "model/TPB_Final_Pitch_MODL_V2.xlsx", read_only=True, data_only=True)
    def sheet(name):
        rows = list(wb[name].iter_rows(min_row=1, max_row=120, values_only=True))
        cols = {str(h): j for j, h in enumerate(rows[2]) if h}
        return rows, cols
    rb, c = sheet("Revenue Build"); mb, cm = sheet("Margin Build")
    qs = ["4Q24A", "1Q25A", "2Q25A", "3Q25A", "4Q25A", "1Q26A", "2Q26A", "3Q26A"]
    g = lambda rows, cols, r, q: rows[r - 1][cols[q]]
    return {"q": qs,
            "mo": [g(rb, c, 98, q) / 1000 for q in qs], "fre_st": [g(rb, c, 81, q) for q in qs], "alp_st": [g(rb, c, 48, q) for q in qs],
            "alp_ns": [g(rb, c, 60, q) / 1000 for q in qs],
            "mo_4q26": g(rb, c, 98, "4Q26E") / 1000, "fre_fy30": g(rb, c, 81, "FY30E"), "alp_fy30": g(rb, c, 48, "FY30E"),
            "cost_fy27": g(mb, cm, 39, "FY27E"), "cost_fy29": g(mb, cm, 39, "FY29E"), "ir_cost": g(mb, cm, 37, "3Q26A")}

# Management / Street figures (user-provided or from the Nov 6 synthesis); edit here when they change
MGMT = {"q3_nowcast": 77.6, "q3_actual": 74.4, "q3_model": 88.8, "guide_lo": 65.0, "guide_hi": 75.0,
        "ir_alp_stores": 30000, "ir_cost": 1.40, "model_cost": 1.30, "lou_lo": 0.70, "lou_hi": 0.80}

def qlabel(q):  # 2026Q3 -> 3Q26
    return f"{q[-1]}Q{q[2:4]}"

# ---------------------------------------------------------------- 1
def c01(MV):
    q = pd.read_csv(latest("census/quarterly_*.csv")); q = q[(q.quarter >= "2025Q1")].copy()
    q["tpb_cans"] = q.modern_oral_net_sales_musd / 3.0
    log = pd.read_csv(DATA / "census/nowcast_log.csv").iloc[-1]
    f, (a, b) = fig(1, 2, gridspec_kw={"width_ratios": [1.7, 1]})
    x = np.arange(len(q)); w = 0.38
    b1 = a.bar(x - w / 2, q.cans_m, w - 0.02, color=GRAY, label="India 2404.91 imports (M cans, 12.5 g/can)")
    b2 = a.bar(x + w / 2, q.tpb_cans, w - 0.02, color=FRE, label="TPB Modern Oral cans sold (net sales / $3.00)")
    bar_labels(a, b1, lambda v: f"{v:.1f}", size=11); bar_labels(a, b2, lambda v: f"{v:.1f}", size=11)
    for i, (qq, r) in enumerate(zip(q.quarter, q.sales_to_import_ratio)):
        if qq in ("2026Q2", "2026Q3"):
            a.annotate(f"sales / imports\n{r:.2f}x", (i, max(q.cans_m.iloc[i], q.tpb_cans.iloc[i]) + 3.2), ha="center", fontsize=12, fontweight="bold", color=INK)
    a.set_xticks(x, [qlabel(v) for v in q.quarter]); a.set_ylabel("Million cans"); a.set_ylim(0, max(q.cans_m.max(), q.tpb_cans.max()) * 1.32)
    a.legend(loc="upper left", fontsize=11.5); a.set_title("Import volume caught up with sales from 2Q26", loc="left", fontsize=14, color=INK)
    labels = ["3Q26\nnowcast", "3Q26\nactual", "3Q26\nmodel", "4Q26\nnow (a)", "4Q26\nnow (b)", "4Q26\nmodel"]
    vals = [MGMT["q3_nowcast"], MGMT["q3_actual"], MGMT["q3_model"], log.nowcast_a_q3_ratio_musd, log.nowcast_b_avg_q2q3_ratio_musd, MV["mo_4q26"]]
    cols = [GRAY, FRE, "white", GRAY, GRAY, "white"]
    xs = np.array([0, 1, 2, 3.6, 4.6, 5.6])
    bars = b.bar(xs, vals, 0.8, color=cols, edgecolor=[GRAY, FRE, MODEL, GRAY, GRAY, MODEL], linewidth=[0, 0, 2, 0, 0, 2], linestyle="-")
    for bb, s in zip(bars, ["-", "-", "--", "-", "-", "--"]): bb.set_linestyle(s)
    bar_labels(b, bars, lambda v: f"${v:.1f}M")
    b.axhspan(MGMT["guide_lo"], MGMT["guide_hi"], xmin=0.52, xmax=1, color=FRE, alpha=0.10)
    b.set_xticks(xs, labels, fontsize=11); b.set_ylabel("Modern Oral net sales ($M)"); b.set_ylim(0, 125)
    b.set_title(f"4Q26: model {MV['mo_4q26'] / log.nowcast_b_avg_q2q3_ratio_musd - 1:.0%} above nowcast (b)", loc="left", fontsize=14, color=INK)
    b.legend(handles=[Patch(color=GRAY, label="Census nowcast"), Patch(color=FRE, label="Reported"), Patch(facecolor="white", edgecolor=MODEL, linestyle="--", label="Model"), Patch(color=FRE, alpha=0.10, label=f"Guidance-implied 4Q26 ${MGMT['guide_lo']:.0f}-{MGMT['guide_hi']:.0f}M")], loc="upper left", fontsize=11)
    finish(f, "01_census_nowcast_vs_reported",
           f"Census imports called 3Q26 within 4% (${MGMT['q3_nowcast']}M vs ${MGMT['q3_actual']}M); the model was ${MGMT['q3_model']}M",
           f"Source: US Census International Trade API, HTS 2404.91.0000, India (CTY 5330), monthly to {pd.read_csv(latest('census/monthly_*.csv')).dropna(subset=['GEN_VAL_MO']).time.max()} (pulled {fdate(latest('census/quarterly_*.csv'))}); TPB reported Modern Oral net sales; model = reference/model Revenue Build row 98.\n"
           f"Cans = kg x 1000 / 12.5 g. TPB cans = net sales / $3.00 per can. 4Q26 nowcast (logged {log.log_date}, 0 months of Q4 data): Q3 import cans x (a) Q3 ratio or (b) avg Q2-Q3 ratio x $3.00. Guidance-implied range user-provided.",
           f"Census HTS 2404.91 India imports 1Q25-3Q26 (census_imports.py) + reported Modern Oral net sales + data/census/nowcast_log.csv + model Revenue Build row 98; cans at 12.5 g, $3.00/can")

# ---------------------------------------------------------------- 2
def fitline(x, y):
    k, c0 = np.polyfit(x, y, 1); yh = k * x + c0; r2 = 1 - ((y - yh) ** 2).sum() / ((y - y.mean()) ** 2).sum(); return k, c0, r2

def c02(MV):
    st = np.array(MV["fre_st"]) + np.array(MV["alp_st"]); mo = np.array(MV["mo"])
    k, c0, r2 = fitline(st, mo); _, _, r2d = fitline(np.diff(st), np.diff(mo))
    f, a = fig()
    a.scatter(st[:-1] / 1000, mo[:-1], s=140, color=FRE, zorder=3, edgecolor="white", linewidth=2, label="Reported quarter (Nielsen stores)")
    a.scatter(st[-1:] / 1000, mo[-1:], s=140, facecolor="white", edgecolor=FRE, linewidth=2.5, zorder=3, label="3Q26 (stores = model estimate)")
    xx = np.linspace(st.min(), st.max(), 50); a.plot(xx / 1000, k * xx + c0, "--", color=MODEL, lw=2, label=f"Fitted line, R² = {r2:.2f}")
    for s, m, q in zip(st, mo, MV["q"]): a.annotate(q[:4], (s / 1000, m), xytext=(10, -4), textcoords="offset points", fontsize=12, color=INK)
    a.set_xlabel("FRE + ALP Nielsen store count (thousands)"); a.set_ylabel("Modern Oral net sales ($M)")
    a.legend(loc="upper left")
    a.text(0.98, 0.06, f"Levels R² = {r2:.2f}\nQoQ changes R² = {r2d:.2f}\nSlope ≈ ${k * 1000:.1f}M quarterly sales per 1,000 stores", transform=a.transAxes, ha="right", fontsize=13, color=INK)
    finish(f, "02_stores_vs_net_sales", f"Stores track Modern Oral sales in levels (R² {r2:.2f}), not in quarterly changes ({r2d:.2f})",
           f"Source: reference/model Revenue Build rows 48 (ALP store count) and 81 (FRE store count), Nielsen basis via Needham, and row 98 (Modern Oral net sales, reported), 4Q24-3Q26.\n"
           f"3Q26 store counts are model estimates, not Nielsen data. Levels fit is driven by the common upward trend; on quarter-on-quarter changes R² is {r2d:.2f}. n = {len(st)} quarters.",
           "Model Revenue Build rows 48+81 (Nielsen stores) vs row 98 (Modern Oral net sales), 4Q24-3Q26; OLS on levels and on QoQ differences; 3Q26 stores model-estimated")
    return r2, r2d

# ---------------------------------------------------------------- 3
def c03(MV):
    pvf = latest("per_variant/reviews_*.csv"); pv = pd.read_csv(pvf, low_memory=False); a_ = pv[pv.brand == "ALP"]
    d = pd.to_datetime(a_.date, format="ISO8601", utc=True, errors="coerce")
    ends = pd.PeriodIndex([q[2:4] and f"20{q[2:4]}Q{q[0]}" for q in MV["q"]], freq="Q").end_time
    cum = np.array([(d <= pd.Timestamp(e).tz_localize("UTC")).sum() for e in ends]); ns = np.array(MV["alp_ns"])
    k, c0, r2 = fitline(cum, ns)
    f, a = fig()
    a.scatter(cum / 1000, ns, s=140, color=ALP, edgecolor="white", linewidth=2, zorder=3, label="Quarter")
    xx = np.linspace(cum.min(), cum.max(), 50); a.plot(xx / 1000, k * xx + c0, "--", color=MODEL, lw=2, label=f"Fitted line, R² = {r2:.2f}")
    for x_, y_, q in zip(cum, ns, MV["q"]): a.annotate(q[:4], (x_ / 1000, y_), xytext=(10, -4), textcoords="offset points", fontsize=12)
    a.set_xlabel("ALP cumulative brand-site reviews at quarter end (thousands)"); a.set_ylabel("ALP net sales, unrestricted subsidiaries ($M)"); a.legend(loc="upper left")
    finish(f, "03_alp_reviews_vs_net_sales", f"ALP review count tracks ALP net sales (R² {r2:.2f} in levels)",
           f"Source: alppouch.com reviews via Loox widget (per_variant_reviews.py, {fdate(pvf)}), counted by review date up to each quarter end; ALP net sales from reference/model Revenue Build row 60 (unrestricted subsidiaries, reported), 4Q24-3Q26.\n"
           "Counts include only reviews still shown today (deleted reviews missing), within ~3-8% of the model's earlier scraped counts. Levels R² reflects a shared trend; sales accelerated in 2026 as store sales began while review growth slowed.",
           f"Loox ALP reviews (per_variant {fdate(pvf)}) cumulative by quarter end vs model Revenue Build row 60 ALP net sales, 4Q24-3Q26; OLS on levels")
    return r2

# ---------------------------------------------------------------- 4
def c04(MV):
    loc = pd.read_excel(latest("locator/changes_vs_nov6_*.xlsx"), sheet_name="summary").set_index("brand")
    alp_nov = float(loc.loc["ALP", "nov_listings"])
    q = pd.read_csv(latest("census/quarterly_*.csv")).set_index("quarter").loc["2026Q3"]
    landed = (q.cif + q.duty) / (q.cans_m * 1e6)
    f, (a, b) = fig(1, 2)
    v1 = [alp_nov, MGMT["ir_alp_stores"]]
    bars = a.barh([1, 0], v1, 0.55, color=[ALP, "white"], edgecolor=[ALP, MODEL], linewidth=[0, 2])
    bars[1].set_linestyle("--")
    for bb, v, t in zip(bars, v1, [f"{alp_nov:,.0f}", "~30,000"]): a.text(v + 400, bb.get_y() + bb.get_height() / 2, t, va="center", fontsize=16, fontweight="bold")
    a.set_yticks([1, 0], ["Our locator scrape\n(Nov 6, 2026)", "Management\n(Q3 IR call)"], fontsize=13); a.set_xlim(0, 36000)
    a.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v:,.0f}")); a.set_xlabel("ALP stores"); a.set_title(f"ALP stores: within {abs(alp_nov / MGMT['ir_alp_stores'] - 1):.0%} of management", loc="left", fontsize=15)
    v2 = [landed, MGMT["ir_cost"], MGMT["model_cost"]]
    bars = b.barh([2, 1, 0], v2, 0.55, color=[FRE, "white", "white"], edgecolor=[FRE, MODEL, MODEL], linewidth=[0, 2, 2])
    for bb in bars[1:]: bb.set_linestyle("--")
    for bb, v, t in zip(bars, v2, [f"${landed:.2f}", "~$1.40", "$1.30"]): b.text(v + 0.02, bb.get_y() + bb.get_height() / 2, t, va="center", fontsize=16, fontweight="bold")
    b.set_yticks([2, 1, 0], ["Census landed cost\n(3Q26, CIF + duty)", "Management\n(IR, cost per can)", "Our model\n(cost per can)"], fontsize=13)
    b.set_xlim(0, 1.75); b.set_xlabel("$ per can"); b.set_title("Cost per can: between management and the model", loc="left", fontsize=15)
    for ax in (a, b): ax.grid(axis="y", visible=False)
    finish(f, "04_validation_vs_management", "Alt data matches what management says: ~30k ALP stores, ~$1.30-1.40 per can",
           f"Source: ALP Stockist locator scrape, Nov 6, 2026 (reference baseline; today {alp_nov + float(loc.loc['ALP','net_new_locations']):,.0f} after removing re-listings); management figures from the Q3 2026 IR call (user-provided); "
           f"Census HTS 2404.91 India imports 3Q26, landed = (CIF + duty) / cans at 12.5 g/can;\nmodel cost per can ~$1.30 (Margin Build rows 27/39: $1.40 4Q26E, ${MV['cost_fy27']:.2f} FY27E). Landed cost excludes US inland freight, packaging and labor, so it should sit below a full cost per can.",
           "Locator Nov 6 ALP count vs IR ~30,000; Census 3Q26 (CIF+duty)/cans vs IR ~$1.40 and model ~$1.30 (Margin Build rows 27/39)", left=0.15, wspace=0.55)
    return landed

# ---------------------------------------------------------------- 5
def c05(MV):
    q = pd.read_csv(latest("census/quarterly_*.csv")); q = q[q.quarter >= "2025Q1"].copy()
    q["landed"] = (q.cif + q.duty) / (q.cans_m * 1e6)
    f, a = fig(); x = np.arange(len(q))
    regime = q.quarter >= "2026Q2"
    bars = a.bar(x, q.landed, 0.6, color=[FRE if r else "#bcd6f5" for r in regime])
    bar_labels(a, bars, lambda v: f"${v:.2f}")
    a.axhline(MGMT["model_cost"], ls="--", color=MODEL, lw=2); a.text(-0.45, MGMT["model_cost"] - 0.06, "Model $1.30", ha="left", fontsize=12)
    a.axhline(MGMT["ir_cost"], ls=":", color=MODEL, lw=2); a.text(-0.45, MGMT["ir_cost"] + 0.025, "Management ~$1.40", ha="left", fontsize=12)
    a.axhspan(MGMT["lou_lo"], MGMT["lou_hi"], color="#00b894", alpha=0.15)
    a.text(-0.45, MGMT["lou_hi"] + 0.02, f"Louisville target ${MGMT['lou_lo']:.2f}-{MGMT['lou_hi']:.2f}", fontsize=12, color="#00785f")
    for i, (qq, cm) in enumerate(zip(q.quarter, q.cans_m)): a.text(i, 0.04, f"{cm:.1f}M cans", ha="center", fontsize=10.5, color="white" if regime.iloc[i] else INK2)
    a.set_xticks(x, [qlabel(v) for v in q.quarter]); a.set_ylabel("Landed cost, $ per can (CIF + duty)"); a.set_ylim(0, 1.7)
    a.legend(handles=[Patch(color=FRE, label="2Q26+: imports match TPB sales (sales/import ratio 1.2x)"), Patch(color="#bcd6f5", label="Before 2Q26: imports far below sales (ratio 1-10x); mix not comparable")], loc="upper center", fontsize=11.5)
    finish(f, "05_landed_cost_per_can", f"Imported cost is ${q.landed.iloc[-1]:.2f}/can and rising; Louisville must nearly halve it to hit $0.70-0.80",
           f"Source: US Census International Trade API, HTS 2404.91.0000, India, quarterly sums of monthly CIF value and calculated duty, {qlabel(q.quarter.iloc[0])}-{qlabel(q.quarter.iloc[-1])}; cans = kg x 1000 / 12.5 g.\n"
           f"Model: reference/model Margin Build cost per can (~$1.30; FY27E ${MV['cost_fy27']:.2f}); management ~$1.40 and Louisville target $0.70-0.80 (model FY29E+ ${MV['cost_fy29']:.2f}). Pre-2Q26 volumes are small and were not TPB's main supply.",
           "Census HTS 2404.91 India (CIF+duty)/cans by quarter 1Q25-3Q26 vs model ~$1.30, IR ~$1.40, Louisville $0.70-0.80 (Margin Build rows 27/39)")

# ---------------------------------------------------------------- 6
def c06(MV):
    n = pd.read_csv(DATA / "saturation/national_ceiling.csv").set_index("brand")
    f, a = fig(); x = np.arange(2); w = 0.26
    today = [n.loc[b, "stores_today (outlets carrying)"] / 1.2 for b in ["FRE", "ALP"]]
    ceil = [n.loc[b, "ceiling / 1.2 (Nielsen basis)"] for b in ["FRE", "ALP"]]
    fy30 = [MV["fre_fy30"], MV["alp_fy30"]]
    b1 = a.bar(x - w, today, w - 0.02, color=[FRE, ALP]); b2 = a.bar(x, ceil, w - 0.02, color=[FRE, ALP], alpha=0.45)
    b3 = a.bar(x + w, fy30, w - 0.02, color="white", edgecolor=MODEL, linewidth=2, linestyle="--")
    for bars in (b1, b2, b3): bar_labels(a, bars, lambda v: f"{v / 1000:,.0f}k", size=13)
    for i in range(2):
        a.text(x[i] - w, 3000, "Today", ha="center", color="white", fontsize=12, fontweight="bold")
        a.text(x[i], 3000, "Ceiling", ha="center", color=INK, fontsize=12, fontweight="bold")
        a.text(x[i] + w, 3000, "Model FY30E", ha="center", color=INK, fontsize=12, fontweight="bold")
        a.annotate(f"{fy30[i] / ceil[i]:.1f}x ceiling", (x[i] + w, fy30[i]), xytext=(0, 26), textcoords="offset points", ha="center", fontsize=13, fontweight="bold")
    a.set_xticks(x, ["FRE", "ALP"], fontsize=15); a.set_ylabel("Stores (Nielsen basis)"); a.set_ylim(0, max(fy30) * 1.22)
    a.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v / 1000:,.0f}k"))
    finish(f, "06_store_path_vs_ceiling", f"Model FY30 store counts are {fy30[0] / ceil[0]:.1f}x (FRE) and {fy30[1] / ceil[1]:.1f}x (ALP) the saturation ceiling",
           f"Source: saturation_model.py on the Nov 6, 2026 outlet universe (447k US outlets) with FRE/ALP locator flags ({fdate(latest('locator/changes_vs_nov6_*.xlsx'))}); ceiling = penetration of mature states (TN, KY, AR, MT, NE) applied to every county's core outlets.\n"
           f"Today and ceiling converted from locator to Nielsen basis by dividing by 1.2 (ALP Q2'26 locator/Nielsen 1.19); at 2.0 the gap is {fy30[0] / (ceil[0] * 1.2 / 2):.1f}x / {fy30[1] / (ceil[1] * 1.2 / 2):.1f}x. Model FY30E: reference/model Revenue Build rows 81 and 48.",
           "Saturation model national ceiling and today's outlets carrying (÷1.2 to Nielsen basis) vs model Revenue Build rows 81/48 FY30E")

# ---------------------------------------------------------------- 7
def c07():
    cw = pd.read_csv(DATA / "whitespace/chain_whitespace.csv").sort_values("alp_ws_in_fre_stores", ascending=False).head(10)[::-1]
    cw["chain"] = cw.chain.replace({"CASEY'S": "Casey's"})
    f, a = fig(); y = np.arange(len(cw))
    a.barh(y, cw.fre, 0.7, color=FRE, alpha=0.25, label="FRE stores in chain")
    a.barh(y, cw.alp, 0.7, color=ALP, label="ALP stores in chain")
    for i, r in enumerate(cw.itertuples()):
        a.text(r.fre + 80, i, f"{r.alp_ws_in_fre_stores:,.0f} whitespace  (ALP in {r.alp_share_of_fre_stores:.0%} of FRE stores)", va="center", fontsize=12)
    a.set_yticks(y, cw.chain, fontsize=13); a.set_xlabel("Stores"); a.set_xlim(0, cw.fre.max() * 1.6); a.grid(axis="y", visible=False)
    a.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v:,.0f}"))
    a.legend(loc="lower right", fontsize=12)
    top3 = cw[::-1].head(3)
    finish(f, "07_chain_whitespace", f"{', '.join(top3.chain[:2])} and {top3.chain.iloc[2]} hold the most ALP whitespace inside FRE stores",
           f"Source: Overture Maps outlet universe (Nov 6, 2026, reference) joined to FRE and ALP locator flags ({fdate(latest('locator/changes_vs_nov6_*.xlsx'))}); whitespace = outlets in the chain that list FRE but not ALP. Top 10 chains by whitespace.\n"
           "Locator listings, not shelf checks; chain names as in Overture (not merged across banners).",
           "Outlet universe chain field + locator flags (whitespace/chain_whitespace.csv); whitespace = FRE-listed outlets without ALP; top 10")

# ---------------------------------------------------------------- 8
def c08():
    h = pd.read_csv(DATA / "wayback/locator_history.csv"); ah = h[h.brand == "ALP"].copy()
    loc = pd.read_excel(latest("locator/changes_vs_nov6_*.xlsx"), sheet_name="summary").set_index("brand")
    ld = fdate(latest("locator/changes_vs_nov6_*.xlsx"))
    pts = [(pd.Timestamp(r.date), r.listings) for r in ah.itertuples() if r.month < "2026-11"]
    pts += [(pd.Timestamp("2026-11-06"), float(loc.loc["ALP", "nov_listings"])), (pd.Timestamp(ld), float(loc.loc["ALP", "nov_listings"] + loc.loc["ALP", "net_new_locations"]))]
    f, (a, b) = fig(1, 2, gridspec_kw={"width_ratios": [1.6, 1]})
    xs, ys = zip(*pts)
    a.plot(xs, ys, color=ALP, lw=2.5, marker="o", ms=9, markeredgecolor="white", markeredgewidth=2)
    for i, (x_, y_) in enumerate(pts):
        last = i == len(pts) - 1
        a.annotate(f"{y_:,.0f}" + (f"\n({x_:%b %-d}, re-listings removed)" if last else f"\n({x_:%b %-d})"), (x_, y_),
                   xytext=(0, -38) if last else (-8, 10), textcoords="offset points", ha="right" if not last else "center", fontsize=11.5)
    a.set_xlim(pd.Timestamp("2026-03-10"), pd.Timestamp("2026-12-15"))
    a.axvspan(pd.Timestamp("2026-06-28"), pd.Timestamp("2026-11-06"), color=ALP, alpha=0.07)
    a.text(pd.Timestamp("2026-08-30"), max(ys) * 0.35, "Jun -> Nov growth\nconfirmed on the\nQ3 IR call", ha="center", fontsize=13, color=INK)
    a.set_ylabel("ALP stores listed on locator"); a.set_ylim(0, max(ys) * 1.15)
    a.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v:,.0f}"))
    a.xaxis.set_major_formatter(matplotlib.dates.DateFormatter("%b")); a.set_title("ALP locator stores, Mar-Nov 2026", loc="left", fontsize=14)
    nets = [float(loc.loc["FRE", "net_new_locations"]), float(loc.loc["ALP", "net_new_locations"])]
    churn = [float(loc.loc["FRE", "churn_% (drops/nov)"]), float(loc.loc["ALP", "churn_% (drops/nov)"])]
    pct = [float(loc.loc["FRE", "net_new_locations_%"]), float(loc.loc["ALP", "net_new_locations_%"])]
    bars = b.bar([0, 1], nets, 0.55, color=[FRE, ALP])
    for i, bb in enumerate(bars): b.annotate(f"{nets[i]:+,.0f}  ({pct[i]:+.1f}%)\nchurn {churn[i]:.2f}%", (i, nets[i]), xytext=(0, 6), textcoords="offset points", ha="center", fontsize=13)
    b.set_xticks([0, 1], ["FRE", "ALP"], fontsize=14); b.set_ylabel("Real net new locations"); b.set_ylim(0, max(nets) * 1.3)
    b.set_title(f"Real net new stores, Nov 6 -> {pd.Timestamp(ld):%b %-d}", loc="left", fontsize=14)
    finish(f, "08_alp_store_growth_and_net_new", f"ALP stores grew {pts[-2][1] / pts[0][1]:.1f}x from March to November, then flattened; FRE still adding",
           f"Source: ALP locator Mar-Jun 2026 via Needham (model Store Data Raw); Nov 6 store file (reference); Stockist and FRE locator scrapes {ld}. Real net new = new store keys more than 100 m from any Nov 6 store, minus drops;\n"
           f"re-listings of existing stores under new IDs ({loc.loc['ALP','relistings (within 100 m of a Nov 6 store)']:,.0f} for ALP) are excluded. Churn = dropped stores / Nov 6 stores. Rite Aid excluded (chain closed).",
           f"ALP locator readings Mar-Jun 2026 (model), Nov 6 file, {ld} scrape; net new = new keys >100 m from Nov 6 stores minus drops (changes_vs_baseline.py)")

# ---------------------------------------------------------------- 9
def c09():
    pvf = latest("per_variant/reviews_*.csv"); pv = pd.read_csv(pvf, low_memory=False); k = pv[pv.mg.notna()].copy()
    k["q"] = pd.to_datetime(k.date, format="ISO8601", utc=True, errors="coerce").dt.tz_localize(None).dt.to_period("Q")
    h = pd.read_csv(latest("haypp/20*.csv")); fn = h[(h.brand == "FRE") & (h.site == "nicokick") & h.mg.notna()]
    fre_site = (k[k.brand == "FRE"].mg >= 12).mean(); fre_nk = (fn.mg >= 12).mean()
    alp_all = (k[k.brand == "ALP"].mg >= 12).mean(); since = k[(k.brand == "ALP") & (k.q >= pd.Period("2026Q2"))]; alp_since = (since.mg >= 12).mean()
    f, (a, b) = fig(1, 2, gridspec_kw={"width_ratios": [1.2, 1]})
    labels = ["FRE\nbrand site", "FRE\nNicokick", "ALP\nall reviews", "ALP since\n12mg launch"]
    vals = [fre_site, fre_nk, alp_all, alp_since]
    bars = a.bar(range(4), vals, 0.6, color=[FRE, FRE, ALP, ALP]); bars[1].set_alpha(0.6); bars[3].set_alpha(0.6)
    bar_labels(a, bars, lambda v: f"{v:.0%}", size=14)
    a.set_xticks(range(4), labels); a.set_ylabel("Share of reviews at 12mg or higher"); a.set_ylim(0, 0.8)
    a.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0)); a.set_title("12mg+ share of reviews", loc="left", fontsize=14)
    qq = k[k.q >= pd.Period("2026Q2")].groupby(["q", "brand"]).mg.apply(lambda s: (s >= 12).mean()).unstack()
    xs = [str(p) for p in qq.index]
    for br, col in [("FRE", FRE), ("ALP", ALP)]:
        b.plot(xs, qq[br], color=col, lw=2.5, marker="o", ms=9, markeredgecolor="white", markeredgewidth=2, label=br)
        for x_, v in zip(xs, qq[br]): b.annotate(f"{v:.0%}", (x_, v), xytext=(0, 10), textcoords="offset points", ha="center", fontsize=12)
    b.set_xticks(range(len(xs)), [qlabel(s) for s in xs]); b.set_ylim(0, 0.8); b.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0))
    b.set_ylabel("12mg+ share of reviews"); b.legend(loc="center right"); b.set_title("By quarter since ALP 12mg launched (2Q26)", loc="left", fontsize=14)
    finish(f, "09_strength_mix", f"FRE buyers skew high-strength ({fre_site:.0%} at 12mg+); ALP holds at ~{alp_since:.0%} since launching 12mg",
           f"Source: brand-site reviews with the variant purchased: FRE via Yotpo (frepouch.com, ~29% of reviews tag strength, n = {int((k.brand=='FRE').sum()):,}), ALP via Loox (alppouch.com, n = {int((k.brand=='ALP').sum()):,}), {fdate(pvf)};\n"
           f"Nicokick (Haypp) FRE reviews by the product reviewed (n = {len(fn):,}, {fdate(latest('haypp/20*.csv'))}). Reviewers are not a random sample of buyers. Quarter 4Q26 is partial (to {fdate(pvf)}).",
           f"per_variant_reviews.py ({fdate(pvf)}) strength of variant purchased; haypp_reviews.py Nicokick FRE; 12mg+ share overall and by quarter 2Q26+")

# ---------------------------------------------------------------- 10
def c10():
    sp = latest("sentiment/scorecard_*_haypp_v2.csv"); s = pd.read_csv(sp).sort_values("net_sentiment")
    col = {"FRE": FRE, "ALP": ALP}
    f, (a, b) = fig(1, 2, gridspec_kw={"width_ratios": [1, 1.3]})
    y = np.arange(len(s)); a.barh(y, s.net_sentiment, 0.65, color=[col.get(x, GRAY) for x in s.brand])
    for i, r in enumerate(s.itertuples()): a.text(r.net_sentiment + 0.01, i, f"{r.net_sentiment:.2f}  (n={r.n})", va="center", fontsize=12)
    a.set_yticks(y, s.brand, fontsize=13); a.set_xlim(0, 0.9); a.set_xlabel("Net sentiment (-1 to +1)"); a.grid(axis="y", visible=False)
    a.set_title("Net sentiment, Haypp reviews", loc="left", fontsize=14)
    th = ["strength_score", "moisture_score", "flavor_score", "flavor_duration_score", "value_score"]
    s2 = s[::-1]; M = s2[th].values
    from matplotlib.colors import LinearSegmentedColormap
    cmap = LinearSegmentedColormap.from_list("div", ["#c0392b", "#f0f0f0", "#1f6fc0"])
    im = b.imshow(M, cmap=cmap, vmin=-0.8, vmax=0.8, aspect="auto")
    for i in range(M.shape[0]):
        for j in range(M.shape[1]):
            v = M[i, j]; b.text(j, i, "n/a" if np.isnan(v) else f"{v:.2f}", ha="center", va="center", fontsize=12, color="white" if abs(v) > 0.55 else INK)
    b.set_xticks(range(len(th)), ["Strength", "Moisture", "Flavor", "Flavor\nduration", "Value"]); b.set_yticks(range(len(s2)), s2.brand, fontsize=13)
    b.grid(False); b.set_title("Theme scores (mean, -1 to +1, among reviews mentioning the theme)", loc="left", fontsize=13)
    for t_ in b.get_yticklabels():
        if t_.get_text() in col: t_.set_color(col[t_.get_text()]); t_.set_fontweight("bold")
    cb = f.colorbar(im, ax=b, fraction=0.035, pad=0.02); cb.set_label("Theme score")
    finish(f, "10_sentiment", "FRE and ALP sit mid-pack on sentiment; ALP's moisture score is among the lowest",
           f"Source: Nicokick and Northerner (Haypp) reviews, Q2'25-Q1'26, scored by Claude Sonnet 5.5 with one rubric (sentiment.py, v2 rules: retailer/shipping comments neutral), {fdate(sp)}. FRE and ALP: all reviews in window; others: 300-review samples.\n"
           "Sampling error on net sentiment is about ±0.04, so the mid-pack order is not significant; on! is the only clear outlier. Theme scores average only reviews that mention the theme (moisture is mentioned in ~14% of ALP reviews).",
           f"sentiment.py v2 Haypp-only scorecard ({fdate(sp)}): net sentiment and theme scores by brand", right=0.93)

# ---------------------------------------------------------------- 11
def c11():
    pvf = latest("per_variant/reviews_*.csv"); pv = pd.read_csv(pvf, low_memory=False); a_ = pv[pv.brand == "ALP"].copy()
    a_["name"] = a_.flavor.str.replace("-nicotine-pouches", "").str.replace("-", " ").str.title()
    g = a_.groupby("name").agg(n=("stars", "size"), low=("stars", lambda s: (s <= 2).mean())).query("n >= 50").sort_values("low")
    hl = lambda nm: nm.startswith("Frontier") or nm in ("Sweet Nectar", "Classic")
    f, a = fig(); y = np.arange(len(g))
    a.barh(y, g.low, 0.68, color=[ALP if hl(n) else "#f9c3a6" for n in g.index])
    for i, (nm, r) in enumerate(g.iterrows()): a.text(r.low + 0.004, i, f"{r.low:.0%}  (n={int(r.n):,})", va="center", fontsize=11.5, fontweight="bold" if hl(nm) else "normal")
    a.set_yticks(y, g.index, fontsize=12); a.grid(axis="y", visible=False)
    for t_ in a.get_yticklabels():
        if hl(t_.get_text()): t_.set_fontweight("bold")
    a.set_xlabel("Share of reviews with 1 or 2 stars"); a.xaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0)); a.set_xlim(0, g.low.max() * 1.3)
    core = g.loc[[i for i in g.index if not hl(i) and not i.startswith("Drifters")]]
    finish(f, "11_alp_flavor_ratings", "Frontier, Sweet Nectar and Classic draw far more 1-2 star reviews than ALP's core mints",
           f"Source: alppouch.com reviews via Loox widget (per_variant_reviews.py, {fdate(pvf)}), all dated reviews per flavor page; flavors with at least 50 reviews. Highlighted: Frontier line, Sweet Nectar, Classic.\n"
           f"Core mint/fruit flavors average {(core.low * core.n).sum() / core.n.sum():.0%} 1-2 star. Brand-site reviews can be incentivized (loyalty points), which lifts average ratings but applies to every flavor.",
           f"Loox ALP reviews ({fdate(pvf)}): share of 1-2 star reviews by flavor page (n >= 50)", left=0.2)

# ---------------------------------------------------------------- 12
def c12():
    rc = pd.read_excel(REF / "alt_data/part1/TPB_Reviews_Combined.xlsx", sheet_name="Page Review Counts", nrows=24)
    rc = rc[pd.to_numeric(rc["Nov 6 count"], errors="coerce").notna()].copy()
    rc["grp"] = np.where(rc.Brand == "FRE", "FRE", np.where(rc.Line.astype(str).str.contains("Drifters"), "ALP Drifters", "ALP core"))
    rc["rate"] = pd.to_numeric(rc["New since model"]) / pd.to_numeric(rc["Days"])
    w0 = rc.groupby("grp").rate.sum()
    md = {g: pd.to_datetime(rc[rc.grp == g]["Model date"]).min() for g in ["ALP core", "FRE"]}
    days0 = {g: float(rc[rc.grp == g].Days.max()) for g in ["ALP core", "FRE"]}
    fv = pd.read_csv(latest("review_counts/flow_vs_nov6_*.csv")); rd = fdate(latest("review_counts/20*.csv")); days1 = (pd.Timestamp(rd) - pd.Timestamp("2026-11-06")).days
    fv["grp"] = np.where(fv.Brand == "FRE", "FRE", np.where(fv.Line.astype(str).str.contains("Drifters"), "ALP Drifters", "ALP core"))
    w1 = fv.groupby("grp").new.sum() / days1
    groups = ["ALP core", "ALP Drifters", "FRE"]; cols = [ALP, "#f9a77a", FRE]
    f, a = fig(); x = np.arange(2); w = 0.26
    for i, (g, c) in enumerate(zip(groups, cols)):
        bars = a.bar(x + (i - 1) * w, [w0[g], w1[g]], w - 0.02, color=c, label=g)
        bar_labels(a, bars, lambda v: f"{v:.1f}/day", size=13)
    a.set_xticks(x, [f"Model snapshot -> Nov 6\n(ALP from {md['ALP core']:%b %-d}, {days0['ALP core']:.0f} days; FRE from {md['FRE']:%b %-d}, {days0['FRE']:.0f} days)", f"Nov 6 -> {pd.Timestamp(rd):%b %-d}\n({days1} days)"], fontsize=13)
    a.set_ylabel("New brand-site reviews per day"); a.legend(loc="upper right", fontsize=13); a.set_ylim(0, max(w0.max(), w1.max()) * 1.2)
    alp0, alp1 = w0["ALP core"] + w0["ALP Drifters"], w1["ALP core"] + w1["ALP Drifters"]
    finish(f, "12_review_flow", f"Brand-site review flow slowed: ALP {alp0:.0f} -> {alp1:.0f} reviews/day, FRE {w0['FRE']:.1f} -> {w1['FRE']:.1f}",
           f"Source: review counts on each frepouch.com and alppouch.com flavor page: model snapshot (ALP pages {md['ALP core']:%b %-d}, FRE pages {md['FRE']:%b %-d}, 2026), Nov 6, 2026 (reference TPB_Reviews_Combined.xlsx) and {rd} (review_counts.py). Reviews per day = sum over pages of (change in count / days in that page's window).\n"
           "The latest window includes Thanksgiving week and is only three weeks long; reviews lag purchases and respond to loyalty-point promotions.",
           f"Page review counts at model date, Nov 6 and {rd}; (count change) / days by ALP core, ALP Drifters, FRE")

def main():
    OUT.mkdir(exist_ok=True); MV = model()
    c01(MV); c02(MV); c03(MV); c04(MV); c05(MV); c06(MV); c07(); c08(); c09(); c10(); c11(); c12()
    lines = ["# Chart sources", "", "Built by `python -m scrapers.charts` from data/ and reference/model (read-only). One line per chart: data source, date range, method.", ""]
    lines += [f"- **{n}.png** — {s}" for n, s in SOURCES]
    (OUT / "sources.md").write_text("\n".join(lines) + "\n"); print(f"{len(SOURCES)} charts -> {OUT}")

if __name__ == "__main__":
    main()
