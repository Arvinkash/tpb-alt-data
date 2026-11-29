"""
Census nowcast: monthly US imports of nicotine pouches (HTS 2404.91.00.00) from India.

Outputs
  data/census/monthly_<date>.csv   one row per month (India + all-country totals)
  data/census/quarterly_<date>.csv quarter roll-up: cans, $/can, duty rate, India share,
                                   and a Modern Oral nowcast if data/reported_modern_oral.csv exists

reported_modern_oral.csv format (you maintain it after each print):
  quarter,modern_oral_net_sales_musd
  2026Q2,68.4
  2026Q3,74.4

Run:  python -m scrapers.census_imports
"""
import os
import pandas as pd
from .common import get, out_path, DATA, TODAY

API = "https://api.census.gov/data/timeseries/intltrade/imports/hs"
HTS = "2404910000"
INDIA = "5330"
GRAMS_PER_CAN = 12.5          # assumption; teammate range 10-15 g
NET_SALES_PER_CAN = 3.00      # assumption; IR: c-stores buy at ~$3-4, online ~$5.25-5.50
FIELDS = "CTY_CODE,CTY_NAME,GEN_VAL_MO,GEN_CIF_MO,CAL_DUT_MO,GEN_QY1_MO,AIR_VAL_MO"

def pull(start="2022-01"):
    params = {"get": FIELDS, "I_COMMODITY": HTS, "COMM_LVL": "HS10", "time": f"from {start}"}
    key = os.getenv("CENSUS_API_KEY")
    if not key:
        raise SystemExit("CENSUS_API_KEY is required (Census now rejects keyless calls). "
                         "Free key: https://api.census.gov/data/key_signup.html -> add to .env")
    params["key"] = key
    r = get(API, params=params)
    if r.status_code == 204 or not r.text.strip():
        raise SystemExit("Census returned no data for this query (check HTS code / date range).")
    if "missing_key" in r.url or "invalid_key" in r.url:
        raise SystemExit(f"Census rejected the API key ({r.url}). Keys need activating via the emailed link.")
    js = r.json()
    df = pd.DataFrame(js[1:], columns=js[0])
    for c in ["GEN_VAL_MO", "GEN_CIF_MO", "CAL_DUT_MO", "GEN_QY1_MO", "AIR_VAL_MO"]:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    return df

STATE = DATA / "census" / "last_month_seen.txt"

def check_new_month(m):
    """Print when Census has published a month we have not seen before; remember the latest month."""
    latest = m.dropna(subset=["GEN_VAL_MO"]).time.max()
    prev = STATE.read_text().strip() if STATE.exists() else None
    if prev is None:
        print(f"Latest Census month with India data: {latest} (first run; baseline stored)")
    elif latest > prev:
        new = sorted(t for t in m.dropna(subset=["GEN_VAL_MO"]).time.unique() if t > prev)
        print("=" * 70 + f"\nNEW CENSUS DATA: {', '.join(new)} now available (last seen {prev}). "
              "Update the nowcast log (data/census/nowcast_log.csv).\n" + "=" * 70)
    else:
        print(f"No new Census month: latest is still {latest}.")
    STATE.parent.mkdir(parents=True, exist_ok=True); STATE.write_text(latest)
    return latest

def main():
    df = pull()
    # Census returns per-country rows; country code '-' or blank can be totals depending on query.
    countries = df[~df.CTY_CODE.isin(["-", "", "0000"])]
    total = countries.groupby("time")["GEN_VAL_MO"].sum().rename("us_total_value")
    india = df[df.CTY_CODE == INDIA].set_index("time")
    m = india.join(total, how="outer").reset_index().rename(columns={"index": "time"})
    m["kg"] = m.GEN_QY1_MO
    m["cans_m"] = m.kg * 1000 / GRAMS_PER_CAN / 1e6
    m.sort_values("time").to_csv(out_path("census", f"monthly_{TODAY}"), index=False)
    check_new_month(m)

    m["quarter"] = pd.PeriodIndex(pd.to_datetime(m["time"]), freq="Q").astype(str)
    q = m.groupby("quarter").agg(months=("time", "count"), value=("GEN_VAL_MO", "sum"),
                                 cif=("GEN_CIF_MO", "sum"), duty=("CAL_DUT_MO", "sum"),
                                 air=("AIR_VAL_MO", "sum"), kg=("kg", "sum"),
                                 cans_m=("cans_m", "sum"), us_total=("us_total_value", "sum")).reset_index()
    q["customs_per_can"] = q.value / (q.cans_m * 1e6)
    q["landed_per_can"] = (q.cif + q.duty) / (q.cans_m * 1e6)
    q["duty_rate"] = q.duty / q.value
    q["india_share_us"] = q.value / q.us_total
    q["air_share"] = q.air / q.value

    rep_path = DATA / "reported_modern_oral.csv"
    if rep_path.exists():
        rep = pd.read_csv(rep_path)
        q = q.merge(rep, on="quarter", how="left")
        q["tpb_cans_m"] = q.modern_oral_net_sales_musd / NET_SALES_PER_CAN
        q["sales_to_import_ratio"] = q.tpb_cans_m / q.cans_m
        last = q.dropna(subset=["sales_to_import_ratio"]).iloc[-1]
        # Nowcast: apply last reported quarter's ratio to import volume. Partial quarters (months < 3)
        # are scaled up to a full quarter at their monthly run-rate.
        q["cans_m_qtr_runrate"] = q.cans_m * 3 / q.months
        q["nowcast_modern_oral_musd"] = q.cans_m_qtr_runrate * last.sales_to_import_ratio * NET_SALES_PER_CAN
        print(f"Ratio from {last.quarter}: {last.sales_to_import_ratio:.2f}x")
    q.to_csv(out_path("census", f"quarterly_{TODAY}"), index=False)
    latest = m.dropna(subset=["GEN_VAL_MO"]).sort_values("time").time.iloc[-1]
    print(f"Latest Census month with India data: {latest}")
    print(q.tail(6).round(3).to_string(index=False))

if __name__ == "__main__":
    main()
