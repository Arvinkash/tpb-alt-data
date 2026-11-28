"""
Google Trends without ZYN (so small brands are readable), national + by state.
Keep TERMS constant across runs: each pull rescales the 0-100 index.

Run:  python -m scrapers.trends
Output: data/trends/weekly_<date>.csv, data/trends/states_<date>.csv
"""
import time
from pytrends.request import TrendReq
from pytrends.exceptions import TooManyRequestsError
from .common import out_path, TODAY

TERMS = ["FRE pouches", "ALP pouches", "Rogue pouches", "ZONE pouches", "Lucy pouches"]  # max 5

def retry(fn, tries=4):
    """Google rate-limits Trends hard (429), especially from cloud/CI IPs. Back off and retry."""
    for i in range(tries):
        try:
            return fn()
        except TooManyRequestsError:
            if i == tries - 1:
                raise SystemExit("Google Trends kept returning 429. Wait an hour and rerun from a home/campus "
                                 "network (cloud and CI IPs are often blocked), or download CSVs from "
                                 "trends.google.com by hand into data/trends/.")
            wait = 60 * (i + 1)
            print(f"429 from Google Trends; retrying in {wait}s"); time.sleep(wait)

def main():
    pt = TrendReq(hl="en-US", tz=300)
    retry(lambda: pt.build_payload(TERMS, geo="US", timeframe="today 5-y"))
    w = retry(pt.interest_over_time)
    w.to_csv(out_path("trends", f"weekly_{TODAY}"))
    time.sleep(5)
    s = retry(lambda: pt.interest_by_region(resolution="REGION", inc_low_vol=True))
    s.to_csv(out_path("trends", f"states_{TODAY}"))
    print(w.tail(8).to_string())
    print("\nTop states for ALP:\n", s.sort_values(TERMS[1], ascending=False).head(10).to_string())

if __name__ == "__main__":
    main()
