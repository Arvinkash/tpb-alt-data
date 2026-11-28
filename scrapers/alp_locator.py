"""
ALP store locator (Stockist widget on alppouch.com) -> data/locator/alp/<date>.csv

Stockist serves locations from its own API: https://stockist.co/api/v1/<TAG>/locations/all
<TAG> is ALP's Stockist account tag (looks like 'u12345' or 'map_abc123'). Find it once:
  Chrome -> alppouch.com store-locator page -> DevTools -> Network -> filter "stockist" ->
  copy the part after /api/v1/ in any request URL (or search page source for data-stockist-widget-tag).
Put it in .env as STOCKIST_TAG=... (alppouch.com itself is not requested by this script).

NOT YET TESTED: alppouch.com served a bot challenge on 2026-11-28, so the tag couldn't be read.
Run:  python -m scrapers.alp_locator
"""
import os
import pandas as pd
from .common import get, out_path
from .fre_locator import chain, summarize

API = "https://stockist.co/api/v1/{tag}/locations/all"

def main():
    tag = os.getenv("STOCKIST_TAG")
    if not tag:
        print("ALP locator not configured: set STOCKIST_TAG (see docstring). Skipping."); return
    js = get(API.format(tag=tag)).json()
    locs = js if isinstance(js, list) else js.get("locations", [])
    df = pd.DataFrame([{"location_id": l.get("id"), "name": l.get("name"), "chain": chain(l.get("name")),
                        "address": " ".join(filter(None, [l.get("address_line_1"), l.get("address_line_2")])),
                        "city": l.get("city"), "state": l.get("state"), "zip": l.get("postal_code"),
                        "lat": l.get("latitude"), "lon": l.get("longitude")} for l in locs])
    if df.empty:
        raise SystemExit(f"No locations returned. Response keys: {list(js)[:10] if isinstance(js, dict) else type(js)}")
    df.to_csv(out_path("locator/alp"), index=False)
    summarize(df, "ALP")
    print("\nNovember reference: 29,496 listings")

if __name__ == "__main__":
    main()
