"""
ALP store locator (Stockist widget on alppouch.com) -> data/locator/alp/<date>.csv

Endpoint (from DevTools on alppouch.com/pages/store-locator; alppouch.com itself is never requested):
  https://stockist.co/api/v1/<TAG>/locations/search?tag=<TAG>&latitude=..&longitude=..
TAG defaults to map_pqkj57y3 (override with STOCKIST_TAG). /locations/all is disabled for this account,
and search returns only the 100 nearest stores, so the US is covered with an adaptive quadtree:
query each cell's center; if the 100th-nearest store is farther than the cell's corners, every store
in the cell has been seen, otherwise split the cell into 4. Rows are de-duplicated on Stockist id.

Run:  python -m scrapers.alp_locator        (~1,000 requests at the polite delay)
"""
import math, os
import pandas as pd
from .common import get, out_path
from .fre_locator import chain, summarize

API = "https://stockist.co/api/v1/{tag}/locations/search"
MAX_RESULTS = 100
# lat_min, lat_max, lon_min, lon_max ; CONUS split into 4x4-degree seeds, plus AK / HI / PR
SEEDS = ([(la, la + 4, lo, lo + 4) for la in range(24, 52, 4) for lo in range(-126, -64, 4)]
         + [(51, 72, -170, -129), (18, 23, -161, -154), (17.5, 18.6, -67.5, -65)])
MIN_CELL_DEG = 0.01

STATES = {'ALABAMA':'AL','ALASKA':'AK','ARIZONA':'AZ','ARKANSAS':'AR','CALIFORNIA':'CA','COLORADO':'CO','CONNECTICUT':'CT',
          'DELAWARE':'DE','DISTRICT OF COLUMBIA':'DC','FLORIDA':'FL','GEORGIA':'GA','HAWAII':'HI','IDAHO':'ID','ILLINOIS':'IL',
          'INDIANA':'IN','IOWA':'IA','KANSAS':'KS','KENTUCKY':'KY','LOUISIANA':'LA','MAINE':'ME','MARYLAND':'MD',
          'MASSACHUSETTS':'MA','MICHIGAN':'MI','MINNESOTA':'MN','MISSISSIPPI':'MS','MISSOURI':'MO','MONTANA':'MT',
          'NEBRASKA':'NE','NEVADA':'NV','NEW HAMPSHIRE':'NH','NEW JERSEY':'NJ','NEW MEXICO':'NM','NEW YORK':'NY',
          'NORTH CAROLINA':'NC','NORTH DAKOTA':'ND','OHIO':'OH','OKLAHOMA':'OK','OREGON':'OR','PENNSYLVANIA':'PA',
          'RHODE ISLAND':'RI','SOUTH CAROLINA':'SC','SOUTH DAKOTA':'SD','TENNESSEE':'TN','TEXAS':'TX','UTAH':'UT',
          'VERMONT':'VT','VIRGINIA':'VA','WASHINGTON':'WA','WEST VIRGINIA':'WV','WISCONSIN':'WI','WYOMING':'WY',
          'PUERTO RICO':'PR'}

def norm_state(s):
    if s is None or s != s: return None          # None / NaN
    u = " ".join(str(s).upper().replace(".", "").split())
    return STATES.get(u, u if len(u) == 2 else (u or None))

def miles(lat1, lon1, lat2, lon2):
    p = math.pi / 180
    a = math.sin((lat2 - lat1) * p / 2) ** 2 + math.cos(lat1 * p) * math.cos(lat2 * p) * math.sin((lon2 - lon1) * p / 2) ** 2
    return 3958.8 * 2 * math.asin(math.sqrt(a))

def scrape(tag):
    seen, stack, n = {}, list(SEEDS), 0
    while stack:
        la0, la1, lo0, lo1 = stack.pop()
        clat, clon = (la0 + la1) / 2, (lo0 + lo1) / 2
        locs = get(API.format(tag=tag), params={"tag": tag, "latitude": clat, "longitude": clon}).json().get("locations", [])
        n += 1
        for l in locs: seen[l["id"]] = l
        if len(locs) < MAX_RESULTS:
            if n == 1 or len(seen) == len(locs):   # fewer than 100 stores in the whole account
                pass
            continue                                 # nothing beyond these within max_distance
        reach = max(float(l.get("distance") or 0) for l in locs)
        corner = max(miles(clat, clon, a, b) for a in (la0, la1) for b in (lo0, lo1))
        if corner > reach:
            if la1 - la0 <= MIN_CELL_DEG:
                print(f"  warning: >100 stores within {reach:.2f} mi of {clat:.4f},{clon:.4f}; some may be missed")
                continue
            ml, mo = clat, clon
            stack += [(la0, ml, lo0, mo), (la0, ml, mo, lo1), (ml, la1, lo0, mo), (ml, la1, mo, lo1)]
        if n % 100 == 0: print(f"  {n} queries, {len(seen):,} stores, {len(stack)} cells queued")
    print(f"{n} queries, {len(seen):,} unique stores")
    return list(seen.values())

def main():
    tag = os.getenv("STOCKIST_TAG") or "map_pqkj57y3"
    locs = scrape(tag)
    df = pd.DataFrame([{"location_id": l.get("id"), "name": l.get("name"), "chain": chain(l.get("name")),
                        "address": " ".join(filter(None, [l.get("address_line_1"), l.get("address_line_2")])),
                        "city": l.get("city"), "state": norm_state(l.get("state")), "zip": l.get("postal_code"),
                        "lat": l.get("latitude"), "lon": l.get("longitude"), "phone": l.get("phone")} for l in locs])
    df["dup_of_other_id"] = df.duplicated(["name", "address", "zip"], keep="first")
    df.to_csv(out_path("locator/alp"), index=False)
    summarize(df, "ALP")
    print(f"Same name+address listed under another id: {int(df.dup_of_other_id.sum())} "
          f"(unique storefronts: {len(df) - int(df.dup_of_other_id.sum()):,})")
    print("\nNovember reference: 29,496 listings")

if __name__ == "__main__":
    main()
