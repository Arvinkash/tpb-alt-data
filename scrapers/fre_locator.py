"""
FRE store locator (local.frepouch.com, a RioSEO site) -> data/locator/fre/<date>.csv

The locator has no JSON search API: the map loads Mapbox vector tiles at
  https://local.frepouch.com/assets/maps/layers/original/{z}/{x}/{y}.pbf
Each feature is a full schema.org LocalBusiness record (branchCode, name, address, geo, and an
'inStock' Y/N property). Zoom 5 is the lowest zoom served and holds every store (verified against
its zoom-6 children), so ~90 tiles cover the US incl. AK/HI/PR. Tiles overlap at the edges, so
rows are de-duplicated on branchCode.

Run:  python -m scrapers.fre_locator
"""
import json, re
import pandas as pd
import mapbox_vector_tile as mvt
import requests
from .common import get, out_path

TILE = "https://local.frepouch.com/assets/maps/layers/original/{z}/{x}/{y}.pbf"
Z, XS, YS = 5, range(0, 11), range(7, 15)   # covers lon -180..-56, lat ~15..76

CANON = [(r"^7[\s-]?ELEVEN|^SPEEDWAY", "7-ELEVEN/SPEEDWAY"), (r"^WAWA", "WAWA"), (r"^CIRCLE K", "CIRCLE K"),
         (r"^WALGREENS", "WALGREENS"), (r"^CVS", "CVS"), (r"^RITE AID", "RITE AID"), (r"^CASEY", "CASEY'S"),
         (r"^FOOD LION", "FOOD LION"), (r"^SHEETZ", "SHEETZ"), (r"^QUIK ?TRIP|^QT\b", "QUIKTRIP"),
         (r"^RACE ?TRAC", "RACETRAC"), (r"^PILOT|^FLYING J", "PILOT/FLYING J"), (r"^LOVE'?S", "LOVE'S"),
         (r"^STEWART'?S", "STEWART'S"), (r"^CUMBERLAND", "CUMBERLAND FARMS"), (r"^MAVERIK", "MAVERIK"),
         (r"^MURPHY", "MURPHY USA/EXPRESS"), (r"^KUM ?& ?GO", "KUM & GO"), (r"^HY-?VEE", "HY-VEE"),
         (r"^KROGER", "KROGER"), (r"^WALMART", "WALMART"), (r"^SAM'?S CLUB", "SAM'S CLUB"), (r"^GETGO", "GETGO"),
         (r"^ALLSUP", "ALLSUP'S"), (r"^BUC-?EE", "BUC-EE'S"), (r"^MAPCO", "MAPCO"), (r"^THORNTONS", "THORNTONS")]

def chain(name: str) -> str:
    """Rough chain name: drop store numbers and trailing codes ('CIRCLE K #2704' -> 'CIRCLE K')."""
    u = str(name).upper().strip()
    for pat, canon in CANON:
        if re.search(pat, u): return canon
    n = re.sub(r"\s*(#|NO\.?\s|STORE\s)\s*\w+.*$", "", str(name).upper())
    n = re.sub(r"[\s\-]*\d[\d\-]*\s*$", "", n)
    return re.sub(r"\s+", " ", n).strip(" -,")

def parse_tile(content: bytes):
    rows = []
    for f in mvt.decode(content).get("original", {}).get("features", []):
        p = f["properties"]
        addr = json.loads(p.get("address") or "{}")
        geo = json.loads(p.get("geo") or "{}")
        extra = {d["propertyID"]: d.get("value") for d in json.loads(p.get("additionalProperty") or "[]")}
        rows.append({"location_id": p.get("branchCode"), "name": p.get("name"), "chain": chain(p.get("name")),
                     "address": addr.get("streetAddress"), "city": addr.get("addressLocality"),
                     "state": addr.get("addressRegion"), "zip": addr.get("postalCode"),
                     "lat": float(geo["latitude"]) if geo.get("latitude") else None,
                     "lon": float(geo["longitude"]) if geo.get("longitude") else None,
                     "in_stock": extra.get("inStock"), "url": p.get("url")})
    return rows

def scrape():
    rows, n = [], 0
    for x in XS:
        for y in YS:
            try:
                r = get(TILE.format(z=Z, x=x, y=y))
            except requests.HTTPError as e:
                if e.response is not None and e.response.status_code in (403, 404): continue  # empty ocean tile
                raise
            n += 1
            rows += parse_tile(r.content)
    df = pd.DataFrame(rows).drop_duplicates("location_id")
    print(f"{n} tiles, {len(df)} unique listings")
    return df

def summarize(df, brand):
    print(f"\n{brand}: {len(df):,} listings" + (f", {int((df.in_stock == 'Y').sum()):,} in stock" if "in_stock" in df else ""))
    agg = {"listings": ("location_id", "size")}
    if "in_stock" in df: agg["in_stock"] = ("in_stock", lambda s: int((s == "Y").sum()))
    print("\nBy state (top 15):\n", df.groupby("state").agg(**agg).sort_values("listings", ascending=False).head(15).to_string())
    print("\nBy chain (top 20):\n", df.groupby("chain").agg(**agg).sort_values("listings", ascending=False).head(20).to_string())

def main():
    df = scrape()
    df.to_csv(out_path("locator/fre"), index=False)
    summarize(df, "FRE")
    print("\nNovember reference: 74,013 listings, 49,367 in stock")

if __name__ == "__main__":
    main()
