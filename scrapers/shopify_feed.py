"""
Brand-site product feeds (Shopify): SKUs, variants, availability, launch dates.

Shopify stores expose /products.json. Each run saves every variant with its availability,
so diffs over time show launches, stock-outs and discontinued SKUs (and flag products that
launched after the Sep 2025 / 2022 PMTA filings).

Run:  python -m scrapers.shopify_feed
Output: data/shopify/<date>.csv   + data/shopify/changes_<date>.csv vs the previous run
"""
import re
import pandas as pd
from .common import get, out_path, DATA, TODAY

STORES = {"FRE": "https://frepouch.com", "ALP": "https://alppouch.com"}
MG = re.compile(r"(?<!\d)(\d{1,2})\s*mg\b", re.I)
NON_POUCH_TYPES = {"rewards store", "apparel", "travel tin", "holster", "caffeine pouches", "drinkware",
                   "jewelry", "outdoor", "hard sided cooler", "sportswear", "pos"}

def pull(brand, base):
    rows, page = [], 1
    while True:
        js = get(f"{base}/products.json", params={"limit": 250, "page": page}).json()
        prods = js.get("products", [])
        if not prods: break
        for p in prods:
            for v in p.get("variants", []):
                txt = f"{p['title']} {v.get('title','')}"
                m = MG.search(txt)
                rows.append({"brand": brand, "product": p["title"], "handle": p["handle"],
                             "product_type": p.get("product_type"), "created_at": p.get("created_at"),
                             "published_at": p.get("published_at"), "variant": v.get("title"),
                             "sku": v.get("sku"), "mg": int(m.group(1)) if m else None,
                             "price": float(v["price"]) if v.get("price") else None,
                             "available": v.get("available")})
        page += 1
    return rows

def main():
    rows = []
    for b, u in STORES.items():
        try:
            rows += pull(b, u)
        except Exception as e:
            print(f"{b}: failed ({e}). The store may block /products.json; try the page in a browser.")
    df = pd.DataFrame(rows)
    # Feeds mix pouches with merch / rewards-store prizes / tins. A product counts as a pouch if typed
    # "Nicotine Pouches", or untyped with an mg strength on some variant and no merch-like title.
    ptype = df.product_type.fillna("").str.strip().str.lower()
    has_mg = df.groupby(["brand", "handle"]).mg.transform(lambda s: s.notna().any())
    merch = df["product"].str.contains(r"tin|tee|hoodie|hat|tote|bandana|bundle|sampler|gift card", case=False)
    df["is_pouch"] = (ptype == "nicotine pouches") | ((ptype == "") & has_mg & ~merch)
    df.loc[ptype.isin(NON_POUCH_TYPES), "is_pouch"] = False
    df.to_csv(out_path("shopify"), index=False)
    print("Pouch variants by availability:\n", df[df.is_pouch].groupby(["brand", "available"]).size().to_string())
    print("Pouch products:", df[df.is_pouch].groupby("brand")["product"].nunique().to_dict())
    prev = sorted(p for p in (DATA / "shopify").glob("20*.csv") if p.stem != TODAY)
    if prev:
        old = pd.read_csv(prev[-1])
        key = ["brand", "handle", "variant"]
        m = df.merge(old, on=key, how="outer", suffixes=("", "_prev"), indicator=True)
        ch = m[(m._merge != "both") | (m.available != m.available_prev) | (m.price != m.price_prev)]
        ch.to_csv(out_path("shopify", f"changes_{TODAY}"), index=False)
        print(f"{len(ch)} changes vs {prev[-1].stem}")
    post = df[df.is_pouch & (pd.to_datetime(df.created_at, errors="coerce", utc=True) > pd.Timestamp("2025-09-01", tz="UTC"))]
    print(f"\nPouch products created after 2025-09-01 (possible post-PMTA-filing launches): {post['product'].nunique()}")
    if len(post):
        print(post.groupby(["brand", "product", "created_at"]).mg.apply(
            lambda s: "/".join(str(int(x)) for x in sorted(s.dropna().unique()))).rename("mg").reset_index().to_string(index=False))

if __name__ == "__main__":
    main()
