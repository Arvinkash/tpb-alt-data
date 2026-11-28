"""
Per-variant (flavor x strength) review counts from the brand sites' Yotpo review widget.

Endpoint (found in frepouch.com page source -> Yotpo loader):
  https://api-cdn.yotpo.com/v3/storefront/store/<APP_KEY>/product/<SHOPIFY_PRODUCT_ID>/reviews?page=N&perPage=100
Each review carries `productVariants` = {"Size": ..., "Strength": "12mg"} when the reviewer bought a
specific variant (~half of reviews); the rest are counted as 'unknown' strength.

Flavor pages come from the newest data/shopify/ snapshot (single-flavor pouch products, same rule as
review_counts); Shopify product IDs come from <store>/products.json.

ALP: not configured. alppouch.com served a bot challenge on 2026-11-28, and its pages showed a Loox
widget (not Yotpo), so its endpoint couldn't be read. See README for the DevTools steps.

Run:  python -m scrapers.per_variant_reviews
Output: data/per_variant/reviews_<date>.csv (one row per review, no reviewer names),
        data/per_variant/<date>.csv (counts/shares by brand, flavor, mg), summary printed
"""
import re
import pandas as pd
from .common import get, out_path, TODAY
from .review_counts import pages

YOTPO = {"FRE": {"app_key": "E2C0G6syh1npRijCF7Dintr4Ur29TtkI1wue1jCj", "store": "https://frepouch.com"}}
API = "https://api-cdn.yotpo.com/v3/storefront/store/{key}/product/{pid}/reviews"
MG = re.compile(r"(\d{1,2})\s*mg", re.I)

def product_ids(store):
    ids, page = {}, 1
    while True:
        prods = get(f"{store}/products.json", params={"limit": 250, "page": page}).json().get("products", [])
        if not prods: return ids
        ids.update({p["handle"]: p["id"] for p in prods})
        page += 1

def reviews(key, pid):
    page = 1
    while True:
        js = get(API.format(key=key, pid=pid), params={"page": page, "perPage": 100}).json()
        batch = js.get("reviews", [])
        yield from batch
        if not batch or page * 100 >= js.get("pagination", {}).get("total", 0): return
        page += 1

def main():
    rows = []
    handles = pages()
    for brand, cfg in YOTPO.items():
        ids = product_ids(cfg["store"])
        for h in handles.get(brand, []):
            if h not in ids:
                print(f"{brand} {h}: no product id, skipped"); continue
            n0 = len(rows)
            for r in reviews(cfg["app_key"], ids[h]):
                v = r.get("productVariants") or {}
                strength = v.get("Strength") or next((x for x in v.values() if MG.search(str(x))), None)
                m = MG.search(str(strength or ""))
                rows.append({"brand": brand, "flavor": h, "review_id": r["id"], "date": r.get("createdAt"),
                             "stars": r.get("score"), "mg": int(m.group(1)) if m else None,
                             "size": v.get("Size"), "verified": r.get("verifiedBuyer"),
                             "incentivized": r.get("isIncentivized"), "title": r.get("title"),
                             "text": r.get("content")})
            print(f"{brand} {h}: {len(rows) - n0} reviews")
    df = pd.DataFrame(rows).drop_duplicates("review_id")
    df.to_csv(out_path("per_variant", f"reviews_{TODAY}"), index=False)

    df["mg_label"] = df.mg.map(lambda x: f"{int(x)}mg" if pd.notna(x) else "unknown")
    s = df.groupby(["brand", "flavor", "mg_label"]).size().rename("reviews").reset_index()
    known = s[s.mg_label != "unknown"]
    s["share_of_flavor_known"] = s.reviews / s.flavor.map(known.groupby("flavor").reviews.sum())
    s.loc[s.mg_label == "unknown", "share_of_flavor_known"] = None
    s.to_csv(out_path("per_variant"), index=False)

    k = df[df.mg.notna()]
    print(f"\nReviews: {len(df):,}; with strength: {len(k):,} ({len(k)/len(df):.0%})")
    by_mg = k.groupby(["brand", "mg"]).size().rename("reviews").reset_index()
    by_mg["share"] = by_mg.reviews / by_mg.groupby("brand").reviews.transform("sum")
    print("\nBy strength (reviews with known strength):\n", by_mg.round(3).to_string(index=False))
    hi = k.assign(hi=k.mg >= 12).groupby("brand").hi.mean()
    print("\nShare at 12mg+:\n", hi.round(3).to_string())
    piv = k.pivot_table(index="flavor", columns="mg", values="review_id", aggfunc="count", fill_value=0)
    piv["n"] = piv.sum(axis=1); piv["share_12plus"] = piv[[c for c in piv.columns if isinstance(c, (int, float)) and c >= 12]].sum(axis=1) / piv.n
    print("\nBy flavor:\n", piv.sort_values("n", ascending=False).round(2).to_string())

if __name__ == "__main__":
    main()
