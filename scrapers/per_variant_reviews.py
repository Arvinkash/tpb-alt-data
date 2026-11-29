"""
Per-variant (flavor x strength) review counts from the brand sites' Yotpo review widget.

Endpoint (found in frepouch.com page source -> Yotpo loader):
  https://api-cdn.yotpo.com/v3/storefront/store/<APP_KEY>/product/<SHOPIFY_PRODUCT_ID>/reviews?page=N&perPage=100
Each review carries `productVariants` = {"Size": ..., "Strength": "12mg"} when the reviewer bought a
specific variant (~half of reviews); the rest are counted as 'unknown' strength.

Flavor pages come from the newest data/shopify/ snapshot (single-flavor pouch products, same rule as
review_counts); Shopify product IDs come from <store>/products.json.

ALP uses Loox. Endpoint (from DevTools on an alppouch.com product page, 2026-11-29):
  https://loox.io/widget/<CLIENT_ID>/reviews/<SHOPIFY_PRODUCT_ID>?h=<HASH>&limit=50&page=N&variant=visible
Every review shows "Item type: 6mg / 5 Pack". limit=50 is the largest page size honoured.
alppouch.com itself is never requested (it serves a bot challenge); product IDs are listed in ALP_PRODUCTS
(from alppouch.com/products.json saved in a browser). If the widget stops working, re-copy CLIENT_ID/HASH
from DevTools (Network -> filter "loox" -> the <product id>?h=... document request).

Run:  python -m scrapers.per_variant_reviews
Output: data/per_variant/reviews_<date>.csv (one row per review, no reviewer names),
        data/per_variant/<date>.csv (counts/shares by brand, flavor, mg), summary printed
"""
import re
import pandas as pd
from .common import get, out_path, TODAY, DATA
from .review_counts import pages

YOTPO = {"FRE": {"app_key": "E2C0G6syh1npRijCF7Dintr4Ur29TtkI1wue1jCj", "store": "https://frepouch.com"}}
API = "https://api-cdn.yotpo.com/v3/storefront/store/{key}/product/{pid}/reviews"
MG = re.compile(r"(\d{1,2})\s*mg", re.I)

LOOX = {"client": "Qg8d6fFEni", "h": "1795930886276"}
LOOX_URL = "https://loox.io/widget/{client}/reviews/{pid}"
ALP_PRODUCTS = {  # handle -> Shopify product id (single-flavor nicotine pouch products)
    "chilled-mint-nicotine-pouches": 8074285842628, "mountain-wintergreen-nicotine-pouches": 8088386732228,
    "refreshing-chill-nicotine-pouches": 8088417534148, "tropical-fruit-nicotine-pouches": 8088425562308,
    "sweet-nectar-nicotine-pouches": 8088423170244, "spearmint-nicotine-pouches": 8342653599940,
    "classic-nicotine-pouches": 8379811856580, "peppermint-nicotine-pouches": 8444127838404,
    "drifters-island-peach-nicotine-pouches": 8482203467972,
    "drifters-blueberry-lemonade-ice-nicotine-pouches": 8482200551620,
    "drifters-mango-freeze-nicotine-pouches": 8482202845380,
    "drifters-lemon-raspberry-nicotine-pouches": 8482203173060,
    "drifters-watermelon-kiwi-ice-nicotine-pouches": 8482202550468,
    "frontier-cowboy-coffee-nicotine-pouches": 8670829019332,
    "frontier-sunset-mango-nicotine-pouches": 8670828724420,
    "frontier-campfire-cinnamon-nicotine-pouches": 8670828462276,
}

def loox_reviews(pid):
    """Yield reviews from the Loox widget HTML, 50 per page, until a page comes back empty."""
    import html as H
    page = 1
    while True:
        h = get(LOOX_URL.format(client=LOOX["client"], pid=pid),
                params={"h": LOOX["h"], "limit": 50, "page": page, "variant": "visible"}).text
        blocks = re.split(r'(?=<div[^>]*class="grid-item-wrap)', h)[1:]
        if not blocks:
            return
        for b in blocks:
            rid = re.search(r'data-id="([^"]+)"', b)
            ts = re.search(r"data-time='(\d+)'", b)
            stars = re.search(r"Rating icons:\s*(\d) / 5", b)
            item = re.search(r'Item type:</div><div class="value">([^<]+)<', b)
            text = re.search(r'class="pre-wrap main-text">(.*?)</div>', b, re.S)
            yield {"id": rid.group(1) if rid else None,
                   "date": pd.to_datetime(int(ts.group(1)), unit="ms").isoformat() if ts else None,
                   "stars": int(stars.group(1)) if stars else None,
                   "variant": H.unescape(item.group(1)).strip() if item else None,
                   "text": H.unescape(re.sub(r"<[^>]+>", " ", text.group(1))).strip() if text else None}
        if len(blocks) < 50:
            return
        page += 1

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
    import json
    cache = DATA / "per_variant" / "cache"; cache.mkdir(parents=True, exist_ok=True)
    for h, pid in ALP_PRODUCTS.items():
        n0 = len(rows)
        cf = cache / f"ALP_{h}_{TODAY}.json"   # resume support: Loox is slow (~6 s/page)
        if cf.exists():
            revs = json.loads(cf.read_text())
        else:
            revs = list(loox_reviews(pid))
            cf.write_text(json.dumps(revs))
        for r in revs:
            m = MG.search(r["variant"] or "")
            size = (r["variant"] or "").split("/")[-1].strip() if r["variant"] and "/" in r["variant"] else None
            rows.append({"brand": "ALP", "flavor": h, "review_id": r["id"], "date": r["date"], "stars": r["stars"],
                         "mg": int(m.group(1)) if m else None, "size": size, "verified": None,
                         "incentivized": None, "title": None, "text": r["text"]})
        print(f"ALP {h}: {len(rows) - n0} reviews")
    df = pd.DataFrame(rows).drop_duplicates(["brand", "review_id"])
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
    for b, g in k.groupby("brand"):
        g = g.assign(q=pd.to_datetime(g.date, errors="coerce", utc=True).dt.tz_localize(None).dt.to_period("Q"))
        t = g.groupby("q").agg(n=("mg", "size"), share_12plus=("mg", lambda x: (x >= 12).mean()))
        print(f"\n{b} 12mg+ share by quarter (last 8):\n", t.tail(8).round(3).to_string())
    piv = k.pivot_table(index=["brand", "flavor"], columns="mg", values="review_id", aggfunc="count", fill_value=0)
    piv["n"] = piv.sum(axis=1); piv["share_12plus"] = piv[[c for c in piv.columns if isinstance(c, (int, float)) and c >= 12]].sum(axis=1) / piv.n
    print("\nBy flavor:\n", piv.sort_values("n", ascending=False).round(2).to_string())

if __name__ == "__main__":
    main()
