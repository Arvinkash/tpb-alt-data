"""
Brand-site review counts per flavor page (biweekly). The flow between snapshots is the
online-demand-by-flavor signal.

Pages come from the newest data/shopify/ snapshot (single-flavor pouch products; bundles/combos skipped),
so new flavors are picked up automatically. Run shopify_feed first. PAGES below is the fallback.
Run:  python -m scrapers.review_counts
Output: data/review_counts/<date>.csv and data/review_counts/flow_<date>.csv vs the previous run
"""
import re
import pandas as pd
from .common import get, out_path, DATA, TODAY

PAGES = {
    "FRE": ["mint-nicotine-pouch", "wintergreen-nicotine-pouch", "lush", "sweet",
            "watermelon-nicotine-pouches", "original-nicotine-pouches", "smooth-nicotine-pouches"],
    "ALP": ["chilled-mint-nicotine-pouches", "mountain-wintergreen-nicotine-pouches",
            "refreshing-chill-nicotine-pouches", "tropical-fruit-nicotine-pouches",
            "sweet-nectar-nicotine-pouches", "spearmint-nicotine-pouches", "classic-nicotine-pouches",
            "drifters-island-peach-nicotine-pouches", "drifters-watermelon-kiwi-ice-nicotine-pouches",
            "drifters-blueberry-lemonade-ice-nicotine-pouches", "drifters-mango-freeze-nicotine-pouches",
            "drifters-lemon-raspberry-nicotine-pouches"],
}
BASE = {"FRE": "https://frepouch.com/products/", "ALP": "https://alppouch.com/products/"}
# Review widgets differ (Loox, Shopify reviews, Judge.me). Try several patterns; first hit wins.
PATTERNS = [r'data-raters="(\d+)"', r'"reviewCount"\s*:\s*"?(\d+)', r'"ratingCount"\s*:\s*"?(\d+)',
            r'from\s+([\d,]+)\s+reviews', r'([\d,]+)\s+reviews', r'\(([\d,]+)\)']
RATING = [r'"ratingValue"\s*:\s*"?([\d.]+)', r'data-rating="([\d.]+)"', r'Rated\s+([\d.]+)\s+out of 5']

BUNDLE = r"bundle|combo|pack|gift|taster|sampler|ammo-can|mixer"

def pages():
    snaps = sorted((DATA / "shopify").glob("20*.csv"))
    if not snaps:
        return PAGES
    df = pd.read_csv(snaps[-1])
    if "is_pouch" not in df:
        return PAGES
    df = df[df.is_pouch.astype(str) == "True"]
    df = df[~df.handle.str.contains(BUNDLE, case=False)]
    out = {b: sorted(df[df.brand == b].handle.unique()) for b in BASE}
    return {b: h for b, h in out.items() if h} or PAGES

def first(pats, html):
    for p in pats:
        m = re.search(p, html, re.I)
        if m: return m.group(1).replace(",", "")
    return None

def main():
    rows = []
    for brand, handles in pages().items():
        for h in handles:
            try:
                html = get(BASE[brand] + h).text
                n, r = first(PATTERNS, html), first(RATING, html)
                rows.append({"date": TODAY, "brand": brand, "page": h,
                             "reviews": int(n) if n else None, "rating": float(r) if r else None})
            except Exception as e:
                rows.append({"date": TODAY, "brand": brand, "page": h, "reviews": None, "error": str(e)})
    df = pd.DataFrame(rows)
    df.to_csv(out_path("review_counts"), index=False)
    print(df.to_string(index=False))
    if "error" in df and df.error.astype(str).str.contains("Bot challenge").any():
        print("\nThe store served a bot-challenge page; counts above are incomplete. Rerun later.")
    elif df.reviews.isna().any():
        print("\nSome counts missing: the widget may load by JavaScript. Use per_variant_reviews.py "
              "(widget JSON) for those pages.")
    prev = sorted(p for p in (DATA / "review_counts").glob("20*.csv") if p.stem != TODAY)
    if prev:
        old = pd.read_csv(prev[-1])
        days = (pd.Timestamp(TODAY) - pd.Timestamp(prev[-1].stem)).days
        f = df.merge(old[["brand", "page", "reviews"]], on=["brand", "page"], suffixes=("", "_prev"))
        f["new"] = f.reviews - f.reviews_prev
        f["per_day"] = f.new / days
        f["share_of_brand_flow"] = f.new / f.groupby("brand").new.transform("sum")
        f.to_csv(out_path("review_counts", f"flow_{TODAY}"), index=False)
        print(f"\nFlow over {days} days:\n", f[["brand", "page", "new", "per_day", "share_of_brand_flow"]].round(3).to_string(index=False))

if __name__ == "__main__":
    main()
