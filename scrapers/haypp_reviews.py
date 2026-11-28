"""
Haypp-group reviews (Nicokick + Northerner, US sites) for nicotine pouch brands.

Discovery: each site's /media/sitemap_products.xml lists /us/ product pages; one page per flavor x strength,
so mg is parsed from the product name.
  nicokick.com   -> Yotpo widget (app key from the page's Yotpo loader; product id from the widget whose
                    data-yotpo-url is this page). Yotpo POOLS reviews across all strengths of a flavor, so
                    the v1 widget API is used: its grouping_data maps each review id to the product it was
                    actually written on ("FRE Mint 15mg"); mg is parsed from that, not from the page.
  northerner.com -> native reviews rendered in the page HTML, also pooled across strengths and with no
                    origin field. A review gets an mg only if it appears on exactly one strength page of
                    its flavor; otherwise mg is blank. Long lists are truncated in the HTML (logged).
Rows are de-duplicated (Yotpo review id; Northerner flavor+date+stars+text).
Both sites show a client-side "soft" age-gate overlay; the scraper never sets an age-verified cookie
or calls a verification endpoint, it only reads what the server returns to every visitor.
Reviewer names are not stored.

Run:  python -m scrapers.haypp_reviews [--brands FRE,ALP]
Output: data/haypp/<date>.csv, data/haypp/share_by_quarter_<date>.csv; prints shares + 12mg+ for FRE/ALP
"""
import argparse, html, re
import pandas as pd
from .common import get, out_path, TODAY

SITES = {"nicokick": "https://nicokick.com", "northerner": "https://www.northerner.com"}
NICOKICK_YOTPO_KEY = "QnfkV5UEofXg0INNjPaViNdogF2fv7unYFwlm6Gc"   # from the page's Yotpo loader script
YOTPO = "https://api-cdn.yotpo.com/v1/widget/{key}/products/{pid}/reviews.json"
BRANDS = {"fre": "FRE", "alp": "ALP", "zyn": "ZYN", "velo": "VELO", "on": "on!", "rogue": "Rogue",
          "zone": "ZONE", "clew": "CLEW", "lucy": "Lucy", "sesh": "Sesh"}
MG = re.compile(r"(\d{1,2}(?:\.\d)?)\s*mg", re.I)
TAG = re.compile(r"<[^>]+>")

def text(s): return html.unescape(TAG.sub(" ", s or "")).strip()

def product_urls(base):
    xml = get(f"{base}/media/sitemap_products.xml").text
    out = []
    for u in re.findall(r"<loc>([^<]+)</loc>", xml):
        m = re.match(r".*/us/([a-z]+)-", u)
        if "/us/" in u and m and m.group(1) in BRANDS:
            out.append((BRANDS[m.group(1)], u))
    return out

def product_name(h):
    m = re.search(r'<meta property="og:title" content="([^"]+)"', h) or re.search(r"<h1[^>]*>(.*?)</h1>", h, re.S)
    return text(m.group(1)).split("|")[0].strip() if m else None

def nicokick_reviews(url, h):
    # the main product's widget tag carries data-yotpo-url == this page and its data-yotpo-product-id
    for tag in re.findall(r"<div[^>]*data-yotpo-url=[^>]*>", h):
        if html.unescape(re.search(r'data-yotpo-url="([^"]+)"', tag).group(1)).rstrip("/") == url.rstrip("/"):
            pid = re.search(r'data-yotpo-product-id="(\d+)"', tag)
            if pid: break
    else:
        return None
    page, out = 1, []
    while True:
        js = get(YOTPO.format(key=NICOKICK_YOTPO_KEY, pid=pid.group(1)), params={"page": page, "per_page": 150}).json()["response"]
        origin = {k: v.get("product_name") for k, v in (js.get("grouping_data") or {}).items()}
        out += [{"review_id": str(r["id"]), "origin_product": origin.get(str(r["id"])), "stars": r.get("score"),
                 "date": (r.get("created_at") or "")[:10], "title": r.get("title"), "text": r.get("content")}
                for r in js.get("reviews", [])]
        if not js.get("reviews") or page * 150 >= js.get("pagination", {}).get("total", 0): return out
        page += 1

def northerner_reviews(url, h):
    out = []
    for blk in h.split('<div class="reviews-review">')[1:]:
        g = lambda cls: (re.search(rf'class="{cls}"[^>]*>(.*?)</div>', blk, re.S) or [None, ""])[1]
        stars = text(g("reviews-review-rating"))
        out.append({"stars": int(stars) if stars.isdigit() else None, "date": text(g("reviews-review-date")),
                    "title": None, "text": text(g("reviews-review-content"))})
    shown = re.search(r"Based on\s+([\d,]+)\s+reviews", h)
    if shown and int(shown.group(1).replace(",", "")) > len(out):
        print(f"  note: {url} shows {len(out)} of {shown.group(1)} reviews in HTML")
    return out

def mg_of(name):
    m = MG.search(str(name or ""))
    return float(m.group(1)) if m else None

def finalize(df):
    """Resolve pooled reviews to one row each with the strength actually reviewed (or blank)."""
    df["flavor"] = df.page_product.str.replace(r"\s*\d+(\.\d)?\s*mg\b", "", regex=True, case=False).str.strip()
    nk = df[df.site == "nicokick"].copy()
    nk["product"] = nk.origin_product.fillna(nk.page_product)   # no grouping entry => native to this page
    nk = nk.sort_values("origin_product", na_position="first").drop_duplicates("review_id")
    no = df[df.site == "northerner"].copy()
    key = ["flavor", "date", "stars", "text"]
    pages_per = no.groupby(key, dropna=False).page_product.transform("nunique")
    no["product"] = no.page_product.where(pages_per == 1)          # ambiguous => unknown strength
    no = no.drop_duplicates(key)
    no.loc[no["product"].isna(), "product"] = no.flavor
    out = pd.concat([nk, no], ignore_index=True)
    out["mg"] = out["product"].map(mg_of)
    cols = ["brand", "site", "product", "flavor", "mg", "stars", "date", "title", "text", "review_id", "url"]
    return out[[c for c in cols if c in out]]

def main():
    ap = argparse.ArgumentParser(); ap.add_argument("--brands", default="")
    a = ap.parse_args()
    keep = {b.strip() for b in a.brands.split(",") if b.strip()}
    rows = []
    for site, base in SITES.items():
        urls = [(b, u) for b, u in product_urls(base) if not keep or b in keep]
        print(f"{site}: {len(urls)} product pages")
        for brand, url in urls:
            try:
                h = get(url).text
                name = product_name(h)
                revs = nicokick_reviews(url, h) if site == "nicokick" else northerner_reviews(url, h)
            except Exception as e:
                print(f"  {url}: {e}")
                if "Bot challenge" in str(e): print(f"  stopping {site}: bot challenge"); break
                continue
            if revs is None:
                print(f"  {url}: no Yotpo product id found"); continue
            for r in revs:
                rows.append({"brand": brand, "site": site, "page_product": name, "url": url, **r})
    df = finalize(pd.DataFrame(rows))
    df.to_csv(out_path("haypp"), index=False)
    print(f"\n{len(df):,} reviews\n", df.groupby(["site", "brand"]).size().unstack(0).fillna(0).astype(int).to_string())

    df["quarter"] = pd.PeriodIndex(pd.to_datetime(df.date, errors="coerce"), freq="Q").astype(str)
    q = df.groupby(["quarter", "brand"]).size().unstack(fill_value=0)
    share = q.div(q.sum(axis=1), axis=0)
    share.insert(0, "total_reviews", q.sum(axis=1))
    share.to_csv(out_path("haypp", f"share_by_quarter_{TODAY}"))
    print("\nReview share by brand, last 8 quarters:\n", share.tail(8).round(3).to_string())
    for b in ["FRE", "ALP"]:
        d = df[(df.brand == b) & df.mg.notna()]
        if len(d):
            by = d.groupby("mg").size()
            for site, g in d.groupby("site"): print(f"  {b} {site}: {len(g):,} with mg, 12mg+ {(g.mg >= 12).mean():.1%}")
            print(f"\n{b}: {len(d):,} reviews; 12mg+ share {(d.mg >= 12).mean():.1%}; by mg {by.to_dict()}")

if __name__ == "__main__":
    main()
