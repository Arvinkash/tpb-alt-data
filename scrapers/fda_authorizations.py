"""
FDA nicotine-pouch authorizations: alert on new products added to FDA's authorized list.

Source: FDA's "Nicotine Pouch Products Authorized by the FDA" page (one table: manufacturer + product
columns). The broader marketing-orders page loads its tables via JavaScript, so it isn't scraped.
If FDA moves the page, update URL (search "Nicotine Pouch Products Authorized by the FDA").

Run:  python -m scrapers.fda_authorizations
Output: data/fda/<date>.csv (manufacturer, product, mg), data/fda/new_<date>.csv / removed_<date>.csv
"""
import io, re
import pandas as pd
from .common import get, out_path, DATA, TODAY

URL = "https://www.fda.gov/tobacco-products/market-and-distribute-tobacco-product/nicotine-pouch-products-authorized-fda"
WATCH = r"\bfre\b|\balp\b|turning point|tucker|drifters|swisher|rogue|zone|lucy"

def scrape():
    tables = pd.read_html(io.StringIO(get(URL).text), flavor="lxml")
    rows = []
    for t in tables:
        t = t.copy()
        # header row is sometimes inline (row 0 = "Manufacturer | Product | Product")
        if str(t.iloc[0, 0]).strip().lower() == "manufacturer":
            t = t.iloc[1:]
        t.iloc[:, 0] = t.iloc[:, 0].ffill()
        for _, r in t.iterrows():
            for prod in r.iloc[1:]:
                if pd.notna(prod) and str(prod).strip():
                    rows.append({"manufacturer": r.iloc[0], "product": str(prod).strip()})
    df = pd.DataFrame(rows).drop_duplicates()
    df["mg"] = df["product"].str.extract(r"(\d+(?:\.\d+)?)\s*mg nicotine|(\d+(?:\.\d+)?)\s*mg\b(?!.*mg)").bfill(axis=1).iloc[:, 0]
    return df

def main():
    df = scrape()
    if df.empty:
        raise SystemExit(f"No products parsed from {URL}; the page layout may have changed.")
    df.to_csv(out_path("fda"), index=False)
    print(f"{len(df)} authorized pouch products:")
    print(df.groupby("manufacturer").size().to_string())
    watch = df[df["product"].str.contains(WATCH, case=False) | df.manufacturer.str.contains(WATCH, case=False)]
    print(f"\nTPB / small-brand products on the list: {len(watch)}")
    if len(watch): print(watch.to_string(index=False))
    prev = sorted(p for p in (DATA / "fda").glob("20*.csv") if p.stem != TODAY)
    if prev:
        old = pd.read_csv(prev[-1], dtype=str)
        new = df[~df["product"].isin(old["product"])]
        gone = old[~old["product"].isin(df["product"])]
        new.to_csv(out_path("fda", f"new_{TODAY}"), index=False)
        gone.to_csv(out_path("fda", f"removed_{TODAY}"), index=False)
        print(f"\nSince {prev[-1].stem}: {len(new)} added, {len(gone)} removed")
        if len(new): print(new.to_string(index=False))

if __name__ == "__main__":
    main()
