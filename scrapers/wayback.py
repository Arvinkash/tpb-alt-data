"""
Wayback Machine history for the store locators (and any other URL).

Lists archived captures via the CDX API (one per URL per month), saves the raw archived bytes to
data/wayback/<label>/<YYYYMM>/<url-slug>.<ext>, then (for presets) parses them into
data/wayback/locator_history.csv.

Presets (Task 1 endpoints):
  fre  local.frepouch.com/assets/maps/layers/original/5/   (zoom-5 vector tiles, prefix match)
  alp  stockist.co/api/v1/map_pqkj57y3/                     (prefix; any archived Stockist responses)

Run:  python -m scrapers.wayback fre
      python -m scrapers.wayback alp
      python -m scrapers.wayback <label> <url> [--prefix]   (any other URL; saved, not parsed)
"""
import os, re, sys
import pandas as pd
from .common import get, DATA

CDX = "https://web.archive.org/cdx/search/cdx"
PRESETS = {"fre": ("local.frepouch.com/assets/maps/layers/original/5/", True),
           "alp": ("stockist.co/api/v1/{tag}/", True)}

def slug(u):
    return re.sub(r"[^A-Za-z0-9]+", "_", u.split("://")[-1])[-120:]

def captures(url, prefix):
    params = {"url": url, "output": "json", "filter": "statuscode:200", "collapse": "timestamp:6"}
    if prefix:  # one capture per URL per month
        params.update({"matchType": "prefix", "collapse": ["urlkey", "timestamp:6"]})
    rows = get(CDX, params=params, timeout=120).json()
    return pd.DataFrame(rows[1:], columns=rows[0]) if len(rows) > 1 else pd.DataFrame()

def download(label, caps):
    out = DATA / "wayback" / label
    for _, c in caps.iterrows():
        d = out / c.timestamp[:6]; d.mkdir(parents=True, exist_ok=True)
        ext = "pbf" if c.original.endswith(".pbf") else "json" if "json" in c.mimetype else "html"
        f = d / f"{slug(c.original)}.{ext}"
        if f.exists(): continue
        # 'id_' returns the original bytes without the Wayback toolbar
        f.write_bytes(get(f"https://web.archive.org/web/{c.timestamp}id_/{c.original}", pause=2, timeout=120).content)
    return out

def parse_fre(month_dir):
    from .fre_locator import parse_tile
    rows = []
    for f in month_dir.glob("*.pbf"):
        try: rows += parse_tile(f.read_bytes())
        except Exception as e: print(f"  skip {f.name}: {e}")
    return pd.DataFrame(rows).drop_duplicates("location_id") if rows else pd.DataFrame()

def parse_alp(month_dir):
    import json
    rows = []   # archived search responses each hold <=100 nearest stores; union them per month
    for f in month_dir.glob("*.json"):
        try: js = json.loads(f.read_text())
        except ValueError: continue
        rows += js if isinstance(js, list) else js.get("locations", [])
    return pd.DataFrame(rows).drop_duplicates("id") if rows else pd.DataFrame()

def main():
    label = sys.argv[1]
    if label in PRESETS and len(sys.argv) == 2:
        url, prefix = PRESETS[label]
        if "{tag}" in url:
            tag = os.getenv("STOCKIST_TAG") or "map_pqkj57y3"
            url = url.format(tag=tag)
    else:
        url, prefix = sys.argv[2], "--prefix" in sys.argv
    caps = captures(url, prefix)
    if caps.empty:
        raise SystemExit(f"No captures found for {url}.")
    print(f"{len(caps)} captures across {caps.timestamp.str[:6].nunique()} months "
          f"({caps.timestamp.min()[:8]} to {caps.timestamp.max()[:8]})")
    out = download(label, caps)
    caps.to_csv(out / "captures.csv", index=False)
    if label not in PRESETS: return
    parse = parse_fre if label == "fre" else parse_alp
    hist = []
    for d in sorted(p for p in out.iterdir() if p.is_dir()):
        df = parse(d)
        n_tiles = len(list(d.glob("*.pbf"))) if label == "fre" else None
        row = {"brand": label.upper(), "month": f"{d.name[:4]}-{d.name[4:]}", "stores": len(df)}
        if label == "fre":
            row["in_stock"] = int((df.in_stock == "Y").sum()) if len(df) else 0
            row["tiles_captured"] = n_tiles   # partial months (few tiles) undercount; compare with ~29 today
        hist.append(row)
    hp = DATA / "wayback" / "locator_history.csv"
    old = pd.read_csv(hp) if hp.exists() else pd.DataFrame()
    h = pd.concat([old[old.brand != label.upper()] if len(old) else old, pd.DataFrame(hist)], ignore_index=True)
    h.to_csv(hp, index=False)
    print(h[h.brand == label.upper()].to_string(index=False))

if __name__ == "__main__":
    main()
