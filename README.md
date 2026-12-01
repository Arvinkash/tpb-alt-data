# TPB alt-data scrapers

One script per source; every run writes dated CSVs under `data/<source>/` so changes over time
(store adds, review flow, new SKUs, new FDA rows) fall out of simple diffs.

## Setup
```bash
python -m venv .venv && source .venv/bin/activate      # Windows: .venv\Scripts\activate
pip install -r requirements.txt
cp .env.example .env                                     # add your keys
```

## Scripts
| Script | Cadence | Needs before first run |
|---|---|---|
| `census_imports` | monthly | **free Census key (required; keyless calls are now rejected)**; keep `data/reported_modern_oral.csv` updated |
| `fre_locator` | biweekly | nothing (decodes local.frepouch.com's zoom-5 map tiles; ~30 requests) |
| `alp_locator` | biweekly | `STOCKIST_TAG` in `.env` / Actions secret (Stockist search API, tag map_pqkj57y3; quadtree of ~1,900 searches, about 1 hour) |
| `locator_diff fre` / `alp` | biweekly | runs automatically on the two newest snapshots in `data/locator/<brand>/` |
| `haypp_reviews` | monthly | nothing (Nicokick via Yotpo v1 API with true per-strength attribution; Northerner HTML) |
| `wayback fre` / `alp` | once | presets for the locator endpoints; web.archive.org must be reachable |
| `shopify_feed` | weekly | nothing (adds an `is_pouch` flag to separate pouches from merch/rewards items) |
| `review_counts` | biweekly | run `shopify_feed` first; flavor pages are read from its latest snapshot |
| `per_variant_reviews` | monthly | nothing (FRE: Yotpo; ALP: Loox widget, ~2.5 h because Loox is slow; resumes from cache) |
| `jobs` | weekly | nothing (ClearCompany feed, tenant `tpbi`) |
| `trends` | monthly | run from a home/campus network; Google 429s cloud and CI IPs |
| `reddit_mentions` | weekly/monthly | free Reddit script app keys |
| `fda_authorizations` | monthly | nothing; reads FDA's *Nicotine Pouch Products Authorized* page |
| `sentiment <csv>` | ad hoc | Anthropic API key; CSV with `brand,text` |

Run any one: `python -m scrapers.census_imports`. Run a set by hand: `python run_all.py monthly`.

Not scripted on purpose:
- Haypp re-scrape: use the team's existing `haypp_reviews.py`.
- Delivery-app shelf checks (DoorDash/Gopuff/Instacart): their terms restrict scraping; sample by hand or with a
  browser agent and log in `data/manual/store_checks.csv`.
- Social follower counts and state flavor bans: log monthly in `data/manual/`.
- Indian export data (Volza/Eximpedia): paid; export CSVs to `data/exports_india/`.

## Status (2026-11-28)
Working: shopify_feed, review_counts, fda_authorizations, census_imports, fre_locator, per_variant_reviews (FRE),
jobs, haypp_reviews, trends (local only). ALP reviews come from loox.io, so alppouch.com is not requested,
wayback (archive.org unreachable from the cloud environment used for testing), sentiment/reddit (not set up).
`common.get` raises `BlockedError` if a site serves a bot-challenge page. Back off; don't bypass.
Haypp sites show a client-side soft age gate; scrapers only read what the server returns to all visitors.

## Running
All scrapes are run manually; nothing is scheduled.
- Locally: `python -m scrapers.<name>` for one source, or `python run_all.py weekly|biweekly|monthly|all` for a set.
- On GitHub (optional): Actions tab -> **scrape** -> **Run workflow**, choose a set. Needs the `CENSUS_API_KEY`
  repository secret; `trends` and `reddit_mentions` are skipped there. The run commits new data back to the repo.
The Cadence column in the table above is a suggested rhythm for manual runs, not a schedule.

## Ground rules
Check each site's terms and robots.txt, keep the polite delays in `common.py`, never log in or bypass
age gates, and don't store reviewer personal data.

## Packaging (alt data package)

`python -m scrapers.package_alt_data` writes `outputs/<date>/` (gitignored): a zip of everything in `data/` with a README manifest, `TPB_Alt_Data_Synthesis_<date>.xlsx`, `TPB_Alt_Data_Comparison_<date>.xlsx` (vs the most recent earlier package and the Nov 6, 2026 baseline in `reference/alt_data`) and `metrics.json` for the next run. Formulas are recalculated with LibreOffice (`tools/xlsx_recalc`); pass `--no-recalc` to skip that.

## Deck charts

`python -m scrapers.charts` rebuilds `charts/*.png` (1600x900) and `charts/sources.md` from the latest files in `data/` and the model in `reference/model` (read-only). Rerun after each scrape (e.g. the December Census month or locator rerun); titles are generated from the numbers, so reread them after a rerun.
