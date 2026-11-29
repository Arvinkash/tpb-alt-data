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

Run any one: `python -m scrapers.census_imports`. Run a schedule: `python run_all.py monthly`.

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

## Automation
Push to a private GitHub repo, add keys as repository secrets, and `.github/workflows/scrape.yml`
runs the weekly/biweekly/monthly sets and commits the data. `trends` and `reddit_mentions` are skipped on Actions (`SKIP_MODULES`); run trends locally. Manual runs (`workflow_dispatch`) default to `all` sets.

## Ground rules
Check each site's terms and robots.txt, keep the polite delays in `common.py`, never log in or bypass
age gates, and don't store reviewer personal data.
