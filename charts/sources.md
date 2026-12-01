# Chart sources

Built by `python -m scrapers.charts` from data/ and reference/model (read-only). One line per chart: data source, date range, method.

- **01_census_nowcast_vs_reported.png** — Census HTS 2404.91 India imports 1Q25-3Q26 (census_imports.py) + reported Modern Oral net sales + data/census/nowcast_log.csv + model Revenue Build row 98; cans at 12.5 g, $3.00/can
- **02_stores_vs_net_sales.png** — Model Revenue Build rows 48+81 (Nielsen stores) vs row 98 (Modern Oral net sales), 4Q24-3Q26; OLS on levels and on QoQ differences; 3Q26 stores model-estimated
- **03_alp_reviews_vs_net_sales.png** — Loox ALP reviews (per_variant 2026-11-29) cumulative by quarter end vs model Revenue Build row 60 ALP net sales, 4Q24-3Q26; OLS on levels
- **04_validation_vs_management.png** — Locator Nov 6 ALP count vs IR ~30,000; Census 3Q26 (CIF+duty)/cans vs IR ~$1.40 and model ~$1.30 (Margin Build rows 27/39)
- **05_landed_cost_per_can.png** — Census HTS 2404.91 India (CIF+duty)/cans by quarter 1Q25-3Q26 vs model ~$1.30, IR ~$1.40, Louisville $0.70-0.80 (Margin Build rows 27/39)
- **06_store_path_vs_ceiling.png** — Saturation model national ceiling and today's outlets carrying (÷1.2 to Nielsen basis) vs model Revenue Build rows 81/48 FY30E
- **07_chain_whitespace.png** — Outlet universe chain field + locator flags (whitespace/chain_whitespace.csv); whitespace = FRE-listed outlets without ALP; top 10
- **08_alp_store_growth_and_net_new.png** — ALP locator readings Mar-Jun 2026 (model), Nov 6 file, 2026-11-28 scrape; net new = new keys >100 m from Nov 6 stores minus drops (changes_vs_baseline.py)
- **09_strength_mix.png** — per_variant_reviews.py (2026-11-29) strength of variant purchased; haypp_reviews.py Nicokick FRE; 12mg+ share overall and by quarter 2Q26+
- **10_sentiment.png** — sentiment.py v2 Haypp-only scorecard (2026-11-29): net sentiment and theme scores by brand
- **11_alp_flavor_ratings.png** — Loox ALP reviews (2026-11-29): share of 1-2 star reviews by flavor page (n >= 50)
- **12_review_flow.png** — Page review counts at model date, Nov 6 and 2026-11-28; (count change) / days by ALP core, ALP Drifters, FRE
