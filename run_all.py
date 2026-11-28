"""Run the scheduled scrapers. Each runs independently; one failure doesn't stop the rest.
   python run_all.py weekly | biweekly | monthly | all
   SKIP_MODULES="scrapers.trends,scrapers.reddit_mentions" skips modules (used by GitHub Actions)."""
import os, subprocess, sys

SCHEDULE = {
    "weekly":   ["scrapers.shopify_feed", "scrapers.jobs"],
    "biweekly": ["scrapers.review_counts", "scrapers.fre_locator", "scrapers.alp_locator",
                 "scrapers.locator_diff fre", "scrapers.locator_diff alp"],
    "monthly":  ["scrapers.census_imports", "scrapers.fda_authorizations", "scrapers.trends",
                 "scrapers.reddit_mentions", "scrapers.haypp_reviews"],
}
which = sys.argv[1] if len(sys.argv) > 1 else "weekly"
skip = {m.strip() for m in os.getenv("SKIP_MODULES", "").split(",") if m.strip()}
mods = [m for w in (SCHEDULE if which == "all" else [which]) for m in SCHEDULE[w]]
failed = []
for mod in mods:
    if mod.split()[0] in skip:
        print(f"\n===== {mod} (skipped) ====="); continue
    print(f"\n===== {mod} =====")
    if subprocess.run([sys.executable, "-m", *mod.split()]).returncode != 0:
        failed.append(mod)
print("\nFailed:", failed or "none")
sys.exit(1 if failed else 0)
