"""
Cross-brand sentiment scoring with the Claude API (one consistent rubric for every brand).

Input: any CSV with columns 'brand' and 'text' (optional 'source').
Run:   python -m scrapers.sentiment path/to/reviews.csv [--sample 300] [--brands FRE,ALP] [--max-usd 8]
Output: data/sentiment/scored_<date>.csv, data/sentiment/scorecard_<date>.csv
Model: Claude Sonnet 5.5 with thinking off ({"type": "between_tools"}) - a short classification; spend is tracked from
response.usage at $2 / $10 per million input / output tokens and the run stops before --max-usd is exceeded.
Hand-check ~50 scored rows before citing results.
"""
import argparse, json, os, threading
from concurrent.futures import ThreadPoolExecutor, as_completed
import pandas as pd
import anthropic
from .common import out_path, TODAY

MODEL = "claude-sonnet-5-5"
PRICE_IN, PRICE_OUT = 2.00 / 1e6, 10.00 / 1e6
THEMES = ["strength", "moisture", "flavor", "flavor_duration", "value", "quality", "comfort", "availability"]
PROMPT = """Score this nicotine pouch review. Return ONLY JSON, no other text:
{{"sentiment": <number from -1 (very negative) to 1 (very positive)>,
 "themes": {{<for each theme the review mentions, among {themes}: a score from -1 to 1>}}}}

Review: \"\"\"{text}\"\"\""""

# v2: brand-only sentiment. Retailer / shipping comments are neutral and excluded from themes.
PROMPT_V2 = """Score this nicotine pouch review for sentiment about the BRAND and PRODUCT only.
Comments about the retailer or shipping are NOT about the brand: delivery speed, shipping, packaging of the order,
customer service, the store's prices, discounts or deals, and whether the retailer had it in stock. Treat them as
neutral (0) for overall sentiment and do not score them under any theme. If the review is only about the retailer or
shipping, return sentiment 0, retailer_only true, and no themes.
Theme meanings: value = the product's value for money as a brand attribute (not this store's prices or deals);
availability = how easy the brand is to find in general (not this retailer's stock).
Return ONLY JSON, no other text:
{{"sentiment": <number from -1 (very negative) to 1 (very positive)>, "retailer_only": <true|false>,
 "themes": {{<for each theme the review mentions, among {themes}: a score from -1 to 1>}}}}

Review: \"\"\"{text}\"\"\""""

class Budget:
    def __init__(self, cap): self.cap, self.spent, self.lock = cap, 0.0, threading.Lock()
    def add(self, usage):
        with self.lock:
            self.spent += usage.input_tokens * PRICE_IN + usage.output_tokens * PRICE_OUT
            return self.spent
    def exhausted(self, reserve=0.01):
        with self.lock: return self.spent + reserve >= self.cap

def score(client, text, budget, prompt=PROMPT):
    msg = client.messages.create(model=MODEL, max_tokens=300, thinking={"type": "between_tools"},
                                 messages=[{"role": "user", "content": prompt.format(themes=THEMES, text=text[:3000])}])
    budget.add(msg.usage)
    if msg.stop_reason == "refusal":
        raise RuntimeError(f"refusal: {getattr(msg.stop_details, 'category', None)}")
    raw = next((b.text for b in msg.content if b.type == "text"), "").strip().strip("`").removeprefix("json").strip()
    return json.loads(raw)

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("csv")
    ap.add_argument("--sample", type=int, default=0, help="rows per brand (0 = all)")
    ap.add_argument("--brands", default="", help="comma-separated brand filter")
    ap.add_argument("--min-reviews", type=int, default=50, help="skip brands with fewer reviews")
    ap.add_argument("--max-usd", type=float, default=8.0, help="hard spend cap")
    ap.add_argument("--workers", type=int, default=8)
    ap.add_argument("--rules", choices=["v1", "v2"], default="v1", help="v2 = retailer/shipping comments neutral")
    ap.add_argument("--tag", default="", help="suffix for output file names")
    ap.add_argument("--first", default="", help="comma-separated brands to score first (so a budget stop spares them)")
    a = ap.parse_args()
    df = pd.read_csv(a.csv).dropna(subset=["brand", "text"])
    if a.brands: df = df[df.brand.isin(a.brands.split(","))]
    n = df.brand.value_counts(); skipped = n[n < a.min_reviews]
    if len(skipped): print("Skipped (too few reviews):", skipped.to_dict())
    df = df[df.brand.isin(n[n >= a.min_reviews].index)]
    if a.sample:
        df = pd.concat([g.sample(min(len(g), a.sample), random_state=1) for _, g in df.groupby("brand")])
    if a.first:
        df = df.assign(_o=(~df.brand.isin(a.first.split(","))).astype(int)).sort_values("_o", kind="stable").drop(columns="_o")
    prompt = PROMPT_V2 if a.rules == "v2" else PROMPT
    tag = f"_{a.tag}" if a.tag else ""
    est = len(df) * ((330 if a.rules == "v1" else 430) * PRICE_IN + 75 * PRICE_OUT)
    print(f"Scoring {len(df)} reviews; estimated cost ${est:.2f}; hard cap ${a.max_usd:.2f}")
    client = anthropic.Anthropic(api_key=os.environ["ANTHROPIC_API_KEY"], max_retries=4)
    budget = Budget(a.max_usd); out = []
    def work(r):
        r = r.to_dict()
        r.setdefault("source", None)
        if budget.exhausted(): return {"brand": r["brand"], "text": r["text"], "source": r["source"], "error": "budget cap reached"}
        try:
            s = score(client, str(r["text"]), budget, prompt)
            row = {"brand": r["brand"], "text": r["text"], "source": r["source"], "sentiment": s.get("sentiment")}
            if a.rules == "v2": row["retailer_only"] = bool(s.get("retailer_only"))
            row.update({f"t_{k}": v for k, v in (s.get("themes") or {}).items() if k in THEMES})
            return row
        except anthropic.AuthenticationError:
            raise
        except Exception as e:  # keep the row and the spend record; never lose a paid result to a local bug
            return {"brand": r["brand"], "text": r["text"], "source": r["source"], "error": str(e)[:200]}
    with ThreadPoolExecutor(a.workers) as ex:
        futs = [ex.submit(work, r) for _, r in df.iterrows()]
        for i, f in enumerate(as_completed(futs), 1):
            out.append(f.result())
            if i % 200 == 0: print(f"  {i}/{len(df)} scored, ${budget.spent:.2f} spent")
    sc = pd.DataFrame(out)
    sc.to_csv(out_path("sentiment", f"scored_{TODAY}{tag}"), index=False)
    ok = sc[sc.sentiment.notna()] if "sentiment" in sc else sc.iloc[0:0]
    tcols = [f"t_{t}" for t in THEMES if f"t_{t}" in ok]
    card = ok.groupby("brand").agg(n=("sentiment", "size"), net_sentiment=("sentiment", "mean"),
                                   pct_positive=("sentiment", lambda s: (s > 0.2).mean()),
                                   pct_negative=("sentiment", lambda s: (s < -0.2).mean()))
    if "retailer_only" in ok:
        card["retailer_only_share"] = ok.groupby("brand").retailer_only.mean()
    for c in tcols:
        t = c[2:]
        card[f"{t}_score"] = ok.groupby("brand")[c].mean()
        card[f"{t}_mention_rate"] = ok.groupby("brand")[c].apply(lambda s: s.notna().mean())
    card.round(3).to_csv(out_path("sentiment", f"scorecard_{TODAY}{tag}"))
    errs = int(sc["error"].notna().sum()) if "error" in sc else 0
    print(f"\nDone: {len(ok)} scored, {errs} errors, spend ${budget.spent:.2f} (from API usage)")
    pd.set_option("display.width", 250)
    print(card.round(2).to_string())

if __name__ == "__main__":
    main()
