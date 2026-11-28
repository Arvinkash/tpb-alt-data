"""
Cross-brand sentiment scoring with the Claude API (one consistent rubric for every brand).

Input: any CSV with columns 'brand' and 'text' (Haypp reviews, brand-site reviews, Reddit output).
Run:   python -m scrapers.sentiment path/to/reviews.csv [--sample 300]
Output: data/sentiment/scored_<date>.csv and data/sentiment/scorecard_<date>.csv

Hand-check ~50 scored rows before citing results.
"""
import argparse, json, os, time
import pandas as pd
import anthropic
from .common import out_path, TODAY

MODEL = "claude-sonnet-5-5"
THEMES = ["strength", "moisture", "flavor", "flavor_duration", "value", "quality", "comfort", "availability"]
PROMPT = """Score this nicotine pouch review. Return ONLY JSON, no other text:
{{"sentiment": <number from -1 (very negative) to 1 (very positive)>,
 "themes": {{<for each theme the review mentions, among {themes}: a score from -1 to 1>}}}}

Review: \"\"\"{text}\"\"\""""

def score(client, text):
    msg = client.messages.create(model=MODEL, max_tokens=300,
                                 messages=[{"role": "user", "content": PROMPT.format(themes=THEMES, text=text[:3000])}])
    raw = msg.content[0].text.strip().strip("`").removeprefix("json").strip()
    return json.loads(raw)

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("csv")
    ap.add_argument("--sample", type=int, default=0, help="rows per brand (0 = all)")
    a = ap.parse_args()
    df = pd.read_csv(a.csv).dropna(subset=["brand", "text"])
    if a.sample:
        df = df.groupby("brand", group_keys=False).apply(lambda g: g.sample(min(len(g), a.sample), random_state=1))
    client = anthropic.Anthropic(api_key=os.environ["ANTHROPIC_API_KEY"])
    out = []
    for i, r in df.iterrows():
        try:
            s = score(client, str(r.text))
            row = {"brand": r.brand, "text": r.text, "sentiment": s.get("sentiment")}
            row.update({f"t_{k}": v for k, v in s.get("themes", {}).items()})
            out.append(row)
        except Exception as e:
            out.append({"brand": r.brand, "text": r.text, "error": str(e)})
        time.sleep(0.2)
    sc = pd.DataFrame(out)
    sc.to_csv(out_path("sentiment", f"scored_{TODAY}"), index=False)
    agg = {"sentiment": "mean"}
    agg.update({c: "mean" for c in sc.columns if c.startswith("t_")})
    card = sc.groupby("brand").agg(agg)
    card.insert(0, "n", sc.groupby("brand").size())
    for c in [c for c in sc.columns if c.startswith("t_")]:
        card[c.replace("t_", "mention_rate_")] = sc.groupby("brand")[c].apply(lambda s: s.notna().mean())
    card.round(3).to_csv(out_path("sentiment", f"scorecard_{TODAY}"))
    print(card.round(2).to_string())

if __name__ == "__main__":
    main()
