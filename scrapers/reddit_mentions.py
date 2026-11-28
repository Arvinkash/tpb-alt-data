"""
Reddit mentions of FRE / ALP / Tucker in pouch subreddits (official API via praw).
Needs REDDIT_CLIENT_ID / SECRET / USER_AGENT in .env (free 'script' app).

Run:  python -m scrapers.reddit_mentions
Output: data/reddit/<date>.csv (post/comment text, score, date, matched terms)
Feed the text into sentiment.py.
"""
import os, re
import pandas as pd
import praw
from .common import out_path

SUBS = ["NicotinePouch", "Zyn", "snus"]
TERMS = {"FRE": r"\bfre\b", "ALP": r"\balp\b", "Tucker": r"tucker", "ZYN Ultra": r"zyn ultra"}
QUERY = 'FRE OR ALP OR "ALP pouches" OR Tucker'

def main():
    r = praw.Reddit(client_id=os.environ["REDDIT_CLIENT_ID"], client_secret=os.environ["REDDIT_CLIENT_SECRET"],
                    user_agent=os.environ["REDDIT_USER_AGENT"])
    rows = []
    for sub in SUBS:
        for post in r.subreddit(sub).search(QUERY, sort="new", time_filter="month", limit=200):
            texts = [("post", post.title + " " + (post.selftext or ""), post.score, post.created_utc)]
            post.comments.replace_more(limit=0)
            texts += [("comment", c.body, c.score, c.created_utc) for c in post.comments.list()[:100]]
            for kind, t, score, ts in texts:
                hits = [k for k, p in TERMS.items() if re.search(p, t, re.I)]
                if hits:
                    rows.append({"sub": sub, "kind": kind, "text": t[:2000], "score": score,
                                 "date": pd.to_datetime(ts, unit="s"), "terms": ";".join(hits),
                                 "post_id": post.id})
    df = pd.DataFrame(rows).drop_duplicates(subset=["text"])
    df.to_csv(out_path("reddit"), index=False)
    print(df.groupby("terms").size().sort_values(ascending=False).head(10))

if __name__ == "__main__":
    main()
