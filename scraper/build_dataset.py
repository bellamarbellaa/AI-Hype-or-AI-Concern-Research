"""Turn data/raw_posts.jsonl (+ data/followers.json) into analysis tables.

Outputs in data/:
  posts.csv            one row per post
  comments.csv         one row per scraped top-level comment
  review_sample.csv    5 random posts to check by hand against the browser
Run: python3 scraper/build_dataset.py
"""
import json
import sys
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
from ig_parse import parse_post, to_number  # noqa: E402

DATA = Path(__file__).resolve().parent.parent / "data"


def main():
    raws = [json.loads(l) for l in (DATA / "raw_posts.jsonl").open() if l.strip()]
    posts, comments = [], []
    for r in raws:
        p, cs = parse_post(r)
        posts.append(p)
        comments.extend(cs)
    P = pd.DataFrame(posts).drop_duplicates("url")
    C = pd.DataFrame(comments)

    fpath = DATA / "followers.json"
    if fpath.exists():
        fol = json.loads(fpath.read_text())
        def followers(u):
            f = fol.get(u) or {}
            return to_number(f.get("followers_exact") or f.get("followers_text"))
        P["followers"] = P.username.map(followers)
        P["engagement_rate"] = (P.likes.fillna(0) + P.comments.fillna(0)) / P.followers
    P.to_csv(DATA / "posts.csv", index=False)
    if not C.empty:
        C = C[~C.is_poster]
        C.to_csv(DATA / "comments.csv", index=False)
    P.sample(min(5, len(P)), random_state=1)[
        ["url", "username", "likes", "comments", "reposts", "shares", "date", "format", "metrics_source"]
    ].to_csv(DATA / "review_sample.csv", index=False)

    print(f"posts: {len(P)}  comments: {len(C)}")
    print(f"  metrics from page: {(P.metrics_source=="dom").sum()}  inferred: {P.metrics_inferred.sum()}  hidden likes: {P.likes_hidden.sum()}")
    print(f"  dates: {P.date.notna().sum()}  formats: {P.format.value_counts().to_dict()}")
    if "followers" in P:
        print(f"  followers found: {P.followers.notna().sum()}")
    if not C.empty:
        print(f"  comment types: {C.comment_type.value_counts().to_dict()}")
    print("Check data/review_sample.csv against the browser.")


if __name__ == "__main__":
    main()
