"""Label comments (emotion) and posts (content type) with the Mindaku API.

Run:  python3 scraper/label.py            # comments, then posts
      python3 scraper/label.py comments   # only comments
      python3 scraper/label.py posts      # only posts

Settings come from mindaku_setup.csv (api_url, model_name, backup_model) and
the key from .env (MINDAKU_API_KEY). Labels are cached in data/labels_*.jsonl
after every batch, so a rerun only sends what is not labeled yet.
Outputs: data/comments_labeled.csv, data/posts_labeled.csv
"""
import csv
import hashlib
import json
import sys
import time
from pathlib import Path

import pandas as pd
import requests

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"

EMOTIONS = ["joy", "excitement", "admiration", "longing", "fear", "anger", "sadness",
            "surprise", "skepticism", "neutral", "prompt_request", "spam_promo"]
CONTENT_TYPES = ["ai_art", "ai_jobs", "ai_news_hype", "ai_humor_memes",
                 "ai_tools_promo", "ai_ethics_fear", "other"]

COMMENT_PROMPT = f"""You label Instagram comments on AI-related posts by the main emotion the commenter expresses.
Pick exactly one emotion from: {", ".join(EMOTIONS)}.
Definitions:
- joy: amusement, happiness, laughter.
- excitement: eagerness, hype, can't wait.
- admiration: praise of the work or creator ("so beautiful", "amazing", hearts).
- longing: wishing the scene were real, wanting to be there or have it ("I wish this was reality", "take me there").
- fear: worry or anxiety, including about AI replacing people or jobs.
- anger: hostility, outrage, insults.
- sadness: grief, disappointment, nostalgia that hurts.
- surprise: shock or disbelief without a clear positive or negative tone.
- skepticism: doubt, criticism of AI, "this is fake", "AI slop", distrust.
- neutral: factual questions, statements or tags with no emotion.
- prompt_request: asking for the prompt, tool or settings used, or asking the account to generate something ("Prompt", "what app?", "make one of my cat").
- spam_promo: self promotion, giveaways, promo or discount requests, follow for follow, links.
Emojis carry emotion: map them by context (for example 😍 admiration, 😂 joy, 😱 fear, 😡 anger, 😭 sadness or strong admiration).
Comments may be in any language. Also give the ISO 639-1 language code ("emoji" if only emojis) and a confidence from 0 to 1.
Return only JSON: {{"labels":[{{"id":"...","emotion":"...","language":"..","confidence":0.0}}]}} with exactly one entry per input id."""

POST_PROMPT = f"""You label Instagram posts found under AI hashtags by content type, using the caption and hashtags.
Pick exactly one type from: {", ".join(CONTENT_TYPES)}.
Definitions:
- ai_art: AI-generated images or video shown as art, aesthetics or scenery.
- ai_jobs: AI and work, careers, layoffs, replacing people, future of work.
- ai_news_hype: news, launches, model releases, predictions, AI progress hype.
- ai_humor_memes: jokes, memes, skits about AI.
- ai_tools_promo: tutorials, tool recommendations, prompts for sale, courses, product promotion.
- ai_ethics_fear: ethics, copyright, deepfakes, safety, AI risk, regulation.
- other: none of the above.
Also give a confidence from 0 to 1.
Return only JSON: {{"labels":[{{"id":"...","content_type":"...","confidence":0.0}}]}} with exactly one entry per input id."""


def load_settings():
    cfg = {r["field"]: r["value"].strip() for r in csv.DictReader(open(ROOT / "mindaku_setup.csv"))}
    key = next((l.split("=", 1)[1].strip() for l in open(ROOT / ".env")
                if l.startswith("MINDAKU_API_KEY=")), "")
    if not key:
        sys.exit("No key in .env (MINDAKU_API_KEY=...).")
    models = [m for m in (cfg.get("model_name"), cfg.get("backup_model")) if m]
    return cfg["api_url"].rstrip("/") + "/v1/chat/completions", key, models


def call(url, key, model, system, items, timeout=180):
    r = requests.post(url, headers={"Authorization": f"Bearer {key}"}, timeout=timeout, json={
        "model": model, "temperature": 0,
        "response_format": {"type": "json_object"},
        "messages": [{"role": "system", "content": system},
                     {"role": "user", "content": json.dumps(items, ensure_ascii=False)}]})
    r.raise_for_status()
    body = r.json()
    return json.loads(body["choices"][0]["message"]["content"])["labels"], body.get("usage", {})


def label_batch(url, key, models, system, items, field, allowed):
    """Try each model up to twice; accept only complete, valid answers."""
    want = {it["id"] for it in items}
    last_err = None
    for model in models:
        for attempt in range(2):
            try:
                labels, usage = call(url, key, model, system, items)
                got = {str(l["id"]): l for l in labels if l.get(field) in allowed}
                if want <= set(got):
                    return [dict(got[i], id=i, model=model) for i in want], usage
                last_err = f"{model}: {len(want - set(got))} missing or invalid"
            except Exception as e:  # network, HTTP, JSON
                last_err = f"{model}: {e}"
            time.sleep(3 * (attempt + 1))
    raise RuntimeError(last_err)


def run(kind, df, text_col, system, field, allowed, batch_size):
    url, key, models = load_settings()
    cache = DATA / f"labels_{kind}.jsonl"
    done = {}
    if cache.exists():
        for l in cache.open():
            if l.strip():
                rec = json.loads(l)
                done[rec["id"]] = rec
    todo = df[~df.label_id.isin(done)]
    print(f"{kind}: {len(df)} total, {len(done)} cached, {len(todo)} to label with {models}")
    tokens, t0, failed = 0, time.time(), 0
    for start in range(0, len(todo), batch_size):
        chunk = todo.iloc[start:start + batch_size]
        items = [{"id": i, "text": str(t)[:1500]} for i, t in zip(chunk.label_id, chunk[text_col])]
        try:
            labels, usage = label_batch(url, key, models, system, items, field, allowed)
        except RuntimeError as e:
            failed += len(items)
            print(f"  batch {start // batch_size + 1} failed: {e}")
            continue
        with cache.open("a") as f:
            for l in labels:
                f.write(json.dumps(l, ensure_ascii=False) + "\n")
                done[l["id"]] = l
        tokens += usage.get("total_tokens", 0)
        n = min(start + batch_size, len(todo))
        print(f"  {n}/{len(todo)} labeled, {tokens:,} tokens, {time.time() - t0:.0f}s")
    lab = pd.DataFrame(done.values()).drop_duplicates("id", keep="last").set_index("id")
    out = df.join(lab.drop(columns=[c for c in lab.columns if c in df.columns]), on="label_id")
    out.to_csv(DATA / f"{kind}_labeled.csv", index=False)
    print(f"{kind}: saved data/{kind}_labeled.csv ({out[field].notna().sum()} labeled, {failed} failed this run)")
    return out


def comment_id(row):
    raw = f"{row.post_url}|{row.author}|{row.rel_time}|{row.text}"
    return hashlib.sha1(raw.encode()).hexdigest()[:12]


def label_comments():
    C = pd.read_csv(DATA / "comments.csv")
    C["text"] = C.text.fillna("")
    C["label_id"] = C.apply(comment_id, axis=1)
    send = C[C.comment_type.isin(["text", "emoji_only"])]
    out = run("comments", send, "text", COMMENT_PROMPT, "emotion", EMOTIONS, batch_size=20)
    # mention-only and empty comments stay in the file, unlabeled by design
    rest = C[~C.label_id.isin(send.label_id)]
    full = pd.concat([out, rest], ignore_index=True)
    full.to_csv(DATA / "comments_labeled.csv", index=False)
    print(full.emotion.value_counts().to_string())


def label_posts():
    P = pd.read_csv(DATA / "posts.csv")
    P["label_id"] = P.shortcode
    P["caption"] = P.caption.fillna("")
    out = run("posts", P, "caption", POST_PROMPT, "content_type", CONTENT_TYPES, batch_size=10)
    print(out.content_type.value_counts().to_string())


if __name__ == "__main__":
    what = sys.argv[1] if len(sys.argv) > 1 else "all"
    if what in ("all", "comments"):
        label_comments()
    if what in ("all", "posts"):
        label_posts()
