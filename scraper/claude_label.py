"""Labeling without the Mindaku API: Claude labels the items by hand-off.

Same categories, definitions and label ids as label.py, and the labels go into
the same cache files (data/labels_*.jsonl) with model = "claude-opus-5-5".

  python3 scraper/claude_label.py export   # write unlabeled items to data/to_label/
  python3 scraper/claude_label.py merge    # build *_labeled.csv from the caches (no API calls)
"""
import json
import sys
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent))
from label import CONTENT_TYPES, DATA, EMOTIONS, comment_id  # noqa: E402

OUT = DATA / "to_label"
CHUNK = 150


def cached(kind):
    p = DATA / f"labels_{kind}.jsonl"
    done = {}
    if p.exists():
        for l in p.open():
            if l.strip():
                r = json.loads(l)
                done[r["id"]] = r
    return done


def comments_frame():
    C = pd.read_csv(DATA / "comments.csv")
    C["text"] = C.text.fillna("")
    C["label_id"] = C.apply(comment_id, axis=1)
    return C


def posts_frame():
    P = pd.read_csv(DATA / "posts.csv")
    P["label_id"] = P.shortcode
    P["caption"] = P.caption.fillna("")
    return P


def export():
    OUT.mkdir(exist_ok=True)
    for f in OUT.glob("*.jsonl"):
        f.unlink()
    C = comments_frame()
    send = C[C.comment_type.isin(["text", "emoji_only"])]
    todo = send[~send.label_id.isin(cached("comments"))]
    for k, s in enumerate(range(0, len(todo), CHUNK), 1):
        with (OUT / f"comments_{k:03d}.jsonl").open("w") as f:
            for i, t in zip(todo.label_id[s:s + CHUNK], todo.text[s:s + CHUNK]):
                f.write(json.dumps({"id": i, "text": str(t)[:500]}, ensure_ascii=False) + "\n")
    P = posts_frame()
    ptodo = P[~P.label_id.isin(cached("posts"))]
    with (OUT / "posts_001.jsonl").open("w") as f:
        for i, t, tag in zip(ptodo.label_id, ptodo.caption, ptodo.hashtag):
            f.write(json.dumps({"id": i, "hashtag": tag, "text": str(t)[:1200]}, ensure_ascii=False) + "\n")
    print(f"comments to label: {len(todo)} in {-(-len(todo) // CHUNK)} files; posts to label: {len(ptodo)}")


def check(kind, field, allowed):
    bad = [r for r in cached(kind).values() if r.get(field) not in allowed]
    if bad:
        sys.exit(f"{len(bad)} invalid {kind} labels, e.g. {bad[0]}")


def merge():
    check("comments", "emotion", EMOTIONS)
    check("posts", "content_type", CONTENT_TYPES)
    for kind, df, keep in (("comments", comments_frame(), ["text", "emoji_only"]), ("posts", posts_frame(), None)):
        lab = pd.DataFrame(cached(kind).values()).set_index("id")
        out = df.join(lab.drop(columns=[c for c in lab.columns if c in df.columns]), on="label_id")
        if keep is not None:  # mention-only and empty comments stay unlabeled by design
            out.loc[~out.comment_type.isin(keep), ["emotion", "language", "confidence", "model"]] = None
        out.to_csv(DATA / f"{kind}_labeled.csv", index=False)
        field = "emotion" if kind == "comments" else "content_type"
        print(f"{kind}: {len(out)} rows, {out[field].notna().sum()} labeled")
        print(out.groupby("model")[field].count().to_string())
        print(out[field].value_counts().to_string())


MODEL = "claude-opus-5-5"


def apply(chunk, labels):
    """labels: one line per item, '<n> <label> [<lang>] <conf>', n = 1-based line in chunk."""
    chunk, labels = Path(chunk), Path(labels)
    kind = "posts" if chunk.name.startswith("posts") else "comments"
    ids = [json.loads(l)["id"] for l in chunk.open() if l.strip()]
    field, allowed = ("content_type", CONTENT_TYPES) if kind == "posts" else ("emotion", EMOTIONS)
    recs = {}
    auto = chunk.with_suffix(".auto")
    lines = (auto.read_text().split("\n") if auto.exists() else []) + labels.read_text().split("\n")
    for line in lines:
        p = line.split()
        if not p:
            continue
        n, lab = int(p[0]), p[1]
        if lab not in allowed:
            sys.exit(f"line {n}: bad label {lab}")
        r = {"id": ids[n - 1], field: lab, "confidence": float(p[-1]), "model": MODEL}
        if kind == "comments":
            r["language"] = p[2]
        recs[n] = r
    missing = set(range(1, len(ids) + 1)) - set(recs)
    if missing:
        sys.exit(f"{chunk.name}: missing items {sorted(missing)[:10]}")
    with (DATA / f"labels_{kind}.jsonl").open("a") as f:
        for n in sorted(recs):
            f.write(json.dumps(recs[n], ensure_ascii=False) + "\n")
    print(f"{chunk.name}: {len(recs)} labels saved")


# Exact-match rules for the two most repetitive comment kinds:
#  - lead-magnet keyword replies ("Comment TRAIN and I'll send you the link")
#    are requests for the resource -> prompt_request (en)
#  - comments made only of common praise or laughter emojis
KEYWORDS = {"jobs", "job", "jobss", "train", "ai", "aı", "free", "quit", "60", "projects", "project",
            "claude code", "claude", "intern", "link", "links", "prompt", "prompts", "list", "tools",
            "skills", "guide", "dm", "send", "me", "yes", "pdf", "info", "masterclass", "roadmap",
            "notes", "learn", "course", "save", "please", "pls", "ebook"}
PRAISE = set("🙌👏🔥❤😍💯👍🥰💖💕♥🤩✨💪🫶🏻🏼🏽🏾🏿️‍")
LAUGH = set("😂🤣😆😹️")


def rule(text):
    t = " ".join(text.split()).strip(" .!…\"“”'").lower()
    if t in KEYWORDS:
        return "prompt_request", "en", 0.9
    s = text.replace(" ", "")
    if s and set(s) <= PRAISE:
        return "admiration", "emoji", 0.8
    if s and set(s) <= LAUGH:
        return "joy", "emoji", 0.9
    return None


def show(chunk, width=180):
    """Write rule labels to <chunk>.auto and print only the items left for hand labeling."""
    chunk = Path(chunk)
    auto = []
    for n, l in enumerate(chunk.open(), 1):
        text = json.loads(l)["text"]
        r = rule(text)
        if r:
            auto.append(f"{n} {r[0]} {r[1]} {r[2]}")
        else:
            print(n, " ".join(text.split())[:width])
    chunk.with_suffix(".auto").write_text("\n".join(auto))
    print(f"[{len(auto)} labeled by rule]")


if __name__ == "__main__":
    cmd = sys.argv[1]
    if cmd == "apply":
        apply(sys.argv[2], sys.argv[3])
    elif cmd == "show":
        show(sys.argv[2])
    else:
        {"export": export, "merge": merge}[cmd]()
