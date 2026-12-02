"""Parse raw Instagram post page text (body innerText) into post and comment records.

Pure functions, no Selenium, so they can be tested offline against saved raw text.
"""
import re
from datetime import datetime, timedelta

NUM_RE = re.compile(r"^\d[\d,]*(?:\.\d+)?[KMB]?$")
REL_TIME_RE = re.compile(r"^\d+[smhdwy](?: · Edited)?$")          # 3w, 248w, 1d, 5h
LIKES_RE = re.compile(r"^([\d,.]+[KMB]?) likes?$")
VIEWS_RE = re.compile(r"^([\d,.]+[KMB]?) views$")
MONTHS = ("January|February|March|April|May|June|July|August|"
          "September|October|November|December")
FULL_DATE_RE = re.compile(rf"^({MONTHS}) \d{{1,2}}, \d{{4}}$")
SHORT_DATE_RE = re.compile(rf"^({MONTHS}) \d{{1,2}}$")
AGO_RE = re.compile(r"^(\d+) (second|minute|hour|day|week)s? ago$")

FB_COMMENTS_RE = re.compile(r"^This (reel|post) has \d+ comments? from Facebook\.$")

NOISE = {"See translation", "Reply", "Follow", "Following", "•", "Edited",
         "Suggested for you", "Verified", "AI creator", "Author"}
MENTION_ONLY_RE = re.compile(r"^(@[\w.]+\s*)+$")
WORD_RE = re.compile(r"[^\W\d_]", re.UNICODE)       # any letter, any script


def to_number(value):
    """'6.2K' -> 6200.0, '27,998' -> 27998.0, None stays None."""
    if value is None:
        return None
    s = str(value).replace(",", "").replace(" views", "").replace(" likes", "") \
        .replace(" like", "").strip()
    mult = {"K": 1e3, "M": 1e6, "B": 1e9}.get(s[-1:], 1)
    if mult != 1:
        s = s[:-1]
    try:
        return float(round(float(s) * mult))
    except ValueError:
        return None


def parse_date_line(line, scraped_at):
    """Turn a footer date line into an ISO date string, or None."""
    if FULL_DATE_RE.match(line):
        return datetime.strptime(line, "%B %d, %Y").date().isoformat()
    if SHORT_DATE_RE.match(line):  # current year, no year shown
        d = datetime.strptime(f"{line} {scraped_at.year}", "%B %d %Y").date()
        if d > scraped_at.date():
            d = d.replace(year=scraped_at.year - 1)
        return d.isoformat()
    m = AGO_RE.match(line)
    if m:
        n, unit = int(m.group(1)), m.group(2)
        delta = timedelta(**{f"{unit}s": n})
        return (scraped_at - delta).date().isoformat()
    return None


def _clean(text):
    return [l.strip() for l in text.split("\n") if l.strip()]


def _footer_index(lines):
    for i, l in enumerate(lines):
        if l.startswith("More posts from"):
            return i
    return len(lines)


def parse_footer(lines, scraped_at):
    """Walk back from 'More posts from' to read date, views, and the metric bar.

    The first metric is likes (verified against 'Liked by X and 62K others'
    next to a 62.1K first number).
    """
    end = _footer_index(lines)
    i = end - 1
    out = {"date_text": None, "date": None, "views": None, "liked_by_text": None}
    # skip date / liked by / views lines in any order
    while i >= 0:
        l = lines[i]
        d = parse_date_line(l, scraped_at)
        if d and out["date"] is None:
            out["date_text"], out["date"] = l, d
        elif VIEWS_RE.match(l):
            out["views"] = to_number(l)
        elif l.startswith("Liked by"):
            out["liked_by_text"] = l
        elif l.startswith("Comments on this post have been limited"):
            out["comments_limited"] = True
        else:
            break
        i -= 1
    nums = []
    while i >= 0 and NUM_RE.match(lines[i]) and len(nums) < 4:
        nums.insert(0, lines[i])
        i -= 1
    no_comments = i >= 0 and lines[i] == "Start the conversation."
    out["metric_bar"] = nums
    out["n_metrics"] = len(nums)
    out.setdefault("comments_limited", False)
    vals = [to_number(x) for x in nums]
    # The bar is Like / Comment / Repost / Share (checked live by icon
    # position, 2026-11-16), and Instagram omits any count that is zero.
    # Text alone cannot tell which count is missing, so the scraper reads the
    # bar from the DOM (dom_metrics) and these rules are only a fallback for
    # older text-only scrapes: 4 -> all four. Otherwise first two are likes,
    # comments ('No comments yet' -> comments 0), and any third number is
    # stored as reposts_or_shares. Fallback rows are flagged metrics_inferred.
    # 'Liked by X and others' with no number means the like count is hidden.
    lb = out["liked_by_text"]
    likes_hidden = bool(lb) and not re.search(r"and [\d,.]+[KMB]? others", lb)
    out["likes_hidden"] = likes_hidden
    for k in ("likes", "comments", "reposts", "shares", "reposts_or_shares"):
        out[k] = None
    out["metrics_inferred"] = len(vals) != 4
    if likes_hidden:
        vals = [None] + vals
    if no_comments:
        vals = vals[:1] + [0.0] + vals[1:]
    if len(vals) >= 4:
        out["likes"], out["comments"], out["reposts"], out["shares"] = vals[:4]
        out["metrics_inferred"] = likes_hidden or no_comments
    else:
        vals = vals + [None] * (3 - len(vals))
        out["likes"], out["comments"], out["reposts_or_shares"] = vals[:3]
        if len(nums) + likes_hidden + no_comments == 2:
            out["reposts"] = out["shares"] = 0.0
    out["metrics_end"] = i + 1 if not no_comments else i - 1
    return out


def apply_dom_metrics(footer, dom):
    """Override text-derived counts with counts read next to each icon."""
    if not dom:
        return footer
    for key, lab in (("likes", "Like"), ("comments", "Comment"),
                     ("reposts", "Repost"), ("shares", "Share")):
        v = dom.get(lab)
        footer[key] = to_number(v) if v is not None else 0.0
    if footer["likes_hidden"]:
        footer["likes"] = None
    if footer.get("comments_off"):
        footer["comments"] = None
    footer["reposts_or_shares"] = None
    footer["metrics_inferred"] = False
    return footer


def split_blocks(lines, stop):
    """Find caption and comment blocks. Each block starts at a relative time
    token (e.g. '3w'); its author is the nearest preceding non-noise line."""
    starts = [k for k in range(stop) if REL_TIME_RE.match(lines[k])]
    blocks = []
    for n, k in enumerate(starts):
        a = k - 1
        while a >= 0 and lines[a] in NOISE:
            a -= 1
        author = lines[a] if a >= 0 else None
        nxt = starts[n + 1] if n + 1 < len(starts) else stop
        # body runs until the next block's author line
        body_end = nxt
        if n + 1 < len(starts):
            b = nxt - 1
            while b > k and lines[b] in NOISE:
                b -= 1
            body_end = b  # author of next block, exclusive
        body = lines[k + 1:body_end]
        likes = 0.0
        text = []
        for l in body:
            m = LIKES_RE.match(l)
            if m:
                likes = to_number(m.group(1))
            elif (l in NOISE or l.startswith("View all") or l.startswith("Hide all")
                  or FB_COMMENTS_RE.match(l)):
                continue
            else:
                text.append(l)
        blocks.append({"author": author, "rel_time": lines[k],
                       "text": "\n".join(text), "comment_likes": likes})
    return blocks


def classify_comment(text):
    t = text.strip()
    if not t:
        return "empty"
    if MENTION_ONLY_RE.match(t):
        return "mention_only"
    if not WORD_RE.search(t):
        return "emoji_only"
    return "text"


def parse_post(raw, scraped_at=None):
    """raw: dict with url, text, optional dom fields from the scraper.
    Returns (post_dict, list_of_comment_dicts)."""
    scraped_at = scraped_at or datetime.fromisoformat(raw.get("scraped_at", datetime.now().isoformat()))
    lines = _clean(raw["text"])
    username = lines[0] if lines else None
    footer = parse_footer(lines, scraped_at)
    blocks = split_blocks(lines, footer["metrics_end"])

    caption = ""
    comments = []
    if blocks and blocks[0]["author"] == username:
        caption = blocks[0]["text"]
        blocks = blocks[1:]
    for b in blocks:
        b["is_poster"] = b["author"] == username
        b["comment_type"] = classify_comment(b["text"])
        comments.append(b)

    # Two numbers, likes visible, no 'No comments yet', and no comment blocks:
    # comments are switched off, so the second number is not comments.
    footer["comments_off"] = False
    if (footer["n_metrics"] == 2 and not footer["likes_hidden"]
            and footer["comments"] not in (0.0, None) and not comments):
        footer["reposts_or_shares"], footer["comments"] = footer["comments"], None
        footer["reposts"] = footer["shares"] = None
        footer["comments_off"] = True
    footer = apply_dom_metrics(footer, raw.get("dom_metrics"))

    # DOM fields from the scraper win over text parsing when present
    date = raw.get("dom_post_datetime") or footer["date"]
    url = raw["url"]
    fmt = raw.get("dom_format")
    if not fmt:
        fmt = "reel" if "/reel/" in url else "unknown"

    post = {
        "url": url,
        "shortcode": url.rstrip("/").split("/")[-1],
        "username": username,
        "hashtag": raw.get("hashtag"),
        "date": date[:10] if date else None,
        "date_text": footer["date_text"],
        "likes": footer["likes"],
        "comments": footer["comments"],
        "reposts": footer["reposts"],
        "shares": footer["shares"],
        "reposts_or_shares": footer["reposts_or_shares"],
        "metrics_source": "dom" if raw.get("dom_metrics") else "text",
        "views": footer["views"],
        "n_metrics": footer["n_metrics"],
        "metrics_inferred": footer["metrics_inferred"],
        "likes_hidden": footer["likes_hidden"],
        "comments_limited": footer["comments_limited"],
        "comments_off": footer["comments_off"],
        "metric_bar_raw": " | ".join(footer["metric_bar"]),
        "format": fmt,
        "caption": caption,
        "caption_length": len(caption),
        "hashtag_count": caption.count("#"),
        "comments_scraped": len(comments),
        "scraped_at": scraped_at.isoformat(timespec="seconds"),
    }
    for c in comments:
        c["post_url"] = url
    return post, comments
