import json
import sys
from datetime import datetime
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))
from ig_parse import classify_comment, parse_date_line, parse_post, to_number  # noqa: E402

NOW = datetime(2026, 11, 16)
FIX = {}
for line in (HERE / "fixtures" / "pixar_sample.jsonl").open():
    r = json.loads(line)
    FIX[r["url"].rstrip("/").split("/")[-1]] = r


def post(code):
    return parse_post(FIX[code], NOW)


def test_to_number():
    assert to_number("6.2K") == 6200
    assert to_number("27,998 views") == 27998
    assert to_number("2.6M") == 2_600_000


def test_dates():
    assert parse_date_line("November 21, 2025", NOW) == "2025-11-21"
    assert parse_date_line("June 22", NOW) == "2026-06-22"
    assert parse_date_line("December 3", NOW) == "2025-12-03"  # future -> last year
    assert parse_date_line("1 day ago", NOW) == "2026-11-15"


def test_three_metrics_and_username():
    p, cs = parse_post(next(iter(FIX.values())), NOW)
    assert p["username"] == "pixar"
    assert (p["likes"], p["comments"], p["reposts_or_shares"]) == (22600, 79, 4)
    assert p["metrics_inferred"]  # 3 text numbers: repost vs share is ambiguous
    assert p["views"] == 93351 and p["date"] == "2021-02-06"
    assert len(cs) > 0 and all(c["author"] for c in cs)


def test_hidden_likes_with_digit_username():
    p, _ = post("DbPVBlRo5qt")  # 'Liked by danish___babu___007 and others'
    assert p["likes_hidden"] and p["likes"] is None
    assert (p["comments"], p["reposts_or_shares"]) == (161, 1400)


def test_no_comments_yet():
    p, cs = post("DZrz5WzjMlY")
    assert (p["likes"], p["comments"], p["reposts_or_shares"]) == (41, 0, 1)
    assert cs == []


def test_comments_switched_off():
    p, _ = post("DKrm6JeMKKm")
    assert p["likes"] == 5000 and p["reposts_or_shares"] == 61 and p["comments"] is None


def test_zero_shares():
    p, _ = post("C2HsBVTsHl8")
    assert (p["likes"], p["comments"], p["reposts"], p["shares"]) == (32700, 44, 0, 0)


def test_comment_types():
    assert classify_comment("😍😍") == "emoji_only"
    assert classify_comment("@carmie_cutiee") == "mention_only"
    assert classify_comment("아 너무 귀여워😭") == "text"


REEL_TAIL = "\n".join(["itslaneday", "Follow", "itslaneday", "2w", "Who lives here?",
    "someone", "1w", "Kogoro office?", "2 likes", "Reply",
    "486", "7", "31", "89", "October 27", "More posts from itslaneday"])


def test_four_numbers_text():
    p, cs = parse_post({"url": "https://www.instagram.com/p/X/", "text": REEL_TAIL}, NOW)
    assert (p["likes"], p["comments"], p["reposts"], p["shares"]) == (486, 7, 31, 89)
    assert not p["metrics_inferred"] and len(cs) == 1


def test_dom_metrics_override():
    # live: pixelskyline carousel shows 27.4K / 118 / 1.4K with Share hidden (0)
    raw = {"url": "https://www.instagram.com/p/Y/", "text": REEL_TAIL,
           "dom_metrics": {"Like": "27.4K", "Comment": "118", "Repost": "1.4K", "Share": None}}
    p, _ = parse_post(raw, NOW)
    assert (p["likes"], p["comments"], p["reposts"], p["shares"]) == (27400, 118, 1400, 0)
    assert p["metrics_source"] == "dom" and not p["metrics_inferred"]
