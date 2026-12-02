"""Batch 2: about 200 more posts across 8 hashtags (25 each), in two halves
with a long break between them, then follower lookup and dataset build.

Run: python3 scraper/batch2.py
Re-running is safe: posts already in data/raw_posts.jsonl are skipped.
Stops completely if Instagram shows a login or challenge page.
"""
import json
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_dataset  # noqa: E402
from ig_scrape import RAW_POSTS, fetch_followers, scrape_hashtag, start_driver, wait_for_login  # noqa: E402

# Target about 100 posts in total. Run 1 collected 21 #aijobs posts before it
# was stopped, so the remaining 7 hashtags get 9 posts each.
PER_TAG = 9
HALVES = [
    ["aitakeover", "aiethics", "futureofwork", "aimemes",         # fear, anger, skepticism, humor
     "aitools", "chatgpt", "artificialintelligence"],             # promo, broad
]
BREAK_MIN = 15


def blocked(driver):
    u = driver.current_url
    return "challenge" in u or "accounts/login" in u


driver = start_driver()
stopped = False
try:
    wait_for_login(driver)
    for h, tags in enumerate(HALVES):
        if h > 0:
            print(f"Break {BREAK_MIN} min before the next half...", flush=True)
            time.sleep(BREAK_MIN * 60)
        for tag in tags:
            scrape_hashtag(driver, tag, max_posts=PER_TAG)
            if blocked(driver):
                stopped = True
                break
        if stopped:
            break
    if not stopped:
        users = [json.loads(l)["text"].split("\n")[0].strip() for l in RAW_POSTS.open() if l.strip()]
        fetch_followers(driver, users)
finally:
    driver.quit()
build_dataset.main()
print("STOPPED EARLY (challenge/login)." if stopped else "Batch 2 done.")
