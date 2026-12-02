"""Pilot: one AI hashtag, about 20 posts, plus follower lookup and dataset build.

Run: python3 scraper/pilot.py [hashtag] [max_posts]
A Chrome window opens. Log in to Instagram there (use a secondary account).
The session is saved in .chrome-profile/, so later runs skip the login.
"""
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_dataset  # noqa: E402
from ig_scrape import RAW_POSTS, fetch_followers, scrape_hashtag, start_driver, wait_for_login  # noqa: E402

tag = sys.argv[1] if len(sys.argv) > 1 else "aiart"
n = int(sys.argv[2]) if len(sys.argv) > 2 else 20

driver = start_driver()
try:
    wait_for_login(driver)
    scrape_hashtag(driver, tag, max_posts=n)
    users = [json.loads(l)["text"].split("\n")[0].strip() for l in RAW_POSTS.open() if l.strip()]
    fetch_followers(driver, users)
finally:
    driver.quit()
build_dataset.main()
