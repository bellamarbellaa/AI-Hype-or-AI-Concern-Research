"""Selenium collection for AI-related Instagram posts.

Built on search_instagram_hashtag2 from
~/Documents/Python/selenium_instagram_scraping_function.ipynb, with:
  - persistent Chrome profile (log in once, session is reused)
  - /p/ and /reel/ links
  - comment list scrolled to load more comments
  - DOM date (<time datetime>) and format (reel / carousel / photo)
  - follower counts from profile pages, cached
  - every post appended to a JSONL file immediately, re-runs skip done URLs
  - random delays
"""
import json
import random
import re
import time
from datetime import datetime
from pathlib import Path

from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data"
RAW_POSTS = DATA / "raw_posts.jsonl"
FOLLOWERS = DATA / "followers.json"
PROFILE_DIR = ROOT / ".chrome-profile"   # stays local, holds the login session


def nap(lo=3, hi=8):
    time.sleep(random.uniform(lo, hi))


def start_driver():
    DATA.mkdir(exist_ok=True)
    opts = Options()
    opts.add_argument(f"--user-data-dir={PROFILE_DIR}")
    opts.add_argument("--window-size=1280,1000")
    opts.add_argument("--lang=en-US")
    opts.add_experimental_option("prefs", {"intl.accept_languages": "en-US,en"})
    return webdriver.Chrome(options=opts)


def is_logged_in(driver):
    return any(c["name"] == "sessionid" for c in driver.get_cookies())


def wait_for_login(driver, timeout=600):
    """Open Instagram and wait until you have logged in by hand in the window."""
    driver.get("https://www.instagram.com/")
    nap(3, 4)
    t0 = time.time()
    while not is_logged_in(driver):
        if time.time() - t0 > timeout:
            raise TimeoutError("Not logged in after waiting. Log in in the Chrome window.")
        time.sleep(3)
    print("Logged in.")


def _done_urls():
    if not RAW_POSTS.exists():
        return set()
    with RAW_POSTS.open() as f:
        return {json.loads(l)["url"] for l in f if l.strip()}


def collect_links(driver, keyword, max_posts=30, scrolls=12, scroll_pause=(2, 4)):
    keyword = keyword.lstrip("#").strip()
    driver.get(f"https://www.instagram.com/explore/tags/{keyword}/")
    nap(4, 6)
    links, stale = [], 0
    last_h = driver.execute_script("return document.body.scrollHeight")
    for _ in range(scrolls):
        for a in driver.find_elements(By.TAG_NAME, "a"):
            href = a.get_attribute("href") or ""
            m = re.search(r"instagram\.com/(?:[\w.]+/)?(p|reel)/([\w-]+)", href)
            if m:
                url = f"https://www.instagram.com/{m.group(1)}/{m.group(2)}/"
                if url not in links:
                    links.append(url)
        if len(links) >= max_posts:
            break
        driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
        nap(*scroll_pause)
        h = driver.execute_script("return document.body.scrollHeight")
        stale = stale + 1 if h == last_h else 0
        if stale >= 2:
            break
        last_h = h
    print(f"#{keyword}: {len(links)} links")
    return links[:max_posts]


METRIC_JS = (Path(__file__).resolve().parent / "metric_bar.js").read_text()

# Scroll only the comment list (the scrollable div holding the most <time>
# tags) and return how many comments it holds. Reading body.text between
# scrolls crashed Chrome 157, so progress is measured with this count instead.
SCROLL_COMMENTS_JS = """
const box = [...document.querySelectorAll('div')].filter(e =>
  /(auto|scroll)/.test(getComputedStyle(e).overflowY) && e.scrollHeight > e.clientHeight + 50)
  .sort((a, b) => b.querySelectorAll('time').length - a.querySelectorAll('time').length)[0];
if (!box) return -1;
box.scrollTop = box.scrollHeight;
return box.querySelectorAll('time').length;
"""


def expand_comments(driver, max_scrolls=8):
    """Comments load on scroll (no button). Stops when the count stops growing.
    Tested: 6 scrolls took one post from 16 to 63 comments."""
    scrolls, last = 0, -2
    for _ in range(max_scrolls):
        n = driver.execute_script(SCROLL_COMMENTS_JS)
        if n == -1 or n == last:
            break
        scrolls, last = scrolls + 1, n
        nap(2.5, 4)
    return scrolls


def dom_fields(driver, url):
    out = {}
    try:  # counts matched to Like / Comment / Repost / Share icons by position
        out["dom_metrics"] = driver.execute_script(METRIC_JS)
    except Exception:
        out["dom_metrics"] = None
    times =[t.get_attribute("datetime") for t in driver.find_elements(By.TAG_NAME, "time")]
    times = sorted(t for t in times if t)
    # the post is older than every comment on it, so the earliest time is the post
    out["dom_post_datetime"] = times[0] if times else None
    if driver.find_elements(By.XPATH, "//button[@aria-label='Next']"):
        out["dom_format"] = "carousel"
    elif "/reel/" in url or driver.find_elements(By.TAG_NAME, "video"):
        out["dom_format"] = "reel"
    else:
        out["dom_format"] = "photo"
    return out


def scrape_post(driver, url, hashtag, comment_scrolls=8):
    driver.get(url)
    nap(3, 6)
    scrolls = expand_comments(driver, comment_scrolls)
    rec = {"url": url, "hashtag": hashtag,
           "scraped_at": datetime.now().isoformat(timespec="seconds"),
           "comment_scrolls": scrolls}
    rec.update(dom_fields(driver, url))
    rec["text"] = driver.find_element(By.TAG_NAME, "body").text
    return rec


def scrape_hashtag(driver, keyword, max_posts=30, comment_scrolls=8):
    """Collect links for one hashtag and scrape each new post into RAW_POSTS."""
    keyword = keyword.lstrip("#").strip()
    done = _done_urls()
    links = [u for u in collect_links(driver, keyword, max_posts) if u not in done]
    print(f"#{keyword}: {len(links)} new posts to scrape")
    for i, url in enumerate(links, 1):
        try:
            rec = scrape_post(driver, url, keyword, comment_scrolls)
            with RAW_POSTS.open("a") as f:
                f.write(json.dumps(rec, ensure_ascii=False) + "\n")
            print(f"  {i}/{len(links)} ok {url}")
        except Exception as e:
            print(f"  {i}/{len(links)} error {url}: {e}")
        if "challenge" in driver.current_url or "accounts/login" in driver.current_url:
            print("Instagram asked for a login or challenge. Stopping; resolve it in the window.")
            return
    nap(8, 15)  # longer pause between hashtags


FOLLOWER_META_RE = re.compile(r"([\d.,]+[KMB]?) Followers", re.I)


def fetch_followers(driver, usernames):
    """Visit each profile once; cache to followers.json."""
    cache = json.loads(FOLLOWERS.read_text()) if FOLLOWERS.exists() else {}
    todo = [u for u in dict.fromkeys(usernames) if u and u not in cache]
    print(f"{len(todo)} profiles to fetch")
    for i, u in enumerate(todo, 1):
        try:
            driver.get(f"https://www.instagram.com/{u}/")
            nap(3, 6)
            exact = None
            for el in driver.find_elements(By.XPATH, "//a[contains(@href,'/followers/')]//span[@title]"):
                exact = el.get_attribute("title")
                break
            meta = None
            for m in driver.find_elements(By.XPATH, "//meta[@name='description' or @property='og:description']"):
                hit = FOLLOWER_META_RE.search(m.get_attribute("content") or "")
                if hit:
                    meta = hit.group(1)
                    break
            if not (exact or meta):
                hit = FOLLOWER_META_RE.search(driver.find_element(By.TAG_NAME, "body").text)
                meta = hit.group(1) if hit else None
            cache[u] = {"followers_exact": exact, "followers_text": meta,
                        "fetched_at": datetime.now().isoformat(timespec="seconds")}
            print(f"  {i}/{len(todo)} {u}: {exact or meta}")
        except Exception as e:
            print(f"  {i}/{len(todo)} {u}: error {e}")
        FOLLOWERS.write_text(json.dumps(cache, indent=1))
    return cache
