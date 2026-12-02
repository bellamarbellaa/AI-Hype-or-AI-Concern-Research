# Project Playbook

**How Does Instagram Feel About AI? Content Type, Engagement, and Emotional Audience Responses to AI-Related Posts**

*Statistics Final Project · last updated 16 November 2026*

This file is the single reference for the project: what it is, the constraints it works within, how the pipeline runs, the step by step playbook for each work session, and what the pilot showed. The shorter go/no-go assessment for the instructor is in `FEASIBILITY.md`.

---

## 1. The project in brief

The study looks at how Instagram audiences respond emotionally to AI-related content. It collects public posts from AI hashtags, labels each post by content type and each comment by emotion with the Mindaku AI API, and then tests whether content type is associated with engagement and with the emotions people express. It is a cross-sectional observational study, so it describes associations and not causes.

The five research questions are:

1. Which AI content types get the highest engagement? Planned types: AI art, AI and jobs, AI news and hype, AI humor and memes, AI tools and promotion, AI ethics and fear.
2. Which emotions dominate comments on AI posts? Planned emotions: joy, excitement, fear or anxiety, anger, sadness, surprise, disgust or skepticism, neutral.
3. Is content type associated with the dominant comment emotion?
4. Do posts that draw fear or anger get more comments relative to likes than posts that draw positive emotions?
5. How well do Mindaku's labels agree with human coding?

## 2. Constraints

| Constraint | Detail |
|---|---|
| Deadline | Under 3 weeks from 16 November 2026, so the work is planned to finish by about 7 December 2026 (confirm the exact due date) |
| Platform | Instagram, scraped with Selenium. YouTube was considered and rejected because its content reads as tutorials; it remains a fallback only if the Instagram account is blocked |
| Permission | The instructor has confirmed that scraping is allowed for this project |
| Scope | AI-related content only, with the focus on emotional audience responses |
| Tools available | Python 3.14 with Selenium 4.47 and pandas, Chrome 157, local n8n, Mindaku AI API key |
| Account | Logged in through a saved Chrome profile in `.chrome-profile/`. A secondary Instagram account is recommended so a block does not affect the personal account |
| Data limits | Public post pages only. Reach, saves and impressions are not visible. Only roughly 10% of each post's comments load, mostly the most recent ones. Follower counts are rounded by Instagram (for example "477K") |
| Sampling | Posts come from hashtag search ranking, which Instagram's algorithm controls, so the sample is not random |
| Pace | About 30 seconds per post including comment loading, with random delays to avoid blocks |

## 3. Folder map

| Path | What it holds |
|---|---|
| `PLAYBOOK.md` | This file |
| `FEASIBILITY.md` | Feasibility assessment written for the instructor |
| `review_sample.csv` | The 5 pilot posts to check by hand (copy of `data/review_sample.csv`) |
| `01_collect.ipynb` | Notebook that runs a collection session from start to finish |
| `scraper/ig_scrape.py` | Selenium code: login, link collection, post scraping, comment scrolling, follower lookup |
| `scraper/ig_parse.py` | Turns raw page text into post and comment records (no browser needed) |
| `scraper/metric_bar.js` | Reads the like, comment, repost and share counts from the page by icon position |
| `scraper/build_dataset.py` | Builds `posts.csv`, `comments.csv` and `review_sample.csv` from the raw data |
| `scraper/pilot.py` | One command pilot run for a single hashtag |
| `scraper/label.py` | Emotion labels for comments and content type labels for posts, through the Mindaku API |
| `mindaku_setup.csv` | Mindaku gateway URL and model names |
| `.env` | Mindaku API key. Never share or upload this file |
| `data/comments_labeled.csv`, `data/posts_labeled.csv` | Labeled analysis tables |
| `scraper/tests/` | Parser tests (10 passing) with fixtures from the earlier pixar scrape |
| `data/raw_posts.jsonl` | Raw scraped pages, one line per post, appended after every post |
| `data/followers.json` | Cached follower counts, one entry per account |
| `data/posts.csv`, `data/comments.csv` | Analysis tables |
| `data/raw_posts_pilot_v1.jsonl` | First pilot run, kept for reference; its metric columns are unreliable |
| `.chrome-profile/` | Saved Instagram login. Never share or upload this folder |

The earlier exploratory notebooks remain untouched in `~/Documents/Python/` (`selenium_instagram.ipynb` and `selenium_instagram_scraping_function.ipynb`).

## 4. Workflow

The pipeline runs in seven stages. Each stage reads the output of the one before it, so any stage can be rerun without repeating the earlier ones.

```
1 Collect posts        scraper/ig_scrape.py      -> data/raw_posts.jsonl
2 Look up followers    scraper/ig_scrape.py      -> data/followers.json
3 Build tables         scraper/build_dataset.py  -> data/posts.csv, data/comments.csv
4 Label with AI        scraper/label.py (Mindaku) -> data/comments_labeled.csv, data/posts_labeled.csv
5 Validate labels      hand coding + Cohen's kappa
6 Analyze              Python (pandas, scipy, statsmodels)
7 Write up             report, figures, presentation
```

Stages 1 to 4 are built and tested. Labeling runs in Python with no n8n: `python3 scraper/label.py` sends 20 comments (or 10 captions) per request to the Mindaku gateway, saves every batch to `data/labels_comments.jsonl` and `data/labels_posts.jsonl`, and on a rerun only sends what is not labeled yet. Settings live in `mindaku_setup.csv` (gateway URL `https://vip-api.mind-aku.my.id`, main model `gpt-6-sol`, backup `gpt-5.6-sol`) and the key lives in `.env`, which stays on this computer. Stages 5 to 7 follow the analysis plan in section 8.

## 5. Session playbook

### Running a collection session

1. Open a terminal in the project folder, or open `01_collect.ipynb` in VS Code.
2. Start the driver. A Chrome window opens on Instagram. If the saved session is still valid it continues on its own; otherwise log in by hand within 10 minutes.
3. In the notebook, set `session` to the slice of hashtags for this session. Run about 4 hashtags per session, at most 2 to 3 sessions per day, on different days where possible.
4. Leave the Chrome window alone while it runs. Minimizing it is fine.
5. Run the follower cell. Only accounts not yet in `data/followers.json` are visited.
6. Run the build cell and read the printed summary. Check that the "metrics from page" count equals the post count, and that dates and followers are found for nearly every post.
7. Close the driver with the last cell.

For a quick single hashtag run, `python3 scraper/pilot.py aijobs 30` does steps 2 to 6 in one command.

### Hashtags

| Session | Hashtags | Purpose |
|---|---|---|
| 1 | artificialintelligence, chatgpt, aiart, aiartcommunity | Broad AI content and AI art (aiart pilot done) |
| 2 | aijobs, aitakeover, aiethics, futureofwork | Fear, anger and skepticism about AI |
| 3 | aimemes, aitools, openai, aigenerated | Humor, promotion and product content |

The pilot showed that #aiart comments are mostly admiration, so session 2 matters most for the emotional range the study needs. If any content type ends up with fewer than about 40 posts, add a targeted hashtag for it.

### If something goes wrong

| Situation | What to do |
|---|---|
| Instagram shows a challenge or login page | The scraper stops by itself. Resolve it in the Chrome window, wait at least a few hours, then rerun. Already scraped posts are skipped |
| Browser closes or the script crashes | Rerun the same command. Every finished post is already saved |
| "Not logged in after waiting" | Nobody logged in within 10 minutes. Rerun and log in when the window appears |
| Account is blocked for more than a day, or still blocked by day 5 | Switch to the YouTube Data API fallback described in `FEASIBILITY.md` |
| Build summary shows inferred metrics | Instagram's page layout may have changed. Rerun the parser tests (`python3 -m pytest scraper/tests -q`) and inspect one post by hand |

## 6. Data dictionary

### posts.csv (one row per post)

| Column | Meaning |
|---|---|
| url, shortcode | Post link and its ID |
| username | Account that posted |
| hashtag | Hashtag the post was found under |
| date | Post date (from the page's timestamp) |
| format | reel, carousel or photo |
| likes, comments, reposts, shares | Counts read next to each icon. Instagram hides zero counts, so a hidden count is stored as 0 |
| likes_hidden | True when the owner hid the like count; likes is then empty |
| comments_off, comments_limited | Comments switched off, or limited by the owner |
| followers | Account follower count, rounded as Instagram shows it |
| engagement_rate | (likes + comments) / followers |
| caption, caption_length, hashtag_count | Caption text and simple caption features |
| comments_scraped | How many comments were collected for this post |
| metrics_source, metrics_inferred | "dom" means counts were read from the page; inferred rows need checking |
| scraped_at | When the post was collected |

### comments.csv (one row per comment)

| Column | Meaning |
|---|---|
| post_url | Links the comment to its post |
| author, text | Commenter and comment text |
| rel_time | Age as shown by Instagram (for example "3w") |
| comment_likes | Likes on the comment |
| comment_type | text, emoji_only, mention_only or empty |

Replies to comments are not collected, and comments by the poster are removed.

## 7. What we learned about Instagram pages

These rules came from testing on the earlier Disney and Pixar scrapes and on live posts. They explain why the scraper works the way it does.

The action bar under each post shows likes, comments, reposts and shares, in that order. Instagram leaves out any count that is zero, so reading the numbers by position in the page text puts values in the wrong columns. The scraper therefore matches each number to the icon on its left (`scraper/metric_bar.js`). The first version of the pilot made exactly this mistake on reels, which is why it was rerun.

When the line under the bar reads "Liked by someone and others" with no number, the owner has hidden the like count. Dates for posts from the current year appear without a year ("June 22") or as "1 day ago", so the scraper reads the page's machine readable timestamp instead. Comments load only as the comment list is scrolled; there is no "load more" button. Reading the whole page text between scrolls crashed Chrome 157, so the scraper scrolls only the comment list and counts the comments it holds.

## 8. Labeling and analysis plan

**Labeling.** Each post caption gets one content type (ai_art, ai_jobs, ai_news_hype, ai_humor_memes, ai_tools_promo, ai_ethics_fear, other) and each comment gets one emotion: joy, excitement, admiration, longing, fear, anger, sadness, surprise, skepticism, neutral, prompt_request or spam_promo. Longing covers wishing a scene were real ("I wish this was reality"), and prompt_request covers people asking for the prompt or asking the account to generate something; both were added after the first test showed they are common on AI art. Emoji-only comments are labeled by the emotion the emojis carry, and spam gets its own label so it can be excluded from the emotion analysis. Mention-only and empty comments are not sent. Each comment also gets a language code and a confidence score, so language stays a variable rather than a filter. The exact definitions are in `scraper/label.py`. Mindaku does not show prices, so check the dashboard balance before and after a large run.

**Validation.** A random 100 posts and 300 comments are coded by hand. Agreement with Mindaku is measured with Cohen's kappa, with 0.60 as the target. This answers research question 5.

**Analysis.** At the post level (about 250 posts), engagement is compared across content types with a Kruskal Wallis test on log engagement, and comment counts are modeled with negative binomial regression controlling for log followers, post age and format. At the comment level, a chi-square test checks whether content type and emotion are associated, and a logistic regression models the probability of a negative emotion, with standard errors clustered by post because comments from the same post are not independent. The probability section reports marginal, joint and conditional probabilities from the content type by emotion table, and the estimation section reports confidence intervals for proportions and medians and prediction intervals from the regressions.

## 9. Timeline

| Dates (2026) | Work | Status |
|---|---|---|
| 16 to 17 Nov | Scraper fixes, pilot on #aiart, confirm Mindaku limits, write category and emotion definitions | Scraper and pilot done |
| 18 to 20 Nov | Collection sessions 1 to 3, follower lookup | Next |
| 21 to 23 Nov | n8n and Mindaku labeling, hand validation | |
| 24 to 29 Nov | Cleaning, descriptives, probability, tests, regression, intervals | |
| 30 Nov to 6 Dec | Write up, figures, limitations, future work, presentation | |

## 10. Pilot results (16 November 2026)

The pilot scraped 20 #aiart posts and 1,516 comments, about 76 per post. All 20 posts had their four counts read from the page with nothing inferred, and all had a date and a follower count. The posts were 18 reels, 1 carousel and 1 photo. Of the comments, 1,076 were text, 407 emoji-only, 26 mention-only and 7 empty. The comment tone was mostly admiration, with a noticeable share of Indonesian promotional requests.

Labeling the pilot with Mindaku (`gpt-6-sol`) took about 15 minutes for 1,494 comments and 20 posts, with no failed batches. The emotions were admiration 856, longing 168, prompt_request 166, neutral 140, spam_promo 48, joy 44, sadness 21, surprise 19, skepticism 15, excitement 10, fear 4 and anger 3. Posts were 15 ai_art and 5 ai_tools_promo. Negative emotions are rare under #aiart, which confirms that collection session 2 (jobs, takeover, ethics, future of work) is essential. The fear examples were weak (a question about bee size was labeled fear), so the hand validation should pay extra attention to the rare negative labels.

### Manual review sample

Open each link and compare the numbers with what Instagram shows. Rounded values such as 630.9K appear as 630900. Mark each row as matching or note the difference.

| Post | Account | Likes | Comments | Reposts | Shares | Date | Format | Matches? |
|---|---|---|---|---|---|---|---|---|
| [DNEAJl7TQ8U](https://www.instagram.com/p/DNEAJl7TQ8U/) | predmet_ai | 630,900 | 6,000 | 19,100 | 175,900 | 2025-08-07 | reel | |
| [DUsCaAzjLAI](https://www.instagram.com/p/DUsCaAzjLAI/) | aiartzen | 48,900 | 215 | 2,200 | 14,200 | 2026-02-13 | reel | |
| [DZdiAjSz5Hf](https://www.instagram.com/p/DZdiAjSz5Hf/) | agiaayush.arts | 685,900 | 4,800 | 49,900 | 230,800 | 2026-06-11 | reel | |
| [DZ7u2OOixq7](https://www.instagram.com/p/DZ7u2OOixq7/) | shellys_arts | 5,900 | 129 | 196 | 865 | 2026-06-23 | reel | |
| [DeeWV1dGRKc](https://www.instagram.com/p/DeeWV1dGRKc/) | heyitspriyanka_singh | 2,500 | 755 | 236 | 0 (hidden) | 2026-10-14 | carousel | |

The same rows are in `review_sample.csv` in this folder.

## 11. Open decisions

| Decision | Options | Needed by |
|---|---|---|
| Final content type and emotion definitions | One sentence and one example each | Before labeling |
| Mindaku cost | Check the dashboard balance before and after the full labeling run | Before the full run |
| Exact due date | Confirm with the course | Now |

## 12. Supporting skills

Several skills from the Bella 2.0 workspace fit the remaining stages. `grill-me` is useful for stress testing the category and emotion definitions. `presentation` builds the final presentation and Q&A preparation. After submission, `github-readme`, `notion-portfolio` and `linkedin-post-generator` turn the project into a portfolio piece.
