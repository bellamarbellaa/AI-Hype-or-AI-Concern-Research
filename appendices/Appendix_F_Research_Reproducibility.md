# Appendix F. Research Reproducibility

Anonymized copies of the data files are in `dataset/`. `posts.csv` and `comments.csv` hold the collected data. `posts_labeled.csv` and `comments_labeled.csv` hold the labeled data used in the analysis. The original scraped files are not published.

| Step | Script |
|---|---|
| Collect posts and comments | `scraper/ig_scrape.py` (Selenium), `scraper/ig_parse.py` |
| Label posts and comments | `scraper/label.py`, `scraper/claude_label.py` |
| Build the workbook | `scraper/build_submission_workbook.py` |
| Build the report figures | `scraper/make_report_figures.py` |

*Table F1. Project scripts*

## F.3. Computational Environment and Reproducibility

Data collection, processing, statistical analysis, and visualization were conducted using Python and its associated libraries, including Selenium, pandas, NumPy, SciPy (Virtanen et al., 2020), matplotlib, and openpyxl.

All permutation and bootstrap resampling procedures were conducted using 10,000 iterations and a fixed random seed of 2026 to support computational reproducibility.

The accompanying datasets, analytical workbook, and supporting scripts document the research process, allowing the statistical calculations and reported findings to be independently reviewed and reproduced.

Usernames and post links in the shared datasets have been anonymized to protect the privacy of Instagram users.
