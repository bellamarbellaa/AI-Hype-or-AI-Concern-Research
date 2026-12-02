# Appendix F. Research Reproducibility

The data files live in the project's `data` folder (not included in this repository). `posts.csv` and `comments.csv` hold the raw scrape. `posts_labeled.csv` and `comments_labeled.csv` hold the labeled data used in the analysis.

| Step | Script |
|---|---|
| Collect posts and comments | `scraper/ig_scrape.py` (Selenium), `scraper/ig_parse.py` |
| Label posts and comments | `scraper/label.py`, `scraper/claude_label.py` |
| Build the workbook | `scraper/build_submission_workbook.py` |
| Build the report figures | `scraper/make_report_figures.py` |

*Table F1. Project scripts*

Analysis and figures use Python with pandas, NumPy, SciPy and matplotlib; the workbook is written with openpyxl. All resampling uses the fixed seed 2026, so rerunning the scripts reproduces every number. Accounts and post links are replaced by ID codes in the shared files.
