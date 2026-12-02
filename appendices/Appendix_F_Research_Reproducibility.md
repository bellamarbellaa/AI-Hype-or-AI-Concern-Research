# Appendix F. Research Reproducibility

The data files live in the project's `data` folder (not included in this repository). `posts.csv` and `comments.csv` hold the raw scrape. `posts_labeled.csv` and `comments_labeled.csv` hold the labeled data used in the analysis.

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

Identifiable account information and post links should be anonymized before the datasets are shared to protect the privacy of Instagram users.
