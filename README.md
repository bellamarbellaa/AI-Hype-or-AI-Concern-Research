# AI Hype or AI Concern Research

Statistics final project: *Hype or Concern? How Instagram Reacts to AI*. A hypothesis-testing study of 104 public Instagram posts about AI and their 5,425 visible comments, collected with Selenium and labeled with AI models.

## Contents

| Folder | What is in it |
|---|---|
| `report/` | The final research report as a Word file ("How Does Instagram Feel About AI Hype"), with the same content as the Google Doc |
| `appendices/` | The content of Appendices A to F (Poisson test, Reels proportion test, resampling and robustness, category mappings, Excel workbook documentation, reproducibility) |
| `dataset/` | Anonymized CSV copies of the datasets: `posts.csv` and `comments.csv` (collected data), `posts_labeled.csv` and `comments_labeled.csv` (with content types and emotion labels). Usernames and post links are ID codes; phone numbers and handles typed inside comments are masked as [phone] and [handle] |
| `workbook/` | `Hypothesis_Testing_AI_Instagram.xlsx`, the analysis workbook with all calculations, tests and charts. Instagram usernames and post links are replaced by ID codes (user_0001, post_001); every statistic is unchanged |
| `scraper/` | Collection, labeling, workbook and figure scripts |
| `report_figures/` | Report charts (histogram, mood by topic, permutation, bootstrap, regression, Poisson) |
| `PLAYBOOK.md`, `01_collect.ipynb` | Project playbook and collection notebook |

## Not included on purpose

The original raw scraped and labeled data (`data/`), the Instagram login profile and the `.env` file with the API key. The scraped data contains other people's usernames and comments, which is why the workbook in `workbook/` is the anonymized version.
