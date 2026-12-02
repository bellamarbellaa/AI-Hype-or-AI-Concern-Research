# AI Hype or AI Concern Research

Statistics final project: *Hype or Concern? How Instagram Reacts to AI*. A hypothesis-testing study of 104 public Instagram posts about AI and their 5,425 visible comments, collected with Selenium and labeled with AI models.

## Conclusion

The study asks whether Instagram users react to AI with hype or with concern. Across the 104 posts and 5,425 comments, six research questions were tested with hypothesis tests (z, t, chi-square, F and correlation/regression), supported by permutation, bootstrap and Mann-Whitney checks.

- **Overall sentiment leans positive.** 76.1% of eligible posts (51 of 67) received mostly positive emotional comments, and the average share of negative comments per post was 25.2%.
- **Concern topics are not clearly more negative.** There is not enough statistical evidence that posts about AI and jobs or ethics attract more negativity than other AI posts, or that negative and positive comments get different amounts of engagement.
- **Engagement.** The later sample varied more in engagement than the 20-post pilot. No significant difference in variability was found between Reels and other formats. Likes and comments are strongly correlated (r = 0.798), while follower count explains only 17.2% of the variation in log likes.
- **Answer to the central question.** Within this dataset, emotional reactions lean toward positivity rather than concern. Positive comments should not be read as enthusiasm for AI itself, because emotional tone and underlying attitude can differ.
- **Limits.** The sample comes from selected hashtags rather than random sampling, and the AI-generated labels were not fully validated by hand. Future work could use larger samples, systematic label validation and stance analysis.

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
