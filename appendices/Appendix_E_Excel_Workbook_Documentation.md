# Appendix E. Excel Workbook Documentation

All calculations are in the workbook `Hypothesis_Testing_AI_Instagram.xlsx` (not included in this repository because it contains the scraped data). The Story sheet presents the study in the same four chapters as the report. Every question sheet opens and closes with a short note on where it fits. Every statistic, P-value, critical value, decision and finding is a live formula. Changing an input such as α, the emotion mapping or the minimum number of comments updates every test. Values that Excel cannot compute (Shapiro–Wilk P-values, the Mann–Whitney test and the resampled values) were calculated in Python and are marked in blue with a note.

| Sheet | Contents |
|---|---|
| README, Story, Summary | Overview; the study told as four chapters with live answers; one-table summary of every test |
| Course_Coverage | Every course topic and the sheet where it is applied |
| Step1_Problem_Data | Problem, variables, descriptive statistics, events and probabilities, normality checks, charts |
| Step2_3_Hypotheses | Hypotheses, assumptions and test selection, test statistics, decision rule |
| Q1 to Q6 sheets | One question per sheet: calculation, P-value, critical value, decision, finding, errors |
| Errors_Limitations | Type I and II errors per test, multiple-testing calculation, limitations |
| Appendix_A_Poisson, Appendix_B_Reels | Appendix tests |
| Mapping | Topic and emotion mappings and analysis inputs |
| Raw_Posts, Raw_Comments | Data exactly as scraped |
| Clean_Posts, Clean_Comments, Post_Emotion | Cleaned data and per-post measures |

*Table E1. Workbook sheets*

Main Excel functions used: NORMSDIST and NORMSINV (z tests), TDIST and TINV (t tests), CHIDIST and CHIINV (chi-square tests), FDIST and FINV (F test), BINOMDIST (exact binomial), POISSON (Poisson probabilities and cumulative distribution), CORREL, COVAR, SLOPE, INTERCEPT, RSQ, STEYX and DEVSQ (correlation and regression).
