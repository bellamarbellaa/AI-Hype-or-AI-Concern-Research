# Appendix C. Resampling and Robustness Testing

**Permutation test (Q3).** The 66 negative shares were pooled and randomly split into groups of 26 and 40, ten thousand times (NumPy random generator, seed 2026). The difference in means was recorded for each split. The P-value is the share of splits with a difference at least as large as the observed 0.080, which is 0.144 (14.4%).

![Permutation distribution of differences in mean negative share](../report_figures/fig4_permutation.png)

**Mann–Whitney test (Q3).** A Mann–Whitney U test on the same two groups gave P = 0.373. This was calculated in Python and does not assume normality.

**Bootstrap (Q5a).** The 76 log engagement-rate values of the later posts were resampled with replacement ten thousand times (seed 2026). Each resample was the same size as the original, and its standard deviation was recorded. The 2.5th and 97.5th percentiles, 2.320 and 3.349, form the 95% bootstrap interval. The pilot standard deviation of 1.883 lies below the lower limit. The resampled values are stored in the workbook, so the intervals and P-values recalculate in Excel.

![Bootstrap distribution of the standard deviation](../report_figures/fig5_bootstrap.png)

| Method | Question | Result |
|---|---|---|
| Permutation test | Q3 | P = 0.144 |
| Mann–Whitney test | Q3 | P = 0.373 |
| Bootstrap 95% interval for the standard deviation | Q5a | 2.320 to 3.349 |

*Table C1. Resampling and robustness results*
