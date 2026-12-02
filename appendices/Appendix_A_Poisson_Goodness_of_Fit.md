# Appendix A. Poisson Goodness-of-Fit Test

This appendix tests whether the number of hashtags per post follows a Poisson distribution. Let X be the number of hashtags in a post. If hashtags were added independently at a constant rate, X would follow a Poisson distribution with λ estimated by the sample mean, 4.798. The sample variance is 16.570, which is 3.45 times the mean. A Poisson distribution has variance equal to its mean.

| Hashtags | Observed | Expected (Poisson) |
|---|---|---|
| 0 to 2 | 24 | 14.84 |
| 3 | 5 | 15.79 |
| 4 | 8 | 18.94 |
| 5 | 52 | 18.17 |
| 6 | 2 | 14.53 |
| 7 | 1 | 9.96 |
| 8 | 2 | 5.97 |
| 9 or more | 10 | 5.79 |

*Table A1. Observed and expected counts (bins merged so every expected count is at least 5)*

| Step | Result |
|---|---|
| Hypotheses | H₀: X follows a Poisson distribution; H₁: it does not |
| Calculation | χ² = Σ(O − E)² / E = 106.87, df = 8 bins − 1 − 1 estimated parameter = 6 |
| P-value and critical value | P < 0.0001; critical value 12.592 |
| Decision | Reject H₀ |

*Table A2. Poisson goodness-of-fit test*

![Figure A1. Observed hashtag counts against the Poisson model](../report_figures/fig7_poisson.png)

*Figure A1. Observed hashtag counts against the Poisson model.*

**Finding.** There is sufficient evidence that hashtags per post do not follow a Poisson distribution. Half of all posts (52 of 104) use exactly five hashtags, which a Poisson model cannot produce. This may be linked to Instagram's limit on hashtags per post and Reels (Business Today Desk, 2025). However, the available data do not establish whether that policy explains the pattern. The workbook also lists P(X = k) and the cumulative probability P(X ≤ k) for k = 0 to 15.
