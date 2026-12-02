// Build the final-term report as a Word file.
// Usage: NODE_PATH=<dir with node_modules> node scraper/build_report.js <project_root> <output.docx>
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, Table, TableRow, TableCell,
  WidthType, ShadingType, BorderStyle, ImageRun, PageBreak, TableOfContents, Footer, PageNumber,
  LevelFormat,
} = require("docx");

const ROOT = process.argv[2];
const OUT = process.argv[3];
const FIG = path.join(ROOT, "report_figures");
const CONTENT = 9026; // A4 width 11906 minus two 1440 margins
const FONT = "Arial";

// ---------- helpers ----------
function runs(text) {
  // **bold** segments
  return text.split(/(\*\*[^*]+\*\*)/).filter(Boolean).map((t) =>
    t.startsWith("**") ? new TextRun({ text: t.slice(2, -2), bold: true }) : new TextRun(t));
}
const P = (text, opts = {}) => new Paragraph({ children: runs(text), spacing: { after: 140, line: 300 }, alignment: AlignmentType.JUSTIFIED, ...opts });
const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)], pageBreakBefore: true });
const H1n = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(t)] });
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)] });
const H3 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(t)] });
const bullet = (t) => new Paragraph({ children: runs(t), numbering: { reference: "bullets", level: 0 }, spacing: { after: 80, line: 280 } });
const caption = (t) => new Paragraph({ children: [new TextRun({ text: t, italics: true, size: 18, color: "555555" })], alignment: AlignmentType.CENTER, spacing: { before: 60, after: 220 } });

const border = { style: BorderStyle.SINGLE, size: 4, color: "BFBFBF" };
const borders = { top: border, bottom: border, left: border, right: border };
function table(headers, rows, widths, cap) {
  const total = widths.reduce((a, b) => a + b, 0);
  const scale = CONTENT / total;
  const w = widths.map((x) => Math.round(x * scale));
  w[w.length - 1] += CONTENT - w.reduce((a, b) => a + b, 0);
  const cell = (text, i, head) => new TableCell({
    borders, width: { size: w[i], type: WidthType.DXA },
    shading: head ? { fill: "1F3864", type: ShadingType.CLEAR, color: "auto" } : undefined,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [new Paragraph({ children: [new TextRun({ text: String(text), bold: head, color: head ? "FFFFFF" : "191919", size: 18 })] })],
  });
  const out = [new Table({
    width: { size: CONTENT, type: WidthType.DXA }, columnWidths: w,
    rows: [new TableRow({ tableHeader: true, children: headers.map((h, i) => cell(h, i, true)) }),
      ...rows.map((r) => new TableRow({ children: r.map((v, i) => cell(v, i, false)) }))],
  })];
  if (cap) out.push(caption(cap)); else out.push(new Paragraph({ children: [], spacing: { after: 120 } }));
  return out;
}
function pngSize(file) {
  const b = fs.readFileSync(file);
  return { w: b.readUInt32BE(16), h: b.readUInt32BE(20), data: b };
}
function figure(name, cap, widthIn = 6.0) {
  const f = pngSize(path.join(FIG, name));
  const wpx = widthIn * 96;
  return [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 120 }, keepNext: true,
    children: [new ImageRun({ type: "png", data: f.data, transformation: { width: wpx, height: Math.round(wpx * f.h / f.w) },
      altText: { title: cap, description: cap, name } })] }), caption(cap)];
}
// test result block in the eight-step layout
function steps(rows) {
  return table(["Step", "Result"], rows, [28, 72]);
}

// ---------- content ----------
const body = [];

// Title page
body.push(
  new Paragraph({ spacing: { before: 2400 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text: "HYPE OR CONCERN?", bold: true, size: 48 })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 400 }, children: [new TextRun({ text: "How Instagram Reacts to AI: A Hypothesis Testing Study of Posts and Comments", size: 28 })] }),
  new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 1600 }, children: [new TextRun({ text: "Final Term Project, Statistics", size: 24, color: "555555" })] }),
  ...["[Student name]", "[Student ID]", "[Course and class]", "[Lecturer]", "December 2026"].map((t) =>
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 }, children: [new TextRun({ text: t, size: 24 })] })),
);

// Acknowledgment and TOC
body.push(H1("ACKNOWLEDGMENT"),
  P("[Add your acknowledgment here.]"),
  H1("TABLE OF CONTENTS"),
  new TableOfContents("Table of Contents", { hyperlink: true, headingStyleRange: "1-2" }),
  P("Right-click the table and choose Update Field to refresh page numbers after opening the document.", { alignment: AlignmentType.LEFT }),
);

// 1 Introduction
body.push(H1("1. INTRODUCTION"),
  H2("1.1. Background and Analysis Scope"),
  P("Artificial intelligence is one of the most discussed subjects on social media. Some posts celebrate AI art, tools and memes, while others warn about lost jobs and ethical risks. The comments under these posts show how ordinary users react. This project uses hypothesis testing to move from impressions to evidence: instead of saying that reactions \"seem\" positive or that job posts \"feel\" more negative, each claim is stated as a pair of hypotheses and tested with data at a significance level of 0.05."),
  P("The final term covers hypothesis testing together with the course material that leads to it. The report therefore follows one overall structure for the whole problem: problem, hypotheses, assumptions that decide each test, calculation, P-value and critical value, decision, plain-language finding, Type I and Type II errors, and limitations. Topics from earlier modules (descriptive statistics, events and probability, conditional probability and Bayes' rule, random variables, the binomial, Poisson and normal distributions, correlation and regression) appear where they serve this problem."),
  H2("1.2. Problem Statement"),
  P("We do not know whether people's reactions to AI posts on Instagram lean positive or negative, whether the topic of a post changes that, whether people like negative and positive comments differently, or how engagement behaves across posts and formats. These questions matter for creators, brands and researchers who want to know whether AI content draws hype or concern."),
  H2("1.3. Research Questions"),
  P("The six questions form one story in four chapters, each building on the one before. Chapter 1 asks what the overall mood is (Q1, Q2). Chapter 2 asks whether the topic changes that mood, which is the main test (Q3). Chapter 3 asks whether people reward negative comments with likes (Q4). Chapter 4 turns from the tone of reactions to their size and asks how engagement behaves (Q5, Q6)."),
  ...table(["Question", "Wording"], [
    ["Q1", "Are most AI posts mostly positive in their emotional comments?"],
    ["Q2", "Is the average share of negative emotional comments below one half?"],
    ["Q3", "Do posts about AI and jobs or ethics (concern topics) draw more negativity than other AI posts?"],
    ["Q4", "Do negative and positive comments on the same post get different numbers of likes?"],
    ["Q5", "Does the spread of engagement differ (a) from the pilot sample and (b) between Reels and other formats?"],
    ["Q6", "Are engagement measures related (likes and comments; followers and likes)?"],
  ], [12, 88]),
  H2("1.4. Data Collection"),
  P("Public Instagram posts were collected with a Selenium scraper from nine hashtag pages between 16 and 30 November 2026: #aijobs (21 posts), #aiart (20), and #aitakeover, #aiethics, #futureofwork, #aimemes, #aitools, #chatgpt and #artificialintelligence (9 each). This gave **104 posts** and the **5,425 comments** visible on them, together with each account's follower count. The first 20 posts (#aiart) formed a pilot; the remaining 84 were collected after the scraper was finalised."),
  H2("1.5. Data Preparation"),
  P("Each post was labeled with a content type and each comment with an emotion by an AI model. The 20 pilot posts and their comments were labeled by gpt-6-sol and the other 84 posts and their comments by claude-opus-5-5; 67 comments received no label. Before any test was run, content types were merged into three topic groups (concern: ai_jobs and ai_ethics_fear; creative: ai_art and ai_humor_memes; practical: ai_tools_promo and ai_news_hype), and emotions were grouped as positive (admiration, joy, excitement, longing), negative (skepticism, anger, fear, sadness) or excluded (surprise, neutral, prompt requests and spam). Five posts with content type \"other\" have no topic group."),
  P("Engagement rate (ER) was defined as (likes + comments) / followers. It is blank for the 8 posts whose likes are hidden, leaving 96 usable posts. Because ER is extremely right skewed, the analysis uses its natural logarithm (log ER). For each post, positive and negative emotional comments were counted; posts with at least 5 such comments (67 posts) enter the comment-based tests. A post is **mostly negative** when it has more negative than positive emotional comments, and its **negative share** is negative comments divided by all emotional comments. All of these steps are reproduced as formulas in the accompanying Excel workbook."),
  H2("1.6. Data Dictionary"),
  ...table(["Variable", "Type", "Level", "Description"], [
    ["topic_group", "Categorical", "Nominal", "concern, creative or practical (from content_type)"],
    ["format", "Categorical", "Nominal", "reel, photo or carousel"],
    ["valence (comment)", "Categorical", "Nominal", "positive, negative or excluded (from emotion)"],
    ["mood (post)", "Categorical, two outcomes", "Nominal", "mostly negative or mostly positive (a Bernoulli outcome)"],
    ["likes, comments, followers", "Numerical, discrete", "Ratio", "counts shown on the post and profile"],
    ["hashtag_count", "Numerical, discrete", "Ratio", "number of hashtags in the caption"],
    ["engagement rate, log ER", "Numerical, continuous", "Ratio, interval", "(likes + comments) / followers and its log"],
    ["negative share", "Numerical, continuous", "Ratio", "negative / (positive + negative) emotional comments, 0 to 1"],
    ["log(1 + comment likes)", "Numerical, continuous", "Ratio", "likes on a comment, logged because of extreme skew"],
  ], [22, 20, 14, 44], "Table 1. Variables used in the analysis"),
  H2("1.7. Descriptive Statistics"),
  P("Of the 104 posts, 41 are concern topics, 32 practical and 26 creative; 45 are Reels, 40 photos and 19 carousels. Of the 5,425 comments, 2,094 are positive, 691 negative, 2,573 excluded and 67 unlabeled. Table 2 summarises engagement."),
  ...table(["Statistic", "Engagement rate", "Log engagement rate"], [
    ["n", "96", "96"], ["Mean", "3.795", "-2.626"], ["Median", "0.046", "-3.077"], ["Standard deviation", "18.695", "2.906"],
    ["Minimum", "0.0001", "-8.825"], ["Maximum", "166.531", "5.115"], ["Skewness", "7.59", "0.36"],
  ], [40, 30, 30], "Table 2. Engagement rate before and after the log transformation"),
  P("The mean ER (3.8) is about 80 times the median (0.046) because a few viral posts from small accounts received far more likes than they have followers: 18 posts have an ER above 1, and one account with 322 followers drew 53,200 likes. The log transformation reduces the skewness from 7.59 to 0.36 (Figure 1), which is why log ER is used in the engagement tests."),
  ...figure("fig1_engagement_hist.png", "Figure 1. Engagement rate is heavily skewed; its log is close to symmetric"),
  P("Among the 67 posts with enough emotional comments, the mean negative share is 0.252 (SD 0.307, median 0.100), and 51 posts are mostly positive. Figure 2 shows the mood split for the 66 of these posts that have a topic group."),
  ...figure("fig2_mood_by_topic.png", "Figure 2. Mood of posts by topic group (posts with at least 5 emotional comments)", 5.5),
  H2("1.8. Events and Probability"),
  P("Let the sample space S be the 66 posts with both a topic group and a mood. Define event N, the post is mostly negative, and event C, the post is a concern topic. From the counts in Figure 2: n(N and C) = 8, n(N) = 15 and n(C) = 26."),
  ...table(["Quantity", "Rule", "Value"], [
    ["P(N)", "n(N) / n(S) = 15 / 66", "0.227"],
    ["P(C)", "n(C) / n(S) = 26 / 66", "0.394"],
    ["P(N and C)", "8 / 66", "0.121"],
    ["P(N or C)", "Addition rule: P(N) + P(C) minus P(N and C)", "0.500"],
    ["P(not N)", "Complement rule: 1 minus P(N)", "0.773"],
    ["P(N) x P(C)", "Value if N and C were independent", "0.090"],
  ], [22, 56, 22], "Table 3. Event probabilities"),
  P("N and C are not mutually exclusive, because 8 posts are both. P(N and C) = 0.121 is larger than P(N) x P(C) = 0.090, which hints that negativity and concern topics may go together. Whether that gap is larger than chance is tested formally in Q3."),
);

// 2 Hypotheses
body.push(H1("2. HYPOTHESES"),
  P("For every question the null hypothesis H₀ contains equality and the alternative H₁ states the claim. The significance level is α = 0.05 throughout. The decision rule is the same for all tests: reject H₀ if the P-value is at most α, or equivalently if the test statistic falls in the critical region; otherwise fail to reject H₀. Failing to reject never means H₀ has been proven or accepted."),
  ...table(["Q", "Parameter", "H₀", "H₁", "Tail"], [
    ["Q1", "p, proportion of mostly positive posts", "p = 0.5", "p > 0.5", "Right"],
    ["Q2", "μ, mean negative share", "μ = 0.5", "μ < 0.5", "Left"],
    ["Q3", "μ₁, μ₂ (means); p₁, p₂ (proportions)", "μ₁ = μ₂; topic and mood independent", "μ₁ > μ₂; dependent", "Right"],
    ["Q4", "μ_d, mean paired difference", "μ_d = 0", "μ_d ≠ 0", "Two"],
    ["Q5a", "σ, SD of log ER (later posts)", "σ = 1.883", "σ ≠ 1.883", "Two"],
    ["Q5b", "σ₁², σ₂² (Reels, other formats)", "σ₁² = σ₂²", "σ₁² ≠ σ₂²", "Two"],
    ["Q6", "ρ; β₁", "ρ = 0; β₁ = 0", "ρ ≠ 0; β₁ ≠ 0", "Two"],
  ], [8, 32, 24, 24, 12], "Table 4. Hypotheses for every question"),
);

// 3 Assumptions
body.push(H1("3. ASSUMPTIONS AND TEST SELECTION"),
  P("The shape of the data decides which test is appropriate. Table 5 lists what each question's data looks like and the test chosen. Two general points apply. First, the posts are not a simple random sample, so every result describes these hashtags at the time of collection. Second, the z test for a mean is never used, because the population standard deviation σ is unknown in every case; the t distribution is used instead."),
  ...table(["Q", "What the data looks like", "Test chosen", "Backup or check"], [
    ["Q1", "Yes/no outcome per post, n = 67, np₀ = nq₀ = 33.5 ≥ 5", "Proportion z test; exact binomial test", "Exact test needs no approximation"],
    ["Q2", "Numeric, σ unknown, n = 67 > 30", "One-mean t test", "Not normal, but n > 30"],
    ["Q3", "Two separate groups (26 and 40); category counts with all expected counts ≥ 5", "Welch t test; chi-square independence; two-proportion z", "Permutation test; Mann-Whitney; same-labeler check"],
    ["Q4", "Two measures on the same post, n = 54 pairs", "Paired t test", "n > 30"],
    ["Q5", "Spread of one or two groups", "Chi-square test for a variance; F test", "Bootstrap for Q5a"],
    ["Q6", "Two numeric variables, n = 95, both logged", "Correlation t test; regression slope t test", "Residuals checked"],
  ], [7, 36, 30, 27], "Table 5. Assumptions and the tests they lead to"),
  P("Normality was checked with the Shapiro-Wilk test, because the chi-square variance test and the F test require normal populations and small-sample t tests rely on it."),
  ...table(["Variable", "Shapiro-Wilk P", "Normal at α = 0.05?"], [
    ["Log ER, later posts (Q5a)", "0.015", "No"], ["Log ER, pilot posts", "0.059", "Yes"],
    ["Log ER, Reels (Q5b)", "0.596", "Yes"], ["Log ER, photos and carousels (Q5b)", "0.579", "Yes"],
    ["Negative share, all posts (Q2)", "< 0.001", "No"], ["Negative share, concern (Q3)", "< 0.001", "No"],
    ["Negative share, other (Q3)", "< 0.001", "No"], ["Paired differences (Q4)", "0.171", "Yes"],
    ["Regression residuals (Q6)", "0.110", "Yes"],
  ], [50, 25, 25], "Table 6. Normality checks"),
);

// 4 Results
body.push(H1("4. CALCULATION, DECISION AND FINDINGS"),
  P("Each question below follows the same steps. Every number is calculated by a live Excel formula in the accompanying workbook (Appendix E), and was checked against an independent calculation in Python."),
  H2("4.1. Q1: Are most posts mostly positive?"),
  P("Let X be the number of mostly positive posts among n = 67. Each post is a Bernoulli trial (mostly positive or not), so under H₀ X follows a binomial distribution Bin(67, 0.5) with expected value E[X] = np = 33.5, variance Var(X) = npq = 16.75 and standard deviation 4.09. The observed value is x = 51."),
  ...steps([
    ["Hypotheses", "H₀: p = 0.5; H₁: p > 0.5 (right-tailed)"],
    ["Assumptions", "Fixed n, two outcomes, independent posts; np₀ = nq₀ = 33.5 ≥ 5"],
    ["Calculation", "p̂ = 51 / 67 = 0.7612; z = (0.7612 minus 0.5) / √(0.25 / 67) = 4.276"],
    ["P-value and critical value", "P = P(Z ≥ 4.276) < 0.0001; critical value z₀.₀₅ = 1.645"],
    ["Exact binomial", "P(X ≥ 51) under Bin(67, 0.5) = 0.00001, from the binomial CDF; the PMF gives P(X = 51) = 0.0000076"],
    ["Decision", "Reject H₀ (P ≤ 0.05 and z > 1.645)"],
    ["90% confidence interval", "0.676 to 0.847, entirely above 0.5"],
  ]),
  P("**Finding.** There is sufficient evidence that most AI posts receive mostly positive emotional comments. About three in four posts lean positive, and the exact binomial test, which uses the binomial CDF directly, gives the same answer as the normal approximation."),
  H2("4.2. Q2: Is the average negative share below one half?"),
  P("Let X be the negative share of a post. Its expected value is estimated by x̄ = 0.252 and its variance by s² = 0.094 (s = 0.307). Because σ is unknown, the t test is used."),
  ...steps([
    ["Hypotheses", "H₀: μ = 0.5; H₁: μ < 0.5 (left-tailed)"],
    ["Assumptions", "σ unknown; n = 67 > 30, so the t test is reasonable although the data is not normal"],
    ["Calculation", "SE = 0.307 / √67 = 0.0375; t = (0.252 minus 0.5) / 0.0375 = -6.606, df = 66"],
    ["P-value and critical value", "P < 0.0001; critical value -1.668"],
    ["Decision", "Reject H₀"],
    ["90% confidence interval", "0.190 to 0.315"],
  ]),
  P("**Finding.** There is sufficient evidence that the average share of negative emotional comments on AI posts is below one half. On a typical post, about one emotional comment in four is negative."),
  H2("4.3. Q3: Do job and ethics posts draw more negativity?"),
  P("Q3 is the main question. It compares two independent groups, as in a two-sample experiment, and is approached in four ways: means (Welch t), categories (chi-square and two-proportion z), probabilities (conditional probability and Bayes' rule) and resampling (permutation test)."),
  ...figure("fig3_negative_share_groups.png", "Figure 3. Negative share per post in the two groups; black lines mark the means", 5.5),
  H3("Welch two-sample t test (main test)"),
  ...steps([
    ["Hypotheses", "H₀: μ₁ = μ₂; H₁: μ₁ > μ₂, where μ₁ is concern and μ₂ other posts"],
    ["Assumptions", "Independent groups; n₁ = 26 ≤ 30 and neither group is normal, so a permutation test checks the result; variances not assumed equal"],
    ["Calculation", "x̄₁ = 0.292, s₁ = 0.327; x̄₂ = 0.212, s₂ = 0.282; SE = 0.0782; t = 1.027, Welch df = 47.8"],
    ["P-value and critical value", "P = 0.155; critical value 1.678"],
    ["Decision", "Fail to reject H₀"],
    ["90% CI for μ₁ minus μ₂", "-0.051 to 0.211 (contains 0)"],
  ]),
  H3("Chi-square test of independence and two-proportion z test"),
  P("Here each post is classified by topic group and mood. Expected counts are row total x column total / grand total; the smallest is 5.91, so the chi-square requirement is met."),
  ...table(["", "Mostly negative", "Mostly positive", "Total"], [
    ["Concern", "8 (expected 5.91)", "18 (expected 20.09)", "26"],
    ["Other", "7 (expected 9.09)", "33 (expected 30.91)", "40"],
    ["Total", "15", "51", "66"],
  ], [22, 28, 28, 22], "Table 7. Observed and expected counts"),
  ...steps([
    ["Chi-square", "χ² = Σ(O minus E)² / E = 1.580, df = 1; P = 0.209; critical value 3.841; fail to reject H₀ (independence)"],
    ["Two-proportion z", "p̂₁ = 8/26 = 0.308, p̂₂ = 7/40 = 0.175, pooled p̄ = 0.227; z = 1.257; P = 0.104; critical value 1.645; fail to reject H₀"],
    ["Consistency check", "z² = 1.580 equals the chi-square statistic, as it should for a 2 x 2 table"],
  ]),
  H3("Conditional probability and Bayes' rule"),
  P("Using the same table, P(N | C) = 8/26 = 0.308 and P(N | not C) = 7/40 = 0.175. By the law of total probability, P(N) = 0.308 x 0.394 + 0.175 x 0.606 = 0.227, matching the direct count. By Bayes' rule, the probability that a mostly negative post is a concern post is P(C | N) = P(N | C) P(C) / P(N) = 0.308 x 0.394 / 0.227 = 0.533. Concern posts make up 39% of the sample but 53% of the mostly negative posts. That looks like a meaningful difference, but the tests above show it is within what chance alone could produce with samples this small."),
  H3("Permutation test and robustness checks"),
  P("The permutation test makes no normality assumption. There are C(66, 26) = 1.65 x 10¹⁸ ways to split the 66 posts into groups of 26 and 40, far too many to list, so the group labels were shuffled 10,000 times and the difference in means recorded each time (Figure 4). A difference at least as large as the observed 0.080 occurred in 14.4% of shuffles, so P = 0.144 and H₀ is not rejected, which agrees with the Welch test. The Mann-Whitney test gives P = 0.373."),
  ...figure("fig4_permutation.png", "Figure 4. Differences in means after shuffling group labels 10,000 times", 5.5),
  P("A further check concerns the labeling. All 26 concern posts were labeled by claude-opus-5-5, while 18 of the 40 other posts are #aiart pilot posts labeled by gpt-6-sol. When the comparison uses only posts labeled by the same model, the other group's mean negative share rises to 0.346, above the concern group's 0.292 (Welch P = 0.715). The small difference in the main test therefore depends on the pilot posts and is not evidence that concern topics draw more negativity."),
  P("**Finding.** There is not sufficient evidence that posts about AI jobs and ethics draw a higher share of negative comments, or are more often mostly negative, than other AI posts. Every method agrees. Because topics were not assigned to posts at random, even a significant difference would show association, not cause."),
  H2("4.4. Q4: Do negative and positive comments get different likes?"),
  P("Let D be, for one post, the mean log(1 + likes) of its negative comments minus that of its positive comments. Comment likes are extremely skewed (median 0, maximum 20,202), so they are logged before averaging. Posts need at least one comment of each kind, giving 54 pairs."),
  ...steps([
    ["Hypotheses", "H₀: μ_d = 0; H₁: μ_d ≠ 0 (two-tailed)"],
    ["Assumptions", "Both measures come from the same post, so the samples are paired; n = 54 > 30 and the differences look normal (P = 0.171)"],
    ["Calculation", "d̄ = 0.186, s_d = 0.747; t = 0.186 / (0.747 / √54) = 1.826, df = 53"],
    ["P-value and critical value", "P = 0.073; critical values ±2.006"],
    ["Decision", "Fail to reject H₀"],
    ["95% CI for μ_d", "-0.018 to 0.390 (contains 0)"],
  ]),
  P("**Finding.** There is not sufficient evidence that negative and positive comments on the same post get different numbers of likes. The sample leans toward negative comments being liked slightly more, but the difference is not significant at the 5% level."),
  H2("4.5. Q5: Does the spread of engagement differ?"),
  H3("Q5a: later posts compared with the pilot value"),
  ...steps([
    ["Hypotheses", "H₀: σ = 1.883 (SD of log ER in the 20 pilot posts); H₁: σ ≠ 1.883"],
    ["Assumptions", "Requires a normal population, which fails for the later posts (P = 0.015); a bootstrap check is added"],
    ["Calculation", "n = 76, s = 2.872; χ² = (n minus 1)s² / σ₀² = 75 x 2.872² / 1.883² = 174.50, df = 75"],
    ["P-value and critical values", "P < 0.0001; critical values 52.94 and 100.84"],
    ["Decision", "Reject H₀"],
    ["95% CI for σ", "2.477 to 3.419"],
    ["Bootstrap (10,000 resamples)", "95% interval for σ: 2.320 to 3.349; 1.883 lies outside, so reject H₀"],
  ]),
  ...figure("fig5_bootstrap.png", "Figure 5. Bootstrap distribution of the later posts' SD; the pilot value lies far outside", 5.5),
  P("**Finding.** There is sufficient evidence that engagement in the later posts is more spread out than in the pilot. The bootstrap, which does not assume normality, agrees. The pilot posts differ from the later ones in hashtag (#aiart only) and labeling model, so the wider spread most likely reflects the broader mix of hashtags rather than a change over time."),
  H3("Q5b: Reels compared with other formats"),
  ...steps([
    ["Hypotheses", "H₀: σ₁² = σ₂²; H₁: σ₁² ≠ σ₂²"],
    ["Assumptions", "Both groups pass the normality check (P = 0.596 and 0.579)"],
    ["Calculation", "Reels: n = 44, s = 3.158; other: n = 52, s = 2.378; F = 3.158² / 2.378² = 1.763, df = 43 and 51"],
    ["P-value and critical values", "P = 0.053; critical values 0.555 and 1.775"],
    ["Decision", "Fail to reject H₀"],
  ]),
  P("**Finding.** There is not sufficient evidence that engagement is more variable for Reels than for photos and carousels. The result is borderline (F is just below the critical value and P is just above 0.05), so a larger sample might show a difference."),
  H2("4.6. Q6: Are engagement measures related?"),
  P("Both relationships use the 95 posts with likes and comments above zero, with every variable logged."),
  ...steps([
    ["Correlation hypotheses", "H₀: ρ = 0; H₁: ρ ≠ 0 (log likes and log comments)"],
    ["Correlation calculation", "Covariance 5.756; r = 0.798; t = r√(n minus 2) / √(1 minus r²) = 12.784, df = 93"],
    ["Correlation decision", "P < 0.0001; critical values ±1.986; reject H₀"],
    ["Regression hypotheses", "H₀: β₁ = 0; H₁: β₁ ≠ 0 (log followers predicting log likes)"],
    ["Regression calculation", "log likes = 3.144 + 0.470 log followers; R² = 0.172; SE(b₁) = 0.107; t = 4.390"],
    ["Regression decision", "P < 0.0001; reject H₀; 95% CI for β₁: 0.258 to 0.683"],
    ["Residuals", "Normal (P = 0.110)"],
  ]),
  ...figure("fig6_regression.png", "Figure 6. Log followers against log likes with the fitted regression line", 5.5),
  P("**Finding.** There is sufficient evidence that likes and comments rise together (a strong correlation, r = 0.80) and that accounts with more followers get more likes. The slope of 0.47 on the log scale means a 1% increase in followers goes with only about a 0.47% increase in likes, and followers explain just 17% of the variation in likes: content and virality matter more than audience size. These are associations, not causes."),
);

// 5 Errors
body.push(H1("5. TYPE I AND TYPE II ERRORS"),
  P("A Type I error rejects a true H₀ (its probability is α = 0.05); a Type II error fails to reject a false H₀ (probability β, and power = 1 minus β). Table 8 states what each error would mean here and which one could have occurred given the decision."),
  ...table(["Test", "Type I error would mean", "Type II error would mean", "Decision", "Possible error"], [
    ["Q1", "Claiming a positive majority that does not exist", "Missing a real positive majority", "Reject", "Type I"],
    ["Q2", "Claiming the negative share is below half when it is not", "Missing a share below half", "Reject", "Type I"],
    ["Q3 Welch", "Claiming concern topics draw more negativity when they do not", "Missing real extra negativity", "Fail to reject", "Type II"],
    ["Q3 chi-square", "Claiming mood depends on topic when it does not", "Missing a real dependence", "Fail to reject", "Type II"],
    ["Q4", "Claiming likes differ by comment mood when they do not", "Missing a real difference in likes", "Fail to reject", "Type II"],
    ["Q5a", "Claiming the spread differs from the pilot when it does not", "Missing a real difference", "Reject", "Type I"],
    ["Q5b", "Claiming the spread differs by format when it does not", "Missing a real difference", "Fail to reject", "Type II"],
    ["Q6", "Claiming a relationship that does not exist", "Missing a real relationship", "Reject", "Type I"],
  ], [12, 30, 26, 14, 14], "Table 8. Type I and Type II errors by test"),
  P("**Power.** For Q1, if the true proportion were 0.60, the test would detect it with probability 0.497 (β = 0.503). For Q2, a true mean of 0.40 would be detected with probability about 0.85. For the Q3 Welch test, a true difference of 0.15 would be detected with probability only about 0.61. Q3 therefore has a real risk of a Type II error: with 26 and 40 posts, a moderate difference could be missed, so its result should be read as \"no evidence of a difference\", not \"no difference\"."),
  P("**Many tests.** Ten main tests were run. If every H₀ were true, the chance that at least one would be rejected by luck is 1 minus 0.95¹⁰ = 0.40. Applying the Bonferroni correction (α = 0.05 / 10 = 0.005), five tests still reject H₀: Q1, Q2, Q5a, and both Q6 tests. None of the conclusions changes."),
);

// 6 Discussion
body.push(H1("6. DISCUSSION AND IMPLICATIONS"),
  P("Taken together, the results suggest that Instagram's reaction to AI is closer to hype than to concern. Most posts are mostly positive (Q1), and on a typical post only about a quarter of emotional comments are negative (Q2). Contrary to what might be expected, posts about AI and jobs or ethics did not draw significantly more negativity than posts about AI art, memes, tools or news (Q3), and the small difference that appeared disappears when only posts labeled by the same model are compared. Negative comments were not liked differently from positive ones (Q4)."),
  P("Engagement behaves very unevenly. A few posts from small accounts went viral, which makes the raw engagement rate unusable without a log transformation, and engagement in the broader sample is far more spread out than in the #aiart pilot (Q5a). Follower count does predict likes, but weakly: the slope of 0.47 and R² of 0.17 show that what a post shows matters more than how big the account is (Q6). For creators this means that audience size alone does not guarantee engagement, and for researchers it means that engagement rates from AI hashtags must be handled on a log scale and compared with care."),
);

// 7 Limitations
body.push(H1("7. LIMITATIONS"),
  bullet("**Sampling.** The posts are not a simple random sample. They come from nine hashtag pages over two weeks, so the results describe these hashtags at that time, not Instagram as a whole."),
  bullet("**Labeling.** Two AI models labeled the data and there was no hand check. The Q3 same-labeler check shows that the labeler can change a comparison."),
  bullet("**Hypotheses after exploration.** The results behind Q1, Q2 and Q5 were seen while exploring the data, before the hypotheses were finalised, so those tests confirm patterns rather than test predictions made in advance."),
  bullet("**Multiple testing.** Running many tests raises the chance of at least one false rejection; the Bonferroni check in Section 5 addresses this."),
  bullet("**Assumptions.** Several tests need normality that the data does not meet (Q3, Q5a). Resampling and non-parametric checks are reported alongside them."),
  bullet("**Causation.** Topics, formats and follower counts were not assigned at random, so differences and relationships show association, not cause."),
  bullet("**Small groups.** With 26 concern posts, Q3 has limited power to detect moderate differences."),
);

// 8 Conclusion
body.push(H1("8. CONCLUSION"),
  P("This study applied hypothesis testing to 104 Instagram posts about AI and their 5,425 comments. At α = 0.05, there is sufficient evidence that most AI posts receive mostly positive reactions and that the average negative share is well below one half. There is no evidence that posts about AI jobs and ethics draw more negativity than other AI posts, no evidence that negative comments are liked differently, and no evidence that Reels have a different spread of engagement. Engagement is far more variable in the full sample than in the pilot, and it is strongly linked across likes and comments but only weakly linked to follower count. The answer to the title question, on this evidence, is closer to hype than to concern."),
);

// Appendices
body.push(H1("APPENDIX A. POISSON GOODNESS-OF-FIT TEST"),
  P("This appendix covers the Poisson distribution and its CDF. Let X be the number of hashtags in a post. If hashtags were added independently at a constant rate, X would follow a Poisson distribution with λ estimated by the sample mean, 4.798. The sample variance is 16.570, so the variance is 3.45 times the mean, while a Poisson distribution has variance equal to its mean."),
  ...table(["Hashtags", "Observed", "Expected (Poisson)"], [
    ["0 to 2", "24", "14.84"], ["3", "5", "15.79"], ["4", "8", "18.94"], ["5", "52", "18.17"], ["6", "2", "14.53"],
    ["7", "1", "9.96"], ["8", "2", "5.97"], ["9 or more", "10", "5.79"],
  ], [34, 33, 33], "Table A1. Observed and expected counts (bins merged so every expected count is at least 5)"),
  ...steps([
    ["Hypotheses", "H₀: X follows a Poisson distribution; H₁: it does not"],
    ["Calculation", "χ² = Σ(O minus E)² / E = 106.87, df = 8 bins minus 1 minus 1 estimated parameter = 6"],
    ["P-value and critical value", "P < 0.0001; critical value 12.592"],
    ["Decision", "Reject H₀"],
  ]),
  ...figure("fig7_poisson.png", "Figure A1. Observed hashtag counts against the Poisson model", 5.8),
  P("**Finding.** There is sufficient evidence that hashtags per post do not follow a Poisson distribution. Half of all posts use exactly five hashtags, which a Poisson model cannot produce; this most likely reflects Instagram's limit on hashtags per post. The workbook also lists P(X = k) and the CDF P(X ≤ k) for k = 0 to 15."),
  H1("APPENDIX B. PROPORTION OF REELS"),
  ...steps([
    ["Hypotheses", "H₀: p = 0.5; H₁: p ≠ 0.5, where p is the proportion of Reels"],
    ["Calculation", "x = 45, n = 104, p̂ = 0.433; z = -1.373"],
    ["P-value and critical values", "P = 0.170; critical values ±1.960"],
    ["Decision", "Fail to reject H₀; 95% CI 0.337 to 0.528"],
    ["Power", "If the true proportion were 0.60, power would be only 0.532"],
  ]),
  P("**Finding.** There is not sufficient evidence that the proportion of Reels differs from one half. Because power is low, this does not show that the proportion equals one half."),
  H1("APPENDIX C. RESAMPLING DETAILS"),
  P("**Permutation test (Q3).** The 66 negative shares were pooled and randomly split into groups of 26 and 40 ten thousand times (numpy random generator, seed 2026). For each split the difference in means was recorded. The P-value is the share of splits with a difference at least as large as the observed 0.080: 0.144."),
  P("**Bootstrap (Q5a).** The 76 log ER values of the later posts were resampled with replacement ten thousand times (seed 2026), each resample the same size as the original, and the standard deviation recorded. The 2.5th and 97.5th percentiles, 2.320 and 3.349, form the 95% bootstrap interval. All resampled values are stored in the workbook so the intervals and P-values recalculate in Excel."),
  H1("APPENDIX D. CATEGORY MAPPINGS"),
  ...table(["Content type", "Topic group"], [
    ["ai_jobs", "concern"], ["ai_ethics_fear", "concern"], ["ai_art", "creative"], ["ai_humor_memes", "creative"],
    ["ai_tools_promo", "practical"], ["ai_news_hype", "practical"], ["other", "no group (excluded from group comparisons)"],
  ], [40, 60], "Table D1. Content types and topic groups"),
  ...table(["Emotion", "Valence", "Comments"], [
    ["admiration, joy, excitement, longing", "positive", "2,094"],
    ["skepticism, anger, fear, sadness", "negative", "691"],
    ["surprise, neutral, prompt_request, spam_promo", "excluded", "2,573"],
    ["no label", "unlabeled", "67"],
  ], [50, 20, 30], "Table D2. Comment emotions and valence"),
  P("Longing (wanting what is shown) counts as positive. Moving it to excluded leaves the 51 of 67 split in Q1 unchanged."),
  H1("APPENDIX E. EXCEL WORKBOOK GUIDE"),
  P("All calculations are in the workbook Hypothesis_Testing_AI_Instagram.xlsx. The Story sheet presents the study in the same four chapters as this report (the mood, the topic, rewarding negativity and engagement), and every question sheet opens and closes with a short note on where it fits. Every statistic, P-value, critical value, decision and finding is a live formula, so changing an input such as α, the emotion mapping or the minimum number of comments updates every test. Values that Excel cannot compute (Shapiro-Wilk P-values, the Mann-Whitney test and the resampled values) were calculated in Python and are marked in blue with a note."),
  ...table(["Sheet", "Contents"], [
    ["README, Story, Summary", "Overview; the study told as four chapters with live answers and links; one-table summary of every test"],
    ["Course_Coverage", "Every course topic, the sheet where it is applied and how it serves the story"],
    ["Step1_Problem_Data", "Problem, variables, descriptive statistics, events and probabilities, normality checks, charts"],
    ["Step2_3_Hypotheses", "Hypotheses, assumptions and test selection, test statistics, decision rule"],
    ["Q1 to Q6 sheets", "One question per sheet: calculation, P-value, critical value, decision, finding, errors"],
    ["Errors_Limitations", "Type I and II errors per test, multiple-testing calculation, limitations"],
    ["Appendix_A_Poisson, Appendix_B_Reels", "Appendix tests"],
    ["Mapping", "Topic and emotion mappings and analysis inputs"],
    ["Raw_Posts, Raw_Comments", "Data exactly as scraped"],
    ["Clean_Posts, Clean_Comments, Post_Emotion", "Cleaned data and per-post measures"],
  ], [35, 65], "Table E1. Workbook sheets"),
  P("Main Excel functions used: NORMSDIST and NORMSINV (z tests), TDIST and TINV (t tests), CHIDIST and CHIINV (chi-square tests), FDIST and FINV (F test), BINOMDIST (exact binomial), POISSON (Poisson probabilities and CDF), CORREL, COVAR, SLOPE, INTERCEPT, RSQ, STEYX and DEVSQ (correlation and regression)."),
  H1("APPENDIX F. REPRODUCIBILITY"),
  P("The data files are in the project's data folder (posts_labeled.csv and comments_labeled.csv for the analysis, posts.csv and comments.csv for the raw scrape). The workbook is rebuilt with scraper/build_submission_workbook.py, the figures with scraper/make_report_figures.py and this report with scraper/build_report.js. Resampling uses the fixed seed 2026, so rerunning the scripts reproduces every number."),
);

// ---------- document ----------
const doc = new Document({
  creator: "Statistics final project",
  title: "Hype or Concern? How Instagram Reacts to AI",
  features: { updateFields: true },
  styles: {
    default: { document: { run: { font: FONT, size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 30, bold: true, color: "1F3864" }, paragraph: { spacing: { before: 240, after: 200 }, keepNext: true, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 25, bold: true, color: "1F3864" }, paragraph: { spacing: { before: 240, after: 120 }, keepNext: true, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 22, bold: true, italics: true }, paragraph: { spacing: { before: 180, after: 100 }, keepNext: true, outlineLevel: 2 } },
    ],
  },
  numbering: { config: [{ reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
    style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] }] },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], size: 18, color: "555555" })] })] }) },
    children: body,
  }],
});
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(OUT, buf); console.log("saved", OUT); });
