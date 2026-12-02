"""Figures for the final report. Usage: python3 scraper/make_report_figures.py <project_root>"""
import sys, numpy as np, pandas as pd
from scipy import stats
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

ROOT = sys.argv[1]; OUT = f"{ROOT}/report_figures"
BLUE, ORANGE, INK, MUTED, GRID = "#257de0", "#f47230", "#191919", "#666666", "#e6e6e6"
plt.rcParams.update({"font.family": "Arial", "font.size": 10, "axes.edgecolor": MUTED, "axes.labelcolor": INK,
                     "xtick.color": MUTED, "ytick.color": MUTED, "axes.spines.top": False, "axes.spines.right": False,
                     "axes.grid": True, "grid.color": GRID, "grid.linewidth": 0.6, "axes.axisbelow": True})
SEED, B = 2026, 10000
p = pd.read_csv(f"{ROOT}/data/posts_labeled.csv"); c = pd.read_csv(f"{ROOT}/data/comments_labeled.csv")
p["er"] = (p.likes + p.comments) / p.followers; p["log_er"] = np.log(p.er.where(p.er > 0))
POS = {"admiration", "joy", "excitement", "longing"}; NEG = {"skepticism", "anger", "fear", "sadness"}
c["val"] = np.select([c.emotion.isin(POS), c.emotion.isin(NEG)], ["pos", "neg"], default="x")
k = c[c.val != "x"].groupby("post_url").val.value_counts().unstack(fill_value=0); k["n"] = k.pos + k.neg
k = k[k.n >= 5]; k["share"] = k.neg / k.n
G = {"ai_jobs": "concern", "ai_ethics_fear": "concern", "ai_art": "other", "ai_humor_memes": "other", "ai_tools_promo": "other", "ai_news_hype": "other"}
k = k.join(p.set_index("url")[["content_type"]]); k["grp"] = k.content_type.map(G); g = k.dropna(subset=["grp"])

def save(fig, name):
    fig.savefig(f"{OUT}/{name}.png", dpi=200, bbox_inches="tight", facecolor="white"); plt.close(fig)

# Fig 1 histograms
fig, ax = plt.subplots(1, 2, figsize=(8, 3))
ax[0].hist(p.er.dropna(), bins=30, color=BLUE, edgecolor="white", linewidth=1)
ax[0].set(title="Engagement rate", xlabel="(likes + comments) / followers", ylabel="Posts")
ax[1].hist(p.log_er.dropna(), bins=np.arange(-9, 6.1, 1.5), color=BLUE, edgecolor="white", linewidth=1)
ax[1].set(title="Log engagement rate", xlabel="log ER")
for a in ax: a.title.set_fontsize(11)
save(fig, "fig1_engagement_hist")

# Fig 2 mood by topic group
ct = pd.crosstab(g.grp, np.where(g.neg > g.pos, "Mostly negative", "Mostly positive"))
fig, ax = plt.subplots(figsize=(6, 2.6))
left = np.zeros(2)
for col, colr in (("Mostly positive", BLUE), ("Mostly negative", ORANGE)):
    vals = ct[col].to_numpy(); share = vals / ct.sum(axis=1).to_numpy()
    ax.barh(["Concern (jobs, ethics)", "Other (art, memes, tools, news)"], share, left=left, color=colr, edgecolor="white", linewidth=2, label=col)
    for i, (l, s_, v) in enumerate(zip(left, share, vals)):
        ax.text(l + s_ / 2, i, f"{v} posts", ha="center", va="center", color="white" if colr == BLUE else INK, fontsize=9)
    left += share
ax.set_xlim(0, 1); ax.set_xlabel("Share of posts"); ax.grid(axis="y", visible=False)
ax.legend(ncol=2, frameon=False, loc="upper center", bbox_to_anchor=(0.5, 1.25))
save(fig, "fig2_mood_by_topic")

# Fig 3 negative share by group
fig, ax = plt.subplots(figsize=(6, 3))
rng = np.random.default_rng(1)
for i, (lab, grp, colr) in enumerate((("Concern", "concern", ORANGE), ("Other", "other", BLUE))):
    y = g[g.grp == grp].share
    ax.scatter(y, i + rng.uniform(-0.15, 0.15, len(y)), s=28, color=colr, alpha=0.8, edgecolor="white", linewidth=0.8)
    ax.plot([y.mean()] * 2, [i - 0.3, i + 0.3], color=INK, linewidth=2)
    ax.text(y.mean(), i + 0.38, f"mean {y.mean():.3f} (n = {len(y)})", ha="center", fontsize=9, color=INK)
ax.set_yticks([0, 1], ["Concern", "Other"]); ax.set_ylim(-0.6, 1.7); ax.set_xlabel("Negative share of emotional comments per post")
ax.grid(axis="y", visible=False)
save(fig, "fig3_negative_share_groups")

# Fig 4 permutation
ga, gb = g[g.grp == "concern"].share, g[g.grp == "other"].share
vals, n1 = g.share.to_numpy(), len(ga); r = np.random.default_rng(SEED); perm = np.empty(B)
for i in range(B):
    idx = r.permutation(len(vals)); perm[i] = vals[idx[:n1]].mean() - vals[idx[n1:]].mean()
obs = ga.mean() - gb.mean()
fig, ax = plt.subplots(figsize=(6, 2.8))
ax.hist(perm, bins=50, color=BLUE, edgecolor="white", linewidth=0.5)
ax.axvline(obs, color=ORANGE, linewidth=2); ax.text(obs, ax.get_ylim()[1] * 0.92, f"  observed {obs:.3f}\n  P = {(perm >= obs - 1e-12).mean():.3f}", color=INK, fontsize=9, va="top")
ax.set(xlabel="Difference in mean negative share under shuffled labels", ylabel="Permutations")
save(fig, "fig4_permutation")

# Fig 5 bootstrap
lx_ = p.loc[p.model == "claude-opus-5-5", "log_er"].dropna().to_numpy(); s0 = p.loc[p.model == "gpt-6-sol", "log_er"].dropna().std()
r2 = np.random.default_rng(SEED); boot = np.array([r2.choice(lx_, len(lx_), replace=True).std(ddof=1) for _ in range(B)])
lo, hi = np.percentile(boot, [2.5, 97.5])
fig, ax = plt.subplots(figsize=(6, 2.8))
ax.hist(boot, bins=50, color=BLUE, edgecolor="white", linewidth=0.5)
ax.axvspan(lo, hi, color=BLUE, alpha=0.08)
ax.axvline(s0, color=ORANGE, linewidth=2); ax.text(s0, ax.get_ylim()[1] * 0.92, f"  pilot SD {s0:.2f}", color=INK, fontsize=9, va="top")
ax.text((lo + hi) / 2, ax.get_ylim()[1] * 0.98, f"95% interval {lo:.2f} to {hi:.2f}", ha="center", fontsize=9, color=INK, va="top")
ax.set(xlabel="Bootstrap SD of log ER, later posts", ylabel="Resamples")
save(fig, "fig5_bootstrap")

# Fig 6 regression
q = p[(p.likes > 0) & (p.comments > 0)].dropna(subset=["likes"])
x, y = np.log(q.followers), np.log(q.likes); lr = stats.linregress(x, y)
fig, ax = plt.subplots(figsize=(6, 3.4))
ax.scatter(x, y, s=28, color=BLUE, alpha=0.8, edgecolor="white", linewidth=0.8)
xs = np.linspace(x.min(), x.max(), 50); ax.plot(xs, lr.intercept + lr.slope * xs, color=ORANGE, linewidth=2)
ax.text(xs[-1], lr.intercept + lr.slope * xs[-1], f"  fitted line\n  slope {lr.slope:.2f}, R² {lr.rvalue**2:.2f}", fontsize=9, color=INK, va="center")
ax.set(xlabel="log followers", ylabel="log likes")
save(fig, "fig6_regression")

# Fig 7 Poisson
lam = p.hashtag_count.mean(); ks = np.arange(0, 16)
obsk = [(p.hashtag_count == kk).sum() for kk in ks]; expk = len(p) * stats.poisson.pmf(ks, lam)
fig, ax = plt.subplots(figsize=(6.5, 2.8))
ax.bar(ks - 0.2, obsk, width=0.4, color=BLUE, label="Observed", edgecolor="white", linewidth=1)
ax.bar(ks + 0.2, expk, width=0.4, color=ORANGE, label=f"Poisson expected (λ = {lam:.2f})", edgecolor="white", linewidth=1)
ax.set(xlabel="Hashtags per post", ylabel="Posts", xticks=ks); ax.legend(frameon=False); ax.grid(axis="x", visible=False)
ax.text(5, obsk[5] + 1, str(obsk[5]), ha="center", fontsize=9, color=INK)
save(fig, "fig7_poisson")
print("ok")
