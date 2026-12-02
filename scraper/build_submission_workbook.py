"""Build the final-term hypothesis testing workbook.

Usage: python3 scraper/build_submission_workbook.py <project_root> <output.xlsx>
Structure follows one overall problem: Problem, hypotheses, assumptions, calculation,
P-value and critical value, decision, finding, Type I and II errors, limitations.
"""
import sys
import numpy as np
import pandas as pd
from scipy import stats
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, ScatterChart, Reference, Series
from openpyxl.workbook.properties import CalcProperties

ROOT, OUT = sys.argv[1], sys.argv[2]

posts_raw = pd.read_csv(f"{ROOT}/data/posts.csv")
comments_raw = pd.read_csv(f"{ROOT}/data/comments.csv")
posts = pd.read_csv(f"{ROOT}/data/posts_labeled.csv")
comments = pd.read_csv(f"{ROOT}/data/comments_labeled.csv")

NP, NC = len(posts), len(comments)
P_LAST, C_LAST = NP + 1, NC + 1
SEED, B = 2026, 10000

# ---------------- styles ----------------
FONT = "Arial"
f_norm = Font(name=FONT, size=10)
f_bold = Font(name=FONT, size=10, bold=True)
f_head = Font(name=FONT, size=10, bold=True, color="FFFFFF")
f_title = Font(name=FONT, size=14, bold=True)
f_sub = Font(name=FONT, size=11, bold=True, color="1F3864")
f_input = Font(name=FONT, size=10, color="0000FF")
f_link = Font(name=FONT, size=10, color="008000")
f_note = Font(name=FONT, size=9, italic=True, color="555555")
fill_head = PatternFill("solid", fgColor="1F3864")
fill_sec = PatternFill("solid", fgColor="D9E1F2")
fill_key = PatternFill("solid", fgColor="FFF2CC")
thin = Side(style="thin", color="BFBFBF")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
wrap = Alignment(wrap_text=True, vertical="top")
fill_story = PatternFill("solid", fgColor="E2EFDA")
f_story = Font(name=FONT, size=10, bold=True, color="375623")


def clean(v):
    if isinstance(v, float) and np.isnan(v):
        return None
    if isinstance(v, np.integer):
        return int(v)
    if isinstance(v, np.floating):
        return float(v)
    if isinstance(v, np.bool_):
        return bool(v)
    if isinstance(v, str):
        return ILLEGAL_CHARACTERS_RE.sub("", v)
    return v


def setv(c, v, font=f_norm):
    v = clean(v)
    c.value = v
    if isinstance(v, str) and v.startswith("="):
        c.data_type = "s"          # literal text, never a formula
    c.font = font
    return c


def header_row(ws, headers, row=1, col=1, freeze=True):
    for j, h in enumerate(headers, col):
        c = ws.cell(row=row, column=j, value=h)
        c.font, c.fill, c.border = f_head, fill_head, box
        c.alignment = Alignment(wrap_text=True, vertical="center")
    if freeze:
        ws.freeze_panes = ws.cell(row=row + 1, column=1)


def dump_df(ws, df, widths=None):
    header_row(ws, list(df.columns))
    for i, rec in enumerate(df.itertuples(index=False), 2):
        for j, v in enumerate(rec, 1):
            setv(ws.cell(row=i, column=j), v)
    for j, col in enumerate(df.columns, 1):
        ws.column_dimensions[get_column_letter(j)].width = (widths or {}).get(col, min(max(len(str(col)) + 2, 12), 30))


def table(ws, r, c, headers, rows, fmts=None, widths=None):
    """Write a small table; strings starting with '=' are formulas. Returns next free row."""
    header_row(ws, headers, row=r, col=c, freeze=False)
    for i, rowvals in enumerate(rows, r + 1):
        for j, v in enumerate(rowvals):
            cell = ws.cell(row=i, column=c + j, value=v)
            cell.font = f_norm
            cell.border = box
            cell.alignment = wrap
            if fmts and fmts[j]:
                cell.number_format = fmts[j]
    if widths:
        for j, w in enumerate(widths):
            ws.column_dimensions[get_column_letter(c + j)].width = w
    return r + len(rows) + 2


def style_chart(ch):
    ch.roundedCorners = False
    if ch.legend is not None:
        ch.legend.overlay = False
    if ch.title is not None:
        ch.title.overlay = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False


class Sheet:
    """label | value | note rows. {key} inside formulas resolves to that key's value cell."""

    def __init__(self, ws, title, subtitle=None):
        self.ws, self.keys, self.pending = ws, {}, []
        ws["A1"], ws["A1"].font = title, f_title
        if subtitle:
            ws["A2"], ws["A2"].font = subtitle, f_note
        self.r = 4
        for col, w in zip("ABC", (36, 22, 88)):
            ws.column_dimensions[col].width = w
        ws.sheet_view.showGridLines = False

    def section(self, text):
        for col in "ABC":
            self.ws[f"{col}{self.r}"].fill = fill_sec
        self.ws[f"A{self.r}"], self.ws[f"A{self.r}"].font = text, f_bold
        self.r += 1

    def row(self, label, value=None, note=None, key=None, fmt=None, kind="calc", hl=False):
        ws, r = self.ws, self.r
        ws[f"A{r}"], ws[f"A{r}"].font, ws[f"A{r}"].alignment = label, f_norm, wrap
        if value is not None:
            self.pending.append((f"B{r}", value, kind, fmt, hl))
        if note:
            ws[f"C{r}"], ws[f"C{r}"].font, ws[f"C{r}"].alignment = note, f_note, wrap
        if key:
            self.keys[key] = f"$B${r}"
        self.r += 1

    def text(self, text, bold=False):
        ws = self.ws
        ws.merge_cells(f"A{self.r}:C{self.r}")
        ws[f"A{self.r}"] = text
        ws[f"A{self.r}"].font = f_bold if bold else f_norm
        ws[f"A{self.r}"].alignment = wrap
        ws.row_dimensions[self.r].height = max(15, 14 * (len(text) // 130 + 1))
        self.r += 1

    def gap(self):
        self.r += 1

    def story(self, chapter, why):
        """Box at the top of a sheet: where this sheet sits in the overall story."""
        ws = self.ws
        for col in "ABC":
            ws[f"{col}{self.r}"].fill = fill_story
        ws[f"A{self.r}"], ws[f"A{self.r}"].font = f"WHERE THIS FITS IN THE STORY: {chapter}", f_story
        self.r += 1
        ws.merge_cells(f"A{self.r}:C{self.r}")
        ws[f"A{self.r}"], ws[f"A{self.r}"].font, ws[f"A{self.r}"].alignment = why, f_norm, wrap
        ws[f"A{self.r}"].fill = fill_story
        ws.row_dimensions[self.r].height = max(30, 15 * (len(why) // 120 + 1))
        self.r += 2

    def ending(self, formula, next_sheet=None, next_label=None):
        """Box at the bottom: what the result means for the story (live formula) and a link onward."""
        ws = self.ws
        self.r += 1
        for col in "ABC":
            ws[f"{col}{self.r}"].fill = fill_story
        ws[f"A{self.r}"], ws[f"A{self.r}"].font = "WHAT THIS MEANS FOR THE STORY", f_story
        self.r += 1
        ws.merge_cells(f"A{self.r}:C{self.r}")
        self.pending.append((f"A{self.r}", formula, "story", None, False))
        ws.row_dimensions[self.r].height = 60
        self.r += 1
        if next_sheet:
            link(ws[f"A{self.r}"], next_sheet, f"Next: {next_label}  >")
            self.r += 1

    def finish(self):
        for ref, value, kind, fmt, hl in self.pending:
            if isinstance(value, str):
                value = value.format(**self.keys)
            c = self.ws[ref]
            c.value = value
            if kind == "story":
                c.font, c.fill = f_norm, fill_story
                c.alignment = Alignment(wrap_text=True, vertical="top")
                continue
            c.font = {"input": f_input, "link": f_link}.get(kind, f_norm)
            c.alignment = Alignment(horizontal="right", vertical="top", wrap_text=True)
            c.border = box
            if fmt:
                c.number_format = fmt
            if kind == "input" or hl:
                c.fill = fill_key
        return self.keys


def link(cell, sheet, label):
    cell.value = label
    cell.hyperlink = f"#'{sheet}'!A1"
    cell.font = Font(name=FONT, size=10, color="0563C1", underline="single")


def lit(text):
    """Excel string constant, split so no piece exceeds 255 characters."""
    parts = [text[i:i + 200] for i in range(0, len(text), 200)] or [""]
    return "&".join('"' + x.replace('"', '""') + '"' for x in parts)


def P_(sheet_key):
    """Format a P-value for story text."""
    return f'IF({sheet_key}<0.001,"< 0.001","= "&TEXT({sheet_key},"0.000"))'


def steps_errors(s, type1, type2):
    s.section("Type I and Type II errors")
    s.row("Type I error (reject a true H0)", type1)
    s.row("Type II error (fail to reject a false H0)", type2)


def decision_rows(s, pv, stat_rule, label=""):
    s.row(f"Decision{label}, P-value method", f'=IF({{{pv}}}<={{a}},"Reject H0","Fail to reject H0")',
          "Reject H0 if P-value <= alpha.", key=f"dec{label}", hl=True)
    s.row(f"Decision{label}, critical value method", f'=IF({stat_rule},"Reject H0","Fail to reject H0")')


def finding_row(s, pv, claim, label=""):
    s.row(f"Plain-language finding{label}",
          f'=IF({{{pv}}}<={{a}},"There is sufficient evidence that {claim}.","There is not sufficient evidence that {claim}.")',
          key=f"find{label}")


# ================= Python reference values (also used for hardcoded cells) =================
POS = {"admiration", "joy", "excitement", "longing"}
NEG = {"skepticism", "anger", "fear", "sadness"}
GROUP = {"ai_art": "other", "ai_humor_memes": "other", "ai_tools_promo": "other", "ai_news_hype": "other",
         "ai_jobs": "concern", "ai_ethics_fear": "concern"}
posts["er"] = (posts.likes + posts.comments) / posts.followers
posts["log_er"] = np.log(posts.er.where(posts.er > 0))
cm = comments.copy()
cm["val"] = np.select([cm.emotion.isin(POS), cm.emotion.isin(NEG)], ["pos", "neg"], default="x")
cm["ll"] = np.log1p(cm.comment_likes)
cnt = cm[cm.val != "x"].groupby("post_url").val.value_counts().unstack(fill_value=0)
cnt["n"] = cnt.pos + cnt.neg
inc = cnt[cnt.n >= 5].copy()
inc["share"] = inc.neg / inc.n
inc = inc.join(posts.set_index("url")[["content_type", "model"]])
inc["grp"] = inc.content_type.map(GROUP)
g = inc.dropna(subset=["grp"])
ga, gb = g[g.grp == "concern"].share, g[g.grp == "other"].share
# permutation test (Q3)
rng = np.random.default_rng(SEED)
vals, n1 = g.share.to_numpy(), len(ga)
perm = np.empty(B)
for i in range(B):
    idx = rng.permutation(len(vals))
    perm[i] = vals[idx[:n1]].mean() - vals[idx[n1:]].mean()
obs_diff = ga.mean() - gb.mean()
perm_p = (perm >= obs_diff - 1e-12).mean()
# same labeler check
gb_l = g[(g.grp == "other") & (g.model == "claude-opus-5-5")].share
sens = stats.ttest_ind(ga, gb_l, equal_var=False, alternative="greater")
mw = stats.mannwhitneyu(ga, gb, alternative="greater")
# paired (Q4)
ml = cm[cm.val != "x"].groupby(["post_url", "val"]).ll.mean().unstack()
pairs = ml.join(cnt[["pos", "neg"]], rsuffix="_n").dropna(subset=["pos", "neg"])
pairs = ml.dropna()
dpair = pairs.neg - pairs.pos
# bootstrap (Q5a)
later_x = posts.loc[posts.model == "claude-opus-5-5", "log_er"].dropna().to_numpy()
pilot_x = posts.loc[posts.model == "gpt-6-sol", "log_er"].dropna().to_numpy()
rng2 = np.random.default_rng(SEED)
boot = np.array([rng2.choice(later_x, size=len(later_x), replace=True).std(ddof=1) for _ in range(B)])
reel_x = posts.loc[posts.format == "reel", "log_er"].dropna()
oth_x = posts.loc[posts.format != "reel", "log_er"].dropna()
# Q6
q6 = posts[(posts.likes > 0) & (posts.comments > 0)].dropna(subset=["likes"])
lx, ly, lc = np.log(q6.followers), np.log(q6.likes), np.log(q6.comments)
lr = stats.linregress(lx, ly)
resid = ly - (lr.intercept + lr.slope * lx)

SW = {
    "later": stats.shapiro(later_x).pvalue, "pilot": stats.shapiro(pilot_x).pvalue,
    "share": stats.shapiro(inc.share).pvalue, "concern": stats.shapiro(ga).pvalue, "other": stats.shapiro(gb).pvalue,
    "diff": stats.shapiro(dpair).pvalue, "reel": stats.shapiro(reel_x).pvalue, "nonreel": stats.shapiro(oth_x).pvalue,
    "resid": stats.shapiro(resid).pvalue,
}
SWNOTE = "Shapiro-Wilk p-value computed in Python (scipy.stats.shapiro); Excel has no built-in normality test. Hardcoded."

wb = Workbook()
rd = wb.active
rd.title = "README"
summary_ws = wb.create_sheet("Summary")

# ================= data sheets (created now, ordered last at the end) =================
mp = wb.create_sheet("Mapping")
mp["A1"], mp["A1"].font = "Content type to topic group", f_sub
mp["D1"], mp["D1"].font = "Comment emotion to valence", f_sub
mp["G1"], mp["G1"].font = "Inputs used by the analysis", f_sub
header_row(mp, ["content_type", "topic_group"], row=2, col=1, freeze=False)
header_row(mp, ["emotion", "valence"], row=2, col=4, freeze=False)
header_row(mp, ["input", "value"], row=2, col=7, freeze=False)
topic_map = [("ai_art", "creative"), ("ai_humor_memes", "creative"), ("ai_tools_promo", "practical"),
             ("ai_news_hype", "practical"), ("ai_jobs", "concern"), ("ai_ethics_fear", "concern")]
for i, (a_, b_) in enumerate(topic_map, 3):
    setv(mp.cell(row=i, column=1), a_)
    setv(mp.cell(row=i, column=2), b_, f_input)
emo_map = [("admiration", "positive"), ("joy", "positive"), ("excitement", "positive"), ("longing", "positive"),
           ("skepticism", "negative"), ("anger", "negative"), ("fear", "negative"), ("sadness", "negative"),
           ("surprise", "excluded"), ("neutral", "excluded"), ("prompt_request", "excluded"), ("spam_promo", "excluded")]
for i, (a_, b_) in enumerate(emo_map, 3):
    setv(mp.cell(row=i, column=4), a_)
    setv(mp.cell(row=i, column=5), b_, f_input)
EMO_END = 2 + len(emo_map)
setv(mp["G3"], "Minimum emotional comments for a post to count")
setv(mp["H3"], 5, f_input); mp["H3"].fill = fill_key
setv(mp["G4"], "Minimum comments of EACH valence for Q4 (paired)")
setv(mp["H4"], 1, f_input); mp["H4"].fill = fill_key
mp["A10"], mp["A10"].font = "Posts with content type 'other' have no topic group.", f_note
mp[f"D{EMO_END + 2}"] = ("Longing (wanting what is shown) counts as positive. Surprise is excluded because its direction "
                         "is ambiguous. Blue cells are choices; every sheet updates when they change.")
mp[f"D{EMO_END + 2}"].font = f_note
for col, w in zip("ABCDEFGH", (18, 13, 3, 16, 11, 3, 46, 8)):
    mp.column_dimensions[col].width = w
MIN_EMO, MIN_EACH = "Mapping!$H$3", "Mapping!$H$4"

ws_rp = wb.create_sheet("Raw_Posts")
dump_df(ws_rp, posts_raw, {"url": 40, "caption": 50, "metric_bar_raw": 30})
ws_rc = wb.create_sheet("Raw_Comments")
dump_df(ws_rc, comments_raw, {"text": 60, "post_url": 40})

# ---- Clean_Posts ----
cp = wb.create_sheet("Clean_Posts")
cp_cols = ["shortcode", "url", "username", "hashtag", "date", "format", "likes_hidden", "likes", "comments",
           "followers", "hashtag_count", "content_type", "label_model", "sample_group", "topic_group", "is_reel",
           "engagement_rate", "log_er", "log_er_pilot", "log_er_later", "log_er_reel", "log_er_other_format",
           "q6_log_likes", "q6_log_comments", "q6_log_followers"]
header_row(cp, cp_cols)
for i, r in enumerate(posts.itertuples(index=False), 2):
    base = [r.shortcode, r.url, r.username, r.hashtag, pd.to_datetime(r.date).to_pydatetime(), r.format,
            bool(r.likes_hidden), r.likes, r.comments, r.followers, r.hashtag_count, r.content_type, r.model]
    for j, v in enumerate(base, 1):
        setv(cp.cell(row=i, column=j), v)
    cp.cell(row=i, column=5).number_format = "yyyy-mm-dd"
    for j in (8, 9, 10):
        cp.cell(row=i, column=j).number_format = "#,##0"
    fm = {
        14: f'=IF(M{i}="gpt-6-sol","Pilot","Later")',
        15: f'=IFERROR(VLOOKUP(L{i},Mapping!$A$3:$B$8,2,FALSE),"")',
        16: f'=IF(F{i}="reel",1,0)',
        17: f'=IF(OR(H{i}="",J{i}=0),"",(H{i}+I{i})/J{i})',
        18: f'=IF(Q{i}="","",IF(Q{i}>0,LN(Q{i}),""))',
        19: f'=IF(AND(N{i}="Pilot",R{i}<>""),R{i},"")',
        20: f'=IF(AND(N{i}="Later",R{i}<>""),R{i},"")',
        21: f'=IF(AND(P{i}=1,R{i}<>""),R{i},"")',
        22: f'=IF(AND(P{i}=0,R{i}<>""),R{i},"")',
        23: f'=IF(AND(H{i}<>"",H{i}>0,I{i}>0),LN(H{i}),"")',
        24: f'=IF(W{i}="","",LN(I{i}))',
        25: f'=IF(W{i}="","",LN(J{i}))',
    }
    for j, frm in fm.items():
        c = cp.cell(row=i, column=j, value=frm)
        c.font = f_norm
        if j >= 17:
            c.number_format = "0.0000"
for j, col in enumerate(cp_cols, 1):
    cp.column_dimensions[get_column_letter(j)].width = {"url": 40, "username": 22, "content_type": 16, "label_model": 16}.get(col, 13)
cp["Q1"].comment = Comment("Engagement rate = (likes + comments) / followers. Blank when likes are hidden.", "Analysis")
cp["N1"].comment = Comment("Pilot = first 20 posts (#aiart, labeled by gpt-6-sol). Later = other 84 posts (claude-opus-5-5).", "Analysis")
cp["W1"].comment = Comment("Q6 uses posts with likes > 0 and comments > 0 so both logs exist.", "Analysis")


def CP(col):
    return f"Clean_Posts!${col}$2:${col}${P_LAST}"


# ---- Clean_Comments ----
cc = wb.create_sheet("Clean_Comments")
cc_cols = ["author", "text", "comment_type", "comment_likes", "post_url", "emotion", "confidence", "label_model",
           "valence", "log_likes_plus1"]
header_row(cc, cc_cols)
for i, r in enumerate(comments.itertuples(index=False), 2):
    for j, v in enumerate([r.author, r.text, r.comment_type, r.comment_likes, r.post_url, r.emotion, r.confidence, r.model], 1):
        setv(cc.cell(row=i, column=j), v)
    cc.cell(row=i, column=9, value=f'=IF(F{i}="","unlabeled",IFERROR(VLOOKUP(F{i},Mapping!$D$3:$E${EMO_END},2,FALSE),"excluded"))').font = f_norm
    c = cc.cell(row=i, column=10, value=f'=IF(D{i}="","",LN(1+D{i}))')
    c.font, c.number_format = f_norm, "0.000"
for j, w in enumerate([20, 60, 13, 13, 40, 15, 11, 16, 11, 13], 1):
    cc.column_dimensions[get_column_letter(j)].width = w
CCE, CCI, CCJ = (f"Clean_Comments!${x}$2:${x}${C_LAST}" for x in "EIJ")

# ---- Post_Emotion ----
pe = wb.create_sheet("Post_Emotion")
pe_cols = ["shortcode", "url", "topic_group", "label_model", "positive_comments", "negative_comments",
           "emotional_comments", "included", "leans_positive", "negative_share", "comparison_group",
           "neg_share_concern", "neg_share_other", "mood", "mean_loglikes_positive", "mean_loglikes_negative",
           "paired_included", "loglikes_diff_neg_minus_pos"]
header_row(pe, pe_cols)
for i in range(2, P_LAST + 1):
    fm = {
        1: f"=Clean_Posts!A{i}", 2: f"=Clean_Posts!B{i}", 3: f"=Clean_Posts!O{i}", 4: f"=Clean_Posts!M{i}",
        5: f'=COUNTIFS({CCE},B{i},{CCI},"positive")',
        6: f'=COUNTIFS({CCE},B{i},{CCI},"negative")',
        7: f"=E{i}+F{i}",
        8: f"=IF(G{i}>={MIN_EMO},1,0)",
        9: f'=IF(H{i}=1,IF(E{i}>F{i},1,0),"")',
        10: f'=IF(H{i}=1,F{i}/G{i},"")',
        11: f'=IF(C{i}="","",IF(C{i}="concern","concern","other"))',
        12: f'=IF(AND(H{i}=1,K{i}="concern"),J{i},"")',
        13: f'=IF(AND(H{i}=1,K{i}="other"),J{i},"")',
        14: f'=IF(H{i}=1,IF(F{i}>E{i},"negative","positive"),"")',
        15: f'=IF(E{i}=0,"",AVERAGEIFS({CCJ},{CCE},B{i},{CCI},"positive"))',
        16: f'=IF(F{i}=0,"",AVERAGEIFS({CCJ},{CCE},B{i},{CCI},"negative"))',
        17: f"=IF(AND(E{i}>={MIN_EACH},F{i}>={MIN_EACH}),1,0)",
        18: f'=IF(Q{i}=1,P{i}-O{i},"")',
    }
    for j, frm in fm.items():
        c = pe.cell(row=i, column=j, value=frm)
        c.font = f_link if j <= 4 else f_norm
        if j in (10, 12, 13, 15, 16, 18):
            c.number_format = "0.000"
for j, w in enumerate([13, 40, 12, 16, 11, 11, 11, 9, 10, 10, 12, 11, 11, 10, 12, 12, 10, 13], 1):
    pe.column_dimensions[get_column_letter(j)].width = w
pe["N1"].comment = Comment("Mood of a post with enough emotional comments: negative if negative > positive comments, else positive.", "Analysis")
pe["R1"].comment = Comment("Mean log(1 + likes) of the post's negative comments minus that of its positive comments.", "Analysis")


def PE(col):
    return f"Post_Emotion!${col}$2:${col}${P_LAST}"


# ================= Step 1: problem and descriptives =================
s1ws = wb.create_sheet("Step1_Problem_Data")
s1 = Sheet(s1ws, "Step 1: Problem and data", "Hype or concern: how does Instagram react to AI?")
s1.story('Setting the scene', 'Before any test, this sheet shows what was collected and how each variable is measured, then gives the first hints: the mood split by topic (chart) and the event probabilities at the bottom, which Q3 later tests formally.')
s1.section("Problem statement")
s1.text("We do not know whether people's reactions to AI posts on Instagram lean positive or negative, whether the topic "
        "of a post (jobs and ethics versus art, memes, tools and news) changes that, whether people like negative and "
        "positive comments differently, or how engagement behaves. This workbook answers six questions (Q1 to Q6) with "
        "hypothesis tests at alpha = 0.05.")
s1.section("Data")
s1.row("Posts", f"=COUNTA({CP('A')})", "Collected with a Selenium scraper from 9 hashtag pages, 16 to 30 November 2026.", fmt="0")
s1.row("Comments", f"=COUNTA({CCE})", "All comments visible on each post at scrape time.", fmt="#,##0")
s1.row("Posts with likes visible (engagement usable)", f"=COUNT({CP('R')})", fmt="0", key="n_er")
s1.row("Posts with at least the minimum emotional comments", f"=SUM({PE('H')})", "Minimum set on Mapping (default 5).", fmt="0", key="n_inc")
s1.section("Variables (type and level of measurement)")
for lab, typ, note in [
    ("content_type, topic_group", "Categorical", "Nominal. Topic of the post, labeled by an AI model, merged into concern / creative / practical."),
    ("format", "Categorical", "Nominal. reel, photo or carousel."),
    ("emotion, valence", "Categorical", "Nominal. Emotion of each comment, grouped into positive / negative / excluded."),
    ("mood (per post)", "Categorical", "Nominal, two outcomes (Bernoulli). negative if a post has more negative than positive emotional comments."),
    ("likes, comments, followers, hashtag_count", "Numerical, discrete", "Ratio. Counts."),
    ("engagement rate, log ER", "Numerical, continuous", "Ratio (ER) and interval (log ER)."),
    ("negative share (per post)", "Numerical, continuous", "Ratio, between 0 and 1."),
    ("comment likes, log(1 + likes)", "Numerical", "Ratio. Used for Q4."),
]:
    s1.row(lab, typ, note)
s1.section("Sample sizes by group")
for gname in ["concern", "practical", "creative"]:
    s1.row(f"Topic group: {gname}", f'=COUNTIF({CP("O")},"{gname}")', fmt="0")
s1.row("Topic group: none (content type 'other')", f'=COUNTIF({CP("O")},"")', fmt="0")
for fname in ["reel", "photo", "carousel"]:
    s1.row(f"Format: {fname}", f'=COUNTIF({CP("F")},"{fname}")', fmt="0")
s1.row("Pilot posts (gpt-6-sol labels, all #aiart)", f'=COUNTIF({CP("N")},"Pilot")', fmt="0")
s1.row("Later posts (claude-opus-5-5 labels)", f'=COUNTIF({CP("N")},"Later")', fmt="0")
s1.section("Comment valence")
for vname in ["positive", "negative", "excluded", "unlabeled"]:
    s1.row(f"Comments: {vname}", f'=COUNTIF({CCI},"{vname}")', fmt="#,##0")
s1.section("Engagement rate (ER) and log ER")
s1ws[f"B{s1.r}"], s1ws[f"C{s1.r}"] = "ER", "log ER"
s1ws[f"B{s1.r}"].font = s1ws[f"C{s1.r}"].font = f_bold
s1.r += 1
for lab, fn in [("n", "COUNT"), ("Mean", "AVERAGE"), ("Median", "MEDIAN"), ("Standard deviation", "STDEV"),
                ("Minimum", "MIN"), ("Maximum", "MAX"), ("Skewness", "SKEW")]:
    s1ws[f"A{s1.r}"], s1ws[f"A{s1.r}"].font = lab, f_norm
    for col, rng_ in (("B", CP("Q")), ("C", CP("R"))):
        c = s1ws[f"{col}{s1.r}"]
        c.value, c.font = f"={fn}({rng_})", f_norm
        c.number_format = "0" if fn == "COUNT" else "0.000"
        c.alignment = Alignment(horizontal="left")
    s1.r += 1
s1.text("The raw rate is strongly right skewed (some viral posts from small accounts get more likes than they have "
        "followers), so the tests use its natural log, which is close to symmetric (see the histogram).")
s1.section("Events and probability (sample space S = posts with a topic group and a mood)")
s1.row("Event N", "Post is mostly negative")
s1.row("Event C", "Post is a concern topic (AI jobs or AI ethics)")
def _c(gr, md):
    return f'COUNTIFS({PE("K")},"{gr}",{PE("N")},"{md}")'


s1.row("n(S)", "=" + "+".join(_c(a_, b_) for a_ in ("concern", "other") for b_ in ("negative", "positive")), "Posts that have both a comparison group and a mood.", key="nS", fmt="0")
s1.row("n(N and C)", "=" + _c("concern", "negative"), key="nNC", fmt="0")
s1.row("n(N)", "=" + _c("concern", "negative") + "+" + _c("other", "negative"), key="nN", fmt="0")
s1.row("n(C)", "=" + _c("concern", "negative") + "+" + _c("concern", "positive"), key="nC", fmt="0")
s1.row("P(N)", "={nN}/{nS}", key="pN", fmt="0.000")
s1.row("P(C)", "={nC}/{nS}", key="pC", fmt="0.000")
s1.row("P(N and C)", "={nNC}/{nS}", key="pNC", fmt="0.000")
s1.row("P(N or C)", "={pN}+{pC}-{pNC}", "Addition rule: P(N) + P(C) minus P(N and C).", fmt="0.000")
s1.row("P(not N)", "=1-{pN}", "Complement rule. The share of posts that are mostly positive.", fmt="0.000")
s1.row("Mutually exclusive?", '=IF({nNC}=0,"Yes","No, a post can be both")')
s1.row("P(N) x P(C)", "={pN}*{pC}", "If N and C were independent, this would equal P(N and C). Tested formally in Q3.", fmt="0.000")
s1.section("Normality checks used later (Shapiro-Wilk, alpha = 0.05)")
for lab, k_ in [("log ER, later posts", "later"), ("log ER, pilot posts", "pilot"), ("log ER, Reels", "reel"),
                ("log ER, photos and carousels", "nonreel"), ("Negative share, all included posts", "share"),
                ("Negative share, concern posts", "concern"), ("Negative share, other posts", "other"),
                ("Q4 paired differences", "diff"), ("Q6 regression residuals", "resid")]:
    s1.row(lab, round(float(SW[k_]), 4), SWNOTE, kind="input", fmt="0.0000", key=f"sw_{k_}")
s1.ending("The scene is set: most posts with emotional comments lean positive, engagement is extremely uneven, and negative posts look a little more common among job and ethics posts (P(N and C) is above P(N) x P(C)). Step 2 and 3 turn these hints into hypotheses and choose a test for each.", "Step2_3_Hypotheses", "Steps 2 and 3, hypotheses and tests")
S1 = s1.finish()

# histogram table and chart (columns E:F)
s1ws["E4"], s1ws["E4"].font = "Histogram of log ER", f_sub
header_row(s1ws, ["bin (upper edge)", "posts"], row=5, col=5, freeze=False)
edges = np.arange(-7.5, 7.5, 1.5)
for i, ub in enumerate(edges, 6):
    lb = ub - 1.5
    s1ws.cell(row=i, column=5, value=f"{lb:.1f} to {ub:.1f}").font = f_norm
    cond = f'{CP("R")},">"&{lb},{CP("R")},"<="&{ub}' if i > 6 else f'{CP("R")},"<="&{ub}'
    s1ws.cell(row=i, column=6, value=f"=COUNTIFS({cond})").font = f_norm
last_h = 5 + len(edges)
s1ws.cell(row=last_h + 1, column=5, value=f"above {edges[-1]:.1f}").font = f_norm
s1ws.cell(row=last_h + 1, column=6, value=f'=COUNTIF({CP("R")},">"&{edges[-1]})').font = f_norm
ch = BarChart()
ch.title, ch.y_axis.title, ch.x_axis.title = "Log engagement rate", "Posts", "log ER"
ch.add_data(Reference(s1ws, min_col=6, min_row=5, max_row=last_h + 1), titles_from_data=True)
ch.set_categories(Reference(s1ws, min_col=5, min_row=6, max_row=last_h + 1))
ch.legend, ch.gapWidth, ch.width, ch.height = None, 10, 16, 7.5
style_chart(ch)
s1ws.add_chart(ch, "H4")
# topic x mood table and chart
tr = last_h + 4
s1ws[f"E{tr}"], s1ws[f"E{tr}"].font = "Mood by topic group (posts)", f_sub
header_row(s1ws, ["group", "negative", "positive"], row=tr + 1, col=5, freeze=False)
for i, grp in enumerate(["concern", "other"], tr + 2):
    s1ws.cell(row=i, column=5, value=grp).font = f_norm
    s1ws.cell(row=i, column=6, value=f'=COUNTIFS({PE("K")},"{grp}",{PE("N")},"negative")').font = f_norm
    s1ws.cell(row=i, column=7, value=f'=COUNTIFS({PE("K")},"{grp}",{PE("N")},"positive")').font = f_norm
ch2 = BarChart()
ch2.type, ch2.grouping, ch2.overlap = "col", "percentStacked", 100
ch2.title, ch2.y_axis.title = "Share of posts by mood", "Share"
ch2.add_data(Reference(s1ws, min_col=6, max_col=7, min_row=tr + 1, max_row=tr + 3), titles_from_data=True)
ch2.set_categories(Reference(s1ws, min_col=5, min_row=tr + 2, max_row=tr + 3))
ch2.width, ch2.height = 12, 7.5
style_chart(ch2)
s1ws.add_chart(ch2, "H22")
for col, w in zip("EFG", (16, 9, 9)):
    s1ws.column_dimensions[col].width = w

# ================= Q1 =================
q1ws = wb.create_sheet("Q1_Positive_Majority")
s = Sheet(q1ws, "Q1: Are most posts mostly positive?", "One proportion (z test) and exact binomial test")
s.story('Chapter 1, The mood', 'Before asking whether some topics are worse than others, we need the overall picture: when people react emotionally to an AI post, do they mostly cheer or mostly worry? Q1 counts how many posts lean positive. Q2 then measures how negative a typical post is.')
s.section("Hypotheses")
s.row("Parameter", "p", "p = proportion of posts whose emotional comments are mostly positive.")
s.row("H0", "p = 0.5")
s.row("H1 (claim)", "p > 0.5", "Right-tailed.")
s.row("Significance level alpha", 0.05, key="a", kind="input", fmt="0.00")
s.row("p0", 0.5, key="p0", kind="input", fmt="0.00")
s.section("Assumptions")
s.row("n (posts with enough emotional comments)", f"=SUM({PE('H')})", key="n", kind="link", fmt="0")
s.row("x (mostly positive)", f"=SUM({PE('I')})", key="x", kind="link", fmt="0")
s.row("Fixed n, two outcomes, constant p, independent posts", "Yes, approximately", "So X, the number of mostly positive posts, is binomial: X ~ Bin(n, p).")
s.row("np0 and nq0", '=TEXT({n}*{p0},"0.0")&" and "&TEXT({n}*(1-{p0}),"0.0")', "Both >= 5, so the normal approximation to the binomial is allowed.")
s.row("Simple random sample?", "No", "Hashtag search, not random. See Errors_Limitations.")
s.section("Random variable under H0")
s.row("E[X] = n p0", "={n}*{p0}", fmt="0.00")
s.row("Var(X) = n p0 q0", "={n}*{p0}*(1-{p0})", fmt="0.00")
s.row("SD(X)", "=SQRT({n}*{p0}*(1-{p0}))", fmt="0.000")
s.section("Calculation: proportion z test")
s.row("p-hat = x / n", "={x}/{n}", key="ph", fmt="0.0000")
s.row("Standard error sqrt(p0 q0 / n)", "=SQRT({p0}*(1-{p0})/{n})", key="se0", fmt="0.0000")
s.row("z = (p-hat minus p0) / SE", "=({ph}-{p0})/{se0}", key="z", fmt="0.000", hl=True)
s.row("P-value = P(Z >= z)", "=1-NORMSDIST({z})", key="pv", fmt="0.000000", hl=True)
s.row("Critical value z(alpha)", "=NORMSINV(1-{a})", key="zc", fmt="0.000")
decision_rows(s, "pv", "{z}>={zc}")
s.row("90% CI lower (matches one-tailed alpha = 0.05)", "={ph}-{zc}*SQRT({ph}*(1-{ph})/{n})", fmt="0.000")
s.row("90% CI upper", "={ph}+{zc}*SQRT({ph}*(1-{ph})/{n})", fmt="0.000")
s.section("Calculation: exact binomial test")
s.row("P(X = x), binomial PMF", "=BINOMDIST({x},{n},{p0},FALSE)", "Probability of exactly x mostly positive posts if p = 0.5.", fmt="0.000000")
s.row("P-value = P(X >= x) under Bin(n, 0.5)", "=1-BINOMDIST({x}-1,{n},{p0},TRUE)", "Uses the binomial CDF directly, no approximation.", key="pvb", fmt="0.000000", hl=True)
s.row("Decision (exact)", '=IF({pvb}<={a},"Reject H0","Fail to reject H0")', key="decb", hl=True)
s.section("Finding")
finding_row(s, "pv", "most posts get mostly positive emotional comments")
s.section("Power")
s.row("Assumed true p1", 0.6, key="p1", kind="input", fmt="0.00")
s.row("Power at p1", "=1-NORMSDIST(({p0}+{zc}*{se0}-{p1})/SQRT({p1}*(1-{p1})/{n}))", "Chance of rejecting H0 if the true proportion were p1.", key="pow", fmt="0.000")
s.row("Beta at p1", "=1-{pow}", fmt="0.000")
steps_errors(s, "Concluding most posts are mostly positive when half or fewer are. Probability = alpha.",
             "Missing a real positive majority.")
s.ending('=IF({dec}="Reject H0",' + lit("Yes. ") + '&{x}&' + lit(" of ") + '&{n}&' + lit(" posts (") + '&TEXT({ph},"0%")&' + lit(") lean positive, P ") + '&' + P_("{pv}") + '&' + lit(". The first clue points to hype rather than concern. But a post can lean positive and still attract plenty of criticism, so Q2 measures how negative a typical post is.") + ',' + lit("Not shown. We cannot say most posts lean positive, so the mood looks mixed. Q2 measures how negative a typical post is.") + ')', 'Q2_Negative_Share', 'Q2, how negative is a typical post?')
K1 = s.finish()

# ================= Q2 =================
q2ws = wb.create_sheet("Q2_Negative_Share")
s = Sheet(q2ws, "Q2: Is the average negative comment share below one half?", "One mean, sigma unknown (t test)")
s.story('Chapter 1, The mood (continued)', 'Q1 told us how many posts lean positive. But leaning positive can still mean 40% criticism. Q2 measures the size of the negativity: on an average post, what share of the emotional comments are negative?')
s.section("Hypotheses")
s.row("Random variable", "X = negative share", "X = negative comments / emotional comments on a post.")
s.row("H0", "mu = 0.5")
s.row("H1 (claim)", "mu < 0.5", "Left-tailed.")
s.row("Significance level alpha", 0.05, key="a", kind="input", fmt="0.00")
s.row("mu0", 0.5, key="mu0", kind="input", fmt="0.00")
s.section("Assumptions")
s.row("n", f"=COUNT({PE('J')})", key="n", kind="link", fmt="0")
s.row("Estimate of E[X]: x-bar", f"=AVERAGE({PE('J')})", key="xb", kind="link", fmt="0.0000")
s.row("Estimate of Var(X): s squared", f"=VAR({PE('J')})", kind="link", fmt="0.0000")
s.row("s", f"=STDEV({PE('J')})", key="s", kind="link", fmt="0.0000")
s.row("Why t and not z", "sigma unknown", "The population SD is not known, so the z test for a mean does not apply.")
s.row("Normal or n > 30?", '=IF({n}>30,"n > 30","Check normality")', f"Shapiro-Wilk p = {SW['share']:.4f}: not normal, but n > 30, so the t test is reasonable.")
s.section("Calculation")
s.row("df = n minus 1", "={n}-1", key="df", fmt="0")
s.row("Standard error s / sqrt(n)", "={s}/SQRT({n})", key="se", fmt="0.0000")
s.row("t = (x-bar minus mu0) / SE", "=({xb}-{mu0})/{se}", key="t", fmt="0.000", hl=True)
s.row("P-value = P(T <= t)", "=IF({t}<0,TDIST(-{t},{df},1),1-TDIST({t},{df},1))", key="pv", fmt="0.000000", hl=True)
s.row("Critical value", "=-TINV(2*{a},{df})", key="tc", fmt="0.000")
decision_rows(s, "pv", "{t}<={tc}")
s.row("90% CI lower", "={xb}-TINV(2*{a},{df})*{se}", fmt="0.000")
s.row("90% CI upper", "={xb}+TINV(2*{a},{df})*{se}", fmt="0.000")
s.section("Finding")
finding_row(s, "pv", "the average negative share of emotional comments is below one half")
s.section("Power")
s.row("Assumed true mu1", 0.4, key="mu1", kind="input", fmt="0.00")
s.row("Approximate power", "=NORMSDIST(({mu0}-{mu1})/{se}-NORMSINV(1-{a}))", "Normal approximation.", key="pow", fmt="0.000")
steps_errors(s, "Concluding the average negative share is below 0.5 when it is 0.5.", "Missing a real negative share below 0.5.")
s.ending('=IF({dec}="Reject H0",' + lit("On an average post only ") + '&TEXT({xb},"0%")&' + lit(" of emotional comments are negative, well below half (P ") + '&' + P_("{pv}") + '&' + lit("). Together with Q1, Chapter 1 says the overall mood is closer to hype. Chapter 2 asks the obvious follow-up: is that true for every topic, or are posts about jobs and ethics different?") + ',' + lit("We cannot say the average negative share is below half. Chapter 2 asks whether some topics are more negative than others.") + ')', 'Q3_Topic_Negativity', 'Q3, does the topic change the mood?')
K2 = s.finish()

# ================= Q3 =================
q3ws = wb.create_sheet("Q3_Topic_Negativity")
s = Sheet(q3ws, "Q3: Do job and ethics posts draw more negativity?",
          "Main test (Welch t), with chi-square independence, two-proportion z, Bayes' rule and a permutation test")
s.story('Chapter 2, Does the topic change the mood?', 'If concern about AI exists anywhere, it should show on posts about AI taking jobs or raising ethical fears. This is the main test of the project. It is approached four ways so the answer does not depend on one method: means (3A), categories (3B, 3C), probabilities (3D) and resampling (3E). 3F checks whether the labeling model affects the answer.')
s.row("Significance level alpha", 0.05, key="a", kind="input", fmt="0.00")
s.section("3A. Welch t test on negative share (main test)")
s.row("H0", "mu1 = mu2", "mu1 = mean negative share, concern posts. mu2 = other posts.")
s.row("H1 (claim)", "mu1 > mu2", "Right-tailed.")
s.row("n1 (concern)", f"=COUNT({PE('L')})", key="n1", kind="link", fmt="0")
s.row("x-bar1", f"=AVERAGE({PE('L')})", key="x1", kind="link", fmt="0.0000")
s.row("s1", f"=STDEV({PE('L')})", key="s1", kind="link", fmt="0.0000")
s.row("n2 (other)", f"=COUNT({PE('M')})", key="n2", kind="link", fmt="0")
s.row("x-bar2", f"=AVERAGE({PE('M')})", key="x2", kind="link", fmt="0.0000")
s.row("s2", f"=STDEV({PE('M')})", key="s2", kind="link", fmt="0.0000")
s.row("Assumptions", "Partly met", f"Independent groups. n1 <= 30 and both groups are not normal (Shapiro p = {SW['concern']:.4f} and {SW['other']:.4f}), so 3E checks the result without assuming normality. Variances not assumed equal.")
s.row("SE = sqrt(s1^2/n1 + s2^2/n2)", "=SQRT({s1}^2/{n1}+{s2}^2/{n2})", key="se", fmt="0.0000")
s.row("t = (x-bar1 minus x-bar2) / SE", "=({x1}-{x2})/{se}", key="t", fmt="0.000", hl=True)
s.row("df (Welch)", "=({s1}^2/{n1}+{s2}^2/{n2})^2/(({s1}^2/{n1})^2/({n1}-1)+({s2}^2/{n2})^2/({n2}-1))", "Excel's TDIST rounds df down.", key="df", fmt="0.00")
s.row("P-value", "=IF({t}>0,TDIST({t},{df},1),1-TDIST(-{t},{df},1))", key="pv", fmt="0.0000", hl=True)
s.row("Critical value", "=TINV(2*{a},{df})", key="tc", fmt="0.000")
decision_rows(s, "pv", "{t}>={tc}")
s.row("90% CI for mu1 minus mu2: lower", "=({x1}-{x2})-TINV(2*{a},{df})*{se}", fmt="0.000")
s.row("90% CI for mu1 minus mu2: upper", "=({x1}-{x2})+TINV(2*{a},{df})*{se}", fmt="0.000")
finding_row(s, "pv", "job and ethics posts get a higher average negative share than other AI posts")

s.section("3B. Chi-square test of independence (topic group x post mood)")
s.row("H0", "Independent", "Topic group and mood are independent.")
s.row("H1 (claim)", "Dependent")
s.row("O: concern, negative", f'=COUNTIFS({PE("K")},"concern",{PE("N")},"negative")', key="o11", kind="link", fmt="0")
s.row("O: concern, positive", f'=COUNTIFS({PE("K")},"concern",{PE("N")},"positive")', key="o12", kind="link", fmt="0")
s.row("O: other, negative", f'=COUNTIFS({PE("K")},"other",{PE("N")},"negative")', key="o21", kind="link", fmt="0")
s.row("O: other, positive", f'=COUNTIFS({PE("K")},"other",{PE("N")},"positive")', key="o22", kind="link", fmt="0")
s.row("Total", "={o11}+{o12}+{o21}+{o22}", key="tot", fmt="0")
s.row("E: concern, negative", "=({o11}+{o12})*({o11}+{o21})/{tot}", "E = row total x column total / grand total", key="e11", fmt="0.00")
s.row("E: concern, positive", "=({o11}+{o12})*({o12}+{o22})/{tot}", key="e12", fmt="0.00")
s.row("E: other, negative", "=({o21}+{o22})*({o11}+{o21})/{tot}", key="e21", fmt="0.00")
s.row("E: other, positive", "=({o21}+{o22})*({o12}+{o22})/{tot}", key="e22", fmt="0.00")
s.row("All expected counts >= 5?", '=IF(MIN({e11},{e12},{e21},{e22})>=5,"Yes","No")')
s.row("chi-square = sum of (O minus E)^2 / E", "=({o11}-{e11})^2/{e11}+({o12}-{e12})^2/{e12}+({o21}-{e21})^2/{e21}+({o22}-{e22})^2/{e22}", key="chi", fmt="0.000", hl=True)
s.row("df = (rows minus 1)(columns minus 1)", 1, key="dfx", fmt="0")
s.row("P-value", "=CHIDIST({chi},{dfx})", key="pvx", fmt="0.0000", hl=True)
s.row("Critical value", "=CHIINV({a},{dfx})", key="xc", fmt="0.000")
decision_rows(s, "pvx", "{chi}>={xc}", " (3B)")
finding_row(s, "pvx", "a post's mood depends on its topic group", " (3B)")

s.section("3C. Two-proportion z test")
s.row("H0", "p1 = p2", "p1 = share of concern posts that are mostly negative; p2 = same for other posts.")
s.row("H1 (claim)", "p1 > p2", "Right-tailed.")
s.row("p-hat1", "={o11}/({o11}+{o12})", key="pp1", fmt="0.0000")
s.row("p-hat2", "={o21}/({o21}+{o22})", key="pp2", fmt="0.0000")
s.row("Pooled p-bar", "=({o11}+{o21})/{tot}", key="pb", fmt="0.0000")
s.row("z = (p-hat1 minus p-hat2) / sqrt(p-bar q-bar (1/n1 + 1/n2))", "=({pp1}-{pp2})/SQRT({pb}*(1-{pb})*(1/({o11}+{o12})+1/({o21}+{o22})))", key="z2", fmt="0.000", hl=True)
s.row("P-value", "=1-NORMSDIST({z2})", key="pvz", fmt="0.0000", hl=True)
s.row("Critical value", "=NORMSINV(1-{a})", key="zc2", fmt="0.000")
decision_rows(s, "pvz", "{z2}>={zc2}", " (3C)")
s.row("Check", "={z2}^2", "z squared equals the chi-square statistic in 3B (the two tests match; 3C is one-tailed).", fmt="0.000")
finding_row(s, "pvz", "concern posts are more often mostly negative than other posts", " (3C)")

s.section("3D. Conditional probability, total probability and Bayes' rule")
s.row("P(C)", "=({o11}+{o12})/{tot}", key="pc", fmt="0.000")
s.row("P(N | C)", "={pp1}", "Probability a post is mostly negative, given it is a concern post.", key="pnc", fmt="0.000")
s.row("P(N | not C)", "={pp2}", key="pno", fmt="0.000")
s.row("P(N), law of total probability", "={pnc}*{pc}+{pno}*(1-{pc})", "P(N | C) P(C) + P(N | not C) P(not C)", key="pn", fmt="0.000")
s.row("P(C | N), Bayes' rule", "={pnc}*{pc}/{pn}", "Probability a mostly negative post is a concern post.", fmt="0.000")
s.row("P(N and C) vs P(N) x P(C)", '=TEXT({o11}/{tot},"0.000")&" vs "&TEXT({pn}*{pc},"0.000")', "Equal would mean independence; 3B tests whether the gap is larger than chance.")

s.section("3E. Permutation test (resampling check of 3A)")
s.row("Possible ways to split the posts: COMBIN(n1 + n2, n1)", "=COMBIN({n1}+{n2},{n1})", "Counting sample points: listing every split is impossible, so the test samples 10,000 of them at random.", key="comb", fmt="0.00E+00")
s.row("Observed difference x-bar1 minus x-bar2", "={x1}-{x2}", key="obs", fmt="0.0000")
s.row("Number of permutations", "=COUNT($E$2:$E$10001)", key="B", fmt="#,##0")
s.row("P-value = share of permuted differences >= observed", '=COUNTIF($E$2:$E$10001,">="&({obs}-0.000000001))/{B}', f"Group labels shuffled {B:,} times among the posts (numpy seed {SEED}); column E holds each shuffled difference.", key="pvp", fmt="0.0000", hl=True)
s.row("Decision (permutation)", '=IF({pvp}<={a},"Reject H0","Fail to reject H0")', key="decp", hl=True)
s.row("Mann-Whitney U, one-tailed P-value", round(float(mw.pvalue), 4), f"Python (scipy), U = {mw.statistic:.0f}. Hardcoded.", kind="input", fmt="0.0000")
s.section("3F. Same-labeler check")
s.row("Other posts labeled by claude-opus-5-5 only: mean", round(float(gb_l.mean()), 4), f"n = {len(gb_l)}. Python. Hardcoded.", kind="input", fmt="0.0000")
s.row("Welch P-value with that group", round(float(sens.pvalue), 4), f"t = {sens.statistic:.3f}. Python. Hardcoded.", kind="input", fmt="0.0000")
s.text("All concern posts were labeled by claude-opus-5-5, but 18 of the other posts are #aiart pilot posts labeled by "
       "gpt-6-sol. Without them, the other group's negative share is higher than the concern group's, so any small "
       "difference in 3A depends on the pilot posts.")
steps_errors(s, "Concluding job and ethics posts draw more negativity when they do not.",
             "Missing extra negativity on job and ethics posts that really exists.")
s.row("Assumed true difference for power", 0.15, key="d1", kind="input", fmt="0.00")
s.row("Approximate power of 3A", "=NORMSDIST({d1}/{se}-NORMSINV(1-{a}))", key="pow", fmt="0.000")
s.ending('=IF({dec}="Reject H0",' + lit("Yes. Job and ethics posts draw a higher negative share (") + '&TEXT({x1},"0%")&' + lit(" vs ") + '&TEXT({x2},"0%")&' + lit("). Concern exists in specific topics even though the overall mood is positive. Chapter 3 asks whether the audience rewards those negative comments with likes.") + ',' + lit("No. Job and ethics posts are not significantly more negative (") + '&TEXT({x1},"0%")&' + lit(" vs ") + '&TEXT({x2},"0%")&' + lit(", P ") + '&' + P_("{pv}") + '&' + lit("), and the other three methods agree. Even the topic most likely to cause worry stays mostly positive, and the small gap disappears when only one labeler is used (3F). Chapter 3 asks whether people at least reward negative comments with more likes.") + ')', 'Q4_Comment_Likes', 'Q4, do people reward negativity?')
K3 = s.finish()
q3ws["E1"], q3ws["E1"].font, q3ws["E1"].fill = "permuted_diff", f_head, fill_head
for i, v in enumerate(perm, 2):
    c = q3ws.cell(row=i, column=5, value=float(round(v, 6)))
    c.font, c.number_format = f_input, "0.0000"
q3ws["E1"].comment = Comment(f"Hardcoded from Python: numpy default_rng({SEED}), {B} label shuffles.", "Analysis")
q3ws.column_dimensions["D"].width, q3ws.column_dimensions["E"].width = 3, 13

# ================= Q4 =================
q4ws = wb.create_sheet("Q4_Comment_Likes")
s = Sheet(q4ws, "Q4: Do negative and positive comments get different likes?", "Paired t test on the same post")
s.story('Chapter 3, Do people reward negativity?', 'Negative comments are the minority (Chapter 1) and are not concentrated in worrying topics (Chapter 2). But they could still be the comments people agree with most. Likes show which reactions the audience backs, so Q4 compares likes on negative and positive comments under the same post.')
s.section("Hypotheses")
s.row("Random variable", "D = difference", "D = mean log(1 + likes) of a post's negative comments minus that of its positive comments.")
s.row("H0", "mu_d = 0")
s.row("H1 (claim)", "mu_d <> 0", "Two-tailed.")
s.row("Significance level alpha", 0.05, key="a", kind="input", fmt="0.00")
s.section("Assumptions")
s.row("Minimum comments of each valence", f"={MIN_EACH}", "Set on Mapping. Posts need both kinds of comment to be paired.", kind="link", fmt="0")
s.row("n (pairs)", f"=COUNT({PE('R')})", key="n", kind="link", fmt="0")
s.row("Paired, not independent", "Yes", "Both measures come from the same post, so the test uses the differences.")
s.row("Why log(1 + likes)", "Skew", "Comment likes are extremely skewed (median 0, maximum over 20,000), so they are logged first.")
s.row("Normal or n > 30?", '=IF({n}>30,"n > 30","Check normality")', f"Shapiro-Wilk p for the differences = {SW['diff']:.4f}.")
s.section("Calculation")
s.row("d-bar", f"=AVERAGE({PE('R')})", key="db", fmt="0.0000")
s.row("s_d", f"=STDEV({PE('R')})", key="sd", fmt="0.0000")
s.row("df", "={n}-1", key="df", fmt="0")
s.row("t = d-bar / (s_d / sqrt(n))", "={db}/({sd}/SQRT({n}))", key="t", fmt="0.000", hl=True)
s.row("P-value (two-tailed)", "=TDIST(ABS({t}),{df},2)", key="pv", fmt="0.0000", hl=True)
s.row("Critical values", "=TINV({a},{df})", "Plus or minus this value.", key="tc", fmt="0.000")
decision_rows(s, "pv", "ABS({t})>={tc}")
s.row("95% CI for mu_d: lower", "={db}-{tc}*{sd}/SQRT({n})", fmt="0.000")
s.row("95% CI for mu_d: upper", "={db}+{tc}*{sd}/SQRT({n})", fmt="0.000")
s.section("Finding")
finding_row(s, "pv", "negative and positive comments on the same post get different numbers of likes")
steps_errors(s, "Concluding likes differ by comment mood when they do not.", "Missing a real difference in likes.")
s.ending('=IF({dec}="Reject H0",' + lit("Yes. ") + '&IF({db}>0,"Negative","Positive")&' + lit(" comments get more likes than ") + '&IF({db}>0,"positive","negative")&' + lit(" ones on the same post. The audience backs this tone more than its share suggests. Chapter 4 turns from tone to the size of engagement.") + ',' + lit("No clear difference. Negative and positive comments get similar likes (P ") + '&' + P_("{pv}") + '&' + lit("), so the audience does not visibly reward negativity and the hype reading from Chapters 1 and 2 stands. Chapter 4 turns from the tone of reactions to their size.") + ')', 'Q5_Engagement_Spread', 'Q5, how uneven is engagement?')
K4 = s.finish()

# ================= Q5 =================
q5ws = wb.create_sheet("Q5_Engagement_Spread")
s = Sheet(q5ws, "Q5: Does the spread of engagement differ?", "5A one variance (chi-square) with bootstrap; 5B two variances (F test)")
s.story('Chapter 4, How does engagement behave?', 'Chapters 1 to 3 looked at the tone of reactions. Chapter 4 looks at their size. Step 1 showed that engagement is extremely uneven (some posts get more likes than the account has followers). Q5 asks whether that unevenness is the same across samples (5A) and formats (5B). Q6 then asks what drives engagement.')
s.row("Significance level alpha", 0.05, key="a", kind="input", fmt="0.00")
s.section("5A. Later posts vs the pilot value")
s.row("H0", "sigma = sigma0", "sigma = SD of log ER for later posts; sigma0 = SD of the 20 pilot posts.")
s.row("H1 (claim)", "sigma <> sigma0", "Two-tailed.")
s.row("sigma0", f"=STDEV({CP('S')})", "An estimate itself, treated as the fixed benchmark.", key="s0", kind="link", fmt="0.0000")
s.row("n", f"=COUNT({CP('T')})", key="n", kind="link", fmt="0")
s.row("s", f"=STDEV({CP('T')})", key="s", kind="link", fmt="0.0000")
s.row("Normal population?", f"=IF(Step1_Problem_Data!{S1['sw_later']}>0.05,\"Yes\",\"No, requirement not met\")", "The chi-square variance test needs normality, so 5A is checked with a bootstrap below.", hl=True)
s.row("df", "={n}-1", key="df", fmt="0")
s.row("chi-square = (n minus 1) s^2 / sigma0^2", "={df}*{s}^2/{s0}^2", key="x2", fmt="0.000", hl=True)
s.row("P-value (two-tailed)", "=2*MIN(CHIDIST({x2},{df}),1-CHIDIST({x2},{df}))", key="pv", fmt="0.000000", hl=True)
s.row("Left critical value", "=CHIINV(1-{a}/2,{df})", key="cl", fmt="0.000")
s.row("Right critical value", "=CHIINV({a}/2,{df})", key="cr", fmt="0.000")
decision_rows(s, "pv", "OR({x2}<={cl},{x2}>={cr})")
s.row("95% CI for sigma: lower", "=SQRT({df}*{s}^2/{cr})", fmt="0.000")
s.row("95% CI for sigma: upper", "=SQRT({df}*{s}^2/{cl})", fmt="0.000")
finding_row(s, "pv", "the spread of log engagement in later posts differs from the pilot value")
s.row("Bootstrap: resamples", "=COUNT($E$2:$E$10001)", f"Later posts resampled with replacement (numpy seed {SEED}); SDs in column E.", key="B", fmt="#,##0")
s.row("Bootstrap 95% CI for sigma: lower", "=PERCENTILE($E$2:$E$10001,{a}/2)", key="lo", fmt="0.0000")
s.row("Bootstrap 95% CI for sigma: upper", "=PERCENTILE($E$2:$E$10001,1-{a}/2)", key="hi", fmt="0.0000")
s.row("Decision (bootstrap)", '=IF(OR({s0}<{lo},{s0}>{hi}),"Reject H0","Fail to reject H0")', "Reject if sigma0 lies outside the bootstrap interval.", key="decboot", hl=True)
s.section("5B. Reels vs other formats")
s.row("H0", "sigma1^2 = sigma2^2", "sigma1 = SD of log ER for Reels; sigma2 = photos and carousels.")
s.row("H1 (claim)", "sigma1^2 <> sigma2^2", "Two-tailed.")
s.row("n1 (Reels)", f"=COUNT({CP('U')})", key="m1", kind="link", fmt="0")
s.row("s1", f"=STDEV({CP('U')})", key="t1", kind="link", fmt="0.0000")
s.row("n2 (other formats)", f"=COUNT({CP('V')})", key="m2", kind="link", fmt="0")
s.row("s2", f"=STDEV({CP('V')})", key="t2", kind="link", fmt="0.0000")
s.row("Normality", f'="Reels p = "&TEXT(Step1_Problem_Data!{S1["sw_reel"]},"0.000")&", other p = "&TEXT(Step1_Problem_Data!{S1["sw_nonreel"]},"0.000")', "The F test is very sensitive to non-normal data.")
s.row("F = s1^2 / s2^2", "={t1}^2/{t2}^2", key="F", fmt="0.000", hl=True)
s.row("df1, df2", '=({m1}-1)&", "&({m2}-1)')
s.row("P-value (two-tailed)", "=2*MIN(FDIST({F},{m1}-1,{m2}-1),1-FDIST({F},{m1}-1,{m2}-1))", key="pvf", fmt="0.0000", hl=True)
s.row("Left critical value", "=FINV(1-{a}/2,{m1}-1,{m2}-1)", key="fl", fmt="0.000")
s.row("Right critical value", "=FINV({a}/2,{m1}-1,{m2}-1)", key="fr", fmt="0.000")
decision_rows(s, "pvf", "OR({F}<={fl},{F}>={fr})", " (5B)")
finding_row(s, "pvf", "the spread of log engagement differs between Reels and other formats", " (5B)")
s.text("F is close to the right critical value, so this result is borderline and should not be overstated.")
steps_errors(s, "Concluding the spread differs when it does not.", "Missing a real difference in spread.")
s.ending('=IF({dec}="Reject H0",' + lit("Engagement across all hashtags varies far more than in the #aiart pilot (SD ") + '&TEXT({s},"0.00")&' + lit(" vs ") + '&TEXT({s0},"0.00")&' + lit("), so one hashtag is a poor guide to AI content overall.") + ',' + lit("Engagement varies about as much as in the pilot.") + ')&" "&IF({dec (5B)}="Reject H0",' + lit("Reels also differ in spread from other formats.") + ',' + lit("Reels are not significantly more variable than photos and carousels (borderline, P ") + '&' + P_("{pvf}") + '&' + lit(").") + ')&" "&' + lit("If engagement is this uneven, is it simply that big accounts get big numbers? Q6 tests that.") + '', 'Q6_Relationships', 'Q6, what drives engagement?')
K5 = s.finish()
q5ws["E1"], q5ws["E1"].font, q5ws["E1"].fill = "bootstrap_sd", f_head, fill_head
for i, v in enumerate(boot, 2):
    c = q5ws.cell(row=i, column=5, value=float(round(v, 6)))
    c.font, c.number_format = f_input, "0.0000"
q5ws["E1"].comment = Comment(f"Hardcoded from Python: numpy default_rng({SEED}), {B} bootstrap resamples.", "Analysis")
q5ws.column_dimensions["D"].width, q5ws.column_dimensions["E"].width = 3, 13

# ================= Q6 =================
q6ws = wb.create_sheet("Q6_Relationships")
s = Sheet(q6ws, "Q6: Are engagement measures related?", "Correlation t test and regression slope t test (logged variables)")
s.story('Chapter 4, How does engagement behave? (continued)', 'Q5 showed engagement is very uneven. The simplest explanation would be account size: big accounts get big numbers. Q6 tests whether likes and comments move together (6A) and how much follower count predicts likes (6B).')
s.row("Significance level alpha", 0.05, key="a", kind="input", fmt="0.00")
s.row("n (posts with likes > 0 and comments > 0)", f"=COUNT({CP('W')})", key="n", kind="link", fmt="0")
s.row("df = n minus 2", "={n}-2", key="df", fmt="0")
s.row("Critical values", "=TINV({a},{df})", "Plus or minus this value (both tests are two-tailed).", key="tc", fmt="0.000")
s.section("6A. Correlation: log likes and log comments")
s.row("H0", "rho = 0")
s.row("H1 (claim)", "rho <> 0")
s.row("Covariance", f"=COVAR({CP('W')},{CP('X')})", "Population covariance of the two logged variables.", fmt="0.000")
s.row("r", f"=CORREL({CP('W')},{CP('X')})", key="r", fmt="0.0000")
s.row("t = r sqrt(n minus 2) / sqrt(1 minus r^2)", "={r}*SQRT({df})/SQRT(1-{r}^2)", key="t", fmt="0.000", hl=True)
s.row("P-value", "=TDIST(ABS({t}),{df},2)", key="pv", fmt="0.000000", hl=True)
decision_rows(s, "pv", "ABS({t})>={tc}")
finding_row(s, "pv", "log likes and log comments are linearly related")
s.section("6B. Regression: log followers predicting log likes")
s.row("H0", "beta1 = 0")
s.row("H1 (claim)", "beta1 <> 0")
s.row("Slope b1", f"=SLOPE({CP('W')},{CP('Y')})", key="b1", fmt="0.0000")
s.row("Intercept b0", f"=INTERCEPT({CP('W')},{CP('Y')})", fmt="0.0000")
s.row("R squared", f"=RSQ({CP('W')},{CP('Y')})", key="r2", fmt="0.0000")
s.row("Standard error of estimate", f"=STEYX({CP('W')},{CP('Y')})", key="sey", fmt="0.0000")
s.row("SE(b1) = s_e / sqrt(sum of (x minus x-bar)^2)", f"={{sey}}/SQRT(DEVSQ({CP('Y')}))", key="seb", fmt="0.0000")
s.row("t = b1 / SE(b1)", "={b1}/{seb}", key="t2", fmt="0.000", hl=True)
s.row("P-value", "=TDIST(ABS({t2}),{df},2)", key="pv2", fmt="0.000000", hl=True)
decision_rows(s, "pv2", "ABS({t2})>={tc}", " (6B)")
s.row("95% CI for beta1: lower", "={b1}-{tc}*{seb}", fmt="0.000")
s.row("95% CI for beta1: upper", "={b1}+{tc}*{seb}", fmt="0.000")
s.row("Residual normality", round(float(SW["resid"]), 4), SWNOTE, kind="input", fmt="0.0000")
finding_row(s, "pv2", "accounts with more followers get more likes", " (6B)")
s.text("A slope below 1 on the log scale means likes grow more slowly than followers: a 1% increase in followers goes "
       "with roughly a b1% increase in likes. Correlation and regression show association, not cause.")
steps_errors(s, "Concluding the measures are related when they are not.", "Missing a real relationship.")
s.ending('=IF({dec (6B)}="Reject H0",' + lit("Followers do predict likes, but weakly: R squared = ") + '&TEXT({r2},"0.00")&' + lit(", so about ") + '&TEXT(1-{r2},"0%")&' + lit(" of the variation in likes comes from something other than account size, such as the content itself.") + ',' + lit("Follower count does not significantly predict likes.") + ')&" "&IF({dec}="Reject H0",' + lit("Likes and comments rise together (r = ") + '&TEXT({r},"0.00")&' + lit("), so a post that gets noticed gets both.") + ',"")&" "&' + lit("This closes the story: see Errors_Limitations for how much to trust it, then the Story sheet for the conclusion.") + '', 'Errors_Limitations', 'Errors and limitations')
K6 = s.finish()
# scatter data (hardcoded copy for charting) and chart
q6ws["E3"], q6ws["E3"].font = "Chart data (copy of Clean_Posts columns Y and W, for the chart only)", f_note
header_row(q6ws, ["log followers", "log likes"], row=4, col=5, freeze=False)
for i, (xv, yv) in enumerate(zip(lx, ly), 5):
    q6ws.cell(row=i, column=5, value=round(float(xv), 4)).font = f_input
    q6ws.cell(row=i, column=6, value=round(float(yv), 4)).font = f_input
sc = ScatterChart()
sc.title, sc.x_axis.title, sc.y_axis.title, sc.style = "Log followers vs log likes", "log followers", "log likes", 13
ser = Series(Reference(q6ws, min_col=6, min_row=5, max_row=4 + len(lx)), Reference(q6ws, min_col=5, min_row=5, max_row=4 + len(lx)), title="Posts")
ser.marker.symbol, ser.graphicalProperties.line.noFill = "circle", True
sc.series.append(ser)
sc.legend, sc.width, sc.height = None, 15, 9
style_chart(sc)
q6ws.add_chart(sc, "H4")
q6ws.column_dimensions["E"].width = q6ws.column_dimensions["F"].width = 13

# ================= Appendix A: Poisson =================
apws = wb.create_sheet("Appendix_A_Poisson")
s = Sheet(apws, "Appendix A: Does the number of hashtags per post follow a Poisson distribution?", "Chi-square goodness-of-fit (course coverage: Poisson, CDF)")
s.story('Extra, outside the main story', 'This test is not needed to answer the main question. It is included to cover the Poisson distribution, the PMF and the CDF from the course, using the number of hashtags per post.')
s.row("Significance level alpha", 0.05, key="a", kind="input", fmt="0.00")
s.row("H0", "Poisson", "Hashtags per post follow a Poisson distribution.")
s.row("H1", "Not Poisson")
s.row("n", f"=COUNT({CP('K')})", key="n", kind="link", fmt="0")
s.row("lambda (estimated mean)", f"=AVERAGE({CP('K')})", key="lam", kind="link", fmt="0.000")
s.row("Variance", f"=VAR({CP('K')})", key="var", kind="link", fmt="0.000")
s.row("Dispersion ratio variance / mean", "={var}/{lam}", "Poisson needs this near 1.", fmt="0.00")
bins = [(0, 2), (3, 3), (4, 4), (5, 5), (6, 6), (7, 7), (8, 8), (9, None)]
s.section("Observed and expected counts (bins merged so every expected count >= 5)")
terms = []
for bi, (lo, hi) in enumerate(bins):
    lab = f"{lo} to {hi}" if hi is not None and hi != lo else (f"{lo}" if hi is not None else f"{lo} or more")
    if hi is None:
        obs = f'=COUNTIF({CP("K")},">="&{lo})'
        exp = f"={{n}}*(1-POISSON({lo - 1},{{lam}},TRUE))"
    else:
        obs = f'=COUNTIFS({CP("K")},">="&{lo},{CP("K")},"<="&{hi})'
        exp = f"={{n}}*POISSON({hi},{{lam}},TRUE)" if lo == 0 else f"={{n}}*(POISSON({hi},{{lam}},TRUE)-POISSON({lo - 1},{{lam}},TRUE))"
    s.row(f"Observed: {lab}", obs, key=f"o{bi}", fmt="0")
    s.row(f"Expected: {lab}", exp, key=f"e{bi}", fmt="0.00")
    terms.append(f"({{o{bi}}}-{{e{bi}}})^2/{{e{bi}}}")
s.section("Calculation")
s.row("chi-square = sum of (O minus E)^2 / E", "=" + "+".join(terms), key="x2", fmt="0.000", hl=True)
s.row("df = bins minus 1 minus 1 (lambda estimated)", len(bins) - 2, key="df", fmt="0")
s.row("P-value", "=CHIDIST({x2},{df})", key="pv", fmt="0.000000", hl=True)
s.row("Critical value", "=CHIINV({a},{df})", key="xc", fmt="0.000")
decision_rows(s, "pv", "{x2}>={xc}")
finding_row(s, "pv", "hashtags per post do not follow a Poisson distribution")
s.text("Most posts use exactly 5 hashtags, which a Poisson model cannot produce. This likely reflects Instagram's limit "
       "on hashtags per post, so a poor fit is the expected and useful finding here.")
KA = s.finish()
header_row(apws, ["k", "observed", "P(X = k)", "P(X <= k) CDF", "expected"], row=4, col=5, freeze=False)
for i, k in enumerate(range(0, 16), 5):
    apws.cell(row=i, column=5, value=k).font = f_norm
    apws.cell(row=i, column=6, value=f'=COUNTIF({CP("K")},E{i})').font = f_norm
    for col, frm, fmt in ((7, f"=POISSON(E{i},{KA['lam']},FALSE)", "0.0000"), (8, f"=POISSON(E{i},{KA['lam']},TRUE)", "0.0000"),
                          (9, f"={KA['n']}*G{i}", "0.00")):
        c = apws.cell(row=i, column=col, value=frm)
        c.font, c.number_format = f_norm, fmt
for col in "EFGHI":
    apws.column_dimensions[col].width = 12

# ================= Appendix B: Reels proportion =================
abws = wb.create_sheet("Appendix_B_Reels")
s = Sheet(abws, "Appendix B: Is the proportion of Reels different from one half?", "One proportion, two-tailed (optional extra)")
s.story('Extra, outside the main story', 'An optional extra that describes the sample: are Reels half of the posts? It is kept from the first draft and covers a two-tailed proportion test.')
s.row("H0", "p = 0.5")
s.row("H1", "p <> 0.5")
s.row("Significance level alpha", 0.05, key="a", kind="input", fmt="0.00")
s.row("p0", 0.5, key="p0", kind="input", fmt="0.00")
s.row("n", f"=COUNTA({CP('A')})", key="n", kind="link", fmt="0")
s.row("x (Reels)", f"=SUM({CP('P')})", key="x", kind="link", fmt="0")
s.row("p-hat", "={x}/{n}", key="ph", fmt="0.0000")
s.row("z", "=({ph}-{p0})/SQRT({p0}*(1-{p0})/{n})", key="z", fmt="0.000", hl=True)
s.row("P-value", "=2*(1-NORMSDIST(ABS({z})))", key="pv", fmt="0.0000", hl=True)
s.row("Critical values", "=NORMSINV(1-{a}/2)", "Plus or minus.", key="zc", fmt="0.000")
decision_rows(s, "pv", "ABS({z})>={zc}")
finding_row(s, "pv", "the proportion of Reels differs from one half")
KB = s.finish()

# ================= Step 2 and 3: hypotheses and assumptions =================
h = wb.create_sheet("Step2_3_Hypotheses", 2)
h.sheet_view.showGridLines = False
h["A1"], h["A1"].font = "Steps 2 and 3: Hypotheses, and the assumptions that decide each test", f_title
h["A2"], h["A2"].font = "alpha = 0.05 for every test. H0 always contains equality; H1 is the claim. Each question is one step in the story (see the Story sheet): Q1 and Q2 the mood, Q3 the topic, Q4 rewarding negativity, Q5 and Q6 engagement.", f_note
h["A4"], h["A4"].font = "Step 2: Hypotheses", f_sub
r = table(h, 5, 1, ["Q", "Question", "Parameter", "H0", "H1", "Tail"], [
    ["Q1", "Are most posts mostly positive?", "p, proportion of mostly positive posts", "p = 0.5", "p > 0.5", "Right"],
    ["Q2", "Is the average negative comment share below one half?", "mu, mean negative share", "mu = 0.5", "mu < 0.5", "Left"],
    ["Q3", "Do job and ethics posts draw more negativity?", "mu1, mu2 (means); p1, p2 (proportions)", "mu1 = mu2; independent", "mu1 > mu2; dependent", "Right"],
    ["Q4", "Do negative and positive comments get different likes?", "mu_d, mean paired difference", "mu_d = 0", "mu_d <> 0", "Two"],
    ["Q5a", "Does engagement spread differ from the pilot?", "sigma", "sigma = sigma0", "sigma <> sigma0", "Two"],
    ["Q5b", "Does engagement spread differ between Reels and other formats?", "sigma1^2, sigma2^2", "sigma1^2 = sigma2^2", "sigma1^2 <> sigma2^2", "Two"],
    ["Q6", "Are engagement measures related?", "rho; beta1", "rho = 0; beta1 = 0", "rho <> 0; beta1 <> 0", "Two"],
], widths=[6, 44, 30, 22, 22, 8])
h[f"A{r}"], h[f"A{r}"].font = "Step 3: Assumptions, which decide the tests", f_sub
r = table(h, r + 1, 1, ["Q", "What the data looks like", "Test chosen", "Requirement check", "Backup", ""], [
    ["Q1", "Yes/no outcome per post, fixed n", "Proportion z; exact binomial", f"=\"n = \"&Q1_Positive_Majority!{K1['n']}&\", np0 = nq0 = \"&Q1_Positive_Majority!{K1['n']}*0.5", "Exact binomial needs no approximation", ""],
    ["Q2", "Numeric, sigma unknown", "One-mean t (not z: sigma unknown)", f"=\"n = \"&Q2_Negative_Share!{K2['n']}&\" > 30\"", "", ""],
    ["Q3", "Two separate groups; counts by category", "Welch t; chi-square independence; two-proportion z", f"=\"n1 = \"&Q3_Topic_Negativity!{K3['n1']}&\", n2 = \"&Q3_Topic_Negativity!{K3['n2']}&\"; not normal\"", "Permutation test, Mann-Whitney", ""],
    ["Q4", "Two measures on the same post", "Paired t", f"=\"n = \"&Q4_Comment_Likes!{K4['n']}&\" pairs\"", "", ""],
    ["Q5", "Spread of one or two groups", "Variance chi-square; F test", "Needs normality; fails for later posts", "Bootstrap for 5A", ""],
    ["Q6", "Two numeric variables", "Correlation t; slope t", f"=\"n = \"&Q6_Relationships!{K6['n']}&\", both logged\"", "", ""],
], widths=[6, 44, 30, 22, 22, 8])
h[f"A{r}"], h[f"A{r}"].font = "Step 4: Test statistics", f_sub
r = table(h, r + 1, 1, ["Test", "Statistic", "", "", "", ""], [
    ["Proportion", "z = (p-hat minus p0) / sqrt(p0 q0 / n)", "", "", "", ""],
    ["One mean, paired", "t = (x-bar minus mu0) / (s / sqrt(n)), using differences when paired", "", "", "", ""],
    ["Welch", "t = (x-bar1 minus x-bar2) / sqrt(s1^2/n1 + s2^2/n2)", "", "", "", ""],
    ["Two proportions", "z = (p-hat1 minus p-hat2) / sqrt(p-bar q-bar (1/n1 + 1/n2))", "", "", "", ""],
    ["Chi-square (independence, goodness of fit)", "chi-square = sum of (O minus E)^2 / E", "", "", "", ""],
    ["Variance; two variances", "chi-square = (n minus 1) s^2 / sigma0^2; F = s1^2 / s2^2", "", "", "", ""],
    ["Correlation; slope", "t = r sqrt(n minus 2) / sqrt(1 minus r^2); t = b1 / SE(b1)", "", "", "", ""],
], widths=[6, 44, 30, 22, 22, 8])
h[f"A{r}"], h[f"A{r}"].font = "Step 5 and 6: Decision rule", f_sub
h[f"A{r + 1}"] = "Reject H0 if the P-value <= alpha, or if the test statistic falls in the critical region. Otherwise fail to reject H0 (never 'accept H0'). Critical values are on each Q sheet and in the Summary."
h[f"A{r + 1}"].font = f_norm
h.merge_cells(f"A{r + 1}:F{r + 1}")
h[f"A{r + 1}"].alignment = wrap
h.row_dimensions[r + 1].height = 30
link(h[f"A{r + 3}"], "Q1_Positive_Majority", "Next: Q1, are most posts mostly positive?  >")

# ================= Errors and limitations =================
el = wb.create_sheet("Errors_Limitations")
el.sheet_view.showGridLines = False
el["A1"], el["A1"].font = "Steps 8 and 9: Errors and limitations", f_title
link(el["A2"], "Story", "Back to the Story sheet for the conclusion  >")
el["A3"], el["A3"].font = "Type I and Type II errors for each question", f_sub
tests = [
    ("Q1", "Q1_Positive_Majority", K1, "pv", "dec", "Most posts are mostly positive", "Positive majority"),
    ("Q2", "Q2_Negative_Share", K2, "pv", "dec", "Negative share is below half", "Share below half"),
    ("Q3 Welch", "Q3_Topic_Negativity", K3, "pv", "dec", "Concern topics draw more negativity", "Extra negativity"),
    ("Q3 chi-square", "Q3_Topic_Negativity", K3, "pvx", "dec (3B)", "Mood depends on topic", "Dependence"),
    ("Q3 two-proportion", "Q3_Topic_Negativity", K3, "pvz", "dec (3C)", "Concern posts more often negative", "Higher negative rate"),
    ("Q4", "Q4_Comment_Likes", K4, "pv", "dec", "Likes differ by comment mood", "Difference in likes"),
    ("Q5a", "Q5_Engagement_Spread", K5, "pv", "dec", "Spread differs from pilot", "Difference in spread"),
    ("Q5b", "Q5_Engagement_Spread", K5, "pvf", "dec (5B)", "Spread differs by format", "Difference in spread"),
    ("Q6 correlation", "Q6_Relationships", K6, "pv", "dec", "Likes and comments related", "Relationship"),
    ("Q6 slope", "Q6_Relationships", K6, "pv2", "dec (6B)", "Followers predict likes", "Relationship"),
]
rows = []
for q, sh, K, pvk, deck, t1, t2 in tests:
    rows.append([q, f"Claiming: {t1.lower()}, when it is not true", f"Missing: {t2.lower()}, when it is true",
                 f"={sh}!{K[deck]}",
                 f'=IF({sh}!{K[deck]}="Reject H0","Type I","Type II")', f"={sh}!{K[pvk]}"])
r = table(el, 4, 1, ["Test", "Type I error (reject a true H0)", "Type II error (fail to reject a false H0)", "Decision", "Error that could have occurred", "P-value"],
          rows, fmts=[None, None, None, None, None, "0.000000"], widths=[18, 44, 40, 18, 16, 12])
k_tests = len(tests)
el[f"A{r}"], el[f"A{r}"].font = "Running many tests", f_sub
el[f"A{r + 1}"], el[f"B{r + 1}"] = "Number of main tests k", k_tests
el[f"A{r + 2}"], el[f"B{r + 2}"] = "Chance of at least one false rejection if every H0 were true", f"=1-(1-0.05)^B{r + 1}"
el[f"A{r + 3}"], el[f"B{r + 3}"] = "Bonferroni alpha (0.05 / k)", f"=0.05/B{r + 1}"
el[f"A{r + 4}"], el[f"B{r + 4}"] = "Tests still significant at the Bonferroni alpha", f'=COUNTIF(F5:F{4 + k_tests},"<="&B{r + 3})'
BONF_REF, KT_REF = f"Errors_Limitations!$B${r + 4}", f"Errors_Limitations!$B${r + 1}"
for rr in range(r + 1, r + 5):
    el[f"A{rr}"].font, el[f"B{rr}"].font = f_norm, f_norm
el[f"B{r + 2}"].number_format, el[f"B{r + 3}"].number_format = "0.000", "0.0000"
r += 6
el[f"A{r}"], el[f"A{r}"].font = "Limitations", f_sub
lims = [
    "The posts are not a simple random sample. They come from 9 hashtag pages over two weeks, so results describe these hashtags at that time, not Instagram as a whole.",
    "Two AI models labeled the data: gpt-6-sol for the 20 #aiart pilot posts and their comments, claude-opus-5-5 for the rest. No hand check of the labels was done, and the Q3 same-labeler check shows the labeler matters.",
    "Results for Q1, Q2 and Q5 were seen while exploring the data, before the hypotheses were finalised, so those tests confirm patterns rather than test predictions made in advance.",
    "Running many tests raises the chance that at least one rejects H0 by luck (see the calculation above).",
    "A difference or relationship does not show cause. Topics, formats and follower counts were not assigned at random.",
    "Several tests need normality that the data does not meet (Q3, Q5). Resampling and non-parametric checks are reported alongside them.",
    "Engagement rate is unstable for very small accounts; 18 posts have more likes than followers because they spread beyond the account's followers.",
]
for i, t in enumerate(lims, r + 1):
    el[f"A{i}"] = f"{i - r}."
    el[f"B{i}"] = t
    el.merge_cells(f"B{i}:F{i}")
    el[f"B{i}"].alignment = wrap
    el[f"A{i}"].font = el[f"B{i}"].font = f_norm
    el.row_dimensions[i].height = 30


# ================= Story =================
st = wb.create_sheet("Story")
st.sheet_view.showGridLines = False
st["A1"], st["A1"].font = "The story: hype or concern? How Instagram reacts to AI", f_title
st.merge_cells("A3:F3")
st["A3"] = ("People post about AI constantly, from AI art and memes to warnings about lost jobs. We collected 104 Instagram "
            "posts about AI and the 5,425 comments under them and asked four questions, in order. Each chapter builds on the "
            "one before: first the overall mood, then whether the topic changes it, then whether people reward negativity, "
            "and finally how engagement behaves. The Answer, Evidence and Meaning columns are live formulas linked to the "
            "test sheets, so they update if the data or inputs change.")
st["A3"].font, st["A3"].alignment = f_norm, wrap
st.row_dimensions[3].height = 58


def dq(sh, K, k):
    return f"{sh}!{K[k]}"


Q1s, Q2s, Q3s, Q4s, Q5s, Q6s = ("Q1_Positive_Majority", "Q2_Negative_Share", "Q3_Topic_Negativity",
                                "Q4_Comment_Likes", "Q5_Engagement_Spread", "Q6_Relationships")
R = lambda sh, K, k: dq(sh, K, k)
rej = lambda sh, K, k="dec": f'{R(sh, K, k)}="Reject H0"'
story_rows = [
    ("1. The mood", "Q1. Are most posts mostly positive?", Q1s,
     f'=IF({rej(Q1s, K1)},"Yes","No evidence")',
     f'={R(Q1s,K1,"x")}&" of "&{R(Q1s,K1,"n")}&" posts lean positive ("&TEXT({R(Q1s,K1,"ph")},"0%")&"), P "&{P_(R(Q1s,K1,"pv"))}',
     f'=IF({rej(Q1s, K1)},"The mood leans positive: the first sign of hype.","No clear majority either way.")'),
    ("1. The mood", "Q2. Is the average negative share below half?", Q2s,
     f'=IF({rej(Q2s, K2)},"Yes","No evidence")',
     f'="Average negative share "&TEXT({R(Q2s,K2,"xb")},"0%")&", P "&{P_(R(Q2s,K2,"pv"))}',
     f'=IF({rej(Q2s, K2)},"Negativity is a minority on a typical post, about one comment in four.","Negativity is not clearly a minority.")'),
    ("2. The topic", "Q3. Do job and ethics posts draw more negativity? (main test)", Q3s,
     f'=IF({rej(Q3s, K3)},"Yes","No evidence")',
     f'="Negative share "&TEXT({R(Q3s,K3,"x1")},"0%")&" (jobs, ethics) vs "&TEXT({R(Q3s,K3,"x2")},"0%")&" (other), P "&{P_(R(Q3s,K3,"pv"))}',
     f'=IF({rej(Q3s, K3)},"Concern concentrates in job and ethics posts.","Even the topics most likely to worry people are not clearly more negative.")'),
    ("2. The topic", "Q3 checks: chi-square, two proportions, permutation", Q3s,
     f'=IF(AND({R(Q3s,K3,"dec (3B)")}={R(Q3s,K3,"dec")},{R(Q3s,K3,"dec (3C)")}={R(Q3s,K3,"dec")},{R(Q3s,K3,"decp")}={R(Q3s,K3,"dec")}),"Agree","Disagree")',
     f'="P = "&TEXT({R(Q3s,K3,"pvx")},"0.000")&", "&TEXT({R(Q3s,K3,"pvz")},"0.000")&" and "&TEXT({R(Q3s,K3,"pvp")},"0.000")',
     f'=IF(AND({R(Q3s,K3,"dec (3B)")}={R(Q3s,K3,"dec")},{R(Q3s,K3,"dec (3C)")}={R(Q3s,K3,"dec")},{R(Q3s,K3,"decp")}={R(Q3s,K3,"dec")}),"Four methods give the same answer, so it does not depend on the choice of test.","The methods disagree, so treat Q3 with caution.")'),
    ("3. Rewarding negativity", "Q4. Do negative and positive comments get different likes?", Q4s,
     f'=IF({rej(Q4s, K4)},"Yes","No evidence")',
     f'="Difference in mean log likes "&TEXT({R(Q4s,K4,"db")},"0.00")&", P "&{P_(R(Q4s,K4,"pv"))}',
     f'=IF({rej(Q4s, K4)},"The audience likes one tone more than the other.","The audience does not visibly reward negative comments.")'),
    ("4. Engagement", "Q5a. Is engagement more spread out than in the pilot?", Q5s,
     f'=IF({rej(Q5s, K5)},"Yes","No evidence")',
     f'="SD "&TEXT({R(Q5s,K5,"s")},"0.00")&" vs pilot "&TEXT({R(Q5s,K5,"s0")},"0.00")&", P "&{P_(R(Q5s,K5,"pv"))}',
     f'=IF({rej(Q5s, K5)},"Engagement across all AI hashtags is far more uneven than in #aiart alone.","Engagement is about as uneven as in the pilot.")'),
    ("4. Engagement", "Q5b. Are Reels more variable than other formats?", Q5s,
     f'=IF({rej(Q5s, K5, "dec (5B)")},"Yes","No evidence")',
     f'="F = "&TEXT({R(Q5s,K5,"F")},"0.00")&", P "&{P_(R(Q5s,K5,"pvf"))}',
     f'=IF({rej(Q5s, K5, "dec (5B)")},"Reels are more unpredictable.","Reels are not clearly more unpredictable (borderline).")'),
    ("4. Engagement", "Q6a. Do likes and comments rise together?", Q6s,
     f'=IF({rej(Q6s, K6)},"Yes","No evidence")',
     f'="r = "&TEXT({R(Q6s,K6,"r")},"0.00")&", P "&{P_(R(Q6s,K6,"pv"))}',
     f'=IF({rej(Q6s, K6)},"A post that gets noticed gets both likes and comments.","Likes and comments are not clearly related.")'),
    ("4. Engagement", "Q6b. Do bigger accounts get more likes?", Q6s,
     f'=IF({rej(Q6s, K6, "dec (6B)")},"Yes, weakly","No evidence")',
     f'="Slope "&TEXT({R(Q6s,K6,"b1")},"0.00")&", R squared "&TEXT({R(Q6s,K6,"r2")},"0.00")&", P "&{P_(R(Q6s,K6,"pv2"))}',
     f'=IF({rej(Q6s, K6, "dec (6B)")},"Account size explains only "&TEXT({R(Q6s,K6,"r2")},"0%")&" of the variation in likes, so the content matters more.","Account size does not clearly predict likes.")'),
]
header_row(st, ["Chapter", "Question", "Answer", "Key evidence", "What it means for the story", "Go to"], row=5, col=1, freeze=False)
for i, (chap, q, sh, ans, ev, mean) in enumerate(story_rows, 6):
    for j, v in enumerate([chap, q, ans, ev, mean], 1):
        c = st.cell(row=i, column=j, value=v)
        c.font, c.border, c.alignment = (f_bold if j == 3 else f_norm), box, wrap
    link(st.cell(row=i, column=6), sh, "Open sheet  >")
    st.cell(row=i, column=6).border = box
    st.row_dimensions[i].height = 44
rr = 6 + len(story_rows) + 1
for col in "ABCDEF":
    st[f"{col}{rr}"].fill = fill_story
st[f"A{rr}"], st[f"A{rr}"].font = "THE ANSWER", f_story
st.merge_cells(f"A{rr + 1}:F{rr + 1}")
st[f"A{rr + 1}"] = (f'=IF(AND({rej(Q1s, K1)},{rej(Q2s, K2)},NOT({rej(Q3s, K3)})),'
                    + lit("Closer to hype than concern. Most AI posts draw mostly positive reactions and negativity is a minority on a typical post (Chapter 1). Even posts about AI and jobs or ethics are not clearly more negative (Chapter 2), and negative comments are not rewarded with more likes (Chapter 3). ")
                    + "&"
                    + lit("Engagement itself is very uneven and only weakly tied to account size, so what a post shows matters more than who posts it (Chapter 4).")
                    + "," + lit("Mixed: the chapters above do not all point the same way, so read each one.") + ")")
st[f"A{rr + 1}"].font, st[f"A{rr + 1}"].alignment, st[f"A{rr + 1}"].fill = f_bold, wrap, fill_story
st.row_dimensions[rr + 1].height = 62
rr += 3
st[f"A{rr}"], st[f"A{rr}"].font = "How much to trust it", f_sub
trust = [
    "The posts come from 9 hashtags over two weeks, not a random sample of Instagram, so the answer describes these hashtags at that time.",
    "Two AI models labeled the emotions. Q3 shows this can change a comparison, so it is checked there (3F).",
    f'="Ten main tests were run. Even after the strict Bonferroni correction, "&{BONF_REF}&" of "&{KT_REF}&" still reject H0, so the main conclusions do not rest on luck."',
    "Differences and relationships show association, not cause: topics, formats and follower counts were not assigned at random.",
]
for i, t in enumerate(trust, rr + 1):
    st.merge_cells(f"A{i}:F{i}")
    st[f"A{i}"], st[f"A{i}"].font, st[f"A{i}"].alignment = t, f_norm, wrap
    st.row_dimensions[i].height = 30
rr += len(trust) + 1
link(st[f"A{rr}"], "Errors_Limitations", "Full errors and limitations  >")
rr += 2
st[f"A{rr}"], st[f"A{rr}"].font = "Reading order", f_sub
order_links = [("Step1_Problem_Data", "Step 1: the problem, the data and first hints"),
               ("Step2_3_Hypotheses", "Steps 2 and 3: hypotheses and why each test was chosen"),
               ("Q1_Positive_Majority", "Chapter 1: Q1 and Q2, the mood"),
               ("Q3_Topic_Negativity", "Chapter 2: Q3, does the topic change the mood? (main test)"),
               ("Q4_Comment_Likes", "Chapter 3: Q4, do people reward negativity?"),
               ("Q5_Engagement_Spread", "Chapter 4: Q5 and Q6, how engagement behaves"),
               ("Errors_Limitations", "Errors, power and limitations"),
               ("Course_Coverage", "Where each course topic is used"),
               ("Summary", "All tests in one table")]
for i, (sh, lab) in enumerate(order_links, rr + 1):
    link(st[f"A{i}"], sh, lab)
st[f"A{rr + len(order_links) + 2}"] = ("Every question sheet reads the same way: a green box saying where it fits, then hypotheses, "
                                       "assumptions, calculation, P-value and critical value, decision, finding, Type I and II errors, "
                                       "and a green box saying what the result means, with a link to the next question.")
st[f"A{rr + len(order_links) + 2}"].font = f_note
for col, w in zip("ABCDEF", (20, 38, 13, 40, 58, 14)):
    st.column_dimensions[col].width = w

# ================= Course coverage =================
cov = wb.create_sheet("Course_Coverage")
cov.sheet_view.showGridLines = False
cov["A1"], cov["A1"].font = "Course coverage: where each topic is used", f_title
cov["A2"], cov["A2"].font = "Every topic from the course outline, the sheet where it is applied, and how it serves the story.", f_note
cov_rows = [
    ("Descriptive statistics", "Step1_Problem_Data", "Mean, median, SD, skewness, histogram; shows why log ER is needed"),
    ("Levels of measurement", "Step1_Problem_Data", "Every variable classified as nominal, interval or ratio"),
    ("Sample space and events", "Step1_Problem_Data", "S = posts with a group and a mood; events N (mostly negative) and C (concern topic)"),
    ("Set operations (union, intersection, complement)", "Step1_Problem_Data", "P(N and C), P(N or C), P(not N)"),
    ("Probability axioms and rules", "Step1_Problem_Data", "Addition rule and complement rule"),
    ("Counting sample points", "Q3_Topic_Negativity", "COMBIN: number of ways to split posts into two groups (3E)"),
    ("Conditional probability", "Q3_Topic_Negativity", "P(N | C) and P(N | not C) (3D)"),
    ("Independence", "Q3_Topic_Negativity", "P(N and C) vs P(N) x P(C); tested with chi-square (3B, 3D)"),
    ("Law of total probability", "Q3_Topic_Negativity", "P(N) rebuilt from the two conditional probabilities (3D)"),
    ("Bayes' theorem", "Q3_Topic_Negativity", "P(C | N): how likely a negative post is a concern post (3D)"),
    ("Random variables, PMF", "Q1_Positive_Majority", "X = number of mostly positive posts; P(X = x); hashtag PMF in Appendix A"),
    ("Expected value and variance", "Q1_Positive_Majority", "E[X] = np, Var(X) = npq; also Q2 (x-bar, s squared) and Q4 (D)"),
    ("Cumulative distribution function", "Appendix_A_Poisson", "Poisson CDF table; binomial CDF used in the Q1 exact test"),
    ("Bernoulli and binomial distributions", "Q1_Positive_Majority", "Each post is a Bernoulli trial; exact binomial test"),
    ("Poisson distribution", "Appendix_A_Poisson", "Hashtags per post compared with a Poisson model"),
    ("Normal distribution", "Step1_Problem_Data", "z tests, normal approximation to the binomial, Shapiro-Wilk normality checks"),
    ("Exponential and other continuous models", "Course_Coverage", "Not applied: the data has no waiting-time variable that suits them"),
    ("Joint behaviour, covariance, correlation", "Q6_Relationships", "Covariance and correlation of log likes and log comments (6A)"),
    ("Linear regression", "Q6_Relationships", "Log followers predicting log likes, slope t test (6B)"),
    ("Confidence intervals", "Q2_Negative_Share", "An interval matching every test (Q1 to Q6)"),
    ("Hypotheses, alpha, P-value, critical value, decision", "Step2_3_Hypotheses", "Used identically on every question sheet"),
    ("Test for a proportion", "Q1_Positive_Majority", "Q1; also Appendix B"),
    ("Test for a mean (t; z not used because sigma is unknown)", "Q2_Negative_Share", "Q2"),
    ("Test for a variance (chi-square)", "Q5_Engagement_Spread", "Q5a"),
    ("Two means, independent (Welch t)", "Q3_Topic_Negativity", "Q3 main test (3A)"),
    ("Two means, paired", "Q4_Comment_Likes", "Q4"),
    ("Two proportions", "Q3_Topic_Negativity", "3C"),
    ("Two variances (F test)", "Q5_Engagement_Spread", "Q5b"),
    ("Chi-square test of independence", "Q3_Topic_Negativity", "3B"),
    ("Chi-square goodness of fit", "Appendix_A_Poisson", "Poisson fit"),
    ("Resampling (bootstrap, permutation)", "Q3_Topic_Negativity", "Permutation test (3E); bootstrap in Q5a"),
    ("Type I and II errors, power", "Errors_Limitations", "Stated for every test; power for Q1 to Q3"),
    ("Multiple testing", "Errors_Limitations", "Family-wise error and Bonferroni check"),
]
header_row(cov, ["Course topic", "Status", "Where", "How it is used in the story"], row=4, col=1, freeze=False)
for i, (topic, sh, how) in enumerate(cov_rows, 5):
    status = "Not applied" if how.startswith("Not applied") else "Applied"
    for j, v in enumerate([topic, status, None, how], 1):
        c = cov.cell(row=i, column=j, value=v)
        c.font, c.border, c.alignment = f_norm, box, wrap
    if status == "Applied":
        link(cov.cell(row=i, column=3), sh, sh)
    cov.cell(row=i, column=3).border = box
    cov.row_dimensions[i].height = 28
for col, w in zip("ABCD", (44, 12, 24, 70)):
    cov.column_dimensions[col].width = w
cov.freeze_panes = "A5"

# ================= Summary =================
sm = summary_ws
sm.sheet_view.showGridLines = False
sm["A1"], sm["A1"].font = "Summary: Hype or concern? How Instagram reacts to AI", f_title
sm["A2"], sm["A2"].font = "Every value links to its question sheet. alpha = 0.05.", f_note
srows = [
    ("Q1", "Proportion z", "p = 0.5", "p > 0.5", "Q1_Positive_Majority", K1, "z", "pv", "zc", "dec", "find"),
    ("Q1", "Exact binomial", "p = 0.5", "p > 0.5", "Q1_Positive_Majority", K1, None, "pvb", None, "decb", None),
    ("Q2", "One-mean t", "mu = 0.5", "mu < 0.5", "Q2_Negative_Share", K2, "t", "pv", "tc", "dec", "find"),
    ("Q3 (main)", "Welch t", "mu1 = mu2", "mu1 > mu2", "Q3_Topic_Negativity", K3, "t", "pv", "tc", "dec", "find"),
    ("Q3", "Chi-square independence", "independent", "dependent", "Q3_Topic_Negativity", K3, "chi", "pvx", "xc", "dec (3B)", "find (3B)"),
    ("Q3", "Two-proportion z", "p1 = p2", "p1 > p2", "Q3_Topic_Negativity", K3, "z2", "pvz", "zc2", "dec (3C)", "find (3C)"),
    ("Q3", "Permutation test", "mu1 = mu2", "mu1 > mu2", "Q3_Topic_Negativity", K3, None, "pvp", None, "decp", None),
    ("Q4", "Paired t", "mu_d = 0", "mu_d <> 0", "Q4_Comment_Likes", K4, "t", "pv", "tc", "dec", "find"),
    ("Q5a", "Variance chi-square", "sigma = sigma0", "sigma <> sigma0", "Q5_Engagement_Spread", K5, "x2", "pv", "cr", "dec", "find"),
    ("Q5a", "Bootstrap", "sigma = sigma0", "sigma <> sigma0", "Q5_Engagement_Spread", K5, None, None, None, "decboot", None),
    ("Q5b", "F test", "sigma1^2 = sigma2^2", "sigma1^2 <> sigma2^2", "Q5_Engagement_Spread", K5, "F", "pvf", "fr", "dec (5B)", "find (5B)"),
    ("Q6", "Correlation t", "rho = 0", "rho <> 0", "Q6_Relationships", K6, "t", "pv", "tc", "dec", "find"),
    ("Q6", "Slope t", "beta1 = 0", "beta1 <> 0", "Q6_Relationships", K6, "t2", "pv2", "tc", "dec (6B)", "find (6B)"),
    ("App. A", "Poisson goodness of fit", "Poisson", "not Poisson", "Appendix_A_Poisson", KA, "x2", "pv", "xc", "dec", "find"),
    ("App. B", "Proportion z (Reels)", "p = 0.5", "p <> 0.5", "Appendix_B_Reels", KB, "z", "pv", "zc", "dec", "find"),
]
out = []
CHAP = {"Q1": "1. The mood", "Q2": "1. The mood", "Q3": "2. The topic", "Q4": "3. Rewarding negativity",
        "Q5": "4. Engagement", "Q6": "4. Engagement", "Ap": "Extra"}
for q, test, h0, h1, sh, K, stt, pv, cv, dec, fd in srows:
    ref = lambda k: f"={sh}!{K[k]}" if k else "n/a"
    out.append([CHAP[q[:2]], q, test, h0, h1, ref(stt), ref(pv), ref(cv), ref(dec), ref(fd) if fd else "See sheet"])
table(sm, 4, 1, ["Chapter", "Question", "Test", "H0", "H1", "Statistic", "P-value", "Critical value", "Decision", "Plain-language finding"],
      out, fmts=[None, None, None, None, None, "0.000", "0.000000", "0.000", None, None], widths=[20, 10, 22, 16, 18, 11, 12, 11, 17, 70])
link(sm["A3"], "Story", "Read the Story sheet first for what these results mean together  >")
for i in range(5, 5 + len(out)):
    for j in range(6, 11):
        sm.cell(row=i, column=j).font = f_link
    sm.row_dimensions[i].height = 30
sm.freeze_panes = "A5"
sm.cell(row=6 + len(out), column=1, value="Critical value: the right-tail or upper value; two-tailed tests reject outside plus or minus this value (Q5 also has a lower value on its sheet).").font = f_note

# ================= README =================
rd.sheet_view.showGridLines = False
rd.column_dimensions["A"].width, rd.column_dimensions["B"].width = 24, 110
rd["A1"], rd["A1"].font = "Hype or concern: how does Instagram react to AI? Hypothesis testing workbook", f_title
r = 3


def para(title, text):
    global r
    rd[f"A{r}"], rd[f"A{r}"].font, rd[f"A{r}"].alignment = title, f_sub, wrap
    rd[f"B{r}"], rd[f"B{r}"].font, rd[f"B{r}"].alignment = text, f_norm, wrap
    rd.row_dimensions[r].height = max(15, 14 * (len(text) // 115 + 1))
    r += 2


para("Purpose", "This workbook answers one problem, how people on Instagram react to posts about AI, with hypothesis tests. "
     "It follows the same steps throughout: problem, hypotheses, assumptions that decide the test, calculation, P-value and "
     "critical value, decision, plain-language finding, Type I and Type II errors, and limitations.")
para("How to read it", "Start with the Story sheet. It tells the whole study as four chapters (the mood, the topic, "
     "rewarding negativity, engagement), gives each answer in plain words, and links to the sheet behind it. Each question "
     "sheet opens with a green box saying where it fits in the story and closes with a green box saying what the result "
     "means, with a link to the next question. Summary lists every test in one table. Course_Coverage shows where each "
     "course topic is used. The data sheets come last: Mapping, Raw_Posts, Raw_Comments, Clean_Posts, Clean_Comments "
     "and Post_Emotion.")
para("Data", "104 public Instagram posts were collected with a Selenium scraper from 9 hashtag pages between 16 and 30 "
     "November 2026 (#aijobs 21 posts, #aiart 20, and #aitakeover, #aiethics, #futureofwork, #aimemes, #aitools, #chatgpt "
     "and #artificialintelligence 9 each), with the 5,425 comments visible on them and each account's follower count.")
para("Labeling", "Each post was given a content type and each comment an emotion by an AI model: gpt-6-sol for the 20 "
     "#aiart pilot posts and their comments, claude-opus-5-5 for the rest. Content types were merged into topic groups and "
     "emotions into positive (admiration, joy, excitement, longing), negative (skepticism, anger, fear, sadness) or excluded "
     "before testing. Both mappings are on the Mapping sheet.")
para("Course coverage", "See the Course_Coverage sheet: every course topic, the sheet where it is applied, and how it "
     "serves the story. Exponential and similar continuous models are not applied because the data has no waiting-time "
     "variable that suits them.")
para("Colours", "Blue text: inputs and values computed in Python (normality p-values, resamples), each with a note. Green "
     "text: links from another sheet. Black: formulas. Yellow cells: key results and editable inputs. Changing an input "
     "(alpha, the emotion mapping, the minimum comment counts) updates every test.")
para("Tools", "Data collection and cleaning in Python (pandas). All test calculations are Excel formulas (NORMSDIST, "
     "BINOMDIST, TDIST, CHIDIST, FDIST, POISSON and related functions).")

# ================= sheet order and save =================
order = ["README", "Story", "Summary", "Step1_Problem_Data", "Step2_3_Hypotheses", "Q1_Positive_Majority", "Q2_Negative_Share",
         "Q3_Topic_Negativity", "Q4_Comment_Likes", "Q5_Engagement_Spread", "Q6_Relationships", "Errors_Limitations",
         "Course_Coverage", "Appendix_A_Poisson", "Appendix_B_Reels", "Mapping", "Raw_Posts", "Raw_Comments", "Clean_Posts",
         "Clean_Comments", "Post_Emotion"]
wb._sheets = [wb[n] for n in order]
wb.active = 1
wb.calculation = CalcProperties(fullCalcOnLoad=True)
wb.save(OUT)

# ---------- reference values for verification ----------
ct = pd.crosstab(g.grp, np.where(g.neg > g.pos, "neg", "pos"))
print("saved", OUT)
print("Q1 z", (51 / 67 - .5) / np.sqrt(.25 / 67), "binom", stats.binomtest(int((inc.pos > inc.neg).sum()), len(inc), .5, alternative="greater").pvalue)
print("Q2", stats.ttest_1samp(inc.share, .5, alternative="less"))
print("Q3 welch", stats.ttest_ind(ga, gb, equal_var=False, alternative="greater"), "chi2", stats.chi2_contingency(ct, correction=False)[:2], "perm p", perm_p)
print("Q4 n", len(dpair), stats.ttest_1samp(dpair, 0))
print("Q5b F", reel_x.var() / oth_x.var(), len(reel_x), len(oth_x))
print("Q6 r", stats.pearsonr(ly, lc), "slope", lr.slope, lr.pvalue)
