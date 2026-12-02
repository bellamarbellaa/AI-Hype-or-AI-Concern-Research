# Extra sheets for version 2 (run from build_submission_workbook_v2.py).
import io
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from openpyxl.drawing.image import Image as XLImage
from openpyxl.worksheet.datavalidation import DataValidation


def CC(col):
    return f"Clean_Comments!${col}$2:${col}${C_LAST}"


def put(ws, r, c, v, fmt=None, font=f_norm, fill=None, border=True, align=None):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if fill:
        cell.fill = fill
    if border:
        cell.border = box
    cell.alignment = align or wrap
    return cell


def note(ws, r, text, last="J", height=None, font=f_norm):
    ws.merge_cells(f"A{r}:{last}{r}")
    ws[f"A{r}"], ws[f"A{r}"].font, ws[f"A{r}"].alignment = text, font, wrap
    ws.row_dimensions[r].height = height or max(15, 14 * (len(text) // 110 + 1))


def new_sheet(name, title, widths):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    ws["A1"], ws["A1"].font = title, f_title
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    return ws


# ================= Descriptives =================
d = new_sheet("Descriptives", "Descriptive statistics", [34, 30, 12, 12, 12, 12, 12, 12, 12, 10])
note(d, 2, "These summaries describe only the posts and comments collected. All values are live formulas.", font=f_note)
r = 4
d[f"A{r}"], d[f"A{r}"].font = "Frequency of the categorical variables", f_sub
header_row(d, ["Variable", "Category", "Frequency", "Percentage"], row=r + 1, freeze=False)
r += 2
groups = [
    ("Topic group (posts)", [("Concern", CP("O"), "concern"), ("Practical", CP("O"), "practical"), ("Creative", CP("O"), "creative"), ("No topic group", CP("O"), "")]),
    ("Format (posts)", [("Reel", CP("F"), "reel"), ("Photo", CP("F"), "photo"), ("Carousel", CP("F"), "carousel")]),
    ("Post mood (posts with enough emotional comments)", [("Mostly positive", PE("N"), "positive"), ("Mostly negative", PE("N"), "negative")]),
    ("Comment valence (comments)", [("Positive", CCI, "positive"), ("Negative", CCI, "negative"), ("Excluded", CCI, "excluded"), ("Unlabeled", CCI, "unlabeled")]),
]
for var, cats in groups:
    first, last = r, r + len(cats) - 1
    for k, (lab, rng_, crit) in enumerate(cats):
        put(d, r, 1, var if k == 0 else None)
        put(d, r, 2, lab)
        put(d, r, 3, f'=COUNTIF({rng_},"{crit}")', "#,##0")
        put(d, r, 4, f"=C{r}/SUM($C${first}:$C${last})", "0.0%")
        r += 1
r += 1
d[f"A{r}"], d[f"A{r}"].font = "Summary statistics of the numerical variables", f_sub
r += 1
header_row(d, ["Variable", "n", "Mean", "Median", "SD", "Min", "Q1", "Q3", "Max", "Skew"], row=r, freeze=False)
r += 1
for lab, rng_, fmt in [("Followers", CP("J"), "#,##0"), ("Likes (visible)", CP("H"), "#,##0"), ("Comments reported", CP("I"), "#,##0.0"),
                       ("Hashtags per post", CP("K"), "0.00"), ("Likes per comment", CC("D"), "0.00"), ("Engagement rate", CP("Q"), "0.000"),
                       ("Log engagement rate", CP("R"), "0.000"), ("Negative share", PE("J"), "0.000"), ("Likes difference (Q4)", PE("R"), "0.000")]:
    put(d, r, 1, lab)
    put(d, r, 2, f"=COUNT({rng_})", "#,##0")
    for j, frm in enumerate(["AVERAGE({})", "MEDIAN({})", "STDEV({})", "MIN({})", "QUARTILE({},1)", "QUARTILE({},3)", "MAX({})"], 3):
        put(d, r, j, "=" + frm.format(rng_), fmt)
    put(d, r, 10, f"=SKEW({rng_})", "0.00")
    r += 1
put(d, r, 1, "Mode: hashtags per post"); put(d, r, 2, f"=MODE({CP('K')})", "0"); r += 1
put(d, r, 1, "Mode: likes per comment"); put(d, r, 2, f"=MODE({CC('D')})", "0"); r += 2
d[f"A{r}"], d[f"A{r}"].font = "Frequency distribution of negative share (class width 0.20)", f_sub
r += 1
header_row(d, ["Negative share (class)", "Frequency", "Relative frequency", "Percentage", "Cumulative"], row=r, freeze=False)
r += 1
f0 = r
for k, (lab, lo, hi) in enumerate([("0.00 to under 0.20", 0, .2), ("0.20 to under 0.40", .2, .4), ("0.40 to under 0.60", .4, .6),
                                   ("0.60 to under 0.80", .6, .8), ("0.80 to 1.00", .8, 1)]):
    op = "<=" if hi == 1 else "<"
    put(d, r, 1, lab)
    put(d, r, 2, f'=COUNTIFS({PE("J")},">="&{lo},{PE("J")},"{op}"&{hi})', "0")
    put(d, r, 3, f"=B{r}/SUM($B${f0}:$B${f0 + 4})", "0.000")
    put(d, r, 4, f"=C{r}", "0.0%")
    put(d, r, 5, f"=SUM($B${f0}:B{r})", "0")
    r += 1
r += 1
d[f"A{r}"], d[f"A{r}"].font = "Groups compared in the tests", f_sub
r += 1
header_row(d, ["Group", "Chapter", "n", "Mean", "Median", "SD", "Variance"], row=r, freeze=False)
r += 1
for lab, ch_, rng_ in [("Negative share, concern", "2 Topic", PE("L")), ("Negative share, other", "2 Topic", PE("M")),
                       ("Other: practical only", "2 Topic", PE("S")), ("Other: creative only", "2 Topic", PE("T")),
                       ("Log likes, negative comments", "3 Likes", PE("V")), ("Log likes, positive comments", "3 Likes", PE("U")),
                       ("Log ER, later posts", "4 Engagement", CP("T")), ("Log ER, pilot posts", "4 Engagement", CP("S")),
                       ("Log ER, Reels", "4 Engagement", CP("U")), ("Log ER, photos and carousels", "4 Engagement", CP("V"))]:
    put(d, r, 1, lab); put(d, r, 2, ch_); put(d, r, 3, f"=COUNT({rng_})", "0")
    for j, fn in enumerate(["AVERAGE", "MEDIAN", "STDEV", "VAR"], 4):
        put(d, r, j, f"={fn}({rng_})", "0.000")
    r += 1

# ================= Normality plots =================
np_ws = new_sheet("Normality_Plots", "Normality: histograms and normal Q-Q plots", [120])
np_ws["A2"], np_ws["A2"].font = ("Static pictures drawn in Python from the same data. Points close to the line suggest a normal "
                                 "shape.", f_note)


def qq_image(sets):
    rows = (len(sets) + 1) // 2
    fig_, ax = plt.subplots(rows, 4, figsize=(9, 2.5 * rows), squeeze=False)
    for a in ax.flat:
        a.set_visible(False)
    for i, (t, v) in enumerate(sets):
        v = np.asarray(v, float)
        v = v[~np.isnan(v)]
        r_, c_ = i // 2, (i % 2) * 2
        a, b_ = ax[r_, c_], ax[r_, c_ + 1]
        a.set_visible(True)
        b_.set_visible(True)
        a.hist(v, bins=10, color="#2a78d6", edgecolor="white")
        a.set_title(f"{t}\nn = {len(v)}", fontsize=11, loc="left")
        (x, y), (sl, ic, _) = stats.probplot(v, dist="norm")
        b_.scatter(x, y, s=10, color="#2a78d6")
        b_.plot(x, sl * x + ic, color="#c0392b", lw=1)
        b_.set_title("Normal Q-Q plot\n ", fontsize=11, loc="left")
        for z in (a, b_):
            z.tick_params(labelsize=9)
            z.spines[["top", "right"]].set_visible(False)
    plt.tight_layout(h_pad=1.2)
    buf = io.BytesIO()
    plt.savefig(buf, format="png", dpi=100)
    plt.close()
    buf.seek(0)
    return XLImage(buf), 2.5 * rows * 100


vis_ = posts[posts.er > 0]
later_ = vis_[vis_.model != "gpt-6-sol"].log_er
pilot_ = vis_[vis_.model == "gpt-6-sol"].log_er
img1, h1_ = qq_image([("Negative share, all posts (Q2)", inc.share), ("Negative share, concern (Q3)", ga),
                      ("Negative share, other (Q3)", gb), ("Paired differences (Q4)", dpair)])
img2, h2_ = qq_image([("Log ER, later posts (Q5a)", later_), ("Log ER, pilot posts (Q5a)", pilot_),
                      ("Log ER, Reels (Q5b)", vis_[vis_.format == "reel"].log_er),
                      ("Log ER, other formats (Q5b)", vis_[vis_.format != "reel"].log_er),
                      ("Regression residuals (Q6)", ly - (lr.intercept + lr.slope * lx))])
np_ws["A4"], np_ws["A4"].font = "Comment measures", f_sub
np_ws.add_image(img1, "A5")
row2 = 5 + int(h1_ // 20) + 2
np_ws[f"A{row2}"], np_ws[f"A{row2}"].font = "Engagement measures", f_sub
np_ws.add_image(img2, f"A{row2 + 1}")

# ================= Check_Data: per-post counts under each label choice =================
SCEN = [("main", "Main analysis"), ("words", "Words only (emoji-only comments excluded)"),
        ("conf", "Labels with confidence 0.8 or higher only"), ("strict", "Anger and sadness labels excluded"),
        ("dups", "Repeated comment rows removed"), ("nopilot", "Without the 20 pilot posts")]
FIELDS = ["pos", "neg", "loglikes_pos", "loglikes_neg", "share", "leans_pos", "share_concern", "share_other", "mood", "likes_diff"]
cd = wb.create_sheet("Check_Data")
header_row(cd, ["post_id", "group", "labeler"] + [f"{k}_{f}" for k, _ in SCEN for f in FIELDS])
cd.freeze_panes = "D2"
COLS = {}
for s_i, (k, _) in enumerate(SCEN):
    COLS[k] = {f: get_column_letter(4 + s_i * len(FIELDS) + j) for j, f in enumerate(FIELDS)}
for i in range(2, P_LAST + 1):
    for j, frm in enumerate([f"=Post_Emotion!B{i}", f"=Post_Emotion!K{i}", f"=Post_Emotion!D{i}"], 1):
        cd.cell(row=i, column=j, value=frm).font = f_link
    for k, _ in SCEN:
        c_ = COLS[k]
        p_, n_ = f"{c_['pos']}{i}", f"{c_['neg']}{i}"
        if k == "main":
            f = {"pos": f"=Post_Emotion!E{i}", "neg": f"=Post_Emotion!F{i}",
                 "loglikes_pos": f"=Post_Emotion!O{i}", "loglikes_neg": f"=Post_Emotion!P{i}"}
        elif k == "nopilot":
            f = {"pos": f'=IF($C{i}="gpt-6-sol",0,Post_Emotion!E{i})', "neg": f'=IF($C{i}="gpt-6-sol",0,Post_Emotion!F{i})',
                 "loglikes_pos": f"=Post_Emotion!O{i}", "loglikes_neg": f"=Post_Emotion!P{i}"}
        else:
            val_col = CC("K") if k == "strict" else CCI
            extra = {"words": f',{CC("C")},"text"', "conf": f',{CC("G")},">=0.8"', "strict": "", "dups": f',{CC("L")},0'}[k]
            f = {}
            for fld, v_, cnt_ in (("pos", "positive", p_), ("neg", "negative", n_)):
                f[fld] = f'=COUNTIFS({CCE},$A{i},{val_col},"{v_}"{extra})'
                f[f"loglikes_{fld}"] = f'=IF({cnt_}=0,"",AVERAGEIFS({CCJ},{CCE},$A{i},{val_col},"{v_}"{extra}))'
        sh = f"{c_['share']}{i}"
        f["share"] = f'=IF({p_}+{n_}>={MIN_EMO},{n_}/({p_}+{n_}),"")'
        f["leans_pos"] = f'=IF({sh}="","",IF({p_}>{n_},1,0))'
        f["share_concern"] = f'=IF($B{i}="concern",{sh},"")'
        f["share_other"] = f'=IF($B{i}="other",{sh},"")'
        f["mood"] = f'=IF({sh}="","",IF({n_}>{p_},"negative","positive"))'
        f["likes_diff"] = f'=IF(AND({p_}>={MIN_EACH},{n_}>={MIN_EACH}),{c_["loglikes_neg"]}{i}-{c_["loglikes_pos"]}{i},"")'
        for fld in FIELDS:
            c = cd[f"{c_[fld]}{i}"]
            c.value, c.font = f[fld], f_norm
            if fld in ("loglikes_pos", "loglikes_neg", "share", "share_concern", "share_other", "likes_diff"):
                c.number_format = "0.000"
for j in range(1, 4 + len(SCEN) * len(FIELDS)):
    cd.column_dimensions[get_column_letter(j)].width = 14


def CD(k, f):
    c = COLS[k][f]
    return f"Check_Data!${c}$2:${c}${P_LAST}"


GROUPCOL = f"Check_Data!$B$2:$B${P_LAST}"

# ================= Label_Checks =================
lc = new_sheet("Label_Checks", "How much do Q1 to Q4 depend on the comment labels?", [44, 11, 11, 11, 11, 11, 18, 18, 22, 22])
note(lc, 2, "Each row re-runs the same test after changing which labels or comments are counted. alpha = 0.05. These checks "
     "were chosen after the main results were seen. They show sensitivity to label choices; they do not show whether any "
     "label is correct (only a human check can do that: see Hand_Check).")


def block(r, title, headers, make):
    lc[f"A{r}"], lc[f"A{r}"].font = title, f_sub
    header_row(lc, ["Label choice"] + headers, row=r + 1, freeze=False)
    r += 2
    main_row = r
    for k, lab in SCEN:
        put(lc, r, 1, lab)
        for j, (frm, fmt) in enumerate(make(k, r, main_row), 2):
            put(lc, r, j, frm, fmt, fill=fill_key if k == "main" else None)
        r += 1
    return r + 1


def dec(pcell, main_row, pcol):
    return (f'=IF({pcell}<=0.05,"Reject H0","Fail to reject")&IF(({pcell}<=0.05)=({pcol}${main_row}<=0.05),""," (CHANGED)")', None)


def mk1(k, r, m):
    L = CD(k, "leans_pos")
    return [(f"=COUNT({L})", "0"), (f"=SUM({L})", "0"), (f"=C{r}/B{r}", "0.000"), (f"=(D{r}-0.5)/SQRT(0.25/B{r})", "0.000"),
            (f"=1-NORMSDIST(E{r})", "0.00000"), dec(f"F{r}", m, "F")]


def mk2(k, r, m):
    S_ = CD(k, "share")
    return [(f"=COUNT({S_})", "0"), (f"=AVERAGE({S_})", "0.000"), (f"=STDEV({S_})", "0.000"),
            (f"=(C{r}-0.5)/(D{r}/SQRT(B{r}))", "0.000"), (f"=IF(E{r}<0,TDIST(-E{r},B{r}-1,1),1-TDIST(E{r},B{r}-1,1))", "0.00000"),
            dec(f"F{r}", m, "F")]


def mk3(k, r, m):
    a, b = CD(k, "share_concern"), CD(k, "share_other")
    va, vb = f"VAR({a})/B{r}", f"VAR({b})/C{r}"
    t = f"G{r}"
    df = f"({va}+{vb})^2/(({va})^2/(B{r}-1)+({vb})^2/(C{r}-1))"
    return [(f"=COUNT({a})", "0"), (f"=COUNT({b})", "0"), (f"=AVERAGE({a})", "0.000"), (f"=AVERAGE({b})", "0.000"),
            (f"=D{r}-E{r}", "0.000"), (f"=F{r}/SQRT({va}+{vb})", "0.000"),
            (f"=IF({t}>0,TDIST({t},{df},1),1-TDIST(-{t},{df},1))", "0.000"), dec(f"H{r}", m, "H")]


def mk3x(k, r, m):
    M_ = CD(k, "mood")
    cnt_ = lambda g_, md: f'=COUNTIFS({GROUPCOL},"{g_}",{M_},"{md}")'
    a, b, c_, d_ = f"B{r}", f"C{r}", f"D{r}", f"E{r}"
    chi = f"=({a}+{b}+{c_}+{d_})*({a}*{d_}-{b}*{c_})^2/(({a}+{b})*({c_}+{d_})*({a}+{c_})*({b}+{d_}))"
    return [(cnt_("concern", "negative"), "0"), (cnt_("concern", "positive"), "0"), (cnt_("other", "negative"), "0"),
            (cnt_("other", "positive"), "0"), (chi, "0.000"), (f"=CHIDIST(F{r},1)", "0.000"), dec(f"G{r}", m, "G")]


def mk4(k, r, m):
    D_ = CD(k, "likes_diff")
    return [(f"=COUNT({D_})", "0"), (f"=AVERAGE({D_})", "0.000"), (f"=STDEV({D_})", "0.000"),
            (f"=C{r}/(D{r}/SQRT(B{r}))", "0.000"), (f"=TDIST(ABS(E{r}),B{r}-1,2)", "0.000"), dec(f"F{r}", m, "F")]


r = block(4, "Q1: proportion of mostly positive posts (H1: p > 0.5)", ["n", "x", "p-hat", "z", "P-value", "Decision"], mk1)
r = block(r, "Q2: mean negative share (H1: mu < 0.5)", ["n", "Mean", "SD", "t", "P-value", "Decision"], mk2)
r = block(r, "Q3: two-sample t test, concern vs other (H1: mu1 > mu2)",
          ["n concern", "n other", "Mean concern", "Mean other", "Difference", "t", "P-value", "Decision"], mk3)
r = block(r, "Q3: chi-square test of independence (topic group x post mood)",
          ["Concern neg", "Concern pos", "Other neg", "Other pos", "Chi-square", "P-value", "Decision"], mk3x)
r = block(r, "Q4: paired t test on comment likes (H1: mu_d <> 0)", ["pairs", "d-bar", "SD", "t", "P-value", "Decision"], mk4)

lc[f"A{r}"], lc[f"A{r}"].font = "How wrong would the labels need to be to overturn Q1 or Q2?", f_sub
r += 1
m1 = 6
put(lc, r, 1, "Q1: smallest x that still rejects H0")
put(lc, r, 2, f"=ROUNDUP(B{m1}*(0.5+NORMSINV(0.95)*SQRT(0.25/B{m1})),0)", "0"); r += 1
put(lc, r, 1, "Q1: mostly positive posts that must change for H0 to stand")
put(lc, r, 2, f"=C{m1}-B{r - 1}+1", "0", fill=fill_key); r += 2
q2m = f"Q2_Negative_Share!{K2['xb']}"
q2s, q2n, q2tc = f"Q2_Negative_Share!{K2['s']}", f"Q2_Negative_Share!{K2['n']}", f"Q2_Negative_Share!{K2['tc']}"
note(lc, r, "Q2: suppose a fraction f of the positive comments on every post were really negative. Each post's negative share s "
     "becomes s + f(1 - s), so the mean becomes x-bar + f(1 - x-bar) and the standard deviation (1 - f)s.")
r += 1
put(lc, r, 1, "Largest f at which Q2 still rejects H0")
kk = f"(ABS({q2tc})*{q2s}/SQRT({q2n}))"
put(lc, r, 2, f"=(0.5-{q2m}-{kk})/(1-{q2m}-{kk})", "0.0%", fill=fill_key); r += 1
put(lc, r, 1, "Try a value of f (editable)")
fcell = f"B{r}"
put(lc, r, 2, 0.2, "0%", font=f_input, fill=fill_key); r += 1
put(lc, r, 1, "Mean negative share under that f")
put(lc, r, 2, f"={q2m}+{fcell}*(1-{q2m})", "0.000"); r += 1
put(lc, r, 1, "t statistic under that f")
put(lc, r, 2, f"=(B{r - 1}-0.5)/((1-{fcell})*{q2s}/SQRT({q2n}))", "0.000"); r += 1
put(lc, r, 1, "Decision under that f")
put(lc, r, 2, f'=IF(B{r - 1}<={q2tc},"Reject H0","Fail to reject")'); r += 2
note(lc, r, "Reading the results: a comment wrongly labeled negative (for example a neutral remark marked as anger) makes the "
     "negative share too high, so correcting it would generally push Q1 and Q2 further the same way. It can move Q3 and Q4 either way. "
     "Q1 and Q2 keep their decision in every row above. Q3 and Q4 do not, so no firm conclusion should be drawn from them.",
     height=48)

# ================= Hand_Check =================
rng_h = np.random.default_rng(SEED)
lab = comments[comments.emotion.notna()].copy()
lab["val"] = np.select([lab.emotion.isin(POS), lab.emotion.isin(NEG)], ["positive", "negative"], default="excluded")
picks = []
for v_, k_ in (("positive", 50), ("negative", 50), ("excluded", 20)):
    pool = lab.index[lab.val == v_].to_numpy()
    picks.extend(rng_h.choice(pool, size=k_, replace=False))
picks = rng_h.permutation(picks)
caps = dict(zip(posts.url, posts.caption.fillna("")))
N_H, H0_ = len(picks), 20
H1_ = H0_ + N_H - 1
hc = new_sheet("Hand_Check", "Hand check of the comment labels (to be completed by a person)", [8, 10, 46, 70, 18])
note(hc, 2, "1. For each comment below, choose your own label in column E: positive (admiration, joy, excitement, wanting what "
     "is shown), negative (doubt or criticism, anger, fear, sadness) or excluded (neutral, surprise, asking for a prompt or "
     "link, advertising). 2. Do not open Hand_Check_Key until you finish. 3. Results appear below as you type. The sample is "
     "50 model-positive, 50 model-negative and 20 model-excluded comments in random order.", last="E", height=62)
KEY = lambda c: f"Hand_Check_Key!${c}$2:${c}${N_H + 1}"
YOU = f"$E${H0_}:$E${H1_}"
put(hc, 4, 1, "Labeled"); put(hc, 4, 2, f'=COUNTA({YOU})&" of {N_H}"')
header_row(hc, ["", "", "Model label group", "Checked / you agree", "Agreement"], row=5, freeze=False)
for i, v_ in enumerate(["positive", "negative", "excluded"], 6):
    put(hc, i, 3, v_)
    put(hc, i, 4, f'=COUNTIFS({KEY("B")},"{v_}",{YOU},"?*")&" / "&COUNTIFS({KEY("B")},"{v_}",{YOU},"{v_}")')
    put(hc, i, 5, f'=IFERROR(COUNTIFS({KEY("B")},"{v_}",{YOU},"{v_}")/COUNTIFS({KEY("B")},"{v_}",{YOU},"?*"),"")', "0%")
put(hc, 10, 3, "Model-positive comments you call negative")
put(hc, 10, 4, "Compare with the Q2 limit on Label_Checks")
put(hc, 10, 5, f'=IFERROR(COUNTIFS({KEY("B")},"positive",{YOU},"negative")/COUNTIFS({KEY("B")},"positive",{YOU},"?*"),"")', "0%", fill=fill_key)
header_row(hc, ["", "", "Count: model label (rows) by your label", "positive", "negative"], row=12, freeze=False)
put(hc, 12, 6, "excluded", font=f_head, fill=fill_head)
for i, v_ in enumerate(["positive", "negative", "excluded"], 13):
    put(hc, i, 3, "model " + v_)
    for j, y_ in enumerate(["positive", "negative", "excluded"], 4):
        put(hc, i, j, f'=COUNTIFS({KEY("B")},"{v_}",{YOU},"{y_}")', "0")
hc.column_dimensions["F"].width = 12
note(hc, 17, "A low agreement for either group means the conclusions that rely on these labels should be weakened further.", last="E", font=f_note)
header_row(hc, ["#", "post_id", "Post caption (start)", "Comment", "Your label"], row=H0_ - 1, freeze=False)
dv = DataValidation(type="list", formula1='"positive,negative,excluded"', allow_blank=True, showDropDown=False)
dv.error, dv.showErrorMessage = "Choose positive, negative or excluded.", True
hc.add_data_validation(dv)
dv.add(f"E{H0_}:E{H1_}")
key = wb.create_sheet("Hand_Check_Key")
header_row(key, ["#", "model_valence", "model_emotion"])
for n_, idx in enumerate(picks, 1):
    row_ = comments.loc[idx]
    rr_ = H0_ + n_ - 1
    put(hc, rr_, 1, n_)
    put(hc, rr_, 2, row_.post_url)
    cap_ = " ".join(str(caps.get(row_.post_url, "")).split())[:110]
    setv(put(hc, rr_, 3, None), cap_)
    setv(put(hc, rr_, 4, None), str(row_.text))
    put(hc, rr_, 5, None, font=f_input, fill=fill_key)
    setv(key.cell(row=n_ + 1, column=1), n_)
    setv(key.cell(row=n_ + 1, column=2), lab.val.loc[idx])
    setv(key.cell(row=n_ + 1, column=3), row_.emotion)
for col, w in zip("ABC", (8, 18, 18)):
    key.column_dimensions[col].width = w
key["E1"], key["E1"].font = "Model answers. Do not look until Hand_Check is finished.", f_bold
