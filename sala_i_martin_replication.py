# %%
# replication of Sala-i-Martin (1997), "I Just Ran Four Million Regressions"
# folder: C:\Users\THWENAT (millions.XLS and barlee_gdpsh5.xlsx (built from gdpsh5.prn, gdpsh4.prn and gdpwb.prn in barlee.zip)
# install once if needed: pip install xlrd openpyxl scipy pandas numpy matplotlib

import os, itertools, time, warnings, zipfile
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
from scipy.special import logsumexp
from scipy.stats import norm, skew, kurtosis
warnings.filterwarnings("ignore")

FOLDER      = r"C:\Users\THWENAT"
MILLIONS    = os.path.join(FOLDER, "millions.XLS")
BARLEE_XLSX = os.path.join(FOLDER, "barlee_gdpsh5.xlsx")
OUT_XLSX    = os.path.join(FOLDER, "replication_results.xlsx")

# %%
# to_build_barlee_excel

def read_prn(name, cols):
    path = os.path.join(FOLDER, name)
    if os.path.exists(path):
        text = open(path, encoding="latin-1").read()
    else:
        with zipfile.ZipFile(os.path.join(FOLDER, "barlee.zip")) as z:
            text = z.read(name).decode("latin-1")
    rows = [ln.split() for ln in text.splitlines() if len(ln.split()) == len(cols)]
    df = pd.DataFrame(rows, columns=cols).replace("NA", np.nan).astype(float)
    df.insert(0, "SHCODE", np.arange(1, len(df) + 1))
    return df

def build_barlee_excel():
    sh5 = ([f"gdpsh5{y}" for y in (50, 55, 60, 65, 70, 75, 80, 85, 89, 90)] + [f"grsh5{i}" for i in range(1, 7)]
           + ["grsh56a"] + [f"invsh5{i}" for i in range(1, 7)])
    sh4 = [f"gdpsh4{y}" for y in (50, 55, 60, 65, 70, 75, 80, 85)] + [f"grsh4{i}" for i in range(1, 6)] + [f"invsh4{i}" for i in range(1, 6)]
    wb = [f"gdpwb{y}" for y in (60, 65, 70, 75, 80, 85, 90)] + [f"grwb{i}" for i in range(1, 7)] + [f"invwb{i}" for i in range(1, 6)]
    with pd.ExcelWriter(BARLEE_XLSX) as w:
        read_prn("gdpsh5.prn", sh5).to_excel(w, sheet_name="gdpsh5", index=False)
        read_prn("gdpsh4.prn", sh4).to_excel(w, sheet_name="gdpsh4", index=False)
        read_prn("gdpwb.prn", wb).to_excel(w, sheet_name="gdpwb", index=False)


# %%
# loading the data and building the investment rate

vc = pd.read_excel(MILLIONS, sheet_name="Variable code", engine="xlrd")
vc.columns = ["x", "name"]
d = pd.read_excel(MILLIONS, sheet_name="BARROSHO", engine="xlrd")
d["SHCODE"] = pd.to_numeric(d["#"], errors="coerce")
for c in d.columns:
    if c == "gamma" or (str(c).startswith("X") and str(c)[1:].isdigit()):
        d[c] = pd.to_numeric(d[c], errors="coerce")

b5 = pd.read_excel(BARLEE_XLSX, sheet_name="gdpsh5")
b4 = pd.read_excel(BARLEE_XLSX, sheet_name="gdpsh4")
bw = pd.read_excel(BARLEE_XLSX, sheet_name="gdpwb")

# average investment share 1960-90 (Summers-Heston 5.5)
b5["INV"] = b5[[f"invsh5{i}" for i in range(1, 7)]].mean(axis=1)
# other series, only used in the comparison at the end
b5["INV_SH55_6084"] = b5[[f"invsh5{i}" for i in range(1, 6)]].mean(axis=1)
b5["INV_SH4"] = b4[[f"invsh4{i}" for i in range(1, 6)]].mean(axis=1)
b5["INV_WB"] = bw[[f"invwb{i}" for i in range(1, 6)]].mean(axis=1)

m = d.merge(b5[["SHCODE", "gdpsh560", "INV", "INV_SH55_6084", "INV_SH4", "INV_WB"]], on="SHCODE", how="left")
m["INV_DS"] = m["X42"] + m["X43"]      # equipment + non-equipment investment

# merge check: log(gdpsh560) should equal X1
print("rows:", len(m), "| max difference log(gdpsh560) vs X1:", np.nanmax(np.abs(np.log(m["gdpsh560"]) - m["X1"])))
print("gamma missing:", m["gamma"].isna().sum(), "| INV missing:", m["INV"].isna().sum())

# %%
# variable names: code -> (number in appendix 1 of the paper, name). X35 (age) is not in the file

PAPER = {
 "X42":(1,"Equipment Investment"),"X23":(2,"Number of Years Open Economy"),"X53":(3,"Fraction of Confucius"),
 "X39":(4,"Rule of Law"),"X56":(5,"Fraction of Muslim"),"X32":(6,"Political Rights"),"X5":(7,"Latin American Dummy"),
 "X4":(8,"Sub-Saharan African Dummy"),"X33":(9,"Civil Liberties"),"X29":(10,"Revolutions and Coups"),
 "X59":(11,"Fraction of GDP in Mining"),"X7":(12,"S.D. Black Market Premium"),"X38":(13,"Primary Exports in 1970"),
 "X60":(14,"Degree of Capitalism"),"X31":(15,"War Dummy"),"X43":(16,"Non-Equipment Investment"),
 "X34":(17,"Absolute Latitude"),"X41":(18,"Exch. Rate Distortions"),"X57":(19,"Fraction of Protestant"),
 "X51":(20,"Fraction of Buddhist"),"X52":(21,"Fraction of Catholic"),"X50":(22,"Spanish Colony"),
 "X24":(23,"Public Investment Share"),"X62":(24,"Frac. Pop. Spk. English"),"X27":(25,"Defense Spending Share"),
 "X25":(27,"Public Consumption Share"),"X10":(28,"Average Inflation Rate 60-90"),
 "X58":(29,"Size Labor Force (Scale Effect)"),"X61":(30,"Frac. Pop. Spk. Foreign Language"),
 "X6":(31,"Black Market Premium"),"X11":(32,"S.D. Inflation 60-90"),"X16":(33,"Growth Rate of Population"),
 "X46":(34,"Ratio Workers to Population"),"X55":(35,"Fraction of Jewish"),"X47":(36,"Liquid Liabilities to GDP"),
 "X17":(37,"Avg. Years of Primary School"),"X49":(38,"French Colony"),"X28":(39,"Political Assassinations"),
 "X9":(40,"S.D. Domestic Credit"),"X44":(41,"H*log(GDP60)"),"X54":(42,"Fraction of Hindu"),
 "X20":(43,"Avg. Years of Schooling = H"),"X21":(44,"Secondary School Enrollment"),
 "X36":(45,"Ethnolinguistic Fractionalization"),"X12":(46,"Outward Orientation"),"X37":(47,"Index of Democracy 1965"),
 "X15":(48,"Tariff Restrictions"),"X14":(49,"Free Trade Openness"),"X19":(50,"Avg. Years of Higher School"),
 "X18":(51,"Avg. Years of Sec. School"),"X30":(52,"Political Instability"),"X26":(53,"Gov. Education Spending Share"),
 "X22":(54,"Higher Educ. Enrollment"),"X48":(55,"British Colony"),"X40":(56,"Urbanization Rate"),
 "X8":(57,"Growth of Domestic Credit 60-90"),"X13":(58,"Area (Scale Effect)"),"X45":(59,"Terms of Trade Growth"),
}
FIXED = ["X1", "X2", "X3"]
FIXED_NAMES = {"X1": "log(GDP per capita 1960)", "X2": "Life Expectancy, 1960", "X3": "Primary School Enrollment, 1960"}
POOL = list(PAPER)
vname = lambda c: PAPER[c][1] if c in PAPER else FIXED_NAMES.get(c, c)
assert len(POOL) == 58 and all(c in m.columns for c in POOL + FIXED)

# %%
# descriptive statistics

desc = [("Growth rate of GDP per capita 1960-92", "gamma"), ("log GDP per capita 1960", "X1"), ("Life expectancy 1960", "X2"),
        ("Primary school enrolment 1960", "X3"), ("Investment rate 1960-90", "INV"), ("Years open economy", "X23"),
        ("Equipment investment", "X42"), ("Rule of law", "X39"), ("Degree of capitalism", "X60"),
        ("Latin American dummy", "X5"), ("Sub-Saharan African dummy", "X4")]
DESC = pd.DataFrame([[lab, m[c].count(), m[c].mean(), m[c].std(), m[c].min(), m[c].max()] for lab, c in desc],
                    columns=["Variable", "N", "Mean", "Std. dev.", "Min", "Max"])
display(DESC.round(4))
print("missing share of all cells:", round(m[["gamma"] + FIXED + POOL].isna().values.mean(), 3),
      "| countries with all variables:", len(m[["gamma"] + FIXED + POOL].dropna()))

# %%
#OLS for one model, summary columns, loops over all models

ALL = FIXED + POOL
Z = m[["gamma"] + ALL + ["INV"]].copy()
sd_all = Z.std(skipna=True)
Zs = (Z / sd_all)                    # columns scaled to unit sd, undone below
ok = Zs.notna().values
arr = Zs.fillna(0.0).values
colix = {c: i for i, c in enumerate(Zs.columns)}
sy = sd_all["gamma"]
sx = {c: sd_all[c] for c in ALL + ["INV"]}
N_TOTAL = len(Zs)

def fit(regs, targets, base_mask):
    idx = [colix[c] for c in regs]
    mask = base_mask.copy()
    for j in idx:
        mask &= ok[:, j]             # casewise deletion
    n = int(mask.sum()); k = len(idx) + 1
    if n < k + 2:
        return None
    A = np.empty((n, k)); A[:, 0] = 1.0; A[:, 1:] = arr[mask][:, idx]
    y = arr[mask, colix["gamma"]]
    beta, _, rank, _ = np.linalg.lstsq(A, y, rcond=None)
    if rank < k:
        return None
    e = y - A @ beta
    sse_s = float(e @ e)
    cov = sse_s / (n - k) * np.linalg.inv(A.T @ A)
    sse = sse_s * sy ** 2
    ll = -n / 2.0 * (np.log(2 * np.pi) + 1.0 + np.log(sse / n))      # log-likelihood
    out = {}
    for t in targets:
        p = regs.index(t) + 1
        out[t] = (beta[p] * sy / sx[t], np.sqrt(cov[p, p]) * sy / sx[t])
    return n, ll, out

def summarise(beta, se, ll):
    beta, se, ll = map(np.asarray, (beta, se, ll))
    w = np.exp(ll - logsumexp(ll))                       # weights, eq. 5
    bw_ = float((w * beta).sum())                        # eq. 4
    sw = float(np.sqrt((w * se ** 2).sum()))             # eq. 6
    side = lambda p: max(p, 1 - p)
    return dict(M=len(beta), lower=float((beta - 2 * se).min()), upper=float((beta + 2 * se).max()),
                frac_sig=float((np.abs(beta / se) > 2).mean()), beta=bw_, sd=sw,
                cdf_normal=side(norm.cdf(0, bw_, sw)),
                cdf_w=side(float((w * norm.cdf(0, beta, se)).sum())),       # eq. 7
                cdf_nw=side(float(norm.cdf(0, beta, se).mean())))           # eq. 8

def run_tested(fixed, pool, label, keep=False):
    # every 4 variables of the pool are estimated once, each regression gives 4 tested variables
    base = ok[:, colix["gamma"]].copy()
    for f_ in fixed:
        base &= ok[:, colix[f_]]
    store = {c: [[], [], []] for c in pool}
    t0 = time.time()
    for combo in itertools.combinations(pool, 4):
        r = fit(list(fixed) + list(combo), list(combo), base)
        if r is None:
            continue
        n, ll, out = r
        for c in combo:
            store[c][0].append(out[c][0]); store[c][1].append(out[c][1]); store[c][2].append(ll)
    print(label, "done in", round(time.time() - t0), "s")
    return {c: summarise(*store[c]) for c in pool}, (store if keep else None)

def run_fixed_rows(tested, extra_fixed, pool, label):
    # the tested variable is one of the fixed ones, trios are drawn from the whole pool
    base = ok[:, colix["gamma"]].copy()
    regs_fixed = list(tested) + list(extra_fixed)
    store = {c: [[], [], []] for c in tested}
    t0 = time.time()
    for tri in itertools.combinations(pool, 3):
        r = fit(regs_fixed + list(tri), list(tested), base)
        if r is None:
            continue
        n, ll, out = r
        for c in tested:
            store[c][0].append(out[c][0]); store[c][1].append(out[c][1]); store[c][2].append(ll)
    print(label, "done in", round(time.time() - t0), "s")
    return {c: summarise(*store[c]) for c in tested}

# %%
# table 1

t1_rows, t1_store = run_tested(FIXED, POOL, "table 1", keep=True)
t1_fixed = run_fixed_rows(FIXED, [], POOL, "table 1 fixed variables")

# %%
# table 2 

t2_rows, _ = run_tested(FIXED + ["INV"], POOL, "table 2")
t2_inv = run_fixed_rows(["INV"], FIXED, POOL, "table 2 investment rate")

# %%
# results as provided in the format of the paper (columns 1 to 8)

COLS = ["(1) Lower Extreme", "(2) Upper Extreme", "(3) Fraction Significant", "(4) Beta", "(5) Standard Deviation",
        "(6) CDF Normal", "(7) CDF Non-Normal (Weighted)", "(8) CDF Non-Normal (Not Weighted)"]

def to_frame(rows):
    recs = [[PAPER[c][0] if c in PAPER else None, vname(c), c, s["M"], s["lower"], s["upper"], s["frac_sig"], s["beta"],
             s["sd"], s["cdf_normal"], s["cdf_w"], s["cdf_nw"]] for c, s in rows.items()]
    df = pd.DataFrame(recs, columns=["Paper no.", "Name of tested variable", "Code", "M"] + COLS)
    return df.sort_values(COLS[6], ascending=False, kind="mergesort").reset_index(drop=True)

T1, T1F, T2, T2F = to_frame(t1_rows), to_frame(t1_fixed), to_frame(t2_rows), to_frame(t2_inv)
show = ["Paper no.", "Name of tested variable", "M"] + COLS
print("TABLE 1"); display(T1[show].round(5)); display(T1F[show].round(5))
print("TABLE 2"); display(T2[show].round(5)); display(T2F[show].round(5))

# %%
# numbers quoted in the text of the paper

def headline(T, tag):
    passes = (T[COLS[0]] > 0) | (T[COLS[1]] < 0)
    print(f"[{tag}] passing the extreme bounds test: {int(passes.sum())} of {len(T)}", list(T.loc[passes, "Name of tested variable"]))
    print(f"[{tag}] column 7 above 0.95: {int((T[COLS[6]] > 0.95).sum())} of {len(T)}")
    print(f"[{tag}] correlation of columns 6 and 7: {T[COLS[5]].corr(T[COLS[6]]):.3f}")
    print(f"[{tag}] above 0.95 in col 7 but not in col 8:", list(T[(T[COLS[6]] > 0.95) & (T[COLS[7]] <= 0.95)]["Name of tested variable"]))
    print(f"[{tag}] above 0.95 in col 8 but not in col 7:", list(T[(T[COLS[6]] <= 0.95) & (T[COLS[7]] > 0.95)]["Name of tested variable"]))

headline(T1, "table 1"); headline(T2, "table 2")
g = T1F.set_index("Code").loc["X1"]
print("\nlog GDP 1960: beta %.5f, significant in %.2f%% of models, convergence speed %.2f%% per year"
      % (g[COLS[3]], 100 * g[COLS[2]], 100 * -np.log(1 + g[COLS[3]] * 32) / 32))
print("investment rate: beta %.5f, sd %.5f, significant in %.2f%%" % (T2F[COLS[3]].iloc[0], T2F[COLS[4]].iloc[0], 100 * T2F[COLS[2]].iloc[0]))

# %%
# paper values and comparison with our results

P7_T1 = {1: 1.000, 2: 1.000, 3: 1.000, 4: 1.000, 5: 1.000, 6: 0.998, 7: 0.998, 8: 0.997, 9: 0.997, 10: 0.995, 11: 0.994, 12: 0.993, 13: 0.990, 14: 0.987, 15: 0.984, 16: 0.982, 17: 0.980, 18: 0.968, 19: 0.966, 20: 0.964, 21: 0.963, 22: 0.938, 23: 0.915, 24: 0.910, 25: 0.909, 27: 0.868, 28: 0.856, 29: 0.835, 30: 0.831, 31: 0.825, 32: 0.811, 33: 0.807, 34: 0.766, 35: 0.747, 36: 0.735, 37: 0.704, 38: 0.702, 39: 0.697, 40: 0.696, 41: 0.689, 42: 0.654, 43: 0.653, 44: 0.649, 45: 0.643, 46: 0.634, 47: 0.633, 48: 0.624, 49: 0.617, 50: 0.597, 51: 0.592, 52: 0.581, 53: 0.580, 54: 0.579, 55: 0.579, 56: 0.577, 57: 0.565, 58: 0.532, 59: 0.511}
P7_T2 = {1: 0.992, 2: 1.000, 3: 1.000, 4: 0.999, 5: 0.999, 6: 0.999, 7: 0.994, 8: 0.996, 9: 0.997, 10: 0.820, 11: 0.811, 12: 0.908, 13: 0.979, 14: 0.991, 15: 0.666, 16: 0.801, 17: 0.996, 18: 0.998, 19: 0.983, 20: 0.874, 21: 0.871, 22: 0.875, 23: 0.946, 24: 0.902, 25: 0.921, 27: 0.877, 28: 0.723, 29: 0.915, 30: 0.689, 31: 0.732, 32: 0.747, 33: 0.831, 34: 0.528, 35: 0.745, 36: 0.654, 37: 0.537, 38: 0.539, 39: 0.771, 40: 0.959, 41: 0.662, 42: 0.523, 43: 0.643, 44: 0.514, 45: 0.722, 46: 0.687, 47: 0.609, 48: 0.737, 49: 0.746, 50: 0.750, 51: 0.833, 52: 0.667, 53: 0.514, 54: 0.820, 55: 0.504, 56: 0.821, 57: 0.661, 58: 0.775, 59: 0.661}
P_BETA_T1 = {1: .21748, 2: .01948, 3: .06757, 4: .01895, 5: .01421, 6: -.00265, 7: -.01154, 8: -.01212, 9: -.00290, 10: -.01179,
 11: .03533, 12: -.00003, 13: -.01399, 14: .00184, 15: -.00562, 16: .05622, 17: .00023, 18: -.00006, 19: -.01286, 20: .01485,
 21: -.00891, 22: -.00647, 23: .04070, 24: -.00682, 25: -.06417, 27: -.02205, 28: -.00002, 29: .00005, 30: .00486, 31: -.00391,
 32: -.00415, 33: .20409, 34: .00482, 35: .00923, 36: .00819, 37: -.00068, 38: .00177, 39: .01338, 40: -.00001, 41: -.00006,
 42: .00306, 43: -.00038, 44: -.00438, 45: -.00183, 46: -.00081, 47: -.00176, 48: .01793, 49: -.00568, 50: -.00357, 51: .00061,
 52: -.00193, 53: .02822, 54: -.00692, 55: -.00047, 56: -.00156, 57: -.00001, 58: .00005, 59: .00129}
P8 = {"Number of Years Open Economy": 1.000, "Fraction of Confucius": 1.000, "Political Rights": 0.926, "Civil Liberties": 0.848,
      "Revolutions and Coups": 0.696, "Fraction of GDP in Mining": 0.729, "War Dummy": 0.870, "Degree of Capitalism": 0.944,
      "S.D. Black Market Premium": 0.993}

T1["paper7"] = T1["Paper no."].map(P7_T1); T2["paper7"] = T2["Paper no."].map(P7_T2)
T1["paper_beta"] = T1["Paper no."].map(P_BETA_T1)
for tag, T in (("table 1", T1), ("table 2", T2)):
    diff = (T[COLS[6]] - T["paper7"]).abs()
    same = (T[COLS[6]] > 0.95) == (T["paper7"] > 0.95)
    print(f"{tag}: correlation of column 7 with the paper {T[COLS[6]].corr(T['paper7']):.3f}, mean abs difference {diff.mean():.3f}, "
          f"same side of 0.95 for {int(same.sum())} of {len(T)}")
    print("   different side:", list(T.loc[~same, "Name of tested variable"]))
sg = np.sign(T1[COLS[3]]) == np.sign(T1["paper_beta"])
rel = (T1[COLS[3]] - T1["paper_beta"]).abs() / T1["paper_beta"].abs()
print(f"table 1 coefficient signs equal to the paper: {int(sg.sum())} of {len(T1)}; within 10%: {int((rel < .10).sum())}, within 25%: {int((rel < .25).sum())}")

BENCH = [("X23", T1, 0.01948, 0.00424, 0.9997), ("X53", T1, 0.06757, 0.01492, 1.0000), ("X42", T1, 0.21748, 0.04081, 0.9997),
         ("X1", T1F, -0.01325, 0.00230, 0.9998), ("X2", T1F, 0.00083, 0.00023, 0.9630), ("X3", T1F, 0.01793, 0.00683, 0.4758),
         ("INV", T2F, 0.10930, 0.01855, 0.9723)]
BM = pd.DataFrame([[vname(c) if c != "INV" else "Investment Rate (1960-1990)", t[t["Code"] == c].iloc[0][COLS[3]], pb,
                    t[t["Code"] == c].iloc[0][COLS[4]], ps, t[t["Code"] == c].iloc[0][COLS[2]], pf]
                   for c, t, pb, ps, pf in BENCH],
                  columns=["Variable", "Beta replication", "Beta paper", "S.D. replication", "S.D. paper", "Share significant replication", "Share significant paper"])
display(BM.round(5))

fig, ax = plt.subplots(1, 2, figsize=(9, 4.4), sharex=True, sharey=True)
for a, T, ttl in zip(ax, (T1, T2), ("Table 1", "Table 2")):
    a.plot([0.45, 1.02], [0.45, 1.02], color="black", lw=1)
    a.axhline(0.95, color="black", lw=0.8, ls=":"); a.axvline(0.95, color="black", lw=0.8, ls=":")
    a.scatter(T["paper7"], T[COLS[6]], s=22, facecolor="0.6", edgecolor="black", linewidth=0.7)
    a.set_title(ttl); a.set_xlabel("paper, column (7)"); a.set_xlim(0.45, 1.02); a.set_ylim(0.45, 1.02)
ax[0].set_ylabel("replication, column (7)")
plt.tight_layout(); plt.savefig(os.path.join(FOLDER, "fig_paper_vs_replication.png"), dpi=200); plt.show()

# %%
# changes when the investment rate is held fixed

names = ["Revolutions and Coups", "War Dummy", "Non-Equipment Investment", "Fraction of Buddhist", "Fraction of Catholic",
         "Public Investment Share", "S.D. Domestic Credit", "Equipment Investment", "Number of Years Open Economy"]
a1, a2 = T1.set_index("Name of tested variable"), T2.set_index("Name of tested variable")
CHG = pd.DataFrame({"Beta table 1": a1.loc[names, COLS[3]], "Beta table 2": a2.loc[names, COLS[3]],
                    "Col 7 table 1": a1.loc[names, COLS[6]], "Col 7 table 2": a2.loc[names, COLS[6]],
                    "Paper col 7 table 1": a1.loc[names, "paper7"], "Paper col 7 table 2": a2.loc[names, "paper7"]})
display(CHG.round(5))
smaller = (a2[COLS[3]].abs() < a1.loc[a2.index, COLS[3]].abs()).sum()
print("coefficient smaller in absolute value in table 2 for", int(smaller), "of", len(a2), "variables")

# %%
# concentration of the likelihood weights are (table 1)

rows = []
for c, (bet, se_, ll) in t1_store.items():
    ll = np.array(ll); w = np.exp(ll - logsumexp(ll))
    rows.append([vname(c), a1.loc[vname(c), COLS[6]], a1.loc[vname(c), COLS[7]], P8.get(vname(c)), w.max(), 1 / (w ** 2).sum()])
WT = pd.DataFrame(rows, columns=["Variable", "Col 7", "Col 8", "Paper col 8", "Largest weight", "Effective number of models"])
display(WT[WT["Variable"].isin(P8)].round(3))
print("median largest weight %.2f, median effective number of models %.1f" % (WT["Largest weight"].median(), WT["Effective number of models"].median()))

# %%
# distribution of the coefficients across models (figure 1) and skewness / kurtosis

fig, axes = plt.subplots(2, 2, figsize=(10, 7))
for ax_, code in zip(axes.ravel(), ["X23", "X53", "X42", "X39"]):
    x_ = np.array(t1_store[code][0])
    ax_.hist(x_, bins=60, color="0.55", edgecolor="black")
    ax_.axvline(0, color="black", lw=1.2, ls="--")
    ax_.set_title(vname(code)); ax_.set_xlabel("estimated coefficient across models"); ax_.set_ylabel("count")
    print(vname(code), "skewness %.2f, excess kurtosis %.2f" % (skew(x_), kurtosis(x_)))
plt.tight_layout(); plt.savefig(os.path.join(FOLDER, "fig_beta_distributions.png"), dpi=200); plt.show()

# %%
# alternative investment series
# same regressions as table 2, with the different series

def test_series(values):
    col = colix["INV"]; values = np.asarray(values, float)
    old = (arr[:, col].copy(), ok[:, col].copy(), sx["INV"])
    sx["INV"] = np.nanstd(values, ddof=1)
    arr[:, col] = np.nan_to_num(values / sx["INV"]); ok[:, col] = ~np.isnan(values)
    res = run_fixed_rows(["INV"], FIXED, POOL, "series")["INV"]
    arr[:, col], ok[:, col], sx["INV"] = old
    return res

cands = {"Summers-Heston 5.5, 1960-90 (used)": m["INV"], "World Bank series": m["INV_WB"],
         "Summers-Heston 5.5, 1960-84": m["INV_SH55_6084"], "DeLong-Summers equipment + non-equipment": m["INV_DS"],
         "Summers-Heston 4.0": m["INV_SH4"]}
rows = [["Paper", -0.1109, 0.2699, 0.9723, 0.1093, 0.01855]]
for name, s in cands.items():
    r = test_series(s)
    rows.append([name, r["lower"], r["upper"], r["frac_sig"], r["beta"], r["sd"]])
CAND = pd.DataFrame(rows, columns=["Series", "Lower", "Upper", "Share significant", "Beta", "S.D."])
display(CAND.round(4))

# %%
# command to save everything to Excel

with pd.ExcelWriter(OUT_XLSX) as w:
    T1[show].to_excel(w, sheet_name="Table1", index=False)
    T1F[show].to_excel(w, sheet_name="Table1_fixed_vars", index=False)
    T2[show].to_excel(w, sheet_name="Table2", index=False)
    T2F[show].to_excel(w, sheet_name="Table2_investment", index=False)
    BM.to_excel(w, sheet_name="Benchmarks", index=False)
    DESC.to_excel(w, sheet_name="Descriptives", index=False)
    CAND.to_excel(w, sheet_name="Investment_series", index=False)
    CHG.to_excel(w, sheet_name="Effect_of_investment")
    WT.to_excel(w, sheet_name="Weight_concentration", index=False)
    m.to_excel(w, sheet_name="Compiled_dataset", index=False)
print("saved", OUT_XLSX)
