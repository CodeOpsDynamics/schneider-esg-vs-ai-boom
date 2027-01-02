"""
WAI project - Schneider Electric FY2015-2025: does growth follow ESG?
Reads the source-linked workbook, runs every test quoted in the report, and draws the figures.
Run:  python analysis.py   (needs openpyxl and matplotlib)
"""
import itertools, math, json, random
import openpyxl
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt

BOOK = "../data/Himanshu_Rai_XW013-25_Schneider_ESG_Revenue_Dataset.xlsx"
wb = openpyxl.load_workbook(BOOK, data_only=True)
R, E, D = wb["Revenue"], wb["ESG metrics"], wb["ESG vs data centres"]
Y = list(range(2015, 2026)); row = {y: 5 + i for i, y in enumerate(Y)}
col = lambda ws, c: {y: ws.cell(row[y], c).value for y in Y}
rev, rep, org, scope, fx = (col(R, c) for c in (2, 4, 5, 6, 7))
impact = {y: (None if v is None else v * 100) for y, v in col(E, 2).items()}
measures = {"Impact share": impact, "Take-back": col(E, 8), "Customer CO2": col(E, 9)}

# ---------- 1. Correlation helpers ----------
def pearson(x, y):
    mx, my = sum(x) / len(x), sum(y) / len(y)
    sxy = sum((a - mx) * (b - my) for a, b in zip(x, y))
    return sxy / math.sqrt(sum((a - mx) ** 2 for a in x) * sum((b - my) ** 2 for b in y))
# Two-sided 5% critical values of r for n points (standard table)
CRIT = {4: .950, 5: .878, 6: .811, 7: .754, 8: .707}

def points(series, growth, lag, skip=()):
    """(change in ESG in year t-lag, growth in year t) for every year where both exist."""
    out = []
    for y in Y:
        a, b = series.get(y - lag), series.get(y - lag - 1)
        if a is not None and b is not None and y not in skip: out.append((a - b, growth[y], y))
    return out

# ---------- 2. Headline tests ----------
ys = range(2020, 2026)
level = pearson([impact[y] for y in ys], [rev[y] for y in ys])
p = points(impact, org, 0); change = pearson([a for a, *_ in p], [b for _, b, _ in p])
loo = {y: round(pearson(*zip(*[(a, b) for a, b, yy in p if yy != y])), 2) for y in ys}   # leave one year out
# ---------- 3. Robustness: 3 measures x 3 delays x 2 growth bases = 18 ----------
grid = []
for (m, s), lag, (g, gs) in itertools.product(measures.items(), (0, 1, 2), (("organic", org), ("published", rep))):
    q = points(s, gs, lag); n = len(q)
    grid.append(dict(measure=m, lag=lag, growth=g, n=n, r=round(pearson(*zip(*[(a, b) for a, b, _ in q])), 2) if n >= 4 else None, crit=CRIT.get(n)))
tested = [t for t in grid if t["r"] is not None]
# ---------- 4. Bridge ----------
idx = 1.0
for y in Y[1:]: idx *= 1 + org[y]
gap = max(abs((1 + org[y]) * (1 + scope[y]) * (1 + fx[y]) - 1 - rep[y]) for y in Y)
# ---------- 5. 2030 scenarios (data-centre share of orders used as a proxy for revenue) ----------
dc = rev[2025] * .30; rest = rev[2025] - dc
scen = {n: [dc * (1 + g) ** k + rest * 1.048 ** k for k in range(6)] for n, g in (("Data centres stall (0%)", 0), ("Published market growth (10%)", .10), ("Boom continues (20%)", .20))}
# ---------- 5b. Rival test: how much of the speed-up after 2020 did rivals share? ----------
T_ = wb["Rival test"]; peer = {n: [T_.cell(row[y], c).value for y in Y] for n, c in (("Schneider", 2), ("Legrand", 3), ("Eaton", 4), ("Rivals", 5))}
mean = lambda v: sum(v) / len(v)
speed = {n: mean(v[6:]) - mean(v[1:6]) for n, v in peer.items()}          # 2021-25 less 2016-20
lead = {y: peer["Schneider"][k] - peer["Rivals"][k] for k, y in enumerate(Y)}
lp = [q[:2] for q in points(impact, lead, 0)]; r_lead = pearson(*zip(*lp))
rival = dict(speed={n: round(v * 100, 2) for n, v in speed.items()}, shared=round(speed["Rivals"] / speed["Schneider"], 3), before={n: round(mean(v[1:6]) * 100, 2) for n, v in peer.items()}, after={n: round(mean(v[6:]) * 100, 2) for n, v in peer.items()},
  r_rivals=round(pearson(peer["Schneider"], peer["Rivals"]), 2), r_lead=round(r_lead, 2), r_lead_leave_one_out=[round(pearson(*zip(*(lp[:k] + lp[k + 1:]))), 2) for k in range(len(lp))])
# Does the shared part depend on which years are compared? (first and last year of each period)
splits = [((2016, 2020), (2021, 2025)), ((2016, 2019), (2021, 2025)), ((2016, 2019), (2022, 2025)), ((2016, 2019), (2020, 2025)), ((2017, 2019), (2023, 2025))]
gain = lambda n, b, a: mean(peer[n][a[0] - 2015:a[1] - 2014]) - mean(peer[n][b[0] - 2015:b[1] - 2014])
rival["splits"] = [dict(before=b, after=a, shared=round(gain("Rivals", b, a) / gain("Schneider", b, a), 2), schneider_only=round(100 * (gain("Schneider", b, a) - gain("Rivals", b, a)), 1)) for b, a in splits]
# The Impact share is published in whole points: redraw it within +/-0.5 and repeat the headline test 5,000 times
rnd = random.Random(1); sims = []
for _ in range(5000):
    s = {y: impact[y] + rnd.uniform(-.5, .5) for y in range(2019, 2026)}; sims.append(pearson([s[y] - s[y - 1] for y in ys], [org[y] for y in ys]))
rival["rounding_test"] = dict(lowest_r=round(min(sims), 2), highest_r=round(max(sims), 2), significant=sum(abs(r) > CRIT[6] for r in sims))
json.dump(rival, open("rival.json", "w"), indent=1)
json.dump(grid, open("grid.json", "w"), indent=1)
print(json.dumps(dict(level=round(level, 2), change=round(change, 2), leave_one_out=loo, tested=len(tested), of=len(grid),
  significant=[t for t in tested if abs(t["r"]) > t["crit"]], max_abs=max(tested, key=lambda t: abs(t["r"])), signs=[sum(t["r"] < 0 for t in tested), sum(t["r"] > 0 for t in tested)],
  organic_total=round(idx - 1, 3), published_total=round(rev[2025] / rev[2015] - 1, 3), worst_bridge_gap=round(gap, 4),
  scen2030={k: round(v[-1]) for k, v in scen.items()}, avg_1620=round(sum(org[y] for y in range(2016,2021))/5,4), avg_2125=round(sum(org[y] for y in range(2021,2026))/5,4)), indent=1))

# ---------- 6. Figures ----------
plt.rcParams.update({"font.family": "Liberation Serif", "font.size": 9.5, "axes.spines.top": False, "axes.spines.right": False, "axes.edgecolor": "#888", "axes.linewidth": .7, "savefig.dpi": 300})
G, O, V, K, RD, GY = "#1F6B4A", "#D99A1C", "#7A68B8", "#222", "#C2452D", "#8A8880"
def save(f, n): f.savefig(f"fig/{n}.png", bbox_inches="tight", pad_inches=.03); plt.close(f)
def grid_y(a): a.grid(axis="y", color="#e6e4dc", lw=.6); a.set_axisbelow(True); a.tick_params(length=0)

f, a = plt.subplots(figsize=(6.5, 2.35)); grid_y(a)                         # revenue bridge
for y in Y:
    up = dn = 0
    for s, c in ((org, G), (scope, O), (fx, V)):
        v = s[y] * 100; b = up if v > 0 else dn; a.bar(y, v, .62, bottom=b, color=c, edgecolor="white", lw=.4)
        if v > 0: up += v
        else: dn += v
    a.plot(y, rep[y] * 100, "o", color=K, ms=4.5, mec="white", mew=.8)
a.axhline(0, color="#666", lw=.7); a.set_xticks(Y); a.set_ylabel("Growth, %")
h = [plt.Rectangle((0, 0), 1, 1, color=c) for c in (G, O, V)] + [plt.Line2D([], [], marker="o", ls="", color=K, ms=4.5)]
a.legend(h, ["Organic", "Acquisitions/disposals", "Currency", "Published growth"], ncol=4, frameon=False, loc="upper center", bbox_to_anchor=(.5, 1.17), columnspacing=1.2, handlelength=1); save(f, "bridge")

f, ax = plt.subplots(1, 2, figsize=(6.5, 2.35)); f.subplots_adjust(wspace=.28) # correlation trap
def scat(a, P, xl, yl, t):
    grid_y(a); x, y = [q[0] for q in P], [q[1] for q in P]; a.scatter(x, y, s=26, color=G, zorder=3)
    b = pearson(x, y) * math.sqrt(sum((v - sum(y) / len(y)) ** 2 for v in y) / sum((v - sum(x) / len(x)) ** 2 for v in x)); c = sum(y) / len(y) - b * sum(x) / len(x)
    a.plot([min(x), max(x)], [c + b * min(x), c + b * max(x)], "--", color=GY, lw=1)
    for q in P: a.annotate(q[2], q[:2], xytext=(5, 3), textcoords="offset points", fontsize=8.5)
    a.set_xlabel(xl); a.set_ylabel(yl); a.set_title(t, fontsize=10, loc="left"); a.margins(x=.14, y=.14)
scat(ax[0], [(impact[y], rev[y] / 1000, y) for y in ys], "Impact share of revenue, %", "Revenue, EUR bn", f"(a) Levels: r = +{level:.2f}")
scat(ax[1], [(a_, b_ * 100, y) for a_, b_, y in p], "Yearly change in Impact share, points", "Organic growth, %", f"(b) Changes: r = \u2212{abs(change):.2f}"); save(f, "scatter")

f, ax = plt.subplots(1, 2, figsize=(6.5, 2.75), gridspec_kw=dict(width_ratios=[1.25, 1])); f.subplots_adjust(wspace=.3)
a = ax[0]                                                                    # robustness plot
for i, t in enumerate(tested):
    yy = len(tested) - i; a.plot([-t["crit"], t["crit"]], [yy, yy], color="#DAD7CC", lw=5, solid_capstyle="butt"); a.plot(t["r"], yy, "o", color=G if t["growth"] == "organic" else O, ms=4.5)
a.set_yticks(range(1, len(tested) + 1)); a.set_yticklabels([f'{t["measure"]}, {t["lag"]} yr' for t in reversed(tested)], fontsize=7.8)
a.axvline(0, color="#666", lw=.7); a.set_xlim(-1.05, 1.05); a.tick_params(length=0); a.set_xlabel("Correlation (grey = not significant at 5%)"); a.set_title("(a) 14 testable specifications", fontsize=10, loc="left")
a.legend([plt.Line2D([], [], marker="o", ls="", color=c, ms=4.5) for c in (G, O)], ["Organic", "Published"], frameon=False, fontsize=8, loc="lower right", handletextpad=.1, borderpad=.1)
a = ax[1]; grid_y(a); lab = ["2022", "2023", "2024", "2025", "H1 26"]          # 2026 out-of-sample check
a.plot(lab, [72, 74, 74, 75, 75], "-o", color=G, ms=4); a.plot(lab[:4], [19, 21, 24, 30], "-o", color=RD, ms=4)
b = a.bar(lab, [12.2, 12.7, 8.4, 8.9, 14.0], .5, color="#C9C6BB"); a.bar_label(b, fmt="%.1f", fontsize=8, padding=1)
a.text(4, 78, "Impact share", ha="right", color=G, fontsize=8.5); a.text(2.95, 34, "Data centre share\nof orders", ha="right", color=RD, fontsize=8.5); a.set_ylim(0, 88); a.set_ylabel("%"); a.set_title("(b) Organic growth (bars) against shares", fontsize=10, loc="left"); save(f, "robust")

f, a = plt.subplots(figsize=(5.0, 1.95)); grid_y(a)                          # scenarios
a.plot([2022, 2023, 2024, 2025], [rev[y] / 1000 for y in (2022, 2023, 2024, 2025)], "-o", color=K, ms=3.5)
for (n, v), c in zip(scen.items(), (RD, G, O)): a.plot(range(2025, 2031), [q / 1000 for q in v], "--", color=c, lw=1.5); a.annotate(f"{n}: \u20ac{v[-1]/1000:.1f}bn", (2030, v[-1] / 1000), xytext=(6, -3), textcoords="offset points", color=c, fontsize=9)
a.set_xticks(range(2022, 2031)); a.set_xlim(2021.8, 2030.1); a.set_ylabel("Revenue, EUR bn"); save(f, "scenario")

def box(a, x, y, w, h, t, c="#F1F0EA", ec="#777", fs=8, fw="normal"):
    a.add_patch(matplotlib.patches.FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.004,rounding_size=0.015", fc=c, ec=ec, lw=.8, clip_on=False)); a.text(x + w / 2, y + h / 2, t, ha="center", va="center", fontsize=fs, fontweight=fw)
def arr(a, p1, p2, c="#555", ls="-"): a.annotate("", p2, p1, arrowprops=dict(arrowstyle="-|>", color=c, lw=1, ls=ls, shrinkA=1, shrinkB=1))
f, a = plt.subplots(figsize=(6.5, 1.0)); a.axis("off"); a.set_xlim(0, 1); a.set_ylim(0, 1)   # method flow
T = ["Collect\n62 sources\n(AI search)", "Reconcile\ngrowth parts\n(Excel)", "Test\n18 versions\n(Python)", "Challenge\nrivals, peers,\n2026 check", "Judge\nrate evidence\n0\u20133", "Show\ninteractive\ndashboard"]
for i, t in enumerate(T):
    x = i * .1705; box(a, x, .12, .142, .76, t, "#E3EEE8" if i in (1, 3, 4) else "#F1F0EA", fs=7.9)
    if i < 5: arr(a, (x + .145, .5), (x + .169, .5))
save(f, "method")
f, a = plt.subplots(figsize=(6.5, 1.75)); a.axis("off"); a.set_xlim(-.01, 1.01); a.set_ylim(0, 1)   # causal map
box(a, .0, .58, .19, .3, "ESG strategy\n(targets, pay link,\ncircular services)", "#E3EEE8"); box(a, .29, .58, .19, .3, "Impact offers\n(efficiency, grid,\nretrofit)", "#E3EEE8"); box(a, .58, .58, .17, .3, "Customer\ndemand", "#F1F0EA"); box(a, .85, .58, .15, .3, "Revenue", "#1F4E3D", fw="bold"); a.texts[-1].set_color("white")
box(a, .29, .04, .19, .3, "AI and data centre\nboom", "#F8E3DD", RD); box(a, .58, .04, .17, .3, "Prices, energy\ncrisis, rebound", "#F8E3DD", RD); box(a, .85, .04, .15, .3, "Currency,\nacquisitions", "#F8E3DD", RD)
arr(a, (.195, .73), (.285, .73)); arr(a, (.485, .73), (.575, .73)); arr(a, (.755, .73), (.845, .73))
arr(a, (.385, .345), (.385, .575), RD); arr(a, (.485, .25), (.6, .575), RD); arr(a, (.665, .345), (.665, .575), RD); arr(a, (.925, .345), (.925, .575), RD); save(f, "causal")

# peers: organic growth by year, and the before/after comparison
f, ax = plt.subplots(1, 2, figsize=(6.5, 2.15), gridspec_kw=dict(width_ratios=[1.45, 1])); f.subplots_adjust(wspace=.25); a = ax[0]; grid_y(a); a.axhline(0, color="#777", lw=.7)
for n, cl in (("Schneider", G), ("Legrand", O), ("Eaton", V)): a.plot(Y, [v * 100 for v in peer[n]], "-o", color=cl, lw=1.8, ms=3, label=n)
a.set_xticks(range(2015, 2026, 2)); a.set_ylim(-13, 21); a.legend(frameon=False, ncol=3, fontsize=8, loc="upper left", borderpad=0, handlelength=1.2, columnspacing=1); a.set_title("(a) Organic growth, %", fontsize=10, loc="left")
a = ax[1]; grid_y(a); a.axhline(0, color="#777", lw=.7); bb = [[rival[p][n] for n in ("Schneider", "Rivals")] for p in ("before", "after")]
b1 = a.bar([-.2, .8], bb[0], .38, color="#C9C6BB"); b2 = a.bar([.2, 1.2], bb[1], .38, color=G); a.bar_label(b1, fmt="%.1f", fontsize=8.5); a.bar_label(b2, fmt="%.1f", fontsize=8.5)
a.set_xticks([0, 1]); a.set_xticklabels(["Schneider", "Two rivals"]); a.set_ylim(-1.5, 15); a.set_title("(b) Average organic growth, %", fontsize=10, loc="left")
a.legend([b1, b2], ["2016–20", "2021–25"], frameon=False, ncol=2, fontsize=8, loc="upper left", borderpad=0, handlelength=1); save(f, "peers")
# roadmap
f, a = plt.subplots(figsize=(6.5, 1.75)); qs = [f"Q{q}\n{y}" for y in (2027, 2028) for q in (1, 2, 3, 4)]
G_ = [("1. Publish the overlap", 0, 2, G), ("2. Report circular revenue", 1, 2, G), ("3. Staggered EcoFit test", 2, 6, O), ("4. Concentration limit", 3, 5, RD), ("5. Verified pay measures", 4, 4, V)]
for i, (n, st, ln, c_) in enumerate(G_): a.barh(4 - i, ln, left=st, height=.55, color=c_)
a.set_yticks(range(4, -1, -1)); a.set_yticklabels([g[0] for g in G_], fontsize=9); a.set_xticks([i + .5 for i in range(8)]); a.set_xticklabels(qs, fontsize=8); a.set_xlim(0, 8); a.tick_params(length=0)
for i in range(1, 8): a.axvline(i, color="#e6e4dc", lw=.6, zorder=0)
save(f, "gantt")
