"""Draw document charts from figures.json (which comes from the recalculated model.xlsx)."""
import json, os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
F = json.load(open(os.path.join(ROOT, "scripts", "figures.json")))
IMG = os.path.join(ROOT, "docs", "img")
os.makedirs(IMG, exist_ok=True)
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 9, "axes.spines.top": False, "axes.spines.right": False,
                     "axes.titleweight": "bold", "axes.titlesize": 10})
C1, C2, C3, GREY, RED, AMB, GRN = "#1F3864", "#2E75B6", "#9DC3E6", "#7F7F7F", "#C00000", "#ED7D31", "#548235"
COMPN = ["Crop", "Irrigation", "Livestock", "Capacity", "Management\n& M&E", "Contin-\ngencies"]
COMPK = ["b_crop", "b_irr", "b_liv", "b_cap", "b_pm", "b_cont"]
SIM = "SIMULATED DATA - not real observations"


def save(fig, name):
    fig.tight_layout()
    fig.savefig(os.path.join(IMG, name), dpi=200)
    plt.close(fig)


# 1 budget A vs B
fig, ax = plt.subplots(figsize=(6.5, 3))
x = np.arange(len(COMPK))
a = [F["budget"]["A"][k][0] for k in COMPK]
b = [F["budget"]["B"][k][0] for k in COMPK]
ax.bar(x - 0.2, a, 0.4, label="A: concept note", color=GREY)
ax.bar(x + 0.2, b, 0.4, label="B: redesign", color=C1)
for i in range(len(x)):
    ax.text(x[i] - 0.2, a[i] + 0.3, f"{a[i]:.1f}", ha="center", fontsize=7)
    ax.text(x[i] + 0.2, b[i] + 0.3, f"{b[i]:.1f}", ha="center", fontsize=7)
ax.set_xticks(x, COMPN)
ax.set_ylabel("USD m")
ax.set_title("Budget by component: concept note vs redesign (both total USD 50.0m)")
ax.legend(frameon=False)
save(fig, "budget_ab.png")

# 2 net benefit streams
fig, ax = plt.subplots(figsize=(6.5, 3))
yrs = F["years"]
for o, col, lab in (("A", GREY, "A: concept note"), ("B", C1, "B: redesign"), ("C", C2, "C: phased P1")):
    ax.plot(yrs, F["cb"][o]["net"], marker="o", ms=3, color=col, label=lab)
ax.axhline(0, color="black", lw=0.6)
ax.set_ylabel("USD m (constant 2026)")
ax.set_xticks([int(y) for y in yrs[::2]], [str(int(y)) for y in yrs[::2]])
ax.set_title("Annual net economic benefits vs no-project case")
ax.legend(frameon=False)
save(fig, "net_benefits.png")

# 3 sensitivity ENPV B
fig, ax = plt.subplots(figsize=(6.5, 3.2))
names = [s["name"].replace(" (costs +20%, benefits -20%, 1-yr delay, drought)", "") for s in F["sens"]]
vals = [s["npvB"] for s in F["sens"]]
cols = [C1 if v >= 0 else RED for v in vals]
y = np.arange(len(vals))[::-1]
ax.barh(y, vals, color=cols)
for yi, v in zip(y, vals):
    ax.text(v + (0.3 if v >= 0 else -0.3), yi, f"{v:.1f}", va="center", ha="left" if v >= 0 else "right", fontsize=7)
ax.set_yticks(y, names)
ax.axvline(0, color="black", lw=0.6)
ax.set_xlabel("ENPV, USD m")
ax.set_title("Option B: ENPV under sensitivity scenarios")
xmin = min(vals) * 1.25
ax.set_xlim(xmin, max(max(vals), 0) + 4)
save(fig, "sens_b.png")

# 4 disbursement S-curve
fig, ax = plt.subplots(figsize=(6.5, 2.8))
cal = [str(int(c)) for c in F["disb"]["cal"]]
for o, col in (("A", GREY), ("B", C1), ("C", C2)):
    ax.plot(cal, [p * 100 for p in F["disb"][o]["cumpct"]], marker="o", color=col, label=f"Option {o}")
ax.set_ylabel("% of total")
ax.set_title("Planned cumulative disbursement")
ax.legend(frameon=False)
save(fig, "disb_scurve.png")

# 5 Gantt
fig, ax = plt.subplots(figsize=(9, 6))
G = F["gantt"]
for i, (comp, act, st, du, en, who) in enumerate(G):
    yy = len(G) - i
    gate = str(act).startswith("Stage gate")
    ax.barh(yy, du, left=st - 0.5, color=RED if gate else C2, height=0.6)
labels = [str(g[1]) if len(str(g[1])) <= 62 else str(g[1])[:60] + "..." for g in G]
ax.set_yticks([len(G) - i for i in range(len(G))], labels, fontsize=7)
ax.set_xticks(range(1, 21), [f"Q{q}" for q in range(1, 21)], fontsize=6.5)
ax2 = ax.secondary_xaxis("top")
ax2.set_xticks([2.5, 6.5, 10.5, 14.5, 18.5], [str(int(P0) + k) for k, P0 in enumerate([F["P"]["start_year"]] * 5)], fontsize=8)
for yb in (4.5, 8.5, 12.5, 16.5):
    ax.axvline(yb, color=GREY, lw=0.5, ls=":")
ax.set_xlim(0.5, 20.5)
ax.set_title("Implementation schedule by project quarter (red = stage gates)", pad=18)
save(fig, "gantt.png")

# 6 risk heat map
fig, ax = plt.subplots(figsize=(5.2, 4.2))
grid = np.array([[(i + 1) * (j + 1) for j in range(5)] for i in range(5)])
ax.imshow(grid, origin="lower", cmap="RdYlGn_r", alpha=0.55, extent=(0.5, 5.5, 0.5, 5.5))
cells = {}
for rk in F["risks"]:
    cells.setdefault((rk["I"], rk["L"]), []).append(rk["id"])
for (im, li), ids in cells.items():
    lines = [" ".join(ids[k:k + 3]) for k in range(0, len(ids), 3)]
    ax.text(im, li, "\n".join(lines), ha="center", va="center", fontsize=6.5)
ax.set_xlabel("Impact")
ax.set_ylabel("Likelihood")
ax.set_xticks(range(1, 6))
ax.set_yticks(range(1, 6))
ax.set_title("Inherent risk map (risk IDs)")
save(fig, "risk_map.png")

# 7 monitoring planned vs actual (SIMULATED)
fig, ax = plt.subplots(figsize=(6.5, 3))
q = [f"Q{i}" for i in range(1, 7)]
pl = F["mon"]["p_tot"][:6]
ac = F["mon"]["a_tot"][:6]
x = np.arange(6)
ax.bar(x - 0.2, pl, 0.4, color=C3, label="Planned")
ax.bar(x + 0.2, ac, 0.4, color=AMB, label="Actual (SIMULATED)")
ax.set_xticks(x, q)
ax.set_ylabel("USD m")
ax.set_title("Planned vs actual disbursement by quarter\n" + SIM, fontsize=9)
ax.legend(frameon=False)
save(fig, "mon_quarterly.png")

# 8 absorption by component (SIMULATED)
fig, ax = plt.subplots(figsize=(6.5, 2.8))
absr = [F["mon"]["var"][k][3] * 100 for k in COMPK[:-1]]
cols = [GRN if v >= 90 else (AMB if v >= 70 else RED) for v in absr]
yy = np.arange(len(absr))[::-1]
ax.barh(yy, absr, color=cols)
for yi, v in zip(yy, absr):
    ax.text(v + 1, yi, f"{v:.0f}%", va="center", fontsize=7)
ax.axvline(90, color=GREY, ls="--", lw=0.7)
ax.axvline(70, color=GREY, ls=":", lw=0.7)
ax.set_yticks(yy, COMPN[:-1])
ax.set_xlabel("Absorption: cumulative actual / planned to date (%)")
ax.set_title("Absorption by component to Q6\n" + SIM, fontsize=9)
ax.set_xlim(0, 130)
save(fig, "mon_absorption.png")

# 9 physical vs financial (SIMULATED)
fig, ax = plt.subplots(figsize=(5.0, 2.6))
lbl = ["Time elapsed", "Physical (plan)", "Physical (actual)", "Financial (actual)"]
vals = [F["dash"]["time"] * 100, F["mon"]["phys_plan"] * 100, F["mon"]["phys"] * 100, F["mon"]["fin_inv"] * 100]
ax.bar(lbl, vals, color=[GREY, C3, C1, AMB])
for i, v in enumerate(vals):
    ax.text(i, v + 0.6, f"{v:.1f}%", ha="center", fontsize=7)
ax.set_ylabel("% of end-of-project")
ax.set_title("Physical vs financial progress, investment components\n" + SIM, fontsize=9)
ax.tick_params(axis="x", labelsize=7)
save(fig, "mon_physfin.png")
print("charts written to", IMG)
