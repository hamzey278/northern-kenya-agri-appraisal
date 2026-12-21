"""Build the Power BI pack from figures.json (which comes from the recalculated model.xlsx).

Outputs (powerbi/):
  data/*.csv     star-schema tables to load into Power BI Desktop (Get data > Text/CSV)
  theme.json     report theme (View > Themes > Browse for themes)
  measures.dax   DAX measures to paste into a 'Measures' table
  preview/*.png  page mock-ups rendered in Python from the same data (NOT Power BI screenshots)

Every monitoring 'actual' is SIMULATED and carries DataStatus = SIMULATED in the data.
"""
import csv, json, os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
F = json.load(open(os.path.join(ROOT, "scripts", "figures.json")))
PB = os.path.join(ROOT, "powerbi")
DATA, PREV = os.path.join(PB, "data"), os.path.join(PB, "preview")
os.makedirs(DATA, exist_ok=True)
os.makedirs(PREV, exist_ok=True)

OPTS = ["A", "B", "C"]
OPT_NAME = {"A": "A: Concept note", "B": "B: Redesign", "C": "C: Phased Phase 1"}
COMPK = ["b_crop", "b_irr", "b_liv", "b_cap", "b_pm", "b_cont"]
COMPN = {"b_crop": "Crop matching grants", "b_irr": "Irrigation", "b_liv": "Livestock and pastoral",
         "b_cap": "Capacity building", "b_pm": "Project management and M&E", "b_cont": "Contingencies"}
SCF = F["P"]["scf"]
YEARS = F["years"]
SIM = "SIMULATED"
DISCLAIMER = "Independent portfolio case study - not an approved or funded World Bank project"


def write(name, header, rows):
    with open(os.path.join(DATA, name), "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(header)
        for r in rows:
            w.writerow([round(v, 6) if isinstance(v, float) else v for v in r])
    return rows


def eirr(v):
    return "" if isinstance(v, str) else v


# ------------------------------------------------------------------ dimensions
write("DimOption.csv", ["OptionKey", "Option", "BudgetUSDm", "Beneficiaries", "CostPerBeneficiaryUSD", "Recommended"],
      [[o, OPT_NAME[o], F["PO"][f"('total', '{o}')"], F["unit"]["benef"][i], F["unit"]["cost_per_benef"][i],
        "Re-appraise as phased Phase 1" if o == "B" else ("Not financed as proposed" if o == "A" else "Phase 1 candidate")]
       for i, o in enumerate(OPTS)])
write("DimComponent.csv", ["ComponentKey", "Component", "SortOrder"],
      [[k, COMPN[k], i + 1] for i, k in enumerate(COMPK)])
write("DimYear.csv", ["Year", "ProjectYear", "Phase"],
      [[y, i + 1, "Implementation" if i < 5 else "Operation"] for i, y in enumerate(YEARS)])
write("DimQuarter.csv", ["QuarterKey", "Quarter", "ProjectYear", "Status"],
      [[q, f"Q{q}", (q - 1) // 4 + 1, "Reported (SIMULATED)" if q <= 6 else "Outlook"] for q in range(1, 8)])

# ------------------------------------------------------------------ facts: appraisal
budget = []
for o in OPTS:
    for k in COMPK:
        for j, y in enumerate(YEARS[:5]):
            budget.append([o, k, y, F["budget"][o][k][2 + j], "MODEL"])
write("FactBudget.csv", ["OptionKey", "ComponentKey", "Year", "USDm", "DataStatus"], budget)

COST_LINES = [("inv", "Investment (excl. price contingency)"), ("cp", "Counterpart funding"), ("om_irr", "O&M irrigation"),
              ("om_liv", "O&M livestock services"), ("recur", "Post-project recurrent"), ("repl", "Equipment replacement")]
BEN_LINES = [("b_irr", "Irrigation benefits"), ("b_crop", "Crop benefits"), ("b_liv", "Livestock benefits"), ("b_res", "Residual value")]
cash = []
for o in OPTS:
    cb = F["cb"][o]
    for i, y in enumerate(YEARS):
        for key, lab in COST_LINES:
            v = cb[key][i]
            cash.append([o, y, lab, "Cost", v, -v * SCF])
        for key, lab in BEN_LINES:
            v = cb[key][i]
            cash.append([o, y, lab, "Benefit", v, v])
write("FactCashFlow.csv", ["OptionKey", "Year", "Line", "Type", "FinancialUSDm", "EconomicNetUSDm"], cash)

write("FactResults.csv", ["OptionKey", "PVBenefitsUSDm", "PVCostsUSDm", "ENPV10USDm", "EIRR", "BCR10", "ENPV6USDm", "BCR6",
                          "SwitchBenefitsPct", "SwitchCostsPct", "ExtraBenefitNeededUSDmPerYr", "Rank"],
      [[o, r["pvb"], r["pvc"], r["npv"], eirr(r["eirr"]), r["bcr"], r["npv_low"], r["bcr_low"], r["sv_ben"], r["sv_cost"],
        r["extra_ben"], r["rank"]] for o in OPTS for r in [F["results"][o]]]
      + [["DN", 0, 0, 0, "", "", 0, "", "", "", "", F["results"]["DN"]["rank"]]])

sens = []
for i, s in enumerate(F["sens"]):
    for o in OPTS:
        sens.append([i + 1, s["name"], o, s[f"npv{o}"], eirr(s[f"eirr{o}"])])
write("FactSensitivity.csv", ["SortOrder", "Scenario", "OptionKey", "ENPVUSDm", "EIRR"], sens)

cbcr = {"cb_irr": ("B", "Irrigation"), "cb_crop": ("B", "Crop matching grants"), "cb_liv": ("B", "Livestock and pastoral"),
        "cb_irrA": ("A", "Irrigation"), "cb_cropA": ("A", "Crop matching grants")}
write("FactComponentBCR.csv", ["OptionKey", "Component", "PVBenefitsUSDm", "PVDirectCostsUSDm", "BCR"],
      [[cbcr[k][0], cbcr[k][1], v["pvb"], v["pvc"], v["bcr"]] for k, v in F["comp_bcr"].items()])

aff = F["aff"]
write("FactAffordability.csv", ["Measure", "Value", "Unit", "Label"],
      [["Peak annual debt service", aff["peak_ds"], "USD m", "ASSUMPTION (2% rate)"],
       ["Peak debt service in KES", aff["peak_kes"], "KES bn", "SOURCED FX rate"],
       ["Peak debt service after 15% KES depreciation", aff["peak_kes_fx"], "KES bn", "Stress test"],
       ["Total interest", aff["tot_int"], "USD m", "ASSUMPTION"],
       ["Grant element", aff["grant_el"], "share", "ASSUMPTION"],
       ["Recurrent cost from year 6", aff["recur_y6"], "USD m per year", "ASSUMPTION"]])

# ------------------------------------------------------------------ facts: delivery and monitoring
mon = []
for k in COMPK:
    for q in range(1, 7):
        mon.append([q, k, F["mon"]["planned"][k][q - 1], F["mon"]["actual"][k][q - 1], SIM])
    mon.append([7, k, F["disb"]["q"][k][6], "", "PLAN (outlook)"])
write("FactMonitoring.csv", ["QuarterKey", "ComponentKey", "PlannedUSDm", "ActualUSDm", "DataStatus"], mon)

write("FactKPI.csv", ["KPI", "Unit", "EOPTarget", "TargetToDate", "ActualToDate", "Achievement", "RAG", "ProgressVsEOP", "DataStatus"],
      [k[:8] + [SIM] for k in F["mon"]["kpi"]])
write("FactProcurement.csv", ["Package", "Method", "EstCostUSDm", "PlannedAwardQ", "ActualOrForecastAwardQ", "DelayQuarters",
                              "Status", "DelayFlag", "DataStatus"], [p + [SIM] for p in F["mon"]["proc"]])
write("FactRisk.csv", ["RiskID", "Category", "Risk", "Likelihood", "Impact", "InherentScore", "InherentRating", "Mitigation",
                       "Owner", "ResidualLikelihood", "ResidualImpact", "ResidualScore", "ResidualRating"],
      [[r["id"], r["cat"], r["desc"], r["L"], r["I"], r["score"], r["rating"], r["mit"], r["owner"], r["rL"], r["rI"],
        r["rscore"], r["rrating"]] for r in F["risks"]])
write("FactGantt.csv", ["Component", "Task", "StartQuarter", "DurationQuarters", "EndQuarter", "Responsible", "IsStageGate"],
      [g + ["Yes" if "Stage gate" in g[1] else "No"] for g in F["gantt"]])
write("FactResultsFramework.csv", ["Level", "Indicator", "Unit", "Baseline", "BaselineSource", "Y1", "Y2", "Y3", "Y4", "Y5",
                                   "MeansOfVerification"], F["rf"])

# ------------------------------------------------------------------ self-checks against the model
def close(a, b, tol=1e-6):
    return abs(a - b) <= tol * max(1, abs(b))

for o in OPTS:
    tot = sum(r[3] for r in budget if r[0] == o)
    assert close(tot, F["PO"][f"('total', '{o}')"]), f"budget {o}"
    for i, y in enumerate(YEARS):
        cost = -sum(r[5] for r in cash if r[0] == o and r[1] == y and r[3] == "Cost")
        ben = sum(r[5] for r in cash if r[0] == o and r[1] == y and r[3] == "Benefit")
        assert close(cost, F["cb"][o]["cost"][i]), f"cost {o} {y}"
        assert close(ben, F["cb"][o]["ben"][i]), f"benefit {o} {y}"
        assert close(ben - cost, F["cb"][o]["net"][i]), f"net {o} {y}"
assert close(sum(r[2] for r in mon if r[0] <= 6), F["dash"]["plan"]), "monitoring plan"
assert close(sum(r[3] for r in mon if r[0] <= 6), F["dash"]["act"]), "monitoring actual"
print("Power BI data: all self-checks against figures.json passed")

# ------------------------------------------------------------------ theme
PAL = ["#257de0", "#f47230", "#00b894", "#f2a600", "#ee7fac", "#008a17", "#6a4ce2", "#ec4647"]
GOOD, WARN, CRIT = "#0aac23", "#fbb315", "#dc3c3d"
INK, INK2, GRID, AXIS, PAGE = "#191919", "#666666", "#e7e7e7", "#c2c2c2", "#f9f9f9"
theme = {
    "name": "Northern Kenya Appraisal",
    "dataColors": PAL,
    "background": "#ffffff", "foreground": INK, "tableAccent": PAL[0],
    "good": GOOD, "neutral": WARN, "bad": CRIT,
    "maximum": "#0e3d7e", "center": "#efefef", "minimum": "#cce3fd",
    "textClasses": {
        "callout": {"fontSize": 24, "fontFace": "Segoe UI", "color": INK},
        "title": {"fontSize": 12, "fontFace": "Segoe UI Semibold", "color": INK},
        "header": {"fontSize": 11, "fontFace": "Segoe UI Semibold", "color": INK},
        "label": {"fontSize": 9, "fontFace": "Segoe UI", "color": INK2},
    },
}
json.dump(theme, open(os.path.join(PB, "theme.json"), "w"), indent=2)

# ------------------------------------------------------------------ preview mock-ups
OPTC = {"A": PAL[0], "B": PAL[1], "C": PAL[2]}
COMPC = {k: PAL[i] for i, k in enumerate(COMPK)}
RAGC = {"Green": GOOD, "Amber": WARN, "Red": CRIT}
plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 8, "axes.edgecolor": AXIS, "axes.labelcolor": INK2,
                     "xtick.color": INK2, "ytick.color": INK2, "axes.spines.top": False, "axes.spines.right": False,
                     "axes.titlesize": 9, "axes.titleweight": "bold", "axes.titlecolor": INK, "axes.titlelocation": "left"})


def page(title, subtitle, simulated=False):
    fig = plt.figure(figsize=(13.33, 7.5), facecolor=PAGE)
    fig.text(0.015, 0.955, title, fontsize=15, weight="bold", color=INK)
    fig.text(0.015, 0.925, subtitle, fontsize=9, color=INK2)
    note = "Preview rendered in Python from powerbi/data - not a Power BI screenshot.  " + DISCLAIMER
    fig.text(0.015, 0.012, note, fontsize=7, color=INK2)
    if simulated:
        fig.text(0.985, 0.955, "SIMULATED MONITORING DATA - not real observations", fontsize=10, weight="bold",
                 color="#ffffff", ha="right", bbox=dict(boxstyle="round,pad=0.4", fc=CRIT, ec="none"))
    return fig


def panel(fig, rect, left=0.045):
    x, y, w, h = rect
    fig.patches.append(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.002,rounding_size=0.006",
                                      transform=fig.transFigure, fc="#ffffff", ec="#e3e3e3", lw=0.8, zorder=-1))
    ax = fig.add_axes([x + left, y + 0.06, w - left - 0.02, h - 0.115])
    ax.set_facecolor("#ffffff")
    ax.grid(axis="both", color=GRID, lw=0.6)
    ax.set_axisbelow(True)
    return ax


def card(fig, rect, label, value, sub="", status=None):
    x, y, w, h = rect
    fig.patches.append(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.002,rounding_size=0.006",
                                      transform=fig.transFigure, fc="#ffffff", ec="#e3e3e3", lw=0.8, zorder=-1))
    fig.text(x + 0.01, y + h - 0.03, label, fontsize=8, color=INK2)
    fig.text(x + 0.01, y + h * 0.36, value, fontsize=19, weight="bold", color=INK)
    if status:
        sym = {"Green": "\u25cf On track", "Amber": "\u25b2 Watch", "Red": "\u25a0 Off track"}[status]
        fig.text(x + w - 0.01, y + h * 0.40, sym, fontsize=9, weight="bold", color=RAGC[status], ha="right")
    if sub:
        fig.text(x + 0.01, y + 0.012, sub, fontsize=7, color=INK2)


def save(fig, name):
    fig.savefig(os.path.join(PREV, name), dpi=150, facecolor=fig.get_facecolor())
    plt.close(fig)


R = F["results"]
m = lambda v: f"USD {v:,.1f}m"
p = lambda v: f"{v * 100:.1f}%"

# Page 1: appraisal overview
fig = page("1. Appraisal overview", "Economic appraisal at 10% real, 20 years (2027-2046), constant 2026 USD. Source: model.xlsx")
cw, ch, cy = 0.235, 0.13, 0.76
card(fig, (0.015, cy, cw, ch), "Recommendation", "REDESIGN", "Option A not financed; B re-appraised as phased Phase 1")
card(fig, (0.26, cy, cw, ch), "ENPV @10%, Option B", m(R["B"]["npv"]), f"Option A {m(R['A']['npv'])}")
card(fig, (0.505, cy, cw, ch), "EIRR, Option B", p(R["B"]["eirr"]), "Hurdle 10% (ASSUMPTION; tested at 6% and 12%)")
card(fig, (0.75, cy, cw, ch), "Benefit-cost ratio, Option B", f"{R['B']['bcr']:.2f}", f"Option A {R['A']['bcr']:.2f}; at 6%: {R['B']['bcr_low']:.2f}")

ax = panel(fig, (0.015, 0.06, 0.315, 0.67), left=0.085)
labs = [OPT_NAME[o].replace(": ", ":\n") for o in OPTS]
y = range(3)
ax.barh([i + 0.2 for i in y], [R[o]["npv"] for o in OPTS], 0.38, color=[OPTC[o] for o in OPTS], label="@10%")
ax.barh([i - 0.2 for i in y], [R[o]["npv_low"] for o in OPTS], 0.38, color=[OPTC[o] for o in OPTS], alpha=0.45, hatch="////",
        edgecolor="#ffffff", lw=0, label="@6%")
ax.set_yticks(list(y), labs)
ax.invert_yaxis()
ax.axvline(0, color=INK, lw=0.8)
ax.set_title("ENPV by option (USD m)\nsolid = 10%, hatched = 6%", x=-0.15)
ax.grid(axis="y", visible=False)
for i, o in enumerate(OPTS):
    ax.text(R[o]["npv"] - 0.4, i + 0.2, f"{R[o]['npv']:.1f}", va="center", ha="right", fontsize=7, color=INK)
    nl = R[o]["npv_low"]
    ax.text(nl + (0.4 if nl >= 0 else -0.4), i - 0.2, f"{nl:.1f}", va="center", ha="left" if nl >= 0 else "right", fontsize=7, color=INK)
ax.set_xlim(-32, 6)

ax = panel(fig, (0.34, 0.06, 0.315, 0.67), left=0.13)
cb = [("B", "Livestock and pastoral"), ("B", "Crop matching grants"), ("B", "Irrigation"), ("A", "Irrigation"), ("A", "Crop matching grants")]
bc = {(cbcr[k][0], cbcr[k][1]): v["bcr"] for k, v in F["comp_bcr"].items()}
vals = [bc[c] for c in cb]
ax.barh(range(len(cb)), vals, 0.6, color=[OPTC[c[0]] for c in cb])
ax.set_yticks(range(len(cb)), [f"{c[0]}: {c[1]}" for c in cb])
ax.invert_yaxis()
ax.axvline(1, color=INK, lw=0.8)
ax.text(1.02, len(cb) - 0.6, "break-even = 1.0", fontsize=7, color=INK2)
for i, v in enumerate(vals):
    ax.text(v + 0.02, i, f"{v:.2f}", va="center", fontsize=7, color=INK)
ax.set_xlim(0, 1.75)
ax.grid(axis="y", visible=False)
ax.set_title("Component BCR vs own direct costs\n(project B = 0.85 after shared costs)", x=-0.3)

ax = panel(fig, (0.665, 0.06, 0.32, 0.67))
bot = [0] * 3
for k in COMPK:
    v = [F["budget"][o][k][0] for o in OPTS]
    ax.bar(range(3), v, 0.55, bottom=bot, color=COMPC[k], label=COMPN[k], edgecolor="#ffffff", lw=1.2)
    bot = [b + x for b, x in zip(bot, v)]
ax.set_xticks(range(3), [OPT_NAME[o].replace(": ", ":\n") for o in OPTS])
ax.set_ylabel("USD m")
ax.grid(axis="x", visible=False)
ax.set_title("Budget by component (USD m)")
ax.set_ylim(0, 72)
ax.legend(fontsize=6.5, frameon=False, loc="upper center", ncol=2)
save(fig, "page1_appraisal_overview.png")

# Page 2: sensitivity and cash flow
fig = page("2. Sensitivity and cash flow", "Option B unless stated. Every scenario recomputes the full 20-year stream in model.xlsx")
sv = F["sens"]
card(fig, (0.015, cy, cw, ch), "Benefits must rise by (B)", p(R["B"]["sv_ben"]), "to reach ENPV = 0 at 10%")
card(fig, (0.26, cy, cw, ch), "or costs must fall by (B)", p(-R["B"]["sv_cost"]), "to reach ENPV = 0 at 10%")
card(fig, (0.505, cy, cw, ch), "Extra benefit needed (B)", f"USD {R['B']['extra_ben']:.2f}m/yr", "about the scale of unvalued resilience benefits")
card(fig, (0.75, cy, cw, ch), "Break-even irrigated margin", f"USD {F['sv']['margin']:,.0f}/ha", f"Livestock: USD {F['sv']['liv']:.0f} per household per year")

ax = panel(fig, (0.015, 0.06, 0.48, 0.67), left=0.1)
names = [s["name"].replace(" (costs +20%, benefits -20%, 1-yr delay, drought)", "") for s in sv]
names = [n.replace("Low discount rate", "6% discount rate").replace("High discount rate", "12% discount rate") for n in names]
vals = [s["npvB"] for s in sv]
cols = [PAL[1] if v < 0 else PAL[0] for v in vals]
ax.barh(range(len(sv)), vals, 0.6, color=cols)
ax.set_yticks(range(len(sv)), names)
ax.invert_yaxis()
ax.axvline(0, color=INK, lw=0.8)
for i, v in enumerate(vals):
    ax.text(v + (0.4 if v >= 0 else -0.4), i, f"{v:.1f}", va="center", ha="left" if v >= 0 else "right", fontsize=7, color=INK)
ax.set_xlim(-30, 6)
ax.grid(axis="y", visible=False)
ax.set_title("ENPV of Option B by scenario (USD m)\nblue = positive, orange = negative", x=-0.12)

ax = panel(fig, (0.505, 0.06, 0.48, 0.67))
cbB = F["cb"]["B"]
cost = [-c for c in cbB["cost"]]
ben = cbB["ben"]
ax.bar(YEARS, ben, 0.7, color=PAL[0], label="Economic benefits")
ax.bar(YEARS, cost, 0.7, color=PAL[1], label="Economic costs (negative)")
cum, s_ = [], 0
for n_ in cbB["net"]:
    s_ += n_
    cum.append(s_)
ax.plot(YEARS, cbB["net"], color=INK, lw=2, label="Net benefit")
ax.axhline(0, color=INK, lw=0.8)
ax.set_xticks(YEARS[::2])
ax.set_ylabel("USD m (undiscounted)")
ax.grid(axis="x", visible=False)
ax.legend(fontsize=7, frameon=False, loc="lower right")
ax.set_title("Option B economic cash flow by year (USD m)\nreplacement cost in 2039")
save(fig, "page2_sensitivity_cashflow.png")

# Page 3: monitoring (SIMULATED)
D = F["dash"]
fig = page("3. Portfolio monitoring, Q6", "Option B, to end of project quarter 6 (hypothetical Apr-Jun 2028)", simulated=True)
cw4 = 0.19
card(fig, (0.015, cy, cw4, ch), "Absorption to date (SIMULATED)", p(D["abs"]), f"USD {D['act']:.2f}m of {D['plan']:.2f}m planned", D["abs_rag"])
card(fig, (0.21, cy, cw4, ch), "Loan disbursed (SIMULATED)", p(D["finp"]), f"{p(D['time'])} of time elapsed")
card(fig, (0.405, cy, cw4, ch), "Physical progress (SIMULATED)", p(D["phys"]), f"planned {p(D['physplan'])}", "Amber")
card(fig, (0.60, cy, cw4, ch), "KPIs Red / Amber / Green", D["rag"].replace(" ", ""), "10 KPIs (SIMULATED)")
card(fig, (0.795, cy, cw4, ch), "Procurement delayed", f"{D['procred']} of {len(F['mon']['proc'])}", "packages >= 2 quarters late", "Red")

ax = panel(fig, (0.015, 0.06, 0.32, 0.67))
q = range(1, 7)
cp_, ca_ = [], []
sp = sa = 0
for i in range(6):
    sp += F["mon"]["p_tot"][i]
    sa += F["mon"]["a_tot"][i]
    cp_.append(sp)
    ca_.append(sa)
ax.plot(q, cp_, color=PAL[0], lw=2, marker="o", ms=4, label="Planned (cumulative)")
ax.plot(q, ca_, color=PAL[1], lw=2, marker="o", ms=4, label="Actual (cumulative, SIMULATED)")
ax.text(6.1, cp_[-1], f"{cp_[-1]:.1f}", va="center", fontsize=7, color=INK)
ax.text(6.1, ca_[-1], f"{ca_[-1]:.1f}", va="center", fontsize=7, color=INK)
ax.set_xticks(list(q), [f"Q{i}" for i in q])
ax.set_xlim(0.7, 6.6)
ax.set_ylabel("USD m")
ax.legend(fontsize=7, frameon=False, loc="upper left")
ax.set_title("Cumulative disbursement, planned vs actual (USD m)\nactual SIMULATED")

ax = panel(fig, (0.345, 0.06, 0.3, 0.67), left=0.115)
absr = [F["mon"]["var"][k][3] for k in COMPK]
rag = ["Green" if a >= 0.9 else ("Amber" if a >= 0.7 else "Red") for a in absr]
ax.barh(range(6), [a * 100 for a in absr], 0.6, color=[RAGC[r] for r in rag])
ax.set_yticks(range(6), [COMPN[k] for k in COMPK])
ax.invert_yaxis()
for i, (a, r) in enumerate(zip(absr, rag)):
    ax.text(a * 100 + 2, i, f"{a * 100:.0f}% {r}", va="center", fontsize=7, color=INK)
ax.axvline(90, color=INK2, lw=0.8)
ax.axvline(70, color=INK2, lw=0.8)
ax.set_ylim(5.5, -1.0)
ax.text(90, -0.7, " 90%", fontsize=7, color=INK2, ha="left", va="center")
ax.text(70, -0.7, " 70%", fontsize=7, color=INK2, ha="left", va="center")
ax.set_xlim(0, 140)
ax.grid(axis="y", visible=False)
ax.set_title("Absorption by component to date (%)\nSIMULATED; Green >= 90%, Amber >= 70%", x=-0.35)

ax = panel(fig, (0.655, 0.06, 0.33, 0.67), left=0.12)
kp = F["mon"]["kpi"]
short = ["Crop HH with grants", "Irrigation works progress", "Pastoral HH served", "Farmers completing FFS",
         "Staff and CAHWs trained", "Schemes with designs/ESIA", "WUAs registered", "Grievances resolved <30d",
         "Women among beneficiaries", "Baseline survey done"]
ach = [min(k[5], 1.3) * 100 for k in kp]
ax.barh(range(len(kp)), ach, 0.6, color=[RAGC[k[6]] for k in kp])
ax.set_yticks(range(len(kp)), short)
ax.invert_yaxis()
for i, k in enumerate(kp):
    ax.text(ach[i] + 2, i, f"{k[5] * 100:.0f}% {k[6]}", va="center", fontsize=7, color=INK)
ax.axvline(100, color=INK, lw=0.8)
ax.set_xlim(0, 150)
ax.grid(axis="y", visible=False)
ax.set_title("KPI achievement vs target to date (%)\nSIMULATED", x=-0.35)
save(fig, "page3_monitoring_q6.png")

# Page 4: risk, procurement and schedule
fig = page("4. Risk and procurement", "Risk register (16 risks) and procurement packages. Procurement status is SIMULATED")
ax = panel(fig, (0.015, 0.06, 0.27, 0.83))
rk = F["risks"]
cells = {}
for r in rk:
    cells.setdefault((r["L"], r["I"]), []).append(r["id"])
for li in range(1, 6):
    for im in range(1, 6):
        s = li * im
        c = "#d8ecd9" if s <= 6 else ("#fde9b8" if s <= 12 else "#f6c9c9")
        ax.add_patch(plt.Rectangle((im - 0.5, li - 0.5), 1, 1, fc=c, ec="#ffffff", lw=2))
for (li, im), ids in cells.items():
    txt = "\n".join(" ".join(ids[i:i + 2]) for i in range(0, len(ids), 2))
    ax.text(im, li, txt, ha="center", va="center", fontsize=7.5, color=INK)
ax.set_xlim(0.5, 5.5)
ax.set_ylim(0.5, 5.5)
ax.set_xticks(range(1, 6))
ax.set_yticks(range(1, 6))
ax.set_xlabel("Impact")
ax.set_ylabel("Likelihood")
ax.grid(False)
ax.set_title("Inherent risk heat map (risk IDs)")

ax = panel(fig, (0.295, 0.06, 0.27, 0.83), left=0.085)
cats = sorted({r["cat"] for r in rk}, key=lambda c: -max(x["score"] for x in rk if x["cat"] == c))
ri = [r for r in sorted(rk, key=lambda r: -r["score"])][:8]
ax.barh(range(len(ri)), [r["score"] for r in ri], 0.32, color=PAL[1], label="Inherent")
ax.barh([i + 0.36 for i in range(len(ri))], [r["rscore"] for r in ri], 0.32, color=PAL[0], label="Residual")
ax.set_yticks([i + 0.18 for i in range(len(ri))], [f"{r['id']} {r['cat']}" for r in ri])
ax.invert_yaxis()
ax.set_xlim(0, 25)
ax.grid(axis="y", visible=False)
ax.legend(fontsize=7, frameon=False, loc="upper center", ncol=2, bbox_to_anchor=(0.5, -0.06))
ax.set_title("Top 8 risks: inherent vs residual\nscore (likelihood x impact)", x=-0.2)

ax = panel(fig, (0.575, 0.06, 0.41, 0.83), left=0.17)
pr = sorted(F["mon"]["proc"], key=lambda x: -x[5])
st = {"Green": "Green", "Amber": "Amber", "Red": "Red"}
ax.barh(range(len(pr)), [x[5] for x in pr], 0.6, color=[RAGC[x[7]] for x in pr])
ax.set_yticks(range(len(pr)), [x[0] for x in pr], fontsize=7)
ax.invert_yaxis()
for i, x in enumerate(pr):
    ax.text(x[5] + 0.05, i, f"{x[5]} q  {x[7]}", va="center", fontsize=6.5, color=INK)
ax.set_xlim(0, 4)
ax.set_xticks(range(0, 5))
ax.grid(axis="y", visible=False)
ax.set_title("Procurement delay by package (quarters)\nSIMULATED", x=-0.4)

save(fig, "page4_risk_procurement.png")

fig = page("5. Implementation schedule", "Option B, 20 quarters (2027-2031). Bars = activities; diamonds = stage gates. Source: model.xlsx Gantt sheet")
ax = panel(fig, (0.015, 0.06, 0.97, 0.85), left=0.25)
gt = F["gantt"]
compc = {"0": PAL[6], "1": PAL[0], "2": PAL[1], "3": PAL[2], "4": PAL[3], "5": PAL[4]}
compl = {"1": "Set-up and crop", "2": "Irrigation", "3": "Livestock", "4": "Capacity", "5": "Management and gates"}
for i, g in enumerate(gt):
    gate = "Stage gate" in g[1]
    if gate:
        ax.plot(g[4], i, marker="D", ms=8, color=INK)
    else:
        ax.barh(i, g[3], left=g[2] - 0.5, height=0.6, color=compc[g[0]])
ax.set_yticks(range(len(gt)), [g[1] for g in gt], fontsize=7.5)
ax.invert_yaxis()
ax.set_xlim(0.5, 20.5)
ax.set_xticks(range(1, 21), [f"Q{i}" for i in range(1, 21)], fontsize=7.5)
ax.grid(axis="y", visible=False)
for key, lab in compl.items():
    ax.barh(-5, 0, color=compc[key], label=lab)
ax.plot([], [], marker="D", ls="", color=INK, label="Stage gate")
ax.legend(fontsize=7.5, frameon=False, ncol=7, loc="lower center", bbox_to_anchor=(0.5, 1.0))
ax.set_ylim(len(gt) - 0.5, -0.5)
save(fig, "page5_implementation_schedule.png")
print("Power BI previews written to", PREV)
