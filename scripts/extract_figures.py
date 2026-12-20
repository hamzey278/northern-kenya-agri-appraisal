"""Read the RECALCULATED model.xlsx and write figures.json.

This is the only path by which numbers reach the documents: the documents never compute results themselves.
"""
import json, os
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
wb = openpyxl.load_workbook(os.path.join(ROOT, "model.xlsx"), data_only=True)
cm = json.load(open(os.path.join(ROOT, "scripts", "cellmap.json")))
k = lambda t: str(tuple(t))  # cellmap keys are str(tuple)


def v(ws, ref):
    val = wb[ws][ref].value
    if val is None:
        raise ValueError(f"Empty cell {ws}!{ref}: workbook not recalculated?")
    return val


def row(ws, r, c1, c2):
    return [wb[ws].cell(r, c).value for c in range(c1, c2 + 1)]


F = {}
# ---------------- Results
RR = cm["RR"]
res = {}
for o in "ABC":
    r = RR[o]
    vals = row("Results", r, 1, 12)
    res[o] = dict(name=vals[0], pvb=vals[1], pvc=vals[2], npv=vals[3], eirr=vals[4], bcr=vals[5], npv_low=vals[6], bcr_low=vals[7],
                  sv_ben=vals[8], sv_cost=vals[9], extra_ben=vals[10], rank=vals[11])
res["DN"] = dict(name=v("Results", f"A{RR['DN']}"), npv=0, rank=v("Results", f"L{RR['DN']}"))
F["results"] = res
F["best"] = v("Results", f"B{RR['best']}")
F["passB"] = v("Results", f"B{RR['passB']}")
F["passBlow"] = v("Results", f"B{RR['passBlow']}")
F["passA"] = v("Results", f"B{RR['passA']}")
F["comp_pv"] = {o: dict(zip(["irr", "crop", "liv", "res", "inv", "rec"], row("Results", RR[k(("comp", o))], 2, 7))) for o in "ABC"}
F["comp_bcr"] = {key: dict(zip(["pvb", "pvc", "bcr"], row("Results", RR[key], 2, 4))) for key in ["cb_irr", "cb_crop", "cb_liv", "cb_cropA", "cb_irrA"]}
F["aff"] = {key: v("Results", f"B{RR[key]}") for key in ["peak_ds", "peak_kes", "peak_kes_fx", "tot_int", "pv_ds", "pv_dis", "grant_el", "recur_y6"]}
F["rate"] = v("Results", "O4")
F["rate_low"] = v("Results", "O5")

# ---------------- Sensitivity
SR = cm["SR"]
sens = []
for name in cm["scen"]:
    r = SR[k(("sum", name))]
    vals = row("Sensitivity", r, 1, 8)
    sens.append(dict(name=name, npvA=vals[1], npvB=vals[2], npvC=vals[3], eirrA=vals[4], eirrB=vals[5], eirrC=vals[6], bcrB=vals[7]))
F["sens"] = sens
F["sv"] = {"ben": row("Sensitivity", SR["sv_ben"], 2, 4), "cost": row("Sensitivity", SR["sv_cost"], 2, 4),
           "margin": v("Sensitivity", f"C{SR['sv_margin']}"), "liv": v("Sensitivity", f"C{SR['sv_liv']}")}

# ---------------- Assumptions (key values)
P = cm["P"]
def pv(key):
    ref = P[key].split("!")[1].replace("$", "")
    if ":" in ref:
        a, b = ref.split(":")
        ws = wb["Assumptions"]
        return [c.value for c in ws[a:b][0]]
    return v("Assumptions", ref)
F["P"] = {key: pv(key) for key in P}
PO = cm["PO"]
F["PO"] = {}
for kk, ref in PO.items():
    F["PO"][kk] = v("Assumptions", ref.split("!")[1].replace("$", ""))
PVv = cm["PV"]
F["vec"] = {kk: row("Assumptions", r, 4, 8) for kk, r in PVv.items()}

# ---------------- Budget
BR = cm["BR"]
comps = ["b_crop", "b_irr", "b_liv", "b_cap", "b_pm", "b_cont"]
F["budget"] = {}
for o in "ABC":
    F["budget"][o] = {c: row("Budget", BR[k((o, c))], 2, 9) for c in comps + ["total", "base"]}
    F["budget"][o]["check"] = [v("Budget", f"B{BR[k((o, 'check'))]}")] + ([v("Budget", f"H{BR[k((o, 'check'))]}")] if o in "AB" else [])
F["realloc"] = {c: row("Budget", BR[k(("re", c))], 2, 5) for c in comps + ["total"]}
F["unit"] = {kk: row("Budget", r, 2, 4) for kk, r in cm["UT"].items()}

# ---------------- Disbursement
DR = cm["DR"]
F["disb"] = {o: {"annual": row("Disbursement", DR[k((o, 'annual'))], 2, 7), "cum": row("Disbursement", DR[k((o, 'cum'))], 2, 6),
                 "cumpct": row("Disbursement", DR[k((o, 'cumpct'))], 2, 6), "cp": row("Disbursement", DR[k((o, 'cp'))], 2, 7)} for o in "ABC"}
F["disb"]["cal"] = row("Disbursement", DR["cal"], 2, 6)
F["disb"]["q"] = {c: row("Disbursement", DR[k(("q", c))], 2, 10) for c in comps + ["total"]}
F["kes_total_bn"] = v("Disbursement", f"B{DR['kes']}")

# ---------------- Costs and benefits streams
CR = cm["CR"]
F["cb"] = {}
for o in "ABC":
    F["cb"][o] = {key: row("Costs and Benefits", CR[k((o, key))], 4, 23) for key in
                  ["inv", "cp", "om_irr", "om_liv", "recur", "repl", "rec_tot", "cost", "b_irr", "b_crop", "b_liv", "b_res", "ben", "net", "wo", "with"]}
F["years"] = row("Costs and Benefits", 5, 4, 23)
F["farm"] = {key: v("Costs and Benefits", f"D{CR[key]}") for key in ["fa_rev", "fa_cost", "fa_net", "fa_ann", "fa_om", "fa_after", "fa_ompct", "fa_cop", "fa_pb"]}

# ---------------- Gantt, risks, results framework
g0, g1 = cm["gantt_rows"]
F["gantt"] = [row("Gantt", r, 1, 6) for r in range(g0, g1 + 1)]
k0, k1 = cm["K_rows"]
F["risks"] = [dict(zip(["id", "cat", "desc", "L", "I", "score", "rating", "mit", "owner", "rL", "rI", "rscore", "rrating"], row("Risk Register", r, 1, 13)))
              for r in range(k0, k1 + 1)]
rf = []
r = 6
while wb["Results Framework"].cell(r, 2).value:
    rf.append(row("Results Framework", r, 1, 11))
    r += 1
F["rf"] = rf

# ---------------- Monitoring (SIMULATED)
MR = cm["MR"]
F["mon"] = {
    "planned": {c: row("Monitoring Data", MR[k(("p", c))], 2, 9) for c in comps},
    "actual": {c: row("Monitoring Data", MR[k(("a", c))], 2, 8) for c in comps},
    "var": {c: row("Monitoring Data", MR[k(("v", c))], 2, 9) for c in comps},
    "var_tot": row("Monitoring Data", MR["v_tot"], 2, 9),
    "p_tot": row("Monitoring Data", MR["p_tot"], 2, 9),
    "a_tot": row("Monitoring Data", MR["a_tot"], 2, 8),
    "phys": v("Monitoring Data", f"H{MR['phys']}"),
    "phys_plan": v("Monitoring Data", f"H{MR['phys_plan']}"),
    "fin_inv": v("Monitoring Data", f"H{MR['fin_inv']}"),
}
kf, kl = cm["kpi_rows"]
F["mon"]["kpi"] = [row("Monitoring Data", r, 1, 8) for r in range(kf, kl + 1)]
p0, p1 = MR["proc"]
F["mon"]["proc"] = [row("Monitoring Data", r, 1, 8) for r in range(p0, p1 + 1)]
F["dash"] = {key: v("Dashboard", f"B{r}") for key, r in cm["DBR"].items()}
F["top_risks"] = []
r = 1
ws = wb["Dashboard"]
for rr in range(1, ws.max_row + 1):
    if ws.cell(rr, 1).value == "Top 5 risks (by inherent score; live from Risk Register)":
        F["top_risks"] = [row("Dashboard", rr + 2 + i, 1, 5) for i in range(5)]

json.dump(F, open(os.path.join(ROOT, "scripts", "figures.json"), "w"), indent=1, default=str)
print("figures.json written; Option B ENPV =", round(F["results"]["B"]["npv"], 2))
