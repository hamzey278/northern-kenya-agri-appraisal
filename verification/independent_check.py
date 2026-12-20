"""Independent recomputation of NPV, EIRR and BCR.

Reads ONLY the raw inputs (scripts/params.py), re-implements the economic logic in plain Python/numpy without
looking at any workbook formula or result, then compares with the values Excel/LibreOffice computed in model.xlsx.
"""
import json, os, sys
import numpy as np
import numpy_financial as npf

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "scripts"))
from params import GENERAL, OPTION, VECTORS, PROFILES  # noqa: E402

g = {k: v for (_, k, _, _, v, _, _, _) in GENERAL}
opt = {k: vals for (_, k, _, _, vals, _, _) in OPTION}
vec = {k: vals for (_, k, _, _, vals, _) in VECTORS}
prof = {k: v for (_, k, _, v) in PROFILES}
T = 20
margin = (g["irr_yield"] * g["irr_price"] - g["irr_cost"]) * g["irr_ci"] - g["irr_without"]


def streams(o, cost_f=1.0, ben_f=1.0, delay=0, drought=0):
    b = {k: opt[k][o] for k in ["b_crop", "b_irr", "b_liv", "b_cap", "b_pm", "b_cont"]}
    hh, lh, new, reh = vec["crop_hh"][o], vec["liv_hh"][o], vec["new"][o], vec["rehab"][o]
    inv = np.zeros(T)
    for y in range(5):
        base = (b["b_crop"] * hh[y] / sum(hh) + b["b_irr"] * prof["p_irr"][y] + (b["b_liv"] * lh[y] / sum(lh) if sum(lh) else 0)
                + b["b_cap"] * prof["p_cap"][y] + b["b_pm"] * prof["p_pm"][y])
        inv[y] = base + g["phys_cont"] * b["b_cont"] * prof["p_cont"][y] + opt["counterpart"][o] / 5
    capex = np.zeros(T)
    for y in range(5):
        capex[y] = new[y] * g["cost_new"] + reh[y] * g["cost_rehab"]
    rec = np.zeros(T)
    for t in range(T):
        rec[t] += g["om_irr"] * capex[:t].sum()
        if t >= 5:
            rec[t] += g["liv_om"] * b["b_liv"] + opt["recurrent"][o]
        if t + 1 == g["repl_year"]:
            rec[t] += g["repl_share"] * capex.sum()
    bi, bc, bl = np.zeros(T), np.zeros(T), np.zeros(T)
    for t in range(T):
        yr = t + 1
        for y in range(1, 6):
            k = yr - y
            if k >= 1:
                bi[t] += (new[y - 1] + reh[y - 1]) * g["ha_scheme"] * margin * opt["func"][o] * g["ramp"][min(k, 4) - 1] / 1e6
                f = g["crop_ramp1"] if k == 1 else 1.0
                post_c = (1 - g["crop_decay"]) ** (yr - 5) if yr > 5 else 1.0
                post_l = (1 - g["liv_decay"]) ** (yr - 5) if yr > 5 else 1.0
                bc[t] += hh[y - 1] * opt["crop_inc"][o] * g["crop_adopt"] * f * post_c / 1e6
                bl[t] += lh[y - 1] * g["liv_inc"] * g["liv_adopt"] * f * post_l / 1e6
    res = np.zeros(T)
    res[T - 1] = g["residual"] * capex.sum()
    # scenario transforms
    shift = lambda a: np.concatenate([np.zeros(delay), a[:T - delay]]) if delay else a
    dmask = np.zeros(T)
    if drought:
        dmask[g["dr_year"] - 1] = 1
    ben = ben_f * (shift(bi) * (1 - dmask * g["dr_irr"]) + shift(bc) * (1 - dmask * g["dr_crop"]) + shift(bl) * (1 - dmask * g["dr_liv"]) + res)
    ext = np.zeros(T)
    for t in range(5, 5 + delay):
        ext[t] = b["b_pm"] / 5
    cost = cost_f * g["scf"] * (inv + shift(rec) + ext)
    return ben, cost


def npv(r, x):
    return float(sum(v / (1 + r) ** (i + 1) for i, v in enumerate(x)))


def metrics(ben, cost, r):
    net = ben - cost
    e = "< 0%" if net.sum() <= 0 else float(npf.irr(net))
    return npv(r, ben) - npv(r, cost), e, npv(r, ben) / npv(r, cost)


F = json.load(open(os.path.join(ROOT, "scripts", "figures.json")))
rows, fails = [], 0
TOL = 1e-6
def cmp(label, mine, wb):
    global fails
    if isinstance(mine, str) or isinstance(wb, str):
        ok = mine == wb
        diff = "-"
    else:
        diff = abs(mine - wb)
        ok = diff < TOL
    fails += (not ok)
    rows.append((label, mine, wb, diff, "PASS" if ok else "FAIL"))

for o in "ABC":
    ben, cost = streams(o)
    n, e, b = metrics(ben, cost, g["rate"])
    W = F["results"][o]
    cmp(f"Option {o} ENPV @base", n, W["npv"])
    cmp(f"Option {o} EIRR", e, W["eirr"])
    cmp(f"Option {o} BCR", b, W["bcr"])
    nl, _, bl = metrics(ben, cost, g["rate_low"])
    cmp(f"Option {o} ENPV @low", nl, W["npv_low"])
    cmp(f"Option {o} budget total", sum(opt[k][o] for k in ["b_crop", "b_irr", "b_liv", "b_cap", "b_pm", "b_cont"]), F["budget"][o]["total"][0])

scen = [("Base case", 1, 1, 0, 0, "rate"), ("Costs +20%", 1 + g["cost_up"], 1, 0, 0, "rate"), ("Benefits -20%", 1, 1 - g["ben_down"], 0, 0, "rate"),
        ("1-year delay", 1, 1, 1, 0, "rate"), ("2-year delay", 1, 1, 2, 0, "rate"), ("Severe drought year", 1, 1, 0, 1, "rate"),
        ("Combined downside (costs +20%, benefits -20%, 1-yr delay, drought)", 1 + g["cost_up"], 1 - g["ben_down"], 1, 1, "rate"),
        ("Low discount rate", 1, 1, 0, 0, "rate_low"), ("High discount rate", 1, 1, 0, 0, "rate_high")]
S = {s["name"]: s for s in F["sens"]}
for name, cf, bf, d, dr, rk in scen:
    for o in "ABC":
        ben, cost = streams(o, cf, bf, d, dr)
        n, e, _ = metrics(ben, cost, g[rk])
        cmp(f"Sens {o}: {name} ENPV", n, S[name][f"npv{o}"])
        cmp(f"Sens {o}: {name} EIRR", e, S[name][f"eirr{o}"])

# switching values (closed form)
ben, cost = streams("B")
n, _, _ = metrics(ben, cost, g["rate"])
cmp("Switching value benefits (B)", -n / npv(g["rate"], ben), F["sv"]["ben"][1])
cmp("Switching value costs (B)", n / npv(g["rate"], cost), F["sv"]["cost"][1])

# debt service (independent)
dis = np.array(F["disb"]["B"]["annual"][:5])
bal, ds, prev = 0.0, [], 0.0
for t in range(1, 31):
    d_ = dis[t - 1] if t <= 5 else 0.0
    pr = dis.sum() / (g["maturity"] - g["grace"]) if g["grace"] < t <= g["maturity"] else 0.0
    it = g["int_rate"] * (prev + d_ / 2)
    prev = max(0.0, prev + d_ - pr)
    ds.append(pr + it)
cmp("Peak annual debt service (B)", max(ds), F["aff"]["peak_ds"])

out = os.path.join(ROOT, "verification", "independent_check_results.md")
with open(out, "w") as fh:
    fh.write("# Independent recomputation vs workbook\n\nPython re-implementation from raw inputs (params.py) compared with LibreOffice-recalculated model.xlsx. Tolerance 1e-6.\n\n")
    fh.write("| Check | Python | Workbook | Abs. diff | Result |\n|---|---|---|---|---|\n")
    for r in rows:
        f = lambda x: f"{x:.6f}" if isinstance(x, float) else str(x)
        fh.write(f"| {r[0]} | {f(r[1])} | {f(r[2])} | {f(r[3])} | {r[4]} |\n")
    fh.write(f"\n**{len(rows) - fails} of {len(rows)} checks passed.**\n")
print(f"independent check: {len(rows) - fails}/{len(rows)} passed")
for r in rows:
    if r[4] == "FAIL":
        print("FAIL", r)
sys.exit(1 if fails else 0)
