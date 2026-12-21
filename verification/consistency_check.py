"""Cross-document consistency and labelling checks.

1. figures.json equals a fresh read of model.xlsx (no stale extraction).
2. Key figures appear, identically formatted, in the documents that must carry them.
3. SIMULATED labelling on every monitoring table, figure, sheet and chart.
4. Disclaimer on every cover and every sheet; no invented reference numbers; only analyst-made images.
5. Every source ID cited in the documents exists in research/sources.md.
6. concept-note.md is unchanged since it was frozen.
"""
import glob, hashlib, json, os, re, sys, zipfile
import openpyxl
from docx import Document

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "scripts"))
from fmt import usd, pct, num, ratio  # noqa: E402

F = json.load(open(os.path.join(ROOT, "scripts", "figures.json")))
cm = json.load(open(os.path.join(ROOT, "scripts", "cellmap.json")))
results = []


def check(name, ok, detail=""):
    results.append((name, bool(ok), detail))


def doc_text(path):
    d = Document(path)
    parts = [p.text for p in d.paragraphs]
    for t in d.tables:
        for row in t.rows:
            for c in row.cells:
                parts.append(c.text)
    for s in d.sections:
        parts += [p.text for p in s.footer.paragraphs]
    return "\n".join(parts), d


DOCS = {"APP": os.path.join(ROOT, "docs", "01_Project_Appraisal_Report.docx"),
        "IMP": os.path.join(ROOT, "docs", "02_Implementation_Plan.docx"),
        "MON": os.path.join(ROOT, "docs", "04_Quarterly_Monitoring_Report_Q6.docx")}
TXT, DOBJ = {}, {}
for k, p in DOCS.items():
    TXT[k], DOBJ[k] = doc_text(p)

# ---------------------------------------------------------------- 1. figures.json vs fresh workbook read
wb = openpyxl.load_workbook(os.path.join(ROOT, "model.xlsx"), data_only=True)
R = wb["Results"]
for o in "ABC":
    r = cm["RR"][o]
    check(f"figures.json fresh: Option {o} ENPV", abs(R[f"D{r}"].value - F["results"][o]["npv"]) < 1e-9)
    check(f"figures.json fresh: Option {o} BCR", abs(R[f"F{r}"].value - F["results"][o]["bcr"]) < 1e-9)
for o in "AB":
    tot = wb["Budget"][f"B{cm['BR'][str((o, 'total'))]}"].value
    check(f"Budget Option {o} totals exactly USD 50m in workbook", abs(tot - 50) < 1e-9, f"{tot}")
    check(f"Budget Option {o} phased years sum to total", abs(wb["Budget"][f"I{cm['BR'][str((o, 'total'))]}"].value - tot) < 1e-9)
check("Recalc reported zero formula errors", json.load(open(os.path.join(ROOT, "verification", "recalc_result.json"))).get("total_errors") == 0)

# ---------------------------------------------------------------- 2. key figures in documents
A, B, C = F["results"]["A"], F["results"]["B"], F["results"]["C"]
e = lambda x: pct(x) if not isinstance(x, str) else x
must = [
    ("APP", "Option A ENPV", usd(A["npv"])), ("APP", "Option B ENPV", usd(B["npv"])), ("APP", "Option C ENPV", usd(C["npv"])),
    ("APP", "Option B EIRR", e(B["eirr"])), ("APP", "Option C EIRR", e(C["eirr"])), ("APP", "Option A EIRR", e(A["eirr"])),
    ("APP", "Option A BCR", ratio(A["bcr"])), ("APP", "Option B BCR", ratio(B["bcr"])), ("APP", "Option C BCR", ratio(C["bcr"])),
    ("APP", "Option B ENPV at low rate", usd(B["npv_low"])), ("APP", "Switching value benefits B", pct(B["sv_ben"])),
    ("APP", "Extra annual benefit needed B", usd(B["extra_ben"], 2)), ("APP", "Break-even irrigated margin", num(F["sv"]["margin"])),
    ("APP", "Peak debt service", usd(F["aff"]["peak_ds"], 2)), ("APP", "Grant element", pct(F["aff"]["grant_el"])),
    ("APP", "Recurrent cost year 6", usd(F["aff"]["recur_y6"], 2)), ("APP", "Budget total B", usd(F["budget"]["B"]["total"][0], 2)),
    ("APP", "KES equivalent", f"{F['kes_total_bn']:.2f} billion"), ("APP", "Cost per beneficiary B", num(F["unit"]["cost_per_benef"][1])),
    ("APP", "Crop BCR Option A", ratio(F["comp_bcr"]["cb_cropA"]["bcr"])), ("APP", "Livestock BCR B", ratio(F["comp_bcr"]["cb_liv"]["bcr"])),
    ("APP", "2-year delay ENPV B", usd(F["sens"][4]["npvB"])), ("APP", "Combined downside ENPV B", usd(F["sens"][6]["npvB"])),
    ("IMP", "Budget total B", f"{F['budget']['B']['total'][0]:.2f}"), ("IMP", "Counterpart B", usd(F["PO"][str(('counterpart', 'B'))])),
    ("IMP", "Q1 planned disbursement", f"{F['disb']['q']['total'][0]:.2f}"), ("IMP", "Q8 planned disbursement", f"{F['disb']['q']['total'][7]:.2f}"),
    ("IMP", "End-of-project beneficiaries", num(F["unit"]["benef"][1])),
    ("MON", "Cumulative actual (SIM)", usd(F["mon"]["var_tot"][1], 2)), ("MON", "Cumulative plan", usd(F["mon"]["var_tot"][0], 2)),
    ("MON", "Absorption rate", pct(F["mon"]["var_tot"][3])), ("MON", "Physical progress", pct(F["mon"]["phys"])),
    ("MON", "Financial progress inv.", pct(F["mon"]["fin_inv"])), ("MON", "Q7 plan", usd(F["disb"]["q"]["total"][6], 2)),
    ("MON", "KPI RAG counts", F["dash"]["rag"]),
]
for k in ["b_crop", "b_irr", "b_liv", "b_cap", "b_pm", "b_cont"]:
    for y in range(5):
        must.append(("IMP", f"Budget B {k} Y{y+1}", f"{F['budget']['B'][k][2+y]:.2f}"))
        must.append(("APP", f"Budget B {k} Y{y+1}", f"{F['budget']['B'][k][2+y]:.2f}"))
for s in F["sens"]:
    for o in "ABC":
        must.append(("APP", f"Sensitivity {s['name'][:20]} {o}", f"{s['npv'+o]:.1f}"))
for kk in F["mon"]["kpi"]:
    v = pct(kk[4], 0) if kk[1] == "%" else num(kk[4])
    must.append(("MON", f"KPI actual {kk[0][:30]}", v))
for doc, name, s in must:
    check(f"[{doc}] {name} = '{s}'", s in TXT[doc], "not found" if s not in TXT[doc] else "")

# README and issues-log figures (hand-written markdown must still match the model)
RD = open(os.path.join(ROOT, "README.md")).read()
IL = open(os.path.join(ROOT, "issues-log.md")).read()
for name, sx in [("A ENPV", usd(A["npv"])), ("B ENPV", usd(B["npv"])), ("C ENPV", usd(C["npv"])), ("B EIRR", e(B["eirr"])), ("C EIRR", e(C["eirr"])),
                 ("A BCR", ratio(A["bcr"])), ("B BCR", ratio(B["bcr"])), ("C BCR", ratio(C["bcr"])), ("B ENPV low", usd(B["npv_low"])),
                 ("C ENPV low", usd(C["npv_low"])), ("A ENPV low", usd(A["npv_low"])), ("break-even margin", num(F["sv"]["margin"])),
                 ("crop A BCR", ratio(F["comp_bcr"]["cb_cropA"]["bcr"])), ("absorption", pct(F["mon"]["var_tot"][3], 0)),
                 ("irrigation absorption", pct(F["mon"]["var"]["b_irr"][3], 0)), ("extra benefit", f"USD {B['extra_ben']:.2f}m"),
                 ("beneficiary multiple", f"{F['unit']['benef'][1]/F['unit']['benef'][0]:.1f} times"),
                 ("formula count", f"{json.load(open(os.path.join(ROOT, 'verification', 'recalc_result.json')))['total_formulas']:,}")]:
    check(f"[README] {name} = '{sx}'", sx in RD)
for name, sx in [("break-even margin", num(F["sv"]["margin"])), ("crop A BCR", ratio(F["comp_bcr"]["cb_cropA"]["bcr"])),
                 ("irrigated margin", num(F["P"]["irr_margin"]))]:
    check(f"[issues-log] {name} = '{sx}'", sx in IL)

# headline consistency across documents: recommendation and EIRR wording
check("Appraisal states REDESIGN decision", "RECOMMENDATION: REDESIGN" in TXT["APP"] and "DECISION: REDESIGN" in TXT["APP"])
check("Implementation Plan conditions plan on re-appraisal", "does not imply approval" in TXT["IMP"])

# ---------------------------------------------------------------- 3. SIMULATED labelling
mon = DOBJ["MON"]
caps = [p.text for p in mon.paragraphs if re.match(r"^(Table|Figure) \d", p.text)]
for c in caps:
    if re.search(r"actual|Absorption|Physical vs financial|Procurement|indicator", c, re.I):
        check(f"[MON] caption labelled SIMULATED: {c[:50]}", "SIMULATED" in c)
check("[MON] cover states actuals are SIMULATED", "ARE SIMULATED" in TXT["MON"])
check("[MON] footer carries SIMULATED", "Monitoring actuals SIMULATED" in TXT["MON"])
for t in mon.tables:
    hdr = " ".join(c.text for c in t.rows[0].cells)
    if re.search(r"Actual|Status", hdr):
        check(f"[MON] table header marks simulated column: {hdr[:40]}", "SIM" in hdr)
for sh in ["Monitoring Data", "Dashboard"]:
    check(f"[XLSX] {sh} banner says SIMULATED", "SIMULATED" in str(wb[sh]["A3"].value))
wbf = openpyxl.load_workbook(os.path.join(ROOT, "model.xlsx"))
with zipfile.ZipFile(os.path.join(ROOT, "model.xlsx")) as z:
    charts = [n for n in z.namelist() if n.startswith("xl/charts/chart")]
    for n in charts:
        x = z.read(n).decode("utf8")
        if "Monitoring" in x or "Dashboard" in x or "SIMULATED" in x or "actual" in x.lower():
            titles = re.findall(r"<a:t>([^<]+)</a:t>", x)
            if any("actual" in t.lower() or "Absorption" in t for t in titles):
                check(f"[XLSX] chart title labelled SIMULATED: {titles[0][:40]}", any("SIMULATED" in t for t in titles))
dash = wb["Dashboard"]
for row in dash.iter_rows(min_col=1, max_col=1):
    v = row[0].value
    if isinstance(v, str) and v != "KPI" and re.search(r"[Aa]ctual|[Aa]bsorption|KPI", v) and not v.startswith("="):  # bare column header "KPI" sits under a SIMULATED table title
        check(f"[XLSX] Dashboard label SIMULATED: {v[:45]}", "SIMULATED" in v)
# no simulated values in appraisal / implementation docs
check("[APP] contains no SIMULATED actuals tables", "Actual (SIM" not in TXT["APP"])

# ---------------------------------------------------------------- 4. disclaimers, references, images
for k in DOCS:
    check(f"[{k}] cover disclaimer present", "NOT an approved or funded World Bank project" in TXT[k])
    check(f"[{k}] footer disclaimer present", "Not an approved or funded World Bank project" in TXT[k])
    check(f"[{k}] no project ID or credit/loan number invented", not re.search(r"\bP\d{6}\b|Credit No|Loan No|IDA-\d", TXT[k]))
for ws in wb.worksheets:
    check(f"[XLSX] disclaimer on sheet {ws.title}", "NOT an approved or funded World Bank" in str(ws["A2"].value))
for k, p in DOCS.items():
    with zipfile.ZipFile(p) as z:
        media = [n for n in z.namelist() if n.startswith("word/media/")]
    check(f"[{k}] images are analyst charts only ({len(media)})", all(n.endswith(".png") for n in media))

# ---------------------------------------------------------------- 5. citations exist
src = open(os.path.join(ROOT, "research", "sources.md")).read()
known = set(re.findall(r"\|\s*(S\d+)\s*\|", src))
for k in DOCS:
    cited = set()
    for a, b in re.findall(r"\bS(\d+)(?:[–-]S?(\d+))?", TXT[k]):
        lo = int(a)
        hi = int(b) if b else lo
        cited |= {f"S{i}" for i in range(lo, hi + 1)}
    missing = sorted(cited - known)
    check(f"[{k}] all cited source IDs exist in sources.md ({len(cited)} cited)", not missing, ",".join(missing))

# ---------------------------------------------------------------- 6. concept note frozen
h = hashlib.sha256(open(os.path.join(ROOT, "concept-note.md"), "rb").read()).hexdigest()
frozen = open(os.path.join(ROOT, "verification", "concept_note.sha256")).read().split()[0]
check("concept-note.md unchanged since freeze", h == frozen, h[:12])

# ---------------------------------------------------------------- 7. Power BI pack
import csv as _csv
PBD = os.path.join(ROOT, "powerbi", "data")
_rows = lambda n: list(_csv.DictReader(open(os.path.join(PBD, n), encoding="utf-8")))
_mon = _rows("FactMonitoring.csv")
check("[PBI] every monitoring actual row has DataStatus SIMULATED",
      all(r["DataStatus"] == "SIMULATED" for r in _mon if r["ActualUSDm"] != ""))
check("[PBI] KPI and procurement rows labelled SIMULATED",
      all(r["DataStatus"] == "SIMULATED" for r in _rows("FactKPI.csv") + _rows("FactProcurement.csv")))
_cf, _yr = _rows("FactCashFlow.csv"), {r["Year"]: int(r["ProjectYear"]) for r in _rows("DimYear.csv")}
for _o in "ABC":
    for _rate, _key in ((0.10, "npv"), (0.06, "npv_low")):
        _v = sum(float(r["EconomicNetUSDm"]) / (1 + _rate) ** _yr[r["Year"]] for r in _cf if r["OptionKey"] == _o)
        check(f"[PBI] ENPV {_o} at {_rate:.0%} recomputed from CSV matches model", abs(_v - F["results"][_o][_key]) < 1e-4,
              f"{_v:.4f}")
_res = {r["OptionKey"]: r for r in _rows("FactResults.csv")}
check("[PBI] FactResults ENPV B matches model", abs(float(_res["B"]["ENPV10USDm"]) - F["results"]["B"]["npv"]) < 1e-4)
_p = sum(float(r["PlannedUSDm"]) for r in _mon if int(r["QuarterKey"]) <= 6)
_a = sum(float(r["ActualUSDm"]) for r in _mon if r["ActualUSDm"] != "")
check("[PBI] absorption recomputed from CSV matches dashboard", abs(_a / _p - F["dash"]["abs"]) < 1e-6, f"{_a / _p:.4f}")
for _n in ("page1_appraisal_overview", "page2_sensitivity_cashflow", "page3_monitoring_q6", "page4_risk_procurement",
           "page5_implementation_schedule"):
    check(f"[PBI] preview {_n}.png exists", os.path.exists(os.path.join(ROOT, "powerbi", "preview", _n + ".png")))
_th = json.load(open(os.path.join(ROOT, "powerbi", "theme.json")))
check("[PBI] theme.json has 8 data colours and RAG colours", len(_th["dataColors"]) == 8 and all(k in _th for k in ("good", "neutral", "bad")))
_pbr = open(os.path.join(ROOT, "powerbi", "README.md")).read()
check("[PBI] README carries disclaimer and SIMULATED notice", "not an approved or funded World Bank project" in _pbr and "SIMULATED" in _pbr)

# ---------------------------------------------------------------- report
out = os.path.join(ROOT, "verification", "consistency_check_results.md")
fails = [r for r in results if not r[1]]
with open(out, "w") as fh:
    fh.write("# Consistency and labelling checks\n\n| Check | Result | Detail |\n|---|---|---|\n")
    for n, ok, d in results:
        fh.write(f"| {n.replace('|', '/')} | {'PASS' if ok else 'FAIL'} | {d} |\n")
    fh.write(f"\n**{len(results) - len(fails)} of {len(results)} checks passed.**\n")
print(f"consistency check: {len(results) - len(fails)}/{len(results)} passed")
for f in fails:
    print("FAIL:", f[0], f[2])
sys.exit(1 if fails else 0)
