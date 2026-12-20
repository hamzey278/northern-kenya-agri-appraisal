"""Build model.xlsx: the single source of truth for every figure in the deliverables.

All results are live Excel formulas. Inputs (blue font) come from params.py.
Run: python scripts/build_model.py  then  python <xlsx-skill>/scripts/recalc.py model.xlsx
"""
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.comments import Comment
from params import GENERAL, OPTION, VECTORS, PROFILES, COMPONENTS, OPTS, OPT_NAMES

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "model.xlsx")

DISCLAIMER = ("INDEPENDENT PORTFOLIO EXERCISE: NOT an approved or funded World Bank or Government of Kenya project. "
              "No official reference numbers. Inputs labelled SOURCED / ASSUMPTION / SIMULATED.")
SIMBANNER = "SIMULATED DATA: all 'actual' monitoring values on this sheet are SIMULATED for training purposes, not real observations."

F = "Arial"
f_base = Font(name=F, size=10)
f_in = Font(name=F, size=10, color="0000FF")
f_link = Font(name=F, size=10, color="008000")
f_bold = Font(name=F, size=10, bold=True)
f_title = Font(name=F, size=14, bold=True, color="1F3864")
f_hdr = Font(name=F, size=10, bold=True, color="FFFFFF")
f_warn = Font(name=F, size=9, bold=True, color="C00000")
fill_hdr = PatternFill("solid", fgColor="1F3864")
fill_sec = PatternFill("solid", fgColor="D9E1F2")
fill_key = PatternFill("solid", fgColor="FFFF00")
fill_sim = PatternFill("solid", fgColor="FCE4D6")
fill_tot = PatternFill("solid", fgColor="EDEDED")
thin = Side(style="thin", color="BFBFBF")
box = Border(top=thin, bottom=thin, left=thin, right=thin)
USD = '#,##0.00;(#,##0.00);"-"'
USD3 = '#,##0.000;(#,##0.000);"-"'
INT = '#,##0;(#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'

wb = Workbook()
wb.remove(wb.active)


def sheet(name, title, sim=False):
    ws = wb.create_sheet(name)
    ws["A1"] = title
    ws["A1"].font = f_title
    ws["A2"] = DISCLAIMER
    ws["A2"].font = f_warn
    if sim:
        ws["A3"] = SIMBANNER
        ws["A3"].font = Font(name=F, size=10, bold=True, color="FFFFFF")
        ws["A3"].fill = PatternFill("solid", fgColor="C00000")
        ws.merge_cells("A3:H3")
    ws.sheet_view.showGridLines = False
    return ws


def hdr(ws, row, values, col=1):
    for i, v in enumerate(values):
        c = ws.cell(row=row, column=col + i, value=v)
        c.font, c.fill, c.alignment, c.border = f_hdr, fill_hdr, Alignment(horizontal="center", vertical="center", wrap_text=True), box


def put(ws, ref, value, font=None, fmt=None, fill=None, bold=False):
    c = ws[ref]
    c.value = value
    c.font = font or (f_bold if bold else f_base)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    c.border = box
    return c


def sec(ws, row, text, ncols=8):
    for col in range(1, ncols + 1):
        ws.cell(row=row, column=col).fill = fill_sec
    ws.cell(row=row, column=1, value=text).font = f_bold


# =================================================================== COVER
ws = sheet("Cover", "Northern Kenya Agriculture & Resilience: Appraisal Model (model.xlsx)")
rows = [
    ("Purpose", "Single source of truth for the Appraisal Report, Implementation Plan, Dashboard and Quarterly Monitoring Report."),
    ("Status", "Portfolio case study. NOT an approved, funded or official World Bank / Government of Kenya project. No logos, officials or reference numbers."),
    ("Price basis", "Constant 2026 USD, millions unless stated."),
    ("Colour code", "Blue text = hard-coded input. Black = formula. Green = link to another sheet. Yellow fill = key assumption. Orange fill = SIMULATED data."),
    ("Data labels", "SOURCED (source id in research/sources.md, with URL and access date) / ASSUMPTION (rationale given) / SIMULATED (synthetic monitoring data)."),
    ("Verification", "Most sources could be read only as search-engine extracts (status V2/V3 in sources.md). Key parameters such as the Kenyan EOCK are unverified ASSUMPTIONS."),
    ("Sheets", "Assumptions | Budget | Disbursement | Costs and Benefits | Results | Sensitivity | Gantt | Risk Register | Results Framework | Monitoring Data | Dashboard"),
]
for i, (k, v) in enumerate(rows):
    put(ws, f"A{5+i}", k, bold=True)
    put(ws, f"B{5+i}", v)
    ws[f"B{5+i}"].alignment = Alignment(wrap_text=True, vertical="top")
ws.column_dimensions["A"].width = 16
ws.column_dimensions["B"].width = 120

# =================================================================== ASSUMPTIONS
A = sheet("Assumptions", "Assumptions (all model inputs)")
P = {}      # key -> absolute ref (scalar)
PO = {}     # (key,opt) -> absolute ref
PV = {}     # (key,opt) -> (row) vectors in D..H
PP = {}     # key -> row  profiles in D..H
r = 4
sec(A, r, "1. General, economic, irrigation, crop, livestock, sensitivity and financing inputs (value in column D; vectors run D-G)", 10)
r += 1
hdr(A, r, ["ID", "Parameter", "Unit", "Value", "(vector Y2/Q2)", "(Q3)", "(Q4)", "", "Label", "Source id / rationale"])
r += 1
KEY = {"rate", "ha_scheme", "irr_yield", "irr_price", "liv_inc", "crop_adopt", "func"}
for pid, key, name, unit, val, lab, why, url in GENERAL:
    put(A, f"A{r}", pid)
    put(A, f"B{r}", name)
    put(A, f"C{r}", unit)
    fmt = PCT if unit == "%" else (INT if unit in ("year", "years", "year no.", "ha", "USD/ha", "USD/t", "USD/yr", "USD/ha/yr") else "0.00")
    if isinstance(val, list):
        for j, v in enumerate(val):
            col = L(4 + j)
            put(A, f"{col}{r}", v, font=f_in, fmt=fmt)
        P[key] = f"Assumptions!$D${r}:${L(3+len(val))}${r}"
    else:
        put(A, f"D{r}", val, font=f_in, fmt=fmt, fill=fill_key if key in KEY else None)
        P[key] = f"Assumptions!$D${r}"
    put(A, f"I{r}", lab)
    put(A, f"J{r}", why + (f" URL: {url} (accessed 2026-12-20)" if url else ""))
    r += 1
# derived irrigation margin (formula)
put(A, f"A{r}", "I12")
put(A, f"B{r}", "Incremental net margin per irrigated ha (derived)")
put(A, f"C{r}", "USD/ha/yr")
put(A, f"D{r}", f"=({P['irr_yield']}*{P['irr_price']}-{P['irr_cost']})*{P['irr_ci']}-{P['irr_without']}", fmt=INT, fill=fill_key)
put(A, f"I{r}", "FORMULA")
put(A, f"J{r}", "(yield x price - cost per season) x cropping intensity - without-project margin")
P["irr_margin"] = f"Assumptions!$D${r}"
r += 2

sec(A, r, "2. Option-specific inputs (columns D = Option A, E = Option B, F = Option C)", 8)
r += 1
hdr(A, r, ["ID", "Parameter", "Unit", "Option A", "Option B", "Option C", "", "", "Label", "Source / rationale"])
r += 1
for pid, key, name, unit, vals, lab, why in OPTION:
    put(A, f"A{r}", pid)
    put(A, f"B{r}", name)
    put(A, f"C{r}", unit)
    fmt = PCT if unit == "%" else (INT if unit in ("number", "USD/yr") else USD)
    for j, o in enumerate(OPTS):
        col = L(4 + j)
        put(A, f"{col}{r}", vals[o], font=f_in, fmt=fmt, fill=fill_key if key == "func" else None)
        PO[(key, o)] = f"Assumptions!${col}${r}"
    put(A, f"I{r}", lab)
    put(A, f"J{r}", why)
    r += 1
put(A, f"B{r}", "Total budget (check: A and B must equal 50.00, C = Phase 1 only)", bold=True)
for j, o in enumerate(OPTS):
    col = L(4 + j)
    put(A, f"{col}{r}", "=" + "+".join(PO[(k, o)] for k, _ in COMPONENTS), fmt=USD, bold=True, fill=fill_tot)
    PO[("total", o)] = f"Assumptions!${col}${r}"
r += 2

sec(A, r, "3. Phasing inputs (columns D-H = project years 1-5)", 8)
r += 1
hdr(A, r, ["ID", "Parameter", "Option", "Y1", "Y2", "Y3", "Y4", "Y5"])
r += 1
for pid, key, name, unit, vals, lab in VECTORS:
    for o in OPTS:
        put(A, f"A{r}", pid)
        put(A, f"B{r}", f"{name} [{lab}]")
        put(A, f"C{r}", o)
        for j, v in enumerate(vals[o]):
            put(A, f"{L(4+j)}{r}", v, font=f_in, fmt=INT)
        PV[(key, o)] = r
        r += 1
for pid, key, name, vals in PROFILES:
    put(A, f"A{r}", pid)
    put(A, f"B{r}", name + " [ASSUMPTION: typical works and service delivery profile]")
    put(A, f"C{r}", "all")
    for j, v in enumerate(vals):
        put(A, f"{L(4+j)}{r}", v, font=f_in, fmt=PCT)
    put(A, f"I{r}", f"=SUM(D{r}:H{r})", fmt=PCT)
    put(A, f"J{r}", f'=IF(ABS(I{r}-1)<0.0001,"OK: profile sums to 100%","CHECK")')
    PP[key] = r
    r += 1
for col, w in zip("ABCDEFGHIJ", [6, 50, 11, 10, 10, 10, 8, 8, 24, 75]):
    A.column_dimensions[col].width = w
for row in A.iter_rows(min_row=5, min_col=10, max_col=10):
    row[0].alignment = Alignment(wrap_text=True, vertical="top")
A.freeze_panes = "C6"


def vec(key, o, t_cell):
    """INDEX into a Y1..Y5 vector on Assumptions for year in t_cell (1-based)."""
    rr = PV[(key, o)]
    return f"INDEX(Assumptions!$D${rr}:$H${rr},{t_cell})"


# =================================================================== BUDGET
B = sheet("Budget", "Budget by component and year (financial costs, USD m, constant 2026 prices)")
BR = {}  # (opt, comp) -> row ; (opt,'total'), (opt,'base')
r = 4
for o in OPTS:
    label = OPT_NAMES[o] + ("  (SEPARATE REALLOCATION SCENARIO)" if o == "B" else "") + ("  (Phase 1 only, USD 25m)" if o == "C" else "")
    sec(B, r, label, 9)
    r += 1
    hdr(B, r, ["Component", "Total (input)", "", "Y1", "Y2", "Y3", "Y4", "Y5", "Sum Y1-Y5"])
    yrow = r
    r += 1
    first = r
    for key, cname in COMPONENTS:
        put(B, f"A{r}", cname)
        put(B, f"B{r}", "=" + PO[(key, o)], font=f_link, fmt=USD)
        for t in range(1, 6):
            col = L(3 + t)
            tc = str(t)
            if key == "b_crop":
                rr = PV[("crop_hh", o)]
                f = f"=IF(SUM(Assumptions!$D${rr}:$H${rr})=0,0,$B{r}*{vec('crop_hh', o, tc)}/SUM(Assumptions!$D${rr}:$H${rr}))"
            elif key == "b_liv":
                rr = PV[("liv_hh", o)]
                f = f"=IF(SUM(Assumptions!$D${rr}:$H${rr})=0,0,$B{r}*{vec('liv_hh', o, tc)}/SUM(Assumptions!$D${rr}:$H${rr}))"
            else:
                prof = {"b_irr": "p_irr", "b_cap": "p_cap", "b_pm": "p_pm", "b_cont": "p_cont"}[key]
                f = f"=$B{r}*Assumptions!{col}${PP[prof]}"
            put(B, f"{col}{r}", f, fmt=USD)
        put(B, f"I{r}", f"=SUM(D{r}:H{r})", fmt=USD)
        BR[(o, key)] = r
        r += 1
    put(B, f"A{r}", "Total", bold=True, fill=fill_tot)
    for col in "BDEFGHI":
        put(B, f"{col}{r}", f"=SUM({col}{first}:{col}{r-1})", fmt=USD, bold=True, fill=fill_tot)
    BR[(o, "total")] = r
    r += 1
    put(B, f"A{r}", "Base cost excl. contingencies")
    for col in "BDEFGHI":
        put(B, f"{col}{r}", f"={col}{r-1}-{col}{BR[(o,'b_cont')]}", fmt=USD)
    BR[(o, "base")] = r
    r += 1
    put(B, f"A{r}", "Check: phased total equals input total")
    put(B, f"B{r}", f'=IF(ABS(I{BR[(o,"total")]}-B{BR[(o,"total")]})<0.000001,"OK","ERROR")')
    if o in ("A", "B"):
        put(B, f"D{r}", "Check: total = USD 50.00m")
        put(B, f"H{r}", f'=IF(ABS(B{BR[(o,"total")]}-50)<0.000001,"OK","ERROR")')
    BR[(o, "check")] = r
    r += 1
    for key, cname in COMPONENTS:
        put(B, f"A{r}", f"  share: {cname}")
        put(B, f"B{r}", f"=IF($B${BR[(o,'total')]}=0,0,B{BR[(o,key)]}/$B${BR[(o,'total')]})", fmt=PCT)
        BR[(o, "sh_" + key)] = r
        r += 1
    r += 1

sec(B, r, "Reallocation scenario: Option B (redesign) vs Option A (concept note), USD m", 9)
r += 1
hdr(B, r, ["Component", "Concept note (A)", "Redesign (B)", "Change", "Change %"])
r += 1
first = r
for key, cname in COMPONENTS + [("total", "Total")]:
    put(B, f"A{r}", cname, bold=(key == "total"))
    put(B, f"B{r}", f"=B{BR[('A',key)]}", fmt=USD)
    put(B, f"C{r}", f"=B{BR[('B',key)]}", fmt=USD)
    put(B, f"D{r}", f"=C{r}-B{r}", fmt=USD)
    put(B, f"E{r}", f'=IF(B{r}=0,"new",D{r}/B{r})', fmt=PCT)
    BR[("re", key)] = r
    r += 1
r += 1
sec(B, r, "Unit-cost tests (concept note vs redesign)", 9)
r += 1
hdr(B, r, ["Metric", "Option A", "Option B", "Option C", "Benchmark / comment"])
r += 1
UT = {}
def utrow(name, fa, fb, fc, fmt, note, key):
    global r
    put(B, f"A{r}", name)
    for col, f in zip("BCD", (fa, fb, fc)):
        put(B, f"{col}{r}", f, fmt=fmt)
    put(B, f"E{r}", note)
    UT[key] = r
    r += 1
def s(key, o): return f"SUM(Assumptions!$D${PV[(key,o)]}:$H${PV[(key,o)]})"
utrow("Crop budget per supported household (USD)", *[f"=Assumptions!{PO[('b_crop',o)].split('!')[1]}*1000000/{s('crop_hh',o)}" for o in OPTS], INT,
      "Concept about 2,000. Typical seasonal input packages are a few hundred USD (ASSUMPTION, unverified)", "crop_per_hh")
utrow("Irrigation cost per hectare developed (USD/ha)", *[f"={PO[('b_irr',o)]}*1000000/(({s('new',o)}+{s('rehab',o)})*{P['ha_scheme']})" for o in OPTS], INT,
      "AICD 2008: about 1,000 new / 1,900 rehab per ha in 2008 USD (S30). ASAL premium applies", "irr_per_ha")
utrow("Irrigated area developed (ha)", *[f"=({s('new',o)}+{s('rehab',o)})*{P['ha_scheme']}" for o in OPTS], INT, "Depends on unverified 150 ha/scheme", "irr_ha")
utrow("Capacity cost per person trained (USD)", *[f"={PO[('b_cap',o)]}*1000000/({PO[('farm_trainees',o)]}+{PO[('staff_trainees',o)]})" for o in OPTS], INT,
      "Concept 750. Farmer field schools are typically USD 100-200 per farmer (ASSUMPTION)", "cap_per_tr")
utrow("Project management share of total", *[f"={PO[('b_pm',o)]}/{PO[('total',o)]}" for o in OPTS], PCT,
      "Concept 10%. Insecure, remote multi-county projects often need 12-15% (ASSUMPTION)", "pm_share")
utrow("Livestock budget per pastoral HH (USD)", *[f"=IF({s('liv_hh',o)}=0,0,{PO[('b_liv',o)]}*1000000/{s('liv_hh',o)})" for o in OPTS], INT,
      "Concept note: no livestock component despite pastoralist objective", "liv_per_hh")
utrow("Total direct beneficiary HH (crop + pastoral)", *[f"={s('crop_hh',o)}+{s('liv_hh',o)}" for o in OPTS], INT, "Excludes irrigation members counted in crop HH", "benef")
utrow("Project cost per direct beneficiary HH (USD)", *[f"={PO[('total',o)]}*1000000/({s('crop_hh',o)}+{s('liv_hh',o)})" for o in OPTS], INT, "", "cost_per_benef")
B.column_dimensions["A"].width = 46
for col in "BCDEFGHI":
    B.column_dimensions[col].width = 13
B.column_dimensions["E"].width = 14

# =================================================================== DISBURSEMENT
D = sheet("Disbursement", "Disbursement schedule (USD m): planned")
DR = {}
r = 4
sec(D, r, "Annual planned disbursement by option", 10)
r += 1
hdr(D, r, ["Option", "Y1", "Y2", "Y3", "Y4", "Y5", "Total"])
put(D, f"H{r}", "Calendar")
r += 1
for o in OPTS:
    put(D, f"A{r}", OPT_NAMES[o])
    for t in range(1, 6):
        col = L(1 + t)
        put(D, f"{col}{r}", f"=Budget!{L(3+t)}{BR[(o,'total')]}", font=f_link, fmt=USD)
    put(D, f"G{r}", f"=SUM(B{r}:F{r})", fmt=USD)
    DR[(o, "annual")] = r
    r += 1
    put(D, f"A{r}", "  cumulative")
    for t in range(1, 6):
        col = L(1 + t)
        put(D, f"{col}{r}", f"=SUM($B{r-1}:{col}{r-1})", fmt=USD)
    DR[(o, "cum")] = r
    r += 1
    put(D, f"A{r}", "  cumulative % of total")
    for t in range(1, 6):
        col = L(1 + t)
        put(D, f"{col}{r}", f"=IF($G{r-2}=0,0,{col}{r-1}/$G{r-2})", fmt=PCT)
    DR[(o, "cumpct")] = r
    r += 1
put(D, f"A{r}", "Calendar year")
for t in range(1, 6):
    put(D, f"{L(1+t)}{r}", f"={P['start_year']}+{t-1}", fmt="0")
DR["cal"] = r
r += 2
sec(D, r, "Counterpart (GoK and counties, in-kind, OUTSIDE the USD 50m): ASSUMPTION", 10)
r += 1
for o in OPTS:
    put(D, f"A{r}", f"Counterpart {o} (USD m, spread evenly Y1-Y5)")
    for t in range(1, 6):
        put(D, f"{L(1+t)}{r}", f"={PO[('counterpart',o)]}/5", fmt=USD)
    put(D, f"G{r}", f"=SUM(B{r}:F{r})", fmt=USD)
    DR[(o, "cp")] = r
    r += 1
r += 1
sec(D, r, "Quarterly plan, Option B, years 1-2 (basis for monitoring). Weights from Assumptions B02", 12)
r += 1
qcols = [f"Q{q}" for q in range(1, 9)]
hdr(D, r, ["Component"] + qcols + ["Y1+Y2"])
r += 1
QW = P["qw"]  # range D:G
first = r
for key, cname in COMPONENTS:
    put(D, f"A{r}", cname)
    for q in range(1, 9):
        yr = (q - 1) // 4 + 1
        qi = (q - 1) % 4 + 1
        put(D, f"{L(1+q)}{r}", f"=Budget!{L(3+yr)}{BR[('B',key)]}*INDEX({QW},{qi})", fmt=USD3)
    put(D, f"J{r}", f"=SUM(B{r}:I{r})", fmt=USD3)
    DR[("q", key)] = r
    r += 1
put(D, f"A{r}", "Total planned", bold=True, fill=fill_tot)
for c in range(2, 11):
    put(D, f"{L(c)}{r}", f"=SUM({L(c)}{first}:{L(c)}{r-1})", fmt=USD3, bold=True, fill=fill_tot)
DR[("q", "total")] = r
r += 2
put(D, f"A{r}", "KES equivalent of USD 50m (bn)")
put(D, f"B{r}", f"=G{DR[('B','annual')]}*{P['fx']}/1000", fmt="0.00")
DR["kes"] = r
D.column_dimensions["A"].width = 52
for c in range(2, 12):
    D.column_dimensions[L(c)].width = 11
ch = LineChart()
ch.title = "Cumulative planned disbursement (USD m)"
ch.y_axis.title = "USD m"
ch.x_axis.title = "Project year"
for o in OPTS:
    ref = Reference(D, min_col=2, max_col=6, min_row=DR[(o, "cum")])
    ch.add_data(ref, from_rows=True, titles_from_data=False)
for i, o in enumerate(OPTS):
    ch.series[i].tx = None
from openpyxl.chart.series import SeriesLabel
for i, o in enumerate(OPTS):
    ch.series[i].tx = SeriesLabel(v=f"Option {o}")
ch.roundedCorners = False
ch.legend.overlay = False
ch.x_axis.delete = False
ch.y_axis.delete = False
ch.height, ch.width = 7, 14
D.add_chart(ch, "L4")

# =================================================================== COSTS AND BENEFITS
C = sheet("Costs and Benefits", "Economic costs and benefits, with-project vs no-project (USD m, constant 2026 prices)")
T = 20
YC = {t: L(3 + t) for t in range(1, T + 1)}   # D..W
put(C, "A4", "Project year", bold=True)
put(C, "A5", "Calendar year", bold=True)
for t in range(1, T + 1):
    put(C, f"{YC[t]}4", t, font=f_in, fmt="0", fill=fill_sec)
    put(C, f"{YC[t]}5", f"={P['start_year']}+{YC[t]}4-1", fmt="0", fill=fill_sec)
put(C, "B4", "Unit")
put(C, "C4", "PV / total")
YR = "$4"  # row with t
CR = {}
r = 7


def rowf(name, unit, fn, key, fmt=USD3, bold=False, total="sum"):
    """fn(t_col_letter) -> formula string for that year cell."""
    global r
    put(C, f"A{r}", name, bold=bold)
    put(C, f"B{r}", unit)
    for t in range(1, T + 1):
        col = YC[t]
        put(C, f"{col}{r}", fn(col), fmt=fmt, bold=bold)
    if total == "sum":
        put(C, f"C{r}", f"=SUM(D{r}:W{r})", fmt=fmt, bold=bold)
    CR[key] = r
    r += 1
    return r - 1


for o in OPTS:
    sec(C, r, OPT_NAMES[o], 23)
    r += 1
    put(C, f"A{r}", "A. COSTS (financial, then converted to economic)", bold=True)
    r += 1
    t_ = lambda col: f"{col}{YR}"
    base_r, cont_r = BR[(o, "base")], BR[(o, "b_cont")]
    rowf("Investment: base cost + physical contingency", "USD m",
         lambda col: f"=IF({t_(col)}<=5,INDEX(Budget!$D${base_r}:$H${base_r},{t_(col)})+{P['phys_cont']}*INDEX(Budget!$D${cont_r}:$H${cont_r},{t_(col)}),0)",
         (o, "inv"))
    rowf("Counterpart in-kind (GoK/counties)", "USD m",
         lambda col: f"=IF({t_(col)}<=5,{PO[('counterpart',o)]}/5,0)", (o, "cp"))
    rowf("Irrigation capex of schemes completed in year", "USD m",
         lambda col: f"=IF({t_(col)}<=5,{vec('new',o,t_(col))}*{P['cost_new']}+{vec('rehab',o,t_(col))}*{P['cost_rehab']},0)", (o, "capex"))
    cap_r = CR[(o, "capex")]
    rowf("Irrigation O&M (on schemes completed in earlier years)", "USD m",
         lambda col: f"={P['om_irr']}*(SUM($D${cap_r}:{col}{cap_r})-{col}{cap_r})", (o, "om_irr"))
    rowf("Livestock infrastructure O&M (post-project)", "USD m",
         lambda col: f"=IF({t_(col)}>5,{P['liv_om']}*{PO[('b_liv',o)]},0)", (o, "om_liv"))
    rowf("Post-project recurrent services (extension, CAHWs)", "USD m",
         lambda col: f"=IF({t_(col)}>5,{PO[('recurrent',o)]},0)", (o, "recur"))
    rowf("Pump and equipment replacement", "USD m",
         lambda col: f"=IF({t_(col)}={P['repl_year']},{P['repl_share']}*SUM($D${cap_r}:$W${cap_r}),0)", (o, "repl"))
    a, b_ = CR[(o, "om_irr")], CR[(o, "repl")]
    rowf("Subtotal recurrent & replacement (financial)", "USD m", lambda col: f"=SUM({col}{a}:{col}{b_})", (o, "rec_tot"))
    i_, c_, rt = CR[(o, "inv")], CR[(o, "cp")], CR[(o, "rec_tot")]
    rowf("TOTAL ECONOMIC COSTS (x SCF)", "USD m", lambda col: f"={P['scf']}*({col}{i_}+{col}{c_}+{col}{rt})", (o, "cost"), bold=True)
    put(C, f"A{r}", "B. BENEFITS (incremental, with-project minus without-project)", bold=True)
    r += 1
    coh = []
    for y in range(1, 6):
        rowf(f"  Irrigation cohort completed Y{y}", "USD m",
             lambda col, y=y: f"=({vec('new',o,str(y))}+{vec('rehab',o,str(y))})*{P['ha_scheme']}*{P['irr_margin']}*{PO[('func',o)]}"
                              f"*IF({t_(col)}-{y}<1,0,INDEX({P['ramp']},MIN({t_(col)}-{y},4)))/1000000", (o, f"ic{y}"))
        coh.append(CR[(o, f"ic{y}")])
    rowf("Irrigation benefits", "USD m", lambda col: f"=SUM({col}{coh[0]}:{col}{coh[-1]})", (o, "b_irr"), bold=True)
    coh = []
    for y in range(1, 6):
        rowf(f"  Crop cohort supported Y{y}", "USD m",
             lambda col, y=y: f"={vec('crop_hh',o,str(y))}*{PO[('crop_inc',o)]}*{P['crop_adopt']}"
                              f"*IF({t_(col)}-{y}<1,0,IF({t_(col)}-{y}=1,{P['crop_ramp1']},1))"
                              f"*IF({t_(col)}>5,(1-{P['crop_decay']})^({t_(col)}-5),1)/1000000", (o, f"cc{y}"))
        coh.append(CR[(o, f"cc{y}")])
    rowf("Crop productivity benefits", "USD m", lambda col: f"=SUM({col}{coh[0]}:{col}{coh[-1]})", (o, "b_crop"), bold=True)
    coh = []
    for y in range(1, 6):
        rowf(f"  Pastoral cohort supported Y{y}", "USD m",
             lambda col, y=y: f"={vec('liv_hh',o,str(y))}*{P['liv_inc']}*{P['liv_adopt']}"
                              f"*IF({t_(col)}-{y}<1,0,IF({t_(col)}-{y}=1,{P['crop_ramp1']},1))"
                              f"*IF({t_(col)}>5,(1-{P['liv_decay']})^({t_(col)}-5),1)/1000000", (o, f"lc{y}"))
        coh.append(CR[(o, f"lc{y}")])
    rowf("Livestock benefits", "USD m", lambda col: f"=SUM({col}{coh[0]}:{col}{coh[-1]})", (o, "b_liv"), bold=True)
    rowf("Residual value of irrigation works", "USD m",
         lambda col: f"=IF({t_(col)}={P['horizon']},{P['residual']}*SUM($D${cap_r}:$W${cap_r}),0)", (o, "b_res"))
    x1, x2, x3, x4 = CR[(o, "b_irr")], CR[(o, "b_crop")], CR[(o, "b_liv")], CR[(o, "b_res")]
    rowf("TOTAL ECONOMIC BENEFITS", "USD m", lambda col: f"={col}{x1}+{col}{x2}+{col}{x3}+{col}{x4}", (o, "ben"), bold=True)
    bb, cc = CR[(o, "ben")], CR[(o, "cost")]
    rowf("NET BENEFITS (with-project minus no-project)", "USD m", lambda col: f"={col}{bb}-{col}{cc}", (o, "net"), bold=True)
    put(C, f"A{r}", "C. No-project vs with-project income of target households (illustrative scale; does not enter NPV)", bold=True)
    r += 1
    hh_tot = f"({s('crop_hh',o)}+{s('liv_hh',o)})"
    rowf("No-project case: baseline net income of target HH", "USD m",
         lambda col: f"={hh_tot}*{P['base_inc']}/1000000", (o, "wo"))
    w_ = CR[(o, "wo")]
    rowf("With-project net income (baseline + incremental, excl. residual)", "USD m",
         lambda col: f"={col}{w_}+{col}{x1}+{col}{x2}+{col}{x3}", (o, "with"))
    wi = CR[(o, "with")]
    rowf("Change vs no-project (%)", "%", lambda col: f"=IF({col}{w_}=0,0,{col}{wi}/{col}{w_}-1)", (o, "chg"), fmt=PCT, total=None)
    r += 1

sec(C, r, "D. Beneficiary-level financial analysis: irrigated hectare (Option B parameters)", 23)
r += 1
fa = [
    ("Gross revenue per season (USD/ha)", f"={P['irr_yield']}*{P['irr_price']}", "fa_rev"),
    ("Production cost per season (USD/ha)", f"={P['irr_cost']}", "fa_cost"),
    ("Net margin per season (USD/ha)", "=D{fa_rev}-D{fa_cost}", "fa_net"),
    ("Annual net margin at cropping intensity (USD/ha)", f"=D{{fa_net}}*{P['irr_ci']}", "fa_ann"),
    ("O&M fee needed for full cost recovery (USD/ha/yr)", f"={P['om_irr']}*{P['cost_new']}*1000000/{P['ha_scheme']}", "fa_om"),
    ("Annual margin after full O&M fee (USD/ha)", "=D{fa_ann}-D{fa_om}", "fa_after"),
    ("O&M fee as % of annual margin", "=D{fa_om}/D{fa_ann}", "fa_ompct"),
    ("Farmer co-payment for crop package, 30% of grant (USD/HH)", f"=0.3*{PO[('b_crop','B')]}*1000000/{s('crop_hh','B')}", "fa_cop"),
    ("Payback of co-payment (years) at adopted benefit", f"=D{{fa_cop}}/{PO[('crop_inc','B')]}", "fa_pb"),
]
for name, f, key in fa:
    put(C, f"A{r}", name)
    CR[key] = r
    ff = f.format(**{k: CR.get(k, 0) for k in ["fa_rev", "fa_cost", "fa_net", "fa_ann", "fa_om", "fa_after", "fa_cop"]})
    put(C, f"D{r}", ff, fmt=PCT if "%" in name else (USD if "years" in name else INT))
    r += 1
put(C, f"A{r}", "Note: the 30% co-payment for Option B crop packages is an ASSUMPTION of the redesign.")
C.column_dimensions["A"].width = 58
C.column_dimensions["B"].width = 7
C.column_dimensions["C"].width = 10
for t in range(1, T + 1):
    C.column_dimensions[YC[t]].width = 8.5
C.freeze_panes = "D6"

# =================================================================== RESULTS
R = sheet("Results", "Economic results: NPV, EIRR, BCR (all live formulas)")
RR = {}
r = 4
hdr(R, r, ["Option", "PV benefits @base rate", "PV costs @base rate", "ENPV @base rate", "EIRR", "BCR", "ENPV @ low rate", "BCR @ low rate",
           "Switching: benefit change for NPV=0", "Switching: cost change for NPV=0", "Extra annual benefit Y6-20 needed for NPV=0 (USD m)", "Rank by ENPV"])
r += 1
put(R, "N4", "Base rate")
put(R, "O4", "=" + P["rate"], font=f_link, fmt=PCT)
put(R, "N5", "Low rate")
put(R, "O5", "=" + P["rate_low"], font=f_link, fmt=PCT)
rate, low = "$O$4", "$O$5"
first = r
for o in OPTS:
    bb, cc, nn = CR[(o, "ben")], CR[(o, "cost")], CR[(o, "net")]
    rg = lambda row: f"'Costs and Benefits'!$D${row}:$W${row}"
    put(R, f"A{r}", OPT_NAMES[o])
    put(R, f"B{r}", f"=NPV({rate},{rg(bb)})", fmt=USD)
    put(R, f"C{r}", f"=NPV({rate},{rg(cc)})", fmt=USD)
    put(R, f"D{r}", f"=B{r}-C{r}", fmt=USD, bold=True)
    put(R, f"E{r}", f'=IF(SUM({rg(nn)})<=0,"< 0%",IFERROR(IRR({rg(nn)},0.05),"n/a"))', fmt=PCT, bold=True)
    put(R, f"F{r}", f"=IF(C{r}=0,0,B{r}/C{r})", fmt="0.00", bold=True)
    put(R, f"G{r}", f"=NPV({low},{rg(bb)})-NPV({low},{rg(cc)})", fmt=USD)
    put(R, f"H{r}", f"=NPV({low},{rg(bb)})/NPV({low},{rg(cc)})", fmt="0.00")
    put(R, f"I{r}", f"=-D{r}/B{r}", fmt=PCT)
    put(R, f"J{r}", f"=D{r}/C{r}", fmt=PCT)
    put(R, f"K{r}", f"=MAX(0,-D{r})/((1-(1+{rate})^-15)/{rate}/(1+{rate})^5)", fmt=USD)
    RR[o] = r
    r += 1
put(R, f"A{r}", "Do-nothing (no-project counterfactual: zero incremental costs and benefits)")
for col in "BCDG":
    put(R, f"{col}{r}", 0, fmt=USD)
put(R, f"E{r}", "n/a")
put(R, f"F{r}", "n/a")
RR["DN"] = r
r += 1
for o in OPTS:
    put(R, f"L{RR[o]}", f"=RANK(D{RR[o]},$D${first}:$D${r-1})", fmt="0")
put(R, f"L{RR['DN']}", f"=RANK(D{RR['DN']},$D${first}:$D${r-1})", fmt="0")
r += 1
put(R, f"A{r}", "Decision rule: ENPV >= 0 and EIRR >= base rate at the base case. Switching values below 20% signal high risk.", bold=True)
r += 1
put(R, f"A{r}", "Best option by ENPV (incl. do-nothing):")
put(R, f"B{r}", f"=INDEX($A${first}:$A${RR['DN']},MATCH(MAX($D${first}:$D${RR['DN']}),$D${first}:$D${RR['DN']},0))")
RR["best"] = r
r += 1
put(R, f"A{r}", "Option B passes economic test at base rate?")
put(R, f"B{r}", f'=IF(AND(D{RR["B"]}>=0,E{RR["B"]}>={rate}),"YES","NO")', bold=True)
RR["passB"] = r
r += 1
put(R, f"A{r}", "Option B passes at low rate?")
put(R, f"B{r}", f'=IF(G{RR["B"]}>=0,"YES","NO")', bold=True)
RR["passBlow"] = r
r += 1
put(R, f"A{r}", "Option A passes economic test at base rate?")
put(R, f"B{r}", f'=IF(AND(D{RR["A"]}>=0,E{RR["A"]}>={rate}),"YES","NO")', bold=True)
RR["passA"] = r
r += 2
# benefit composition
sec(R, r, "Composition of PV benefits and costs at base rate (USD m)", 12)
r += 1
hdr(R, r, ["Option", "Irrigation", "Crop", "Livestock", "Residual", "Investment+counterpart (econ.)", "Recurrent+replacement (econ.)"])
r += 1
for o in OPTS:
    rg = lambda key: f"'Costs and Benefits'!$D${CR[(o,key)]}:$W${CR[(o,key)]}"
    put(R, f"A{r}", f"Option {o}")
    for col, key in zip("BCDE", ["b_irr", "b_crop", "b_liv", "b_res"]):
        put(R, f"{col}{r}", f"=NPV({rate},{rg(key)})", fmt=USD)
    put(R, f"F{r}", f"={P['scf']}*(NPV({rate},{rg('inv')})+NPV({rate},{rg('cp')}))", fmt=USD)
    put(R, f"G{r}", f"={P['scf']}*NPV({rate},{rg('rec_tot')})", fmt=USD)
    RR[("comp", o)] = r
    r += 1
r += 1
# component-level indicative BCR (option B): attribution of direct costs
sec(R, r, "Indicative component BCR, Option B (direct component cost only; overheads excluded)", 12)
r += 1
hdr(R, r, ["Component", "PV benefits", "PV direct econ. cost", "BCR"])
r += 1
def pv_budget(key, o="B"):
    rowb = BR[(o, key)]
    return f"{P['scf']}*NPV({rate},Budget!$D${rowb}:$H${rowb})"
crow = RR[("comp", "B")]
comp_lines = [
    ("Irrigation (incl. O&M, replacement, residual)", f"=B{crow}+E{crow}",
     f"={pv_budget('b_irr')}+{P['scf']}*NPV({rate},'Costs and Benefits'!$D${CR[('B','om_irr')]}:$W${CR[('B','om_irr')]})+{P['scf']}*NPV({rate},'Costs and Benefits'!$D${CR[('B','repl')]}:$W${CR[('B','repl')]})", "cb_irr"),
    ("Crop productivity", f"=C{crow}", f"={pv_budget('b_crop')}", "cb_crop"),
    ("Memo: Option A crop packages (concept note)", f"=C{RR[('comp','A')]}", f"={pv_budget('b_crop','A')}", "cb_cropA"),
    ("Memo: Option A irrigation (incl. O&M, replacement, residual)", f"=B{RR[('comp','A')]}+E{RR[('comp','A')]}",
     f"={pv_budget('b_irr','A')}+{P['scf']}*NPV({rate},'Costs and Benefits'!$D${CR[('A','om_irr')]}:$W${CR[('A','om_irr')]})+{P['scf']}*NPV({rate},'Costs and Benefits'!$D${CR[('A','repl')]}:$W${CR[('A','repl')]})", "cb_irrA"),
    ("Livestock (incl. O&M)", f"=D{crow}",
     f"={pv_budget('b_liv')}+{P['scf']}*NPV({rate},'Costs and Benefits'!$D${CR[('B','om_liv')]}:$W${CR[('B','om_liv')]})", "cb_liv"),
]
for name, fb, fc, key in comp_lines:
    put(R, f"A{r}", name)
    put(R, f"B{r}", fb, fmt=USD)
    put(R, f"C{r}", fc, fmt=USD)
    put(R, f"D{r}", f"=B{r}/C{r}", fmt="0.00")
    RR[key] = r
    r += 1
r += 1
# debt service
sec(R, r, "Affordability: indicative debt service if Option B (USD 50m) is financed by a credit on blend-type terms", 34)
r += 1
put(R, f"A{r}", "Year")
for t in range(1, 31):
    put(R, f"{L(1+t)}{r}", t, fmt="0", fill=fill_sec)
yrow = r
r += 1
dis = DR[("B", "annual")]
put(R, f"A{r}", "Disbursement")
for t in range(1, 31):
    put(R, f"{L(1+t)}{r}", f"=IF({L(1+t)}${yrow}<=5,INDEX(Disbursement!$B${dis}:$F${dis},{L(1+t)}${yrow}),0)", fmt=USD)
drow = r
r += 1
put(R, f"A{r}", "Principal repayment")
for t in range(1, 31):
    put(R, f"{L(1+t)}{r}", f"=IF(AND({L(1+t)}${yrow}>{P['grace']},{L(1+t)}${yrow}<={P['maturity']}),SUM($B${drow}:$AE${drow})/({P['maturity']}-{P['grace']}),0)", fmt=USD)
prow = r
r += 1
put(R, f"A{r}", "Closing balance")
for t in range(1, 31):
    col = L(1 + t)
    prev = f"{L(t)}{r}" if t > 1 else "0"
    put(R, f"{col}{r}", f"=MAX(0,{prev}+{col}{drow}-{col}{prow})", fmt=USD)
brow = r
r += 1
put(R, f"A{r}", "Interest + charges (on opening + half of disbursement)")
for t in range(1, 31):
    col = L(1 + t)
    prev = f"{L(t)}{brow}" if t > 1 else "0"
    put(R, f"{col}{r}", f"={P['int_rate']}*({prev}+{col}{drow}/2)", fmt=USD3)
irow = r
r += 1
put(R, f"A{r}", "Total debt service")
for t in range(1, 31):
    col = L(1 + t)
    put(R, f"{col}{r}", f"={col}{prow}+{col}{irow}", fmt=USD3)
dsrow = r
r += 2
aff = [
    ("Peak annual debt service (USD m)", f"=MAX(B{dsrow}:AE{dsrow})", USD, "peak_ds"),
    ("Peak annual debt service (KES bn, base FX)", f"=B{{peak_ds}}*{P['fx']}/1000", "0.00", "peak_kes"),
    ("Peak annual debt service (KES bn, after FX stress)", f"=B{{peak_kes}}*(1+{P['fx_shock']})", "0.00", "peak_kes_fx"),
    ("Total interest and charges (USD m)", f"=SUM(B{irow}:AE{irow})", USD, "tot_int"),
    ("PV of debt service at base rate (USD m)", f"=NPV({rate},B{dsrow}:AE{dsrow})", USD, "pv_ds"),
    ("PV of disbursements at base rate (USD m)", f"=NPV({rate},B{drow}:AE{drow})", USD, "pv_dis"),
    ("Indicative grant element", "=1-B{pv_ds}/B{pv_dis}", PCT, "grant_el"),
    ("Post-project annual recurrent cost to GoK/counties, Option B, year 6 (USD m)",
     f"='Costs and Benefits'!I{CR[('B','rec_tot')]}", USD, "recur_y6"),
]
for name, f, fmt, key in aff:
    put(R, f"A{r}", name)
    RR[key] = r
    put(R, f"B{r}", f.format(**{k: RR.get(k, 0) for k in ["peak_ds", "peak_kes", "pv_ds", "pv_dis"]}), fmt=fmt, bold=True)
    r += 1
put(R, f"A{r}", "Interest rate is an ASSUMPTION (D03). Maturity and grace are from an unverified extract of the IDA21 terms (S15). Kenya's DSA rating is HIGH risk of debt distress (S17).")
R.column_dimensions["A"].width = 60
for c in range(2, 32):
    R.column_dimensions[L(c)].width = 12

# =================================================================== SENSITIVITY
S = sheet("Sensitivity", "Sensitivity and scenario analysis (live formulas; every scenario recomputes the full 20-year stream)")
SR = {}
put(S, "A4", "Scenario parameters: cost factor, benefit factor, delay (years), drought (1 = severe drought in year S03), discount rate")
r = 6
scen = [
    ("Base case", "1", "1", "0", "0", P["rate"]),
    ("Costs +20%", f"1+{P['cost_up']}", "1", "0", "0", P["rate"]),
    ("Benefits -20%", "1", f"1-{P['ben_down']}", "0", "0", P["rate"]),
    ("1-year delay", "1", "1", "1", "0", P["rate"]),
    ("2-year delay", "1", "1", "2", "0", P["rate"]),
    ("Severe drought year", "1", "1", "0", "1", P["rate"]),
    ("Combined downside (costs +20%, benefits -20%, 1-yr delay, drought)", f"1+{P['cost_up']}", f"1-{P['ben_down']}", "1", "1", P["rate"]),
    ("Low discount rate", "1", "1", "0", "0", P["rate_low"]),
    ("High discount rate", "1", "1", "0", "0", P["rate_high"]),
]
for t in range(1, T + 1):
    put(S, f"{L(9+t)}5", t, fmt="0", fill=fill_sec)
put(S, "I5", "Year ->")
for o in OPTS:
    sec(S, r, OPT_NAMES[o], 29)
    r += 1
    hdr(S, r, ["Scenario", "Cost factor", "Benefit factor", "Delay (yrs)", "Drought", "Discount rate", "ENPV", "EIRR", "BCR"])
    SR[(o, "hdr")] = r
    r += 1
    for name, cf, bf, d, dr, rt in scen:
        put(S, f"A{r}", name)
        put(S, f"B{r}", "=" + cf, fmt="0.00")
        put(S, f"C{r}", "=" + bf, fmt="0.00")
        put(S, f"D{r}", "=" + d, fmt="0")
        put(S, f"E{r}", "=" + dr, fmt="0")
        put(S, f"F{r}", "=" + rt, font=f_link, fmt=PCT)
        rb, rc, rn = r, r + 1, r + 2   # 3 rows: benefits, costs, net
        put(S, f"I{rb}", "benefits")
        put(S, f"I{rc}", "costs")
        put(S, f"I{rn}", "net")
        for t in range(1, T + 1):
            col = L(9 + t)
            tt = f"{col}$5"
            def sh(key):
                rowk = CR[(o, key)]
                return f"IF({tt}-$D{rb}<1,0,INDEX('Costs and Benefits'!$D${rowk}:$W${rowk},{tt}-$D{rb}))"
            drought = lambda loss: f"(1-$E{rb}*({tt}={P['dr_year']})*{P[loss]})"
            put(S, f"{col}{rb}", f"=$C{rb}*({sh('b_irr')}*{drought('dr_irr')}+{sh('b_crop')}*{drought('dr_crop')}+{sh('b_liv')}*{drought('dr_liv')}"
                                  f"+INDEX('Costs and Benefits'!$D${CR[(o,'b_res')]}:$W${CR[(o,'b_res')]},{tt}))", fmt=USD3)
            inv = CR[(o, "inv")]
            cp = CR[(o, "cp")]
            put(S, f"{col}{rc}", f"=$B{rb}*{P['scf']}*(INDEX('Costs and Benefits'!$D${inv}:$W${inv},{tt})+INDEX('Costs and Benefits'!$D${cp}:$W${cp},{tt})"
                                  f"+{sh('rec_tot')}+IF(AND({tt}>5,{tt}<=5+$D{rb}),{PO[('b_pm',o)]}/5,0))", fmt=USD3)
            put(S, f"{col}{rn}", f"={col}{rb}-{col}{rc}", fmt=USD3)
        rg = lambda row: f"$J{row}:$AC{row}"
        put(S, f"G{r}", f"=NPV($F{rb},{rg(rb)})-NPV($F{rb},{rg(rc)})", fmt=USD, bold=True)
        put(S, f"H{r}", f'=IF(SUM({rg(rn)})<=0,"< 0%",IFERROR(IRR({rg(rn)},0.05),"n/a"))', fmt=PCT, bold=True)
        SR[(o, name)] = r
        r += 3
    r += 1
# BCR column: put in column AE (after the year grid) to avoid clashing with labels
for o in OPTS:
    put(S, f"AE{SR[(o,'hdr')]}", "BCR", font=f_hdr, fill=fill_hdr)
    for name, *_ in scen:
        rr = SR[(o, name)]
        put(S, f"AE{rr}", f"=NPV($F{rr},$J{rr}:$AC{rr})/NPV($F{rr},$J{rr+1}:$AC{rr+1})", fmt="0.00", bold=True)
# summary table
r += 1
sec(S, r, "Summary: ENPV (USD m) by scenario and option", 29)
r += 1
hdr(S, r, ["Scenario", "Option A ENPV", "Option B ENPV", "Option C ENPV", "Option A EIRR", "Option B EIRR", "Option C EIRR", "Option B BCR"])
r += 1
SR["sum_first"] = r
for name, *_ in scen:
    put(S, f"A{r}", name)
    for j, o in enumerate(OPTS):
        put(S, f"{L(2+j)}{r}", f"=G{SR[(o,name)]}", fmt=USD)
        put(S, f"{L(5+j)}{r}", f"=H{SR[(o,name)]}", fmt=PCT)
    put(S, f"H{r}", f"=AE{SR[('B',name)]}", fmt="0.00")
    SR[("sum", name)] = r
    r += 1
r += 1
sec(S, r, "Switching values (base rate; change in the variable that brings ENPV to zero)", 29)
r += 1
hdr(S, r, ["Variable", "Option A", "Option B", "Option C", "Interpretation"])
r += 1
sv = [
    ("PV of benefits", "I", "negative = benefits can fall by this much; positive = benefits must rise by this much", "sv_ben"),
    ("PV of costs", "J", "positive = costs can rise by this much; negative = costs must fall by this much", "sv_cost"),
]
for name, col, interp, key in sv:
    put(S, f"A{r}", name)
    for j, o in enumerate(OPTS):
        put(S, f"{L(2+j)}{r}", f"=Results!{col}{RR[o]}", font=f_link, fmt=PCT)
    put(S, f"E{r}", interp)
    SR[key] = r
    r += 1
put(S, f"A{r}", "Irrigated net margin per ha needed for ENPV = 0 (Option B, USD/ha/yr)")
crow = RR[("comp", "B")]
put(S, f"C{r}", f"={P['irr_margin']}*(1-Results!D{RR['B']}/Results!B{crow})", fmt=INT)
put(S, f"E{r}", "compare base margin (Assumptions I12)")
SR["sv_margin"] = r
r += 1
put(S, f"A{r}", "Pastoral benefit per adopting HH needed for ENPV = 0 (Option B, USD/yr)")
put(S, f"C{r}", f"={P['liv_inc']}*(1-Results!D{RR['B']}/Results!D{crow})", fmt=INT)
put(S, f"E{r}", "compare base value (Assumptions L01)")
SR["sv_liv"] = r
S.column_dimensions["A"].width = 60
for c in range(2, 9):
    S.column_dimensions[L(c)].width = 12
for c in range(10, 30):
    S.column_dimensions[L(c)].width = 8
S.column_dimensions["I"].width = 9
S.freeze_panes = "B6"

# =================================================================== GANTT
G = sheet("Gantt", "Five-year implementation schedule (Option B). Bars are formula-driven from Start/Duration inputs")
gantt = [
    ("0", "Stage gate 0: effectiveness, PCU staffed, ESMF/SEP/LMP adopted", 1, 2, "PCU / National Treasury", True),
    ("1", "Baseline survey and M&E system", 1, 3, "PCU M&E", False),
    ("1", "Security and conflict-sensitivity assessment (all counties)", 1, 2, "PCU Security / Counties", False),
    ("1", "Duplication mapping with DRIVE, FLLoCA, NAVCDP and HSNP", 1, 2, "PCU / State Depts", False),
    ("2", "Irrigation: feasibility, designs, ESIAs (batch 1)", 1, 4, "Irrigation Engineer", False),
    ("2", "Irrigation: land/water-rights agreements, FPIC (batch 1)", 2, 4, "Social Specialist / Counties", False),
    ("2", "Irrigation works batch 1 (5 schemes)", 4, 5, "Contractors / County Irrigation", False),
    ("2", "Irrigation: feasibility and designs (batch 2)", 4, 4, "Irrigation Engineer", False),
    ("2", "Irrigation works batch 2 (7 schemes)", 8, 5, "Contractors", False),
    ("2", "Irrigation works batch 3 (6 schemes)", 12, 5, "Contractors", False),
    ("2", "WUA formation, O&M plans, fee systems", 3, 16, "County Irrigation / WUAs", False),
    ("1", "Crop: targeting and registration (HSNP registry link)", 2, 2, "County Agriculture", False),
    ("1", "Crop: matching-grant rounds (4 seasons)", 3, 14, "County Agriculture / PCU", False),
    ("3", "Livestock: vaccination campaigns and CAHW network", 2, 17, "County Veterinary", False),
    ("3", "Livestock: fodder banks and water points", 4, 12, "County Livestock", False),
    ("3", "Livestock: market linkage and holding grounds", 6, 12, "County Livestock / Traders", False),
    ("4", "Farmer field schools (20,000 farmers)", 3, 16, "County Extension", False),
    ("4", "Staff and CAHW training (800)", 2, 14, "PCU / Training institutes", False),
    ("5", "Stage gate 1: mid-term review", 10, 1, "PCU / Financier", True),
    ("5", "Third-party monitoring (quarterly)", 3, 18, "TPM agent", False),
    ("5", "Stage gate 2: scale-up decision for batch 3 and counties", 11, 1, "Steering Committee", True),
    ("5", "Impact survey and completion report", 18, 3, "PCU M&E", False),
    ("5", "Stage gate 3: closing, O&M handover to counties", 20, 1, "Counties / PCU", True),
]
hdr(G, 5, ["Comp.", "Activity", "Start Q", "Duration (Q)", "End Q", "Responsible (role)"] + [f"Q{q}" for q in range(1, 21)])
for q in range(1, 21):
    put(G, f"{L(6+q)}4", f"={P['start_year']}+INT(({q}-1)/4)", fmt="0")
r = 6
for comp, act, st, du, who, gate in gantt:
    put(G, f"A{r}", comp)
    put(G, f"B{r}", act, bold=gate)
    put(G, f"C{r}", st, font=f_in, fmt="0")
    put(G, f"D{r}", du, font=f_in, fmt="0")
    put(G, f"E{r}", f"=C{r}+D{r}-1", fmt="0")
    put(G, f"F{r}", who)
    for q in range(1, 21):
        c = put(G, f"{L(6+q)}{r}", f"=IF(AND({q}>=$C{r},{q}<=$E{r}),1,0)", fmt=';;;')
    r += 1
G_last = r - 1
rng = f"G6:Z{G_last}"
G.conditional_formatting.add(rng, FormulaRule(formula=['AND(G6=1,LEFT($B6,10)="Stage gate")'], fill=PatternFill("solid", fgColor="C00000")))
G.conditional_formatting.add(rng, FormulaRule(formula=["G6=1"], fill=PatternFill("solid", fgColor="2F5597")))
G.column_dimensions["B"].width = 58
G.column_dimensions["F"].width = 26
for q in range(1, 21):
    G.column_dimensions[L(6 + q)].width = 4.2
G.freeze_panes = "G6"
put(G, f"A{r+1}", "Components: 0 start-up, 1 crop, 2 irrigation, 3 livestock, 4 capacity, 5 management/M&E. Red bars = stage gates. Quarters are project quarters (Q1 = Jan-Mar 2027, hypothetical).")

# =================================================================== RISK REGISTER
K = sheet("Risk Register", "Risk register (likelihood and impact 1-5; score = L x I; inherent and residual)")
risks = [
    ("Security", "Insecurity and inter-communal conflict block site access and supervision (esp. border areas)", 4, 5, "Conflict-sensitivity assessment; third-party monitoring; site sequencing by security rating; security budget in PM", "PCU Security Adviser", 3, 4),
    ("Land", "Unclear communal land tenure delays scheme siting; elite capture of irrigated plots", 4, 4, "Community Land Act registration support; FPIC; land agreements before design approval (disbursement condition)", "Social Specialist / County Lands", 3, 3),
    ("Water conflict", "Upstream-downstream and pastoral-farmer conflict over river water and dry-season grazing", 4, 4, "Water allocation agreements via WRA permits; include pastoral water points and livestock corridors", "Irrigation Engineer / WRA liaison", 2, 3),
    ("Climate", "Severe drought or floods reduce yields and damage works", 4, 4, "Climate-proof designs; drought-tolerant varieties; contingency; crisis-response component (CERC)", "PCU Coordinator", 3, 3),
    ("Macro/FX", "KES depreciation raises KES debt service and local counterpart burden", 3, 3, "USD-denominated budget; KES-stress tested in affordability analysis; Treasury hedging policy", "National Treasury", 3, 2),
    ("Fiscal", "Counties do not fund O&M and recurrent costs after closure", 4, 4, "O&M plans and WUA fees; county budget commitment letters as stage-gate 2 condition", "County CECs Agriculture", 3, 3),
    ("Debt", "High risk of debt distress constrains new borrowing; project crowded out", 3, 4, "Phased financing; seek grant co-financing; prioritise highest-return components", "National Treasury", 2, 4),
    ("Duplication", "Overlap with DRIVE, FLLoCA, NAVCDP, HSNP in same counties", 4, 3, "Mapping at start-up; geographic and functional ring-fencing; joint steering", "PCU / State Depts", 2, 2),
    ("Procurement", "Few qualified contractors willing to work in remote, insecure areas; low bidder response", 4, 4, "Lot packaging; community-driven contracting for small works; pre-qualification; realistic estimates", "Procurement Specialist", 3, 3),
    ("Capacity", "County implementation capacity and staff turnover", 4, 3, "Embedded county coordinators; training; performance-based allocations", "PCU / Counties", 3, 2),
    ("E&S", "ESS7 obligations to pastoral communities not met; grievance backlog", 3, 4, "Pastoralist plan (ESS7-type); Grievance Redress Mechanism (GRM) with 30-day standard; SEP", "E&S Specialist", 2, 3),
    ("Fiduciary", "Leakage or elite capture in matching grants", 3, 4, "Digital payments; beneficiary registry; independent audits; spot checks", "Finance Manager", 2, 3),
    ("Political", "Election-cycle (2027) disruption and reprioritisation", 3, 3, "Cross-party county engagement; front-load non-contentious activities", "Steering Committee", 2, 3),
    ("Technical", "Scheme designs fail (sedimentation, pump failure, salinity)", 3, 4, "Independent design review; salinity testing; O&M training", "Irrigation Engineer", 2, 3),
    ("Market", "Price collapse after local production increase; poor market access", 3, 3, "Market linkage sub-component; crop diversification; storage", "Value Chain Specialist", 2, 2),
    ("Gender/inclusion", "Women and youth excluded from land and grants", 3, 3, "Targets (40% women), quotas in WUAs, gender-sensitive selection", "Social Specialist", 2, 2),
]
hdr(K, 5, ["ID", "Category", "Risk description", "Likelihood", "Impact", "Inherent score", "Inherent rating", "Mitigation", "Owner (role)",
           "Residual L", "Residual I", "Residual score", "Residual rating", "Rank helper"])
r = 6
for i, (cat, desc, li, im, mit, own, rl, ri) in enumerate(risks, 1):
    put(K, f"A{r}", f"R{i:02d}")
    put(K, f"B{r}", cat)
    put(K, f"C{r}", desc)
    put(K, f"D{r}", li, font=f_in)
    put(K, f"E{r}", im, font=f_in)
    put(K, f"F{r}", f"=D{r}*E{r}", fmt="0")
    put(K, f"G{r}", f'=IF(F{r}>=15,"High",IF(F{r}>=8,"Substantial",IF(F{r}>=4,"Moderate","Low")))')
    put(K, f"H{r}", mit)
    put(K, f"I{r}", own)
    put(K, f"J{r}", rl, font=f_in)
    put(K, f"K{r}", ri, font=f_in)
    put(K, f"L{r}", f"=J{r}*K{r}", fmt="0")
    put(K, f"M{r}", f'=IF(L{r}>=15,"High",IF(L{r}>=8,"Substantial",IF(L{r}>=4,"Moderate","Low")))')
    put(K, f"N{r}", f"=F{r}+L{r}/100-ROW()/100000", fmt="0.00000")
    for col in "CH":
        K[f"{col}{r}"].alignment = Alignment(wrap_text=True, vertical="top")
    r += 1
K_first, K_last = 6, r - 1
for col in "GM":
    rg = f"{col}{K_first}:{col}{K_last}"
    K.conditional_formatting.add(rg, CellIsRule(operator="equal", formula=['"High"'], fill=PatternFill("solid", fgColor="FF7C80")))
    K.conditional_formatting.add(rg, CellIsRule(operator="equal", formula=['"Substantial"'], fill=PatternFill("solid", fgColor="FFC000")))
    K.conditional_formatting.add(rg, CellIsRule(operator="equal", formula=['"Moderate"'], fill=PatternFill("solid", fgColor="FFFF99")))
for col, w in zip("ABCDEFGHIJKLMN", [5, 14, 55, 9, 8, 9, 12, 60, 24, 9, 9, 9, 12, 10]):
    K.column_dimensions[col].width = w
put(K, f"A{r+1}", "Rating thresholds: High >= 15, Substantial 8-14, Moderate 4-7, Low < 4. Scores are analyst judgements (ASSUMPTION).")

# =================================================================== RESULTS FRAMEWORK
RF = sheet("Results Framework", "Results framework (Option B): baselines and annual targets. Cumulative targets are formulas from phasing inputs")
hdr(RF, 5, ["Level", "Indicator", "Unit", "Baseline", "Baseline source", "Y1", "Y2", "Y3", "Y4", "Y5 (end target)", "Means of verification"])
def cum(key, o, t):
    rr = PV[(key, o)]
    return f"SUM(Assumptions!$D${rr}:{L(3+t)}${rr})"
ind = [
    ("PDO", "Pastoral and farming households with increased net income (>= 20% over baseline)", "% of beneficiaries", "0", "By definition",
     ["", "", "=0.3", "=0.45", "=0.55"], "Baseline/midline/endline household survey"),
    ("PDO", "Average yield of cereals on supported irrigated land", "t/ha/season", "TBD", "Baseline survey Q1-Q3 (rain-fed reference about 2.7 t/ha, unverified S29)",
     ["", "", "=0.8*" + P["irr_yield"], "=0.9*" + P["irr_yield"], "=" + P["irr_yield"]], "Crop-cut surveys"),
    ("PDO", "Households with acceptable Food Consumption Score", "% of beneficiary HH", "TBD", "Baseline survey (WFP FCS method)",
     ["", "", "Baseline +5 pp", "Baseline +8 pp", "Baseline +10 pp"], "Household survey"),
    ("PDO", "Annual livestock mortality in supported herds", "% of TLU", "TBD", "Baseline survey and county vet records",
     ["", "", "Baseline -2 pp", "Baseline -3 pp", "Baseline -4 pp"], "Herd survey"),
    ("PDO", "Direct beneficiary households (of which women-headed or women-registered >= 40%)", "HH (cumulative)", "0", "New project",
     [f"={cum('crop_hh','B',t)}+{cum('liv_hh','B',t)}" for t in range(1, 6)], "Beneficiary registry"),
    ("IR", "Area under functioning irrigation", "ha (cumulative)", "0", "New and rehabilitated schemes",
     [f"=({cum('new','B',t)}+{cum('rehab','B',t)})*{P['ha_scheme']}*{PO[('func','B')]}" for t in range(1, 6)], "Engineer certificates, WUA records"),
    ("IR", "Irrigation schemes completed (new + rehabilitated)", "number (cumulative)", "0", "",
     [f"={cum('new','B',t)}+{cum('rehab','B',t)}" for t in range(1, 6)], "Completion certificates"),
    ("IR", "WUAs registered with O&M plan and fee collection", "number (cumulative)", "0", "",
     [f"={cum('new','B',t)}+{cum('rehab','B',t)}" for t in range(1, 6)], "WUA registry"),
    ("IR", "Crop households receiving matching grants", "HH (cumulative)", "0", "",
     [f"={cum('crop_hh','B',t)}" for t in range(1, 6)], "Grant MIS"),
    ("IR", "Pastoral households receiving animal-health and fodder services", "HH (cumulative)", "0", "",
     [f"={cum('liv_hh','B',t)}" for t in range(1, 6)], "County vet MIS"),
    ("IR", "Farmers completing farmer field school", "number (cumulative)", "0", "",
     [f"={PO[('farm_trainees','B')]}*Assumptions!$D${PP['p_cap']}", f"={PO[('farm_trainees','B')]}*SUM(Assumptions!$D${PP['p_cap']}:E${PP['p_cap']})",
      f"={PO[('farm_trainees','B')]}*SUM(Assumptions!$D${PP['p_cap']}:F${PP['p_cap']})", f"={PO[('farm_trainees','B')]}*SUM(Assumptions!$D${PP['p_cap']}:G${PP['p_cap']})",
      f"={PO[('farm_trainees','B')]}"], "FFS registers"),
    ("IR", "Grievances resolved within 30 days", "%", "n/a", "", ["=0.9"] * 5, "GRM log"),
    ("IR", "County O&M budget commitment letters received", "number of counties", "0", "", ["", "=2", "=5", "=5", "=5"], "County budgets"),
]
r = 6
for lvl, name, unit, base, bsrc, tg, mov in ind:
    put(RF, f"A{r}", lvl)
    put(RF, f"B{r}", name)
    put(RF, f"C{r}", unit)
    put(RF, f"D{r}", base, font=f_in)
    put(RF, f"E{r}", bsrc)
    for j, v in enumerate(tg):
        fmt = PCT if unit.startswith("%") else ("0.0" if "t/ha" in unit else INT)
        put(RF, f"{L(6+j)}{r}", v if v else "-", fmt=fmt)
    put(RF, f"K{r}", mov)
    RF[f"B{r}"].alignment = Alignment(wrap_text=True, vertical="top")
    r += 1
put(RF, f"A{r+1}", "TBD = no verified baseline exists. Values set by the baseline survey (stage gate 0 condition). Outcome targets are ASSUMPTIONS to be re-based after the survey.")
for col, w in zip("ABCDEFGHIJK", [6, 55, 18, 9, 40, 9, 9, 13, 13, 13, 28]):
    RF.column_dimensions[col].width = w

# =================================================================== MONITORING DATA (SIMULATED)
M = sheet("Monitoring Data", "Monitoring data, Option B, to end of Quarter 6 (Apr-Jun 2028, hypothetical)", sim=True)
put(M, "A5", "Reporting quarter (project quarter no.)", bold=True)
put(M, "B5", 6, font=f_in, fill=fill_key)
MQ = "$B$5"
put(M, "C5", "Calendar label")
put(M, "D5", "Q6: Apr-Jun 2028 (SIMULATED)")
r = 7
sec(M, r, "1. Financial: planned (from Disbursement sheet) vs ACTUAL (SIMULATED), USD m", 10)
r += 1
hdr(M, r, ["Component", "Q1", "Q2", "Q3", "Q4", "Q5", "Q6", "Cum. to date", "Total budget"])
r += 1
put(M, f"A{r}", "PLANNED", bold=True)
r += 1
MR = {}
pf = r
for key, cname in COMPONENTS:
    put(M, f"A{r}", cname)
    for q in range(1, 7):
        put(M, f"{L(1+q)}{r}", f"=Disbursement!{L(1+q)}{DR[('q',key)]}", font=f_link, fmt=USD3)
    put(M, f"H{r}", f"=SUMPRODUCT(B{r}:G{r}*(COLUMN(B{r}:G{r})-1<={MQ}))", fmt=USD3)
    put(M, f"I{r}", f"=Budget!B{BR[('B',key)]}", font=f_link, fmt=USD)
    MR[("p", key)] = r
    r += 1
put(M, f"A{r}", "Total planned", bold=True, fill=fill_tot)
for c in range(2, 10):
    put(M, f"{L(c)}{r}", f"=SUM({L(c)}{pf}:{L(c)}{r-1})", fmt=USD3, bold=True, fill=fill_tot)
MR["p_tot"] = r
r += 2
put(M, f"A{r}", "ACTUAL (SIMULATED)", bold=True)
r += 1
# simulated performance factors -> actual values hard-coded as SIMULATED inputs
perf = {
    "b_crop": [0.20, 0.55, 0.80, 0.85, 0.70, 0.65],
    "b_irr":  [0.30, 0.45, 0.55, 0.60, 0.50, 0.40],
    "b_liv":  [0.40, 0.90, 1.05, 1.10, 1.05, 1.08],
    "b_cap":  [0.35, 0.80, 0.95, 0.95, 0.90, 0.92],
    "b_pm":   [0.85, 0.95, 1.00, 1.05, 1.02, 1.04],
    "b_cont": [0.00, 0.00, 0.00, 0.00, 0.10, 0.20],
}
# planned values are reproduced in python only to generate synthetic actuals (stored as inputs)
import params as PRM
optB = {k: vals["B"] for (_, k, _, _, vals, _, _) in PRM.OPTION}
prof = {k: v for (_, k, _, v) in PRM.PROFILES}
vecs = {k: vals["B"] for (_, k, _, _, vals, _) in PRM.VECTORS}
qw = [0.15, 0.25, 0.25, 0.35]
def planned_y(key, y):
    if key == "b_crop":
        return optB["b_crop"] * vecs["crop_hh"][y - 1] / sum(vecs["crop_hh"])
    if key == "b_liv":
        return optB["b_liv"] * vecs["liv_hh"][y - 1] / sum(vecs["liv_hh"])
    pk = {"b_irr": "p_irr", "b_cap": "p_cap", "b_pm": "p_pm", "b_cont": "p_cont"}[key]
    return optB[key] * prof[pk][y - 1]
af = r
for key, cname in COMPONENTS:
    put(M, f"A{r}", cname + " (SIMULATED)")
    for q in range(1, 7):
        y, qi = (q - 1) // 4 + 1, (q - 1) % 4
        val = round(planned_y(key, y) * qw[qi] * perf[key][q - 1], 3)
        put(M, f"{L(1+q)}{r}", val, font=f_in, fmt=USD3, fill=fill_sim)
    put(M, f"H{r}", f"=SUMPRODUCT(B{r}:G{r}*(COLUMN(B{r}:G{r})-1<={MQ}))", fmt=USD3)
    MR[("a", key)] = r
    r += 1
put(M, f"A{r}", "Total actual (SIMULATED)", bold=True, fill=fill_tot)
for c in range(2, 9):
    put(M, f"{L(c)}{r}", f"=SUM({L(c)}{af}:{L(c)}{r-1})", fmt=USD3, bold=True, fill=fill_tot)
MR["a_tot"] = r
r += 2
put(M, f"A{r}", "VARIANCE AND ABSORPTION (actual SIMULATED)", bold=True)
r += 1
hdr(M, r, ["Component", "Planned cum.", "Actual cum.", "Variance", "Absorption (actual/plan)", "Financial progress (actual/budget)", "Q6 plan", "Q6 actual", "Q6 absorption"])
r += 1
vf = r
for key, cname in COMPONENTS:
    put(M, f"A{r}", cname)
    put(M, f"B{r}", f"=H{MR[('p',key)]}", fmt=USD3)
    put(M, f"C{r}", f"=H{MR[('a',key)]}", fmt=USD3)
    put(M, f"D{r}", f"=C{r}-B{r}", fmt=USD3)
    put(M, f"E{r}", f"=IF(B{r}=0,0,C{r}/B{r})", fmt=PCT)
    put(M, f"F{r}", f"=IF(I{MR[('p',key)]}=0,0,C{r}/I{MR[('p',key)]})", fmt=PCT)
    put(M, f"G{r}", f"=INDEX(B{MR[('p',key)]}:G{MR[('p',key)]},{MQ})", fmt=USD3)
    put(M, f"H{r}", f"=INDEX(B{MR[('a',key)]}:G{MR[('a',key)]},{MQ})", fmt=USD3)
    put(M, f"I{r}", f"=IF(G{r}=0,0,H{r}/G{r})", fmt=PCT)
    MR[("v", key)] = r
    r += 1
put(M, f"A{r}", "Total", bold=True, fill=fill_tot)
for col in "BCDGH":
    put(M, f"{col}{r}", f"=SUM({col}{vf}:{col}{r-1})", fmt=USD3, bold=True, fill=fill_tot)
put(M, f"E{r}", f"=C{r}/B{r}", fmt=PCT, bold=True, fill=fill_tot)
put(M, f"F{r}", f"=C{r}/I{MR['p_tot']}", fmt=PCT, bold=True, fill=fill_tot)
put(M, f"I{r}", f"=H{r}/G{r}", fmt=PCT, bold=True, fill=fill_tot)
MR["v_tot"] = r
r += 2

sec(M, r, "2. Physical KPIs, cumulative to Q6: target (formula) vs ACTUAL (SIMULATED)", 10)
r += 1
hdr(M, r, ["KPI", "Unit", "End-of-project target", "Target to date", "Actual to date (SIMULATED)", "Achievement vs to-date target", "RAG", "Progress vs EOP target", "Weight (budget share)"])
r += 1
def cumq(key, quarters=6):
    """planned cumulative HH to Q6 = Y1 total + Y2*(Q5+Q6 weights)."""
    rr = PV[(key, "B")]
    return f"(Assumptions!$D${rr}+Assumptions!$E${rr}*SUM(INDEX({QW},1),INDEX({QW},2)))"
kpis = [
    ("Crop HH receiving matching grants", "HH", f"={s('crop_hh','B')}", f"={cumq('crop_hh')}", 4350, "b_crop"),
    ("Irrigation works progress (value certified / total works)", "%", "=1", f"=SUM(Disbursement!B{DR[('q','b_irr')]}:G{DR[('q','b_irr')]})/Budget!B{BR[('B','b_irr')]}", 0.105, "b_irr"),
    ("Pastoral HH receiving animal-health/fodder services", "HH", f"={s('liv_hh','B')}", f"={cumq('liv_hh')}", 10800, "b_liv"),
    ("Farmers completing FFS", "number", f"={PO[('farm_trainees','B')]}", f"={PO[('farm_trainees','B')]}*(Assumptions!$D${PP['p_cap']}+Assumptions!$E${PP['p_cap']}*0.4)", 3950, "b_cap"),
    ("Staff and CAHWs trained", "number", f"={PO[('staff_trainees','B')]}", f"={PO[('staff_trainees','B')]}*(Assumptions!$D${PP['p_cap']}+Assumptions!$E${PP['p_cap']}*0.4)", 205, None),
    ("Irrigation schemes with approved designs and ESIA", "number", f"={s('new','B')}+{s('rehab','B')}", "=10", 6, None),
    ("WUAs registered", "number", f"={s('new','B')}+{s('rehab','B')}", "=6", 3, None),
    ("Grievances resolved within 30 days", "%", "=0.9", "=0.9", 0.74, None),
    ("Women among registered beneficiaries", "%", "=0.4", "=0.4", 0.36, None),
    ("Baseline survey completed", "number", "=1", "=1", 1, None),
]
kf = r
for name, unit, eop, todate, act, wkey in kpis:
    fmt = PCT if unit == "%" else INT
    put(M, f"A{r}", name)
    put(M, f"B{r}", unit)
    put(M, f"C{r}", eop, fmt=fmt)
    put(M, f"D{r}", todate, fmt=fmt)
    put(M, f"E{r}", act, font=f_in, fmt=fmt, fill=fill_sim)
    put(M, f"F{r}", f"=IF(D{r}=0,0,E{r}/D{r})", fmt=PCT)
    put(M, f"G{r}", f'=IF(F{r}>=0.9,"Green",IF(F{r}>=0.7,"Amber","Red"))')
    put(M, f"H{r}", f"=IF(C{r}=0,0,E{r}/C{r})", fmt=PCT)
    if wkey:
        put(M, f"I{r}", f"=Budget!B{BR[('B','sh_'+wkey)]}/(Budget!B{BR[('B','sh_b_crop')]}+Budget!B{BR[('B','sh_b_irr')]}+Budget!B{BR[('B','sh_b_liv')]}+Budget!B{BR[('B','sh_b_cap')]})", fmt=PCT)
    MR[("k", name)] = r
    r += 1
kl = r - 1
M.conditional_formatting.add(f"G{kf}:G{kl}", CellIsRule(operator="equal", formula=['"Red"'], fill=PatternFill("solid", fgColor="FF7C80")))
M.conditional_formatting.add(f"G{kf}:G{kl}", CellIsRule(operator="equal", formula=['"Amber"'], fill=PatternFill("solid", fgColor="FFC000")))
M.conditional_formatting.add(f"G{kf}:G{kl}", CellIsRule(operator="equal", formula=['"Green"'], fill=PatternFill("solid", fgColor="92D050")))
put(M, f"A{r}", "Weighted physical progress vs end-of-project target (investment components)", bold=True)
put(M, f"H{r}", f"=SUMPRODUCT(H{kf}:H{kf+3},I{kf}:I{kf+3})", fmt=PCT, bold=True)
MR["phys"] = r
r += 1
put(M, f"A{r}", "Planned physical progress to date (same weights, to-date target / EOP target)", bold=True)
put(M, f"H{r}", f"=SUMPRODUCT(D{kf}:D{kf+3}/C{kf}:C{kf+3},I{kf}:I{kf+3})", fmt=PCT, bold=True)
MR["phys_plan"] = r
r += 1
put(M, f"A{r}", "Financial progress, investment components (actual / budget)", bold=True)
put(M, f"H{r}", f"=SUM(C{MR[('v','b_crop')]}:C{MR[('v','b_cap')]})/SUM(I{MR[('p','b_crop')]}:I{MR[('p','b_cap')]})", fmt=PCT, bold=True)
MR["fin_inv"] = r
r += 2

sec(M, r, "3. Procurement packages (status SIMULATED)", 10)
r += 1
hdr(M, r, ["Package", "Method", "Est. cost (USD m)", "Planned award (Q)", "Actual/forecast award (Q)", "Delay (quarters)", "Status (SIMULATED)", "Delay flag"])
r += 1
procs = [
    ("Irrigation works batch 1, lot 1 (Isiolo, Marsabit)", "Open national competitive", 1.6, 4, 5, "Awarded"),
    ("Irrigation works batch 1, lot 2 (Turkana, Mandera)", "Open national competitive", 1.4, 4, 7, "Re-tendered (no responsive bids; insecurity)"),
    ("Design & supervision consultant, batch 1-2", "QCBS", 0.9, 2, 3, "Contract signed"),
    ("Vaccines and cold-chain equipment", "Framework / RFQ", 0.8, 2, 2, "Delivered"),
    ("Fodder seed and storage kits", "RFQ", 0.4, 3, 4, "Delivered"),
    ("Matching-grant digital payment agent", "QCBS", 0.3, 3, 5, "Contract signed"),
    ("Third-party monitoring agent", "QCBS", 0.6, 3, 6, "Under evaluation"),
    ("Baseline survey firm", "CQS", 0.25, 1, 2, "Completed"),
    ("PCU vehicles (6)", "RFQ", 0.35, 1, 1, "Delivered"),
    ("Irrigation feasibility batch 2", "QCBS", 0.5, 5, 7, "Forecast"),
]
pf2 = r
for name, meth, cost, pl, ac, st in procs:
    put(M, f"A{r}", name)
    put(M, f"B{r}", meth)
    put(M, f"C{r}", cost, font=f_in, fmt=USD)
    put(M, f"D{r}", pl, font=f_in, fmt="0")
    put(M, f"E{r}", ac, font=f_in, fmt="0", fill=fill_sim)
    put(M, f"F{r}", f"=E{r}-D{r}", fmt="0")
    put(M, f"G{r}", st, fill=fill_sim)
    put(M, f"H{r}", f'=IF(F{r}>=2,"Red",IF(F{r}=1,"Amber","Green"))')
    r += 1
pl2 = r - 1
M.conditional_formatting.add(f"H{pf2}:H{pl2}", CellIsRule(operator="equal", formula=['"Red"'], fill=PatternFill("solid", fgColor="FF7C80")))
M.conditional_formatting.add(f"H{pf2}:H{pl2}", CellIsRule(operator="equal", formula=['"Amber"'], fill=PatternFill("solid", fgColor="FFC000")))
M.conditional_formatting.add(f"H{pf2}:H{pl2}", CellIsRule(operator="equal", formula=['"Green"'], fill=PatternFill("solid", fgColor="92D050")))
MR["proc"] = (pf2, pl2)
M.column_dimensions["A"].width = 60
for c in range(2, 10):
    M.column_dimensions[L(c)].width = 15

# =================================================================== DASHBOARD
DB = sheet("Dashboard", "Financial and physical performance dashboard, Option B (to Q6)", sim=True)
put(DB, "A5", "Indicator", bold=True, fill=fill_sec)
put(DB, "B5", "Value", bold=True, fill=fill_sec)
put(DB, "C5", "Note", bold=True, fill=fill_sec)
vt = MR["v_tot"]
tiles = [
    ("Reporting quarter", f"='Monitoring Data'!B5", "0", "Project quarter (hypothetical Apr-Jun 2028)", "q"),
    ("Planned disbursement to date (USD m)", f"='Monitoring Data'!B{vt}", USD, "From Disbursement plan", "plan"),
    ("Actual disbursement to date (USD m) [SIMULATED]", f"='Monitoring Data'!C{vt}", USD, "SIMULATED", "act"),
    ("Absorption rate (actual / planned to date) [SIMULATED]", f"='Monitoring Data'!E{vt}", PCT, "Green >= 90%, Amber >= 70%", "abs"),
    ("Absorption rate in reporting quarter [SIMULATED]", f"='Monitoring Data'!I{vt}", PCT, "", "absq"),
    ("Financial progress (actual / USD 50m) [SIMULATED]", f"='Monitoring Data'!F{vt}", PCT, "", "finp"),
    ("Weighted physical progress vs EOP targets [SIMULATED]", f"='Monitoring Data'!H{MR['phys']}", PCT, "Investment components", "phys"),
    ("Planned physical progress to date", f"='Monitoring Data'!H{MR['phys_plan']}", PCT, "", "physplan"),
    ("Financial progress, investment components [SIMULATED]", f"='Monitoring Data'!H{MR['fin_inv']}", PCT, "Compare with physical progress", "fininv"),
    ("Physical / financial progress ratio [SIMULATED]", "=B{phys}/B{fininv}", "0.00", ">1: outputs ahead of spend; <1: spend ahead of outputs", "ratio"),
    ("Time elapsed (share of 20 quarters)", "=B{q}/20", PCT, "", "time"),
    ("Procurement packages delayed >= 2 quarters [SIMULATED]", f"=COUNTIF('Monitoring Data'!H{MR['proc'][0]}:H{MR['proc'][1]},\"Red\")", "0", "of " + str(len(procs)), "procred"),
    ("KPIs Red / Amber / Green [SIMULATED]", f"=COUNTIF('Monitoring Data'!G{kf}:G{kl},\"Red\")&\" / \"&COUNTIF('Monitoring Data'!G{kf}:G{kl},\"Amber\")&\" / \"&COUNTIF('Monitoring Data'!G{kf}:G{kl},\"Green\")", None, "", "rag"),
    ("Overall absorption status [SIMULATED]", '=IF(B{abs}>=0.9,"Green",IF(B{abs}>=0.7,"Amber","Red"))', None, "", "abs_rag"),
    ("Appraised ENPV, Option B (USD m)", f"=Results!D{RR['B']}", USD, "Base case", "enpv"),
    ("Appraised EIRR, Option B", f"=Results!E{RR['B']}", PCT, "Hurdle = base discount rate", "eirr"),
]
DBR = {}
r = 6
for name, f, fmt, note, key in tiles:
    DBR[key] = r
    r += 1
r = 6
for name, f, fmt, note, key in tiles:
    put(DB, f"A{r}", name)
    put(DB, f"B{r}", f.format(**DBR), fmt=fmt, bold=True)
    put(DB, f"C{r}", note)
    r += 1
DB.conditional_formatting.add(f"B{DBR['abs_rag']}", CellIsRule(operator="equal", formula=['"Red"'], fill=PatternFill("solid", fgColor="FF7C80")))
DB.conditional_formatting.add(f"B{DBR['abs_rag']}", CellIsRule(operator="equal", formula=['"Amber"'], fill=PatternFill("solid", fgColor="FFC000")))
DB.conditional_formatting.add(f"B{DBR['abs_rag']}", CellIsRule(operator="equal", formula=['"Green"'], fill=PatternFill("solid", fgColor="92D050")))
r += 1
# chart data block: planned vs actual per quarter
put(DB, f"A{r}", "Chart data: quarterly planned vs actual (USD m) [actual SIMULATED]", bold=True)
r += 1
cd = r
hdr(DB, r, ["Quarter", "Planned", "Actual (SIMULATED)", "Cum. planned", "Cum. actual (SIMULATED)"])
r += 1
for q in range(1, 7):
    put(DB, f"A{r}", f"Q{q}")
    put(DB, f"B{r}", f"='Monitoring Data'!{L(1+q)}{MR['p_tot']}", fmt=USD3)
    put(DB, f"C{r}", f"='Monitoring Data'!{L(1+q)}{MR['a_tot']}", fmt=USD3)
    put(DB, f"D{r}", f"=SUM($B${cd+1}:B{r})", fmt=USD3)
    put(DB, f"E{r}", f"=SUM($C${cd+1}:C{r})", fmt=USD3)
    r += 1
cl = r - 1
r += 1
put(DB, f"A{r}", "Chart data: absorption by component to date [SIMULATED]", bold=True)
r += 1
ca = r
hdr(DB, r, ["Component", "Planned cum.", "Actual cum. (SIMULATED)", "Absorption"])
r += 1
for key, cname in COMPONENTS:
    put(DB, f"A{r}", cname)
    put(DB, f"B{r}", f"='Monitoring Data'!B{MR[('v',key)]}", fmt=USD3)
    put(DB, f"C{r}", f"='Monitoring Data'!C{MR[('v',key)]}", fmt=USD3)
    put(DB, f"D{r}", f"='Monitoring Data'!E{MR[('v',key)]}", fmt=PCT)
    r += 1
cal = r - 1
r += 1
put(DB, f"A{r}", "KPI status [SIMULATED]", bold=True)
r += 1
hdr(DB, r, ["KPI", "Target to date", "Actual (SIMULATED)", "Achievement", "RAG"])
r += 1
kd = r
for j, i in enumerate(range(kf, kl + 1)):
    kfmt = PCT if kpis[j][1] == "%" else INT
    put(DB, f"A{r}", f"='Monitoring Data'!A{i}")
    put(DB, f"B{r}", f"='Monitoring Data'!D{i}", fmt=kfmt)
    put(DB, f"C{r}", f"='Monitoring Data'!E{i}", fmt=kfmt)
    put(DB, f"D{r}", f"='Monitoring Data'!F{i}", fmt=PCT)
    put(DB, f"E{r}", f"='Monitoring Data'!G{i}")
    r += 1
DB.conditional_formatting.add(f"E{kd}:E{r-1}", CellIsRule(operator="equal", formula=['"Red"'], fill=PatternFill("solid", fgColor="FF7C80")))
DB.conditional_formatting.add(f"E{kd}:E{r-1}", CellIsRule(operator="equal", formula=['"Amber"'], fill=PatternFill("solid", fgColor="FFC000")))
DB.conditional_formatting.add(f"E{kd}:E{r-1}", CellIsRule(operator="equal", formula=['"Green"'], fill=PatternFill("solid", fgColor="92D050")))
r += 1
put(DB, f"A{r}", "Top 5 risks (by inherent score; live from Risk Register)", bold=True)
r += 1
hdr(DB, r, ["Risk", "Category", "Inherent score", "Residual rating", "Owner (role)"])
r += 1
for k in range(1, 6):
    m = f"MATCH(LARGE('Risk Register'!$N${K_first}:$N${K_last},{k}),'Risk Register'!$N${K_first}:$N${K_last},0)"
    put(DB, f"A{r}", f"=INDEX('Risk Register'!$C${K_first}:$C${K_last},{m})")
    put(DB, f"B{r}", f"=INDEX('Risk Register'!$B${K_first}:$B${K_last},{m})")
    put(DB, f"C{r}", f"=INDEX('Risk Register'!$F${K_first}:$F${K_last},{m})", fmt="0")
    put(DB, f"D{r}", f"=INDEX('Risk Register'!$M${K_first}:$M${K_last},{m})")
    put(DB, f"E{r}", f"=INDEX('Risk Register'!$I${K_first}:$I${K_last},{m})")
    DB[f"A{r}"].alignment = Alignment(wrap_text=True, vertical="top")
    r += 1
DB.column_dimensions["A"].width = 60
for c, w in zip("BCDE", [16, 22, 14, 24]):
    DB.column_dimensions[c].width = w

c1 = BarChart()
c1.type = "col"
c1.title = "Planned vs actual disbursement by quarter (USD m) - actuals SIMULATED"
c1.add_data(Reference(DB, min_col=2, max_col=3, min_row=cd, max_row=cl), titles_from_data=True)
c1.set_categories(Reference(DB, min_col=1, min_row=cd + 1, max_row=cl))
c2 = LineChart()
c2.title = "Cumulative planned vs actual (USD m) - actuals SIMULATED"
c2.add_data(Reference(DB, min_col=4, max_col=5, min_row=cd, max_row=cl), titles_from_data=True)
c2.set_categories(Reference(DB, min_col=1, min_row=cd + 1, max_row=cl))
c3 = BarChart()
c3.type = "bar"
c3.title = "Absorption by component to date - SIMULATED"
c3.add_data(Reference(DB, min_col=4, min_row=ca, max_row=cal), titles_from_data=True)
c3.set_categories(Reference(DB, min_col=1, min_row=ca + 1, max_row=cal))
for ch_, anchor in ((c1, "G5"), (c2, "G22"), (c3, "G39")):
    ch_.roundedCorners = False
    ch_.legend.overlay = False
    ch_.x_axis.delete = False
    ch_.y_axis.delete = False
    ch_.height, ch_.width = 8, 16
    DB.add_chart(ch_, anchor)

# sheet order per brief
order = ["Cover", "Assumptions", "Budget", "Disbursement", "Costs and Benefits", "Results", "Sensitivity", "Gantt", "Risk Register",
         "Results Framework", "Monitoring Data", "Dashboard"]
wb._sheets = [wb[n] for n in order]
for wsx in wb.worksheets:
    wsx.page_setup.orientation = "landscape"
    wsx.page_setup.paperSize = wsx.PAPERSIZE_A4
    wsx.sheet_properties.pageSetUpPr.fitToPage = True
    wsx.page_setup.fitToWidth = 1
    wsx.page_setup.fitToHeight = 1 if wsx.title in ("Dashboard", "Cover", "Gantt", "Risk Register", "Results Framework") else 0
    wsx.oddFooter.center.text = "Independent portfolio case study - not an approved or funded World Bank project - &A - page &P"
for wsx in wb.worksheets:
    for row in wsx.iter_rows():
        for c in row:
            if c.font is None or c.font.name != F:
                c.font = Font(name=F, size=c.font.size if c.font else 10, bold=c.font.bold if c.font else False,
                              color=c.font.color if c.font else None)
wb.save(OUT)

# export the cell map so downstream scripts read results by address, not by recomputation
import json
cellmap = {"RR": {str(k): v for k, v in RR.items()}, "SR": {str(k): v for k, v in SR.items()}, "BR": {str(k): v for k, v in BR.items()},
           "DR": {str(k): v for k, v in DR.items()}, "CR": {str(k): v for k, v in CR.items()}, "MR": {str(k): v for k, v in MR.items()},
           "DBR": DBR, "UT": UT, "kpi_rows": [kf, kl], "K_rows": [K_first, K_last], "P": P, "PO": {str(k): v for k, v in PO.items()},
           "PV": {str(k): v for k, v in PV.items()}, "PP": PP, "gantt_rows": [6, G_last], "scen": [x[0] for x in scen]}
with open(os.path.join(ROOT, "scripts", "cellmap.json"), "w") as fh:
    json.dump(cellmap, fh, indent=1)
print("saved", OUT)
