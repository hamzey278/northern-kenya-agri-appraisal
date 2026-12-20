"""Build the three Word documents. Every number comes from figures.json (extracted from model.xlsx)."""
import json, os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from fmt import usd, pct, num, ratio
import re
NUMLIKE = re.compile(r"^(USD |KES )?[<+\-]?\s?[\d,.]+\s?(%|m|bn)?( a year)?$")

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
F = json.load(open(os.path.join(ROOT, "scripts", "figures.json")))
IMG = os.path.join(ROOT, "docs", "img")
DISC = ("Independent portfolio case study. This is NOT an approved or funded World Bank project and has no endorsement from the "
        "World Bank or the Government of Kenya. No official logos, officials, approvals or reference numbers are used.")
NAVY = RGBColor(0x1F, 0x38, 0x64)
RED = RGBColor(0xC0, 0x00, 0x00)

R = F["results"]
A_, B_, C_ = R["A"], R["B"], R["C"]
P = F["P"]
PO = F["PO"]
po = lambda key, o: PO[str((key, o))]
COMPK = ["b_crop", "b_irr", "b_liv", "b_cap", "b_pm", "b_cont"]
COMPN = {"b_crop": "Crop productivity", "b_irr": "Small-scale irrigation", "b_liv": "Livestock and pastoral resilience",
         "b_cap": "Training and capacity building", "b_pm": "Project management, M&E, E&S and security", "b_cont": "Contingencies"}
YEARS = [str(int(y)) for y in F["disb"]["cal"]]


# ------------------------------------------------------------------ helpers
def new_doc(title, subtitle, doc_type, simulated=False):
    d = Document()
    st = d.styles["Normal"]
    st.font.name = "Calibri"
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
    st.font.size = Pt(10.5)
    st.paragraph_format.space_after = Pt(6)
    st.paragraph_format.line_spacing = 1.1
    for lvl, size in ((1, 15), (2, 12), (3, 11)):
        h = d.styles[f"Heading {lvl}"]
        h.font.name = "Calibri"
        h.font.size = Pt(size)
        h.font.color.rgb = NAVY
        h.font.bold = True
        h.paragraph_format.space_before = Pt(12 if lvl == 1 else 8)
        h.paragraph_format.space_after = Pt(4)
        h.paragraph_format.keep_with_next = True
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.2)
    sec.top_margin, sec.bottom_margin = Cm(2.0), Cm(2.0)
    # cover
    for _ in range(4):
        d.add_paragraph()
    p = d.add_paragraph()
    r = p.add_run(doc_type.upper())
    r.font.size, r.font.bold, r.font.color.rgb = Pt(11), True, RGBColor(0x2E, 0x75, 0xB6)
    p = d.add_paragraph()
    r = p.add_run(title)
    r.font.size, r.font.bold, r.font.color.rgb = Pt(24), True, NAVY
    p = d.add_paragraph()
    r = p.add_run(subtitle)
    r.font.size, r.font.color.rgb = Pt(13), RGBColor(0x40, 0x40, 0x40)
    d.add_paragraph()
    box = d.add_table(rows=1, cols=1)
    box.style = "Table Grid"
    c = box.cell(0, 0)
    shade(c, "FDECEA")
    c.paragraphs[0].add_run("STATUS: ").bold = True
    c.paragraphs[0].add_run(DISC)
    if simulated:
        p2 = c.add_paragraph()
        rr = p2.add_run("ALL MONITORING 'ACTUALS' IN THIS REPORT ARE SIMULATED for training purposes. They are not real observations.")
        rr.bold, rr.font.color.rgb = True, RED
    for run in c.paragraphs[0].runs:
        run.font.size = Pt(10)
    d.add_paragraph()
    meta = [("Counties covered", "Turkana, Marsabit, Isiolo, Wajir and Mandera (Kenya)"),
            ("Indicative envelope", "USD 50.0 million (hypothetical credit)"),
            ("Prepared by", "Portfolio author, Investment Officer case study"),
            ("Date / version", "December 2026 / v1.0"),
            ("Single source of figures", "model.xlsx (live-formula workbook in this repository)")]
    t = d.add_table(rows=0, cols=2)
    for k_, v_ in meta:
        row = t.add_row().cells
        row[0].text, row[1].text = k_, v_
        row[0].paragraphs[0].runs[0].bold = True
    set_widths(t, [5, 11.5])
    # footer
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = fp.add_run("Independent portfolio case study. Not an approved or funded World Bank project" +
                    (" | Monitoring actuals SIMULATED" if simulated else "") + " | Page ")
    fr.font.size = Pt(8)
    add_field(fp, "PAGE")
    d.add_page_break()
    return d


def add_field(par, code):
    r = par.add_run()
    r.font.size = Pt(8)
    f1 = OxmlElement("w:fldChar"); f1.set(qn("w:fldCharType"), "begin")
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = code
    f2 = OxmlElement("w:fldChar"); f2.set(qn("w:fldCharType"), "end")
    r._r.append(f1); r._r.append(it); r._r.append(f2)


def shade(cell, hexcol):
    tcPr = cell._tc.get_or_add_tcPr()
    s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear"); s.set(qn("w:color"), "auto"); s.set(qn("w:fill"), hexcol)
    tcPr.append(s)


def set_widths(t, cms):
    t.autofit = False
    tblW = t._tbl.tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW"); t._tbl.tblPr.append(tblW)
    tblW.set(qn("w:type"), "dxa"); tblW.set(qn("w:w"), str(int(sum(cms) * 567)))
    for i, w in enumerate(cms):
        if i < len(t.columns):
            t.columns[i].width = Cm(w)
    for row in t.rows:
        for i, w in enumerate(cms):
            if i < len(row.cells):
                row.cells[i].width = Cm(w)


def table(d, header, rows, widths=None, size=8.5, bold_last=False, caption=None, rag_col=None):
    if caption:
        cp = d.add_paragraph()
        rr = cp.add_run(caption)
        rr.bold, rr.font.size, rr.font.color.rgb = True, Pt(9), NAVY
        cp.paragraph_format.keep_with_next = True
        cp.paragraph_format.space_after = Pt(2)
    t = d.add_table(rows=1, cols=len(header))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(header):
        c = t.rows[0].cells[i]
        c.text = ""
        run = c.paragraphs[0].add_run(str(h))
        run.bold, run.font.size, run.font.color.rgb = True, Pt(size), RGBColor(0xFF, 0xFF, 0xFF)
        shade(c, "1F3864")
    for ri, rw in enumerate(rows):
        cells = t.add_row().cells
        for i, v in enumerate(rw):
            cells[i].text = ""
            run = cells[i].paragraphs[0].add_run(str(v))
            run.font.size = Pt(size)
            if bold_last and ri == len(rows) - 1:
                run.bold = True
            if i > 0 and isinstance(v, str) and NUMLIKE.match(v.strip()):
                cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
            if rag_col is not None and i == rag_col:
                shade(cells[i], {"Red": "FF7C80", "Amber": "FFC000", "Green": "92D050", "High": "FF7C80",
                                 "Substantial": "FFC000", "Moderate": "FFFF99", "Low": "C6EFCE"}.get(str(v), "FFFFFF"))
    # repeat header row
    trPr = t.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement("w:tblHeader"); th.set(qn("w:val"), "true"); trPr.append(th)
    if widths:
        set_widths(t, widths)
    d.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def fig(d, name, caption, width=15.5):
    d.add_picture(os.path.join(IMG, name), width=Cm(width))
    d.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = d.add_paragraph()
    r = p.add_run(caption)
    r.italic, r.font.size = True, Pt(8.5)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER


def para(d, text, bold_lead=None, size=None):
    p = d.add_paragraph()
    if bold_lead:
        p.add_run(bold_lead).bold = True
    r = p.add_run(text)
    if size:
        r.font.size = Pt(size)
    return p


def bullets(d, items):
    for it in items:
        p = d.add_paragraph(style="List Bullet")
        if isinstance(it, tuple):
            p.add_run(it[0]).bold = True
            p.add_run(it[1])
        else:
            p.add_run(it)


def callout(d, title, lines, fill="E8EEF7"):
    t = d.add_table(rows=1, cols=1)
    t.style = "Table Grid"
    c = t.cell(0, 0)
    shade(c, fill)
    r = c.paragraphs[0].add_run(title)
    r.bold, r.font.color.rgb = True, NAVY
    for ln in lines:
        p = c.add_paragraph()
        if isinstance(ln, tuple):
            p.add_run(ln[0]).bold = True
            p.add_run(ln[1])
        else:
            p.add_run(ln)
    d.add_paragraph()


def eirr(x):
    return pct(x) if not isinstance(x, str) else x


# =================================================================== APPRAISAL REPORT
def appraisal():
    d = new_doc("Project Appraisal Report",
                "Northern Kenya Smallholder Agriculture and Pastoral Resilience Project: appraisal of a USD 50 million concept",
                "Project Appraisal Report")
    rate = F["rate"]
    d.add_heading("Contents", 1)
    for s in ["1. Executive summary and recommendation", "2. Strategic alignment", "3. Needs and beneficiaries", "4. Review of the concept note",
              "5. Options analysis", "6. Technical appraisal", "7. Financial appraisal", "8. Economic appraisal", "9. Affordability and debt considerations",
              "10. Environmental and social appraisal", "11. Institutional readiness and procurement", "12. Risk matrix", "13. Sustainability",
              "14. Conditions and decision", "Annex A. Key assumptions and data labels", "Annex B. Sources and verification status",
              "Annex C. Option B economic cash flow and no-project comparison"]:
        d.add_paragraph(s).paragraph_format.space_after = Pt(1)
    para(d, "Data labelling convention used throughout: SOURCED = taken from a cited source (see Annex B and research/sources.md, with URL and "
            "access date of 20 December 2026); ASSUMPTION = analyst judgement with stated rationale; SIMULATED = synthetic data. "
            "All figures are drawn from model.xlsx. Amounts are in constant 2026 US dollars unless stated.", size=9)
    d.add_page_break()

    # 1 -------------------------------------------------------------
    d.add_heading("1. Executive summary and recommendation", 1)
    callout(d, "RECOMMENDATION: REDESIGN. Do not finance the concept as proposed.", [
        ("Decision: ", "The concept note (Option A) should not be financed. A redesigned project (Option B) should be prepared and re-appraised. "
                       "It should start as a phased first stage (Option C) once the conditions in Section 14 are met."),
        ("Why not finance as proposed: ", f"Option A has an economic NPV (ENPV) of {usd(A_['npv'])} at a {pct(rate,0)} discount rate, a benefit-cost ratio (BCR) of "
                                         f"{ratio(A_['bcr'])} and an economic internal rate of return (EIRR) below zero. It has no livestock component despite a pastoral objective. "
                                         "It has no contingency, O&M budget or outcome indicators."),
        ("Why not finance the redesign yet: ", f"Option B is much stronger but still falls short of the hurdle. Its ENPV is {usd(B_['npv'])}, its EIRR "
                                               f"{eirr(B_['eirr'])} and its BCR {ratio(B_['bcr'])} at {pct(rate,0)}. It turns positive at {pct(F['rate_low'],0)} "
                                               f"(ENPV {usd(B_['npv_low'])}). The verdict therefore depends on a discount rate and on irrigation and livestock parameters "
                                               "that could not be verified."),
        ("Why not reject: ", f"The need is acute and the redesign is close to viability. Its switching value on benefits is {pct(B_['sv_ben'])}. "
                             f"It would also need only {usd(B_['extra_ben'],2)} a year of additional benefits from years 6 to 20 to break even. Unquantified benefits "
                             "(food security, avoided humanitarian spending, reduced conflict) could plausibly be of that order, but this has not been demonstrated."),
    ])
    para(d, "This report appraises a hypothetical USD 50 million concept to raise agricultural productivity, incomes and resilience for smallholder "
            "farmers and pastoralists in five arid and semi-arid counties of northern Kenya. It tests the concept against Kenya's public investment "
            "management (PIM) rules and national and county plans. It also covers standard investment appraisal practice: options, technical, financial, economic, fiscal, "
            "environmental and social, institutional and risk analysis.")
    table(d, ["Indicator (base case, real terms)", "A: concept note", "B: redesign", "C: phased Phase 1", "Do-nothing"],
          [["Investment (USD m)", usd(F["budget"]["A"]["total"][0]), usd(F["budget"]["B"]["total"][0]), usd(F["budget"]["C"]["total"][0]), "-"],
           [f"PV benefits @ {pct(rate,0)}", usd(A_["pvb"]), usd(B_["pvb"]), usd(C_["pvb"]), "0"],
           [f"PV costs @ {pct(rate,0)}", usd(A_["pvc"]), usd(B_["pvc"]), usd(C_["pvc"]), "0"],
           [f"ENPV @ {pct(rate,0)}", usd(A_["npv"]), usd(B_["npv"]), usd(C_["npv"]), "0"],
           ["EIRR", eirr(A_["eirr"]), eirr(B_["eirr"]), eirr(C_["eirr"]), "n/a"],
           ["BCR", ratio(A_["bcr"]), ratio(B_["bcr"]), ratio(C_["bcr"]), "n/a"],
           [f"ENPV @ {pct(F['rate_low'],0)}", usd(A_["npv_low"]), usd(B_["npv_low"]), usd(C_["npv_low"]), "0"],
           ["Direct beneficiary households", num(F["unit"]["benef"][0]), num(F["unit"]["benef"][1]), num(F["unit"]["benef"][2]), "0"],
           ["Cost per beneficiary household (USD)", num(F["unit"]["cost_per_benef"][0]), num(F["unit"]["cost_per_benef"][1]), num(F["unit"]["cost_per_benef"][2]), "-"]],
          widths=[5.5, 2.8, 2.8, 2.8, 2.2], caption="Table 1. Headline appraisal results (source: model.xlsx, Results and Budget sheets)")
    para(d, "Key findings:", bold_lead=None).runs[0].bold = True
    bullets(d, [
        ("Design gap. ", "Pastoralism is the main livelihood in the target area, yet the concept finances no livestock activity. In the redesign, livestock "
                         f"is the best-performing component, with an indicative BCR of {ratio(F['comp_bcr']['cb_liv']['bcr'])} on direct costs."),
        ("Unit costs. ", f"About USD 2,000 per farmer buys a benefit stream worth about USD {ratio(F['comp_bcr']['cb_cropA']['bcr'])} per dollar of direct cost. "
                         f"New irrigation at an implied USD {num(F['unit']['irr_per_ha'][0])}/ha breaks even only if the irrigated net margin reaches about "
                         f"USD {num(F['sv']['margin'])}/ha a year. The assumed margin is USD {num(P['irr_margin'])}/ha."),
        ("Sustainability. ", "No O&M, recurrent-cost or counterpart provision. The redesign leaves counties with about "
                             f"{usd(F['aff']['recur_y6'],2)} a year of recurrent costs after closure. They must commit to these in advance."),
        ("Fiscal context. ", "Kenya is assessed at high risk of debt distress (IMF–World Bank DSA, October 2024; SOURCED, S17). Any borrowing should be limited to "
                             f"components that clear the hurdle. On the indicative terms used, peak debt service would be {usd(F['aff']['peak_ds'],2)} a year."),
        ("Evidence quality. ", "Most data could be checked only through search-engine extracts of primary documents (see Annex B). The official Kenyan "
                               "economic discount rate, county poverty rates and livestock numbers could not be verified. Confirming them is a condition of re-appraisal."),
    ])

    # 2 -------------------------------------------------------------
    d.add_heading("2. Strategic alignment", 1)
    d.add_heading("2.1 National policy", 2)
    para(d, "Kenya's Fourth Medium Term Plan (MTP IV, 2023–2027) implements Vision 2030 and is aligned to the Bottom-Up Economic Transformation Agenda (BETA). "
            "Agriculture is the first BETA core pillar, and the plan names livestock and crop value chains and food security as priorities (SOURCED, S6). "
            "A project that raises crop and livestock productivity in arid counties is consistent with these priorities. The concept note does not "
            "show which MTP IV programme or indicator it would contribute to. The redesign links each component to a named value chain (cereals and "
            "fodder under irrigation; small stock and cattle for pastoralists).")
    d.add_heading("2.2 County Integrated Development Plans (CIDPs 2023–2027)", 2)
    para(d, "Third-generation CIDPs exist for all five counties, and each has an agriculture, livestock and (in several cases) irrigation chapter: "
            "Turkana (S7), Marsabit (S8), Isiolo (S9), Wajir (S10) and Mandera (S11). Wajir's 2023 Fiscal Strategy Paper describes the CIDP as prioritising "
            "food security, ending drought emergencies and investment in agriculture and livestock (S10). Marsabit's Climate Change Action Plan lists "
            "climate-smart agriculture and flood-based irrigation (S8).")
    para(d, "Limitation: the CIDP programme matrices, budgets and flagship project lists were not read, so alignment is confirmed at sector "
            "level only. Before re-appraisal, each county should confirm that proposed schemes are in its CIDP or Annual Development Plan and are not already funded.",
         bold_lead="")
    d.add_heading("2.3 Kenya public investment management (PIM) rules", 2)
    para(d, "The Public Finance Management (Public Investment Management) Regulations, 2022 (Legal Notice No. 54 of 2022) set a project cycle from "
            "identification and concept note, through pre-feasibility and feasibility, to selection and budgeting, implementation, M&E and closure. Only appraised "
            "and approved projects uploaded to the Public Investment Management Information System (PIMIS) become pipeline projects. The National Treasury's PIM Unit "
            "acts as gatekeeper (SOURCED, S1–S3; extracts only). The monetary thresholds that decide which studies are required could not be found (S5).")
    table(d, ["PIM stage (Regulations 2022)", "Status of this proposal", "Required next step"],
          [["Concept note", "Exists but is deficient (Section 4)", "Revise to the redesign; resubmit"],
           ["Pre-feasibility study", "This appraisal serves as a desk pre-feasibility", "Confirm national parameters; options already compared"],
           ["Feasibility study", "Not done", "Scheme-level feasibility and ESIA for each irrigation site"],
           ["Appraisal and approval", "Not ready", "Re-appraise after conditions in Section 14"],
           ["PIMIS upload / budgeting", "Not eligible", "Only after approval"]],
          widths=[4.5, 5.5, 6.5], caption="Table 2. Position in the Kenyan PIM project cycle")
    d.add_heading("2.4 Financier framework and duplication", 2)
    para(d, "If the project were proposed for World Bank Investment Project Financing, it would be prepared under the Environmental and Social Framework "
            "(ESF, effective 1 October 2018; ten standards ESS1–ESS10; SOURCED, S12). Kenya was listed as an IDA blend country in FY2024 (S14). Its status for FY2027 "
            "was not confirmed. Several operations already work in the same counties:")
    table(d, ["Operation", "Relevance", "Overlap risk", "Status of evidence"],
          [["DRIVE (pastoral economies, regional)", "Livestock insurance, finance, markets in 21 ASAL counties incl. all five", "High (livestock)", "S19: V2/V3"],
           ["Hunger Safety Net Programme", "Cash transfers in Turkana, Marsabit, Mandera, Wajir", "Low; registry useful for targeting", "S20: V3"],
           ["FLLoCA", "County climate-resilience investments", "Medium (water, rangeland works)", "S21: existence only"],
           ["NAVCDP", "Agricultural value chains (county list unconfirmed)", "Unknown", "S22: V3; ID unresolved"],
           ["KCSAP (closed)", "Climate-smart agriculture precedent", "Lessons only", "S23: NV"]],
          widths=[4, 6.2, 3.3, 3], caption="Table 3. Duplication screen (to be confirmed with the State Departments for Agriculture and Livestock)")
    para(d, "The redesign treats DRIVE as complementary. This project would finance animal health, fodder and water, and DRIVE covers insurance and finance. "
            "Joint targeting would prevent double-financing the same households for the same service.")

    # 3 -------------------------------------------------------------
    d.add_heading("3. Needs and beneficiaries", 1)
    para(d, "The five counties are among the poorest in Kenya. The KNBS Kenya Poverty Report 2021 is the authoritative source, but it could not be opened. "
            "Extracts give conflicting figures for overall poverty: Turkana 77.7% or 82.7%, and Mandera 71.9% or 72.9%. Values for Marsabit (66.1%), Wajir (64.7%) and "
            "Isiolo (55.6%) were seen only in a secondary source (S26). These figures are used here only to show that poverty is very high (above half the population in "
            "every target county) and they do not enter the model. Food insecurity is recurrent: a WFP update reports 180,000 people in IPC Phase 4 across "
            "Baringo, Mandera, Marsabit and Turkana (S32). Rainfall is low and erratic (S28), and rain-fed yields are low and variable (S29).")
    table(d, ["Beneficiary group", "Option A", "Option B", "Option C", "Basis"],
          [["Crop households (matching grants or packages)", num(sum(F["vec"][str(('crop_hh','A'))])), num(sum(F["vec"][str(('crop_hh','B'))])),
            num(sum(F["vec"][str(('crop_hh','C'))])), "Phasing inputs V03"],
           ["Pastoral households", num(sum(F["vec"][str(('liv_hh','A'))])), num(sum(F["vec"][str(('liv_hh','B'))])),
            num(sum(F["vec"][str(('liv_hh','C'))])), "Phasing inputs V04"],
           ["Irrigated area developed (ha)", num(F["unit"]["irr_ha"][0]), num(F["unit"]["irr_ha"][1]), num(F["unit"]["irr_ha"][2]), "150 ha/scheme (ASSUMPTION I01)"],
           ["Farmers trained", num(po("farm_trainees", "A")), num(po("farm_trainees", "B")), num(po("farm_trainees", "C")), "O11"],
           ["Staff, extension workers, CAHWs trained", num(po("staff_trainees", "A")), num(po("staff_trainees", "B")), num(po("staff_trainees", "C")), "O12"]],
          widths=[5.6, 2.2, 2.2, 2.2, 4.3], caption="Table 4. Planned beneficiaries by option")
    para(d, "Targeting in the redesign: (i) households in the Hunger Safety Net Programme registry or meeting equivalent poverty criteria; (ii) at least 40% "
            "women among registered beneficiaries, with quotas on Water User Association (WUA) committees; (iii) county allocations proportional to need and security access, "
            "agreed at start-up. Baseline values for income, yield, food consumption and herd mortality do not exist. A baseline survey by "
            "Q3 is a stage-gate condition.")

    # 4 -------------------------------------------------------------
    d.add_heading("4. Review of the concept note", 1)
    para(d, "The concept note was reviewed against the brief's checklist and standard appraisal criteria. Twenty issues are logged in issues-log.md. "
            "The issues rated high severity are summarised below.")
    table(d, ["Ref", "Issue", "Consequence", "Correction in redesign"],
          [["CN-02", "Objective covers pastoralists; no livestock component or indicator", "Largest livelihood group unserved", f"Livestock component {usd(po('b_liv','B'))}"],
           ["CN-03", "Output indicators only; no baselines or outcome targets", "Results cannot be evaluated", "PDO indicators, baseline survey, annual targets"],
           ["CN-04/05/06", "No contingency, counterpart or O&M budget", "Cost overruns, failed schemes", f"Contingency {usd(po('b_cont','B'))}; O&M and WUA funding"],
           ["CN-07", "Insecurity, land tenure, water conflict, FX risks missing", "Unmanaged delivery risks", "16-risk register with owners"],
           ["CN-08", "About USD 2,000 per farmer", f"Crop BCR about {ratio(F['comp_bcr']['cb_cropA']['bcr'])}", f"About USD {num(F['unit']['crop_per_hh'][1])} per HH matching grant"],
           ["CN-09", "USD 750k per scheme, area undefined", f"Implied USD {num(F['unit']['irr_per_ha'][0])}/ha", "Rehabilitation first; feasibility per scheme"],
           ["CN-10", "USD 750 per trainee (one blended figure)", "Mix and outcome link unclear", f"Split costs: about USD {num(F['unit']['cap_per_tr'][1])} blended"],
           ["CN-11", "10% project management and M&E", "Under-resourced supervision", f"{pct(F['unit']['pm_share'][1],0)} incl. third-party monitoring and E&S"]],
          widths=[1.6, 5.2, 4.2, 5.5], caption="Table 5. High-severity issues in the concept note")
    d.add_heading("4.1 Unit-cost tests", 2)
    u = F["unit"]
    table(d, ["Metric", "A: concept", "B: redesign", "C: phased", "Benchmark and label"],
          [["Crop budget per household (USD)", num(u["crop_per_hh"][0]), num(u["crop_per_hh"][1]), num(u["crop_per_hh"][2]), "Seasonal input packages: a few hundred USD (ASSUMPTION)"],
           ["Irrigation cost per ha (USD)", num(u["irr_per_ha"][0]), num(u["irr_per_ha"][1]), num(u["irr_per_ha"][2]), "AICD 2008: about 1,000 new, 1,900 rehab (2008 USD; S30)"],
           ["Training cost per person (USD)", num(u["cap_per_tr"][0]), num(u["cap_per_tr"][1]), num(u["cap_per_tr"][2]), "FFS: about 100–200 per farmer (ASSUMPTION)"],
           ["Management and M&E share", pct(u["pm_share"][0], 0), pct(u["pm_share"][1], 0), pct(u["pm_share"][2], 0), "12–15% in remote, insecure settings (ASSUMPTION)"],
           ["Livestock per pastoral HH (USD)", num(u["liv_per_hh"][0]), num(u["liv_per_hh"][1]), num(u["liv_per_hh"][2]), "Analyst estimate"]],
          widths=[4.5, 2, 2, 2, 6], caption="Table 6. Unit-cost tests (source: model.xlsx, Budget sheet)")
    para(d, "The USD 750,000 scheme cost is not unreasonable in itself for remote intake works. The problem is that its return depends on a command area the "
            "concept note never states. At 150 ha per scheme (ASSUMPTION), new schemes are the weakest investment in the portfolio. Rehabilitating "
            "and expanding existing schemes costs less per hectare and is cheaper to keep functioning.")

    # 5 -------------------------------------------------------------
    d.add_heading("5. Options analysis", 1)
    para(d, "Four options were compared on a consistent basis. Each uses the same 20-year period, prices, benefit parameters and discount rate. They differ only in design and scale.")
    table(d, ["Option", "Description", "Strengths", "Weaknesses"],
          [["Do-nothing", "No project; current trends continue", "No fiscal cost or debt", "Poverty, drought losses and food insecurity persist; no counterfactual improvement"],
           ["A: concept note", "USD 50m: inputs, 20 new schemes, training, 10% management", "Simple; ready text", "No livestock; high unit costs; no O&M; ENPV strongly negative"],
           ["B: redesign", "USD 50m: smaller grants to more HH, 6 new + 12 rehab schemes, livestock, FFS, 13% management, contingency",
            f"Matches livelihoods; {F['unit']['benef'][1]/F['unit']['benef'][0]:.1f}x more beneficiaries; best component returns", "Still below hurdle at base rate; complex in five counties"],
           ["C: phased Phase 1", "USD 25m in three counties with the B design; Phase 2 on evidence", "Lower exposure; learning; stage gate on evidence",
            "Higher overhead share; slower reach; similar EIRR"]],
          widths=[2.6, 5.3, 4.3, 4.3], caption="Table 7. Options considered")
    table(d, ["Measure", "Do-nothing", "A", "B", "C"],
          [[f"ENPV @ {pct(rate,0)} (USD m)", "0.0", f"{A_['npv']:.1f}", f"{B_['npv']:.1f}", f"{C_['npv']:.1f}"],
           ["EIRR", "n/a", eirr(A_["eirr"]), eirr(B_["eirr"]), eirr(C_["eirr"])],
           ["BCR", "n/a", ratio(A_["bcr"]), ratio(B_["bcr"]), ratio(C_["bcr"])],
           [f"ENPV @ {pct(F['rate_low'],0)} (USD m)", "0.0", f"{A_['npv_low']:.1f}", f"{B_['npv_low']:.1f}", f"{C_['npv_low']:.1f}"],
           ["Rank by ENPV @ base rate", str(int(R["DN"]["rank"])), str(int(A_["rank"])), str(int(B_["rank"])), str(int(C_["rank"]))]],
          widths=[5, 2.5, 2.5, 2.5, 2.5], caption="Table 8. Economic comparison of options (model.xlsx, Results)")
    para(d, "At the base discount rate, the highest ENPV is: " + F["best"] + ". On economic grounds alone, no investment option yet beats doing nothing. "
            "Option B is the best investment option in absolute terms at the low rate, and Option C offers the same return with half the exposure. Doing nothing "
            "is not a neutral choice, however, because recurrent drought emergencies impose costs that this analysis does not value. This is why the recommendation "
            "is to redesign and re-appraise rather than to reject.")
    fig(d, "net_benefits.png", "Figure 1. Annual net economic benefits by option (USD m; model.xlsx, Costs and Benefits)")

    # 6 -------------------------------------------------------------
    d.add_heading("6. Technical appraisal", 1)
    d.add_heading("6.1 Small-scale irrigation", 2)
    para(d, f"The redesign finances {int(sum(F['vec'][str(('new','B'))]))} new and {int(sum(F['vec'][str(('rehab','B'))]))} rehabilitation or expansion schemes "
            f"({num(F['unit']['irr_ha'][1])} ha in total at 150 ha each; ASSUMPTION). It also includes {usd(po('b_irr','B') - sum(F['vec'][str(('new','B'))])*P['cost_new'] - sum(F['vec'][str(('rehab','B'))])*P['cost_rehab'])} for WUA formation, O&M plans and catchment works. "
            f"The model assumes {pct(po('func','B'),0)} of the area stays functional in Option B, against {pct(po('func','A'),0)} in Option A, which has no O&M provision. "
            f"Incremental margins are built up from a crop budget: {P['irr_yield']} t/ha a season at USD {num(P['irr_price'])}/t, less USD {num(P['irr_cost'])}/ha of "
            f"production cost, times a cropping intensity of {P['irr_ci']}, less USD {num(P['irr_without'])}/ha foregone. This gives USD {num(P['irr_margin'])}/ha a year. "
            "Every element is an ASSUMPTION. The yield sits at the lower end of a reported Turkana pilot range (S29).")
    para(d, "Technical conditions: (i) a feasibility study and ESIA for every scheme, including hydrology, sediment and salinity tests; (ii) a written water-allocation "
            "agreement covering downstream and pastoral users; (iii) an independent design review for intake structures; (iv) a scheme-level EIRR at or above "
            "the hurdle rate, otherwise the scheme is dropped and funds are reallocated.")
    d.add_heading("6.2 Crop productivity", 2)
    para(d, f"Option A's packages of about USD 2,000 are replaced by matching grants of about USD {num(F['unit']['crop_per_hh'][1])} per household, with a 30% "
            f"co-payment. The grants buy drought-tolerant seed, small tools and water-harvesting kit. The model assumes {pct(P['crop_adopt'],0)} of households "
            f"keep using the practices, each gaining USD {num(po('crop_inc','B'))} a year, and that this benefit declines by {pct(P['crop_decay'],0)} a year after closure.")
    d.add_heading("6.3 Livestock and pastoral resilience (new)", 2)
    para(d, "This component covers vaccination campaigns delivered through community animal-health workers, fodder banks, water points on livestock routes, and market "
            f"linkages and holding grounds. It reaches {num(sum(F['vec'][str(('liv_hh','B'))]))} households at about USD {num(F['unit']['liv_per_hh'][1])} each. "
            f"The benefit assumed is USD {num(P['liv_inc'])} a year per adopting household, which covers lower mortality and better prices (ASSUMPTION; "
            "herd baseline not verified, S27). The component is designed to sit alongside DRIVE's insurance and finance products, not to duplicate them.")
    d.add_heading("6.4 Capacity building and management", 2)
    para(d, f"Training is split between {num(po('farm_trainees','B'))} farmer field school participants and {num(po('staff_trainees','B'))} staff, extension "
            f"workers and CAHWs. Management rises to {pct(F['unit']['pm_share'][1],0)} to fund third-party monitoring in insecure areas, E&S specialists, a "
            "security adviser and baseline, mid-term and endline surveys. No separate benefit is attributed to training, so its value is counted through adoption.")

    # 7 -------------------------------------------------------------
    d.add_heading("7. Financial appraisal", 1)
    d.add_heading("7.1 Project cost and financing plan (Option B)", 2)
    bB = F["budget"]["B"]
    rows = [[COMPN[k]] + [f"{x:.2f}" for x in bB[k][2:7]] + [f"{bB[k][0]:.2f}", pct(bB[k][0] / bB["total"][0])] for k in COMPK]
    rows.append(["Total"] + [f"{x:.2f}" for x in bB["total"][2:7]] + [f"{bB['total'][0]:.2f}", "100.0%"])
    table(d, ["Component (USD m)"] + YEARS + ["Total", "Share"], rows, widths=[5, 1.5, 1.5, 1.5, 1.5, 1.5, 1.6, 1.6], bold_last=True,
          caption="Table 9. Option B cost by component and year (model.xlsx, Budget)")
    para(d, f"The total is exactly {usd(bB['total'][0],2)} (workbook check: {F['budget']['B']['check'][1]}). The equivalent in shillings is about KES "
            f"{F['kes_total_bn']:.2f} billion at KES {P['fx']}/USD (CBK, 10 December 2026; S18). Counterpart in-kind contributions of {usd(po('counterpart','B'))} "
            "(ASSUMPTION) are additional and outside the USD 50m. The redesign is shown as a separate reallocation scenario. The concept note's own budget is kept "
            "unchanged as Option A in the workbook.")
    rows = [[COMPN[k], f"{F['realloc'][k][0]:.1f}", f"{F['realloc'][k][1]:.1f}", f"{F['realloc'][k][2]:+.1f}"] for k in COMPK]
    rows.append(["Total", f"{F['realloc']['total'][0]:.1f}", f"{F['realloc']['total'][1]:.1f}", f"{F['realloc']['total'][2]:+.1f}"])
    table(d, ["Component (USD m)", "A: concept", "B: redesign", "Change"], rows, widths=[7, 3, 3, 3], bold_last=True,
          caption="Table 10. Reallocation scenario (separate from the concept budget)")
    fig(d, "budget_ab.png", "Figure 2. Budget by component, Options A and B (USD m)", width=14)
    d.add_heading("7.2 Beneficiary-level financial viability", 2)
    fa = F["farm"]
    table(d, ["Irrigated hectare (per year unless stated)", "USD"],
          [["Gross revenue per season", num(fa["fa_rev"])], ["Production cost per season", num(fa["fa_cost"])],
           ["Net margin per season", num(fa["fa_net"])], ["Annual net margin at cropping intensity", num(fa["fa_ann"])],
           ["O&M fee for full cost recovery", num(fa["fa_om"])], ["Margin after full O&M fee", num(fa["fa_after"])],
           ["O&M fee as share of margin", pct(fa["fa_ompct"])]],
          widths=[10, 4], caption="Table 11. Farm-level financial model, irrigated hectare (ASSUMPTION-based)")
    para(d, f"Irrigators could afford full O&M cost recovery: the fee takes {pct(fa['fa_ompct'])} of the margin. The weakness lies in collecting fees, not in what farmers can pay "
            "(S31). For crop grants, a 30% co-payment of about USD " + num(fa["fa_cop"]) + " is repaid in about " + f"{fa['fa_pb']:.1f}" +
            " years at the assumed benefit. That is affordable for adopters but may exclude the poorest, so a sliding scale is recommended.")

    # 8 -------------------------------------------------------------
    d.add_heading("8. Economic appraisal", 1)
    d.add_heading("8.1 Method", 2)
    bullets(d, [
        ("With and without project. ", "Benefits are incremental to a no-project case in which current incomes stay flat (a conservative counterfactual that "
                                       "ignores likely decline under climate stress). The no-project net income of target households is shown in the model for scale."),
        ("Discount rate. ", f"{pct(rate,0)} real (ASSUMPTION). Kenya's 2021 National Parameters report estimates an Economic Opportunity Cost of Capital for public "
                            "appraisal (S4), but its value could not be retrieved. 10% is a conventional, conservative hurdle in lower-middle-income settings. "
                            f"Results are also shown at {pct(F['rate_low'],0)} and {pct(P['rate_high'],0)}."),
        ("Analysis period. ", f"{int(P['horizon'])} years ({YEARS[0]}–{int(YEARS[0])+int(P['horizon'])-1}): 5 years of implementation and 15 of operation, matching the "
                              f"life of small irrigation works. Pumps are replaced in year {int(P['repl_year'])}, and a residual value of {pct(P['residual'],0)} of works is credited in the final year."),
        ("Economic prices. ", f"Financial costs are multiplied by a standard conversion factor of {P['scf']} (ASSUMPTION) to remove taxes. Price contingencies are "
                              f"excluded and {pct(P['phys_cont'],0)} of contingencies is treated as physical. Counterpart in-kind costs are included."),
        ("O&M and recurrent costs. ", f"Irrigation O&M at {pct(P['om_irr'],0)} of capex a year, livestock infrastructure O&M at {pct(P['liv_om'],0)}, and "
                                      "post-project extension and animal-health services are all included."),
        ("Benefits. ", "Irrigation margins (ramped over 4 years), crop adoption gains and pastoral gains (with post-project decay), plus residual value. "
                       "Food security, nutrition, avoided humanitarian spending, conflict reduction and environmental effects are NOT valued. This is a deliberate, conservative choice."),
    ])
    d.add_heading("8.2 Results", 2)
    cp = F["comp_pv"]
    table(d, [f"PV at {pct(rate,0)} (USD m)", "A", "B", "C"],
          [["Irrigation benefits", f"{cp['A']['irr']:.2f}", f"{cp['B']['irr']:.2f}", f"{cp['C']['irr']:.2f}"],
           ["Crop benefits", f"{cp['A']['crop']:.2f}", f"{cp['B']['crop']:.2f}", f"{cp['C']['crop']:.2f}"],
           ["Livestock benefits", f"{cp['A']['liv']:.2f}", f"{cp['B']['liv']:.2f}", f"{cp['C']['liv']:.2f}"],
           ["Residual value", f"{cp['A']['res']:.2f}", f"{cp['B']['res']:.2f}", f"{cp['C']['res']:.2f}"],
           ["Investment and counterpart (economic)", f"{cp['A']['inv']:.2f}", f"{cp['B']['inv']:.2f}", f"{cp['C']['inv']:.2f}"],
           ["Recurrent and replacement (economic)", f"{cp['A']['rec']:.2f}", f"{cp['B']['rec']:.2f}", f"{cp['C']['rec']:.2f}"],
           ["ENPV", f"{A_['npv']:.2f}", f"{B_['npv']:.2f}", f"{C_['npv']:.2f}"]],
          widths=[7, 3, 3, 3], bold_last=True, caption="Table 12. Composition of present values (model.xlsx, Results)")
    cb = F["comp_bcr"]
    table(d, ["Component (Option B, direct costs only)", "PV benefits", "PV direct cost", "BCR"],
          [["Irrigation incl. O&M and replacement", f"{cb['cb_irr']['pvb']:.2f}", f"{cb['cb_irr']['pvc']:.2f}", ratio(cb["cb_irr"]["bcr"])],
           ["Crop productivity", f"{cb['cb_crop']['pvb']:.2f}", f"{cb['cb_crop']['pvc']:.2f}", ratio(cb["cb_crop"]["bcr"])],
           ["Livestock incl. O&M", f"{cb['cb_liv']['pvb']:.2f}", f"{cb['cb_liv']['pvc']:.2f}", ratio(cb["cb_liv"]["bcr"])],
           ["Memo: Option A crop packages", f"{cb['cb_cropA']['pvb']:.2f}", f"{cb['cb_cropA']['pvc']:.2f}", ratio(cb["cb_cropA"]["bcr"])],
           ["Memo: Option A irrigation", f"{cb['cb_irrA']['pvb']:.2f}", f"{cb['cb_irrA']['pvc']:.2f}", ratio(cb["cb_irrA"]["bcr"])]],
          widths=[7, 3, 3, 3], caption="Table 13. Indicative component returns before shared overheads")
    para(d, "All three investment components of the redesign return more than their direct cost. The project as a whole falls below the hurdle because shared costs "
            "carry no direct benefits: management, M&E and E&S, training, counterpart and contingencies. This points to the most effective fixes: cut overheads by "
            "phasing, raise irrigation margins through crop choice and market access, and give more of the budget to livestock.")
    d.add_heading("8.3 Sensitivity and switching values", 2)
    rows = [[s["name"], f"{s['npvA']:.1f}", f"{s['npvB']:.1f}", f"{s['npvC']:.1f}", eirr(s["eirrB"]), ratio(s["bcrB"])] for s in F["sens"]]
    table(d, ["Scenario", "ENPV A", "ENPV B", "ENPV C", "EIRR B", "BCR B"], rows, widths=[6.5, 2, 2, 2, 2, 2],
          caption="Table 14. Sensitivity results (USD m; model.xlsx, Sensitivity)")
    fig(d, "sens_b.png", "Figure 3. Option B ENPV under each scenario (USD m)", width=14)
    para(d, f"Switching values for Option B are as follows. PV benefits would need to rise by {pct(F['sv']['ben'][1])}, or PV costs fall by {pct(-F['sv']['cost'][1])}, for "
            f"ENPV to reach zero. The irrigated margin would need to reach about USD {num(F['sv']['margin'])}/ha, against {num(P['irr_margin'])} assumed. The pastoral "
            f"benefit would need to reach about USD {num(F['sv']['liv'])} a household, against {num(P['liv_inc'])} assumed. A two-year delay cuts ENPV to "
            f"{usd(F['sens'][4]['npvB'])}, and the combined downside gives {usd(F['sens'][6]['npvB'])}. Delivery speed therefore matters as much as unit costs.")

    # 9 -------------------------------------------------------------
    d.add_heading("9. Affordability and debt considerations", 1)
    af = F["aff"]
    para(d, "The October 2024 IMF–World Bank Debt Sustainability Analysis rates Kenya at high risk of external and overall debt distress. It judges debt "
            "sustainable, but only narrowly. Public debt peaked at about 72% of GDP at end-FY2022/23 (SOURCED, S17). New borrowing must therefore show a clear "
            "economic return. The indicative terms below combine an unverified extract of IDA21 blend terms (25-year maturity, 5-year grace; S15) with an assumed "
            f"all-in charge of {pct(P['int_rate'])} (ASSUMPTION D03).")
    table(d, ["Indicator (Option B, USD 50m credit)", "Value"],
          [["Peak annual debt service", usd(af["peak_ds"], 2)],
           ["Peak annual debt service, KES (base exchange rate)", f"KES {af['peak_kes']:.2f} bn"],
           [f"Same, after {pct(P['fx_shock'],0)} KES depreciation", f"KES {af['peak_kes_fx']:.2f} bn"],
           ["Total interest and charges over life", usd(af["tot_int"], 2)],
           [f"Indicative grant element (at {pct(rate,0)})", pct(af["grant_el"])],
           ["Post-project recurrent cost to GoK and counties (year 6)", usd(af["recur_y6"], 2) + " a year"]],
          widths=[10, 4], caption="Table 15. Affordability indicators (model.xlsx, Results)")
    para(d, "The credit would be highly concessional, with a grant element of about half. But concessional terms do not make a project with ENPV below zero a good use of scarce "
            "borrowing space. The shilling cost of debt service rises in step with any depreciation. The larger affordability risk is the post-project recurrent cost, "
            "which falls on county budgets that rely largely on transfers from national government (analyst knowledge; county budget data were not reviewed). Grant co-financing for the livestock and capacity "
            "components would improve both the economic and the fiscal case.")

    # 10 ------------------------------------------------------------
    d.add_heading("10. Environmental and social appraisal", 1)
    para(d, "Proposed risk classification: Substantial (environmental) and Substantial (social), subject to screening. Drivers are new and rehabilitated river "
            "diversions, possible changes to dry-season grazing and water access, communal land, insecurity, and labour and community health and safety during works.")
    table(d, ["ESF standard (S12–S13)", "Relevance", "Instrument (before effectiveness unless stated)"],
          [["ESS1 Assessment and management", "All components", "ESMF; Environmental and Social Commitment Plan (ESCP); site-specific ESIAs/ESMPs before works"],
           ["ESS2 Labour", "Works contracts, CAHWs", "Labour Management Procedures; worker GRM"],
           ["ESS3 Resource efficiency, pollution", "Pesticides, water use", "Integrated pest management plan; water-use efficiency"],
           ["ESS4 Community health and safety", "Works in insecure areas; canals", "Security risk assessment; canal safety"],
           ["ESS5 Land and resettlement", "Scheme command areas on communal land", "Resettlement Policy Framework; land agreements before design approval"],
           ["ESS6 Biodiversity", "Riverine habitats", "Screening; avoid critical habitat"],
           ["ESS7 Underserved traditional communities", "Pastoral communities may qualify (determined by screening)", "Free, prior and informed consent (FPIC) where required; pastoral communities plan"],
           ["ESS10 Stakeholder engagement", "All", "Stakeholder Engagement Plan; project-level GRM (30-day standard)"]],
          widths=[4.5, 5, 7], caption="Table 16. Environmental and social instruments (ESS4–ESS7 descriptions are analyst knowledge; NV)")
    para(d, "Climate: the design screens each scheme for flood and drought exposure and favours drought-tolerant crops and fodder. A contingent "
            "emergency response component would allow funds to be redirected quickly in a declared drought.")

    # 11 ------------------------------------------------------------
    d.add_heading("11. Institutional readiness and procurement", 1)
    table(d, ["Readiness criterion", "Status", "Action required"],
          [["Implementing agency and Project Coordination Unit (PCU) defined", "Partial: PCU named, county roles undefined", "County participation agreements; funds-flow design"],
           ["Key staff in post", "No", "Recruit coordinator, finance, procurement, M&E, E&S, security"],
           ["Scheme feasibility studies and designs", "No", "Batch 1 designs before effectiveness"],
           ["E&S instruments", "No", "ESMF, SEP, LMP, RPF disclosed"],
           ["Baseline data", "No", "Baseline survey contracted at start-up"],
           ["Procurement plan (first 18 months)", "Draft in Implementation Plan", "Agree with financier"],
           ["Counterpart and O&M commitments", "No", "County commitment letters"],
           ["PIMIS registration", "No", "After approval"]],
          widths=[5.5, 4.5, 6.5], caption="Table 17. Readiness assessment (items marked No or Partial must be resolved before approval)")
    para(d, "Procurement approach: open national competition for irrigation works, packaged in lots by security zone to attract bidders. Quality- and cost-based "
            "selection (QCBS) for design and supervision and for third-party monitoring. Framework agreements for vaccines. Community-driven contracting for "
            "small water points. The main procurement risk is a weak bidder response in insecure counties. Mitigations are realistic engineer's estimates, "
            "pre-bid site visits with security escort, and smaller lots. The detailed plan is in the Implementation Plan.")

    # 12 ------------------------------------------------------------
    d.add_heading("12. Risk matrix", 1)
    rows = [[rk["id"], rk["cat"], rk["desc"], str(rk["L"]), str(rk["I"]), str(rk["score"]), rk["rating"], rk["rrating"]] for rk in F["risks"]]
    table(d, ["ID", "Category", "Risk", "L", "I", "Score", "Inherent", "Residual"], rows, widths=[1, 2.2, 7.6, 0.8, 0.8, 1.1, 1.6, 1.6],
          size=7.5, caption="Table 18. Risk register summary (mitigations and owners in model.xlsx, Risk Register)", rag_col=6)
    fig(d, "risk_map.png", "Figure 4. Inherent risk map", width=9.5)
    para(d, "Overall risk rating: High, falling to Substantial if mitigations are applied. Insecurity, land tenure, post-project O&M funding and contractor "
            "availability are the binding constraints. Each one is linked to a condition in Section 14.")

    # 13 ------------------------------------------------------------
    d.add_heading("13. Sustainability", 1)
    bullets(d, [
        ("Institutional: ", "WUAs registered with O&M plans and fee collection before scheme handover. CAHWs linked to private veterinary networks; county extension staff trained."),
        ("Financial: ", f"Irrigation O&M is affordable at farm level ({pct(F['farm']['fa_ompct'])} of margin), but counties must budget about "
                        f"{usd(F['aff']['recur_y6'],2)} a year after closure. Commitment letters are a stage-gate condition."),
        ("Environmental: ", "Water allocation within sustainable abstraction limits (Water Resources Authority (WRA) permits); catchment protection; salinity monitoring."),
        ("Social: ", "Benefits decline after closure in the model (crop 10% a year, livestock 5%). Design features that slow the decline include co-payment, "
                     "market linkages, and private input and veterinary supply."),
    ])

    # 14 ------------------------------------------------------------
    d.add_heading("14. Conditions and decision", 1)
    callout(d, "DECISION: REDESIGN AND RE-APPRAISE (Option A not financed)", [
        "The concept note as proposed is not financed. The sponsor is invited to resubmit a redesigned proposal along the lines of Option B, "
        "starting with a phased first stage (Option C) in three counties."
    ], fill="FDECEA")
    d.add_heading("14.1 Conditions for re-appraisal", 2)
    bullets(d, [
        "Confirm the official Kenyan economic discount rate (EOCK) and conversion factors from the National Treasury National Parameters (S4), and re-run the model.",
        "Complete feasibility studies for the first batch of irrigation schemes. Each must show a scheme-level EIRR at or above the hurdle rate and a stated command area.",
        "Verify county poverty, livestock and yield baselines (KNBS 2021 poverty report; 2019 census Vol. IV) and quantify at least one currently unvalued benefit "
        "(for example, avoided drought-response spending) using a documented method.",
        "Complete a duplication map with DRIVE, FLLoCA, NAVCDP and HSNP, with written ring-fencing agreements.",
        "Confirm Kenya's IDA classification and credit terms for FY2027, and seek grant co-financing for the livestock and capacity components.",
    ])
    d.add_heading("14.2 Proposed conditions if a redesigned project is approved", 2)
    bullets(d, [
        ("Effectiveness: ", "PCU key staff appointed; ESMF, SEP, LMP and RPF disclosed; county participation agreements signed; baseline survey contracted."),
        ("Disbursement (irrigation): ", "No works disbursement for a scheme before its land and water-allocation agreement, ESIA clearance and FPIC (where applicable) are complete."),
        ("Stage gate 2 (month 30): ", "Scale-up to further schemes and counties only if absorption is at least 70%, at least 80% of completed schemes are functioning, and county O&M budget lines exist."),
        ("Covenants: ", "Quarterly reports; third-party monitoring in insecure areas; annual audited financial statements; a GRM with a 30-day resolution standard."),
    ])
    para(d, "This recommendation was reached by the analysis rather than assumed. If the conditions in 14.1 are met and re-appraisal shows ENPV of zero or more at the confirmed "
            "discount rate, the appropriate decision would move to 'finance with conditions'.")

    # Annexes --------------------------------------------------------
    d.add_page_break()
    d.add_heading("Annex A. Key assumptions and data labels", 1)
    keyrows = [
        ["Discount rate (real)", pct(P["rate"], 0), "ASSUMPTION", "Official EOCK not retrievable (S4)"],
        ["Analysis period", f"{int(P['horizon'])} years", "ASSUMPTION", "Life of works"],
        ["Standard conversion factor", f"{P['scf']}", "ASSUMPTION", "Removes taxes"],
        ["Exchange rate", f"KES {P['fx']}/USD", "SOURCED", "CBK, 10 Dec 2026 (S18)"],
        ["Command area per scheme", f"{num(P['ha_scheme'])} ha", "ASSUMPTION", "Not in concept note"],
        ["Cost per new scheme", usd(P["cost_new"], 2), "SOURCED", "Concept note"],
        ["Cost per rehabilitation scheme", usd(P["cost_rehab"], 2), "ASSUMPTION", "AICD 2008 adjusted (S30)"],
        ["Incremental irrigated margin", f"USD {num(P['irr_margin'])}/ha/yr", "ASSUMPTION", "Crop budget (I04–I08)"],
        ["Crop adoption / annual decay", f"{pct(P['crop_adopt'],0)} / {pct(P['crop_decay'],0)}", "ASSUMPTION", ""],
        ["Pastoral benefit per HH", f"USD {num(P['liv_inc'])}/yr", "ASSUMPTION", "Herd data not verified (S27)"],
        ["Credit maturity / grace", f"{int(P['maturity'])} / {int(P['grace'])} years", "SOURCED (V2)", "IDA21 extract (S15)"],
        ["All-in interest and charges", pct(P["int_rate"]), "ASSUMPTION", "Not retrievable"],
        ["Monitoring actuals", "Q1–Q6", "SIMULATED", "Monitoring Report only"],
    ]
    table(d, ["Parameter", "Value", "Label", "Basis"], keyrows, widths=[5.5, 3.5, 2.8, 4.7], caption="Table A1. Key assumptions (full list: assumptions.csv; model.xlsx Assumptions)")
    d.add_heading("Annex B. Sources and verification status", 1)
    para(d, "Access date for all sources: 20 December 2026. The network sandbox blocked direct access to treasury.go.ke, knbs.or.ke and the World Bank document servers. "
            "Status codes: V2 = primary document identified, content seen only as a search extract; V3 = secondary source; NV = not verified. "
            "Full URLs are in research/sources.md.")
    table(d, ["ID", "Source", "Used for", "Status"],
          [["S1–S3", "PFM (PIM) Regulations 2022 (LN 54/2022); PIM Unit; PIMIS manual", "PIM cycle", "V2"],
           ["S4", "Economic Project Appraisal Manual (2021); National Parameters (2021)", "Discount rate (value NOT obtained)", "V2 / NV"],
           ["S6", "MTP IV 2023–2027 / BETA", "Strategic alignment", "V2"],
           ["S7–S11", "CIDPs 2023–2027: Turkana, Marsabit, Isiolo, Wajir, Mandera", "County alignment (sector level)", "V2"],
           ["S12–S13", "World Bank ESF and ESS", "E&S framework", "V2 / NV"],
           ["S14–S15", "IDA blend classification; IDA21 terms", "Financing terms", "V2 (garbled)"],
           ["S17", "Kenya DSA October 2024", "Debt context", "V2"],
           ["S18", "CBK weekly bulletin, December 2026", "Exchange rate", "V2"],
           ["S19–S25", "DRIVE, HSNP, FLLoCA, NAVCDP, KCSAP, NEDI, SIVAP", "Duplication, precedent", "V2/V3/NV"],
           ["S26–S32", "KNBS poverty, census livestock, rainfall, yields, AICD irrigation costs, O&M, IPC", "Needs and benchmarks", "V2/V3"]],
          widths=[1.6, 7.4, 4.8, 2.7], caption="Table B1. Source summary")
    d.add_heading("Annex C. Option B economic cash flow and no-project comparison", 1)
    cbB = F["cb"]["B"]
    yrs = [str(int(y)) for y in F["years"]]
    rows = []
    for i in range(len(yrs)):
        rows.append([yrs[i], f"{cbB['cost'][i]:.2f}", f"{cbB['b_irr'][i]:.2f}", f"{cbB['b_crop'][i]:.2f}", f"{cbB['b_liv'][i]:.2f}",
                     f"{cbB['b_res'][i]:.2f}", f"{cbB['ben'][i]:.2f}", f"{cbB['net'][i]:.2f}", f"{cbB['wo'][i]:.1f}", f"{cbB['with'][i]:.1f}"])
    table(d, ["Year", "Econ. costs", "Irrigation", "Crop", "Livestock", "Residual", "Total benefits", "Net benefits", "No-project income", "With-project income"],
          rows, widths=[1.3, 1.6, 1.6, 1.4, 1.6, 1.5, 1.7, 1.7, 1.9, 2.0], size=7.5,
          caption="Table C1. Option B annual streams, USD m (model.xlsx, Costs and Benefits). Income columns are illustrative (placeholder baseline B01) and do not enter the NPV")
    para(d, "Reading the table: the no-project case holds target-household income flat at the placeholder baseline. The with-project case adds the incremental "
            "benefits. Net benefits are negative during construction, peak in years 6–7 and then decline as crop and livestock benefits decay after closure. "
            f"The pump replacement in {yrs[int(P['repl_year'])-1]} and the residual value in {yrs[-1]} are visible in the costs and benefits.", size=9)
    path = os.path.join(ROOT, "docs", "01_Project_Appraisal_Report.docx")
    d.save(path)
    return path


# =================================================================== IMPLEMENTATION PLAN
def implementation():
    d = new_doc("Five-Year Implementation Plan",
                "Northern Kenya Smallholder Agriculture and Pastoral Resilience Project: redesigned Option B (2027–2031)",
                "Implementation Plan")
    para(d, "Status of this plan. It sets out how the redesigned project (Option B) would be implemented if the re-appraisal conditions in the Appraisal "
            "Report (Section 14) are met. It does not imply approval. Schedules, budgets and targets are drawn from model.xlsx (Gantt, Budget, "
            "Disbursement, Results Framework sheets).", bold_lead="")
    d.add_heading("1. Phasing and milestones", 1)
    table(d, ["Phase", "Period", "Main activities", "Exit milestone"],
          [["0. Start-up", "Q1–Q2 2027", "PCU staffing, E&S instruments, security assessment, duplication mapping, baseline contract", "Stage gate 0 passed"],
           ["1. Foundation", "Q2 2027–Q2 2028", "Batch 1 designs and ESIAs, land and water agreements, first grant round, vaccination campaigns, FFS", "Batch 1 works awarded"],
           ["2. Scale-up", "Q3 2028–Q4 2029", "Batch 1–2 works, WUAs, fodder and water points, market linkages", "Stage gate 1 (MTR) and 2 (scale-up)"],
           ["3. Consolidation", "Jan–Dec 2030", "Batch 3 works, O&M handover, final grant rounds", "80% schemes functioning"],
           ["4. Closure", "Jan–Dec 2031", "Impact survey, completion report, county handover", "Stage gate 3 passed"]],
          widths=[2.6, 3, 7.4, 3.5], caption="Table 1. Implementation phases")
    fig(d, "gantt.png", "Figure 1. Implementation schedule by project quarter (model.xlsx, Gantt; Q1 = Jan–Mar 2027, hypothetical)", width=16)
    d.add_heading("2. Stage gates", 1)
    table(d, ["Gate", "Timing", "Pass criteria", "Decision-maker (role)"],
          [["0: Effectiveness", "Q2", "PCU key staff; ESMF/SEP/LMP/RPF disclosed; county agreements; baseline survey contracted; duplication map", "Steering Committee and financier"],
           ["1: Mid-term review", "Q10", "Absorption at least 70%; KPI review; risk re-rating; restructuring if needed", "Steering Committee and financier"],
           ["2: Scale-up", "Q11", "At least 80% of completed schemes functioning; county O&M budget lines; batch 3 scheme EIRRs at or above hurdle", "Steering Committee"],
           ["3: Closure", "Q20", "O&M handover signed; impact survey; audited accounts", "National Treasury and counties"]],
          widths=[2.8, 1.6, 8.4, 3.7], caption="Table 2. Stage gates")
    d.add_heading("3. Responsibilities (RACI)", 1)
    roles = ["SC", "NT", "SDA", "SDL", "PCU", "CTY", "WUA", "FIN", "TPM"]
    raci = [
        ("Overall policy and oversight", "A", "C", "R", "C", "I", "C", "-", "C", "-"),
        ("PIMIS registration and budgeting", "I", "A", "R", "C", "R", "C", "-", "I", "-"),
        ("Procurement of works and services", "I", "I", "A", "I", "R", "C", "C", "C", "-"),
        ("Scheme design, ESIA, land agreements", "I", "-", "A", "-", "R", "R", "C", "C", "-"),
        ("Matching-grant targeting and payment", "I", "-", "A", "-", "R", "R", "-", "I", "C"),
        ("Animal-health campaigns and CAHWs", "I", "-", "C", "A", "R", "R", "-", "I", "C"),
        ("WUA formation and O&M", "-", "-", "C", "-", "R", "A", "R", "I", "C"),
        ("Financial management and audit", "I", "A", "C", "C", "R", "R", "-", "C", "-"),
        ("M&E, reporting, third-party monitoring", "I", "I", "A", "C", "R", "C", "C", "C", "R"),
        ("E&S compliance and grievance redress", "I", "-", "A", "C", "R", "R", "C", "C", "C"),
    ]
    table(d, ["Activity"] + roles, [list(x) for x in raci], widths=[5.2] + [1.25] * 9, size=8,
          caption="Table 3. RACI matrix (R responsible, A accountable, C consulted, I informed)")
    para(d, "Key: SC = Project Steering Committee; NT = National Treasury (incl. PIM Unit); SDA = State Department for Agriculture (lead agency); "
            "SDL = State Department for Livestock Development; PCU = Project Coordination Unit; CTY = county governments (County Project Units); WUA = Water User "
            "Associations and communities; FIN = financier (hypothetical); TPM = third-party monitoring agent. Roles only. No officials are named.", size=9)
    d.add_heading("4. Staffing", 1)
    table(d, ["Unit", "Position", "Number", "Notes"],
          [["PCU", "Project Coordinator", "1", "Competitively recruited"],
           ["PCU", "Finance Manager; Accountants", "1; 2", ""],
           ["PCU", "Procurement Specialists", "2", "Works and consultancy"],
           ["PCU", "M&E Specialist; MIS Officer", "1; 1", "Baseline and TPM management"],
           ["PCU", "Environmental Specialist; Social Specialist; Gender and Inclusion Officer", "1; 1; 1", "ESF compliance"],
           ["PCU", "Irrigation Engineers", "2", "Design review and supervision"],
           ["PCU", "Livestock Specialist; Agronomist / Value-chain Specialist", "1; 1", ""],
           ["PCU", "Security and Conflict Adviser", "1", "New role (risk R01)"],
           ["County Project Units (x5)", "Coordinator, Engineer, Accountant, M&E Officer", "4 each (20)", "Seconded county staff plus top-up"]],
          widths=[3.5, 7, 2, 4], caption="Table 4. Indicative staffing (ASSUMPTION; funded from the management component)")
    d.add_heading("5. Procurement plan (first 24 months)", 1)
    rows = [[p[0], p[1], f"{p[2]:.2f}", f"Q{int(p[3])}"] for p in F["mon"]["proc"]]
    table(d, ["Package", "Method", "Est. cost (USD m)", "Planned award"], rows, widths=[7.4, 4, 2.6, 2.5],
          caption="Table 5. Procurement plan (estimates are ASSUMPTIONS; source: model.xlsx, Monitoring Data, planned columns)")
    para(d, "Methods: open national competitive procurement for works; quality- and cost-based selection (QCBS) or consultant-qualification selection (CQS) for consultants; request for quotations (RFQ) for small goods. "
            "Prior review thresholds would be agreed with the financier. Works lots are split by security zone to widen the bidder pool.")
    d.add_heading("6. Disbursement schedule", 1)
    bB = F["budget"]["B"]
    rows = [[COMPN[k]] + [f"{x:.2f}" for x in bB[k][2:7]] + [f"{bB[k][0]:.2f}"] for k in COMPK]
    rows.append(["Total"] + [f"{x:.2f}" for x in bB["total"][2:7]] + [f"{bB['total'][0]:.2f}"])
    rows.append(["Cumulative % disbursed"] + [pct(x) for x in F["disb"]["B"]["cumpct"]] + [""])
    table(d, ["USD m"] + YEARS + ["Total"], rows, widths=[5.5, 1.7, 1.7, 1.7, 1.7, 1.7, 1.9], caption="Table 6. Planned annual disbursement, Option B")
    q = F["disb"]["q"]["total"]
    table(d, ["Quarter"] + [f"Q{i}" for i in range(1, 9)], [["Planned (USD m)"] + [f"{x:.2f}" for x in q[:8]]], widths=[3] + [1.7] * 8,
          caption="Table 7. Quarterly disbursement plan, years 1–2 (basis for the monitoring baseline)")
    fig(d, "disb_scurve.png", "Figure 2. Planned cumulative disbursement by option", width=14)
    para(d, f"Counterpart funding: {usd(po('counterpart','B'))} in kind over five years (ASSUMPTION), outside the USD 50m.")
    d.add_heading("7. Results framework with baselines and annual targets", 1)
    rows = []
    for rr in F["rf"]:
        def f_(x, unit=rr[2]):
            if x in (None, "-", ""):
                return "-"
            if isinstance(x, str):
                return x
            if unit.startswith("%"):
                return pct(x, 0)
            if "t/ha" in unit:
                return f"{x:.1f}"
            return num(x)
        rows.append([rr[0], rr[1], rr[2], rr[3]] + [f_(x) for x in rr[5:10]])
    table(d, ["Level", "Indicator", "Unit", "Baseline", "Y1", "Y2", "Y3", "Y4", "Y5"], rows, widths=[1.1, 5.4, 2.4, 1.5, 1.2, 1.2, 1.3, 1.3, 1.4], size=7.5,
          caption="Table 8. Results framework (model.xlsx, Results Framework; cumulative targets are formulas from phasing inputs)")
    para(d, "Baselines marked TBD do not exist in verified form. They will be set by the baseline survey (a stage gate 0 condition), and outcome targets will be "
            "re-based within 30 days of the survey report. The concept note's 'reports submitted' indicator becomes a reporting covenant.", size=9)
    d.add_heading("8. Monitoring, evaluation and reporting", 1)
    bullets(d, ["Quarterly progress reports within 45 days of quarter end, using the Dashboard sheet of model.xlsx (planned vs actual, absorption, physical vs financial progress, KPI RAG, procurement, top risks).",
                "Third-party monitoring of sites in insecure areas each quarter, with geo-tagged photographs.",
                "Baseline (Q1–Q3), mid-term review (Q10) and endline impact survey (Q18–Q20) using the same household sample frame.",
                "A management information system linked to the grant payment platform and county veterinary records."])
    d.add_heading("9. Risk management during implementation", 1)
    para(d, "The Risk Register in model.xlsx is reviewed quarterly by the PCU and every six months by the Steering Committee. The five highest-scoring risks are shown on the Dashboard:")
    rows = [[t[1], t[0], str(int(t[2])), t[3], t[4]] for t in F["top_risks"]]
    table(d, ["Category", "Risk", "Score", "Residual", "Owner (role)"], rows, widths=[2.2, 7.6, 1.2, 2.2, 3.3], size=8, caption="Table 9. Top five risks", rag_col=3)
    path = os.path.join(ROOT, "docs", "02_Implementation_Plan.docx")
    d.save(path)
    return path


# =================================================================== MONITORING REPORT
def monitoring():
    d = new_doc("Quarterly Monitoring Report: Quarter 6",
                "Northern Kenya Smallholder Agriculture and Pastoral Resilience Project (redesigned Option B): April–June 2028 (simulated)",
                "Quarterly Monitoring Report", simulated=True)
    M = F["mon"]
    vt = M["var_tot"]
    db = F["dash"]
    q7 = F["disb"]["q"]["total"][6]
    d.add_heading("1. Summary", 1)
    callout(d, "Overall status: AMBER (SIMULATED data)", [
        ("Spending: ", f"Cumulative disbursement {usd(vt[1],2)} against a plan of {usd(vt[0],2)}, an absorption rate of {pct(vt[3])} (SIMULATED). "
                       f"In the quarter itself absorption was {pct(vt[7])}."),
        ("Outputs: ", f"Weighted physical progress {pct(M['phys'])} of end-of-project targets, against {pct(M['phys_plan'])} planned to date. "
                      f"Financial progress on investment components is {pct(M['fin_inv'])} (SIMULATED)."),
        ("Ratings: ", f"KPIs Red / Amber / Green = {db['rag']}. Procurement packages delayed two or more quarters: {int(db['procred'])} of {len(M['proc'])}."),
        ("Main issue: ", "Irrigation is well behind plan, after insecurity led to a failed tender in Turkana and Mandera and land agreements were delayed. Livestock outputs are ahead of plan."),
    ], fill="FFF2CC")
    para(d, "Data note: every 'actual' figure in this report is SIMULATED to demonstrate monitoring analysis. Planned figures come from the "
            "Option B plan in model.xlsx. The project itself is hypothetical.", size=9)
    d.add_heading("2. Financial progress against plan", 1)
    rows = []
    for k in COMPK:
        v_ = M["var"][k]
        rows.append([COMPN[k], f"{v_[0]:.2f}", f"{v_[1]:.2f}", f"{v_[2]:+.2f}", pct(v_[3]), f"{v_[5]:.2f}", f"{v_[6]:.2f}", pct(v_[7])])
    rows.append(["Total", f"{vt[0]:.2f}", f"{vt[1]:.2f}", f"{vt[2]:+.2f}", pct(vt[3]), f"{vt[5]:.2f}", f"{vt[6]:.2f}", pct(vt[7])])
    table(d, ["Component (USD m)", "Plan to date", "Actual to date (SIM.)", "Variance", "Absorption", "Q6 plan", "Q6 actual (SIM.)", "Q6 absorption"],
          rows, widths=[4.6, 1.7, 1.9, 1.6, 1.7, 1.5, 1.8, 1.7], bold_last=True, size=8,
          caption="Table 1. Disbursement against plan to end Q6. Actuals SIMULATED (model.xlsx, Monitoring Data)")
    fig(d, "mon_quarterly.png", "Figure 1. Planned vs actual disbursement by quarter (actuals SIMULATED)", width=14)
    fig(d, "mon_absorption.png", "Figure 2. Absorption by component to date (SIMULATED)", width=14)
    d.add_heading("3. Physical progress", 1)
    rows = []
    for kk in M["kpi"]:
        isp = kk[1] == "%"
        f_ = (lambda x: pct(x, 0)) if isp else (lambda x: num(x))
        rows.append([kk[0], f_(kk[2]), f_(kk[3]), f_(kk[4]), pct(kk[5], 0), kk[6]])
    table(d, ["KPI", "End target", "Target to date", "Actual (SIM.)", "Achievement", "RAG"], rows, widths=[6.4, 2, 2, 2, 2, 1.6], size=8,
          caption="Table 2. Key performance indicators to end Q6. Actuals SIMULATED; RAG: Green at least 90%, Amber at least 70%, Red below 70%", rag_col=5)
    fig(d, "mon_physfin.png", "Figure 3. Physical vs financial progress, investment components (SIMULATED)", width=11)
    para(d, f"Physical progress ({pct(M['phys'])}) is slightly ahead of financial progress ({pct(M['fin_inv'])}), a ratio of {db['ratio']:.2f}. That is a healthy "
            "sign that spending is producing outputs. Both lag the plan, however, and with "
            f"{pct(db['time'],0)} of the implementation period elapsed, the irrigation component is the main threat to the disbursement profile.")
    d.add_heading("4. Variance explanations", 1)
    vv = M["var"]
    bullets(d, [
        ("Irrigation (absorption " + pct(vv["b_irr"][3]) + ", Red). ", "Lot 2 of batch 1 (Turkana and Mandera) received no responsive bids. Contractors cited "
         "insecurity and an engineer's estimate below market rates. It is being re-tendered, with award forecast for Q7, three quarters late. Land and "
         "water-allocation agreements are complete for 6 of 10 batch 1 schemes. Two sites are on hold pending community consent. Design and supervision started one quarter late."),
        ("Crop productivity (" + pct(vv["b_crop"][3]) + ", Amber). ", "Grant payments slowed because the digital payment agent was contracted two quarters late, and the 30% "
         "co-payment proved hard for the poorest households after a poor long-rains season."),
        ("Livestock (" + pct(vv["b_liv"][3]) + ", Green). ", "Spending on plan and outputs ahead of plan (pastoral households reached " + pct(M["kpi"][2][5], 0) + " of the to-date target): vaccination campaigns were brought forward before the dry season, using the framework vaccine "
         "contract and the existing county cold chain. Synergy with DRIVE targeting helped reach households."),
        ("Capacity building (" + pct(vv["b_cap"][3]) + ", Amber). ", "Farmer field school enrolment was slower where grant rounds were delayed. Staff and CAHW training is on track."),
        ("Management (" + pct(vv["b_pm"][3]) + ", Green). ", "On plan. Slightly over in Q6 because of security escort costs."),
        ("Contingencies. ", "A small draw for security arrangements, within the allocation."),
    ])
    d.add_heading("5. Procurement status", 1)
    rows = [[p[0], f"{p[2]:.2f}", f"Q{int(p[3])}", f"Q{int(p[4])}", str(int(p[5])), p[6], p[7]] for p in M["proc"]]
    table(d, ["Package", "USD m", "Planned", "Actual / forecast", "Delay (Q)", "Status (SIM.)", "Flag"], rows,
          widths=[5.2, 1.3, 1.5, 1.8, 1.4, 4.1, 1.3], size=7.5, caption="Table 3. Procurement packages (status SIMULATED)", rag_col=6)
    d.add_heading("6. Issues and risks", 1)
    bullets(d, [
        ("Insecurity (R01): ", "Materialised in the lot 2 tender. Inherent rating remains High."),
        ("Land tenure (R02): ", "Two scheme sites await community consent. This risks the batch 1 completion date."),
        ("Grievances: ", f"{pct(M['kpi'][7][4],0)} resolved within 30 days against a 90% standard (SIMULATED). Most backlog cases concern grant beneficiary selection."),
        ("Gender: ", f"Women are {pct(M['kpi'][8][4],0)} of registered beneficiaries against a 40% target (SIMULATED)."),
        ("Economic case: ", "Each year of delay reduces Option B's ENPV (Appraisal Report, Table 14). The irrigation slippage is therefore material to value, not only to the timetable."),
    ])
    d.add_heading("7. Corrective actions", 1)
    table(d, ["#", "Action", "Owner (role)", "Due date", "Success measure"],
          [["1", "Re-tender lot 2 as two smaller lots with an updated engineer's estimate and security-escorted pre-bid site visits", "PCU Procurement Specialist", "31 Jul 2028", "At least 3 responsive bids"],
           ["2", "Escalate the two pending land agreements to the County Steering Group; offer alternative sites from the batch 2 shortlist", "County Coordinators (Turkana, Mandera)", "31 Aug 2028", "Agreements signed or sites replaced"],
           ["3", "Introduce a sliding-scale co-payment (10–30%) for households in the poorest registry quintile", "PCU Coordinator; County Agriculture", "15 Aug 2028", "Grant uptake at least 90% of round target"],
           ["4", "Clear the grievance backlog; add a county GRM focal point in Wajir and Mandera", "PCU Social Specialist", "30 Sep 2028", "At least 90% resolved within 30 days"],
           ["5", "Award the third-party monitoring contract and start site visits in Turkana and Mandera", "PCU M&E Specialist", "31 Jul 2028", "First TPM report in Q7"],
           ["6", "Prepare a reallocation note: if lot 2 fails again, move USD 1.0m to livestock water points (subject to the Steering Committee)", "PCU Coordinator", "30 Sep 2028", "Decision recorded"]],
          widths=[0.6, 7.2, 3.5, 2, 3.2], size=8, caption="Table 4. Corrective actions with owners and dates")
    d.add_heading("8. Outlook for next quarter (Q7: July–September 2028)", 1)
    para(d, f"Planned disbursement in Q7 is {usd(q7,2)} (model.xlsx, Disbursement). Without corrective action, irrigation will absorb no more than about half of its Q7 plan. "
            "With actions 1–3, absorption is expected to recover towards 80% by Q8 (ASSUMPTION; forecast, not data). Key Q7 milestones: lot 2 re-tender "
            "published; batch 2 feasibility consultant mobilised; second grant round paid; first TPM report. The mid-term review at Q10 should test "
            "whether the irrigation scale (18 schemes) is still achievable, or whether a reallocation towards livestock, the stronger component, is justified.")
    path = os.path.join(ROOT, "docs", "04_Quarterly_Monitoring_Report_Q6.docx")
    d.save(path)
    return path


if __name__ == "__main__":
    for fn in (appraisal, implementation, monitoring):
        print("written", fn())
