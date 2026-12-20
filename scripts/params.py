"""Master list of model INPUTS (not results).

Every input carries a label: SOURCED (with source id from research/sources.md),
ASSUMPTION (with rationale) or SIMULATED. build_model.py writes these into the
Assumptions sheet; export_assumptions.py writes assumptions.csv from the same list,
so the two can never drift apart. All RESULTS are computed by Excel formulas in model.xlsx.
"""

ACCESS = "2026-12-20"
OPTS = ["A", "B", "C"]
OPT_NAMES = {
    "A": "Option A: Concept note as proposed",
    "B": "Option B: Redesigned full project (recommended scenario)",
    "C": "Option C: Smaller phased Phase 1 (3 counties)",
}

# ---------------------------------------------------------------- scalar inputs
# (id, key, parameter, unit, value, label, source/rationale, url)
GENERAL = [
    ("E01", "rate", "Economic discount rate (real)", "%", 0.10, "ASSUMPTION",
     "The Kenyan national EOCK/SDR exists (National Parameters report, 2021) but its value could not be read (S4). "
     "10% real is a conventional hurdle rate for public agricultural investment in lower-middle-income countries. "
     "Tested at 6% and 12%. Replace with the official Treasury value when it has been verified.", ""),
    ("E02", "rate_low", "Alternative low discount rate (real)", "%", 0.06, "ASSUMPTION",
     "Low-end social discount rate sensitivity test.", ""),
    ("E03", "rate_high", "Alternative high discount rate (real)", "%", 0.12, "ASSUMPTION",
     "High-end test. For reference, the AfDB SIVAP Kenya appraisal reported its financial NPV at 12% (S25); its economic rate was not read.", ""),
    ("E04", "scf", "Standard conversion factor (financial to economic costs)", "ratio", 0.90, "ASSUMPTION",
     "Removes taxes and duties (about 10%) from financial costs. The official Kenyan SCF could not be read (S4).", ""),
    ("E05", "phys_cont", "Physical share of contingencies included in economic cost", "%", 0.50, "ASSUMPTION",
     "Price contingencies reflect inflation and are excluded from a constant-price economic analysis. The physical share is a real resource cost.", ""),
    ("E06", "residual", "Residual value of irrigation works in final year (share of capex)", "%", 0.20, "ASSUMPTION",
     "Works have a 25 to 30 year life, so about 20% of value remains after 20 years, net of the replacement in year 13.", ""),
    ("E07", "start_year", "First implementation year (calendar)", "year", 2027, "ASSUMPTION",
     "Earliest plausible start after appraisal, negotiation and effectiveness. Hypothetical.", ""),
    ("E08", "horizon", "Analysis period", "years", 20, "ASSUMPTION",
     "5 years of implementation plus 15 years of operation, matching the economic life of small irrigation works before major rehabilitation.", ""),
    ("E09", "fx", "Exchange rate", "KES per USD", 130.1, "SOURCED",
     "CBK Weekly Bulletin, 10 Dec 2026 rate (S18).",
     "https://centralbank.go.ke/wp-content/uploads/documents/Weekly-CBK-Bulletin-December-11-2026.pdf"),
    ("E10", "fx_shock", "Exchange-rate stress: KES depreciation", "%", 0.15, "ASSUMPTION",
     "Stress test for the KES cost of debt service and of imported inputs. The KES moved about 2% a year in 2025-26 (S18), but larger past swings justify 15%.", ""),
    # irrigation
    ("I01", "ha_scheme", "Command area per small-scale scheme", "ha", 150, "ASSUMPTION",
     "Not stated in the concept note. 150 ha implies about USD 5,000/ha at USD 750k, a typical cost for ASAL river-diversion or pumped schemes with intake works. Requires feasibility study.", ""),
    ("I02", "cost_new", "Cost per new scheme", "USD m", 0.75, "SOURCED",
     "Concept note unit cost (concept-note.md, reconstructed from brief).", ""),
    ("I03", "cost_rehab", "Cost per rehabilitation or expansion scheme", "USD m", 0.50, "ASSUMPTION",
     "AICD (2008) puts rehabilitation at about USD 1,900/ha in 2008 prices (S30). About 1.5x inflation and a remote-ASAL premium give about USD 3,300/ha x 150 ha.", ""),
    ("I04", "irr_yield", "Irrigated cereal-equivalent yield", "t/ha/season", 4.0, "ASSUMPTION",
     "Lower end of the Katilu (Turkana) pilot maize yield of about 4-8 t/ha (S29, press source).", ""),
    ("I05", "irr_price", "Farm-gate price, cereal equivalent", "USD/t", 300, "ASSUMPTION",
     "About KES 39,000/t (KES 3,500 per 90 kg bag). Not verified against current NCPB or market prices.", ""),
    ("I06", "irr_cost", "Production cost per irrigated season", "USD/ha", 600, "ASSUMPTION",
     "Seed, fertiliser, labour, fuel or water fee. Half of gross revenue at base yield. Needs farm-budget survey.", ""),
    ("I07", "irr_ci", "Cropping intensity (seasons per year)", "ratio", 1.6, "ASSUMPTION",
     "Two seasons are possible, reduced for water shortage and fallow.", ""),
    ("I08", "irr_without", "Without-project net margin on the same land", "USD/ha/yr", 60, "ASSUMPTION",
     "Grazing or flood-recession cropping foregone.", ""),
    ("I09", "om_irr", "Irrigation O&M cost (share of capex per year)", "%", 0.03, "ASSUMPTION",
     "Typical 2-4% range for small schemes. Evidence of weak cost recovery (S31) means it must be budgeted.", ""),
    ("I10", "repl_year", "Year of pump and equipment replacement", "year no.", 13, "ASSUMPTION",
     "Pumps and gates have a 8-10 year life after completion in years 2-4.", ""),
    ("I11", "repl_share", "Replacement cost (share of irrigation capex)", "%", 0.20, "ASSUMPTION",
     "Mechanical and electrical share of scheme cost.", ""),
    # crop
    ("K01", "crop_adopt", "Share of crop beneficiaries sustaining adoption", "%", 0.60, "ASSUMPTION",
     "Partial adoption is typical for input and matching-grant programmes in drought-prone areas.", ""),
    ("K02", "crop_ramp1", "Benefit realised in first year after support", "%", 0.50, "ASSUMPTION",
     "Learning and seasonal timing.", ""),
    ("K03", "crop_decay", "Post-project annual decay of crop benefits", "%", 0.10, "ASSUMPTION",
     "Dis-adoption once subsidised inputs end.", ""),
    # livestock
    ("L01", "liv_inc", "Incremental net benefit per adopting pastoral household", "USD/yr", 110, "ASSUMPTION",
     "Lower mortality from vaccination and fodder, plus better offtake prices. About 3-4% of an indicative herd value. Requires baseline herd data (S27 not read).", ""),
    ("L02", "liv_adopt", "Share of pastoral beneficiaries sustaining benefit", "%", 0.70, "ASSUMPTION",
     "Animal-health services have higher uptake than input packages.", ""),
    ("L03", "liv_decay", "Post-project annual decay of livestock benefits", "%", 0.05, "ASSUMPTION",
     "Community animal-health workers (CAHWs) and fee-based vet services partly persist.", ""),
    ("L04", "liv_om", "O&M of livestock infrastructure after project (share of component)", "%", 0.02, "ASSUMPTION",
     "Water points, holding grounds and fodder stores.", ""),
    # ramp
    ("R01", "ramp", "Irrigation ramp-up (years 1-4 after completion)", "%", [0.25, 0.50, 0.75, 1.00], "ASSUMPTION",
     "Water User Association (WUA) formation, land preparation and learning.", ""),
    # sensitivity
    ("S01", "cost_up", "Sensitivity: cost overrun", "%", 0.20, "ASSUMPTION", "Specified in brief.", ""),
    ("S02", "ben_down", "Sensitivity: benefit shortfall", "%", 0.20, "ASSUMPTION", "Specified in brief.", ""),
    ("S03", "dr_year", "Severe drought year (project year)", "year no.", 7, "ASSUMPTION",
     "Year 7 (2033). The region has had repeated severe droughts (S32); timing is illustrative.", ""),
    ("S04", "dr_crop", "Drought loss: crop benefits", "%", 0.80, "ASSUMPTION", "Rain-fed crop failure.", ""),
    ("S05", "dr_liv", "Drought loss: livestock benefits", "%", 0.50, "ASSUMPTION", "Herd mortality and distress sales.", ""),
    ("S06", "dr_irr", "Drought loss: irrigation benefits", "%", 0.30, "ASSUMPTION", "Reduced river flows.", ""),
    # debt
    ("D01", "maturity", "Credit maturity", "years", 25, "SOURCED",
     "IDA21 blend terms extract (S15; V2, garbled, needs confirmation).",
     "https://thedocs.worldbank.org/en/doc/45848f4b32bdefb1317a37feb9aba4c1-0410012026/related/IDA21-Terms-effective-07-01-2026.pdf"),
    ("D02", "grace", "Grace period", "years", 5, "SOURCED", "As D01 (S15).",
     "https://thedocs.worldbank.org/en/doc/45848f4b32bdefb1317a37feb9aba4c1-0410012026/related/IDA21-Terms-effective-07-01-2026.pdf"),
    ("D03", "int_rate", "Interest rate plus service charge (all-in)", "%", 0.02, "ASSUMPTION",
     "The IDA21 blend interest and service charge could not be read (S15). 2.0% all-in is an indicative placeholder.", ""),
    # baseline
    ("B01", "base_inc", "Indicative baseline net farm and livestock income per target household", "USD/yr", 650, "ASSUMPTION",
     "PLACEHOLDER. No verified county household income data. Used only to show the scale of the no-project case. Does NOT affect NPV.", ""),
    ("B02", "qw", "Quarterly disbursement weights within a year (Q1-Q4)", "%", [0.15, 0.25, 0.25, 0.35], "ASSUMPTION",
     "Back-loaded within each year (procurement cycles, dry-season works).", ""),
]

# ------------------------------------------------------- option-specific scalars
# key -> (id, parameter, unit, {A,B,C}, label, rationale)
OPTION = [
    ("O01", "b_crop", "Budget: crop productivity", "USD m", {"A": 21.0, "B": 10.5, "C": 5.0}, "SOURCED (A) / ASSUMPTION (B, C)",
     "A: concept note, 10,500 x about USD 2,000. B/C: smaller matching-grant package of about USD 450/HH with 30% beneficiary co-payment, reaching more households."),
    ("O02", "b_irr", "Budget: small-scale irrigation (incl. WUA/O&M set-up)", "USD m", {"A": 15.0, "B": 12.0, "C": 6.0}, "SOURCED (A) / ASSUMPTION (B, C)",
     "A: 20 new schemes x 0.75. B: 6 new x 0.75 + 12 rehabilitation x 0.50 + 1.5 WUA/catchment. C: 3 new + 6 rehab + 0.75."),
    ("O03", "b_liv", "Budget: livestock and pastoral resilience", "USD m", {"A": 0.0, "B": 11.0, "C": 5.5}, "ASSUMPTION",
     "Absent from the concept note. B/C: animal health and CAHWs, fodder, water points, market linkages; about USD 305 per pastoral HH."),
    ("O04", "b_cap", "Budget: training and capacity building", "USD m", {"A": 9.0, "B": 5.0, "C": 2.5}, "SOURCED (A) / ASSUMPTION (B, C)",
     "A: 12,000 x USD 750. B: 20,000 FFS farmers x USD 150 + 800 staff/CAHWs x USD 2,500."),
    ("O05", "b_pm", "Budget: project management, M&E, E&S and security", "USD m", {"A": 5.0, "B": 6.5, "C": 3.5}, "SOURCED (A) / ASSUMPTION (B, C)",
     "A: 10%. B: 13%, adding third-party monitoring, E&S specialists, security management and baseline and impact surveys."),
    ("O06", "b_cont", "Budget: contingencies (physical + price)", "USD m", {"A": 0.0, "B": 5.0, "C": 2.5}, "SOURCED (A) / ASSUMPTION (B, C)",
     "Concept note has none. B/C: about 11% of base cost."),
    ("O07", "func", "Share of irrigated area functioning", "%", {"A": 0.75, "B": 0.85, "C": 0.85}, "ASSUMPTION",
     "A has no O&M or WUA provision, so a higher failure rate is assumed. B/C fund WUAs and an O&M plan."),
    ("O08", "crop_inc", "Incremental net benefit per adopting crop HH", "USD/yr", {"A": 200, "B": 180, "C": 180}, "ASSUMPTION",
     "A's larger package gives slightly more per HH. Diminishing returns."),
    ("O09", "recurrent", "Post-project recurrent cost (extension, animal health, county)", "USD m/yr", {"A": 0.20, "B": 0.35, "C": 0.18}, "ASSUMPTION",
     "Sustaining extension and CAHW services after closure."),
    ("O10", "counterpart", "Counterpart in-kind contribution (GoK and counties), whole project", "USD m", {"A": 2.5, "B": 2.5, "C": 1.5}, "ASSUMPTION",
     "Staff time, offices, land. Not in the USD 50m but a real economic cost. The concept note shows none."),
    ("O11", "farm_trainees", "Farmers trained", "number", {"A": 12000, "B": 20000, "C": 10000}, "SOURCED (A) / ASSUMPTION (B, C)", "See O04."),
    ("O12", "staff_trainees", "Staff, extension workers and CAHWs trained", "number", {"A": 200, "B": 800, "C": 400}, "SOURCED (A) / ASSUMPTION (B, C)", "See O04."),
]

# -------------------------------------------------------- phasing vectors Y1..Y5
VECTORS = [
    ("V01", "new", "New irrigation schemes completed", "number",
     {"A": [0, 4, 8, 8, 0], "B": [0, 1, 3, 2, 0], "C": [0, 1, 1, 1, 0]}, "SOURCED (A total) / ASSUMPTION (phasing)"),
    ("V02", "rehab", "Rehabilitation/expansion schemes completed", "number",
     {"A": [0, 0, 0, 0, 0], "B": [0, 4, 4, 4, 0], "C": [0, 2, 2, 2, 0]}, "ASSUMPTION"),
    ("V03", "crop_hh", "Crop households supported (new each year)", "HH",
     {"A": [1500, 3000, 3000, 3000, 0], "B": [3000, 6000, 7000, 7000, 0], "C": [1500, 3000, 3500, 3500, 0]}, "SOURCED (A total) / ASSUMPTION (phasing)"),
    ("V04", "liv_hh", "Pastoral households supported (new each year)", "HH",
     {"A": [0, 0, 0, 0, 0], "B": [5000, 10000, 11000, 10000, 0], "C": [2500, 5000, 5500, 5000, 0]}, "ASSUMPTION"),
]
PROFILES = [
    ("P01", "p_irr", "Disbursement profile: irrigation", [0.10, 0.25, 0.35, 0.25, 0.05]),
    ("P02", "p_cap", "Disbursement profile: capacity building", [0.15, 0.25, 0.25, 0.20, 0.15]),
    ("P03", "p_pm", "Disbursement profile: project management", [0.22, 0.20, 0.19, 0.19, 0.20]),
    ("P04", "p_cont", "Disbursement profile: contingencies", [0.00, 0.15, 0.35, 0.35, 0.15]),
]

COMPONENTS = [("b_crop", "Crop productivity"), ("b_irr", "Small-scale irrigation"),
              ("b_liv", "Livestock & pastoral resilience"), ("b_cap", "Training & capacity building"),
              ("b_pm", "Project management, M&E, E&S"), ("b_cont", "Contingencies")]
