# Phase 4 verification report

Run with `./run_all.sh`. Re-running it regenerates every artefact and repeats every check below.

## Summary

| # | Check | Result | Evidence |
|---|---|---|---|
| 1 | Workbook recalculates with zero formula errors | **PASS**: 5,601 formulas, 0 errors (LibreOffice) | `recalc_result.json` |
| 2 | NPV, EIRR and BCR recomputed independently in Python from raw inputs and compared with the workbook, for all options and all 9 sensitivity scenarios, plus switching values and debt service | **PASS**: 72/72 within 1e-6 | `independent_check_results.md` |
| 3 | Key figures match across workbook, documents, README and issues log (budget by year and component, results, sensitivities, affordability, monitoring KPIs); figures.json matches a fresh workbook read | **PASS**: part of 238/238 | `consistency_check_results.md` |
| 4 | All simulated data labelled (monitoring tables, figures, chart titles, workbook sheets, cover, footer) | **PASS**: part of 238/238 | `consistency_check_results.md` |
| 5 | Disclaimer on every cover, every footer and every sheet; no invented project IDs or credit numbers; no logos (images are analyst charts only) | **PASS** | `consistency_check_results.md` |
| 6 | Every cited source ID exists in `research/sources.md` | **PASS** | `consistency_check_results.md` |
| 7 | `concept-note.md` unchanged (SHA-256 frozen) | **PASS** | `concept_note.sha256` |
| 8 | Documents rendered to PDF and every page inspected visually | **PASS after fixes** (see below) | `docs/pdf/` |
| 9 | Citation-to-claim audit | **PARTIAL**: supported by search extracts, primary text not read (see below) | this file |
| 10 | Checker sensitivity (mutation test): a deliberately altered ENPV in figures.json | **Detected** (2 failures raised) | run log |
| 11 | Power BI pack: every monitoring, KPI and procurement row labelled SIMULATED; ENPV recomputed from the CSVs with the DAX discounting logic matches the model for A, B and C at 10% and 6%; absorption matches the dashboard; the builder also asserts that every year's cost, benefit and net flow and the budget totals match | **PASS**: 17 checks, part of 238/238 | `consistency_check_results.md` |
| 12 | Power BI preview pages (5) rendered and inspected visually | **PASS after fixes**: clipped axis labels, a legend over bars, status tags colliding with card titles, an unreadable schedule (moved to its own page) | `powerbi/preview/` |

Page counts: Appraisal Report 16 (target 15–20), Implementation Plan 6, Dashboard 1, Monitoring Report 5 (target 5–7).

## Defects found and fixed during testing

| ID | Found by | Defect | Fix |
|---|---|---|---|
| MV-01 | recalc | 1,536 `#VALUE!` errors. Vector inputs (ramp-up, quarterly weights) overwrote the label column, so INDEX read text. | Labels moved to columns I–J. Recalculated: 0 errors. |
| MV-02 | result review | Excel IRR returned a spurious root (-196%) for Option A's combined downside, where every net flow is negative. | EIRR shows "< 0%" when undiscounted net flows sum to 0 or less. The Python check applies the same rule. |
| MV-03 | visual check | Word table column widths were ignored by LibreOffice, so columns were evenly split and the first column cramped. | Explicit grid widths and `autofit = False`. |
| MV-04 | visual check | Text cells beginning with a digit (e.g. "16-risk register") were right-aligned as if numbers. | Alignment now uses a strict numeric-pattern test. |
| MV-05 | visual check | Gantt chart title clipped, task labels truncated, x-axis crowded. | Wider figure, year axis on top, shortened labels. |
| MV-06 | visual check | Risk map IDs overprinted where several risks share a cell. | IDs stacked in lines of three, centred. |
| MV-07 | visual check | Net-benefit chart showed fractional years (2027.5). Budget chart category labels overlapped. | Integer year ticks; wrapped labels. |
| MV-08 | visual check | Dashboard SIMULATED banner clipped at column A. Percentage KPIs shown as 0.20. | Banner merged across A:H; per-row percentage format. |
| MV-09 | visual check | Workbook PDF ran to 70 pages. The Dashboard was not available as a standalone document. | Landscape, fit-to-width page setup (18 pages). The Dashboard is extracted to `03_Dashboard.pdf`. |
| MV-10 | render script | `grep -q` under `pipefail` caused SIGPIPE, so the Dashboard page was not detected. | Text captured into a variable before matching. |
| MV-11 | citation audit | The 12% SIVAP rate was described as an appraisal rate, but it is the financial NPV rate. | Wording corrected (params E03). |
| MV-12 | citation audit | Two claims had no source: county reliance on transfers, and the constitutional devolution of agriculture. | Labelled as analyst knowledge, not verified. |
| MV-13 | number audit | The issues log quoted Option A crop return as "about 0.4". The model gives 0.33. | Added a memo component BCR row in Results; text now cites 0.33. |

## Citation-to-claim audit

The primary documents could not be opened: the network sandbox blocked treasury.go.ke, knbs.or.ke and the World Bank document servers. "Supported" below means the claim matches the search-engine extract of the cited document. It does not mean the primary text was read.

| Source | Claim in documents | Supported? |
|---|---|---|
| S1–S3 | PIM Regulations 2022 = LN 54/2022; project-cycle stages; PIMIS pipeline definition; PIM Unit gatekeeping | Yes (extract) |
| S4 | National Parameters report and appraisal manual exist and cover EOCK | Yes (existence only). The **value is NOT claimed** |
| S5 | Thresholds not found | Correctly stated as not found |
| S6 | MTP IV aligned to BETA; agriculture is the first core pillar; livestock and crop value chains | Yes (extract) |
| S7–S11 | Each CIDP 2023–2027 exists with agriculture/livestock sections; Wajir FSP priorities; Marsabit CCAP measures | Yes (extract); programme content not read, as the report says |
| S12 | ESF approval and effective dates; 10 standards; ESS1/2/3/8/9/10 subjects | Yes (extract) |
| S13 | ESS4–ESS7 subjects | **Not verified**: labelled NV in Table 16 |
| S14 | Kenya listed as blend in FY2024 | Yes (extract); FY2027 status unconfirmed, as stated |
| S15 | 25-year maturity, 5-year grace | **Weak**: extract garbled; flagged in the report |
| S17 | DSA Oct 2024: high risk; debt about 72% of GDP at end-FY2022/23 | Yes (extract) |
| S18 | KES 130.1/USD on 10 Dec 2026 | Yes (CBK bulletin extract: 130.13) |
| S19 | DRIVE covers 21 ASAL counties including all five | Yes (Kenyan government extract); counts differ between sources, as noted |
| S20 | HSNP in Turkana, Marsabit, Mandera, Wajir | Yes (extract) |
| S21–S23 | FLLoCA, NAVCDP, KCSAP status | Partial; stated with uncertainty |
| S26 | County poverty rates (conflicting) | Yes as extracts; conflict disclosed; not used in model |
| S29 | Turkana pilot maize 4–8 t/ha; base yield at the lower end | Yes (press extract; analyst unit conversion) |
| S30 | AICD 2008 ~USD 1,000/ha new, ~1,900/ha rehab | Yes (extract) |
| S31 | Weak O&M cost recovery in small schemes | Yes (extract) |
| S32 | 180,000 people in IPC 4 across four counties | Yes (extract; WFP document date not confirmed) |

## What remains uncertain

1. **The decision depends on the discount rate.** Option B's EIRR is 6.9%. The official Kenyan EOCK could not be read. If it is about 7% or lower, Option B passes and the recommendation would move towards "finance with conditions".
2. **The benefit parameters are assumptions.** These include the 150 ha command area, the USD 900/ha incremental margin, the USD 110 pastoral benefit and the adoption rates. The switching values (benefits +17.8%, margin about USD 1,409/ha, pastoral benefit about USD 160) show how far each would have to move.
3. **Baselines do not exist in verified form.** Poverty extracts conflict, and the census livestock values were not read.
4. **The IDA terms for Kenya in FY2027** (classification, interest and service charge) are unverified.
5. **The concept note was reconstructed** from the brief. An original sponsor document might differ.
6. **The visual check covered LibreOffice renders only.** Microsoft Word may paginate slightly differently. The workbook's formulas use only Excel-2007-era functions, so it should open cleanly in Excel. This was not tested in Excel itself.
