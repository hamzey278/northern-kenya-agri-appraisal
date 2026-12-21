# Northern Kenya Agriculture & Pastoral Resilience: Investment Appraisal Case Study

> **Independent portfolio project.** This is **not** an approved or funded World Bank or Government of Kenya project. It uses no official logos and invents no officials, approvals or reference numbers. Every input is labelled **SOURCED**, **ASSUMPTION** or **SIMULATED**, and all monitoring "actuals" are **SIMULATED**.

## Case study in one page

**The ask.** Appraise a USD 50m concept to raise the productivity, incomes and resilience of smallholder farmers and pastoralists in Turkana, Marsabit, Isiolo, Wajir and Mandera. Then produce the documents an Investment Officer would need: appraisal report, implementation plan, dashboard and quarterly monitoring report.

**What the review found.** The concept's objective names pastoralists but funds no livestock activity. Its indicators are outputs only, with no baselines. It has no contingency, counterpart or O&M budget. It omits insecurity, land, water-conflict and exchange-rate risk. Its unit costs do not hold up: about USD 2,000 per farmer returns about USD 0.33 per dollar, and new irrigation at an implied USD 5,000/ha needs a margin of about USD 1,409/ha a year to break even. Twenty issues are logged in [issues-log.md](issues-log.md).

**Options appraised** (20 years, 10% real, constant 2026 USD; source: `model.xlsx`):

| | A: concept note | B: redesign (USD 50m) | C: phased Phase 1 (USD 25m) | Do-nothing |
|---|---|---|---|---|
| ENPV @10% | USD -24.9m | USD -5.9m | USD -3.1m | 0 |
| EIRR | < 0% | 6.9% | 6.8% | n/a |
| BCR | 0.38 | 0.85 | 0.84 | n/a |
| ENPV @6% | USD -23.4m | USD 2.3m | USD 1.0m | 0 |

**Recommendation: REDESIGN.** The analysis, not a presumption of approval, decides it. The concept is not financed as proposed. The redesign adds livestock, uses smaller matching grants for more households, prioritises rehabilitation over new schemes, and funds O&M, contingency and third-party monitoring. It reaches 5.6 times as many households, and each of its components returns more than its direct cost (BCR 1.0–1.5). Shared overheads still keep the project as a whole below a 10% hurdle. It should be re-appraised as a phased Phase 1 once four things are done: the official Kenyan discount rate is confirmed, scheme feasibility studies are complete, baselines are verified, and a duplication map with DRIVE, FLLoCA, NAVCDP and HSNP exists. It would break even with about USD 1.25m a year of extra benefits, roughly the scale of benefits left unvalued (food security, avoided drought response).

**Simulated quarter (Q6).** Absorption is 77% (Amber). Irrigation is at 47% after a failed tender in insecure counties, while livestock is on plan. Six corrective actions have named role owners and dates.

## Deliverables

| # | Deliverable | File |
|---|---|---|
| 1 | Project Appraisal Report (16 pp) | `docs/01_Project_Appraisal_Report.docx` (+ PDF) |
| 2 | Five-year Implementation Plan (+ Gantt sheet) | `docs/02_Implementation_Plan.docx` (+ PDF); `model.xlsx` › Gantt |
| 3 | Financial & Physical Performance Dashboard | `model.xlsx` › Dashboard; `docs/pdf/03_Dashboard.pdf` |
| 4 | Quarterly Monitoring Report, Q6 (5 pp, SIMULATED) | `docs/04_Quarterly_Monitoring_Report_Q6.docx` (+ PDF) |
| | Financial model (single source of truth) | `model.xlsx`: 12 sheets, 5,601 live formulas |
| | Research, critique, inputs, plan | `research/sources.md`, `issues-log.md`, `assumptions.csv`, `PLAN.md` |
| | Power BI pack: 16 star-schema tables, about 40 DAX measures, theme, five-page build guide and previews | `powerbi/` (see `powerbi/README.md`) |
| | Verification | `verification/VERIFICATION.md` |

## Methods

- **Kenyan PIM framing.** The project is positioned in the PFM (PIM) Regulations 2022 cycle (concept, pre-feasibility, feasibility, appraisal, PIMIS) and aligned with MTP IV/BETA and the five 2023–27 CIDPs.
- **Cost-benefit analysis.** The model compares with-project and no-project cases over 20 years. Costs are converted to economic prices with a conversion factor, physical contingency only, and counterpart costs included. O&M, recurrent costs, pump replacement and residual value are included. Benefits are built up in cohorts (irrigation ramp-up, adoption and post-project decay). The model reports NPV, EIRR, BCR, switching values and indicative component BCRs.
- **Sensitivity.** Scenarios cover costs +20%, benefits −20%, 1- and 2-year delays, a severe drought year, a combined downside, and 6% and 12% discount rates. Every scenario recomputes the full 20-year stream with live formulas.
- **Affordability.** A debt-service schedule on indicative blend-type terms, the grant element, a KES depreciation stress test, and the post-project recurrent burden, set against Kenya's high debt-distress rating.
- **Delivery.** RACI matrix, staffing, procurement plan, stage gates, a results framework whose targets are formulas from the phasing inputs, a risk register (16 risks, inherent and residual), and a red/amber/green (RAG) dashboard.
- **Power BI.** The same figures feed a Power BI pack: a star schema, DAX measures with a live discount-rate slider, and a colour-blind-checked theme. A `.pbix` is not included because Power BI Desktop is Windows-only and could not be tested here.
- **Reproducible pipeline.** `params.py` builds `model.xlsx`, which LibreOffice recalculates. `figures.json` is extracted from the recalculated workbook and feeds both the charts and the documents. Two scripted checks follow. Run `./run_all.sh` to repeat the whole sequence.
- **Verification.** Zero formula errors. An independent Python recomputation matches the workbook on 72/72 checks. A 238-point consistency and labelling check passes (including the Power BI data), and a mutation test showed the checker catches a wrong figure. Every page was rendered to PDF and inspected.

## Limitations

1. **The source access was limited.** Primary sites (Treasury, KNBS, World Bank documents) were blocked in the build environment, so sources were checked only through search extracts (status V2/V3 in `sources.md`). The official Kenyan EOCK, county poverty and livestock baselines, and the FY2027 IDA terms are **unverified**.
2. **The decision depends on the discount rate.** Option B passes at 6% and fails at 10%.
3. **Most benefit parameters are reasoned assumptions, not field data.** These include scheme area, irrigated margin, adoption and the pastoral benefit.
4. **The concept note was reconstructed** from the brief, because no original was supplied.
5. **Monitoring data are synthetic.** Food security, nutrition, conflict and avoided humanitarian costs are not valued.
6. **Rendering was checked in LibreOffice only.** Word may paginate slightly differently.

## Interview questions to prepare for

1. Why did you recommend *redesign* rather than *finance with conditions* or *reject*, and what evidence would change your recommendation?
2. How did you choose the 10% discount rate and the 20-year period? What happens to your decision if Treasury's official EOCK is 8%?
3. Each component of Option B has a BCR above 1, yet the project's BCR is 0.85. Explain why, and what you would do about it.
4. How did you test the USD 750k-per-scheme and USD 2,000-per-farmer unit costs without a command area or a cost breakdown?
5. How would you avoid duplicating DRIVE and FLLoCA in the same counties while still serving pastoralists?
6. Kenya is at high risk of debt distress. Is a concessional credit with a grant element of about 50% still justified here? What would you ask Treasury?
7. In the Q6 report, physical progress runs ahead of financial progress overall, while irrigation lags badly. Talk me through your corrective actions and when you would trigger a reallocation.
8. Which of your inputs are you least confident in, how did you label them, and how would you verify them in the first 90 days?

## Reproduce

```bash
pip install openpyxl python-docx matplotlib numpy numpy-financial   # LibreOffice + poppler-utils also required
RECALC=/path/to/recalc.py ./run_all.sh   # recalc.py: LibreOffice headless recalculation helper
```
