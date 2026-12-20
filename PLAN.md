# Work plan

## Scope

This portfolio case study appraises a hypothetical USD 50m agriculture and resilience project in Turkana, Marsabit, Isiolo, Wajir and Mandera. It is **not** an approved or funded World Bank or Government of Kenya project.

## Phase 1: review and research ✅

- [x] Reconstruct `concept-note.md` from the brief, because no original was supplied, and freeze it.
- [x] Critique it in `issues-log.md` (20 issues).
- [x] Research primary sources and record them in `research/sources.md`, each with a verification status. The network sandbox blocked the main Kenyan and World Bank hosts, so most items are V2 or V3.
- [x] Write `assumptions.csv`. It is generated from `scripts/params.py`, the same list that feeds the workbook.

**Decision points the user would normally approve.** The user asked to run straight through, so I applied these defaults:

| Question | Default applied |
|---|---|
| Five counties | Turkana, Marsabit, Isiolo, Wajir, Mandera |
| Discount rate | 10% real (ASSUMPTION); 6% and 12% tested |
| Analysis period | 20 years (2027–2046) |
| Options | A concept note · B redesign (USD 50m reallocation) · C phased USD 25m Phase 1 · do-nothing |
| Financing | Credit on blend-type terms; interest rate is an ASSUMPTION |
| Simulated quarter | Project Q6 (Apr–Jun 2028) |

## Phase 2: model (`model.xlsx`) ✅

- `scripts/build_model.py` writes every result as a live formula.
- LibreOffice recalculates the workbook (`recalc.py`), with 0 errors required.
- Sheets: Cover, Assumptions, Budget, Disbursement, Costs and Benefits, Results, Sensitivity, Gantt, Risk Register, Results Framework, Monitoring Data, Dashboard.

## Phase 3: documents ✅

- `scripts/extract_figures.py` reads the recalculated workbook into `figures.json`. This is the only route by which numbers reach the documents.
- `scripts/charts.py` draws the PNG charts from `figures.json`.
- `scripts/build_docs.py` writes:
  - `docs/01_Project_Appraisal_Report.docx`
  - `docs/02_Implementation_Plan.docx`
  - `docs/04_Quarterly_Monitoring_Report_Q6.docx`
- Document 3, the Dashboard, is the `Dashboard` sheet in `model.xlsx`, also rendered to PDF.

## Phase 4: verification ✅

1. Recalculate the workbook and require 0 formula errors.
2. `verification/independent_check.py` recomputes NPV, EIRR and BCR from the raw inputs in pure Python, without reading the workbook's results, and compares.
3. `verification/consistency_check.py` checks that the key figures in the documents match `model.xlsx`, and that every simulated table and figure is labelled.
4. Render the documents to PDF (LibreOffice), rasterise them, and inspect every page visually.
5. Record the results in `verification/VERIFICATION.md`.

## Run order

```bash
python scripts/build_model.py
python <xlsx-skill>/scripts/recalc.py model.xlsx 90
python scripts/export_assumptions.py
python scripts/extract_figures.py
python scripts/charts.py
python scripts/build_docs.py
python verification/independent_check.py
python verification/consistency_check.py
bash verification/render.sh
```
