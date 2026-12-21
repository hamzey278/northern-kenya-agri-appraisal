# Power BI pack

> **Independent portfolio case study.** It is not an approved or funded World Bank project. All monitoring "actuals" are **SIMULATED**, and every monitoring row carries `DataStatus = SIMULATED`.

This folder holds everything needed to build an interactive Power BI report from the appraisal model. The pipeline generates all of it from `model.xlsx` (via `scripts/figures.json`), so it always matches the Word reports and the workbook.

| File | What it is |
|---|---|
| `data/*.csv` | 16 star-schema tables: 4 dimensions and 12 facts |
| `measures.dax` | About 40 DAX measures, including a live ENPV and BCR that recompute when the discount-rate slider moves |
| `theme.json` | Report theme with a colour-blind-checked palette and fixed red/amber/green status colours |
| `preview/*.png` | Mock-ups of the five report pages, rendered in Python from the same CSVs. **These are not Power BI screenshots** |

**Why there is no `.pbix` file.** Power BI Desktop runs only on Windows, and this project was built on Linux. A `.pbix` file I couldn't open or test would be unverifiable, so the pack ships the data model, measures, theme and a page-by-page specification instead. Building the report takes about an hour in Power BI Desktop.

## Data model

```
DimOption (OptionKey) ──< FactBudget, FactCashFlow, FactResults, FactSensitivity, FactComponentBCR
DimComponent (ComponentKey) ──< FactBudget, FactMonitoring
DimYear (Year) ──< FactBudget, FactCashFlow
DimQuarter (QuarterKey) ──< FactMonitoring
Standalone: FactKPI, FactProcurement, FactRisk, FactGantt, FactResultsFramework, FactAffordability
```

All relationships are one-to-many, single direction, from dimension to fact.

| Table | Grain | Key columns |
|---|---|---|
| FactCashFlow | option × year × cost/benefit line | `FinancialUSDm`; `EconomicNetUSDm` (costs × 0.9 conversion factor, shown negative) |
| FactBudget | option × component × year | `USDm` |
| FactResults | option | ENPV at 10% and 6%, EIRR, BCR, switching values, rank |
| FactSensitivity | scenario × option | ENPV, EIRR |
| FactMonitoring | quarter × component | `PlannedUSDm`; `ActualUSDm` (**SIMULATED**); quarter 7 is the plan outlook |
| FactKPI / FactProcurement | KPI / package | Targets, actuals, RAG status (**SIMULATED**) |
| FactRisk | risk | Likelihood, impact and score, inherent and residual |

**Built-in checks.** `scripts/build_powerbi.py` stops with an error unless every year's economic cost, benefit and net flow in `FactCashFlow` matches the model. The budget totals and the monitoring totals are checked against the model in the same way. Emulating the DAX ENPV in Python reproduces the workbook exactly at both 10% and 6%.

## Build steps (Power BI Desktop)

1. **Get data, Text/CSV:** load all 16 files from `data/`. In Power Query, set the `USDm`, score and share columns to Decimal number, and the `Year` and `QuarterKey` columns to Whole number.
2. **Model view:** create the relationships shown above.
   - Sort `DimComponent[Component]` by `SortOrder`.
   - Sort `DimQuarter[Quarter]` by `QuarterKey`.
   - Sort `FactSensitivity[Scenario]` by `SortOrder`.
3. **Modeling, New parameter, Numeric range:** call it `Discount Rate`, with a range of 0.04 to 0.14, step 0.01 and default 0.10. Keep "Add slicer to this page" ticked.
4. **Create a `Measures` table** (Home, Enter data, Load) and paste in each measure from `measures.dax`.
5. **View, Themes, Browse for themes:** select `theme.json`.
6. **Build the five pages** below.
7. **Check the build:** at a 10% rate, the card for `ENPV Check Difference` must show 0.00 for each option.

## Pages and visuals

Every page carries a text box with `[Disclaimer Label]`. Pages 3 and 4 also carry a red banner with `[Simulated Label]`.

### 1. Appraisal overview (`preview/page1_appraisal_overview.png`)
| Visual | Fields |
|---|---|
| Card: Recommendation | Text "REDESIGN", subtitle from `DimOption[Recommended]` |
| Cards: ENPV, EIRR, BCR (filtered to Option B) | `[ENPV]`, `[EIRR (Model)]`, `[BCR]` |
| Clustered bar: ENPV by option | Axis `DimOption[Option]`; value `[ENPV]`; the discount-rate slicer drives it |
| Bar: component BCR | Axis `FactComponentBCR[Component]` and `OptionKey`; value `BCR`; constant line at 1.0 |
| Stacked column: budget | Axis `DimOption[Option]`; legend `DimComponent[Component]`; value `[Budget USDm]` |
| Slicer | `Discount Rate` (4% to 14%). Shows the decision flipping near 7% |

### 2. Sensitivity and cash flow (`preview/page2_sensitivity_cashflow.png`)
| Visual | Fields |
|---|---|
| Cards | `FactResults` switching values, extra benefit needed; break-even margin |
| Bar: ENPV by scenario | Axis `FactSensitivity[Scenario]`; value `[Scenario ENPV]`; filter Option = B; colour by rules (≥ 0 blue, < 0 orange) |
| Column + line: cash flow | Axis `DimYear[Year]`; columns `[Net Economic Flow]` split by `FactCashFlow[Type]`; line `[Cumulative Net Flow]` on the same axis (no second y-axis) |
| Matrix | Rows `FactCashFlow[Line]`; columns `DimYear[Year]`; value `FinancialUSDm` |

### 3. Portfolio monitoring, Q6: SIMULATED (`preview/page3_monitoring_q6.png`)
| Visual | Fields |
|---|---|
| Cards | `[Absorption (SIMULATED)]` with `[Absorption RAG]`; `[Loan Disbursed Share (SIMULATED)]`; `[KPI RAG Summary]`; `[Packages Delayed 2Q Plus]` |
| Line: cumulative disbursement | Axis `DimQuarter[Quarter]`; values `[Cumulative Planned USDm]` and `[Cumulative Actual USDm (SIMULATED)]` |
| Bar: absorption by component | Axis `DimComponent[Component]`; value `[Absorption (SIMULATED)]`; colour by `[Absorption RAG Colour]` (field value); data labels on; constant lines at 70% and 90% |
| Bar: KPI achievement | Axis `FactKPI[KPI]`; value `[KPI Achievement]`; colour by `[KPI RAG Colour]`; constant line at 100% |
| Table | `FactKPI` with RAG shown as text **and** colour, so status never depends on colour alone |

### 4. Risk and procurement (`preview/page4_risk_procurement.png`)
| Visual | Fields |
|---|---|
| Matrix heat map | Rows `FactRisk[Likelihood]` (descending); columns `FactRisk[Impact]`; value: count of `RiskID`; background colour rules (score ≤ 6 green, ≤ 12 amber, > 12 red) |
| Clustered bar | Axis `FactRisk[RiskID]` and `Category`; values `InherentScore` and `ResidualScore`; Top N = 8 by `InherentScore` |
| Bar: procurement delay | Axis `FactProcurement[Package]`; value `DelayQuarters`; colour by `DelayFlag` |
| Table | `FactRisk`: Risk, Owner, Mitigation, ResidualRating |

### 5. Implementation schedule (`preview/page5_implementation_schedule.png`)
| Visual | Fields |
|---|---|
| Gantt | Use the free AppSource visual "Gantt" by Microsoft (Task `Task`, Start `StartQuarter`, Duration `DurationQuarters`, Legend `Component`). Alternatively, use a stacked bar with an invisible first series (`StartQuarter − 1`) and a visible `DurationQuarters` series |
| Table | Stage gates: filter `IsStageGate = "Yes"` |

## Design rules applied
- **Fixed palette order:** the categorical palette runs in a fixed order, checked for colour-vision deficiency. Options and components keep the same colour on every page.
- **Status colours are reserved for status:** green `#0aac23`, amber `#fbb315` and red `#dc3c3d` are used only for red/amber/green, never for series. They always come with a text label.
- **No dual-axis charts:** there are no two-scale charts.
- **Light chart chrome:** thin gridlines, and data labels only where they carry the message.

## Rebuild
```bash
python3 scripts/build_powerbi.py   # also run by ./run_all.sh
```
