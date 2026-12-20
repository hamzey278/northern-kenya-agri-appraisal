# Independent recomputation vs workbook

Python re-implementation from raw inputs (params.py) compared with LibreOffice-recalculated model.xlsx. Tolerance 1e-6.

| Check | Python | Workbook | Abs. diff | Result |
|---|---|---|---|---|
| Option A ENPV @base | -24.936438 | -24.936438 | 0.000000 | PASS |
| Option A EIRR | < 0% | < 0% | - | PASS |
| Option A BCR | 0.380799 | 0.380799 | 0.000000 | PASS |
| Option A ENPV @low | -23.442604 | -23.442604 | 0.000000 | PASS |
| Option A budget total | 50.000000 | 50 | 0.000000 | PASS |
| Option B ENPV @base | -5.889453 | -5.889453 | 0.000000 | PASS |
| Option B EIRR | 0.069116 | 0.069116 | 0.000000 | PASS |
| Option B BCR | 0.849234 | 0.849234 | 0.000000 | PASS |
| Option B ENPV @low | 2.344455 | 2.344455 | 0.000000 | PASS |
| Option B budget total | 50.000000 | 50 | 0.000000 | PASS |
| Option C ENPV @base | -3.104635 | -3.104635 | 0.000000 | PASS |
| Option C EIRR | 0.067634 | 0.067634 | 0.000000 | PASS |
| Option C BCR | 0.842638 | 0.842638 | 0.000000 | PASS |
| Option C ENPV @low | 0.987278 | 0.987278 | 0.000000 | PASS |
| Option C budget total | 25.000000 | 25 | 0.000000 | PASS |
| Sens A: Base case ENPV | -24.936438 | -24.936438 | 0.000000 | PASS |
| Sens A: Base case EIRR | < 0% | < 0% | - | PASS |
| Sens B: Base case ENPV | -5.889453 | -5.889453 | 0.000000 | PASS |
| Sens B: Base case EIRR | 0.069116 | 0.069116 | 0.000000 | PASS |
| Sens C: Base case ENPV | -3.104635 | -3.104635 | 0.000000 | PASS |
| Sens C: Base case EIRR | 0.067634 | 0.067634 | 0.000000 | PASS |
| Sens A: Costs +20% ENPV | -32.990834 | -32.990834 | 0.000000 | PASS |
| Sens A: Costs +20% EIRR | < 0% | < 0% | - | PASS |
| Sens B: Costs +20% ENPV | -13.702175 | -13.702175 | 0.000000 | PASS |
| Sens B: Costs +20% EIRR | 0.037045 | 0.037045 | 0.000000 | PASS |
| Sens C: Costs +20% ENPV | -7.050493 | -7.050493 | 0.000000 | PASS |
| Sens C: Costs +20% EIRR | 0.035603 | 0.035603 | 0.000000 | PASS |
| Sens A: Benefits -20% ENPV | -28.003546 | -28.003546 | 0.000000 | PASS |
| Sens A: Benefits -20% EIRR | < 0% | < 0% | - | PASS |
| Sens B: Benefits -20% ENPV | -12.524284 | -12.524284 | 0.000000 | PASS |
| Sens B: Benefits -20% EIRR | 0.030142 | 0.030142 | 0.000000 | PASS |
| Sens C: Benefits -20% ENPV | -6.429566 | -6.429566 | 0.000000 | PASS |
| Sens C: Benefits -20% EIRR | 0.028706 | 0.028706 | 0.000000 | PASS |
| Sens A: 1-year delay ENPV | -26.661962 | -26.661962 | 0.000000 | PASS |
| Sens A: 1-year delay EIRR | < 0% | < 0% | - | PASS |
| Sens B: 1-year delay ENPV | -9.526923 | -9.526923 | 0.000000 | PASS |
| Sens B: 1-year delay EIRR | 0.054179 | 0.054179 | 0.000000 | PASS |
| Sens C: 1-year delay ENPV | -4.948956 | -4.948956 | 0.000000 | PASS |
| Sens C: 1-year delay EIRR | 0.052688 | 0.052688 | 0.000000 | PASS |
| Sens A: 2-year delay ENPV | -28.234516 | -28.234516 | 0.000000 | PASS |
| Sens A: 2-year delay EIRR | < 0% | < 0% | - | PASS |
| Sens B: 2-year delay ENPV | -12.850526 | -12.850526 | 0.000000 | PASS |
| Sens B: 2-year delay EIRR | 0.041910 | 0.041910 | 0.000000 | PASS |
| Sens C: 2-year delay ENPV | -6.634017 | -6.634017 | 0.000000 | PASS |
| Sens C: 2-year delay EIRR | 0.040399 | 0.040399 | 0.000000 | PASS |
| Sens A: Severe drought year ENPV | -25.635990 | -25.635990 | 0.000000 | PASS |
| Sens A: Severe drought year EIRR | < 0% | < 0% | - | PASS |
| Sens B: Severe drought year ENPV | -7.648820 | -7.648820 | 0.000000 | PASS |
| Sens B: Severe drought year EIRR | 0.060247 | 0.060247 | 0.000000 | PASS |
| Sens C: Severe drought year ENPV | -3.984319 | -3.984319 | 0.000000 | PASS |
| Sens C: Severe drought year EIRR | 0.058832 | 0.058832 | 0.000000 | PASS |
| Sens A: Combined downside (costs +20%, benefits -20%, 1-yr delay, drought) ENPV | -38.010659 | -38.010659 | 0.000000 | PASS |
| Sens A: Combined downside (costs +20%, benefits -20%, 1-yr delay, drought) EIRR | < 0% | < 0% | - | PASS |
| Sens B: Combined downside (costs +20%, benefits -20%, 1-yr delay, drought) ENPV | -24.760295 | -24.760295 | 0.000000 | PASS |
| Sens B: Combined downside (costs +20%, benefits -20%, 1-yr delay, drought) EIRR | < 0% | < 0% | - | PASS |
| Sens C: Combined downside (costs +20%, benefits -20%, 1-yr delay, drought) ENPV | -12.618171 | -12.618171 | 0.000000 | PASS |
| Sens C: Combined downside (costs +20%, benefits -20%, 1-yr delay, drought) EIRR | < 0% | < 0% | - | PASS |
| Sens A: Low discount rate ENPV | -23.442604 | -23.442604 | 0.000000 | PASS |
| Sens A: Low discount rate EIRR | < 0% | < 0% | - | PASS |
| Sens B: Low discount rate ENPV | 2.344455 | 2.344455 | 0.000000 | PASS |
| Sens B: Low discount rate EIRR | 0.069116 | 0.069116 | 0.000000 | PASS |
| Sens C: Low discount rate ENPV | 0.987278 | 0.987278 | 0.000000 | PASS |
| Sens C: Low discount rate EIRR | 0.067634 | 0.067634 | 0.000000 | PASS |
| Sens A: High discount rate ENPV | -25.047750 | -25.047750 | 0.000000 | PASS |
| Sens A: High discount rate EIRR | < 0% | < 0% | - | PASS |
| Sens B: High discount rate ENPV | -8.453048 | -8.453048 | 0.000000 | PASS |
| Sens B: High discount rate EIRR | 0.069116 | 0.069116 | 0.000000 | PASS |
| Sens C: High discount rate ENPV | -4.376551 | -4.376551 | 0.000000 | PASS |
| Sens C: High discount rate EIRR | 0.067634 | 0.067634 | 0.000000 | PASS |
| Switching value benefits (B) | 0.177531 | 0.177531 | 0.000000 | PASS |
| Switching value costs (B) | -0.150766 | -0.150766 | 0.000000 | PASS |
| Peak annual debt service (B) | 3.500000 | 3.500000 | 0.000000 | PASS |

**72 of 72 checks passed.**
