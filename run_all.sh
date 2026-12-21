#!/usr/bin/env bash
# Full pipeline: model -> recalc -> assumptions -> figures -> charts -> documents -> checks -> render
set -euo pipefail
cd "$(dirname "$0")"
RECALC=${RECALC:-/root/.claude/skills/synced/0a3f7c53-e442-4ea5-bccb-3c312a2d97cd_19fd115b-4c9d-4388-a332-e83c03b44fad/xlsx/scripts/recalc.py}
python3 scripts/build_model.py
python3 "$RECALC" model.xlsx 120 | tee verification/recalc_result.json
python3 scripts/export_assumptions.py
python3 scripts/extract_figures.py
python3 scripts/charts.py
python3 scripts/build_docs.py
python3 scripts/build_powerbi.py
bash verification/render.sh
if [ -f verification/independent_check.py ]; then python3 verification/independent_check.py; fi
if [ -f verification/consistency_check.py ]; then python3 verification/consistency_check.py; fi
