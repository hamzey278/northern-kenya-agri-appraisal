#!/usr/bin/env bash
# Render documents and workbook to PDF; extract the Dashboard sheet pages as document 3.
set -euo pipefail
cd "$(dirname "$0")/.."
OUT=docs/pdf
mkdir -p "$OUT"
rm -f "$OUT"/*.pdf
for f in docs/*.docx; do soffice --headless --convert-to pdf --outdir "$OUT" "$f" >/dev/null 2>&1; done
soffice --headless --convert-to pdf --outdir "$OUT" model.xlsx >/dev/null 2>&1
mv -f "$OUT/model.pdf" "$OUT/model_all_sheets.pdf"
N=$(pdfinfo "$OUT/model_all_sheets.pdf" | awk '/^Pages/{print $2}')
pages=()
for i in $(seq 1 "$N"); do
  txt=$(pdftotext -f "$i" -l "$i" "$OUT/model_all_sheets.pdf" -); if [[ "$txt" == *"Financial and physical performance dashboard"* ]]; then pages+=("$i"); fi
done
first=${pages[0]}; last=${pages[-1]}
pdfseparate -f "$first" -l "$last" "$OUT/model_all_sheets.pdf" /tmp/dash-%d.pdf
if [ "$first" = "$last" ]; then mv /tmp/dash-$first.pdf "$OUT/03_Dashboard.pdf"; else pdfunite $(for i in $(seq "$first" "$last"); do echo /tmp/dash-$i.pdf; done) "$OUT/03_Dashboard.pdf"; rm -f /tmp/dash-*.pdf; fi
for p in "$OUT"/*.pdf; do echo "$(basename "$p"): $(pdfinfo "$p" | awk '/^Pages/{print $2}') pages"; done
