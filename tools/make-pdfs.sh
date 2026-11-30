#!/bin/bash
# 以 Chrome 無頭模式把 tools/test-src/*.html 列印成測試用 PDF（需先執行 node tools/make-test-docs.js）
set -euo pipefail
cd "$(dirname "$0")/.."
CHROME="${CHROME:-/Applications/Google Chrome.app/Contents/MacOS/Google Chrome}"
SRC="$(pwd)/tools/test-src"
A="test-docs/scenario-A-zh"
B="test-docs/scenario-B-en"
PROFILE="$(mktemp -d)"
pdf() { "$CHROME" --headless=new --disable-gpu --no-first-run --user-data-dir="$PROFILE" --no-pdf-header-footer --print-to-pdf="$2" "file://$1" >/dev/null 2>&1; }
pdf "$SRC/S1_lin2019.html" "$A/林志明_2019_國中學生英語學習動機之探討.pdf"
pdf "$SRC/S3_harper2018.html" "$A/Harper_2018_Sustaining_Motivation.pdf"
cp "$A/Harper_2018_Sustaining_Motivation.pdf" "$B/Harper_2018_Sustaining_Motivation.pdf"
"$CHROME" --headless=new --disable-gpu --no-first-run --user-data-dir="$PROFILE" --hide-scrollbars --window-size=1240,1754 --screenshot="$SRC/scan-page.png" "file://$SRC/scan-page.html" >/dev/null 2>&1
pdf "$SRC/scan-wrap.html" "$A/掃描檔範例_無文字層.pdf"
rm -rf "$PROFILE"
ls -la "$A" "$B"
