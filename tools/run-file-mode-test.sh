#!/bin/bash
# 以 Chrome 無頭模式在 file:// 下執行 tests/file-mode.html，確認「直接雙擊 index.html」時 PDF、DOCX 與比對都能運作
set -euo pipefail
cd "$(dirname "$0")/.."
node tools/make-file-mode-test.js >/dev/null
CHROME="${CHROME:-/Applications/Google Chrome.app/Contents/MacOS/Google Chrome}"
PROFILE="$(mktemp -d)"
OUT="$("$CHROME" --headless=new --disable-gpu --no-first-run --user-data-dir="$PROFILE" --virtual-time-budget=30000 --dump-dom "file://$(pwd)/tests/file-mode.html" 2>/dev/null)"
rm -rf "$PROFILE"
echo "$OUT" | sed -n '/<pre id="out">/,/<\/pre>/p' | sed 's/<[^>]*>//g'
echo "$OUT" | grep -q "RUN ratio=" && echo "$OUT" | grep -q "failed=0 afterAuto=0" && ! echo "$OUT" | grep -q "^ERR" && echo "file:// 測試通過" || { echo "file:// 測試失敗"; exit 1; }
