#!/bin/bash
# 以本機伺服器開啟（可使用「載入範例」按鈕，PDF 解析也較快）。直接雙擊 index.html 也能使用。
cd "$(dirname "$0")"
PORT=8765
python3 -m http.server "$PORT" --bind 127.0.0.1 >/dev/null 2>&1 &
PID=$!
sleep 1
open "http://localhost:$PORT/"
echo "論文文本比對與引註檢查：http://localhost:$PORT/"
echo "使用完畢請關閉這個視窗（伺服器會一併停止）。"
trap 'kill $PID 2>/dev/null' EXIT
wait $PID
