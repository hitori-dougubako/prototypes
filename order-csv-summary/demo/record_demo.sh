#!/bin/bash
# 動作の録画（約30秒）：ツールを実行 → できたExcelを開く → 「月別」シートを見せる
# macOS の「ターミナル」で実行します:  bash demo/record_demo.sh
set -e
cd "$(dirname "$0")/.."
OUT=demo/demo.mov
XLSX=output/集計_base.xlsx

# ターミナルの窓を画面いっぱいにする（デスクトップのアイコンが映らないように）
osascript -e 'tell application "Terminal" to set zoomed of front window to true' >/dev/null 2>&1 || true
# Excelを操作する許可を、録画の前に確かめておく
osascript -e 'tell application "Microsoft Excel" to get name' >/dev/null
rm -f "$OUT" "$XLSX"
clear
echo "3秒後に録画を始めます（約30秒）。終わるまで何もさわらないでください。"
sleep 3
clear

screencapture -v -V 30 "$OUT" &
REC=$!
sleep 2

CMD='python order_summary.py samples/base_orders_sjis.csv -c config_base.json -o output/集計_base.xlsx'
printf '$ '
for ((i=0; i<${#CMD}; i++)); do printf '%s' "${CMD:$i:1}"; sleep 0.03; done
echo
sleep 0.5
.venv/bin/python order_summary.py samples/base_orders_sjis.csv -c config_base.json -o "$XLSX"
sleep 5

open -a "Microsoft Excel" "$XLSX"
sleep 4
osascript -e 'tell application "Microsoft Excel"' \
          -e 'activate' \
          -e 'try' -e 'set window state of active window to window state maximized' -e 'end try' \
          -e 'try' -e 'activate object worksheet "月別" of active workbook' -e 'end try' \
          -e 'end tell' >/dev/null 2>&1 || true

wait $REC
osascript -e 'tell application "Microsoft Excel" to close active workbook saving no' >/dev/null 2>&1 || true
echo "録画できました: $OUT"
