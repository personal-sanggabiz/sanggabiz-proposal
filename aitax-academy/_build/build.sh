#!/bin/sh
# Membuat PDF sales kit dari HTML dengan Chrome headless.
# Pakai: sh aitax-academy/_build/build.sh <file-keluaran.pdf>
DIR="$(cd "$(dirname "$0")" && pwd)"
OUT="${1:-$DIR/../v2 Sales Kit AiTax Academy.pdf}"
CHROME="/c/Program Files/Google/Chrome/Application/chrome.exe"
"$CHROME" --headless=new --disable-gpu --no-pdf-header-footer --run-all-compositor-stages-before-draw \
  --virtual-time-budget=10000 --print-to-pdf="$(cygpath -w "$OUT")" \
  "file:///$(cygpath -m "$DIR/sales-kit-aitax.html")" 2>/dev/null
echo "$OUT"
