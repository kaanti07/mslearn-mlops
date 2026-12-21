#!/bin/bash
# Usage: render_all.sh <data root containing one folder per learning path> <out dir>
# Renders every module, then checks each docx and flags leftover problems.
# Optional: DOCX_VALIDATOR=/path/to/validate.py to run an OOXML schema check on each file.
set -u
TOOLS=$(cd "$(dirname "$0")" && pwd)
NODE_PATH=${NODE_PATH:-/opt/node-tools/node_modules}; export NODE_PATH
ROOT=$1; OUT=$2; mkdir -p "$OUT"
for p in "$ROOT"/*/; do
  for d in "${p}"0*/; do
    node "$TOOLS/render_docx.js" "$d" "${p}path.json" "$OUT" >/dev/null 2>"$OUT/.err" || { echo "RENDER FAIL $d"; head -5 "$OUT/.err"; }
  done
done
rm -f "$OUT/.err"
n=0
for f in "$OUT"/*.docx; do
  n=$((n+1))
  r="(no validator)"
  if [ -n "${DOCX_VALIDATOR:-}" ] && [ -f "$DOCX_VALIDATOR" ]; then
    r=$(python3 "$DOCX_VALIDATOR" "$f" 2>&1 | grep -oE 'PASSED|FAILED')
  fi
  t=$(pandoc "$f" -t plain)
  b=$(grep -c 'unsupported block\|\[missing image:\|â€\|\[Image:\|go.microsoft.com/fwlink' <<<"$t")
  a=$(grep -c 'Suggested answer' <<<"$t")
  echo "$r bad:$b answers:$a  ${f##*/}"
done
echo "$n files"
