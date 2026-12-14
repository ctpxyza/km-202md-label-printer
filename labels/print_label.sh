#!/usr/bin/env bash
set -euo pipefail

ROOT="$(cd "$(dirname "$0")" && pwd)"
TSPL="${TSPL:-$ROOT/output/label.tspl}"
DATA="${DATA:-}"

if [[ ! -f "$ROOT/label.xlsx" && ! -f "$ROOT/label.csv" ]]; then
  python3 "$ROOT/generate_label.py" --init
fi

GEN_ARGS=()
if [[ -n "$DATA" ]]; then
  GEN_ARGS+=(-d "$DATA")
fi
python3 "$ROOT/generate_label.py" "${GEN_ARGS[@]}"

# 条码走 TSPL 原生指令（PDF/CUPS raster 会导致条码无法扫描）
if [[ -n "${TSPL_DEVICE:-}" ]]; then
  DEVICE="$TSPL_DEVICE"
else
  DEVICE=""
  for cand in /dev/usb/lp2 /dev/usb/lp1 /dev/usb/lp0 /dev/usb/lp*; do
    if [[ -e "$cand" && -w "$cand" ]]; then
      DEVICE="$cand"
      break
    fi
  done
fi
if [[ -z "$DEVICE" || ! -w "$DEVICE" ]]; then
  echo "Cannot write to printer device (set TSPL_DEVICE=/dev/usb/lpN)" >&2
  exit 1
fi

cat "$TSPL" > "$DEVICE"
echo "Sent TSPL to $DEVICE: $TSPL"
