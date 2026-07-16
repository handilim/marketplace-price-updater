#!/usr/bin/env bash
# Usage: ./update-shopee.sh <excel-file> <vendor-csv> [extra args...]
# Examples:
#   ./update-shopee.sh shopee.xlsx vendor.csv
#   ./update-shopee.sh shopee.xlsx bosch.csv --brand bosch --rounding charm-990 --dry-run
set -euo pipefail
SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
RULES="$SCRIPT_DIR/rules.json"
[ -f "$RULES" ] && RULES_ARG="--markup-rules $RULES" || RULES_ARG=""
python3 "$SCRIPT_DIR/update_marketplace_prices.py" \
  --marketplace shopee \
  --excel "$1" --csv "$2" \
  $RULES_ARG \
  "${@:3}"
