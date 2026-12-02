#!/usr/bin/env bash
# End-to-end pipeline: rewrite -> evaluate.
# Usage: bash run.sh [algorithm]
set -euo pipefail
cd "$(dirname "$0")"

PYTHON="${PYTHON:-python}"
ALGO="${1:-paraphrase}"
BUDGET=14400

START=$(date +%s)
echo "[1/2] run_inference.py --algo ${ALGO}"
"$PYTHON" run_inference.py --algo "$ALGO" --resume

echo "[2/2] run_eval.py --algo ${ALGO}"
"$PYTHON" run_eval.py --algo "$ALGO"

ELAPSED=$(( $(date +%s) - START ))
echo "Total runtime: ${ELAPSED}s (limit ${BUDGET}s)"
if [ "$ELAPSED" -gt "$BUDGET" ]; then
  echo "ERROR: runtime exceeds the 4-hour limit; reduce samples or optimize the rewriter." >&2
  exit 2
fi
