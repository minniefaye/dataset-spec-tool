#!/usr/bin/env bash
set -euo pipefail

PROJECT_ROOT="$(cd "$(dirname "$0")/.." && pwd)"
INPUT_CSV="/Users/linw24/Desktop/CSC408_Machine Learning/week 8/material/METABRIC_Week8Subset.csv"
OUT_DIR="$PROJECT_ROOT/output"

PYTHONPATH="$PROJECT_ROOT/src" python3 -m metabric_spec.cli \
  --input "$INPUT_CSV" \
  --outdir "$OUT_DIR" \
  --name "dataset_spec"

echo "Done. Output at: $OUT_DIR"
