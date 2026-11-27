#!/usr/bin/env bash
set -uo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
mkdir -p /logs/verifier

if ! python3 "$SCRIPT_DIR/grade.py" /workspace/output.xlsx "$SCRIPT_DIR/ground_truth.json" /logs/verifier; then
  echo "0.0000" > /logs/verifier/reward.txt
fi
