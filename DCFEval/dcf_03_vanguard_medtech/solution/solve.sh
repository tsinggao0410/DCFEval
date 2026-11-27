#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
mkdir -p /workspace
cp "$SCRIPT_DIR/reference.xlsx" /workspace/output.xlsx
echo "[Oracle] Copied reference.xlsx to /workspace/output.xlsx"
