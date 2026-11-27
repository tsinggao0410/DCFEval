"""Harbor 0.27+ Task Packager with Automated Self-Verification Gate.

Produces complete Harbor task directories:
  DCFEval/<slug>/
  ├── task.toml
  ├── instruction.md
  ├── environment/
  │   ├── Dockerfile
  │   └── data/...
  ├── solution/
  │   ├── solve.sh
  │   └── reference.xlsx
  └── tests/
      ├── test.sh
      ├── grade.py
      └── ground_truth.json

Every packaged task MUST pass an automated local LibreOffice verification gate
confirming Oracle `reference.xlsx` achieves reward = 1.0000 across L0-L4.
"""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

from generator.data_renderer import render_instruction_md, render_raw_data_files
from generator.dcf_engine import ValuationTruth
from generator.excel_builder import build_reference_workbook
from generator.schema import TaskSpec
from generator.verifier_template import write_verifier_files

# Identical Dockerfile base across all tasks so Docker layer cache builds 12+ tasks in seconds.
# Installs Python 3.12 scientific/Excel stack + LibreOffice Calc (for formula recalculation)
# + standard CLI utilities (curl/bash/procps/nodejs/npm) needed by offline coding agents.
DOCKERFILE_TEMPLATE = """FROM python:3.12-slim

ENV DEBIAN_FRONTEND=noninteractive
ENV PYTHONDONTWRITEBYTECODE=1
ENV PYTHONUNBUFFERED=1

RUN apt-get update && apt-get install -y --no-install-recommends \\
    bash \\
    ca-certificates \\
    curl \\
    git \\
    jq \\
    libreoffice-calc \\
    nodejs \\
    npm \\
    procps \\
    && apt-get clean \\
    && rm -rf /var/lib/apt/lists/*

RUN pip install --no-cache-dir \\
    numpy==2.2.4 \\
    openpyxl==3.1.5 \\
    pandas==2.2.3 \\
    pypdf==5.4.0 \\
    scipy==1.15.2 \\
    xlsxwriter==3.2.2

RUN npm install -g @anthropic-ai/claude-code@2.1.332 && npm cache clean --force

WORKDIR /workspace
COPY data/ /workspace/data/
"""

SOLVE_SH_TEMPLATE = """#!/usr/bin/env bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
mkdir -p /workspace
cp "$SCRIPT_DIR/reference.xlsx" /workspace/output.xlsx
echo "[Oracle] Copied reference.xlsx to /workspace/output.xlsx"
"""


def render_task_toml(spec: TaskSpec) -> str:
    tags = ["finance", "dcf", "excel", "valuation", f"tier-{spec.tier}"]
    tags_toml = ", ".join(f'"{t}"' for t in tags)
    feats_toml = ", ".join(f'"{f}"' for f in spec.features_enabled)
    diff_str = {1: "medium", 2: "hard", 3: "very_hard"}[spec.tier]
    return f"""schema_version = "1.4"
artifacts = ["/workspace/output.xlsx"]

[task]
name = "dcfeval/{spec.slug}"
version = "1.0.0"
description = "Build a complete institutional DCF valuation workbook from scratch for {spec.company_name} ({spec.sector})."
keywords = [{tags_toml}]

[metadata]
category = "financial-modeling"
difficulty = "{diff_str}"
tier = {spec.tier}
sector = "{spec.sector}"
company = "{spec.company_name}"
forecast_years = {spec.forecast_years}
stub_fraction = {spec.stub_fraction}
features = [{feats_toml}]

[agent]
timeout_sec = 1500.0
network_mode = "no-network"

[verifier]
timeout_sec = 300.0
environment_mode = "separate"
network_mode = "no-network"

[environment]
build_timeout_sec = 900.0
cpus = 2
memory_mb = 2048
storage_mb = 8192
workdir = "/workspace"
network_mode = "public"
"""


def package_harbor_task(
    spec: TaskSpec,
    truth: ValuationTruth,
    output_root: Path,
    verify_oracle_locally: bool = True,
) -> dict[str, object]:
    """Emit one complete Harbor task directory and run automated L0-L4 Oracle self-check."""
    task_dir = output_root / spec.slug
    env_dir = task_dir / "environment"
    data_dir = env_dir / "data"
    sol_dir = task_dir / "solution"
    tests_dir = task_dir / "tests"

    for d in (env_dir, data_dir, sol_dir, tests_dir):
        d.mkdir(parents=True, exist_ok=True)

    # 1. environment/Dockerfile + .dockerignore (blocks macOS exFAT AppleDouble ._ files) + raw data
    (env_dir / "Dockerfile").write_text(DOCKERFILE_TEMPLATE)
    (env_dir / ".dockerignore").write_text("._*\n.DS_Store\n")
    render_raw_data_files(spec, data_dir)

    # 2. instruction.md + task.toml
    (task_dir / "instruction.md").write_text(render_instruction_md(spec))
    (task_dir / "task.toml").write_text(render_task_toml(spec))

    # 3. solution/reference.xlsx + solution/solve.sh
    ref_xlsx = sol_dir / "reference.xlsx"
    build_reference_workbook(spec, ref_xlsx)
    solve_sh = sol_dir / "solve.sh"
    solve_sh.write_text(SOLVE_SH_TEMPLATE)
    solve_sh.chmod(0o755)

    # 4. tests/grade.py + tests/test.sh + tests/ground_truth.json
    truth_json = json.dumps(truth.to_dict(), indent=2) + "\n"
    write_verifier_files(tests_dir, truth_json)

    # 5. Automated local self-verification gate (Oracle MUST achieve reward = 1.0000)
    oracle_report = None
    if verify_oracle_locally:
        import tempfile
        with tempfile.TemporaryDirectory(prefix="dcfeval_gate_") as td:
            gate_log_dir = Path(td)
            proc = subprocess.run(
                [sys.executable, str(tests_dir / "grade.py"), str(ref_xlsx), str(tests_dir / "ground_truth.json"), str(gate_log_dir)],
                capture_output=True,
                text=True,
                timeout=180,
            )
            if proc.returncode != 0:
                raise RuntimeError(f"Self-verification crashed for {spec.slug}: {proc.stderr}")
            oracle_report = json.loads((gate_log_dir / "grade_report.json").read_text())
            reward = oracle_report["reward"]
            if reward != 1.0:
                raise RuntimeError(
                    f"Self-verification FAILED for {spec.slug}: reward={reward}\n"
                    f"L1={oracle_report['l1_score']} L2={oracle_report['l2_score']} "
                    f"L3_err={oracle_report['l3_errors_score']} L3_fml={oracle_report['l3_formula_score']} "
                    f"L3_bs={oracle_report.get('l3_bs_balance_score')} L4={oracle_report['l4_perturbation_score']}\n"
                    f"L1_fails={[k for k, v in oracle_report['l1_checks'].items() if not v['passed']]}\n"
                    f"L2_summary={oracle_report['l2_summary']}\n"
                    f"Errors={oracle_report['error_cells_found']}\n"
                    f"MissingFml={oracle_report['l3_missing_formulas']}\n"
                    f"BS_imbal={oracle_report.get('l3_bs_imbalances')}\n"
                    f"L4={oracle_report['l4_checks']}"
                )

    return {
        "slug": spec.slug,
        "tier": spec.tier,
        "company": spec.company_name,
        "sector": spec.sector,
        "source_ticker": spec.source_ticker,
        "currency": spec.currency,
        "report_share_price_in_usd": spec.report_share_price_in_usd,
        "forecast_years": spec.forecast_years,
        "stub_fraction": spec.stub_fraction,
        "wacc": round(truth.terminal_wacc, 5),
        "ev_pgm": round(truth.ev_pgm, 2),
        "ev_exit": round(truth.ev_exit, 2),
        "pgm_share_price_out": round(truth.pgm_implied_share_price_out, 2),
        "exit_share_price_out": round(truth.exit_implied_share_price_out, 2),
        "blended_tax_rate": round(truth.blended_tax_rate, 5),
        "features": spec.features_enabled,
        "local_oracle_reward": oracle_report["reward"] if oracle_report else None,
    }
