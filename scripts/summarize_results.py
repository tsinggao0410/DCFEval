"""Summarize Harbor job trial results into Markdown tables and failure diagnostics.

Supports both:
- Standard single-job directory (`jobs/2026-11-26__18-55-00`)
- Sequential multi-job parent directory (`jobs/claude_opus_20261126_...`)
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any


def _find_trial_dirs(root: Path) -> list[Path]:
    """Find all trial directories containing verifier/ or trial result.json."""
    trials: list[Path] = []
    for p in sorted(root.rglob("result.json")):
        parent = p.parent
        # Skip job-level result.json (which sits above trial dirs and has 'n_total_trials' or 'stats')
        try:
            data = json.loads(p.read_text())
        except Exception:
            continue
        if "task_name" in data or (parent / "verifier").is_dir():
            trials.append(parent)
    return trials


def load_job_trials(job_dir: Path) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    for trial_dir in _find_trial_dirs(job_dir):
        res = json.loads((trial_dir / "result.json").read_text())
        task_name = res.get("task_name") or trial_dir.name.split("__")[0]
        vdir = trial_dir / "verifier"
        grade_path = vdir / "grade_report.json"
        grade = json.loads(grade_path.read_text()) if grade_path.exists() else {}
        reward = None
        if (vdir / "reward.txt").exists():
            try:
                reward = float((vdir / "reward.txt").read_text().strip())
            except ValueError:
                reward = 0.0
        elif res.get("verifier_result") and res["verifier_result"].get("rewards"):
            reward = res["verifier_result"]["rewards"].get("reward")

        rows.append({
            "trial": trial_dir.name,
            "trial_dir": str(trial_dir),
            "task": task_name,
            "reward": reward if reward is not None else 0.0,
            "l0": grade.get("l0_passed", False),
            "l1": grade.get("l1_score", 0.0),
            "l2": grade.get("l2_score", 0.0),
            "l2a": grade.get("l2a_dcf_score", grade.get("l2_score", 0.0)),
            "l2b": grade.get("l2b_3stmt_score", grade.get("l2_score", 0.0)),
            "l3_err": grade.get("l3_errors_score", 0.0),
            "l3_fml": grade.get("l3_formula_score", 0.0),
            "l3_bs": grade.get("l3_bs_balance_score", 0.0),
            "l4": grade.get("l4_perturbation_score", 0.0),
            "failure_reason": grade.get("failure_reason"),
            "error_cells": grade.get("error_cells_found", []),
            "l2_summary": grade.get("l2_summary", {}),
            "l1_checks": grade.get("l1_checks", {}),
            "l3_bs_imbalances": grade.get("l3_bs_imbalances", []),
            "l4_checks": grade.get("l4_checks", {}),
            "exception": res.get("exception_info"),
        })
    rows.sort(key=lambda r: r["task"])
    return rows


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("job_dir", type=Path, help="Path to Harbor job directory or sequential run root")
    parser.add_argument("--out-json", type=Path, default=None)
    args = parser.parse_args()

    rows = load_job_trials(args.job_dir)
    if not rows:
        print(f"No trials found in {args.job_dir}")
        return

    mean_r = sum(r["reward"] for r in rows) / len(rows)
    print(f"\n### Summary for `{args.job_dir.name}` (n={len(rows)}, Mean Score = {mean_r * 100:.2f} / 100)\n")
    print("| Task | Total (0-100) | L1 Val | L2a DCF | L2b 3-Stmt | L3 Err | L3 Fml | L3 BS | L4 Perturb | Note |")
    print("| :--- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | :--- |")
    for r in rows:
        note = r["failure_reason"] or (str(r["exception"].get("exception_type")) if isinstance(r["exception"], dict) else "OK")
        print(
            f"| `{r['task']}` | **{r['reward']*100:.2f}** | {r['l1']*100:.1f}% | {r['l2a']*100:.1f}% | {r['l2b']*100:.1f}% | "
            f"{r['l3_err']*100:.1f}% | {r['l3_fml']*100:.1f}% | {r['l3_bs']*100:.1f}% | {r['l4']*100:.1f}% | {str(note)[:45]} |"
        )
    print(f"| **Mean** | **{mean_r*100:.2f}** | "
          f"{sum(r['l1'] for r in rows)/len(rows)*100:.1f}% | "
          f"{sum(r['l2a'] for r in rows)/len(rows)*100:.1f}% | "
          f"{sum(r['l2b'] for r in rows)/len(rows)*100:.1f}% | "
          f"{sum(r['l3_err'] for r in rows)/len(rows)*100:.1f}% | "
          f"{sum(r['l3_fml'] for r in rows)/len(rows)*100:.1f}% | "
          f"{sum(r['l3_bs'] for r in rows)/len(rows)*100:.1f}% | "
          f"{sum(r['l4'] for r in rows)/len(rows)*100:.1f}% | — |")

    if args.out_json:
        args.out_json.parent.mkdir(parents=True, exist_ok=True)
        args.out_json.write_text(json.dumps({"job": str(args.job_dir), "mean_reward": mean_r, "trials": rows}, indent=2) + "\n")


if __name__ == "__main__":
    main()
