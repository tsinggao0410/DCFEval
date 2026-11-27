#!/usr/bin/env python3
"""Automated Forensic Auditor for DCFEval Frontier Model Evaluations.

Reproduces layer-by-layer scorecards, Tier/TV stratifications, and the 5-mode
institutional failure taxonomy (FM-1..FM-5) directly from tracked summary JSONs,
with optional deep Excel formula auditing when local Harbor job artifacts exist.

Usage:
    # Works immediately after git clone (uses tracked results/ + dcfeval_manifest.json):
    python scripts/forensic_audit.py --summary-only

    # Deep Excel formula & cell audit when local Harbor job directory exists:
    python scripts/forensic_audit.py --job-dir jobs/claude_opus_5_5_v11

    # Export structured forensic report JSON:
    python scripts/forensic_audit.py --summary-only --out-json /tmp/forensic.json
"""

from __future__ import annotations

import argparse
import glob
import json
import statistics
import sys
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parent.parent
DEFAULT_SUMMARY = REPO_ROOT / "results" / "claude_opus_5_5_final_summary.json"
DEFAULT_MANIFEST = REPO_ROOT / "dcfeval_manifest.json"


def _parse_ratio(val: str) -> tuple[int, int]:
    a, b = val.split("/")
    return int(a), int(b)


def classify_trial(trial: dict[str, Any], meta: dict[str, Any]) -> dict[str, Any]:
    """Deterministically classify institutional failure modes FM-1..FM-5 from verifier diagnostics."""
    feats = set(meta.get("features", []))
    has_opl = any("operating_lease" in f for f in feats)
    has_rd = any("damodaran_rd" in f for f in feats)
    has_lifo = any("lifo_to_fifo" in f for f in feats)
    tv_method = "McKinsey" if "mckinsey_value_driver_ronic_tv" in feats else "Gordon"

    l1_checks = trial.get("l1_checks", {})
    l2_sum = trial.get("l2_summary", {})
    l4_rec = trial.get("l4_checks", {}).get("seg0_recession_minus_25pct", {}).get("targets", {})

    # 1. FM-1: ASC 740 DTL omission on analytical capitalizations (Damodaran R&D or LIFO->FIFO)
    dtl_t = l4_rec.get("terminal_dtl", {})
    if not (has_rd or has_lifo):
        fm1 = "N/A"
    elif (not dtl_t.get("passed", True)) and (dtl_t.get("actual", 0.0) < dtl_t.get("expected", 0.0) * 0.95):
        fm1 = "FAIL"
    else:
        fm1 = "PASS"

    # 2. FM-2: Operating lease implied interest unlevered tax shield double-counting
    tax_hits, tax_tot = _parse_ratio(l2_sum.get("forecast_tax_nol", "0/1"))
    pv_ufcf = l1_checks.get("pgm_sum_pv_ufcf", {})
    if not has_opl:
        fm2 = "N/A"
    elif tax_hits < tax_tot and pv_ufcf.get("pred", 0.0) > pv_ufcf.get("gt", 0.0) * 1.002:
        fm2 = "FAIL"
    else:
        fm2 = "PASS"

    # 3. FM-3: EV-to-Equity bridge Minimum Operating Cash omission (B44/C44 Excess Cash failure)
    br_hits, br_tot = _parse_ratio(l2_sum.get("proforma_bridge", "0/1"))
    fm3 = "FAIL" if br_hits < br_tot else "PASS"

    # 4. FM-4: IRC Sec. 174 + current-year R&D cash tax double-deduction
    cash_t = l4_rec.get("terminal_cash", {})
    if not has_rd:
        fm4 = "N/A"
    elif (
        (not has_opl)
        and tax_hits < tax_tot
        and (not cash_t.get("passed", True))
        and cash_t.get("actual", 0.0) > cash_t.get("expected", 0.0) * 1.05
    ):
        fm4 = "FAIL"
    else:
        fm4 = "PASS"

    # 5. FM-5: Nonlinear second-order recession cascade (NOL cliff on EV delta OR debt sweep drain)
    ev_rec = l4_rec.get("ev_pgm_delta", {})
    debt_rec = l4_rec.get("terminal_debt_carr", {})
    fm5 = "FAIL" if ((not ev_rec.get("passed", True)) or (not debt_rec.get("passed", True))) else "PASS"

    ev_chk = l1_checks.get("pgm_ev", {})
    px_chk = l1_checks.get("pgm_price_final", {})
    sh_chk = l1_checks.get("pgm_diluted_shares", {})
    wacc_hits, wacc_tot = _parse_ratio(l2_sum.get("wacc_intermediates", "0/1"))
    op_hits, op_tot = _parse_ratio(l2_sum.get("forecast_operating", "0/1"))

    return {
        "slug": meta["slug"],
        "tier": meta["tier"],
        "sector": meta["sector"],
        "source_ticker": meta["source_ticker"],
        "horizon": meta["forecast_years"],
        "tv_method": tv_method,
        "flags": {"op_lease": has_opl, "rd_cap": has_rd, "lifo": has_lifo},
        "score_pct": round(trial["reward"] * 100.0, 2),
        "layers_pct": {
            "L1": round(trial["l1"] * 100.0, 1),
            "L2a": round(trial["l2a"] * 100.0, 1),
            "L2b": round(trial["l2b"] * 100.0, 1),
            "L3_err": round(trial["l3_err"] * 100.0, 1),
            "L3_fml": round(trial["l3_fml"] * 100.0, 1),
            "L3_bs": round(trial["l3_bs"] * 100.0, 1),
            "L4": round(trial["l4"] * 100.0, 1),
        },
        "zero_ambiguity_checks": {
            "wacc_intermediates": f"{wacc_hits}/{wacc_tot}",
            "forecast_operating": f"{op_hits}/{op_tot}",
        },
        "failure_modes": {
            "FM1_asc740_dtl": fm1,
            "FM2_oplease_tax_shield": fm2,
            "FM3_bridge_min_cash": fm3,
            "FM4_sec174_rd_double_deduct": fm4,
            "FM5_nonlinear_recession_cascade": fm5,
        },
        "key_deltas": {
            "ev_rel_err_pct": round(((ev_chk["pred"] - ev_chk["gt"]) / ev_chk["gt"]) * 100.0, 3)
            if ev_chk.get("pred") is not None
            else None,
            "price_rel_err_pct": round(((px_chk["pred"] - px_chk["gt"]) / px_chk["gt"]) * 100.0, 3)
            if px_chk.get("pred") is not None
            else None,
            "shares_diff_m": round(sh_chk["pred"] - sh_chk["gt"], 2) if sh_chk.get("pred") is not None else None,
            "recession_dtl_diff": round(dtl_t["actual"] - dtl_t["expected"], 1) if "actual" in dtl_t else None,
            "recession_ev_delta_diff": round(ev_rec["actual_delta"] - ev_rec["expected_delta"], 1)
            if "actual_delta" in ev_rec
            else None,
            "recession_debt_diff": round(debt_rec["actual"] - debt_rec["expected"], 1) if "actual" in debt_rec else None,
            "recession_cash_diff": round(cash_t["actual"] - cash_t["expected"], 1) if "actual" in cash_t else None,
        },
    }


def inspect_workbook_formulas(job_dir: Path, slug: str) -> dict[str, Any]:
    """Optional deep inspection of agent output.xlsx when local Harbor job directory is present."""
    try:
        import openpyxl  # type: ignore
    except ImportError:
        return {"available": False, "reason": "openpyxl not installed"}

    matches = glob.glob(str(job_dir / slug / "**" / "output.xlsx"), recursive=True)
    if not matches:
        return {"available": False, "reason": "output.xlsx not found in job_dir"}

    xlsx_path = Path(matches[0])
    wb_f = openpyxl.load_workbook(xlsx_path, data_only=False)
    wb_v = openpyxl.load_workbook(xlsx_path, data_only=True)
    info: dict[str, Any] = {
        "available": True,
        "path": str(xlsx_path.relative_to(REPO_ROOT)) if xlsx_path.is_relative_to(REPO_ROOT) else str(xlsx_path),
        "sheet_count": len(wb_f.sheetnames),
        "sheets": wb_f.sheetnames,
        "vs_b42_formula": wb_f["Valuation_Summary"]["B42"].value,
        "vs_b44_formula": wb_f["Valuation_Summary"]["B44"].value,
        "vs_b52_formula": wb_f["Valuation_Summary"]["B52"].value,
    }
    # Highlight iconic root-cause formula on dcf_06
    if slug == "dcf_06_boreal_commercial" and "Model" in wb_f.sheetnames:
        info["spotlight_formula_Model_C117"] = wb_f["Model"]["C117"].value
        info["spotlight_value_EndCash_Y5"] = round(float(wb_v["Three_Statement_Summary"].cell(20, 7).value), 2)
    return info


def run_audit(summary_path: Path, manifest_path: Path, job_dir: Path | None) -> dict[str, Any]:
    summary = json.loads(summary_path.read_text())
    manifest = json.loads(manifest_path.read_text())
    meta_by_slug = {t["slug"]: t for t in manifest["tasks"]}

    records: list[dict[str, Any]] = []
    for trial in summary["trials"]:
        slug = trial["task"].split("/")[-1]
        rec = classify_trial(trial, meta_by_slug[slug])
        if job_dir is not None and job_dir.exists():
            rec["workbook_audit"] = inspect_workbook_formulas(job_dir, slug)
        records.append(rec)

    scores = [r["score_pct"] for r in records]
    fm_keys = [
        ("FM1_asc740_dtl", "FM-1 ASC 740 Analytical Cap DTL Omission"),
        ("FM2_oplease_tax_shield", "FM-2 OpLease Unlevered Tax Shield Double-Count"),
        ("FM3_bridge_min_cash", "FM-3 Bridge Minimum Operating Cash Omission"),
        ("FM4_sec174_rd_double_deduct", "FM-4 IRC Sec.174 + Cash R&D Double-Deduction"),
        ("FM5_nonlinear_recession_cascade", "FM-5 Nonlinear Recession Cascade (NOL/Debt)"),
    ]
    fm_summary: dict[str, dict[str, Any]] = {}
    for k, label in fm_keys:
        failed = [r["slug"] for r in records if r["failure_modes"][k] == "FAIL"]
        applicable = [r["slug"] for r in records if r["failure_modes"][k] != "N/A"]
        fm_summary[k] = {
            "label": label,
            "failed_count": len(failed),
            "applicable_count": len(applicable),
            "incidence_rate": round(len(failed) / max(len(applicable), 1), 4),
            "failed_tasks": failed,
        }

    tier_means = {
        f"Tier {t}": round(statistics.mean([r["score_pct"] for r in records if r["tier"] == t]), 2) for t in (1, 2, 3)
    }
    tv_means = {
        tv: round(statistics.mean([r["score_pct"] for r in records if r["tv_method"] == tv]), 2)
        for tv in ("Gordon", "McKinsey")
    }

    return {
        "source_summary": str(summary_path.relative_to(REPO_ROOT)) if summary_path.is_relative_to(REPO_ROOT) else str(summary_path),
        "n_tasks": len(records),
        "mean_score": round(statistics.mean(scores), 2),
        "median_score": round(statistics.median(scores), 2),
        "min_score": min(scores),
        "max_score": max(scores),
        "layer_means": {
            layer: round(statistics.mean([r["layers_pct"][layer] for r in records]), 2)
            for layer in ("L1", "L2a", "L2b", "L3_err", "L3_fml", "L3_bs", "L4")
        },
        "tier_means": tier_means,
        "tv_means": tv_means,
        "failure_mode_summary": fm_summary,
        "tasks": records,
    }


def print_report(report: dict[str, Any]) -> None:
    print("=" * 98)
    print(f"DCFEval Forensic Audit Report  |  Source: {report['source_summary']}  |  N={report['n_tasks']}")
    print("=" * 98)
    lm = report["layer_means"]
    print(
        f"Overall Mean: {report['mean_score']:.2f}/100 (Median {report['median_score']:.2f}, "
        f"Range {report['min_score']:.2f}-{report['max_score']:.2f})"
    )
    print(
        f"Layer Means : L1={lm['L1']:.1f}% | L2a={lm['L2a']:.1f}% | L2b={lm['L2b']:.1f}% | "
        f"L3=(Err {lm['L3_err']:.0f}% / Fml {lm['L3_fml']:.0f}% / BS {lm['L3_bs']:.0f}%) | L4={lm['L4']:.1f}%"
    )
    print(f"By Tier     : {report['tier_means']}   |   By TV: {report['tv_means']}")
    print("-" * 98)
    print(
        f"{'Task':28s} {'T':>2s} {'TV':8s} {'Score':>6s} {'L1':>5s} {'L2a':>5s} {'L2b':>5s} {'L4':>5s} "
        f"{'FM1':>4s} {'FM2':>4s} {'FM3':>4s} {'FM4':>4s} {'FM5':>4s} {'EV%':>7s}"
    )
    print("-" * 98)
    for r in report["tasks"]:
        fm = r["failure_modes"]
        lp = r["layers_pct"]
        ev_e = r["key_deltas"]["ev_rel_err_pct"]
        ev_str = f"{ev_e:+.2f}%" if ev_e is not None else "  N/A "
        print(
            f"{r['slug']:28s} T{r['tier']} {r['tv_method']:8s} {r['score_pct']:6.2f} "
            f"{lp['L1']:5.1f} {lp['L2a']:5.1f} {lp['L2b']:5.1f} {lp['L4']:5.1f} "
            f"{fm['FM1_asc740_dtl']:>4s} {fm['FM2_oplease_tax_shield']:>4s} {fm['FM3_bridge_min_cash']:>4s} "
            f"{fm['FM4_sec174_rd_double_deduct']:>4s} {fm['FM5_nonlinear_recession_cascade']:>4s} {ev_str:>7s}"
        )
    print("-" * 98)
    print("Failure-Mode Incidence Summary:")
    for info in report["failure_mode_summary"].values():
        print(
            f"  - {info['label']:48s}: {info['failed_count']:2d}/{info['applicable_count']:2d} "
            f"({info['incidence_rate']*100:5.1f}%) -> {', '.join(info['failed_tasks']) or 'None'}"
        )
    # Print deep workbook spot checks if available
    wb_audited = [r for r in report["tasks"] if r.get("workbook_audit", {}).get("available")]
    if wb_audited:
        print("-" * 98)
        print(f"Deep Workbook Formula Audit ({len(wb_audited)}/{report['n_tasks']} workbooks inspected):")
        for r in wb_audited:
            wa = r["workbook_audit"]
            extra = f" | Model!C117={wa['spotlight_formula_Model_C117']}" if "spotlight_formula_Model_C117" in wa else ""
            print(f"  - {r['slug']:28s}: {wa['sheet_count']:2d} tabs | B42={wa['vs_b42_formula']} | B44={wa['vs_b44_formula']}{extra}")
    print("=" * 98)


def main() -> None:
    parser = argparse.ArgumentParser(description="Forensic auditor for DCFEval frontier evaluations")
    parser.add_argument("--summary", type=Path, default=DEFAULT_SUMMARY, help="Path to summary JSON")
    parser.add_argument("--manifest", type=Path, default=DEFAULT_MANIFEST, help="Path to dcfeval_manifest.json")
    parser.add_argument("--job-dir", type=Path, default=None, help="Optional Harbor job dir for deep .xlsx audit")
    parser.add_argument("--summary-only", action="store_true", help="Run purely on tracked summary JSON (CI-safe)")
    parser.add_argument("--out-json", type=Path, default=None, help="Optional path to save structured audit JSON")
    args = parser.parse_args()

    job_dir = None if args.summary_only else args.job_dir
    report = run_audit(args.summary, args.manifest, job_dir)
    print_report(report)

    if args.out_json is not None:
        args.out_json.parent.mkdir(parents=True, exist_ok=True)
        args.out_json.write_text(json.dumps(report, indent=2) + "\n")
        print(f"Saved forensic JSON -> {args.out_json}")

    # Integrity assertions for CI usage
    assert report["n_tasks"] == 12, f"Expected 12 tasks, got {report['n_tasks']}"
    assert all(r["zero_ambiguity_checks"]["wacc_intermediates"] == "5/5" for r in report["tasks"])
    assert all(
        _parse_ratio(r["zero_ambiguity_checks"]["forecast_operating"])[0]
        == _parse_ratio(r["zero_ambiguity_checks"]["forecast_operating"])[1]
        for r in report["tasks"]
    )
    sys.exit(0)


if __name__ == "__main__":
    main()
