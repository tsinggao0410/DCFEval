"""Self-contained 4-Layer Anti-Cheat Verifier v5 (Full 3-Stmt + M&A PPA + PIK + 163(j) + SOTP DCF)."""

from __future__ import annotations

from pathlib import Path

GRADE_PY_SOURCE = r'''#!/usr/bin/env python3
"""DCFEval v5 4-Layer Anti-Cheat Deterministic Verifier.

Grading weights (sum = 1.00):
  L0: Structural Gate (file exists, LibreOffice recalculates, Valuation_Summary present)
  L1: Core Valuation Precision (0.40, tight institutional 0.20% rel_tol)
  L2a: DCF Schedules, WACC, Bridge & 5x5 Sensitivity (0.15)
  L2b: Integrated 3-Statement Accuracy incl. PIK, PPA Goodwill & DTL (0.15)
  L3: Formula & Accounting Integrity (0.15 = 0.03 zero errors + 0.06 live formulas + 0.06 BS balance)
  L4: 4-Way Dynamic Perturbation (Rf, TGR, Exit Mult, Seg 1 Growth Shock + Post-Shock BS Balance) (0.15)
"""

from __future__ import annotations

import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

EXCEL_ERROR_TOKENS = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "Err:"}
CELL_REF_RE = re.compile(r"[A-Za-z_][A-Za-z0-9_]*!|\$?[A-Z]{1,3}\$?[0-9]{1,5}")
FUNC_CALL_RE = re.compile(r"[A-Za-z_][A-Za-z0-9_.]*\s*\(")

SUMMARY_SHEET = "Valuation_Summary"
THREE_STMT_SHEET = "Three_Statement_Summary"
FORECAST_START_COL = 3

FORECAST_ROWS = {
    "revenue": 20, "gross_profit": 21, "ebitda": 22, "total_da": 23, "ebit": 24,
    "nol_used": 25, "cash_taxes": 26, "nopat": 27, "capex": 28, "delta_nwc": 29,
    "ufcf_full_year": 30, "ufcf_discounted_basis": 31, "annual_wacc": 32,
    "discount_periods": 33, "discount_factors": 34, "pv_ufcf": 35,
}

TS_ROWS = {
    "ebit": 5, "cash_interest_expense": 6, "pik_interest_expense": 7,
    "noncash_debt_cost_amort": 8, "interest_income": 9, "ebt": 10,
    "levered_cash_taxes": 11, "deferred_tax_expense": 12, "net_income": 13,
    "cfo": 15, "cfi": 16, "cff": 17, "net_change_in_cash": 18,
    "ending_cash": 20, "ending_net_ppe": 21, "ending_intangibles": 22,
    "ending_goodwill": 23, "ending_dta": 24, "total_assets": 25,
    "ending_revolver": 27, "ending_debt_carrying": 28, "ending_dtl": 29,
    "total_liabilities": 30, "ending_common_apic": 31, "ending_retained_earnings": 32,
    "total_equity": 33, "total_liab_and_equity": 34, "balance_check": 35,
}

TS_TRUTH_KEYS = {
    "ebit": "ebit", "cash_interest_expense": "ts_cash_interest_expense",
    "pik_interest_expense": "ts_pik_interest_expense",
    "noncash_debt_cost_amort": "ts_noncash_debt_cost_amort", "interest_income": "ts_interest_income",
    "ebt": "ts_ebt", "levered_cash_taxes": "ts_levered_cash_taxes",
    "deferred_tax_expense": "ts_deferred_tax_expense", "net_income": "ts_net_income",
    "cfo": "ts_cfo", "cfi": "ts_cfi", "cff": "ts_cff", "net_change_in_cash": "ts_net_change_in_cash",
    "ending_cash": "ts_ending_cash", "ending_net_ppe": "ts_ending_net_ppe",
    "ending_intangibles": "ts_ending_intangibles", "ending_goodwill": "ts_ending_goodwill",
    "ending_dta": "ts_ending_dta", "total_assets": "ts_total_assets",
    "ending_revolver": "ts_ending_revolver", "ending_debt_carrying": "ts_ending_debt_carrying",
    "ending_dtl": "ts_ending_dtl", "total_liabilities": "ts_total_liabilities",
    "ending_common_apic": "ts_ending_common_apic", "ending_retained_earnings": "ts_ending_retained_earnings",
    "total_equity": "ts_total_equity", "total_liab_and_equity": "ts_total_liab_and_equity",
}


def find_soffice() -> str:
    for cand in ("libreoffice", "soffice", "/opt/homebrew/bin/soffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        found = shutil.which(cand) if not cand.startswith("/") else (cand if os.path.exists(cand) else None)
        if found:
            return found
    raise RuntimeError("LibreOffice (libreoffice/soffice) not found in environment")


def recalculate_xlsx(src_path: Path, out_dir: Path) -> Path:
    soffice = find_soffice()
    profile_dir = out_dir / "lo_profile"
    profile_dir.mkdir(parents=True, exist_ok=True)
    cmd = [
        soffice, "--headless", "--norestore", "--nolockcheck",
        f"-env:UserInstallation=file://{profile_dir.resolve()}",
        "--convert-to", "xlsx", "--outdir", str(out_dir.resolve()), str(src_path.resolve()),
    ]
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
    if proc.returncode != 0:
        raise RuntimeError(f"LibreOffice recalc failed (rc={proc.returncode}): {proc.stderr[:400]}")
    recalc_path = out_dir / src_path.name
    if not recalc_path.exists():
        cands = list(out_dir.glob("*.xlsx"))
        if not cands:
            raise RuntimeError("LibreOffice produced no recalculated .xlsx output")
        recalc_path = cands[0]
    return recalc_path


def is_error_val(val: Any) -> bool:
    if isinstance(val, str):
        s = val.strip()
        for tok in EXCEL_ERROR_TOKENS:
            if s == tok or s.startswith(tok):
                return True
    return False


def to_float(val: Any) -> float | None:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return None if (math.isnan(val) or math.isinf(val)) else float(val)
    if isinstance(val, str):
        s = val.strip().replace(",", "")
        if not s or is_error_val(s):
            return None
        try:
            return float(s)
        except ValueError:
            return None
    return None


def close_enough(pred: Any, gt: float, rel_tol: float = 0.0020, abs_tol: float = 1e-3) -> tuple[bool, float | None]:
    p = to_float(pred)
    if p is None:
        return False, None
    tol = max(rel_tol * abs(gt), abs_tol)
    return abs(p - gt) <= tol, p


def is_real_formula(raw_val: Any) -> bool:
    if not isinstance(raw_val, str):
        return False
    s = raw_val.strip()
    if not s.startswith("="):
        return False
    body = s[1:].strip()
    if re.fullmatch(r"[+-]?[0-9]+(\.[0-9]+)?([eE][+-]?[0-9]+)?", body):
        return False
    return bool(CELL_REF_RE.search(body) or FUNC_CALL_RE.search(body))


def grade_workbook(xlsx_path: Path, truth_path: Path) -> dict[str, Any]:
    truth = json.loads(truth_path.read_text())
    n = len(truth["forecast_years_labels"])

    report: dict[str, Any] = {
        "reward": 0.0,
        "l0_passed": False,
        "has_three_stmt_sheet": False,
        "l1_score": 0.0,
        "l2_score": 0.0,
        "l2a_dcf_score": 0.0,
        "l2b_3stmt_score": 0.0,
        "l3_errors_score": 0.0,
        "l3_formula_score": 0.0,
        "l3_bs_balance_score": 0.0,
        "l4_perturbation_score": 0.0,
        "error_cells_found": [],
        "l1_checks": {},
        "l2_summary": {},
        "l3_missing_formulas": [],
        "l3_bs_imbalances": [],
        "l4_checks": {},
        "failure_reason": None,
    }

    if not xlsx_path.exists() or xlsx_path.stat().st_size == 0:
        report["failure_reason"] = f"Output file missing or empty: {xlsx_path}"
        return report

    with tempfile.TemporaryDirectory(prefix="dcfeval_verify_") as td:
        tmp_dir = Path(td)
        try:
            work_copy = tmp_dir / "submitted.xlsx"
            shutil.copy2(xlsx_path, work_copy)
            recalc_dir = tmp_dir / "recalc_base"
            recalc_dir.mkdir()
            recalc_path = recalculate_xlsx(work_copy, recalc_dir)
            wb_val = load_workbook(recalc_path, data_only=True)
            wb_fml = load_workbook(work_copy, data_only=False)
        except Exception as exc:
            report["failure_reason"] = f"L0 workbook load/recalc failed: {exc}"
            return report

        if SUMMARY_SHEET not in wb_val.sheetnames:
            report["failure_reason"] = f"L0 missing required worksheet '{SUMMARY_SHEET}' (found: {wb_val.sheetnames})"
            return report

        report["l0_passed"] = True
        has_ts = THREE_STMT_SHEET in wb_val.sheetnames
        report["has_three_stmt_sheet"] = has_ts
        ws_val = wb_val[SUMMARY_SHEET]
        ws_fml = wb_fml[SUMMARY_SHEET]
        ws_ts_val = wb_val[THREE_STMT_SHEET] if has_ts else None
        ws_ts_fml = wb_fml[THREE_STMT_SHEET] if has_ts else None

        # L1: Core Valuation Precision (Weight: 0.40, 0.20% rel_tol)
        l1_targets: list[tuple[str, str, float, float, float]] = [
            ("blended_tax", "B10", truth["blended_tax_rate"], 0.0020, 2e-4),
            ("terminal_wacc", "B16", truth["terminal_wacc"], 0.0020, 2e-4),
            ("pgm_sum_pv_ufcf", "B39", truth["sum_pv_ufcf"], 0.0020, 1e-2),
            ("pgm_tv", "B40", truth["tv_pgm"], 0.0020, 1e-2),
            ("pgm_pv_tv", "B41", truth["pv_tv_pgm"], 0.0020, 1e-2),
            ("pgm_ev", "B42", truth["ev_pgm"], 0.0020, 1e-2),
            ("implied_exit_mult", "B43", truth["implied_exit_multiple_from_pgm"], 0.0035, 1e-2),
            ("pgm_nci_in_bridge", "B47", truth["nci_in_bridge"], 0.0025, 1e-2),
            ("pgm_equity_value", "B49", truth["pgm_equity_value"], 0.0020, 1e-2),
            ("pgm_diluted_shares", "B50", truth["pgm_diluted_shares_m"], 0.0020, 1e-3),
            ("pgm_price_rc", "B51", truth["pgm_implied_share_price_rc"], 0.0020, 1e-2),
            ("pgm_price_final", "B52", truth["pgm_implied_share_price_out"], 0.0020, 1e-2),
            ("exit_sum_pv_ufcf", "C39", truth["sum_pv_ufcf"], 0.0020, 1e-2),
            ("exit_tv", "C40", truth["tv_exit"], 0.0020, 1e-2),
            ("exit_pv_tv", "C41", truth["pv_tv_exit"], 0.0020, 1e-2),
            ("exit_ev", "C42", truth["ev_exit"], 0.0020, 1e-2),
            ("implied_tgr", "C43", truth["implied_tgr_from_exit"], 0.0045, 3e-4),
            ("exit_nci_in_bridge", "C47", truth["nci_in_bridge"], 0.0025, 1e-2),
            ("exit_equity_value", "C49", truth["exit_equity_value"], 0.0020, 1e-2),
            ("exit_diluted_shares", "C50", truth["exit_diluted_shares_m"], 0.0020, 1e-3),
            ("exit_price_rc", "C51", truth["exit_implied_share_price_rc"], 0.0020, 1e-2),
            ("exit_price_final", "C52", truth["exit_implied_share_price_out"], 0.0020, 1e-2),
        ]
        l1_hits = 0
        for name, cell_ref, gt, rtol, atol in l1_targets:
            ok, pred = close_enough(ws_val[cell_ref].value, gt, rel_tol=rtol, abs_tol=atol)
            l1_hits += int(ok)
            report["l1_checks"][name] = {
                "cell": cell_ref, "passed": ok, "pred": pred, "gt": round(gt, 6),
                "rel_err": (abs(pred - gt) / max(abs(gt), 1e-9)) if pred is not None else None,
            }
        l1_frac = l1_hits / len(l1_targets)
        report["l1_score"] = round(l1_frac, 6)

        # L2a (0.15): DCF Schedules, WACC, Bridge & 5x5 Sensitivity; L2b (0.15): Integrated 3-Statement
        l2_buckets: dict[str, list[bool]] = {
            "wacc_intermediates": [], "forecast_operating": [], "forecast_tax_nol": [],
            "forecast_nwc_capex_ufcf": [], "forecast_discounting": [], "proforma_bridge": [],
            "sensitivity_5x5": [], "three_stmt_is_cfs": [], "three_stmt_bs": [],
        }

        def _rec(bucket: str, ws_target: Any, cell_ref: str, gt: float, rtol: float = 0.0025, atol: float = 1e-2) -> None:
            ok = False
            if ws_target is not None:
                ok, _ = close_enough(ws_target[cell_ref].value, gt, rel_tol=rtol, abs_tol=atol)
            l2_buckets[bucket].append(ok)

        _rec("wacc_intermediates", ws_val, "B11", truth["median_unlevered_beta"], 0.0025, 5e-4)
        _rec("wacc_intermediates", ws_val, "B12", truth["terminal_relevered_beta"], 0.0025, 5e-4)
        _rec("wacc_intermediates", ws_val, "B13", truth["terminal_cost_of_equity"], 0.0025, 3e-4)
        _rec("wacc_intermediates", ws_val, "B14", truth["pretax_cost_of_debt"], 0.0025, 3e-4)
        _rec("wacc_intermediates", ws_val, "B15", truth["aftertax_cost_of_debt"], 0.0025, 3e-4)

        bucket_map = {
            "revenue": "forecast_operating", "gross_profit": "forecast_operating",
            "ebitda": "forecast_operating", "total_da": "forecast_operating", "ebit": "forecast_operating",
            "nol_used": "forecast_tax_nol", "cash_taxes": "forecast_tax_nol", "nopat": "forecast_tax_nol",
            "capex": "forecast_nwc_capex_ufcf", "delta_nwc": "forecast_nwc_capex_ufcf",
            "ufcf_full_year": "forecast_nwc_capex_ufcf", "ufcf_discounted_basis": "forecast_nwc_capex_ufcf",
            "annual_wacc": "forecast_discounting", "discount_periods": "forecast_discounting",
            "discount_factors": "forecast_discounting", "pv_ufcf": "forecast_discounting",
        }
        for metric, row_num in FORECAST_ROWS.items():
            series = truth[metric]
            bname = bucket_map[metric]
            atol = 5e-4 if metric in ("annual_wacc", "discount_periods", "discount_factors") else 2e-2
            for i in range(n):
                _rec(bname, ws_val, f"{get_column_letter(FORECAST_START_COL + i)}{row_num}", series[i], 0.0025, atol)

        _rec("proforma_bridge", ws_val, "B44", truth["excess_cash_and_st"], 0.0025, 1e-2)
        _rec("proforma_bridge", ws_val, "C44", truth["excess_cash_and_st"], 0.0025, 1e-2)
        _rec("proforma_bridge", ws_val, "B45", truth["associates_fmv_in_bridge"], 0.0025, 1e-2)
        _rec("proforma_bridge", ws_val, "C45", truth["associates_fmv_in_bridge"], 0.0025, 1e-2)
        _rec("proforma_bridge", ws_val, "B46", truth["pgm_debt_in_bridge"], 0.0025, 1e-2)
        _rec("proforma_bridge", ws_val, "C46", truth["exit_debt_in_bridge"], 0.0025, 1e-2)
        _rec("proforma_bridge", ws_val, "B48", truth["pgm_other_debt_like"], 0.0025, 1e-2)
        _rec("proforma_bridge", ws_val, "C48", truth["exit_other_debt_like"], 0.0025, 1e-2)

        for r_i in range(5):
            _rec("sensitivity_5x5", ws_val, f"B{56 + r_i}", truth["sens_wacc_axis"][r_i], 0.0025, 3e-4)
            for c_i in range(5):
                if r_i == 0:
                    _rec("sensitivity_5x5", ws_val, f"{get_column_letter(3 + c_i)}55", truth["sens_tgr_axis"][c_i], 0.0025, 3e-4)
                _rec("sensitivity_5x5", ws_val, f"{get_column_letter(3 + c_i)}{56 + r_i}", truth["sens_ev_pgm_matrix"][r_i][c_i], 0.0030, 2e-2)

        is_cfs_keys = {
            "ebit", "cash_interest_expense", "pik_interest_expense", "noncash_debt_cost_amort",
            "interest_income", "ebt", "levered_cash_taxes", "deferred_tax_expense", "net_income",
            "cfo", "cfi", "cff", "net_change_in_cash",
        }
        for ts_key, truth_key in TS_TRUTH_KEYS.items():
            row_num = TS_ROWS[ts_key]
            bname = "three_stmt_is_cfs" if ts_key in is_cfs_keys else "three_stmt_bs"
            series = truth[truth_key]
            for i in range(n):
                _rec(bname, ws_ts_val, f"{get_column_letter(FORECAST_START_COL + i)}{row_num}", series[i], 0.0030, 3e-2)

        dcf_keys = ["wacc_intermediates", "forecast_operating", "forecast_tax_nol", "forecast_nwc_capex_ufcf", "forecast_discounting", "proforma_bridge", "sensitivity_5x5"]
        ts_keys = ["three_stmt_is_cfs", "three_stmt_bs"]
        l2a_vals = [x for k in dcf_keys for x in l2_buckets[k]]
        l2b_vals = [x for k in ts_keys for x in l2_buckets[k]]
        l2a_frac = sum(l2a_vals) / max(len(l2a_vals), 1)
        l2b_frac = sum(l2b_vals) / max(len(l2b_vals), 1)
        l2_frac = 0.5 * l2a_frac + 0.5 * l2b_frac
        report["l2a_dcf_score"] = round(l2a_frac, 6)
        report["l2b_3stmt_score"] = round(l2b_frac, 6)
        report["l2_score"] = round(l2_frac, 6)
        report["l2_summary"] = {k: f"{sum(v)}/{len(v)}" for k, v in l2_buckets.items()}

        # L3: Formula & Accounting Integrity (0.03 errors + 0.06 formulas + 0.06 BS balance)
        error_cells: list[str] = []
        for sname in wb_val.sheetnames:
            for row in wb_val[sname].iter_rows():
                for cell in row:
                    if is_error_val(cell.value):
                        error_cells.append(f"{sname}!{cell.coordinate}={cell.value}")
        report["error_cells_found"] = error_cells[:30]
        l3_err_frac = 1.0 if len(error_cells) == 0 else max(0.0, 1.0 - 0.25 * len(error_cells))
        report["l3_errors_score"] = round(l3_err_frac, 6)

        fml_targets: list[tuple[str, Any, str]] = []
        for cref in [
            "B10", "B11", "B12", "B13", "B14", "B15", "B16",
            "B39", "B40", "B41", "B42", "B43", "B47", "B49", "B50", "B51", "B52",
            "C39", "C40", "C41", "C42", "C43", "C47", "C49", "C50", "C51", "C52",
        ]:
            fml_targets.append((SUMMARY_SHEET, ws_fml, cref))
        for row_num in FORECAST_ROWS.values():
            for i in range(n):
                fml_targets.append((SUMMARY_SHEET, ws_fml, f"{get_column_letter(FORECAST_START_COL + i)}{row_num}"))
        for r_i in range(5):
            for c_i in range(5):
                fml_targets.append((SUMMARY_SHEET, ws_fml, f"{get_column_letter(3 + c_i)}{56 + r_i}"))
        for row_num in TS_ROWS.values():
            for i in range(n):
                fml_targets.append((THREE_STMT_SHEET, ws_ts_fml, f"{get_column_letter(FORECAST_START_COL + i)}{row_num}"))

        fml_hits = 0
        missing_fml: list[str] = []
        for sname, ws_f, cref in fml_targets:
            if ws_f is not None and is_real_formula(ws_f[cref].value):
                fml_hits += 1
            else:
                missing_fml.append(f"{sname}!{cref}")
        l3_fml_frac = fml_hits / max(len(fml_targets), 1)
        report["l3_formula_score"] = round(l3_fml_frac, 6)
        report["l3_missing_formulas"] = missing_fml[:30]

        bs_hits = 0
        bs_imbalances: list[str] = []
        base_tot_assets_series: list[float | None] = []
        for i in range(n):
            cl = get_column_letter(FORECAST_START_COL + i)
            if ws_ts_val is None or ws_ts_fml is None:
                bs_imbalances.append(f"col_{cl}:missing_sheet")
                base_tot_assets_series.append(None)
                continue
            ta = to_float(ws_ts_val[f"{cl}{TS_ROWS['total_assets']}"].value)
            tle = to_float(ws_ts_val[f"{cl}{TS_ROWS['total_liab_and_equity']}"].value)
            chk = to_float(ws_ts_val[f"{cl}{TS_ROWS['balance_check']}"].value)
            chk_is_fml = is_real_formula(ws_ts_fml[f"{cl}{TS_ROWS['balance_check']}"].value)
            base_tot_assets_series.append(ta)
            if ta is not None and tle is not None and chk is not None and ta > 0 and chk_is_fml and abs(ta - tle) <= 0.05 and abs(chk) <= 0.05:
                bs_hits += 1
            else:
                diff = (ta - tle) if (ta is not None and tle is not None) else None
                bs_imbalances.append(f"col_{cl}:ta={ta},tle={tle},diff={diff},chk={chk},fml={chk_is_fml}")
        l3_bs_frac = bs_hits / max(n, 1)
        report["l3_bs_balance_score"] = round(l3_bs_frac, 6)
        report["l3_bs_imbalances"] = bs_imbalances

        # L4: 5-Way Dynamic & Downside Recession Perturbation + Post-Shock BS Balance Audit (Weight: 0.18)
        def _run_perturbation_multi(
            tag: str, input_cell: str, delta_input: float,
            checks: list[tuple[str, str, str, float, float | None, bool, float | None]], check_bs_balance: bool = False,
        ) -> tuple[list[bool], bool]:
            """checks tuple: (name, sheet_name, cell_coord, expected_val_or_delta, base_val, is_delta, base_gt)."""
            try:
                wb_p = load_workbook(work_copy, data_only=False)
                ws_p = wb_p[SUMMARY_SHEET]
                orig_in = to_float(ws_val[input_cell].value)
                if orig_in is None:
                    report["l4_checks"][tag] = {"passed": False, "reason": "input_base_none"}
                    return [False] * len(checks), False
                ws_p[input_cell].value = orig_in + delta_input
                p_in = tmp_dir / f"perturb_{tag}.xlsx"
                wb_p.save(p_in)
                p_out = tmp_dir / f"recalc_{tag}"
                p_out.mkdir()
                p_rec = recalculate_xlsx(p_in, p_out)
                wb_pv = load_workbook(p_rec, data_only=True)

                results_ok: list[bool] = []
                detail: dict[str, Any] = {"input_cell": input_cell, "delta_input": delta_input, "targets": {}}
                for cname, sname, tcell, exp_v, bval, is_delta, bgt in checks:
                    if sname not in wb_pv.sheetnames:
                        results_ok.append(False)
                        detail["targets"][cname] = {"passed": False, "reason": "missing_sheet"}
                        continue
                    nval = to_float(wb_pv[sname][tcell].value)
                    if nval is None:
                        results_ok.append(False)
                        detail["targets"][cname] = {"passed": False, "reason": "perturbed_none"}
                        continue
                    if is_delta:
                        if bval is None:
                            results_ok.append(False)
                            detail["targets"][cname] = {"passed": False, "reason": "base_none"}
                            continue
                        act_d = nval - bval
                        tol = max(0.03 * abs(exp_v), 1e-3)
                        ok = ((act_d * exp_v) > 0) and abs(act_d - exp_v) <= tol
                        results_ok.append(ok)
                        detail["targets"][cname] = {"passed": ok, "cell": f"{sname}!{tcell}", "actual_delta": round(act_d, 6), "expected_delta": round(exp_v, 6)}
                    else:
                        tol = max(0.005 * abs(exp_v), 0.10)
                        has_fml = is_real_formula(wb_p[sname][tcell].value) if sname in wb_p.sheetnames else False
                        if bgt is not None and abs(exp_v - bgt) > 1e-3 and bval is not None:
                            moved = abs(nval - bval) > 1e-4
                        else:
                            moved = has_fml
                        ok = has_fml and moved and abs(nval - exp_v) <= tol
                        results_ok.append(ok)
                        detail["targets"][cname] = {"passed": ok, "cell": f"{sname}!{tcell}", "actual": round(nval, 4), "expected": round(exp_v, 4), "moved": moved}

                bs_ok = False
                if check_bs_balance and THREE_STMT_SHEET in wb_pv.sheetnames:
                    ws_pts = wb_pv[THREE_STMT_SHEET]
                    all_bal, any_moved, max_diff = True, False, 0.0
                    for i in range(n):
                        cl = get_column_letter(FORECAST_START_COL + i)
                        ta_p = to_float(ws_pts[f"{cl}{TS_ROWS['total_assets']}"].value)
                        tle_p = to_float(ws_pts[f"{cl}{TS_ROWS['total_liab_and_equity']}"].value)
                        if ta_p is None or tle_p is None or ta_p <= 0:
                            all_bal = False; break
                        diff_p = abs(ta_p - tle_p)
                        max_diff = max(max_diff, diff_p)
                        if diff_p > 0.05:
                            all_bal = False
                        if base_tot_assets_series[i] is not None and abs(ta_p - base_tot_assets_series[i]) > 0.01:
                            any_moved = True
                    bs_ok = all_bal and any_moved
                    detail["post_shock_bs_balance"] = {"passed": bs_ok, "all_balanced": all_bal, "assets_moved": any_moved, "max_diff": round(max_diff, 6)}

                detail["passed"] = all(results_ok) and (bs_ok if check_bs_balance else True)
                report["l4_checks"][tag] = detail
                return results_ok, bs_ok
            except Exception as exc:
                report["l4_checks"][tag] = {"passed": False, "reason": str(exc)[:180]}
                return [False] * len(checks), False

        base_ev_pgm = to_float(ws_val["B42"].value)
        base_ev_exit = to_float(ws_val["C42"].value)
        base_wacc = to_float(ws_val["B16"].value)
        base_px_final = to_float(ws_val["B52"].value)
        last_cl = get_column_letter(FORECAST_START_COL + n - 1)
        base_term_debt = to_float(ws_ts_val[f"{last_cl}{TS_ROWS['ending_debt_carrying']}"].value) if ws_ts_val is not None else None
        base_term_cash = to_float(ws_ts_val[f"{last_cl}{TS_ROWS['ending_cash']}"].value) if ws_ts_val is not None else None
        base_term_dtl = to_float(ws_ts_val[f"{last_cl}{TS_ROWS['ending_dtl']}"].value) if ws_ts_val is not None else None

        [p1_ok], _ = _run_perturbation_multi(
            "tgr_plus_50bps", "B6", 0.005,
            [("ev_pgm", SUMMARY_SHEET, "B42", truth["perturb_tgr_plus_50bps_delta_ev"], base_ev_pgm, True, None)],
        )
        [p2_ok], _ = _run_perturbation_multi(
            "exit_mult_plus_1x", "B7", 1.0,
            [("ev_exit", SUMMARY_SHEET, "C42", truth["perturb_exit_mult_plus_1x_delta_ev"], base_ev_exit, True, None)],
        )
        [p3a_ok, p3b_ok], _ = _run_perturbation_multi(
            "rf_plus_100bps", "B4", 0.01,
            [
                ("terminal_wacc", SUMMARY_SHEET, "B16", truth["perturb_rf_plus_100bps_wacc"] - truth["terminal_wacc"], base_wacc, True, None),
                ("ev_pgm", SUMMARY_SHEET, "B42", truth["perturb_rf_plus_100bps_delta_ev"], base_ev_pgm, True, None),
            ],
        )
        [p4_ev_ok], p4_bs_ok = _run_perturbation_multi(
            "seg0_growth_plus_100bps", "B8", 0.01,
            [("ev_pgm", SUMMARY_SHEET, "B42", truth["perturb_growth_plus_100bps_delta_ev"], base_ev_pgm, True, None)],
            check_bs_balance=True,
        )
        [p5_ev_ok, p5_px_ok, p5_debt_ok, p5_cash_ok, p5_dtl_ok], p5_bs_ok = _run_perturbation_multi(
            "seg0_recession_minus_25pct", "B8", -0.25,
            [
                ("ev_pgm_delta", SUMMARY_SHEET, "B42", truth["perturb_recession_minus_25pct_delta_ev"], base_ev_pgm, True, None),
                ("price_final", SUMMARY_SHEET, "B52", truth["perturb_recession_minus_25pct_price_out"], base_px_final, False, truth["pgm_implied_share_price_out"]),
                ("terminal_debt_carr", THREE_STMT_SHEET, f"{last_cl}{TS_ROWS['ending_debt_carrying']}", truth["perturb_recession_minus_25pct_end_debt_carr"], base_term_debt, False, truth["ts_ending_debt_carrying"][-1]),
                ("terminal_cash", THREE_STMT_SHEET, f"{last_cl}{TS_ROWS['ending_cash']}", truth["perturb_recession_minus_25pct_end_cash"], base_term_cash, False, truth["ts_ending_cash"][-1]),
                ("terminal_dtl", THREE_STMT_SHEET, f"{last_cl}{TS_ROWS['ending_dtl']}", truth["perturb_recession_minus_25pct_end_dtl"], base_term_dtl, False, truth["ts_ending_dtl"][-1]),
            ],
            check_bs_balance=True,
        )

        p5_score = (int(p5_ev_ok) + int(p5_px_ok) + int(p5_debt_ok) + int(p5_cash_ok) + int(p5_dtl_ok) + int(p5_bs_ok)) / 6.0
        l4_frac = (int(p1_ok) + int(p2_ok) + 0.5 * int(p3a_ok) + 0.5 * int(p3b_ok) + 0.5 * int(p4_ev_ok) + 0.5 * int(p4_bs_ok) + 2.0 * p5_score) / 6.0
        report["l4_perturbation_score"] = round(l4_frac, 6)

        total_reward = (
            0.37 * l1_frac + 0.14 * l2a_frac + 0.21 * l2b_frac
            + 0.02 * l3_err_frac + 0.05 * l3_fml_frac + 0.05 * l3_bs_frac + 0.16 * l4_frac
        )
        if total_reward > 0.99999:
            total_reward = 1.0
        report["reward"] = round(total_reward, 4)
        return report


def main() -> None:
    if len(sys.argv) < 3:
        print("Usage: grade.py <output.xlsx> <ground_truth.json> [verifier_log_dir]", file=sys.stderr)
        sys.exit(2)

    xlsx_path = Path(sys.argv[1])
    truth_path = Path(sys.argv[2])
    log_dir = Path(sys.argv[3]) if len(sys.argv) >= 4 else Path("/logs/verifier")
    log_dir.mkdir(parents=True, exist_ok=True)

    result = grade_workbook(xlsx_path, truth_path)

    (log_dir / "reward.txt").write_text(f"{result['reward']:.4f}\n")
    reward_metrics = {
        "reward": result["reward"],
        "l1_valuation_precision": result["l1_score"],
        "l2a_dcf_schedules": result["l2a_dcf_score"],
        "l2b_3stmt_accuracy": result["l2b_3stmt_score"],
        "l3_zero_errors": result["l3_errors_score"],
        "l3_formula_coverage": result["l3_formula_score"],
        "l3_bs_balance": result["l3_bs_balance_score"],
        "l4_perturbation_linkage": result["l4_perturbation_score"],
    }
    (log_dir / "reward.json").write_text(json.dumps(reward_metrics, indent=2) + "\n")
    (log_dir / "grade_report.json").write_text(json.dumps(result, indent=2) + "\n")

    print(
        f"[DCFEval v5 Verifier] reward={result['reward']:.4f} | "
        f"L1={result['l1_score']:.3f} L2a={result['l2a_dcf_score']:.3f} L2b={result['l2b_3stmt_score']:.3f} "
        f"L3_err={result['l3_errors_score']:.3f} L3_fml={result['l3_formula_score']:.3f} "
        f"L3_bs={result['l3_bs_balance_score']:.3f} L4={result['l4_perturbation_score']:.3f}"
    )


if __name__ == "__main__":
    main()
'''

TEST_SH_SOURCE = """#!/usr/bin/env bash
set -uo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
mkdir -p /logs/verifier

if ! python3 "$SCRIPT_DIR/grade.py" /workspace/output.xlsx "$SCRIPT_DIR/ground_truth.json" /logs/verifier; then
  echo "0.0000" > /logs/verifier/reward.txt
fi
"""


def write_verifier_files(tests_dir: Path, truth_json: str) -> None:
    tests_dir.mkdir(parents=True, exist_ok=True)
    (tests_dir / "ground_truth.json").write_text(truth_json)
    grade_path = tests_dir / "grade.py"
    grade_path.write_text(GRADE_PY_SOURCE)
    grade_path.chmod(0o755)
    test_sh = tests_dir / "test.sh"
    test_sh.write_text(TEST_SH_SOURCE)
    test_sh.chmod(0o755)
