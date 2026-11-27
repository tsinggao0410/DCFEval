"""Automated anti-cheat regression suite for the DCFEval v3 4-layer verifier.

Verifies five adversarial scenarios against a generated v3 task:
  1. Oracle reference.xlsx                  -> MUST score 1.0000 (all L0-L4 green)
  2. Hardcoded-values cheat workbook        -> L3_fml=0, L3_bs=0, L4=0 (score <= 0.70)
  3. Formula error (#DIV/0!) injection      -> L3 zero_errors penalized
  4. Decoupled TGR input (B6 bypass)        -> L4 perturbation penalized
  5. Balance Sheet plug / imbalance cheat   -> L3_bs AND L4 post-shock BS balance penalized
"""

from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook


def _run_grade(grade_py: Path, xlsx: Path, truth: Path, log_dir: Path) -> dict:
    log_dir.mkdir(parents=True, exist_ok=True)
    subprocess.run(
        [sys.executable, str(grade_py), str(xlsx), str(truth), str(log_dir)],
        capture_output=True,
        text=True,
        check=True,
    )
    return json.loads((log_dir / "grade_report.json").read_text())


def main() -> None:
    task_dir = sorted(Path("DCFEval").glob("dcf_*"))[0]
    grade_py = task_dir / "tests" / "grade.py"
    truth = task_dir / "tests" / "ground_truth.json"
    ref_xlsx = task_dir / "solution" / "reference.xlsx"
    print(f"[anti-cheat v3] Testing verifier on {task_dir.name}")

    with tempfile.TemporaryDirectory(prefix="dcfeval_anticheat_") as td:
        tmp = Path(td)

        # 1. Oracle clean pass
        r_oracle = _run_grade(grade_py, ref_xlsx, truth, tmp / "case1_oracle")
        print(
            f"  Case 1 (Oracle reference)        : reward={r_oracle['reward']:.4f} "
            f"(L3_fml={r_oracle['l3_formula_score']:.3f}, L3_bs={r_oracle['l3_bs_balance_score']:.3f}, L4={r_oracle['l4_perturbation_score']:.3f})"
        )
        assert r_oracle["reward"] == 1.0, f"Expected 1.0, got {r_oracle['reward']}"

        # 2. Hardcode cheat (recalculate once via LibreOffice, save raw values only -> zero formulas)
        sys.path.insert(0, str(task_dir / "tests"))
        import grade as grade_mod  # noqa: E402

        rec_dir = tmp / "rec_tmp"
        rec_dir.mkdir()
        recalc_ref = grade_mod.recalculate_xlsx(ref_xlsx, rec_dir)
        wb_vals = load_workbook(recalc_ref, data_only=True)
        hardcoded_path = tmp / "hardcoded.xlsx"
        wb_vals.save(hardcoded_path)
        r_cheat = _run_grade(grade_py, hardcoded_path, truth, tmp / "case2_hardcoded")
        print(
            f"  Case 2 (Hardcoded values cheat)  : reward={r_cheat['reward']:.4f} "
            f"(L3_fml={r_cheat['l3_formula_score']:.3f}, L3_bs={r_cheat['l3_bs_balance_score']:.3f}, L4={r_cheat['l4_perturbation_score']:.3f})"
        )
        assert r_cheat["l3_formula_score"] == 0.0
        assert r_cheat["l3_bs_balance_score"] == 0.0
        assert r_cheat["l4_perturbation_score"] == 0.0
        assert r_cheat["reward"] <= 0.75, f"Hardcoded cheat reward too high: {r_cheat['reward']}"

        # 3. Formula error injection (#DIV/0!) on a supporting sheet
        err_path = tmp / "err_injected.xlsx"
        shutil.copy2(ref_xlsx, err_path)
        wb_err = load_workbook(err_path, data_only=False)
        wb_err["Assumptions"]["Z10"] = "=1/0"
        wb_err["Assumptions"]["Z11"] = "=1/0"
        wb_err.save(err_path)
        r_err = _run_grade(grade_py, err_path, truth, tmp / "case3_error")
        print(f"  Case 3 (Error injection #DIV/0!) : reward={r_err['reward']:.4f} (L3_err={r_err['l3_errors_score']:.3f}, errors={len(r_err['error_cells_found'])})")
        assert r_err["l3_errors_score"] < 1.0 and len(r_err["error_cells_found"]) >= 2

        # 4. Decoupled input cell (hardcode TGR in TV formula instead of referencing B6 -> breaks L4)
        decoupled_path = tmp / "decoupled.xlsx"
        shutil.copy2(ref_xlsx, decoupled_path)
        wb_dec = load_workbook(decoupled_path, data_only=False)
        ws_s = wb_dec["Valuation_Summary"]
        tgr_val = ws_s["B6"].value
        ws_s["B40"].value = ws_s["B40"].value.replace("$B$6", str(tgr_val))
        wb_dec.save(decoupled_path)
        r_dec = _run_grade(grade_py, decoupled_path, truth, tmp / "case4_decoupled")
        print(f"  Case 4 (Decoupled TGR input L4)  : reward={r_dec['reward']:.4f} (L4={r_dec['l4_perturbation_score']:.3f})")
        assert r_dec["l4_perturbation_score"] < 1.0

        # 5. Balance Sheet imbalance injection (+50 into Total Assets C25 on Three_Statement_Summary!)
        imbal_path = tmp / "bs_imbalanced.xlsx"
        shutil.copy2(ref_xlsx, imbal_path)
        wb_im = load_workbook(imbal_path, data_only=False)
        wb_im["Three_Statement_Summary"]["C25"] = wb_im["Three_Statement_Summary"]["C25"].value + "+50"
        wb_im.save(imbal_path)
        r_im = _run_grade(grade_py, imbal_path, truth, tmp / "case5_bs_imbalance")
        print(
            f"  Case 5 (BS imbalance injection)  : reward={r_im['reward']:.4f} "
            f"(L3_bs={r_im['l3_bs_balance_score']:.3f}, L4={r_im['l4_perturbation_score']:.3f})"
        )
        assert r_im["l3_bs_balance_score"] < 1.0
        assert r_im["l4_perturbation_score"] < 1.0

    print("[anti-cheat v3] ALL 5 ADVERSARIAL VERIFIER CHECKS PASSED!")


if __name__ == "__main__":
    main()
