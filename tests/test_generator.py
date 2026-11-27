"""Comprehensive financial, accounting, tax, valuation & Harbor-packaging unit test suite for DCFEval.

Run with:
    pytest -v tests/
"""

from __future__ import annotations

import copy
import csv
import json
import math
from pathlib import Path

import pytest

from generator.archetypes import synthesize_task_spec
from generator.build_dataset import _tier_schedule
from generator.dcf_engine import solve_dcf

REPO_ROOT = Path(__file__).resolve().parent.parent
CORPUS_PATH = REPO_ROOT / "generator" / "corpus" / "real_company_baselines.json"
MANIFEST_PATH = REPO_ROOT / "dcfeval_manifest.json"
DCFEVAL_DIR = REPO_ROOT / "DCFEval"


@pytest.fixture(scope="module")
def corpus_companies() -> list[dict]:
    data = json.loads(CORPUS_PATH.read_text())
    return data["companies"]


@pytest.fixture(scope="module")
def twelve_specs_and_truths(corpus_companies: list[dict]) -> list[tuple]:
    tiers = _tier_schedule(12)
    out = []
    for idx in range(12):
        spec = synthesize_task_spec(
            baseline=corpus_companies[idx % len(corpus_companies)],
            index=idx,
            tier=tiers[idx],
            seed=2026,
        )
        truth = solve_dcf(spec)
        out.append((spec, truth))
    return out


# ---------------------------------------------------------------------------
# 1. Core Accounting & Integrated 3-Statement Identities
# ---------------------------------------------------------------------------

def test_three_statement_balance_sheet_exact_zero(twelve_specs_and_truths):
    """Assets == Liabilities + Stockholders' Equity across every forecast year on all 12 tasks."""
    for spec, truth in twelve_specs_and_truths:
        n = spec.forecast_years
        assert len(truth.ts_balance_check) == n
        for yr in range(n):
            diff = abs(truth.ts_total_assets[yr] - truth.ts_total_liab_and_equity[yr])
            assert diff < 1e-4, f"{spec.slug} Y{yr+1} BS imbalance: {diff}"
            assert abs(truth.ts_balance_check[yr]) < 1e-4
            assert abs(
                truth.ts_total_liab_and_equity[yr]
                - (truth.ts_total_liabilities[yr] + truth.ts_total_equity[yr])
            ) < 1e-4


def test_cash_flow_statement_reconciliation(twelve_specs_and_truths):
    """Net Change in Cash == CFO + CFI + CFF and Ending Cash rolls forward continuously."""
    for spec, truth in twelve_specs_and_truths:
        n = spec.forecast_years
        for yr in range(n):
            expected_chg = truth.ts_cfo[yr] + truth.ts_cfi[yr] + truth.ts_cff[yr]
            assert math.isclose(truth.ts_net_change_in_cash[yr], expected_chg, rel_tol=1e-6, abs_tol=1e-4), (
                f"{spec.slug} Y{yr+1} cash flow mismatch"
            )
            if yr > 0:
                assert math.isclose(
                    truth.ts_ending_cash[yr],
                    truth.ts_ending_cash[yr - 1] + truth.ts_net_change_in_cash[yr],
                    rel_tol=1e-6,
                    abs_tol=1e-4,
                ), f"{spec.slug} Y{yr+1} ending cash roll-forward mismatch"


def test_income_statement_and_ebt_identities(twelve_specs_and_truths):
    """EBT == EBIT - CashInt - PIKInt - DebtCostAmort + IntInc; Net Income == EBT - CashTax - DefTax."""
    for spec, truth in twelve_specs_and_truths:
        for yr in range(spec.forecast_years):
            ebt_calc = (
                truth.ebit[yr]
                - truth.ts_cash_interest_expense[yr]
                - truth.ts_pik_interest_expense[yr]
                - truth.ts_noncash_debt_cost_amort[yr]
                + truth.ts_interest_income[yr]
            )
            assert math.isclose(truth.ts_ebt[yr], ebt_calc, rel_tol=1e-6, abs_tol=1e-3), (
                f"{spec.slug} Y{yr+1} EBT identity violated"
            )
            ni_calc = truth.ts_ebt[yr] - truth.ts_levered_cash_taxes[yr] - truth.ts_deferred_tax_expense[yr]
            assert math.isclose(truth.ts_net_income[yr], ni_calc, rel_tol=1e-6, abs_tol=1e-3), (
                f"{spec.slug} Y{yr+1} Net Income identity violated"
            )


# ---------------------------------------------------------------------------
# 2. Tax, WACC & Hamada (1-t) Beta Theoretical Invariants
# ---------------------------------------------------------------------------

def test_blended_tax_and_cost_of_debt_invariants(twelve_specs_and_truths):
    """Federal + deductible state blended rate and Market-Value YTW Kd bounds hold across all tasks."""
    for spec, truth in twelve_specs_and_truths:
        expected_tax = spec.federal_tax_rate + spec.state_tax_rate * (1.0 - spec.federal_tax_rate)
        assert math.isclose(truth.blended_tax_rate, expected_tax, rel_tol=1e-9, abs_tol=1e-9)

        assert math.isclose(
            truth.aftertax_cost_of_debt,
            truth.pretax_cost_of_debt * (1.0 - truth.blended_tax_rate),
            rel_tol=1e-9,
            abs_tol=1e-9,
        )
        # Market-value weighted pre-tax Kd must lie within [min(tranche/lease yields), max(tranche/lease yields)]
        all_yields = list(truth.tranche_ytms) + ([spec.lease_ibr] if spec.finance_lease_liabilities > 0 else [])
        if spec.enable_op_lease_cap:
            all_yields.append(spec.op_lease_ibr)
        assert min(all_yields) - 1e-6 <= truth.pretax_cost_of_debt <= max(all_yields) + 1e-6


def test_hamada_tax_adjusted_relevering_and_wacc_convexity(twelve_specs_and_truths):
    """Verify exact Hamada (1-t) debt-beta re-levering and WACC convex combination on every year."""
    for spec, truth in twelve_specs_and_truths:
        t = truth.blended_tax_rate
        bu = truth.median_unlevered_beta
        bd = spec.debt_beta
        for yr, w_d in enumerate(spec.target_debt_weight_schedule):
            de = w_d / (1.0 - w_d)
            expected_bl = bu + (bu - bd) * (1.0 - t) * de
            assert math.isclose(truth.annual_relevered_betas[yr], expected_bl, rel_tol=1e-6, abs_tol=1e-6)

            expected_wacc = (1.0 - w_d) * truth.annual_ke[yr] + w_d * truth.aftertax_cost_of_debt
            assert math.isclose(truth.annual_wacc[yr], expected_wacc, rel_tol=1e-6, abs_tol=1e-6)
            assert truth.aftertax_cost_of_debt <= truth.annual_wacc[yr] <= truth.annual_ke[yr] + 1e-9

        assert math.isclose(truth.terminal_wacc, truth.annual_wacc[-1], rel_tol=1e-9)
        assert truth.terminal_wacc > spec.terminal_growth_rate + 0.015


# ---------------------------------------------------------------------------
# 3. DCF Schedule, Dual Terminal Value & 5x5 Sensitivity Invariants
# ---------------------------------------------------------------------------

def test_ufcf_ev_and_terminal_value_formulas(twelve_specs_and_truths):
    """Verify UFCF definition, Q1 stub deduction, EV summation, and Gordon/McKinsey TV formulas."""
    for spec, truth in twelve_specs_and_truths:
        n = spec.forecast_years
        for yr in range(n):
            assert math.isclose(truth.nopat[yr], truth.ebit[yr] - truth.cash_taxes[yr], rel_tol=1e-6, abs_tol=1e-3)
            ufcf_calc = truth.nopat[yr] + truth.total_da[yr] - truth.capex[yr] - truth.delta_nwc[yr]
            assert math.isclose(truth.ufcf_full_year[yr], ufcf_calc, rel_tol=1e-6, abs_tol=1e-3)
            if yr == 0:
                assert math.isclose(
                    truth.ufcf_discounted_basis[0],
                    truth.ufcf_full_year[0] - truth.q1_actual_ufcf,
                    rel_tol=1e-6,
                    abs_tol=1e-3,
                )
            else:
                assert math.isclose(truth.ufcf_discounted_basis[yr], truth.ufcf_full_year[yr], rel_tol=1e-9)

        assert math.isclose(truth.sum_pv_ufcf, sum(truth.pv_ufcf), rel_tol=1e-6, abs_tol=1e-3)
        assert math.isclose(truth.ev_pgm, truth.sum_pv_ufcf + truth.pv_tv_pgm, rel_tol=1e-6, abs_tol=1e-3)
        assert math.isclose(truth.ev_exit, truth.sum_pv_ufcf + truth.pv_tv_exit, rel_tol=1e-6, abs_tol=1e-3)

        # Verify exact Terminal Value formula (Gordon vs McKinsey Value Driver)
        g = spec.terminal_growth_rate
        w = truth.terminal_wacc
        if spec.use_mckinsey_value_driver_tv:
            expected_tv = truth.ebit[-1] * (1.0 - truth.blended_tax_rate) * (1.0 + g) * (1.0 - g / spec.terminal_ronic) / (w - g)
        else:
            expected_tv = truth.ufcf_full_year[-1] * (1.0 + g) / (w - g)
        assert math.isclose(truth.tv_pgm, expected_tv, rel_tol=1e-6, abs_tol=1e-2)
        assert math.isclose(truth.tv_exit, truth.ebitda[-1] * spec.exit_ebitda_multiple, rel_tol=1e-6, abs_tol=1e-2)


def test_sensitivity_matrix_center_and_monotonicity(twelve_specs_and_truths):
    """Center cell of 5x5 sensitivity equals base EV_PGM; EV decreases in WACC and increases in TGR."""
    for spec, truth in twelve_specs_and_truths:
        mat = truth.sens_ev_pgm_matrix
        assert len(mat) == 5 and all(len(row) == 5 for row in mat)
        assert math.isclose(mat[2][2], truth.ev_pgm, rel_tol=1e-5, abs_tol=1e-1)
        for r in range(5):
            for c in range(4):
                assert mat[r][c + 1] > mat[r][c], f"{spec.slug} EV not increasing in TGR at row {r}"
        for c in range(5):
            for r in range(4):
                assert mat[r + 1][c] < mat[r][c], f"{spec.slug} EV not decreasing in WACC at col {c}"


# ---------------------------------------------------------------------------
# 4. Institutional Mechanism Causal Invariants (ASC 740 DTL, Bridge, §83(h) vs §1032)
# ---------------------------------------------------------------------------

def test_asc740_rd_capitalization_dtl_causal_invariant(twelve_specs_and_truths):
    """Toggling Damodaran R&D capitalization strictly increases Ending DTL while keeping BS balanced."""
    # Find a task with R&D capitalization enabled (dcf_01)
    spec_on, truth_on = next((s, t) for s, t in twelve_specs_and_truths if s.enable_rd_cap)
    spec_off = copy.deepcopy(spec_on)
    spec_off.enable_rd_cap = False
    truth_off = solve_dcf(spec_off)

    # Turning on R&D capitalization must strictly raise DTL (Research Asset * tax rate) and keep BS balanced!
    assert truth_on.ts_ending_dtl[-1] > truth_off.ts_ending_dtl[-1] + 50.0
    assert all(abs(x) < 1e-4 for x in truth_off.ts_balance_check)


def test_economic_bridge_deducts_min_cash_and_repat_wht(twelve_specs_and_truths):
    """Excess cash strictly deducts Minimum Operating Cash and Foreign Repatriation WHT."""
    for spec, truth in twelve_specs_and_truths:
        expected_min_cash = spec.min_operating_cash_pct_adj_rev * truth.adj_fy0_continuing_rev
        assert math.isclose(truth.min_operating_cash, expected_min_cash, rel_tol=1e-6, abs_tol=1e-3)
        expected_excess = (
            truth.proforma_unrestricted_cash
            - truth.min_operating_cash
            + spec.bs_short_term_investments
            - spec.trapped_foreign_cash * spec.repatriation_wht_rate
        )
        assert math.isclose(truth.excess_cash_and_st, expected_excess, rel_tol=1e-6, abs_tol=1e-3)
        assert math.isclose(
            truth.associates_fmv_in_bridge,
            spec.assoc_shares_m * spec.assoc_market_price,
            rel_tol=1e-6,
            abs_tol=1e-3,
        )


def test_irc_sec83h_nqso_tax_shield_reduces_dilution_vs_sec1032_warrant(twelve_specs_and_truths):
    """In-the-money NQSOs (IRC §83(h)) must produce strictly fewer net dilutive shares than §1032 Warrants."""
    spec_base, truth_base = twelve_specs_and_truths[0]
    spec_no_shield = copy.deepcopy(spec_base)
    spec_no_shield.enable_nqso_tax_shield = False
    truth_no_shield = solve_dcf(spec_no_shield)

    # Removing the §83(h) tax benefit strictly increases fully diluted shares and reduces implied share price!
    assert truth_no_shield.pgm_diluted_shares_m > truth_base.pgm_diluted_shares_m
    assert truth_no_shield.pgm_implied_share_price_rc < truth_base.pgm_implied_share_price_rc


# ---------------------------------------------------------------------------
# 5. L4 5-Way Perturbation Monotonicity & Determinism
# ---------------------------------------------------------------------------

def test_five_way_perturbation_economic_signs(twelve_specs_and_truths):
    """All 5 L4 perturbations must exhibit strictly valid economic signs across all 12 tasks."""
    for spec, truth in twelve_specs_and_truths:
        assert truth.perturb_tgr_plus_50bps_delta_ev > 0, f"{spec.slug} TGR +50bps must raise EV"
        assert truth.perturb_exit_mult_plus_1x_delta_ev > 0, f"{spec.slug} Exit +1x must raise EV_Exit"
        assert truth.perturb_rf_plus_100bps_wacc > truth.terminal_wacc, f"{spec.slug} Rf +100bps must raise WACC"
        assert truth.perturb_rf_plus_100bps_delta_ev < 0, f"{spec.slug} Rf +100bps must lower EV"
        assert truth.perturb_growth_plus_100bps_delta_ev > 0, f"{spec.slug} Seg1 +100bps must raise EV"
        assert truth.perturb_recession_minus_25pct_delta_ev < 0, f"{spec.slug} Seg1 -25% must lower EV"
        assert truth.perturb_recession_minus_25pct_price_out < truth.pgm_implied_share_price_out


def test_deterministic_reproducibility_and_seed_uniqueness(corpus_companies):
    """Same seed yields bit-identical ground truth; distinct seeds yield unique companies & valuations."""
    b0 = corpus_companies[0]
    spec_a = synthesize_task_spec(baseline=b0, index=0, tier=1, seed=2026)
    spec_b = synthesize_task_spec(baseline=b0, index=0, tier=1, seed=2026)
    spec_c = synthesize_task_spec(baseline=b0, index=0, tier=1, seed=9999)

    truth_a = solve_dcf(spec_a)
    truth_b = solve_dcf(spec_b)
    truth_c = solve_dcf(spec_c)

    assert truth_a.to_dict() == truth_b.to_dict()
    assert spec_a.fictional_ticker != spec_c.fictional_ticker or truth_a.ev_pgm != truth_c.ev_pgm


# ---------------------------------------------------------------------------
# 6. Locked DCFEval/ Harbor Package & Dataroom Integrity (12/12 Tasks)
# ---------------------------------------------------------------------------

def test_locked_dcfeval_harbor_structure_and_offline_isolation():
    """All 12 locked tasks in DCFEval/ satisfy Harbor structure, zero templates, and offline network rules."""
    manifest = json.loads(MANIFEST_PATH.read_text())
    assert manifest["n_tasks"] == 12
    assert len(manifest["tasks"]) == 12

    for row in manifest["tasks"]:
        slug = row["slug"]
        tdir = DCFEVAL_DIR / slug
        assert tdir.is_dir(), f"Missing task directory: {tdir}"

        # Required Harbor files
        for rel in [
            "instruction.md",
            "task.toml",
            "environment/Dockerfile",
            "solution/solve.sh",
            "solution/reference.xlsx",
            "tests/test.sh",
            "tests/grade.py",
            "tests/ground_truth.json",
        ]:
            assert (tdir / rel).is_file(), f"Missing {rel} in {slug}"

        # Strictly offline enforcement in task.toml
        toml_txt = (tdir / "task.toml").read_text()
        assert toml_txt.count('network_mode = "no-network"') >= 2, f"{slug} missing no-network isolation"

        # Dataroom must contain 22 raw files and ZERO .xlsx templates!
        data_files = [p for p in (tdir / "environment" / "data").iterdir() if p.is_file() and not p.name.startswith("._")]
        assert len(data_files) == 22, f"{slug} expected 22 dataroom files, got {len(data_files)}"
        assert not any(p.suffix.lower() in (".xlsx", ".xls", ".xlsm") for p in data_files), (
            f"{slug} leaked Excel template into dataroom!"
        )

        # Ground truth matches manifest
        gt = json.loads((tdir / "tests" / "ground_truth.json").read_text())
        assert math.isclose(gt["ev_pgm"], row["ev_pgm"], rel_tol=1e-4, abs_tol=0.05)
        assert math.isclose(gt["terminal_wacc"], row["wacc"], rel_tol=1e-4, abs_tol=1e-4)
        assert math.isclose(gt["pgm_implied_share_price_out"], row["pgm_share_price_out"], rel_tol=1e-4, abs_tol=0.05)


def test_locked_gl_trial_balances_exact_zero_on_all_12_tasks():
    """FY2025A Raw_GL_Trial_Balance.csv Assets == Liabilities + Equity to exact 0.00 on all 12 tasks."""
    for tdir in sorted(DCFEVAL_DIR.glob("dcf_*")):
        gl_path = tdir / "environment" / "data" / "Raw_GL_Trial_Balance.csv"
        assets = liab = equity = 0.0
        with gl_path.open() as f:
            for row in csv.DictReader(f):
                code = int(row["GL_Code"])
                val = float(row["FY2025A"])
                if 1000 <= code < 2000:
                    assets += val
                elif 2000 <= code < 3000:
                    liab += val
                elif 3000 <= code < 4000:
                    equity += val
        diff = abs(assets - (liab + equity))
        assert diff < 0.011, f"{tdir.name} FY2025A GL Trial Balance off by {diff:.4f}"


def test_lifo_to_fifo_dtl_causal_invariant(twelve_specs_and_truths):
    """Toggling LIFO->FIFO reserve strictly increases Ending DTL by LIFO_Reserve * t while keeping BS balanced."""
    spec_on, truth_on = next((s, t) for s, t in twelve_specs_and_truths if s.lifo_reserve_fy0 > 0)
    spec_off = copy.deepcopy(spec_on)
    spec_off.lifo_reserve_fy0 = 0.0
    spec_off.lifo_reserve_fy_prev = 0.0
    truth_off = solve_dcf(spec_off)

    expected_dtl_delta = spec_on.lifo_reserve_fy0 * truth_on.blended_tax_rate
    actual_dtl_delta = truth_on.ts_ending_dtl[-1] - truth_off.ts_ending_dtl[-1]
    assert math.isclose(actual_dtl_delta, expected_dtl_delta, rel_tol=1e-3, abs_tol=1.0)
    assert all(abs(x) < 1e-4 for x in truth_off.ts_balance_check)


def test_nol_buckets_and_sec163j_nonnegativity(twelve_specs_and_truths):
    """Unlevered NOL usage respects combined bucket ceilings and Sec. 163(j) carryforward is non-negative."""
    for spec, truth in twelve_specs_and_truths:
        total_nol_start = spec.sec382_nol_beginning + spec.post2017_nol_beginning
        assert sum(truth.nol_used) <= total_nol_start + 1e-3 + sum(max(0.0, -e) for e in truth.ebit)
        assert all(x >= -1e-6 for x in truth.nol_used)
        assert all(x >= -1e-6 for x in truth.cash_taxes)
        assert all(x >= -1e-6 for x in truth.ts_sec163j_disallowed_cf)


def test_subco_sotp_nci_positive_and_bounded(twelve_specs_and_truths):
    """Standalone foreign SubCo SOTP NCI is strictly positive and bounded; disabled tasks fall back to book NCI."""
    for spec, truth in twelve_specs_and_truths:
        assert 0.0 <= truth.nci_in_bridge < truth.ev_pgm
        if spec.subco.enabled:
            assert truth.subco_wacc > spec.risk_free_rate
            assert truth.intrinsic_nci_value > 0.0
            assert math.isclose(truth.nci_in_bridge, truth.intrinsic_nci_value, rel_tol=1e-6)
        else:
            assert math.isclose(truth.nci_in_bridge, spec.non_controlling_interest_book, rel_tol=1e-6)


def test_tracked_evaluation_results_integrity():
    """Tracked JSON summaries in results/ match published benchmark invariants (Oracle=1.0, Nop=0.0, Opus<=0.80)."""
    oracle = json.loads((REPO_ROOT / "results" / "oracle_final_summary.json").read_text())
    nop = json.loads((REPO_ROOT / "results" / "nop_final_summary.json").read_text())
    opus = json.loads((REPO_ROOT / "results" / "claude_opus_5_5_final_summary.json").read_text())

    assert oracle["mean_reward"] == 1.0 and len(oracle["trials"]) == 12
    assert all(tr["reward"] == 1.0 for tr in oracle["trials"])
    assert nop["mean_reward"] == 0.0
    assert len(opus["trials"]) == 12
    assert 0.70 <= opus["mean_reward"] <= 0.80
    assert any(tr["reward"] == 1.0 for tr in opus["trials"]), "At least one task must prove 100% solvability"
