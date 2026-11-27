"""Deterministic Code-as-Truth Full 3-Statement + M&A PPA + SOTP DCF Engine v5.

Exact analytical solver with zero circularity and mathematical Balance Sheet balance
(< 1e-10 every year, before & after L4 operating growth shock), integrating:
  - Jan 1, 2026 Cash-Free Debt-Free Stock Acquisition (ASC 805 PPA non-tax-deductible
    PP&E & Intangible step-ups -> Acquisition DTL + PPA Goodwill + Phased Synergies + Y1 Integration)
  - Ring-Fenced Domestic (US) vs. Foreign Subsidiary (`SubCo`) Taxation (no cross-border NOL shielding)
  - Senior Subordinated PIK Acquisition Mezzanine Note + IRC Section 163(j) 30% Interest Cap
    (with Disallowed Interest Carryforward DTA roll-forward!)
  - 3-year split-adjusted weekly OLS SLOPE + Blume peer betas (`market_sim.py`)
  - Semi-annual Bond Price -> YTM (`2*RATE`) for WACC Kd vs. Stated Coupon for IS Cash Interest
  - 3-Tier TLB Leverage Pricing Grid + Book vs. Tax IRS Bonus Depreciation + ASC 740 DTA/DTL
  - Real seasonal Q1/H1 Form 10-Q CFS stub subtraction
"""

from __future__ import annotations

import copy
import statistics
from dataclasses import asdict, dataclass
from typing import Any

from generator.market_sim import generate_peer_price_panel, solve_semiannual_ytm
from generator.schema import TaskSpec


@dataclass
class ValuationTruth:
    # Tax & WACC
    blended_tax_rate: float
    adj_fy0_continuing_rev: float
    adj_fy0_continuing_ebitda: float
    adj_fy0_rd_pct: float
    adj_fy0_sm_pct: float
    adj_fy0_ga_pct: float

    # M&A PPA Opening Metrics
    ppa_purchase_price: float
    ppa_dtl_created: float
    ppa_goodwill_created: float
    pf0_goodwill: float

    peer_blume_betas: dict[str, float]
    peer_unlevered_betas: list[float]
    median_unlevered_beta: float
    annual_relevered_betas: list[float]
    annual_ke: list[float]
    tranche_ytms: list[float]
    pretax_cost_of_debt: float
    aftertax_cost_of_debt: float
    annual_wacc: list[float]
    terminal_relevered_beta: float
    terminal_cost_of_equity: float
    terminal_wacc: float

    # Annual DCF projections
    forecast_years_labels: list[int]
    segment_revenues: dict[str, list[float]]
    segment_cogs: dict[str, list[float]]
    intersegment_elim: list[float]
    parent_cont_revenue: list[float]
    target_revenue: list[float]
    revenue: list[float]
    cogs: list[float]
    gross_profit: list[float]
    rd_ex_da: list[float]
    sm_ex_da: list[float]
    ga_ex_da: list[float]
    target_net_opex: list[float]
    sbc_amount: list[float]
    ebitda: list[float]
    depr_existing_ppe: list[float]
    depr_new_capex: list[float]
    depr_ppa_ppe: list[float]
    amort_intangibles: list[float]
    amort_ppa_intangibles: list[float]
    total_da: list[float]
    book_tax_da_diff: list[float]
    ebit: list[float]
    subco_ebit: list[float]
    foreign_cash_taxes: list[float]
    nol_used: list[float]
    cash_taxes: list[float]
    nopat: list[float]
    capex: list[float]

    base_nwc: float
    dso_sched: list[float]
    dio_sched: list[float]
    dpo_sched: list[float]
    nwc: list[float]
    delta_nwc: list[float]

    q1_actual_ufcf: float
    ufcf_full_year: list[float]
    ufcf_discounted_basis: list[float]
    discount_periods: list[float]
    discount_factors: list[float]
    pv_ufcf: list[float]
    sum_pv_ufcf: float

    # Dual TV & EV
    tv_discount_period_pgm: float
    tv_discount_period_exit: float
    tv_discount_factor_pgm: float
    tv_discount_factor_exit: float
    tv_pgm: float
    pv_tv_pgm: float
    ev_pgm: float
    implied_exit_multiple_from_pgm: float
    tv_exit: float
    pv_tv_exit: float
    ev_exit: float
    implied_tgr_from_exit: float

    # Standalone SubCo Intrinsic NCI (with derived CAPM WACC)
    subco_wacc: float
    subco_ev: float
    subco_equity_value: float
    intrinsic_nci_value: float
    nci_in_bridge: float

    # Pro Forma Valuation-Date Bridge & Dilution
    proforma_unrestricted_cash: float
    min_operating_cash: float
    excess_cash_and_st: float
    associates_fmv_in_bridge: float
    aftertax_unfunded_pension: float
    proforma_total_debt_principal: float
    proforma_basic_shares_m: float

    pgm_debt_in_bridge: float
    pgm_other_debt_like: float
    pgm_equity_value: float
    pgm_diluted_shares_m: float
    pgm_implied_share_price_rc: float
    pgm_implied_share_price_out: float

    exit_debt_in_bridge: float
    exit_other_debt_like: float
    exit_equity_value: float
    exit_diluted_shares_m: float
    exit_implied_share_price_rc: float
    exit_implied_share_price_out: float

    # Integrated 3-Statement Forecast (length = forecast_years)
    ts_tlb_effective_rate: list[float]
    ts_cash_interest_expense: list[float]
    ts_pik_interest_expense: list[float]
    ts_noncash_debt_cost_amort: list[float]
    ts_interest_income: list[float]
    ts_ebt: list[float]
    ts_sec163j_disallowed_cf: list[float]
    ts_levered_cash_taxes: list[float]
    ts_deferred_tax_expense: list[float]
    ts_net_income: list[float]
    ts_cfo: list[float]
    ts_cfi: list[float]
    ts_cff: list[float]
    ts_net_change_in_cash: list[float]
    ts_ending_cash: list[float]
    ts_ending_net_ppe: list[float]
    ts_ending_intangibles: list[float]
    ts_ending_goodwill: list[float]
    ts_ending_dta: list[float]
    ts_total_assets: list[float]
    ts_ending_revolver: list[float]
    ts_ending_debt_carrying: list[float]
    ts_ending_dtl: list[float]
    ts_total_liabilities: list[float]
    ts_ending_common_apic: list[float]
    ts_ending_retained_earnings: list[float]
    ts_total_equity: list[float]
    ts_total_liab_and_equity: list[float]
    ts_balance_check: list[float]

    # 5x5 Sensitivity Table
    sens_wacc_axis: list[float]
    sens_tgr_axis: list[float]
    sens_ev_pgm_matrix: list[list[float]]

    # 5-Way L4 Perturbation Ground Truths (incl. Severe -25% Downside Recession Stress!)
    perturb_tgr_plus_50bps_ev_pgm: float
    perturb_tgr_plus_50bps_delta_ev: float
    perturb_exit_mult_plus_1x_ev_exit: float
    perturb_exit_mult_plus_1x_delta_ev: float
    perturb_rf_plus_100bps_wacc: float
    perturb_rf_plus_100bps_ev_pgm: float
    perturb_rf_plus_100bps_delta_ev: float
    perturb_growth_plus_100bps_ev_pgm: float
    perturb_growth_plus_100bps_delta_ev: float
    perturb_recession_minus_25pct_ev_pgm: float
    perturb_recession_minus_25pct_delta_ev: float
    perturb_recession_minus_25pct_price_out: float
    perturb_recession_minus_25pct_end_debt_carr: float
    perturb_recession_minus_25pct_end_cash: float
    perturb_recession_minus_25pct_end_dtl: float

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def _proforma_parent_principals(spec: TaskSpec) -> list[float]:
    principals = [t.principal for t in spec.debt_tranches]
    if spec.subseq_debt_repaid_tranche_idx is not None and spec.subseq_debt_repaid_amount > 0:
        idx = spec.subseq_debt_repaid_tranche_idx
        principals[idx] = max(0.0, principals[idx] - spec.subseq_debt_repaid_amount)
    return principals


def _tlb_grid_spread(spec: TaskSpec, leverage_ratio: float) -> float:
    if leverage_ratio > spec.tlb_grid_hi_lev:
        return spec.tlb_spread_hi
    if leverage_ratio > spec.tlb_grid_lo_lev:
        return spec.tlb_spread_mid
    return spec.tlb_spread_lo


def _solve_subco_intrinsic_nci(
    spec: TaskSpec, seg_revs: dict[str, list[float]], seg_cogs: dict[str, list[float]]
) -> tuple[float, float, float, float, list[float]]:
    """Compute derived SubCo CAPM WACC, standalone EV, Equity, Intrinsic NCI, and annual SubCo EBIT."""
    n = spec.forecast_years
    sc = spec.subco
    if not sc.enabled:
        return 0.0, 0.0, 0.0, spec.non_controlling_interest_book, [0.0] * n

    de_sub = sc.subco_target_wd / (1.0 - sc.subco_target_wd)
    bl_sub = sc.subco_unlevered_beta + (sc.subco_unlevered_beta - sc.subco_debt_beta) * (1.0 - sc.subco_tax_rate) * de_sub
    subco_crp = sc.sov_default_spread * sc.eq_bond_vol_ratio
    ke_sub = spec.risk_free_rate + bl_sub * spec.equity_risk_premium + sc.subco_size_premium + subco_crp
    sub_wacc = (1.0 - sc.subco_target_wd) * ke_sub + sc.subco_target_wd * sc.subco_pretax_kd * (1.0 - sc.subco_tax_rate)
    if sub_wacc <= sc.subco_tgr + 0.015:
        raise ValueError(f"SubCo WACC {sub_wacc:.4f} too close to SubCo TGR {sc.subco_tgr:.4f}")

    sub_seg = spec.segments[sc.segment_index]
    s_rev = seg_revs[sub_seg.name]
    s_cogs = seg_cogs[sub_seg.name]
    s_gp = [s_rev[i] - s_cogs[i] for i in range(n)]
    s_ebitda = [s_gp[i] - s_rev[i] * sc.subco_opex_pct_rev for i in range(n)]
    s_da = [s_rev[i] * sc.subco_da_pct_rev for i in range(n)]
    s_ebit = [s_ebitda[i] - s_da[i] for i in range(n)]
    s_nopat = [s_ebit[i] * (1.0 - sc.subco_tax_rate) if s_ebit[i] > 0 else s_ebit[i] for i in range(n)]
    s_capex = [s_rev[i] * sc.subco_capex_pct_rev for i in range(n)]

    subco_base_rev_rc = (sc.subco_base_rev_local * sc.subco_spot_fx_to_rc) if sc.subco_base_rev_local > 0 else sc.subco_base_rev
    subco_cash_rc = (sc.subco_cash_local * sc.subco_spot_fx_to_rc) if sc.subco_cash_local > 0 else sc.subco_cash
    subco_debt_rc = (sc.subco_debt_local * sc.subco_spot_fx_to_rc) if sc.subco_debt_local > 0 else sc.subco_debt

    prev_nwc = subco_base_rev_rc * sc.subco_nwc_pct_rev
    s_ufcf = []
    for i in range(n):
        nwc_i = s_rev[i] * sc.subco_nwc_pct_rev
        dnwc_i = nwc_i - prev_nwc
        prev_nwc = nwc_i
        s_ufcf.append(s_nopat[i] + s_da[i] - s_capex[i] - dnwc_i)

    s = spec.stub_fraction
    s_ufcf_disc = [s_ufcf[0] * s] + s_ufcf[1:]
    pv_sum = 0.0
    for k in range(n):
        t_k = ((s / 2.0) if k == 0 else (s + (k - 1) + 0.5)) if spec.mid_year_convention else (s if k == 0 else (s + k))
        pv_sum += s_ufcf_disc[k] / ((1.0 + sub_wacc) ** t_k)

    tv_sub = s_ufcf[-1] * (1.0 + sc.subco_tgr) / (sub_wacc - sc.subco_tgr)
    t_tv = (s + n - 1.5) if (spec.mid_year_convention and spec.pgm_tv_midyear_discount) else (s + n - 1.0)
    pv_tv_sub = tv_sub / ((1.0 + sub_wacc) ** t_tv)
    sub_ev = pv_sum + pv_tv_sub
    sub_eq = max(0.0, sub_ev + subco_cash_rc - subco_debt_rc)
    intrinsic_nci = (1.0 - sc.parent_ownership_pct) * sub_eq
    return sub_wacc, sub_ev, sub_eq, intrinsic_nci, s_ebit


def _solve_bridge_and_dilution(
    spec: TaskSpec,
    ev: float,
    blended_tax: float,
    adj_fy0_rev: float,
    nci_val: float,
) -> tuple[float, float, float, float, float, float, float, float, float, float, float]:
    acq = spec.acquisition
    parent_principals = _proforma_parent_principals(spec)
    pik_p = acq.new_pik_debt_principal if acq.enabled else 0.0
    acq_cash = acq.cash_paid if acq.enabled else 0.0
    acq_sh = acq.new_shares_issued_m if acq.enabled else 0.0

    pf_total_debt = sum(parent_principals) + pik_p
    pf_cash = spec.bs_unrestricted_cash - acq_cash - spec.subseq_buyback_cash_spent - spec.subseq_debt_repaid_amount
    if pf_cash < 0:
        raise ValueError("Pro forma cash went negative")

    min_op_cash = spec.min_operating_cash_pct_adj_rev * adj_fy0_rev
    repat_tax = spec.trapped_foreign_cash * spec.repatriation_wht_rate
    excess_cash_st = max(0.0, pf_cash - min_op_cash) + spec.bs_short_term_investments - repat_tax
    assoc_fmv = (
        spec.assoc_shares_m * spec.assoc_market_price
        if (spec.assoc_shares_m > 0 and spec.assoc_market_price > 0)
        else spec.equity_method_associates
    )
    at_pension = max(0.0, spec.pension_pbo - spec.pension_plan_assets) * (1.0 - blended_tax)

    op_lease_pv = spec.op_lease_pv if spec.enable_op_lease_cap else 0.0
    pref_total_liq = spec.preferred_stock_liq_pref * (1.0 + spec.pref_cum_div_rate * spec.pref_arrears_years)
    fixed_other = spec.finance_lease_liabilities + op_lease_pv + at_pension
    base_other = fixed_other + pref_total_liq

    pf_basic = spec.bs_basic_shares_m + acq_sh - spec.subseq_buyback_shares_m
    psu_eff = spec.psu_target_shares_m * spec.psu_payout_multiplier

    e_cum = ev + excess_cash_st + assoc_fmv - pf_total_debt - nci_val - base_other
    s_cum = pf_basic + spec.rsu_shares_m + psu_eff
    p_curr = e_cum / s_cum

    instruments: list[tuple[float, float, float, str]] = []
    for opt in spec.option_tranches:
        # IRC §83(h): Non-Qualified Employee Stock Options generate a corporate tax deduction on intrinsic spread -> (1 - t) net dilution;
        # IRC §1032: Detachable Investor Warrants generate zero corporate tax deduction -> 1.0x dilution!
        tax_factor = (1.0 - blended_tax) if (spec.enable_nqso_tax_shield and opt.instrument_type == "Option") else 1.0
        eff_sh = opt.shares_m * tax_factor
        instruments.append((opt.strike_price, eff_sh, eff_sh * opt.strike_price, opt.instrument_type.lower()))
    for dt, princ in zip(spec.debt_tranches, parent_principals):
        if princ <= 0 or not dt.conversion_price or dt.conversion_price <= 0:
            continue
        if dt.rate_type == "convertible_nss" and dt.capped_call_upper_strike and dt.capped_call_upper_strike > dt.conversion_price:
            # NSS + Purchased Capped Call (Lower Strike K1, Upper Cap K2):
            # Underlying shares = F / K1; Capped Call offsets 100% of dilution between K1 and K2;
            # Above K2, net incremental shares = (F/K1) * (P - K2)/P -> exact closed-form trigger K2 with num_add = (F/K1)*K2!
            sh_conv = princ / dt.conversion_price
            instruments.append((dt.capped_call_upper_strike, sh_conv, sh_conv * dt.capped_call_upper_strike, "convertible_nss_capped"))
        elif dt.rate_type in ("convertible_physical", "convertible_nss"):
            instruments.append((dt.conversion_price, princ / dt.conversion_price, princ, dt.rate_type))
    if pref_total_liq > 0 and spec.preferred_conversion_price and spec.preferred_conversion_price > 0:
        instruments.append((
            spec.preferred_conversion_price,
            pref_total_liq / spec.preferred_conversion_price,
            pref_total_liq,
            "conv_pref",
        ))
    instruments.sort(key=lambda x: x[0])

    conv_debt_removed = 0.0
    conv_pref_removed = 0.0
    for strike, sh_m, num_add, kind in instruments:
        if p_curr > strike:
            e_cum += num_add
            s_cum += sh_m
            p_curr = e_cum / s_cum
            if kind == "convertible_physical":
                conv_debt_removed += num_add
            elif kind == "conv_pref":
                conv_pref_removed += num_add

    debt_in_bridge = pf_total_debt - conv_debt_removed
    other_debt_like = base_other - conv_pref_removed
    equity_value = ev + excess_cash_st + assoc_fmv - debt_in_bridge - nci_val - other_debt_like
    price_rc = p_curr
    diluted_sh = equity_value / price_rc
    return pf_cash, min_op_cash, excess_cash_st, assoc_fmv, at_pension, pf_total_debt, debt_in_bridge, other_debt_like, equity_value, diluted_sh, price_rc


def _solve_core(spec: TaskSpec, price_panel: dict[str, Any] | None = None) -> dict[str, Any]:
    n = spec.forecast_years
    fy_labels = [spec.base_fiscal_year + 1 + i for i in range(n)]
    h0 = spec.historical[-1]
    acq = spec.acquisition

    # 1. Blended Domestic Statutory Tax & Parent FY0 Continuing Normalization
    #    (Form 10-K/A ASC 985-20 Reclass + LIFO-to-FIFO + Operating Lease Cap + Damodaran R&D Cap!)
    blended_tax = spec.federal_tax_rate + spec.state_tax_rate * (1.0 - spec.federal_tax_rate)
    delta_lifo = spec.lifo_reserve_fy0 - spec.lifo_reserve_fy_prev
    op_lease_pv = spec.op_lease_pv if spec.enable_op_lease_cap else 0.0
    op_lease_rent = spec.op_lease_annual_rent if spec.enable_op_lease_cap else 0.0
    op_lease_int = (op_lease_pv * spec.op_lease_ibr) if spec.enable_op_lease_cap else 0.0
    op_lease_depr = (op_lease_rent - op_lease_int) if spec.enable_op_lease_cap else 0.0

    adj_rev0 = h0.revenue_gaap - h0.disc_ops_revenue
    adj_cogs0 = (h0.cogs_gaap - h0.disc_ops_cogs) + spec.restatement_rd_to_cogs - delta_lifo
    adj_rd0 = (h0.rd_gaap_ex_da - h0.rd_one_time - h0.disc_ops_rd) - spec.restatement_rd_to_cogs
    adj_sm0 = h0.sm_gaap_ex_da - h0.sm_one_time - h0.disc_ops_sm
    adj_ga0 = h0.ga_gaap_ex_da - h0.ga_one_time - h0.disc_ops_ga
    # GAAP Covenant Adjusted EBITDA (Exhibit 10.1 Section 1.01: excludes analytical R&D & OpLease capitalization!)
    cov_ebitda0 = (adj_rev0 - adj_cogs0) - (adj_rd0 + adj_sm0 + adj_ga0)
    # Analytical Normalized Valuation FY0 EBITDA
    adj_ebitda0 = cov_ebitda0 + (adj_rd0 if spec.enable_rd_cap else 0.0) + op_lease_rent

    if spec.enable_rd_cap:
        L_rd = spec.rd_amort_life
        if len(spec.hist_cont_rd_prior) < L_rd - 1:
            raise ValueError(f"Expected at least {L_rd - 1} prior R&D observations, got {len(spec.hist_cont_rd_prior)}")
        rd_hist = list(spec.hist_cont_rd_prior[-(L_rd - 1):]) + [adj_rd0]
        ra_0 = sum(rd_hist[j] * ((j + 1) / L_rd) for j in range(L_rd))
    else:
        L_rd = 0
        rd_hist = []
        ra_0 = 0.0

    # IRC Section 174 5-Year Mid-Year Domestic R&D Tax Amortization (effective FY2022A onward: FY22..FY25 cohorts!)
    if spec.enable_sec174:
        if len(spec.hist_cont_rd_prior) != 3:
            raise ValueError(f"Sec 174 requires 3 prior years [FY22, FY23, FY24], got {len(spec.hist_cont_rd_prior)}")
        sec174_hist = list(spec.hist_cont_rd_prior) + [adj_rd0]
        sec174_tax_basis_0 = 0.30 * sec174_hist[0] + 0.50 * sec174_hist[1] + 0.70 * sec174_hist[2] + 0.90 * sec174_hist[3]
    else:
        sec174_hist = []
        sec174_tax_basis_0 = 0.0

    adj_rd_pct0 = adj_rd0 / adj_rev0
    adj_sm_pct0 = adj_sm0 / adj_rev0
    adj_ga_pct0 = adj_ga0 / adj_rev0

    # 2. ASC 805 Acquisition PPA Opening Calculation (Jan 1, 2026 Stock Deal!)
    if acq.enabled:
        ppa_purchase_price = acq.cash_paid + acq.new_pik_debt_principal + acq.equity_value_issued
        target_nwc0 = (acq.target_ar + acq.target_inventory) - acq.target_ap
        target_book_eq = acq.target_book_ppe + target_nwc0
        ppa_dtl_0 = (acq.ppa_ppe_stepup + acq.ppa_intang_stepup) * blended_tax
        ppa_goodwill = ppa_purchase_price - target_book_eq - acq.ppa_ppe_stepup - acq.ppa_intang_stepup + ppa_dtl_0
    else:
        ppa_purchase_price, ppa_dtl_0, ppa_goodwill = 0.0, 0.0, 0.0
    pf0_goodwill = spec.goodwill_fy0 + ppa_goodwill

    # 3. Peer Beta from 3-Year Split-Adjusted Weekly Prices (OLS SLOPE + Blume + Damodaran Cash-Adjusted Pure-Play Beta!)
    panel = price_panel if price_panel is not None else generate_peer_price_panel(spec)
    blume_betas: dict[str, float] = panel["blume_betas"]
    peer_u_betas = []
    for p in spec.peers:
        if p.status != "Active":
            continue
        bl_p = blume_betas[p.ticker]
        debt_usd = p.total_debt_local_m * p.fx_to_usd
        mcap_usd = p.market_cap_usd_b * 1000.0
        # Damodaran pure-play operating asset beta: strip ONLY unrestricted non-operating cash & ST inv (excl. restricted escrow cash!)
        unrest_cash_usd = max(0.0, p.cash_local_m - p.restricted_cash_local_m) * p.fx_to_usd
        de = debt_usd / mcap_usd
        bu_raw = (bl_p + spec.debt_beta * (1.0 - p.tax_rate) * de) / (1.0 + (1.0 - p.tax_rate) * de)
        bu_pure = bu_raw / (1.0 - unrest_cash_usd / (debt_usd + mcap_usd))
        peer_u_betas.append(bu_pure)
    med_bu = statistics.median(peer_u_betas)

    # 4. Valuation-Date Pro Forma Market-Value Weighted Cost of Debt (YTW on Callable SUN & PIK + Fin/Op Leases + GAAP Covenant TLB Grid!)
    parent_principals = _proforma_parent_principals(spec)
    pik_p = acq.new_pik_debt_principal if acq.enabled else 0.0
    pf_lev0 = (sum(parent_principals) + pik_p) / max(cov_ebitda0, 1.0)
    pf_tlb_spread = _tlb_grid_spread(spec, pf_lev0)

    kd_num, kd_den = 0.0, 0.0
    tranche_ytms: list[float] = []
    for dt, princ in zip(spec.debt_tranches, parent_principals):
        if dt.rate_type == "floating":
            ytm_i = dt.benchmark_rate + pf_tlb_spread
            mv_weight = princ
        else:
            ytm_i = solve_semiannual_ytm(dt.market_price_pct_par, dt.coupon_or_spread, dt.years_to_maturity, 100.0)
            if dt.call_schedule:
                ytcs = [solve_semiannual_ytm(dt.market_price_pct_par, dt.coupon_or_spread, yc, cp) for yc, cp in dt.call_schedule]
                ytm_i = min([ytm_i] + ytcs)
            mv_weight = princ * (dt.market_price_pct_par / 100.0)
        tranche_ytms.append(ytm_i)
        if dt.include_in_kd and mv_weight > 0:
            kd_num += mv_weight * ytm_i
            kd_den += mv_weight
    if acq.enabled and pik_p > 0:
        pik_tot_c = acq.pik_cash_coupon + acq.pik_accrual_rate
        pik_ytm = solve_semiannual_ytm(acq.pik_market_price_pct_par, pik_tot_c, acq.pik_years_to_maturity, 100.0)
        if acq.pik_call_schedule:
            pik_ytcs = [solve_semiannual_ytm(acq.pik_market_price_pct_par, pik_tot_c, yc, cp) for yc, cp in acq.pik_call_schedule]
            pik_ytm = min([pik_ytm] + pik_ytcs)
        tranche_ytms.append(pik_ytm)
        pik_mv = pik_p * (acq.pik_market_price_pct_par / 100.0)
        kd_num += pik_mv * pik_ytm
        kd_den += pik_mv
    if spec.finance_lease_liabilities > 0:
        kd_num += spec.finance_lease_liabilities * spec.lease_ibr
        kd_den += spec.finance_lease_liabilities
    if spec.enable_op_lease_cap and op_lease_pv > 0:
        kd_num += op_lease_pv * spec.op_lease_ibr
        kd_den += op_lease_pv
    pretax_kd = kd_num / kd_den
    aftertax_kd = pretax_kd * (1.0 - blended_tax)

    # Damodaran Revenue-Weighted Sovereign Country Risk Premium (lambda * CRP_SubCo)
    subco_crp = (spec.subco.sov_default_spread * spec.subco.eq_bond_vol_ratio) if spec.subco.enabled else 0.0
    subco_base_rev_rc = (
        spec.subco.subco_base_rev_local * spec.subco.subco_spot_fx_to_rc
        if spec.subco.subco_base_rev_local > 0
        else spec.subco.subco_base_rev
    )
    consol_crp = ((subco_base_rev_rc / adj_rev0) * subco_crp) if spec.subco.enabled else spec.country_risk_premium

    annual_betas, annual_ke, annual_wacc = [], [], []
    for i in range(n):
        wd_i = spec.target_debt_weight_schedule[i]
        de_i = wd_i / (1.0 - wd_i)
        bl_i = med_bu + (med_bu - spec.debt_beta) * (1.0 - blended_tax) * de_i
        ke_i = spec.risk_free_rate + bl_i * spec.equity_risk_premium + spec.size_premium + consol_crp
        wacc_i = (1.0 - wd_i) * ke_i + wd_i * aftertax_kd
        annual_betas.append(bl_i)
        annual_ke.append(ke_i)
        annual_wacc.append(wacc_i)

    term_beta, term_ke, term_wacc = annual_betas[-1], annual_ke[-1], annual_wacc[-1]
    if term_wacc <= spec.terminal_growth_rate + 0.015:
        raise ValueError(f"Terminal WACC {term_wacc:.4f} too close to TGR {spec.terminal_growth_rate:.4f}")

    # 5. Bottom-Up Parent Segments (incl. ASC 606 Segment 1 Billings -> Deferred Revenue Waterfall!) + TargetCo Consolidation
    seg_revs: dict[str, list[float]] = {}
    seg_cogs: dict[str, list[float]] = {}
    seg0_end_def_rev: list[float] = []
    for s_idx, seg in enumerate(spec.segments):
        revs_s, cogs_s = [], []
        a_prev, b_prev = seg.base_driver_a, seg.base_driver_b
        shock = spec.seg0_growth_shock if s_idx == 0 else 0.0
        beg_def_s0 = h0.deferred_rev
        for i in range(n):
            fx_i = seg.forward_fx_to_rc[i] if seg.forward_fx_to_rc else 1.0
            if seg.driver_type == "volume_price":
                dem_curr = a_prev * (1.0 + seg.driver_a_growth[i] + shock)
                if (
                    seg.volume_cap_before_expansion is not None
                    and seg.expansion_online_year_idx is not None
                    and i < seg.expansion_online_year_idx
                ):
                    vol_act = min(dem_curr, seg.volume_cap_before_expansion)
                else:
                    vol_act = dem_curr
                b_curr = b_prev * (1.0 + seg.driver_b_growth[i])
                rev_local = (vol_act * b_curr) / seg.unit_scale
                a_prev, b_prev = dem_curr, b_curr
            elif seg.driver_type == "customer_arpu":
                adds_i = seg.driver_a_growth[i] * (1.0 + shock)
                end_c = a_prev * seg.retention_or_util[i] + adds_i
                avg_c = 0.5 * (a_prev + end_c)
                arpu_c = b_prev * (1.0 + seg.driver_b_growth[i])
                rev_local = (avg_c * arpu_c) / seg.unit_scale
                a_prev, b_prev = end_c, arpu_c
            else:
                cap_c = a_prev * (1.0 + seg.driver_a_growth[i] + shock)
                rate_c = b_prev * (1.0 + seg.driver_b_growth[i])
                rev_local = (cap_c * seg.retention_or_util[i] * rate_c) / seg.unit_scale
                a_prev, b_prev = cap_c, rate_c
            gross_rc = rev_local * fx_i
            if s_idx == 0 and spec.enable_def_rev_waterfall:
                rev_rc = beg_def_s0 + (1.0 - spec.seg0_defer_pct) * gross_rc
                end_def_s0 = spec.seg0_defer_pct * gross_rc
                seg0_end_def_rev.append(end_def_s0)
                beg_def_s0 = end_def_s0
            else:
                rev_rc = gross_rc
            revs_s.append(rev_rc)
            cogs_s.append(rev_rc * (1.0 - seg.gross_margin[i]))
        seg_revs[seg.name] = revs_s
        seg_cogs[seg.name] = cogs_s

    interseg_elim, parent_rev, parent_cogs = [], [], []
    target_rev, target_cogs, revenue, cogs, gross_profit = [], [], [], [], []
    for i in range(n):
        g_rev = sum(seg_revs[s.name][i] for s in spec.segments)
        g_cogs = sum(seg_cogs[s.name][i] for s in spec.segments)
        elim_i = g_rev * spec.intersegment_elim_pct
        p_r = g_rev + elim_i
        p_c = g_cogs + elim_i
        t_r = acq.target_revenue[i] if acq.enabled else 0.0
        t_c = t_r * (1.0 - acq.target_gross_margin) if acq.enabled else 0.0
        interseg_elim.append(elim_i)
        parent_rev.append(p_r); parent_cogs.append(p_c)
        target_rev.append(t_r); target_cogs.append(t_c)
        revenue.append(p_r + t_r)
        cogs.append(p_c + t_c)
        gross_profit.append((p_r + t_r) - (p_c + t_c))

    # 6. OpEx (Parent Continuing + TargetCo Standalone - Phased Cost Synergies + Y1 Integration Costs)
    rd_ex_da, sm_ex_da, ga_ex_da, target_net_opex, sbc_amt, cov_ebitda, ebitda = [], [], [], [], [], [], []
    r_c, s_c, g_c = adj_rd_pct0, adj_sm_pct0, adj_ga_pct0
    for i in range(n):
        r_c += spec.rd_bps_change[i]
        s_c += spec.sm_bps_change[i]
        g_c += spec.ga_bps_change[i]
        rd_i, sm_i, ga_i = parent_rev[i] * r_c, parent_rev[i] * s_c, parent_rev[i] * g_c
        if acq.enabled:
            t_op_i = target_rev[i] * acq.target_opex_pct_rev - acq.run_rate_cost_synergies * acq.synergy_phase_in[i] + (acq.y1_integration_cost if i == 0 else 0.0)
        else:
            t_op_i = 0.0
        rd_ex_da.append(rd_i); sm_ex_da.append(sm_i); ga_ex_da.append(ga_i)
        target_net_opex.append(t_op_i)
        sbc_amt.append(parent_rev[i] * spec.sbc_pct_included_in_opex[i])
        cov_eb_i = gross_profit[i] - rd_i - sm_i - ga_i - t_op_i
        cov_ebitda.append(cov_eb_i)
        ebitda.append(cov_eb_i + (rd_i if spec.enable_rd_cap else 0.0) + op_lease_rent)

    # 7. CapEx + Book D&A (incl. TargetCo, PPA Step-Ups, OpLeases & Damodaran R&D Cap!) + Tax Bonus Depr
    rd_cap = [rd_ex_da[i] if spec.enable_rd_cap else 0.0 for i in range(n)]
    if spec.enable_rd_cap:
        rd_all = rd_hist + rd_ex_da
        rd_amort = [sum(rd_all[L_rd + i - k] for k in range(1, L_rd + 1)) / L_rd for i in range(n)]
    else:
        rd_amort = [0.0] * n

    ppe_capex = [
        parent_rev[i] * spec.maint_capex_pct_rev[i] + spec.expansion_capex[i] + (target_rev[i] * acq.target_maint_capex_pct_rev if acq.enabled else 0.0)
        for i in range(n)
    ]
    capex = [ppe_capex[i] + op_lease_depr + rd_cap[i] for i in range(n)]

    depr_existing_parent = [(spec.existing_ppe_net / spec.existing_ppe_remaining_life) if i < spec.existing_ppe_remaining_life else 0.0 for i in range(n)]
    depr_target_exist = [((acq.target_book_ppe / acq.target_ppe_life) if (acq.enabled and i < acq.target_ppe_life) else 0.0) for i in range(n)]
    depr_ppa_ppe = [((acq.ppa_ppe_stepup / acq.ppa_ppe_life) if (acq.enabled and i < acq.ppa_ppe_life) else 0.0) for i in range(n)]
    depr_existing_tot = [depr_existing_parent[i] + depr_target_exist[i] for i in range(n)]

    depr_new = [0.0] * n
    L_bk = spec.new_capex_useful_life
    for c_idx in range(n):
        ann = ppe_capex[c_idx] / L_bk
        for yr in range(c_idx, n):
            age = yr - c_idx
            if spec.new_capex_half_year_conv:
                if age == 0 or age == L_bk:
                    depr_new[yr] += 0.5 * ann
                elif 0 < age < L_bk:
                    depr_new[yr] += ann
            elif age < L_bk:
                depr_new[yr] += ann

    tax_depr_existing_parent = [(spec.existing_ppe_tax_basis / spec.existing_ppe_tax_life) if i < spec.existing_ppe_tax_life else 0.0 for i in range(n)]
    tax_depr_new = [0.0] * n
    L_tx = spec.tax_capex_useful_life
    bon = spec.tax_bonus_depr_pct
    for c_idx in range(n):
        rem_ann = ppe_capex[c_idx] * (1.0 - bon) / L_tx
        for yr in range(c_idx, n):
            age = yr - c_idx
            if age == 0:
                tax_depr_new[yr] += ppe_capex[c_idx] * bon + 0.5 * rem_ann
            elif 0 < age < L_tx:
                tax_depr_new[yr] += rem_ann
            elif age == L_tx:
                tax_depr_new[yr] += 0.5 * rem_ann

    amort_parent_int = [0.0] * n
    for tr in spec.intangible_tranches:
        if tr.remaining_years > 0 and tr.remaining_book_value > 0:
            ann = tr.remaining_book_value / tr.remaining_years
            for yr in range(min(n, tr.remaining_years)):
                amort_parent_int[yr] += ann
    amort_ppa_int = [((acq.ppa_intang_stepup / acq.ppa_intang_life) if (acq.enabled and i < acq.ppa_intang_life) else 0.0) for i in range(n)]

    total_book_ppe = [depr_existing_tot[i] + depr_new[i] + depr_ppa_ppe[i] for i in range(n)]
    total_book_int = [amort_parent_int[i] + amort_ppa_int[i] for i in range(n)]
    total_da = [total_book_ppe[i] + total_book_int[i] + op_lease_depr + rd_amort[i] for i in range(n)]

    # IRC Section 174 5-Year Mid-Year Tax R&D Amortization (10% yr0, 20% yr1-4, 10% yr5; cohorts FY2022A onward!)
    if spec.enable_sec174:
        sec174_all = sec174_hist + rd_ex_da  # len = 4 + n; forecast yr i is index 4 + i
        rd_tax_ded: list[float] = []
        for i in range(n):
            idx_t = 4 + i
            a_i = 0.0
            for c_idx in range(idx_t + 1):
                age = idx_t - c_idx
                if age == 0 or age == 5:
                    a_i += 0.10 * sec174_all[c_idx]
                elif 1 <= age <= 4:
                    a_i += 0.20 * sec174_all[c_idx]
            rd_tax_ded.append(a_i)
    else:
        rd_tax_ded = list(rd_cap)

    total_tax_ppe = [tax_depr_existing_parent[i] + depr_target_exist[i] + tax_depr_new[i] for i in range(n)]
    # PPA step-ups NON-DEDUCTIBLE; OpLease depr tax-neutral; Capitalized R&D follows IRC Sec. 174 5-yr mid-year!
    total_tax_da = [total_tax_ppe[i] + amort_parent_int[i] + op_lease_depr + rd_tax_ded[i] for i in range(n)]
    book_tax_da_diff = [total_tax_da[i] - total_da[i] for i in range(n)]
    ebit = [ebitda[i] - total_da[i] for i in range(n)]

    # 8. Standalone SubCo CAPM + DCF -> Intrinsic NCI & Ring-Fenced Foreign EBIT
    subco_wacc, subco_ev, subco_eq, intrinsic_nci, subco_ebit = _solve_subco_intrinsic_nci(spec, seg_revs, seg_cogs)
    nci_in_bridge = intrinsic_nci if spec.subco.enabled else spec.non_controlling_interest_book
    foreign_cash_taxes = [(max(0.0, subco_ebit[i]) * spec.subco.subco_tax_rate) if spec.subco.enabled else 0.0 for i in range(n)]

    # 8b. ASC 460 Product Warranty Liability Reserve Roll-Forward & IRC Sec. 461(h) Cash-Claim Tax Timing
    w_res_beg = spec.warranty_reserve_fy0 if spec.enable_warranty_reserve else 0.0
    warr_prov, warr_claims, warr_end, warr_delta = [], [], [], []
    for i in range(n):
        if spec.enable_warranty_reserve:
            wp_i = parent_rev[i] * spec.warranty_prov_pct
            wc_i = w_res_beg * spec.warranty_claim_pct
            we_i = w_res_beg + wp_i - wc_i
            wd_i = we_i - w_res_beg
        else:
            wp_i, wc_i, we_i, wd_i = 0.0, 0.0, 0.0, 0.0
        warr_prov.append(wp_i); warr_claims.append(wc_i); warr_end.append(we_i); warr_delta.append(wd_i)
        w_res_beg = we_i

    # 9. Ring-Fenced Domestic Unlevered Dual-Bucket NOL & Consolidated Cash Taxes (DCF)
    # Incorporates IRC §461(h) warranty accrual-vs-cash-claims timing (+warr_delta) & IRC §162(m) permanent executive SBC addback!
    nol_used, cash_taxes, nopat = [], [], []
    b382 = spec.sec382_nol_beginning if spec.enable_nol else 0.0
    bp17 = spec.post2017_nol_beginning if spec.enable_nol else 0.0
    for i in range(n):
        dom_ebit_i = ebit[i] - subco_ebit[i]
        dom_tb = dom_ebit_i - book_tax_da_diff[i] + warr_delta[i] + spec.sec162m_nondeduct_sbc
        if spec.enable_nol:
            if dom_tb > 0:
                u382 = min(b382, spec.sec382_annual_cap, dom_tb) if (i <= spec.sec382_expiry_year_idx and b382 > 0) else 0.0
                b382 = (b382 - u382) if i < spec.sec382_expiry_year_idx else 0.0
                rem = dom_tb - u382
                up17 = min(bp17, spec.nol_tcja_cap_pct * rem)
                bp17 -= up17
                ti = rem - up17
                dom_ct = max(0.0, ti * blended_tax - spec.annual_rd_tax_credit)
            else:
                u382, up17 = 0.0, 0.0
                if i >= spec.sec382_expiry_year_idx:
                    b382 = 0.0
                bp17 += -dom_tb
                dom_ct = 0.0
            nol_used.append(u382 + up17)
        else:
            nol_used.append(0.0)
            dom_ct = max(0.0, max(0.0, dom_tb) * blended_tax - spec.annual_rd_tax_credit) if dom_tb > 0 else 0.0
        tot_ct = dom_ct + foreign_cash_taxes[i]
        cash_taxes.append(tot_ct)
        nopat.append(ebit[i] - tot_ct)

    # 10. Operating NWC (Anchored on Jan 1 Pro Forma FIFO Post-Acq NWC incl. ASC 460 Warranty Liability Reserve!)
    fifo_inv0 = h0.inventory + spec.lifo_reserve_fy0
    dso0 = h0.ar / adj_rev0 * 365.0
    dio0 = fifo_inv0 / max(adj_cogs0, 1.0) * 365.0
    dpo0 = h0.ap / max(adj_cogs0, 1.0) * 365.0
    dso_sched = [max(15.0, dso0 + spec.dso_step_days * (i + 1)) for i in range(n)]
    dio_sched = [max(0.0, dio0 + (spec.dio_step_days * (i + 1) if dio0 > 5.0 else 0.0)) for i in range(n)]
    dpo_sched = [max(15.0, dpo0 + spec.dpo_step_days * (i + 1)) for i in range(n)]

    pf0_ar = h0.ar + (acq.target_ar if acq.enabled else 0.0)
    pf0_inv = fifo_inv0 + (acq.target_inventory if acq.enabled else 0.0)
    pf0_ap = h0.ap + (acq.target_ap if acq.enabled else 0.0)
    pf0_warr = spec.warranty_reserve_fy0 if spec.enable_warranty_reserve else 0.0
    base_nwc = (pf0_ar + pf0_inv + h0.other_ca) - (pf0_ap + h0.accrued_liab + h0.deferred_rev + pf0_warr)

    ar_s, inv_s, oca_s, ap_s, acc_s, def_s, nwc = [], [], [], [], [], [], []
    for i in range(n):
        ar_i = revenue[i] * dso_sched[i] / 365.0
        inv_i = cogs[i] * dio_sched[i] / 365.0
        oca_i = revenue[i] * spec.other_ca_pct[i]
        ap_i = cogs[i] * dpo_sched[i] / 365.0
        acc_i = revenue[i] * spec.accrued_liab_pct[i]
        def_i = seg0_end_def_rev[i] if spec.enable_def_rev_waterfall else (revenue[i] * spec.deferred_rev_pct[i])
        ar_s.append(ar_i); inv_s.append(inv_i); oca_s.append(oca_i)
        ap_s.append(ap_i); acc_s.append(acc_i); def_s.append(def_i)
        nwc.append((ar_i + inv_i + oca_i) - (ap_i + acc_i + def_i + warr_end[i]))
    delta_nwc = [nwc[0] - base_nwc] + [nwc[i] - nwc[i - 1] for i in range(1, n)]

    # 11. UFCF & Real Seasonal Q1/H1 10-Q Stub Subtraction
    ufcf_full = [nopat[i] + total_da[i] - capex[i] - delta_nwc[i] for i in range(n)]
    s = spec.stub_fraction
    q1 = spec.q1_actuals
    if q1.enabled:
        q1_ufcf = (q1.q1_ebit - q1.q1_cash_taxes) + q1.q1_da - q1.q1_capex - q1.q1_delta_nwc
        ufcf_disc = [ufcf_full[0] - q1_ufcf] + ufcf_full[1:]
    else:
        q1_ufcf = 0.0
        ufcf_disc = [ufcf_full[0] * s] + ufcf_full[1:]

    disc_periods, disc_factors = [], []
    eoy_df_prev = 1.0
    for k in range(n):
        w_k = annual_wacc[k]
        span_k = s if k == 0 else 1.0
        if spec.mid_year_convention:
            t_k = (s / 2.0) if k == 0 else (s + (k - 1) + 0.5)
            df_k = eoy_df_prev / ((1.0 + w_k) ** (span_k / 2.0))
        else:
            t_k = s if k == 0 else (s + k)
            df_k = eoy_df_prev / ((1.0 + w_k) ** span_k)
        disc_periods.append(t_k)
        disc_factors.append(df_k)
        eoy_df_prev /= (1.0 + w_k) ** span_k

    eoy_df_final = eoy_df_prev
    pv_ufcf = [ufcf_disc[i] * disc_factors[i] for i in range(n)]
    sum_pv_ufcf = sum(pv_ufcf)

    # 12. Dual Terminal Value & Consolidated EV
    t_tv_exit = s + (n - 1)
    df_tv_exit = eoy_df_final
    if spec.mid_year_convention and spec.pgm_tv_midyear_discount:
        t_tv_pgm = s + n - 1.5
        df_tv_pgm = disc_factors[-1]
    else:
        t_tv_pgm = s + (n - 1)
        df_tv_pgm = eoy_df_final

    if spec.use_mckinsey_value_driver_tv:
        noplat_next = ebit[-1] * (1.0 - blended_tax) * (1.0 + spec.terminal_growth_rate)
        tv_pgm = noplat_next * (1.0 - spec.terminal_growth_rate / spec.terminal_ronic) / (term_wacc - spec.terminal_growth_rate)
    else:
        tv_pgm = ufcf_full[-1] * (1.0 + spec.terminal_growth_rate) / (term_wacc - spec.terminal_growth_rate)

    pv_tv_pgm = tv_pgm * df_tv_pgm
    ev_pgm = sum_pv_ufcf + pv_tv_pgm
    implied_exit_mult = tv_pgm / ebitda[-1]

    tv_exit = ebitda[-1] * spec.exit_ebitda_multiple
    pv_tv_exit = tv_exit * df_tv_exit
    ev_exit = sum_pv_ufcf + pv_tv_exit
    implied_tgr = (tv_exit * term_wacc - ufcf_full[-1]) / (tv_exit + ufcf_full[-1])

    # 13. Pro Forma Valuation-Date Bridge & Dilution
    (
        pf_cash, min_op_cash, excess_cash_st, assoc_fmv, at_pension, pf_total_debt,
        pgm_debt_br, pgm_other_dl, pgm_eq, pgm_sh, pgm_px_rc,
    ) = _solve_bridge_and_dilution(spec, ev_pgm, blended_tax, adj_rev0, nci_in_bridge)
    (
        _, _, _, _, _, _,
        exit_debt_br, exit_other_dl, exit_eq, exit_sh, exit_px_rc,
    ) = _solve_bridge_and_dilution(spec, ev_exit, blended_tax, adj_rev0, nci_in_bridge)

    fx_mult = spec.fx_to_usd if spec.report_share_price_in_usd else 1.0
    pgm_px_out = pgm_px_rc * fx_mult
    exit_px_out = exit_px_rc * fx_mult
    pf_basic = spec.bs_basic_shares_m + (acq.new_shares_issued_m if acq.enabled else 0.0) - spec.subseq_buyback_shares_m

    # 14. FULL INTEGRATED 3-STATEMENT MODEL (Jan 1 PF FIFO + R&D Cap + OpLease + FinLease Int + ASC 460 Warranty + Covenants + PIK-Toggle + 163(j) + Foreign Tax!)
    beg_cash = spec.bs_unrestricted_cash - (acq.cash_paid if acq.enabled else 0.0)
    beg_ppe = spec.existing_ppe_net + (acq.target_book_ppe + acq.ppa_ppe_stepup if acq.enabled else 0.0)
    beg_int = sum(t.remaining_book_value for t in spec.intangible_tranches) + (acq.ppa_intang_stepup if acq.enabled else 0.0) + ra_0
    beg_382_lev = spec.sec382_nol_beginning if spec.enable_nol else 0.0
    beg_p17_lev = spec.post2017_nol_beginning if spec.enable_nol else 0.0
    beg_163j_cf = 0.0
    beg_tax_rd = sec174_tax_basis_0 if spec.enable_sec174 else 0.0
    beg_warr = spec.warranty_reserve_fy0 if spec.enable_warranty_reserve else 0.0
    beg_dta = (beg_382_lev + beg_p17_lev + beg_163j_cf + beg_tax_rd + beg_warr) * blended_tax
    beg_dtl = (spec.existing_ppe_net - spec.existing_ppe_tax_basis) * blended_tax + ppa_dtl_0 + (spec.lifo_reserve_fy0 + ra_0) * blended_tax
    beg_tlb = spec.debt_tranches[0].principal
    orig_tlb = beg_tlb
    beg_other_debt = sum(t.principal for t in spec.debt_tranches[1:])
    beg_pik = acq.new_pik_debt_principal if acq.enabled else 0.0
    beg_unamort = sum(t.unamortized_discount_or_cost for t in spec.debt_tranches)
    beg_rev = 0.0
    beg_apic = spec.base_common_apic_fy0 + (acq.equity_value_issued if acq.enabled else 0.0)
    beg_re = spec.base_retained_earnings_fy0 + (spec.lifo_reserve_fy0 + ra_0) * (1.0 - blended_tax)

    sofr_rate = next((dt.benchmark_rate for dt in spec.debt_tranches if dt.rate_type == "floating"), 0.045)
    rev_rate = sofr_rate + spec.revolver_spread_over_sofr
    sun_tr = spec.debt_tranches[1]
    conv_int_fixed = sum(dt.principal * dt.coupon_or_spread for dt in spec.debt_tranches[2:])
    fin_lease_int = spec.finance_lease_liabilities * spec.lease_ibr
    ann_unamort_cap = beg_unamort / max(spec.debt_cost_amort_years, 1)

    ts_tlb_rate, ts_cash_int, ts_pik_int, ts_nc_amort, ts_int_inc, ts_ebt = [], [], [], [], [], []
    ts_163j_cf, ts_lev_ctax, ts_def_tax, ts_ni = [], [], [], []
    ts_cfo, ts_cfi, ts_cff, ts_d_cash = [], [], [], []
    ts_end_cash, ts_end_ppe, ts_end_int, ts_end_gw, ts_end_dta, ts_tot_assets = [], [], [], [], [], []
    ts_end_rev, ts_end_debt_carr, ts_end_dtl, ts_tot_liab = [], [], [], []
    ts_end_apic, ts_end_re, ts_tot_eq, ts_tot_le, ts_bal_chk = [], [], [], [], []

    for i in range(n):
        prev_cov_ebitda = cov_ebitda0 if i == 0 else cov_ebitda[i - 1]
        beg_gross_debt = beg_tlb + beg_other_debt + beg_pik + beg_rev
        beg_lev = beg_gross_debt / max(prev_cov_ebitda, 1.0)
        tlb_r_i = sofr_rate + _tlb_grid_spread(spec, beg_lev)

        # Credit Agreement Covenants (Exhibit 10.1 — tested on GAAP Covenant Adjusted EBITDA):
        #  1. Senior Unsecured Notes +100 bps step-up when Beg Gross Lev > sun_stepup_lev_cutoff
        sun_rate_i = sun_tr.coupon_or_spread + (spec.sun_stepup_bps if beg_lev > spec.sun_stepup_lev_cutoff else 0.0)
        sun_int_i = sun_tr.principal * sun_rate_i
        #  2. Acquisition Mezzanine PIK-Toggle: Cash+PIK if Beg Gross Lev > pik_toggle_lev_cutoff; else 100% Cash-Pay (-75 bps)
        if acq.enabled:
            if beg_lev > spec.pik_toggle_lev_cutoff:
                pik_cash_i = beg_pik * acq.pik_cash_coupon
                pik_accr_i = beg_pik * acq.pik_accrual_rate
            else:
                pik_cash_i = beg_pik * (acq.pik_cash_coupon + acq.pik_accrual_rate - spec.pik_cash_toggle_discount)
                pik_accr_i = 0.0
        else:
            pik_cash_i, pik_accr_i = 0.0, 0.0
        #  3. Undrawn Revolver Commitment Fee + ASC 842 Finance Lease Interest + Implied Operating Lease Interest
        rev_commit_fee_i = max(0.0, spec.revolver_capacity - beg_rev) * spec.revolver_commitment_fee

        c_int = beg_tlb * tlb_r_i + sun_int_i + conv_int_fixed + pik_cash_i + beg_rev * rev_rate + rev_commit_fee_i + fin_lease_int + op_lease_int
        nc_amort = min(beg_unamort, ann_unamort_cap)
        i_inc = beg_cash * spec.cash_interest_yield
        ebt_i = ebit[i] - c_int - pik_accr_i - nc_amort + i_inc

        # Ring-Fenced Domestic Tax EBIT (ATI) + IRC Section 163(j) 30% Business Interest Cap!
        # Under Treas. Reg. §1.163(j): Operating lease rent (= op_lease_depr + op_lease_int) is operating rent deducted in ATI
        # (NOT business interest), whereas Finance Lease interest IS business interest subject to §163(j).
        # Also incorporates IRC §461(h) warranty accrual-vs-cash timing (+warr_delta) & IRC §162(m) permanent SBC addback!
        dom_ebit_i = ebit[i] - subco_ebit[i]
        dom_ebt_i = dom_ebit_i - c_int - pik_accr_i - nc_amort + i_inc
        dom_tax_ebit_i = dom_ebit_i - op_lease_int - book_tax_da_diff[i] + warr_delta[i] + spec.sec162m_nondeduct_sbc
        net_int_exp_i = max(0.0, (c_int - op_lease_int) + pik_accr_i + nc_amort - i_inc)

        if spec.enable_sec163j:
            cap_163j = 0.30 * max(0.0, dom_tax_ebit_i)
            new_disallowed = max(0.0, net_int_exp_i - cap_163j)
            used_163j = min(beg_163j_cf, max(0.0, cap_163j - net_int_exp_i))
            end_163j = beg_163j_cf + new_disallowed - used_163j
        else:
            new_disallowed, used_163j, end_163j = 0.0, 0.0, 0.0

        dom_lev_tb = dom_ebt_i - book_tax_da_diff[i] + warr_delta[i] + spec.sec162m_nondeduct_sbc + new_disallowed - used_163j
        end_tax_rd = (beg_tax_rd + rd_ex_da[i] - rd_tax_ded[i]) if spec.enable_sec174 else 0.0
        if spec.enable_nol:
            if dom_lev_tb > 0:
                u382 = min(beg_382_lev, spec.sec382_annual_cap, dom_lev_tb) if (i <= spec.sec382_expiry_year_idx and beg_382_lev > 0) else 0.0
                end_382 = (beg_382_lev - u382) if i < spec.sec382_expiry_year_idx else 0.0
                rem = dom_lev_tb - u382
                up17 = min(beg_p17_lev, spec.nol_tcja_cap_pct * rem)
                end_p17 = beg_p17_lev - up17
                ti_lev = rem - up17
                dom_ctax_lev = max(0.0, ti_lev * blended_tax - spec.annual_rd_tax_credit)
            else:
                end_382 = beg_382_lev if i < spec.sec382_expiry_year_idx else 0.0
                end_p17 = beg_p17_lev + (-dom_lev_tb)
                dom_ctax_lev = 0.0
            end_dta = (end_382 + end_p17 + end_163j + end_tax_rd + warr_end[i]) * blended_tax
        else:
            end_382, end_p17 = 0.0, 0.0
            dom_ctax_lev = max(0.0, max(0.0, dom_lev_tb) * blended_tax - spec.annual_rd_tax_credit) if dom_lev_tb > 0 else 0.0
            end_dta = (end_163j + end_tax_rd + warr_end[i]) * blended_tax

        ctax_lev = dom_ctax_lev + foreign_cash_taxes[i]
        # DTL roll-forward tracks PP&E + PPA book-vs-tax timing AND Damodaran Book Research Asset basis (while Sec. 174 tax basis sits in DTA!)
        dtl_delta_basis = ((total_tax_ppe[i] + amort_parent_int[i]) - (total_book_ppe[i] + total_book_int[i])) + (rd_cap[i] - rd_amort[i])
        end_dtl = beg_dtl + dtl_delta_basis * blended_tax
        def_tax_i = (beg_dta - end_dta) + (end_dtl - beg_dtl)
        ni_i = ebt_i - ctax_lev - def_tax_i

        # Cash Flow Statement (PIK interest is non-cash -> added back in CFO & capitalized to PIK principal!)
        cfo_i = ni_i + total_da[i] + sbc_amt[i] + nc_amort + pik_accr_i + def_tax_i - delta_nwc[i]
        cfi_i = -capex[i]

        mand_amort = min(beg_tlb, orig_tlb * spec.debt_tranches[0].mandatory_amort_pct)
        divs = spec.dividend_payout_ratio * max(0.0, ni_i)
        pre_sweep_cash = beg_cash + cfo_i + cfi_i - mand_amort - divs

        if pre_sweep_cash < min_op_cash:
            rev_draw = min_op_cash - pre_sweep_cash
            rev_repay = 0.0
            tlb_sweep = 0.0
        else:
            rev_draw = 0.0
            avail = pre_sweep_cash - min_op_cash
            rev_repay = min(beg_rev, avail)
            rem_excess = avail - rev_repay
            tlb_sweep = min(beg_tlb - mand_amort, spec.excess_cash_sweep_pct * rem_excess)

        cff_i = -mand_amort - tlb_sweep + rev_draw - rev_repay - divs
        d_cash = cfo_i + cfi_i + cff_i
        end_cash = beg_cash + d_cash

        end_ppe = beg_ppe + ppe_capex[i] - total_book_ppe[i]
        end_int = beg_int + rd_cap[i] - total_book_int[i] - rd_amort[i]
        tot_assets = (
            end_cash + spec.bs_restricted_cash + spec.bs_short_term_investments
            + ar_s[i] + inv_s[i] + oca_s[i]
            + end_ppe + end_int + pf0_goodwill + spec.equity_method_associates + end_dta + op_lease_pv
        )

        end_tlb = beg_tlb - mand_amort - tlb_sweep
        end_pik = beg_pik + pik_accr_i
        end_unamort = beg_unamort - nc_amort
        end_debt_carr = (end_tlb + beg_other_debt + end_pik) - end_unamort
        end_rev = beg_rev + rev_draw - rev_repay
        pretax_pension_liab = max(0.0, spec.pension_pbo - spec.pension_plan_assets)
        tot_liab = (
            ap_s[i] + acc_s[i] + def_s[i] + warr_end[i]
            + end_rev + end_debt_carr + end_dtl
            + spec.finance_lease_liabilities + op_lease_pv + pretax_pension_liab
        )

        end_apic = beg_apic + sbc_amt[i]
        end_re = beg_re + ni_i - divs
        tot_eq = end_apic + end_re + spec.preferred_stock_liq_pref + spec.non_controlling_interest_book
        tot_le = tot_liab + tot_eq
        bal_chk = tot_assets - tot_le

        ts_tlb_rate.append(tlb_r_i)
        ts_cash_int.append(c_int); ts_pik_int.append(pik_accr_i); ts_nc_amort.append(nc_amort); ts_int_inc.append(i_inc); ts_ebt.append(ebt_i)
        ts_163j_cf.append(end_163j); ts_lev_ctax.append(ctax_lev); ts_def_tax.append(def_tax_i); ts_ni.append(ni_i)
        ts_cfo.append(cfo_i); ts_cfi.append(cfi_i); ts_cff.append(cff_i); ts_d_cash.append(d_cash)
        ts_end_cash.append(end_cash); ts_end_ppe.append(end_ppe); ts_end_int.append(end_int); ts_end_gw.append(pf0_goodwill); ts_end_dta.append(end_dta)
        ts_tot_assets.append(tot_assets); ts_end_rev.append(end_rev); ts_end_debt_carr.append(end_debt_carr)
        ts_end_dtl.append(end_dtl); ts_tot_liab.append(tot_liab)
        ts_end_apic.append(end_apic); ts_end_re.append(end_re)
        ts_tot_eq.append(tot_eq); ts_tot_le.append(tot_le); ts_bal_chk.append(bal_chk)

        beg_cash, beg_ppe, beg_int = end_cash, end_ppe, end_int
        beg_382_lev, beg_p17_lev, beg_163j_cf, beg_tax_rd, beg_dta, beg_dtl = end_382, end_p17, end_163j, end_tax_rd, end_dta, end_dtl
        beg_tlb, beg_pik, beg_unamort, beg_rev = end_tlb, end_pik, end_unamort, end_rev
        beg_apic, beg_re = end_apic, end_re

    # 15. 5x5 Sensitivity Table
    sens_wacc_axis = [term_wacc + dw for dw in spec.sens_wacc_deltas]
    sens_tgr_axis = [spec.terminal_growth_rate + dg for dg in spec.sens_tgr_deltas]
    sens_matrix: list[list[float]] = []
    for dw in spec.sens_wacc_deltas:
        row_vals = []
        eoy_prev_s, pv_cf_s, last_my_s = 1.0, 0.0, 1.0
        for k in range(n):
            wk_s = annual_wacc[k] + dw
            span_k = s if k == 0 else 1.0
            df_ks = eoy_prev_s / ((1.0 + wk_s) ** (span_k / 2.0 if spec.mid_year_convention else span_k))
            pv_cf_s += ufcf_disc[k] * df_ks
            last_my_s = df_ks
            eoy_prev_s /= (1.0 + wk_s) ** span_k
        df_tv_s = last_my_s if (spec.mid_year_convention and spec.pgm_tv_midyear_discount) else eoy_prev_s
        w_term_s = term_wacc + dw
        for g_val in sens_tgr_axis:
            if spec.use_mckinsey_value_driver_tv:
                tv_wg = ebit[-1] * (1.0 - blended_tax) * (1.0 + g_val) * (1.0 - g_val / spec.terminal_ronic) / (w_term_s - g_val)
            else:
                tv_wg = ufcf_full[-1] * (1.0 + g_val) / (w_term_s - g_val)
            row_vals.append(pv_cf_s + tv_wg * df_tv_s)
        sens_matrix.append(row_vals)

    return dict(
        blended_tax_rate=blended_tax,
        adj_fy0_continuing_rev=adj_rev0,
        adj_fy0_continuing_ebitda=adj_ebitda0,
        adj_fy0_rd_pct=adj_rd_pct0,
        adj_fy0_sm_pct=adj_sm_pct0,
        adj_fy0_ga_pct=adj_ga_pct0,
        ppa_purchase_price=ppa_purchase_price,
        ppa_dtl_created=ppa_dtl_0,
        ppa_goodwill_created=ppa_goodwill,
        pf0_goodwill=pf0_goodwill,
        peer_blume_betas=blume_betas,
        peer_unlevered_betas=peer_u_betas,
        median_unlevered_beta=med_bu,
        annual_relevered_betas=annual_betas,
        annual_ke=annual_ke,
        tranche_ytms=tranche_ytms,
        pretax_cost_of_debt=pretax_kd,
        aftertax_cost_of_debt=aftertax_kd,
        annual_wacc=annual_wacc,
        terminal_relevered_beta=term_beta,
        terminal_cost_of_equity=term_ke,
        terminal_wacc=term_wacc,
        forecast_years_labels=fy_labels,
        segment_revenues=seg_revs,
        segment_cogs=seg_cogs,
        intersegment_elim=interseg_elim,
        parent_cont_revenue=parent_rev,
        target_revenue=target_rev,
        revenue=revenue,
        cogs=cogs,
        gross_profit=gross_profit,
        rd_ex_da=rd_ex_da,
        sm_ex_da=sm_ex_da,
        ga_ex_da=ga_ex_da,
        target_net_opex=target_net_opex,
        sbc_amount=sbc_amt,
        ebitda=ebitda,
        depr_existing_ppe=depr_existing_tot,
        depr_new_capex=depr_new,
        depr_ppa_ppe=depr_ppa_ppe,
        amort_intangibles=amort_parent_int,
        amort_ppa_intangibles=amort_ppa_int,
        total_da=total_da,
        book_tax_da_diff=book_tax_da_diff,
        ebit=ebit,
        subco_ebit=subco_ebit,
        foreign_cash_taxes=foreign_cash_taxes,
        nol_used=nol_used,
        cash_taxes=cash_taxes,
        nopat=nopat,
        capex=capex,
        base_nwc=base_nwc,
        dso_sched=dso_sched,
        dio_sched=dio_sched,
        dpo_sched=dpo_sched,
        nwc=nwc,
        delta_nwc=delta_nwc,
        q1_actual_ufcf=q1_ufcf,
        ufcf_full_year=ufcf_full,
        ufcf_discounted_basis=ufcf_disc,
        discount_periods=disc_periods,
        discount_factors=disc_factors,
        pv_ufcf=pv_ufcf,
        sum_pv_ufcf=sum_pv_ufcf,
        tv_discount_period_pgm=t_tv_pgm,
        tv_discount_period_exit=t_tv_exit,
        tv_discount_factor_pgm=df_tv_pgm,
        tv_discount_factor_exit=df_tv_exit,
        tv_pgm=tv_pgm,
        pv_tv_pgm=pv_tv_pgm,
        ev_pgm=ev_pgm,
        implied_exit_multiple_from_pgm=implied_exit_mult,
        tv_exit=tv_exit,
        pv_tv_exit=pv_tv_exit,
        ev_exit=ev_exit,
        implied_tgr_from_exit=implied_tgr,
        subco_wacc=subco_wacc,
        subco_ev=subco_ev,
        subco_equity_value=subco_eq,
        intrinsic_nci_value=intrinsic_nci,
        nci_in_bridge=nci_in_bridge,
        proforma_unrestricted_cash=pf_cash,
        min_operating_cash=min_op_cash,
        excess_cash_and_st=excess_cash_st,
        associates_fmv_in_bridge=assoc_fmv,
        aftertax_unfunded_pension=at_pension,
        proforma_total_debt_principal=pf_total_debt,
        proforma_basic_shares_m=pf_basic,
        pgm_debt_in_bridge=pgm_debt_br,
        pgm_other_debt_like=pgm_other_dl,
        pgm_equity_value=pgm_eq,
        pgm_diluted_shares_m=pgm_sh,
        pgm_implied_share_price_rc=pgm_px_rc,
        pgm_implied_share_price_out=pgm_px_out,
        exit_debt_in_bridge=exit_debt_br,
        exit_other_debt_like=exit_other_dl,
        exit_equity_value=exit_eq,
        exit_diluted_shares_m=exit_sh,
        exit_implied_share_price_rc=exit_px_rc,
        exit_implied_share_price_out=exit_px_out,
        ts_tlb_effective_rate=ts_tlb_rate,
        ts_cash_interest_expense=ts_cash_int,
        ts_pik_interest_expense=ts_pik_int,
        ts_noncash_debt_cost_amort=ts_nc_amort,
        ts_interest_income=ts_int_inc,
        ts_ebt=ts_ebt,
        ts_sec163j_disallowed_cf=ts_163j_cf,
        ts_levered_cash_taxes=ts_lev_ctax,
        ts_deferred_tax_expense=ts_def_tax,
        ts_net_income=ts_ni,
        ts_cfo=ts_cfo,
        ts_cfi=ts_cfi,
        ts_cff=ts_cff,
        ts_net_change_in_cash=ts_d_cash,
        ts_ending_cash=ts_end_cash,
        ts_ending_net_ppe=ts_end_ppe,
        ts_ending_intangibles=ts_end_int,
        ts_ending_goodwill=ts_end_gw,
        ts_ending_dta=ts_end_dta,
        ts_total_assets=ts_tot_assets,
        ts_ending_revolver=ts_end_rev,
        ts_ending_debt_carrying=ts_end_debt_carr,
        ts_ending_dtl=ts_end_dtl,
        ts_total_liabilities=ts_tot_liab,
        ts_ending_common_apic=ts_end_apic,
        ts_ending_retained_earnings=ts_end_re,
        ts_total_equity=ts_tot_eq,
        ts_total_liab_and_equity=ts_tot_le,
        ts_balance_check=ts_bal_chk,
        sens_wacc_axis=sens_wacc_axis,
        sens_tgr_axis=sens_tgr_axis,
        sens_ev_pgm_matrix=sens_matrix,
    )


def solve_dcf(spec: TaskSpec) -> ValuationTruth:
    panel = generate_peer_price_panel(spec)
    base = _solve_core(spec, price_panel=panel)
    max_bs_err = max(abs(x) for x in base["ts_balance_check"])
    if max_bs_err > 1e-6:
        raise ValueError(f"3-Statement Balance Sheet imbalanced! max_err={max_bs_err}")

    spec_p1 = copy.deepcopy(spec); spec_p1.terminal_growth_rate += 0.005
    p1 = _solve_core(spec_p1, price_panel=panel)

    spec_p2 = copy.deepcopy(spec); spec_p2.exit_ebitda_multiple += 1.0
    p2 = _solve_core(spec_p2, price_panel=panel)

    spec_p3 = copy.deepcopy(spec); spec_p3.risk_free_rate += 0.01
    p3 = _solve_core(spec_p3, price_panel=panel)

    spec_p4 = copy.deepcopy(spec); spec_p4.seg0_growth_shock += 0.01
    p4 = _solve_core(spec_p4, price_panel=panel)
    if max(abs(x) for x in p4["ts_balance_check"]) > 1e-6:
        raise ValueError("Post-shock 3-Statement Balance Sheet imbalanced!")

    spec_p5 = copy.deepcopy(spec); spec_p5.seg0_growth_shock -= 0.25
    p5 = _solve_core(spec_p5, price_panel=panel)
    if max(abs(x) for x in p5["ts_balance_check"]) > 1e-6:
        raise ValueError("Post-recession-shock 3-Statement Balance Sheet imbalanced!")

    return ValuationTruth(
        **base,
        perturb_tgr_plus_50bps_ev_pgm=p1["ev_pgm"],
        perturb_tgr_plus_50bps_delta_ev=p1["ev_pgm"] - base["ev_pgm"],
        perturb_exit_mult_plus_1x_ev_exit=p2["ev_exit"],
        perturb_exit_mult_plus_1x_delta_ev=p2["ev_exit"] - base["ev_exit"],
        perturb_rf_plus_100bps_wacc=p3["terminal_wacc"],
        perturb_rf_plus_100bps_ev_pgm=p3["ev_pgm"],
        perturb_rf_plus_100bps_delta_ev=p3["ev_pgm"] - base["ev_pgm"],
        perturb_growth_plus_100bps_ev_pgm=p4["ev_pgm"],
        perturb_growth_plus_100bps_delta_ev=p4["ev_pgm"] - base["ev_pgm"],
        perturb_recession_minus_25pct_ev_pgm=p5["ev_pgm"],
        perturb_recession_minus_25pct_delta_ev=p5["ev_pgm"] - base["ev_pgm"],
        perturb_recession_minus_25pct_price_out=p5["pgm_implied_share_price_out"],
        perturb_recession_minus_25pct_end_debt_carr=p5["ts_ending_debt_carrying"][-1],
        perturb_recession_minus_25pct_end_cash=p5["ts_ending_cash"][-1],
        perturb_recession_minus_25pct_end_dtl=p5["ts_ending_dtl"][-1],
    )
