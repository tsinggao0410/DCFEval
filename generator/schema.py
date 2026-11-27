"""Typed specification schemas for DCFEval v5 (Full Wall Street Institutional Mastery).

Integrates:
  - Jan 1, 2026 Cash-Free Debt-Free Stock Acquisition (`AcquisitionSpec`) with ASC 805 PPA
    (non-tax-deductible PP&E & Intangible step-ups -> Acquisition DTL + PPA Goodwill + Phased Synergies)
  - Ring-Fenced Domestic (US) vs. Foreign Subsidiary (`SubCo`) Taxation (no cross-border NOL shielding)
  - PIK Subordinated Acquisition Mezzanine Debt + IRC Section 163(j) 30% Interest Deductibility Cap
    (with Disallowed Interest Carryforward DTA roll-forward!)
  - 3-year raw weekly peer prices + noisy corporate actions -> split-adj OLS SLOPE + Blume beta
  - Bond clean market prices + semi-annual coupons -> 2*RATE YTM (WACC) vs Stated Coupon (IS)
  - Leverage-tiered TLB pricing grid + Book vs. Tax IRS Bonus Depreciation + ASC 842 Lease PV
  - Un-spoon-fed 16-file ~220 KB institutional dataroom (32pp 10-K, raw 10-Q CFS, DEF 14A,
    Form 8-K Acquisition/Capital PDF, 24 KB Q1 Call, Stale Jan Broker Note, unlabelled GL & ops ledger)
"""

from __future__ import annotations

from dataclasses import asdict, dataclass, field
from typing import Any, Literal


@dataclass
class HistoricalYear:
    year: int
    revenue_gaap: float
    disc_ops_revenue: float
    cogs_gaap: float
    disc_ops_cogs: float
    rd_gaap_ex_da: float
    rd_one_time: float
    disc_ops_rd: float
    sm_gaap_ex_da: float
    sm_one_time: float
    disc_ops_sm: float
    ga_gaap_ex_da: float
    ga_one_time: float
    disc_ops_ga: float
    da: float
    capex: float
    ar: float
    inventory: float
    other_ca: float
    ap: float
    accrued_liab: float
    deferred_rev: float
    net_ppe: float
    cash: float
    restricted_cash: float
    short_term_debt_carrying: float
    long_term_debt_carrying: float


@dataclass
class SegmentSpec:
    name: str
    driver_type: Literal["volume_price", "customer_arpu", "capacity_util"]
    base_driver_a: float
    base_driver_b: float
    base_utilization: float
    driver_a_growth: list[float]
    driver_b_growth: list[float]
    retention_or_util: list[float]
    gross_margin: list[float]
    unit_scale: float = 1.0
    local_currency: str = "USD"
    forward_fx_to_rc: list[float] = field(default_factory=list)
    volume_cap_before_expansion: float | None = None
    expansion_online_year_idx: int | None = None


@dataclass
class AcquisitionSpec:
    """Jan 1, 2026 Cash-Free Debt-Free Stock Purchase of TargetCo with ASC 805 PPA & Synergies."""
    enabled: bool
    target_name: str
    # Purchase Consideration (Purchase Price = cash_paid + new_pik_debt_principal + equity_value_issued)
    cash_paid: float
    new_pik_debt_principal: float         # Senior Subordinated PIK Mezzanine Note issued at close!
    pik_cash_coupon: float                # Cash-pay portion of PIK note (e.g. 6.00%)
    pik_accrual_rate: float               # Non-cash PIK accrual capitalized onto principal (e.g. 3.50%)
    pik_market_price_pct_par: float       # Secondary quote (% par) for YTM in WACC Kd
    pik_years_to_maturity: float          # Maturity for semi-annual YTM (using total stated coupon cash+pik)
    equity_value_issued: float            # Credited to Common Stock & APIC on Jan 1 opening BS
    new_shares_issued_m: float            # Added to Valuation-Date Basic Shares!
    # TargetCo Jan 1 Opening Balance Sheet (Cash-Free, Debt-Free -> Target Book Equity = PPE + NWC)
    target_book_ppe: float                # Tax basis = Book basis at close; depreciated over target_ppe_life
    target_ppe_life: int
    target_ar: float
    target_inventory: float
    target_ap: float
    # ASC 805 Fair Value Step-Ups (STOCK DEAL -> Non-Tax-Deductible -> Creates Acquisition DTL!)
    ppa_ppe_stepup: float                 # Book-only SL depreciation over ppa_ppe_life (multiple of 100!)
    ppa_ppe_life: int
    ppa_intang_stepup: float              # Book-only SL amortization over ppa_intang_life (multiple of 100!)
    ppa_intang_life: int
    # TargetCo Standalone Operating Forecast + Phased Synergies + Y1 Integration Costs
    target_revenue: list[float]
    target_gross_margin: float
    target_opex_pct_rev: float            # Ex-D&A recurring OpEx before synergies
    target_maint_capex_pct_rev: float
    run_rate_cost_synergies: float        # Phased: 25% Y1, 75% Y2, 100% Y3+ (reduces OpEx!)
    synergy_phase_in: list[float]
    y1_integration_cost: float            # One-time cash restructuring in Y1 (reduces EBITDA/EBIT, tax-deductible!)
    # v10 ASC 805 Measurement Period Preliminary-to-Final Revisions (Jan 1 Exhibit 2.1 / Mar 10 8-K -> Mar 26 Form 8-K/A!)
    ppa_intang_prelim_delta: float = 0.0
    ppa_intang_life_prelim_delta: int = 0
    synergy_prelim_delta: float = 0.0
    y1_integ_prelim_delta: float = 0.0
    # v11 High-Yield PIK Mezzanine Optional Call Schedule [(yrs_to_call, call_px_pct_par), ...]
    pik_call_schedule: list[tuple[float, float]] = field(default_factory=list)


@dataclass
class SubCoSpec:
    """Consolidated partially-owned foreign subsidiary requiring standalone CAPM + DCF for Intrinsic NCI
    AND ring-fenced foreign taxation (cannot be shielded by US NOLs or US bonus depreciation)."""
    enabled: bool
    name: str
    jurisdiction: str
    segment_index: int
    parent_ownership_pct: float
    subco_opex_pct_rev: float
    subco_da_pct_rev: float
    subco_capex_pct_rev: float
    subco_nwc_pct_rev: float
    subco_base_rev: float
    subco_tax_rate: float
    subco_unlevered_beta: float
    subco_debt_beta: float
    subco_target_wd: float
    subco_pretax_kd: float
    subco_size_premium: float
    subco_tgr: float
    subco_cash: float
    subco_debt: float
    book_nci_on_bs: float
    sov_default_spread: float = 0.0       # Foreign sovereign default spread (Damodaran CRP = spread * eq_bond_vol_ratio)
    eq_bond_vol_ratio: float = 1.40       # Foreign equity-to-bond relative volatility ratio (sigma_E / sigma_B)
    # v10 Foreign Functional Currency Disclosures (Local Cash/Debt/Base Rev translated at Spot FX)
    subco_local_currency: str = "USD"
    subco_spot_fx_to_rc: float = 1.0
    subco_cash_local: float = 0.0
    subco_debt_local: float = 0.0
    subco_base_rev_local: float = 0.0


@dataclass
class Q1ActualsSpec:
    """Actual Q1 (or H1) interim results from Form 10-Q for real seasonal stub subtraction."""
    enabled: bool
    period_label: str
    elapsed_fraction: float
    q1_revenue: float
    q1_ebitda: float
    q1_da: float
    q1_ebit: float
    q1_cash_taxes: float
    q1_capex: float
    # Broken into individual working capital cash flow lines on 10-Q CFS (not pre-summed!)
    q1_d_ar: float
    q1_d_inv: float
    q1_d_oca: float
    q1_d_ap: float
    q1_d_acc: float
    q1_d_def: float
    q1_d_warr: float = 0.0

    @property
    def q1_delta_nwc(self) -> float:
        return (self.q1_d_ar + self.q1_d_inv + self.q1_d_oca) - (self.q1_d_ap + self.q1_d_acc + self.q1_d_def + self.q1_d_warr)


@dataclass
class GuidanceRevision:
    seg0_gm_delta_y1: float
    seg0_gm_delta_y2: float
    capex_shift_y1_to_y2: float
    sofr_feb_draft: float
    terminal_wd_feb_delta: float


@dataclass
class IntangibleTranche:
    name: str
    remaining_book_value: float
    remaining_years: int


@dataclass
class DebtTranche:
    name: str
    principal: float
    unamortized_discount_or_cost: float
    rate_type: Literal["fixed", "floating", "convertible_physical", "convertible_nss"]
    coupon_or_spread: float
    benchmark_rate: float = 0.0
    maturity_year: int = 2030
    years_to_maturity: float = 5.0
    market_price_pct_par: float = 100.0
    conversion_price: float | None = None
    include_in_kd: bool = True
    mandatory_amort_pct: float = 0.0
    capped_call_upper_strike: float | None = None
    call_schedule: list[tuple[float, float]] = field(default_factory=list)  # Optional redemption [(yrs_to_call, call_px_pct_par), ...]


@dataclass
class PeerComp:
    ticker: str
    name: str
    reporting_currency: str
    fx_to_usd: float
    target_blume_beta: float
    total_debt_local_m: float
    market_cap_usd_b: float
    tax_rate: float
    status: Literal["Active", "Announced Takeout", "Distressed / Negative Equity", "Different Sub-Sector"] = "Active"
    split_factor: float = 1.0             # >1 forward split or stock div (1.10/1.20), <1 reverse split (0.25/0.50)
    split_week_idx: int | None = None
    cash_local_m: float = 0.0             # Peer Total Cash & ST Investments (incl. Restricted Cash, local ccy M)
    restricted_cash_local_m: float = 0.0  # Peer Restricted Escrow Cash (excluded from Damodaran non-operating cash!)


@dataclass
class OptionTranche:
    name: str
    instrument_type: Literal["Option", "Warrant"]
    shares_m: float
    strike_price: float


@dataclass
class TaskSpec:
    task_id: str
    slug: str
    tier: Literal[1, 2, 3]
    seed: int
    source_ticker: str
    source_provider: str
    company_name: str
    fictional_ticker: str
    sector: str
    currency: str
    fx_to_usd: float
    report_share_price_in_usd: bool
    share_unit_in_raw_schedule: Literal["millions", "thousands"]
    valuation_date: str
    base_fiscal_year: int
    forecast_years: int
    stub_fraction: float
    mid_year_convention: bool
    pgm_tv_midyear_discount: bool

    # Multi-filing, M&A PPA, SOTP & International Tax features
    acquisition: AcquisitionSpec
    q1_actuals: Q1ActualsSpec
    guidance_revision: GuidanceRevision
    subco: SubCoSpec
    enable_sec163j: bool                  # IRC Sec. 163(j) 30% Tax-EBIT interest deduction cap + carryforward DTA!
    restatement_rd_to_cogs: float         # FY2025 Form 10-K/A ASC 985-20 audit reclass from R&D (GL 6130) to COGS (GL 5030)
    # v7 Institutional Accounting & Leveraged Finance Features
    lifo_reserve_fy0: float               # FY2025A LIFO Reserve (0 if pure-service; multiple of 100 -> exact DTL/RE!)
    lifo_reserve_fy_prev: float           # FY2024A LIFO Reserve (delta_lifo = fy0 - fy_prev lowers FIFO COGS!)
    enable_op_lease_cap: bool             # ASC 842 Operating Lease Capitalization (McKinsey/Damodaran 4-leg adjustment)
    op_lease_ibr: float
    op_lease_payments_schedule: list[float]
    op_lease_pv: float
    op_lease_avg_life: int
    op_lease_annual_rent: float
    revolver_capacity: float              # Committed Senior Revolver capacity (undrawn bears commitment fee!)
    revolver_commitment_fee: float        # e.g., 0.00375 (37.5 bps on undrawn capacity)
    sun_stepup_lev_cutoff: float          # Senior Unsecured Notes +100 bps coupon step-up if Beg Gross Lev > cutoff
    sun_stepup_bps: float                 # e.g., 0.0100 (+100 bps)
    pik_toggle_lev_cutoff: float          # Acquisition Mezzanine pays Cash+PIK if Beg Gross Lev > cutoff, else Cash-Pay!
    pik_cash_toggle_discount: float       # e.g., 0.0075 (-75 bps step-down when paying 100% cash instead of PIK)
    # v8/v9 Wall Street Analytical, Tax Law & Revenue Recognition Features
    enable_rd_cap: bool                   # Damodaran R&D Capitalization (5-leg: RA_0, DTL/RE, EBITDA, Amort, CapEx, Tax)
    rd_amort_life: int                    # Straight-line R&D amortizable useful life L (3 or 4 years)
    hist_cont_rd_prior: list[float]       # Prior 3 years [FY2022A, FY2023A, FY2024A] Parent continuing R&D ex-D&A (for Damodaran & Sec. 174!)
    enable_sec174: bool                   # IRC Section 174 5-year mid-year R&D tax amortization (10/20/20/20/20/10% from FY2022A!)
    enable_def_rev_waterfall: bool        # ASC 606 Segment 1 Annual Billings -> Deferred Revenue -> GAAP Revenue Waterfall
    seg0_defer_pct: float                 # Fraction of annual Segment 1 Billings deferred to next fiscal year (e.g., 0.35)

    historical: list[HistoricalYear]
    segments: list[SegmentSpec]
    intersegment_elim_pct: float

    rd_bps_change: list[float]
    sm_bps_change: list[float]
    ga_bps_change: list[float]
    sbc_pct_included_in_opex: list[float]

    existing_ppe_net: float
    existing_ppe_remaining_life: int
    existing_ppe_tax_basis: float
    existing_ppe_tax_life: int
    maint_capex_pct_rev: list[float]
    expansion_capex: list[float]
    new_capex_useful_life: int
    new_capex_half_year_conv: bool
    tax_bonus_depr_pct: float
    tax_capex_useful_life: int
    intangible_tranches: list[IntangibleTranche]

    tlb_grid_hi_lev: float
    tlb_grid_lo_lev: float
    tlb_spread_hi: float
    tlb_spread_mid: float
    tlb_spread_lo: float

    goodwill_fy0: float
    revolver_spread_over_sofr: float
    cash_interest_yield: float
    excess_cash_sweep_pct: float
    dividend_payout_ratio: float
    debt_cost_amort_years: int
    base_common_apic_fy0: float
    base_retained_earnings_fy0: float

    federal_tax_rate: float
    state_tax_rate: float
    enable_nol: bool
    sec382_nol_beginning: float
    sec382_annual_cap: float
    sec382_expiry_year_idx: int
    post2017_nol_beginning: float
    nol_tcja_cap_pct: float
    annual_rd_tax_credit: float

    dso_step_days: float
    dio_step_days: float
    dpo_step_days: float
    other_ca_pct: list[float]
    accrued_liab_pct: list[float]
    deferred_rev_pct: list[float]

    risk_free_rate: float
    equity_risk_premium: float
    size_premium: float
    country_risk_premium: float
    debt_beta: float
    target_debt_weight_schedule: list[float]
    peers: list[PeerComp]
    debt_tranches: list[DebtTranche]

    terminal_growth_rate: float
    exit_ebitda_multiple: float
    use_mckinsey_value_driver_tv: bool
    terminal_ronic: float

    bs_unrestricted_cash: float
    bs_short_term_investments: float
    bs_restricted_cash: float
    min_operating_cash_pct_adj_rev: float
    equity_method_associates: float
    finance_lease_liabilities: float
    lease_ibr: float
    lease_payments_schedule: list[float]
    preferred_stock_liq_pref: float
    preferred_conversion_price: float | None
    non_controlling_interest_book: float
    pension_pbo: float
    pension_plan_assets: float

    subseq_buyback_cash_spent: float
    subseq_buyback_shares_m: float
    subseq_debt_repaid_tranche_idx: int | None
    subseq_debt_repaid_amount: float

    bs_basic_shares_m: float
    rsu_shares_m: float
    psu_target_shares_m: float
    psu_payout_multiplier: float
    psu_actual_tsr_percentile: int
    option_tranches: list[OptionTranche]

    seg0_growth_shock: float = 0.0

    # v10 Institutional Accounting, Tax & Economic Fair-Value Bridge Features
    enable_warranty_reserve: bool = True
    warranty_reserve_fy0: float = 0.0     # Multiple of 100 -> exact 2-decimal Opening Warranty DTA!
    warranty_prov_pct: float = 0.0        # Annual ASC 460 accrual (% of Parent Continuing Rev, embedded in COGS)
    warranty_claim_pct: float = 0.0       # Annual cash warranty claims paid (% of Beginning Warranty Reserve, deductible under IRC §461(h))
    sec162m_nondeduct_sbc: float = 0.0    # Annual IRC §162(m) permanent non-deductible executive SBC (adds to dom tax base, 0 DTA/DTL)
    assoc_name: str = ""
    assoc_ticker: str = ""
    assoc_shares_m: float = 0.0           # Publicly listed minority shares owned (Bridge FMV = assoc_shares_m * assoc_market_price)
    assoc_market_price: float = 0.0       # Valuation-Date closing price per share (in Parent reporting currency)
    trapped_foreign_cash: float = 0.0     # Foreign cash designated for repatriation subject to statutory WHT
    repatriation_wht_rate: float = 0.0    # Statutory non-creditable foreign dividend withholding tax rate (e.g., 10.0%)
    pref_cum_div_rate: float = 0.0        # Annual cumulative preferred dividend rate (e.g., 7.00%)
    pref_arrears_years: float = 0.0       # Simple non-compounded cumulative dividend arrears in years (e.g., 2.0 yrs)
    enable_nqso_tax_shield: bool = True   # IRC §83(h) NQSO corporate tax deduction (1 - t) vs §1032 Warrants (no tax shield)

    sens_wacc_deltas: list[float] = field(default_factory=lambda: [-0.010, -0.005, 0.0, 0.005, 0.010])
    sens_tgr_deltas: list[float] = field(default_factory=lambda: [-0.005, -0.0025, 0.0, 0.0025, 0.005])
    features_enabled: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)
