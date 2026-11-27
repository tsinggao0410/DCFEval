"""Programmatic Wall Street-grade, 100% live-formula Excel reference builder v5.

Matches every single equation in `dcf_engine.py` v5 across 13 cleanly structured tabs:
  - `Valuation_Summary` & `Three_Statement_Summary` (Output Contracts 1 & 2)
  - `Acquisition_PPA` (Jan 1 Stock Deal PPA Goodwill, Non-Deductible DTL, Synergies & Y1 Integration)
  - `Market_Betas` (157 weekly split-adjusted prices -> live `=SLOPE()` + Blume adjustment)
  - `WACC_Schedule` (Semi-annual bond `=2*RATE()` YTM incl. PIK Note + 3-tier TLB leverage grid)
  - `DA_Waterfall` (Book SL + Non-Tax-Deductible PPA Step-Ups + IRS Bonus Tax Depr -> Timing Diff)
  - `Operating_Model` (Consolidated Ops + Ring-Fenced Domestic vs. Foreign SubCo Tax + Dual-Bucket NOL)
  - `SubCo_DCF` (Derived SubCo CAPM WACC linked to parent Rf/ERP -> Intrinsic NCI & Foreign EBIT)
  - `ThreeStmt_Schedules` (Jan 1 PF Opening BS + 3-tier TLB grid + PIK + IRC 163(j) + DTA/DTL + Sweep)
  - `Assumptions`, `Revenue_Segments`, `NWC_Schedule`, `Bridge_Dilution`
"""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from generator.market_sim import generate_peer_price_panel
from generator.output_contract import (
    FORECAST_HEADER_ROW,
    FORECAST_ROWS,
    FORECAST_START_COL,
    INPUT_CELLS,
    SENS_MATRIX_START_COL,
    SENS_TGR_HEADER_ROW,
    SENS_WACC_START_ROW,
    SUMMARY_SHEET,
    THREE_STMT_SHEET,
    TS_HEADER_ROW,
    TS_ROWS,
    VALUATION_CELLS,
    WACC_CELLS,
    forecast_col_letter,
)
from generator.schema import TaskSpec

FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="1F4E78")
FONT_SECTION = Font(name="Calibri", size=11, bold=True, color="1F4E78")
FONT_HEADER = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_INPUT = Font(name="Calibri", size=10, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, color="000000")
FONT_LINK = Font(name="Calibri", size=10, color="008000")
FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")

FILL_HEADER = PatternFill("solid", fgColor="1F4E78")
FILL_SECTION = PatternFill("solid", fgColor="D9E1F2")
FILL_INPUT = PatternFill("solid", fgColor="FFF2CC")
FILL_TOTAL = PatternFill("solid", fgColor="F2F2F2")

FMT_NUM = "#,##0.00"
FMT_PCT = "0.00%"
FMT_MULT = '0.00"x"'
FMT_PRICE = "#,##0.00"
FMT_DEC = "0.0000"


def _col(idx_1based: int) -> str:
    return get_column_letter(idx_1based)


def _style_header_row(ws, row: int, max_col: int) -> None:
    for c in range(1, max_col + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = Alignment(horizontal="center" if c > 1 else "left")


def build_reference_workbook(spec: TaskSpec, out_path: Path) -> None:
    wb = Workbook()
    n = spec.forecast_years
    fy_labels = [f"FY{spec.base_fiscal_year + 1 + i}E" for i in range(n)]
    h0 = spec.historical[-1]
    panel = generate_peer_price_panel(spec)
    acq = spec.acquisition
    sc = spec.subco
    q1 = spec.q1_actuals

    ws_sum = wb.active
    ws_sum.title = SUMMARY_SHEET
    ws_ts = wb.create_sheet(THREE_STMT_SHEET)
    ws_assump = wb.create_sheet("Assumptions")
    ws_acq = wb.create_sheet("Acquisition_PPA")
    ws_seg = wb.create_sheet("Revenue_Segments")
    ws_sub = wb.create_sheet("SubCo_DCF")
    ws_da = wb.create_sheet("DA_Waterfall")
    ws_op = wb.create_sheet("Operating_Model")
    ws_nwc = wb.create_sheet("NWC_Schedule")
    ws_mkt = wb.create_sheet("Market_Betas")
    ws_wacc = wb.create_sheet("WACC_Schedule")
    ws_3s = wb.create_sheet("ThreeStmt_Schedules")
    ws_br = wb.create_sheet("Bridge_Dilution")

    # =========================================================================
    # 1. Assumptions Sheet
    # =========================================================================
    ws_assump["A1"] = f"{spec.company_name} ({spec.fictional_ticker}) - Model Assumptions & FY0 Normalization"
    ws_assump["A1"].font = FONT_TITLE

    scalar_rows = [
        ("Reporting Currency", spec.currency, "@"),
        ("FX Rate (USD per Reporting Currency)", spec.fx_to_usd, FMT_DEC),
        ("Report Final Share Price in USD? (1/0)", 1 if spec.report_share_price_in_usd else 0, "0"),
        ("Stub Fraction (Year 1 Remaining)", spec.stub_fraction, FMT_DEC),
        ("Q1/H1 Actuals Enabled (1/0)", 1 if q1.enabled else 0, "0"),
        ("Q1/H1 Actual EBIT", q1.q1_ebit, FMT_NUM),
        ("Q1/H1 Actual Cash Taxes", q1.q1_cash_taxes, FMT_NUM),
        ("Q1/H1 Actual D&A", q1.q1_da, FMT_NUM),
        ("Q1/H1 Actual CapEx", q1.q1_capex, FMT_NUM),
        ("Q1/H1 Actual Change in AR", q1.q1_d_ar, FMT_NUM),
        ("Q1/H1 Actual Change in Inventory", q1.q1_d_inv, FMT_NUM),
        ("Q1/H1 Actual Change in Other CA", q1.q1_d_oca, FMT_NUM),
        ("Q1/H1 Actual Change in AP", q1.q1_d_ap, FMT_NUM),
        ("Q1/H1 Actual Change in Accrued", q1.q1_d_acc, FMT_NUM),
        ("Q1/H1 Actual Change in Deferred Rev", q1.q1_d_def, FMT_NUM),
        ("Q1/H1 Actual Change in Warranty Reserve", q1.q1_d_warr, FMT_NUM),
        ("Q1/H1 Actual Change in NWC", "=0", FMT_NUM),
        ("Q1/H1 Actual UFCF", "=0", FMT_NUM),
        ("Mid-Year Convention (1/0)", 1 if spec.mid_year_convention else 0, "0"),
        ("PGM TV Mid-Year Discounting (1/0)", 1 if spec.pgm_tv_midyear_discount else 0, "0"),
        ("Use McKinsey Value-Driver TV (1/0)", 1 if spec.use_mckinsey_value_driver_tv else 0, "0"),
        ("Terminal RONIC", spec.terminal_ronic, FMT_PCT),
        ("Federal Statutory Tax Rate", spec.federal_tax_rate, FMT_PCT),
        ("State Tax Rate (Federally Deductible)", spec.state_tax_rate, FMT_PCT),
        ("Blended Statutory Tax Rate", "=0", FMT_PCT),
        ("Enable NOL Carryforward (1/0)", 1 if spec.enable_nol else 0, "0"),
        ("Enable IRC Sec 163(j) 30% Cap (1/0)", 1 if spec.enable_sec163j else 0, "0"),
        ("Sec 382 Beginning NOL", spec.sec382_nol_beginning, FMT_NUM),
        ("Sec 382 Annual Cap", spec.sec382_annual_cap, FMT_NUM),
        ("Sec 382 Expiry Year Index (0-based inclusive)", spec.sec382_expiry_year_idx, "0"),
        ("Post-2017 Beginning NOL", spec.post2017_nol_beginning, FMT_NUM),
        ("TCJA NOL Cap (%)", spec.nol_tcja_cap_pct, FMT_PCT),
        ("Annual R&D Tax Credit", spec.annual_rd_tax_credit, FMT_NUM),
        ("Intersegment Elimination (%)", spec.intersegment_elim_pct, FMT_PCT),
        ("Existing Book Net PP&E (FY0 Parent)", spec.existing_ppe_net, FMT_NUM),
        ("Existing Book PP&E Remaining Life (Yrs)", spec.existing_ppe_remaining_life, "0"),
        ("Existing Tax PP&E Basis (FY0 Parent)", spec.existing_ppe_tax_basis, FMT_NUM),
        ("Existing Tax PP&E Remaining Life (Yrs)", spec.existing_ppe_tax_life, "0"),
        ("New CapEx Book Useful Life (Yrs)", spec.new_capex_useful_life, "0"),
        ("New CapEx Book Half-Year Convention (1/0)", 1 if spec.new_capex_half_year_conv else 0, "0"),
        ("Tax First-Year Bonus Depreciation (%)", spec.tax_bonus_depr_pct, FMT_PCT),
        ("Tax Remaining Basis Useful Life (Yrs)", spec.tax_capex_useful_life, "0"),
        ("Size Premium (SP)", spec.size_premium, FMT_PCT),
        ("Country Risk Premium (CRP)", spec.country_risk_premium, FMT_PCT),
        ("Debt Beta (beta_D)", spec.debt_beta, FMT_DEC),
        ("TLB Grid High Leverage Cutoff", spec.tlb_grid_hi_lev, FMT_DEC),
        ("TLB Grid Low Leverage Cutoff", spec.tlb_grid_lo_lev, FMT_DEC),
        ("TLB Spread - High Leverage", spec.tlb_spread_hi, FMT_PCT),
        ("TLB Spread - Mid Leverage", spec.tlb_spread_mid, FMT_PCT),
        ("TLB Spread - Low Leverage", spec.tlb_spread_lo, FMT_PCT),
        # Parent FY0 Standalone Historical Normalization
        ("FY0 GAAP Revenue", h0.revenue_gaap, FMT_NUM),
        ("FY0 Discontinued Ops Revenue", h0.disc_ops_revenue, FMT_NUM),
        ("FY0 Adjusted Continuing Revenue", "=0", FMT_NUM),
        ("FY0 GAAP COGS", h0.cogs_gaap, FMT_NUM),
        ("FY0 Discontinued Ops COGS", h0.disc_ops_cogs, FMT_NUM),
        ("FY0 Form 10-K/A Reclass (R&D to COGS)", spec.restatement_rd_to_cogs, FMT_NUM),
        ("FY0 LIFO Reserve (End of FY0)", spec.lifo_reserve_fy0, FMT_NUM),
        ("FY0-1 LIFO Reserve (Prior Year)", spec.lifo_reserve_fy_prev, FMT_NUM),
        ("FY0 Change in LIFO Reserve", "=0", FMT_NUM),
        ("FY0 Adjusted Continuing COGS", "=0", FMT_NUM),
        ("FY0 GAAP R&D (ex-D&A)", h0.rd_gaap_ex_da, FMT_NUM),
        ("FY0 R&D One-Time + Disc Ops", h0.rd_one_time + h0.disc_ops_rd, FMT_NUM),
        ("FY0 Adjusted R&D % Continuing Rev", "=0", FMT_PCT),
        ("FY0 GAAP S&M (ex-D&A)", h0.sm_gaap_ex_da, FMT_NUM),
        ("FY0 S&M One-Time + Disc Ops", h0.sm_one_time + h0.disc_ops_sm, FMT_NUM),
        ("FY0 Adjusted S&M % Continuing Rev", "=0", FMT_PCT),
        ("FY0 GAAP G&A (ex-D&A)", h0.ga_gaap_ex_da, FMT_NUM),
        ("FY0 G&A One-Time + Disc Ops", h0.ga_one_time + h0.disc_ops_ga, FMT_NUM),
        ("FY0 Adjusted G&A % Continuing Rev", "=0", FMT_PCT),
        # Operating Lease Capitalization (ASC 842 McKinsey/Damodaran 4-Leg) & Credit Agreement Covenants
        ("Enable Operating Lease Capitalization (1/0)", 1 if spec.enable_op_lease_cap else 0, "0"),
        ("Operating Lease IBR", spec.op_lease_ibr, FMT_PCT),
        ("Operating Lease PV Liability", spec.op_lease_pv, FMT_NUM),
        ("Operating Lease Avg Life (Yrs)", spec.op_lease_avg_life, "0"),
        ("Operating Lease Annual Rent Expense", spec.op_lease_annual_rent, FMT_NUM),
        ("Operating Lease Implied Depreciation", "=0", FMT_NUM),
        ("Operating Lease Implied Interest", "=0", FMT_NUM),
        # Damodaran R&D Capitalization, IRC Sec. 174 Tax R&D & ASC 606 Deferred Revenue Waterfall (v8/v9)
        ("Enable Damodaran R&D Capitalization (1/0)", 1 if spec.enable_rd_cap else 0, "0"),
        ("R&D Amortizable Life (Yrs)", spec.rd_amort_life, "0"),
        ("Enable IRC Sec. 174 5-Yr Mid-Year R&D Tax Amort (1/0)", 1 if spec.enable_sec174 else 0, "0"),
        ("FY0 Adjusted Continuing R&D (ex-D&A)", "=0", FMT_NUM),
        ("FY0 Opening Damodaran Research Asset (RA_0)", "=0", FMT_NUM),
        ("FY0 Opening Sec. 174 Unamortized Tax R&D Basis", "=0", FMT_NUM),
        ("Enable ASC 606 Seg 1 Deferred Rev Waterfall (1/0)", 1 if spec.enable_def_rev_waterfall else 0, "0"),
        ("ASC 606 Seg 1 Deferred Revenue Fraction", spec.seg0_defer_pct, FMT_PCT),
        ("Consolidated Revenue-Weighted Sovereign CRP", "=0", FMT_PCT),
        ("Finance Lease Annual Cash Interest", "=0", FMT_NUM),
        ("Revolver Committed Capacity", spec.revolver_capacity, FMT_NUM),
        ("Revolver Undrawn Commitment Fee", spec.revolver_commitment_fee, FMT_PCT),
        ("SUN Step-Up Leverage Cutoff", spec.sun_stepup_lev_cutoff, FMT_DEC),
        ("SUN Step-Up Spread (bps)", spec.sun_stepup_bps, FMT_PCT),
        ("PIK-Toggle Leverage Cutoff", spec.pik_toggle_lev_cutoff, FMT_DEC),
        ("PIK Cash-Pay Toggle Discount", spec.pik_cash_toggle_discount, FMT_PCT),
        ("FY0 GAAP Covenant Adjusted EBITDA", "=0", FMT_NUM),
        ("FY0 Adjusted Continuing EBITDA", "=0", FMT_NUM),
        # Parent Standalone FY0 Working Capital Balances (for FY0 Continuing FIFO Days!)
        ("FY0 Parent AR", h0.ar, FMT_NUM),
        ("FY0 Parent Inventory (LIFO GL)", h0.inventory, FMT_NUM),
        ("FY0 Parent Inventory (FIFO Normalized)", "=0", FMT_NUM),
        ("FY0 Parent AP", h0.ap, FMT_NUM),
        ("FY0 Continuing DSO (Days)", "=0", FMT_NUM),
        ("FY0 Continuing DIO (Days)", "=0", FMT_NUM),
        ("FY0 Continuing DPO (Days)", "=0", FMT_NUM),
        ("Annual DSO Step Change (Days)", spec.dso_step_days, FMT_NUM),
        ("Annual DIO Step Change (Days)", spec.dio_step_days, FMT_NUM),
        ("Annual DPO Step Change (Days)", spec.dpo_step_days, FMT_NUM),
        # Parent FY0 BS & 3-Statement Policy inputs
        ("BS Unrestricted Cash (FY0 Parent)", spec.bs_unrestricted_cash, FMT_NUM),
        ("BS Short-Term Investments", spec.bs_short_term_investments, FMT_NUM),
        ("BS Restricted Cash", spec.bs_restricted_cash, FMT_NUM),
        ("Goodwill (FY0 Parent)", spec.goodwill_fy0, FMT_NUM),
        ("Min Operating Cash (% FY0 Adj Rev)", spec.min_operating_cash_pct_adj_rev, FMT_PCT),
        ("Minimum Operating Cash (Amount)", "=0", FMT_NUM),
        ("Revolver Spread over SOFR", spec.revolver_spread_over_sofr, FMT_PCT),
        ("Cash Interest Yield", spec.cash_interest_yield, FMT_PCT),
        ("TLB Mandatory Amort (% Orig Principal)", spec.debt_tranches[0].mandatory_amort_pct, FMT_PCT),
        ("Excess Cash Sweep (%)", spec.excess_cash_sweep_pct, FMT_PCT),
        ("Dividend Payout Ratio (% Net Income)", spec.dividend_payout_ratio, FMT_PCT),
        ("Debt Issuance Cost Amort Life (Yrs)", spec.debt_cost_amort_years, "0"),
        ("FY0 Parent Common Stock & APIC", spec.base_common_apic_fy0, FMT_NUM),
        ("FY0 Parent Retained Earnings", spec.base_retained_earnings_fy0, FMT_NUM),
        # Form 8-K Item 8.01 Subsequent Events & Bridge inputs
        ("Subsequent Event: Buyback Cash Spent", spec.subseq_buyback_cash_spent, FMT_NUM),
        ("Subsequent Event: Buyback Shares (M)", spec.subseq_buyback_shares_m, FMT_DEC),
        ("Subsequent Event: Debt Repaid at Par", spec.subseq_debt_repaid_amount, FMT_NUM),
        ("Equity-Method Associates", spec.equity_method_associates, FMT_NUM),
        ("Equity-Method Associate Shares Owned (M)", spec.assoc_shares_m, FMT_DEC),
        ("Equity-Method Associate Valuation-Date Quote", spec.assoc_market_price, FMT_PRICE),
        ("Equity-Method Associates Fair Market Value (Bridge)", "=0", FMT_NUM),
        ("Trapped Foreign Cash Subject to Repatriation WHT", spec.trapped_foreign_cash, FMT_NUM),
        ("Foreign Cash Repatriation WHT Rate", spec.repatriation_wht_rate, FMT_PCT),
        ("Finance Lease IBR", spec.lease_ibr, FMT_PCT),
        ("Finance Lease Liabilities (PV)", spec.finance_lease_liabilities, FMT_NUM),
        ("Preferred Stock Liquidation Pref", spec.preferred_stock_liq_pref, FMT_NUM),
        ("Preferred Stock Cumulative Dividend Rate", spec.pref_cum_div_rate, FMT_PCT),
        ("Preferred Stock Cumulative Arrears (Years)", spec.pref_arrears_years, FMT_DEC),
        ("Preferred Stock Total Liquidation Value (incl. Arrears)", "=0", FMT_NUM),
        ("Book Non-Controlling Interest (FY0 BS)", spec.non_controlling_interest_book, FMT_NUM),
        ("Pension PBO (Pre-Tax)", spec.pension_pbo, FMT_NUM),
        ("Pension Plan Assets (Pre-Tax)", spec.pension_plan_assets, FMT_NUM),
        ("BS Basic Shares (M)", spec.bs_basic_shares_m, FMT_DEC),
        ("Unvested RSUs (M)", spec.rsu_shares_m, FMT_DEC),
        ("PSU Target Shares (M)", spec.psu_target_shares_m, FMT_DEC),
        ("PSU Payout Multiplier", spec.psu_payout_multiplier, FMT_DEC),
        # v10 ASC 460 / IRC §461(h) Product Warranty Reserve & IRC §162(m) Permanent Executive SBC
        ("Enable ASC 460 Warranty Reserve (1/0)", 1 if spec.enable_warranty_reserve else 0, "0"),
        ("FY0 Opening Product Warranty Reserve (GL 2080)", spec.warranty_reserve_fy0, FMT_NUM),
        ("Warranty Provision (% Parent Continuing Rev)", spec.warranty_prov_pct, FMT_PCT),
        ("Warranty Cash Claims (% Beginning Reserve)", spec.warranty_claim_pct, FMT_PCT),
        ("IRC Sec. 162(m) Permanent Non-Deductible Exec SBC", spec.sec162m_nondeduct_sbc, FMT_NUM),
    ]
    aref: dict[str, str] = {}
    for idx, (label, val, fmt) in enumerate(scalar_rows, start=3):
        ws_assump.cell(row=idx, column=1, value=label)
        c = ws_assump.cell(row=idx, column=2, value=val)
        c.font = FONT_FORMULA if (isinstance(val, str) and val.startswith("=")) else FONT_INPUT
        c.number_format = fmt
        aref[label] = f"Assumptions!$B${idx}"

    def _set_assump_fml(key: str, formula: str) -> None:
        coord = aref[key].split("!")[1].replace("$", "")
        ws_assump[coord] = formula
        ws_assump[coord].font = FONT_FORMULA

    _set_assump_fml(
        "Q1/H1 Actual Change in NWC",
        f"=({aref['Q1/H1 Actual Change in AR']}+{aref['Q1/H1 Actual Change in Inventory']}+{aref['Q1/H1 Actual Change in Other CA']})"
        f"-({aref['Q1/H1 Actual Change in AP']}+{aref['Q1/H1 Actual Change in Accrued']}+{aref['Q1/H1 Actual Change in Deferred Rev']}+{aref['Q1/H1 Actual Change in Warranty Reserve']})",
    )
    _set_assump_fml(
        "Equity-Method Associates Fair Market Value (Bridge)",
        f"=IF({aref['Equity-Method Associate Shares Owned (M)']}*{aref['Equity-Method Associate Valuation-Date Quote']}>0,"
        f"{aref['Equity-Method Associate Shares Owned (M)']}*{aref['Equity-Method Associate Valuation-Date Quote']},"
        f"{aref['Equity-Method Associates']})",
    )
    _set_assump_fml(
        "Preferred Stock Total Liquidation Value (incl. Arrears)",
        f"={aref['Preferred Stock Liquidation Pref']}*(1+{aref['Preferred Stock Cumulative Dividend Rate']}*{aref['Preferred Stock Cumulative Arrears (Years)']})",
    )
    _set_assump_fml(
        "Q1/H1 Actual UFCF",
        f"=({aref['Q1/H1 Actual EBIT']}-{aref['Q1/H1 Actual Cash Taxes']})+{aref['Q1/H1 Actual D&A']}-{aref['Q1/H1 Actual CapEx']}-{aref['Q1/H1 Actual Change in NWC']}",
    )
    _set_assump_fml(
        "Blended Statutory Tax Rate",
        f"={aref['Federal Statutory Tax Rate']}+{aref['State Tax Rate (Federally Deductible)']}*(1-{aref['Federal Statutory Tax Rate']})",
    )
    _set_assump_fml("FY0 Change in LIFO Reserve", f"={aref['FY0 LIFO Reserve (End of FY0)']}-{aref['FY0-1 LIFO Reserve (Prior Year)']}")
    _set_assump_fml("FY0 Adjusted Continuing Revenue", f"={aref['FY0 GAAP Revenue']}-{aref['FY0 Discontinued Ops Revenue']}")
    _set_assump_fml("FY0 Adjusted Continuing COGS", f"={aref['FY0 GAAP COGS']}-{aref['FY0 Discontinued Ops COGS']}+{aref['FY0 Form 10-K/A Reclass (R&D to COGS)']}-{aref['FY0 Change in LIFO Reserve']}")
    _set_assump_fml("FY0 Adjusted Continuing R&D (ex-D&A)", f"={aref['FY0 GAAP R&D (ex-D&A)']}-{aref['FY0 R&D One-Time + Disc Ops']}-{aref['FY0 Form 10-K/A Reclass (R&D to COGS)']}")
    _set_assump_fml("FY0 Adjusted R&D % Continuing Rev", f"={aref['FY0 Adjusted Continuing R&D (ex-D&A)']}/{aref['FY0 Adjusted Continuing Revenue']}")
    _set_assump_fml("FY0 Adjusted S&M % Continuing Rev", f"=({aref['FY0 GAAP S&M (ex-D&A)']}-{aref['FY0 S&M One-Time + Disc Ops']})/{aref['FY0 Adjusted Continuing Revenue']}")
    _set_assump_fml("FY0 Adjusted G&A % Continuing Rev", f"=({aref['FY0 GAAP G&A (ex-D&A)']}-{aref['FY0 G&A One-Time + Disc Ops']})/{aref['FY0 Adjusted Continuing Revenue']}")
    _set_assump_fml("Operating Lease Implied Interest", f"=IF({aref['Enable Operating Lease Capitalization (1/0)']}=1,{aref['Operating Lease PV Liability']}*{aref['Operating Lease IBR']},0)")
    _set_assump_fml("Operating Lease Implied Depreciation", f"=IF({aref['Enable Operating Lease Capitalization (1/0)']}=1,{aref['Operating Lease Annual Rent Expense']}-{aref['Operating Lease Implied Interest']},0)")
    _set_assump_fml("Finance Lease Annual Cash Interest", f"={aref['Finance Lease Liabilities (PV)']}*{aref['Finance Lease IBR']}")
    _set_assump_fml(
        "FY0 GAAP Covenant Adjusted EBITDA",
        f"=({aref['FY0 Adjusted Continuing Revenue']}-{aref['FY0 Adjusted Continuing COGS']})"
        f"-{aref['FY0 Adjusted Continuing R&D (ex-D&A)']}"
        f"-({aref['FY0 GAAP S&M (ex-D&A)']}-{aref['FY0 S&M One-Time + Disc Ops']})"
        f"-({aref['FY0 GAAP G&A (ex-D&A)']}-{aref['FY0 G&A One-Time + Disc Ops']})",
    )
    _set_assump_fml(
        "FY0 Adjusted Continuing EBITDA",
        f"={aref['FY0 GAAP Covenant Adjusted EBITDA']}"
        f"+IF({aref['Enable Damodaran R&D Capitalization (1/0)']}=1,{aref['FY0 Adjusted Continuing R&D (ex-D&A)']},0)"
        f"+IF({aref['Enable Operating Lease Capitalization (1/0)']}=1,{aref['Operating Lease Annual Rent Expense']},0)",
    )
    _set_assump_fml("FY0 Parent Inventory (FIFO Normalized)", f"={aref['FY0 Parent Inventory (LIFO GL)']}+{aref['FY0 LIFO Reserve (End of FY0)']}")
    _set_assump_fml("FY0 Continuing DSO (Days)", f"={aref['FY0 Parent AR']}/{aref['FY0 Adjusted Continuing Revenue']}*365")
    _set_assump_fml("FY0 Continuing DIO (Days)", f"={aref['FY0 Parent Inventory (FIFO Normalized)']}/{aref['FY0 Adjusted Continuing COGS']}*365")
    _set_assump_fml("FY0 Continuing DPO (Days)", f"={aref['FY0 Parent AP']}/{aref['FY0 Adjusted Continuing COGS']}*365")
    _set_assump_fml("Minimum Operating Cash (Amount)", f"={aref['Min Operating Cash (% FY0 Adj Rev)']}*{aref['FY0 Adjusted Continuing Revenue']}")

    ann_start = 3 + len(scalar_rows) + 2
    ws_assump.cell(row=ann_start, column=1, value="Annual Forecast Drivers")
    for i, lbl in enumerate(fy_labels):
        ws_assump.cell(row=ann_start, column=FORECAST_START_COL + i, value=lbl)
    _style_header_row(ws_assump, ann_start, FORECAST_START_COL + n - 1)

    annual_drivers = [
        ("R&D bps change (decimal)", spec.rd_bps_change, FMT_PCT),
        ("S&M bps change (decimal)", spec.sm_bps_change, FMT_PCT),
        ("G&A bps change (decimal)", spec.ga_bps_change, FMT_PCT),
        ("SBC % of Continuing Rev (incl. in OpEx)", spec.sbc_pct_included_in_opex, FMT_PCT),
        ("Maintenance CapEx % Rev", spec.maint_capex_pct_rev, FMT_PCT),
        ("Discrete Expansion CapEx", spec.expansion_capex, FMT_NUM),
        ("Target Debt Weight (w_D)", spec.target_debt_weight_schedule, FMT_PCT),
        ("Other Current Operating Assets % Rev", spec.other_ca_pct, FMT_PCT),
        ("Accrued Operating Liabilities % Rev", spec.accrued_liab_pct, FMT_PCT),
        ("Deferred Revenue % Rev", spec.deferred_rev_pct, FMT_PCT),
    ]
    ann_r: dict[str, int] = {}
    for off, (lbl, vals, fmt) in enumerate(annual_drivers, start=1):
        r = ann_start + off
        ws_assump.cell(row=r, column=1, value=lbl)
        for i, v in enumerate(vals):
            cell = ws_assump.cell(row=r, column=FORECAST_START_COL + i, value=v)
            cell.font = FONT_INPUT
            cell.number_format = fmt
        ann_r[lbl] = r

    wc_days_r: dict[str, int] = {}
    r_dso = ann_start + len(annual_drivers) + 2
    r_dio, r_dpo = r_dso + 1, r_dso + 2
    ws_assump.cell(row=r_dso, column=1, value="DSO (Days - Derived from FY0 Parent + Step)")
    ws_assump.cell(row=r_dio, column=1, value="DIO (Days - Derived from FY0 Parent + Step)")
    ws_assump.cell(row=r_dpo, column=1, value="DPO (Days - Derived from FY0 Parent + Step)")
    for i in range(n):
        col = FORECAST_START_COL + i
        ws_assump.cell(row=r_dso, column=col, value=f"=MAX(15,{aref['FY0 Continuing DSO (Days)']}+{i + 1}*{aref['Annual DSO Step Change (Days)']})").number_format = FMT_NUM
        ws_assump.cell(row=r_dio, column=col, value=f"=IF({aref['FY0 Continuing DIO (Days)']}>5,MAX(0,{aref['FY0 Continuing DIO (Days)']}+{i + 1}*{aref['Annual DIO Step Change (Days)']}),{aref['FY0 Continuing DIO (Days)']})").number_format = FMT_NUM
        ws_assump.cell(row=r_dpo, column=col, value=f"=MAX(15,{aref['FY0 Continuing DPO (Days)']}+{i + 1}*{aref['Annual DPO Step Change (Days)']})").number_format = FMT_NUM
    wc_days_r["DSO"], wc_days_r["DIO"], wc_days_r["DPO"] = r_dso, r_dio, r_dpo

    opex_pct_rows: dict[str, int] = {}
    for off, (lbl, base_key, bps_key) in enumerate([
        ("R&D % of Continuing Rev", "FY0 Adjusted R&D % Continuing Rev", "R&D bps change (decimal)"),
        ("S&M % of Continuing Rev", "FY0 Adjusted S&M % Continuing Rev", "S&M bps change (decimal)"),
        ("G&A % of Continuing Rev", "FY0 Adjusted G&A % Continuing Rev", "G&A bps change (decimal)"),
    ], start=1):
        r = r_dpo + 1 + off
        ws_assump.cell(row=r, column=1, value=lbl)
        for i in range(n):
            col = FORECAST_START_COL + i
            cl = _col(col)
            prev_ref = aref[base_key].split("!")[1] if i == 0 else f"{_col(col - 1)}{r}"
            ws_assump.cell(row=r, column=col, value=f"={prev_ref}+{cl}{ann_r[bps_key]}").number_format = FMT_PCT
        opex_pct_rows[lbl] = r

    # Live Operating Lease Minimum Payment Schedule -> exact ROUND(NPV(IBR, ...), 2)
    r_opl_pmt = r_dpo + 6
    ws_assump.cell(row=r_opl_pmt, column=1, value="Operating Lease Minimum Payments (Y1..Y7)")
    for k_l, pmt_v in enumerate(spec.op_lease_payments_schedule):
        c_p = ws_assump.cell(row=r_opl_pmt, column=FORECAST_START_COL + k_l, value=pmt_v)
        c_p.font = FONT_INPUT
        c_p.number_format = FMT_NUM
    opl_end_cl = _col(FORECAST_START_COL + len(spec.op_lease_payments_schedule) - 1)
    _set_assump_fml("Operating Lease PV Liability", f"=ROUND(NPV({aref['Operating Lease IBR']},C{r_opl_pmt}:{opl_end_cl}{r_opl_pmt}),2)")

    # Historical Continuing R&D Series ([FY2022A, FY2023A, FY2024A, FY2025A]) for Damodaran R&D Cap & IRC Sec. 174
    r_rd_hist = r_opl_pmt + 2
    ws_assump.cell(row=r_rd_hist, column=1, value="Historical Continuing R&D (FY22 -> FY25, for Damodaran & Sec. 174)")
    rd_hist_all_cells: list[str] = []
    if spec.enable_rd_cap or spec.enable_sec174:
        for j_r, v_r in enumerate(spec.hist_cont_rd_prior):
            col_r = FORECAST_START_COL + j_r
            c_r = ws_assump.cell(row=r_rd_hist, column=col_r, value=v_r)
            c_r.font = FONT_INPUT
            c_r.number_format = FMT_NUM
            rd_hist_all_cells.append(f"Assumptions!${_col(col_r)}${r_rd_hist}")
        col_fy0 = FORECAST_START_COL + len(spec.hist_cont_rd_prior)
        c_fy0 = ws_assump.cell(row=r_rd_hist, column=col_fy0, value=f"={aref['FY0 Adjusted Continuing R&D (ex-D&A)']}")
        c_fy0.font = FONT_FORMULA
        c_fy0.number_format = FMT_NUM
        rd_hist_all_cells.append(f"Assumptions!${_col(col_fy0)}${r_rd_hist}")
        if spec.enable_rd_cap:
            L_rd = spec.rd_amort_life
            rd_hist_dam = rd_hist_all_cells[-L_rd:]
            ra0_terms = "+".join(f"({rd_hist_dam[j]}*{(j + 1)}/{L_rd})" for j in range(L_rd))
            _set_assump_fml("FY0 Opening Damodaran Research Asset (RA_0)", f"=IF({aref['Enable Damodaran R&D Capitalization (1/0)']}=1,{ra0_terms},0)")
        else:
            _set_assump_fml("FY0 Opening Damodaran Research Asset (RA_0)", "=0")
        if spec.enable_sec174:
            _set_assump_fml(
                "FY0 Opening Sec. 174 Unamortized Tax R&D Basis",
                f"=IF({aref['Enable IRC Sec. 174 5-Yr Mid-Year R&D Tax Amort (1/0)']}=1,"
                f"0.30*{rd_hist_all_cells[0]}+0.50*{rd_hist_all_cells[1]}+0.70*{rd_hist_all_cells[2]}+0.90*{rd_hist_all_cells[3]},0)",
            )
        else:
            _set_assump_fml("FY0 Opening Sec. 174 Unamortized Tax R&D Basis", "=0")
    else:
        _set_assump_fml("FY0 Opening Damodaran Research Asset (RA_0)", "=0")
        _set_assump_fml("FY0 Opening Sec. 174 Unamortized Tax R&D Basis", "=0")

    tax_ref = aref["Blended Statutory Tax Rate"]

    # =========================================================================
    # 2. Acquisition_PPA Sheet (Jan 1, 2026 Cash-Free Debt-Free Stock Purchase!)
    # =========================================================================
    ws_acq["A1"] = f"Jan 1, 2026 Stock Acquisition & ASC 805 PPA ({acq.target_name})"
    ws_acq["A1"].font = FONT_TITLE

    acq_inputs = [
        ("Acquisition Enabled? (1/0)", 1 if acq.enabled else 0, "0"),
        ("Cash Consideration Paid", acq.cash_paid, FMT_NUM),
        ("New PIK Mezzanine Debt Issued", acq.new_pik_debt_principal, FMT_NUM),
        ("PIK Cash Coupon (%)", acq.pik_cash_coupon, FMT_PCT),
        ("PIK Accrual Rate (%)", acq.pik_accrual_rate, FMT_PCT),
        ("PIK Market Price (% Par)", acq.pik_market_price_pct_par, FMT_DEC),
        ("PIK Remaining Maturity (Yrs)", acq.pik_years_to_maturity, FMT_NUM),
        ("Parent Equity Consideration Issued", acq.equity_value_issued, FMT_NUM),
        ("New Parent Shares Issued (M)", acq.new_shares_issued_m, FMT_DEC),
        ("Total Purchase Price", "=0", FMT_NUM),
        ("Target Opening Book PP&E (= Tax Basis)", acq.target_book_ppe, FMT_NUM),
        ("Target Existing PP&E Life (Yrs)", acq.target_ppe_life, "0"),
        ("Target Opening AR", acq.target_ar, FMT_NUM),
        ("Target Opening Inventory", acq.target_inventory, FMT_NUM),
        ("Target Opening AP", acq.target_ap, FMT_NUM),
        ("Target Opening Net Working Capital", "=0", FMT_NUM),
        ("Target Opening Book Equity", "=0", FMT_NUM),
        ("PPA PP&E Fair Value Step-Up (Book Only)", acq.ppa_ppe_stepup, FMT_NUM),
        ("PPA PP&E Step-Up Life (Yrs)", acq.ppa_ppe_life, "0"),
        ("PPA Intangibles Fair Value Step-Up (Book Only)", acq.ppa_intang_stepup, FMT_NUM),
        ("PPA Intangibles Step-Up Life (Yrs)", acq.ppa_intang_life, "0"),
        ("ASC 805 Acquisition DTL Created", "=0", FMT_NUM),
        ("ASC 805 Goodwill Created", "=0", FMT_NUM),
        ("Target Standalone Gross Margin (%)", acq.target_gross_margin, FMT_PCT),
        ("Target Standalone OpEx (% Rev)", acq.target_opex_pct_rev, FMT_PCT),
        ("Target Maintenance CapEx (% Rev)", acq.target_maint_capex_pct_rev, FMT_PCT),
        ("Run-Rate Annual Cost Synergies", acq.run_rate_cost_synergies, FMT_NUM),
        ("Y1 One-Time Cash Integration Cost", acq.y1_integration_cost, FMT_NUM),
    ]
    qref: dict[str, str] = {}
    for idx, (lbl, val, fmt) in enumerate(acq_inputs, start=3):
        ws_acq.cell(row=idx, column=1, value=lbl)
        c = ws_acq.cell(row=idx, column=2, value=val)
        c.font = FONT_FORMULA if (isinstance(val, str) and val.startswith("=")) else FONT_INPUT
        c.number_format = fmt
        qref[lbl] = f"Acquisition_PPA!$B${idx}"

    def _set_acq_fml(key: str, formula: str) -> None:
        coord = qref[key].split("!")[1].replace("$", "")
        ws_acq[coord] = formula
        ws_acq[coord].font = FONT_FORMULA

    _set_acq_fml("Total Purchase Price", f"=IF({qref['Acquisition Enabled? (1/0)']}=1,{qref['Cash Consideration Paid']}+{qref['New PIK Mezzanine Debt Issued']}+{qref['Parent Equity Consideration Issued']},0)")
    _set_acq_fml("Target Opening Net Working Capital", f"=IF({qref['Acquisition Enabled? (1/0)']}=1,{qref['Target Opening AR']}+{qref['Target Opening Inventory']}-{qref['Target Opening AP']},0)")
    _set_acq_fml("Target Opening Book Equity", f"=IF({qref['Acquisition Enabled? (1/0)']}=1,{qref['Target Opening Book PP&E (= Tax Basis)']}+{qref['Target Opening Net Working Capital']},0)")
    _set_acq_fml("ASC 805 Acquisition DTL Created", f"=IF({qref['Acquisition Enabled? (1/0)']}=1,({qref['PPA PP&E Fair Value Step-Up (Book Only)']}+{qref['PPA Intangibles Fair Value Step-Up (Book Only)']})*{tax_ref},0)")
    _set_acq_fml(
        "ASC 805 Goodwill Created",
        f"=IF({qref['Acquisition Enabled? (1/0)']}=1,{qref['Total Purchase Price']}-{qref['Target Opening Book Equity']}-{qref['PPA PP&E Fair Value Step-Up (Book Only)']}-{qref['PPA Intangibles Fair Value Step-Up (Book Only)']}+{qref['ASC 805 Acquisition DTL Created']},0)",
    )

    r_aq_hdr = 33
    ws_acq.cell(row=r_aq_hdr, column=1, value="TargetCo Annual Forecast & PPA D&A")
    for i, lbl in enumerate(fy_labels):
        ws_acq.cell(row=r_aq_hdr, column=FORECAST_START_COL + i, value=lbl)
    _style_header_row(ws_acq, r_aq_hdr, FORECAST_START_COL + n - 1)

    aq_r = {k: r_aq_hdr + 1 + off for off, k in enumerate([
        "t_rev", "t_cogs", "syn_phase", "t_net_opex", "t_capex", "t_exist_depr", "ppa_ppe_depr", "ppa_int_amort"
    ])}
    for k, lbl in [
        ("t_rev", "TargetCo Revenue"), ("t_cogs", "TargetCo COGS"), ("syn_phase", "Synergy Phase-In (%)"),
        ("t_net_opex", "TargetCo Net OpEx (ex-D&A, net of Synergies + Y1 Integration)"),
        ("t_capex", "TargetCo Maintenance CapEx"), ("t_exist_depr", "TargetCo Existing PP&E Depr (Book = Tax)"),
        ("ppa_ppe_depr", "PPA PP&E Step-Up Depr (Book Only, Non-Tax-Deductible)"),
        ("ppa_int_amort", "PPA Intangibles Step-Up Amort (Book Only, Non-Tax-Deductible)"),
    ]:
        ws_acq.cell(row=aq_r[k], column=1, value=lbl)

    en_aq = qref["Acquisition Enabled? (1/0)"]
    for i in range(n):
        col = FORECAST_START_COL + i
        cl = _col(col)
        ws_acq.cell(row=aq_r["t_rev"], column=col, value=(acq.target_revenue[i] if acq.enabled else 0.0)).font = FONT_INPUT
        ws_acq.cell(row=aq_r["t_rev"], column=col).number_format = FMT_NUM
        ws_acq.cell(row=aq_r["t_cogs"], column=col, value=f"={cl}{aq_r['t_rev']}*(1-{qref['Target Standalone Gross Margin (%)']})").number_format = FMT_NUM
        ws_acq.cell(row=aq_r["syn_phase"], column=col, value=(acq.synergy_phase_in[i] if acq.enabled else 0.0)).font = FONT_INPUT
        ws_acq.cell(row=aq_r["syn_phase"], column=col).number_format = FMT_PCT
        integ_term = f"+{qref['Y1 One-Time Cash Integration Cost']}" if i == 0 else ""
        ws_acq.cell(
            row=aq_r["t_net_opex"], column=col,
            value=f"=IF({en_aq}=1,{cl}{aq_r['t_rev']}*{qref['Target Standalone OpEx (% Rev)']}-{qref['Run-Rate Annual Cost Synergies']}*{cl}{aq_r['syn_phase']}{integ_term},0)",
        ).number_format = FMT_NUM
        ws_acq.cell(row=aq_r["t_capex"], column=col, value=f"=IF({en_aq}=1,{cl}{aq_r['t_rev']}*{qref['Target Maintenance CapEx (% Rev)']},0)").number_format = FMT_NUM
        ws_acq.cell(row=aq_r["t_exist_depr"], column=col, value=f"=IF(AND({en_aq}=1,{i + 1}<={qref['Target Existing PP&E Life (Yrs)']}),{qref['Target Opening Book PP&E (= Tax Basis)']}/{qref['Target Existing PP&E Life (Yrs)']},0)").number_format = FMT_NUM
        ws_acq.cell(row=aq_r["ppa_ppe_depr"], column=col, value=f"=IF(AND({en_aq}=1,{i + 1}<={qref['PPA PP&E Step-Up Life (Yrs)']}),{qref['PPA PP&E Fair Value Step-Up (Book Only)']}/{qref['PPA PP&E Step-Up Life (Yrs)']},0)").number_format = FMT_NUM
        ws_acq.cell(row=aq_r["ppa_int_amort"], column=col, value=f"=IF(AND({en_aq}=1,{i + 1}<={qref['PPA Intangibles Step-Up Life (Yrs)']}),{qref['PPA Intangibles Fair Value Step-Up (Book Only)']}/{qref['PPA Intangibles Step-Up Life (Yrs)']},0)").number_format = FMT_NUM

    # =========================================================================
    # 3. Revenue_Segments Sheet (Parent Continuing Segments)
    # =========================================================================
    ws_seg["A1"] = "Bottom-Up Parent Continuing Segment Revenue & COGS"
    ws_seg["A1"].font = FONT_TITLE
    ws_seg.cell(row=3, column=1, value="Line Item")
    ws_seg.cell(row=3, column=2, value=f"FY{spec.base_fiscal_year}A")
    for i, lbl in enumerate(fy_labels):
        ws_seg.cell(row=3, column=FORECAST_START_COL + i, value=lbl)
    _style_header_row(ws_seg, 3, FORECAST_START_COL + n - 1)

    shock_cell_ref = f"{SUMMARY_SHEET}!${INPUT_CELLS['seg0_growth_shock'][0]}${INPUT_CELLS['seg0_growth_shock'][1:]}"
    cur_r = 5
    seg_rev_rows: list[int] = []
    seg_cogs_rows: list[int] = []
    seg0_end_def_row: int | None = None
    def_pct_ref = aref["ASC 606 Seg 1 Deferred Revenue Fraction"]

    for s_idx, seg in enumerate(spec.segments):
        ws_seg.cell(row=cur_r, column=1, value=f"Segment {s_idx + 1}: {seg.name} ({seg.driver_type}, Local Ccy: {seg.local_currency})").font = FONT_SECTION
        ws_seg.cell(row=cur_r, column=1).fill = FILL_SECTION
        cur_r += 1
        has_shock = (s_idx == 0)
        use_wf = (s_idx == 0 and spec.enable_def_rev_waterfall)

        if seg.driver_type == "volume_price":
            r_vol_g, r_dem, r_cap_lim, r_vol_act, r_px_g, r_px, r_rev_loc, r_fx, r_bill = range(cur_r, cur_r + 9)
            for rr, lb in [
                (r_vol_g, "  Demand Volume Growth (%)"), (r_dem, "  Unconstrained Demand Volume (M)"),
                (r_cap_lim, "  Factory Volume Cap (M, 0=unconstrained)"), (r_vol_act, "  Actual Shipped Volume (M)"),
                (r_px_g, "  ASP Growth (%)"), (r_px, f"  ASP ({seg.local_currency}/unit)"),
                (r_rev_loc, f"  Segment {'Billings' if use_wf else 'Revenue'} ({seg.local_currency}M)"), (r_fx, f"  Forward FX ({spec.currency} per {seg.local_currency})"),
                (r_bill, f"  {seg.name} {'Billings' if use_wf else 'Revenue'} ({spec.currency}M)"),
            ]:
                ws_seg.cell(row=rr, column=1, value=lb)
            ws_seg.cell(row=r_dem, column=2, value=seg.base_driver_a).font = FONT_INPUT
            ws_seg.cell(row=r_px, column=2, value=seg.base_driver_b).font = FONT_INPUT
            for i in range(n):
                col = FORECAST_START_COL + i; cl = _col(col); prev_cl = _col(col - 1)
                fx_i = seg.forward_fx_to_rc[i] if seg.forward_fx_to_rc else 1.0
                ws_seg.cell(row=r_vol_g, column=col, value=seg.driver_a_growth[i]).font = FONT_INPUT
                g_expr = f"({cl}{r_vol_g}+{shock_cell_ref})" if has_shock else f"{cl}{r_vol_g}"
                ws_seg.cell(row=r_dem, column=col, value=f"={prev_cl}{r_dem}*(1+{g_expr})")
                cap_i = seg.volume_cap_before_expansion if (seg.volume_cap_before_expansion is not None and seg.expansion_online_year_idx is not None and i < seg.expansion_online_year_idx) else 0.0
                ws_seg.cell(row=r_cap_lim, column=col, value=cap_i).font = FONT_INPUT
                ws_seg.cell(row=r_vol_act, column=col, value=f"=IF({cl}{r_cap_lim}>0,MIN({cl}{r_dem},{cl}{r_cap_lim}),{cl}{r_dem})")
                ws_seg.cell(row=r_px_g, column=col, value=seg.driver_b_growth[i]).font = FONT_INPUT
                ws_seg.cell(row=r_px, column=col, value=f"={prev_cl}{r_px}*(1+{cl}{r_px_g})")
                ws_seg.cell(row=r_rev_loc, column=col, value=f"={cl}{r_vol_act}*{cl}{r_px}/{seg.unit_scale}").number_format = FMT_NUM
                ws_seg.cell(row=r_fx, column=col, value=fx_i).font = FONT_INPUT
                ws_seg.cell(row=r_bill, column=col, value=f"={cl}{r_rev_loc}*{cl}{r_fx}").number_format = FMT_NUM
            cur_r += 9

        elif seg.driver_type == "customer_arpu":
            r_ret, r_adds, r_end_c, r_avg_c, r_arpu_g, r_arpu, r_rev_loc, r_fx, r_bill = range(cur_r, cur_r + 9)
            for rr, lb in [
                (r_ret, "  Retention Rate (%)"), (r_adds, "  Base New Customer Additions (K)"),
                (r_end_c, "  Ending Customers (K)"), (r_avg_c, "  Average Customers (K)"),
                (r_arpu_g, "  ARPU Growth (%)"), (r_arpu, f"  Annual ARPU ({seg.local_currency})"),
                (r_rev_loc, f"  Segment {'Billings' if use_wf else 'Revenue'} ({seg.local_currency}M)"), (r_fx, f"  Forward FX ({spec.currency} per {seg.local_currency})"),
                (r_bill, f"  {seg.name} {'Billings' if use_wf else 'Revenue'} ({spec.currency}M)"),
            ]:
                ws_seg.cell(row=rr, column=1, value=lb)
            ws_seg.cell(row=r_end_c, column=2, value=seg.base_driver_a).font = FONT_INPUT
            ws_seg.cell(row=r_arpu, column=2, value=seg.base_driver_b).font = FONT_INPUT
            for i in range(n):
                col = FORECAST_START_COL + i; cl = _col(col); prev_cl = _col(col - 1)
                fx_i = seg.forward_fx_to_rc[i] if seg.forward_fx_to_rc else 1.0
                ws_seg.cell(row=r_ret, column=col, value=seg.retention_or_util[i]).font = FONT_INPUT
                ws_seg.cell(row=r_adds, column=col, value=seg.driver_a_growth[i]).font = FONT_INPUT
                adds_expr = f"{cl}{r_adds}*(1+{shock_cell_ref})" if has_shock else f"{cl}{r_adds}"
                ws_seg.cell(row=r_end_c, column=col, value=f"={prev_cl}{r_end_c}*{cl}{r_ret}+{adds_expr}")
                ws_seg.cell(row=r_avg_c, column=col, value=f"=0.5*({prev_cl}{r_end_c}+{cl}{r_end_c})")
                ws_seg.cell(row=r_arpu_g, column=col, value=seg.driver_b_growth[i]).font = FONT_INPUT
                ws_seg.cell(row=r_arpu, column=col, value=f"={prev_cl}{r_arpu}*(1+{cl}{r_arpu_g})")
                ws_seg.cell(row=r_rev_loc, column=col, value=f"={cl}{r_avg_c}*{cl}{r_arpu}/{seg.unit_scale}").number_format = FMT_NUM
                ws_seg.cell(row=r_fx, column=col, value=fx_i).font = FONT_INPUT
                ws_seg.cell(row=r_bill, column=col, value=f"={cl}{r_rev_loc}*{cl}{r_fx}").number_format = FMT_NUM
            cur_r += 9

        else:
            r_cap_g, r_cap, r_util, r_rate_g, r_rate, r_rev_loc, r_fx, r_bill = range(cur_r, cur_r + 8)
            for rr, lb in [
                (r_cap_g, "  Capacity Growth (%)"), (r_cap, "  Installed Capacity (M)"), (r_util, "  Utilization (%)"),
                (r_rate_g, "  Rate Growth (%)"), (r_rate, f"  Revenue per Utilized Unit ({seg.local_currency})"),
                (r_rev_loc, f"  Segment {'Billings' if use_wf else 'Revenue'} ({seg.local_currency}M)"), (r_fx, f"  Forward FX ({spec.currency} per {seg.local_currency})"),
                (r_bill, f"  {seg.name} {'Billings' if use_wf else 'Revenue'} ({spec.currency}M)"),
            ]:
                ws_seg.cell(row=rr, column=1, value=lb)
            ws_seg.cell(row=r_cap, column=2, value=seg.base_driver_a).font = FONT_INPUT
            ws_seg.cell(row=r_util, column=2, value=seg.base_utilization).font = FONT_INPUT
            ws_seg.cell(row=r_rate, column=2, value=seg.base_driver_b).font = FONT_INPUT
            for i in range(n):
                col = FORECAST_START_COL + i; cl = _col(col); prev_cl = _col(col - 1)
                fx_i = seg.forward_fx_to_rc[i] if seg.forward_fx_to_rc else 1.0
                ws_seg.cell(row=r_cap_g, column=col, value=seg.driver_a_growth[i]).font = FONT_INPUT
                g_expr = f"({cl}{r_cap_g}+{shock_cell_ref})" if has_shock else f"{cl}{r_cap_g}"
                ws_seg.cell(row=r_cap, column=col, value=f"={prev_cl}{r_cap}*(1+{g_expr})")
                ws_seg.cell(row=r_util, column=col, value=seg.retention_or_util[i]).font = FONT_INPUT
                ws_seg.cell(row=r_rate_g, column=col, value=seg.driver_b_growth[i]).font = FONT_INPUT
                ws_seg.cell(row=r_rate, column=col, value=f"={prev_cl}{r_rate}*(1+{cl}{r_rate_g})")
                ws_seg.cell(row=r_rev_loc, column=col, value=f"={cl}{r_cap}*{cl}{r_util}*{cl}{r_rate}/{seg.unit_scale}").number_format = FMT_NUM
                ws_seg.cell(row=r_fx, column=col, value=fx_i).font = FONT_INPUT
                ws_seg.cell(row=r_bill, column=col, value=f"={cl}{r_rev_loc}*{cl}{r_fx}").number_format = FMT_NUM
            cur_r += 8

        if use_wf:
            r_beg_def, r_rev, r_end_def, r_gm, r_cogs = range(cur_r, cur_r + 5)
            ws_seg.cell(row=r_beg_def, column=1, value="  Beginning Deferred Revenue (ASC 606)")
            ws_seg.cell(row=r_rev, column=1, value=f"  {seg.name} GAAP Revenue ({spec.currency}M)")
            ws_seg.cell(row=r_end_def, column=1, value="  Ending Deferred Revenue (GL 2040)")
            ws_seg.cell(row=r_gm, column=1, value="  Gross Margin (%)")
            ws_seg.cell(row=r_cogs, column=1, value=f"  {seg.name} COGS ({spec.currency}M)")
            ws_seg.cell(row=r_end_def, column=2, value=h0.deferred_rev).font = FONT_INPUT
            for i in range(n):
                col = FORECAST_START_COL + i; cl = _col(col); prev_cl = _col(col - 1)
                ws_seg.cell(row=r_beg_def, column=col, value=f"={prev_cl}{r_end_def}").number_format = FMT_NUM
                ws_seg.cell(row=r_rev, column=col, value=f"={cl}{r_beg_def}+(1-{def_pct_ref})*{cl}{r_bill}").number_format = FMT_NUM
                ws_seg.cell(row=r_end_def, column=col, value=f"={def_pct_ref}*{cl}{r_bill}").number_format = FMT_NUM
                ws_seg.cell(row=r_gm, column=col, value=seg.gross_margin[i]).font = FONT_INPUT
                ws_seg.cell(row=r_cogs, column=col, value=f"={cl}{r_rev}*(1-{cl}{r_gm})").number_format = FMT_NUM
            seg0_end_def_row = r_end_def
            seg_rev_rows.append(r_rev); seg_cogs_rows.append(r_cogs); cur_r += 6
        else:
            r_rev = r_bill
            r_gm, r_cogs = cur_r, cur_r + 1
            ws_seg.cell(row=r_gm, column=1, value="  Gross Margin (%)")
            ws_seg.cell(row=r_cogs, column=1, value=f"  {seg.name} COGS ({spec.currency}M)")
            for i in range(n):
                col = FORECAST_START_COL + i; cl = _col(col)
                ws_seg.cell(row=r_gm, column=col, value=seg.gross_margin[i]).font = FONT_INPUT
                ws_seg.cell(row=r_cogs, column=col, value=f"={cl}{r_rev}*(1-{cl}{r_gm})").number_format = FMT_NUM
            seg_rev_rows.append(r_rev); seg_cogs_rows.append(r_cogs); cur_r += 3

    r_gross_rev, r_elim, r_p_rev, r_gross_cogs, r_p_cogs, r_p_gp = range(cur_r, cur_r + 6)
    for rr, lb in [
        (r_gross_rev, "Gross Parent Segment Revenue"), (r_elim, "Intersegment Eliminations"),
        (r_p_rev, "Parent Continuing Revenue"), (r_gross_cogs, "Gross Parent Segment COGS"),
        (r_p_cogs, "Parent Continuing COGS"), (r_p_gp, "Parent Gross Profit"),
    ]:
        ws_seg.cell(row=rr, column=1, value=lb)

    elim_ref = aref["Intersegment Elimination (%)"]
    for i in range(n):
        col = FORECAST_START_COL + i; cl = _col(col)
        ws_seg.cell(row=r_gross_rev, column=col, value="=" + "+".join(f"{cl}{rr}" for rr in seg_rev_rows)).number_format = FMT_NUM
        ws_seg.cell(row=r_elim, column=col, value=f"={cl}{r_gross_rev}*{elim_ref}").number_format = FMT_NUM
        ws_seg.cell(row=r_p_rev, column=col, value=f"={cl}{r_gross_rev}+{cl}{r_elim}").number_format = FMT_NUM
        ws_seg.cell(row=r_gross_cogs, column=col, value="=" + "+".join(f"{cl}{rc}" for rc in seg_cogs_rows)).number_format = FMT_NUM
        ws_seg.cell(row=r_p_cogs, column=col, value=f"={cl}{r_gross_cogs}+{cl}{r_elim}").number_format = FMT_NUM
        ws_seg.cell(row=r_p_gp, column=col, value=f"={cl}{r_p_rev}-{cl}{r_p_cogs}").number_format = FMT_NUM

    # =========================================================================
    # 4. SubCo_DCF Sheet (Built BEFORE Operating_Model so Ring-Fenced Foreign EBIT/Tax links cleanly!)
    # =========================================================================
    rf_cell = f"{SUMMARY_SHEET}!${INPUT_CELLS['risk_free_rate'][0]}${INPUT_CELLS['risk_free_rate'][1:]}"
    erp_cell = f"{SUMMARY_SHEET}!${INPUT_CELLS['equity_risk_premium'][0]}${INPUT_CELLS['equity_risk_premium'][1:]}"
    crp_ref = aref["Country Risk Premium (CRP)"]
    stub_ref = aref["Stub Fraction (Year 1 Remaining)"]
    my_ref = aref["Mid-Year Convention (1/0)"]
    pgm_my_ref = aref["PGM TV Mid-Year Discounting (1/0)"]
    first_cl = forecast_col_letter(0)
    last_cl = forecast_col_letter(n - 1)

    ws_sub["A1"] = f"Standalone Foreign Subsidiary CAPM + DCF ({sc.name}) -> Intrinsic NCI & Foreign Tax"
    ws_sub["A1"].font = FONT_TITLE

    sub_inputs = [
        ("SubCo Standalone DCF Enabled? (1/0)", 1 if sc.enabled else 0, "0"),
        ("Parent Ownership (%)", sc.parent_ownership_pct, FMT_PCT),
        ("SubCo Standalone OpEx % Rev", sc.subco_opex_pct_rev, FMT_PCT),
        ("SubCo Standalone D&A % Rev", sc.subco_da_pct_rev, FMT_PCT),
        ("SubCo Standalone CapEx % Rev", sc.subco_capex_pct_rev, FMT_PCT),
        ("SubCo Standalone NWC % Rev", sc.subco_nwc_pct_rev, FMT_PCT),
        ("SubCo Valuation-Date Spot FX (RC per Local)", sc.subco_spot_fx_to_rc, FMT_DEC),
        ("SubCo FY0 Base Revenue (Local Ccy)", sc.subco_base_rev_local if sc.subco_base_rev_local > 0 else sc.subco_base_rev, FMT_NUM),
        ("SubCo FY0 Base Revenue", "=0", FMT_NUM),
        ("SubCo Standalone Tax Rate", sc.subco_tax_rate, FMT_PCT),
        ("SubCo Unlevered Beta", sc.subco_unlevered_beta, FMT_DEC),
        ("SubCo Debt Beta", sc.subco_debt_beta, FMT_DEC),
        ("SubCo Target Debt Weight (w_D)", sc.subco_target_wd, FMT_PCT),
        ("SubCo Pre-Tax Cost of Debt", sc.subco_pretax_kd, FMT_PCT),
        ("SubCo Size Premium", sc.subco_size_premium, FMT_PCT),
        ("SubCo Sovereign Default Spread", sc.sov_default_spread, FMT_PCT),
        ("SubCo Equity/Bond Relative Vol", sc.eq_bond_vol_ratio, FMT_DEC),
        ("SubCo Derived Country Risk Premium (CRP)", "=0", FMT_PCT),
        ("SubCo Re-levered Beta", "=0", FMT_DEC),
        ("SubCo Cost of Equity (Ke)", "=0", FMT_PCT),
        ("SubCo Derived Standalone WACC", "=0", FMT_PCT),
        ("SubCo Standalone TGR", sc.subco_tgr, FMT_PCT),
        ("SubCo Ring-Fenced Cash (Local Ccy)", sc.subco_cash_local if sc.subco_cash_local > 0 else sc.subco_cash, FMT_NUM),
        ("SubCo Ring-Fenced Debt (Local Ccy)", sc.subco_debt_local if sc.subco_debt_local > 0 else sc.subco_debt, FMT_NUM),
        ("SubCo Ring-Fenced Cash", "=0", FMT_NUM),
        ("SubCo Ring-Fenced Debt", "=0", FMT_NUM),
    ]
    sref: dict[str, str] = {}
    for idx, (lbl, val, fmt) in enumerate(sub_inputs, start=3):
        ws_sub.cell(row=idx, column=1, value=lbl)
        c = ws_sub.cell(row=idx, column=2, value=val)
        c.font = FONT_FORMULA if (isinstance(val, str) and val.startswith("=")) else FONT_INPUT
        c.number_format = fmt
        sref[lbl] = f"$B${idx}"

    ws_sub[sref["SubCo FY0 Base Revenue"].replace("$", "")] = (
        f"={sref['SubCo FY0 Base Revenue (Local Ccy)']}*{sref['SubCo Valuation-Date Spot FX (RC per Local)']}"
    )
    ws_sub[sref["SubCo Ring-Fenced Cash"].replace("$", "")] = (
        f"={sref['SubCo Ring-Fenced Cash (Local Ccy)']}*{sref['SubCo Valuation-Date Spot FX (RC per Local)']}"
    )
    ws_sub[sref["SubCo Ring-Fenced Debt"].replace("$", "")] = (
        f"={sref['SubCo Ring-Fenced Debt (Local Ccy)']}*{sref['SubCo Valuation-Date Spot FX (RC per Local)']}"
    )
    ws_sub[sref["SubCo Derived Country Risk Premium (CRP)"].replace("$", "")] = (
        f"={sref['SubCo Sovereign Default Spread']}*{sref['SubCo Equity/Bond Relative Vol']}"
    )
    ws_sub[sref["SubCo Re-levered Beta"].replace("$", "")] = (
        f"={sref['SubCo Unlevered Beta']}+({sref['SubCo Unlevered Beta']}-{sref['SubCo Debt Beta']})*(1-{sref['SubCo Standalone Tax Rate']})*({sref['SubCo Target Debt Weight (w_D)']}/(1-{sref['SubCo Target Debt Weight (w_D)']}))"
    )
    ws_sub[sref["SubCo Cost of Equity (Ke)"].replace("$", "")] = f"={rf_cell}+{sref['SubCo Re-levered Beta']}*{erp_cell}+{sref['SubCo Size Premium']}+{sref['SubCo Derived Country Risk Premium (CRP)']}"
    ws_sub[sref["SubCo Derived Standalone WACC"].replace("$", "")] = f"=(1-{sref['SubCo Target Debt Weight (w_D)']})*{sref['SubCo Cost of Equity (Ke)']}+{sref['SubCo Target Debt Weight (w_D)']}*{sref['SubCo Pre-Tax Cost of Debt']}*(1-{sref['SubCo Standalone Tax Rate']})"

    # Link Damodaran Revenue-Weighted Sovereign CRP back to Assumptions for Consolidated WACC
    _set_assump_fml(
        "Consolidated Revenue-Weighted Sovereign CRP",
        f"=IF(SubCo_DCF!{sref['SubCo Standalone DCF Enabled? (1/0)']}=1,"
        f"(SubCo_DCF!{sref['SubCo FY0 Base Revenue']}/{aref['FY0 Adjusted Continuing Revenue']})*SubCo_DCF!{sref['SubCo Derived Country Risk Premium (CRP)']},"
        f"{crp_ref})",
    )

    r_sub_hdr = 3 + len(sub_inputs) + 2
    ws_sub.cell(row=r_sub_hdr, column=1, value="SubCo Standalone Forecast")
    ws_sub.cell(row=r_sub_hdr, column=2, value=f"FY{spec.base_fiscal_year}A")
    for i, lbl in enumerate(fy_labels):
        ws_sub.cell(row=r_sub_hdr, column=FORECAST_START_COL + i, value=lbl)
    _style_header_row(ws_sub, r_sub_hdr, FORECAST_START_COL + n - 1)

    sr = {k: r_sub_hdr + 1 + off for off, k in enumerate([
        "rev", "cogs", "gp", "ebitda", "da", "ebit", "ftax", "nopat", "capex", "nwc", "dnwc", "ufcf", "ufcf_disc", "t_per", "df", "pv"
    ])}
    for k, rr in sr.items():
        ws_sub.cell(row=rr, column=1, value=f"SubCo_{k}")
    ws_sub.cell(row=sr["rev"], column=2, value=f"={sref['SubCo FY0 Base Revenue']}").number_format = FMT_NUM
    ws_sub.cell(row=sr["nwc"], column=2, value=f"=B{sr['rev']}*{sref['SubCo Standalone NWC % Rev']}").number_format = FMT_NUM

    sub_seg_rev_row = seg_rev_rows[sc.segment_index]
    sub_seg_cogs_row = seg_cogs_rows[sc.segment_index]
    sub_wacc_ref = sref["SubCo Derived Standalone WACC"]
    sub_en_abs = f"SubCo_DCF!{sref['SubCo Standalone DCF Enabled? (1/0)']}"

    for i in range(n):
        col = FORECAST_START_COL + i; cl = _col(col); prev_cl = _col(col - 1)
        ws_sub.cell(row=sr["rev"], column=col, value=f"=Revenue_Segments!{cl}{sub_seg_rev_row}").number_format = FMT_NUM
        ws_sub.cell(row=sr["cogs"], column=col, value=f"=Revenue_Segments!{cl}{sub_seg_cogs_row}").number_format = FMT_NUM
        ws_sub.cell(row=sr["gp"], column=col, value=f"={cl}{sr['rev']}-{cl}{sr['cogs']}").number_format = FMT_NUM
        ws_sub.cell(row=sr["ebitda"], column=col, value=f"={cl}{sr['gp']}-{cl}{sr['rev']}*{sref['SubCo Standalone OpEx % Rev']}").number_format = FMT_NUM
        ws_sub.cell(row=sr["da"], column=col, value=f"={cl}{sr['rev']}*{sref['SubCo Standalone D&A % Rev']}").number_format = FMT_NUM
        ws_sub.cell(row=sr["ebit"], column=col, value=f"={cl}{sr['ebitda']}-{cl}{sr['da']}").number_format = FMT_NUM
        ws_sub.cell(row=sr["ftax"], column=col, value=f"=MAX(0,{cl}{sr['ebit']})*{sref['SubCo Standalone Tax Rate']}").number_format = FMT_NUM
        ws_sub.cell(row=sr["nopat"], column=col, value=f"={cl}{sr['ebit']}-{cl}{sr['ftax']}").number_format = FMT_NUM
        ws_sub.cell(row=sr["capex"], column=col, value=f"={cl}{sr['rev']}*{sref['SubCo Standalone CapEx % Rev']}").number_format = FMT_NUM
        ws_sub.cell(row=sr["nwc"], column=col, value=f"={cl}{sr['rev']}*{sref['SubCo Standalone NWC % Rev']}").number_format = FMT_NUM
        ws_sub.cell(row=sr["dnwc"], column=col, value=f"={cl}{sr['nwc']}-{prev_cl}{sr['nwc']}").number_format = FMT_NUM
        ws_sub.cell(row=sr["ufcf"], column=col, value=f"={cl}{sr['nopat']}+{cl}{sr['da']}-{cl}{sr['capex']}-{cl}{sr['dnwc']}").number_format = FMT_NUM
        ws_sub.cell(row=sr["ufcf_disc"], column=col, value=(f"={cl}{sr['ufcf']}*{stub_ref}" if i == 0 else f"={cl}{sr['ufcf']}")).number_format = FMT_NUM
        t_fml = f"=IF({my_ref}=1,{stub_ref}/2,{stub_ref})" if i == 0 else f"=IF({my_ref}=1,{stub_ref}+{i - 1}+0.5,{stub_ref}+{i})"
        ws_sub.cell(row=sr["t_per"], column=col, value=t_fml).number_format = FMT_DEC
        ws_sub.cell(row=sr["df"], column=col, value=f"=1/((1+{sub_wacc_ref})^{cl}{sr['t_per']})").number_format = FMT_DEC
        ws_sub.cell(row=sr["pv"], column=col, value=f"={cl}{sr['ufcf_disc']}*{cl}{sr['df']}").number_format = FMT_NUM

    r_sub_sumpv, r_sub_tv, r_sub_tv_t, r_sub_pvtv, r_sub_ev, r_sub_eq, r_sub_inci, r_nci_bridge = range(sr["pv"] + 2, sr["pv"] + 10)
    ws_sub.cell(row=r_sub_sumpv, column=1, value="SubCo Sum PV UFCF")
    ws_sub.cell(row=r_sub_sumpv, column=2, value=f"=SUM({first_cl}{sr['pv']}:{last_cl}{sr['pv']})").number_format = FMT_NUM
    ws_sub.cell(row=r_sub_tv, column=1, value="SubCo Terminal Value")
    ws_sub.cell(row=r_sub_tv, column=2, value=f"={last_cl}{sr['ufcf']}*(1+{sref['SubCo Standalone TGR']})/({sub_wacc_ref}-{sref['SubCo Standalone TGR']})").number_format = FMT_NUM
    ws_sub.cell(row=r_sub_tv_t, column=1, value="SubCo TV Period")
    ws_sub.cell(row=r_sub_tv_t, column=2, value=f"=IF(AND({my_ref}=1,{pgm_my_ref}=1),{stub_ref}+{n}-1.5,{stub_ref}+{n}-1)").number_format = FMT_DEC
    ws_sub.cell(row=r_sub_pvtv, column=1, value="SubCo PV TV")
    ws_sub.cell(row=r_sub_pvtv, column=2, value=f"=B{r_sub_tv}/((1+{sub_wacc_ref})^B{r_sub_tv_t})").number_format = FMT_NUM
    ws_sub.cell(row=r_sub_ev, column=1, value="SubCo EV")
    ws_sub.cell(row=r_sub_ev, column=2, value=f"=B{r_sub_sumpv}+B{r_sub_pvtv}").number_format = FMT_NUM
    ws_sub.cell(row=r_sub_eq, column=1, value="SubCo Equity")
    ws_sub.cell(row=r_sub_eq, column=2, value=f"=MAX(0,B{r_sub_ev}+{sref['SubCo Ring-Fenced Cash']}-{sref['SubCo Ring-Fenced Debt']})").number_format = FMT_NUM
    ws_sub.cell(row=r_sub_inci, column=1, value="Intrinsic NCI")
    ws_sub.cell(row=r_sub_inci, column=2, value=f"=(1-{sref['Parent Ownership (%)']})*B{r_sub_eq}").number_format = FMT_NUM
    ws_sub.cell(row=r_nci_bridge, column=1, value="NCI in Consolidated Bridge")
    ws_sub.cell(row=r_nci_bridge, column=2, value=f"=IF({sref['SubCo Standalone DCF Enabled? (1/0)']}=1,B{r_sub_inci},{aref['Book Non-Controlling Interest (FY0 BS)']})").number_format = FMT_NUM

    # =========================================================================
    # 5. DA_Waterfall Sheet (Book SL + Non-Deductible PPA Step-Ups + Tax IRS Bonus Depr!)
    # =========================================================================
    ws_da["A1"] = "CapEx, Book D&A (incl. PPA Step-Ups) & Tax Bonus Depreciation Waterfall"
    ws_da["A1"].font = FONT_TITLE
    ws_da.cell(row=3, column=1, value="Line Item")
    for i, lbl in enumerate(fy_labels):
        ws_da.cell(row=3, column=FORECAST_START_COL + i, value=lbl)
    _style_header_row(ws_da, 3, FORECAST_START_COL + n - 1)

    r_da_capex = 5
    r_da_exist = 6
    r_da_t_exist = 7
    r_da_ppa_ppe = 8
    ws_da.cell(row=r_da_capex, column=1, value="Total Consolidated CapEx (Parent Maint + Expansion + Target Maint)").font = FONT_BOLD
    ws_da.cell(row=r_da_exist, column=1, value="Existing Parent Book PP&E Depreciation")
    ws_da.cell(row=r_da_t_exist, column=1, value="TargetCo Existing PP&E Depreciation (Book = Tax)")
    ws_da.cell(row=r_da_ppa_ppe, column=1, value="PPA PP&E Step-Up Depreciation (Book Only)")

    mcap_r = ann_r["Maintenance CapEx % Rev"]
    ecap_r = ann_r["Discrete Expansion CapEx"]
    exist_ppe_ref = aref["Existing Book Net PP&E (FY0 Parent)"]
    exist_life_ref = aref["Existing Book PP&E Remaining Life (Yrs)"]
    new_life_ref = aref["New CapEx Book Useful Life (Yrs)"]
    hy_ref = aref["New CapEx Book Half-Year Convention (1/0)"]
    tx_exist_basis_ref = aref["Existing Tax PP&E Basis (FY0 Parent)"]
    tx_exist_life_ref = aref["Existing Tax PP&E Remaining Life (Yrs)"]
    tx_bonus_ref = aref["Tax First-Year Bonus Depreciation (%)"]
    tx_life_ref = aref["Tax Remaining Basis Useful Life (Yrs)"]

    for i in range(n):
        col = FORECAST_START_COL + i; cl = _col(col)
        ws_da.cell(row=r_da_capex, column=col, value=f"=Revenue_Segments!{cl}{r_p_rev}*Assumptions!{cl}{mcap_r}+Assumptions!{cl}{ecap_r}+Acquisition_PPA!{cl}{aq_r['t_capex']}").number_format = FMT_NUM
        ws_da.cell(row=r_da_exist, column=col, value=f"=IF({i + 1}<={exist_life_ref},{exist_ppe_ref}/{exist_life_ref},0)").number_format = FMT_NUM
        ws_da.cell(row=r_da_t_exist, column=col, value=f"=Acquisition_PPA!{cl}{aq_r['t_exist_depr']}").number_format = FMT_NUM
        ws_da.cell(row=r_da_ppa_ppe, column=col, value=f"=Acquisition_PPA!{cl}{aq_r['ppa_ppe_depr']}").number_format = FMT_NUM

    cohort_start = 10
    ws_da.cell(row=9, column=1, value="New CapEx Book Depreciation Cohorts").font = FONT_SECTION
    for c_idx in range(n):
        rr = cohort_start + c_idx; c_cl = _col(FORECAST_START_COL + c_idx)
        ws_da.cell(row=rr, column=1, value=f"  {fy_labels[c_idx]} Book Cohort")
        for yr in range(n):
            col = FORECAST_START_COL + yr; age = yr - c_idx
            if age < 0:
                ws_da.cell(row=rr, column=col, value=0.0).number_format = FMT_NUM
            elif age == 0:
                ws_da.cell(row=rr, column=col, value=f"=IF({hy_ref}=1,0.5*${c_cl}${r_da_capex}/{new_life_ref},${c_cl}${r_da_capex}/{new_life_ref})").number_format = FMT_NUM
            else:
                ws_da.cell(row=rr, column=col, value=f"=IF({hy_ref}=1,IF({age}<{new_life_ref},${c_cl}${r_da_capex}/{new_life_ref},IF({age}={new_life_ref},0.5*${c_cl}${r_da_capex}/{new_life_ref},0)),IF({age}<{new_life_ref},${c_cl}${r_da_capex}/{new_life_ref},0))").number_format = FMT_NUM

    r_da_new_tot = cohort_start + n
    r_da_ppe_tot = r_da_new_tot + 1
    ws_da.cell(row=r_da_new_tot, column=1, value="Total New CapEx Book Depreciation")
    ws_da.cell(row=r_da_ppe_tot, column=1, value="Total Book PP&E Depreciation (incl. Target & PPA)").font = FONT_BOLD
    for i in range(n):
        col = FORECAST_START_COL + i; cl = _col(col)
        ws_da.cell(row=r_da_new_tot, column=col, value=f"=SUM({cl}{cohort_start}:{cl}{cohort_start + n - 1})").number_format = FMT_NUM
        ws_da.cell(row=r_da_ppe_tot, column=col, value=f"={cl}{r_da_exist}+{cl}{r_da_t_exist}+{cl}{r_da_ppa_ppe}+{cl}{r_da_new_tot}").number_format = FMT_NUM

    int_start = r_da_ppe_tot + 2
    ws_da.cell(row=int_start - 1, column=1, value="Finite-Lived Intangibles Amortization").font = FONT_SECTION
    for t_idx, tr in enumerate(spec.intangible_tranches):
        rr = int_start + t_idx
        ws_da.cell(row=rr, column=1, value=f"  {tr.name} (Book = Tax)")
        ws_da.cell(row=rr, column=2, value=tr.remaining_book_value).font = FONT_INPUT
        for yr in range(n):
            ws_da.cell(row=rr, column=FORECAST_START_COL + yr, value=(f"=$B{rr}/{tr.remaining_years}" if yr < tr.remaining_years else 0.0)).number_format = FMT_NUM

    r_parent_int_tot = int_start + len(spec.intangible_tranches)
    r_ppa_int_amort = r_parent_int_tot + 1
    r_book_int_tot = r_ppa_int_amort + 1
    r_rd_cap = r_book_int_tot + 1
    r_rd_amort = r_rd_cap + 1
    r_rd_tax_ded = r_rd_amort + 1
    r_tot_da = r_rd_tax_ded + 1
    r_da_tot_capex = r_tot_da + 1
    ws_da.cell(row=r_parent_int_tot, column=1, value="Parent Existing Intangibles Amort (Tax-Deductible)")
    ws_da.cell(row=r_parent_int_tot, column=2, value=f"=SUM(B{int_start}:B{r_parent_int_tot - 1})").number_format = FMT_NUM
    ws_da.cell(row=r_ppa_int_amort, column=1, value="PPA Intangibles Step-Up Amort (Book Only)")
    ws_da.cell(row=r_book_int_tot, column=1, value="Total Book Intangibles Amortization (Excl. R&D)").font = FONT_BOLD
    ws_da.cell(row=r_rd_cap, column=1, value="Damodaran Capitalized R&D Spend")
    ws_da.cell(row=r_rd_amort, column=1, value="Damodaran Capitalized R&D Amortization (Book)")
    ws_da.cell(row=r_rd_tax_ded, column=1, value="IRC Sec. 174 5-Yr Mid-Year Tax R&D Amortization")
    ws_da.cell(row=r_tot_da, column=1, value="Total Consolidated Book D&A (incl. OpLease & R&D Amort)").font = FONT_BOLD
    ws_da.cell(row=r_da_tot_capex, column=1, value="Total Consolidated CapEx (incl. OpLease & Capitalized R&D)").font = FONT_BOLD
    opl_depr_ref = aref["Operating Lease Implied Depreciation"]
    en_rd_cap = aref["Enable Damodaran R&D Capitalization (1/0)"]
    en_sec174 = aref["Enable IRC Sec. 174 5-Yr Mid-Year R&D Tax Amort (1/0)"]
    rd_pct_r_da = opex_pct_rows["R&D % of Continuing Rev"]
    rd_hist_dam = rd_hist_all_cells[-spec.rd_amort_life:] if spec.enable_rd_cap else []
    all_rd_refs = list(rd_hist_dam) + [f"{_col(FORECAST_START_COL + k)}{r_rd_cap}" for k in range(n)]
    all_174_refs = list(rd_hist_all_cells) + [f"{_col(FORECAST_START_COL + k)}{r_rd_cap}" for k in range(n)]
    for i in range(n):
        col = FORECAST_START_COL + i; cl = _col(col)
        ws_da.cell(row=r_parent_int_tot, column=col, value=f"=SUM({cl}{int_start}:{cl}{r_parent_int_tot - 1})").number_format = FMT_NUM
        ws_da.cell(row=r_ppa_int_amort, column=col, value=f"=Acquisition_PPA!{cl}{aq_r['ppa_int_amort']}").number_format = FMT_NUM
        ws_da.cell(row=r_book_int_tot, column=col, value=f"={cl}{r_parent_int_tot}+{cl}{r_ppa_int_amort}").number_format = FMT_NUM
        ws_da.cell(row=r_rd_cap, column=col, value=f"=IF({en_rd_cap}=1,Revenue_Segments!{cl}{r_p_rev}*Assumptions!{cl}{rd_pct_r_da},0)").number_format = FMT_NUM
        if spec.enable_rd_cap:
            L_rd = spec.rd_amort_life
            win = "+".join(all_rd_refs[i : i + L_rd])
            ws_da.cell(row=r_rd_amort, column=col, value=f"=IF({en_rd_cap}=1,({win})/{L_rd},0)").number_format = FMT_NUM
        else:
            ws_da.cell(row=r_rd_amort, column=col, value="=0").number_format = FMT_NUM
        if spec.enable_sec174:
            idx_t = 4 + i
            t174_terms = []
            for c_idx in range(idx_t + 1):
                age = idx_t - c_idx
                if age == 0 or age == 5:
                    t174_terms.append(f"0.10*{all_174_refs[c_idx]}")
                elif 1 <= age <= 4:
                    t174_terms.append(f"0.20*{all_174_refs[c_idx]}")
            ws_da.cell(row=r_rd_tax_ded, column=col, value=f"=IF({en_sec174}=1,{'+'.join(t174_terms)},{cl}{r_rd_cap})").number_format = FMT_NUM
        else:
            ws_da.cell(row=r_rd_tax_ded, column=col, value=f"={cl}{r_rd_cap}").number_format = FMT_NUM
        ws_da.cell(row=r_tot_da, column=col, value=f"={cl}{r_da_ppe_tot}+{cl}{r_book_int_tot}+{opl_depr_ref}+{cl}{r_rd_amort}").number_format = FMT_NUM
        ws_da.cell(row=r_da_tot_capex, column=col, value=f"={cl}{r_da_capex}+{opl_depr_ref}+{cl}{r_rd_cap}").number_format = FMT_NUM

    # Tax Depreciation Schedule (Parent Tax Basis + Target Exist + IRS Bonus CapEx + Parent Tax-Deductible Intang + OpLease Depr + Sec. 174 R&D!)
    r_tx_hdr = r_da_tot_capex + 2
    r_tx_exist = r_tx_hdr + 1
    ws_da.cell(row=r_tx_hdr, column=1, value="Tax D&A Schedule (IRS Bonus Depr + Sec. 174 R&D; Excludes Non-Deductible PPA Step-Ups)").font = FONT_SECTION
    ws_da.cell(row=r_tx_exist, column=1, value="Existing Parent Tax PP&E Depr")
    for i in range(n):
        ws_da.cell(row=r_tx_exist, column=FORECAST_START_COL + i, value=f"=IF({i + 1}<={tx_exist_life_ref},{tx_exist_basis_ref}/{tx_exist_life_ref},0)").number_format = FMT_NUM

    tx_cohort_start = r_tx_exist + 1
    for c_idx in range(n):
        rr = tx_cohort_start + c_idx; c_cl = _col(FORECAST_START_COL + c_idx)
        ws_da.cell(row=rr, column=1, value=f"  {fy_labels[c_idx]} Tax Bonus Cohort")
        for yr in range(n):
            col = FORECAST_START_COL + yr; age = yr - c_idx
            if age < 0:
                ws_da.cell(row=rr, column=col, value=0.0).number_format = FMT_NUM
            elif age == 0:
                ws_da.cell(row=rr, column=col, value=f"=${c_cl}${r_da_capex}*({tx_bonus_ref}+0.5*(1-{tx_bonus_ref})/{tx_life_ref})").number_format = FMT_NUM
            else:
                ws_da.cell(row=rr, column=col, value=f"=IF({age}<{tx_life_ref},${c_cl}${r_da_capex}*(1-{tx_bonus_ref})/{tx_life_ref},IF({age}={tx_life_ref},0.5*${c_cl}${r_da_capex}*(1-{tx_bonus_ref})/{tx_life_ref},0))").number_format = FMT_NUM

    r_tx_new_tot = tx_cohort_start + n
    r_tx_tot_da = r_tx_new_tot + 1
    r_bt_diff = r_tx_tot_da + 1
    r_dtl_delta_basis = r_bt_diff + 1
    ws_da.cell(row=r_tx_new_tot, column=1, value="Total New CapEx Tax Depr")
    ws_da.cell(row=r_tx_tot_da, column=1, value="Total Tax-Deductible D&A + Sec. 174 R&D Amort (Excl. PPA Step-Ups)").font = FONT_BOLD
    ws_da.cell(row=r_bt_diff, column=1, value="Net Tax-minus-Book D&A & R&D Timing Difference").font = FONT_BOLD
    ws_da.cell(row=r_dtl_delta_basis, column=1, value="DTL Roll-Forward Basis Delta (PP&E/PPA + Book R&D Asset)")
    for i in range(n):
        col = FORECAST_START_COL + i; cl = _col(col)
        ws_da.cell(row=r_tx_new_tot, column=col, value=f"=SUM({cl}{tx_cohort_start}:{cl}{tx_cohort_start + n - 1})").number_format = FMT_NUM
        ws_da.cell(row=r_tx_tot_da, column=col, value=f"={cl}{r_tx_exist}+{cl}{r_da_t_exist}+{cl}{r_tx_new_tot}+{cl}{r_parent_int_tot}+{opl_depr_ref}+{cl}{r_rd_tax_ded}").number_format = FMT_NUM
        ws_da.cell(row=r_bt_diff, column=col, value=f"={cl}{r_tx_tot_da}-{cl}{r_tot_da}").number_format = FMT_NUM
        ws_da.cell(row=r_dtl_delta_basis, column=col, value=f"=({cl}{r_tx_exist}+{cl}{r_da_t_exist}+{cl}{r_tx_new_tot}+{cl}{r_parent_int_tot}-{cl}{r_da_ppe_tot}-{cl}{r_book_int_tot})+({cl}{r_rd_cap}-{cl}{r_rd_amort})").number_format = FMT_NUM

    # =========================================================================
    # 6. Operating_Model Sheet (Consolidated + Ring-Fenced Domestic vs. Foreign SubCo Tax!)
    # =========================================================================
    ws_op["A1"] = "Consolidated Operating Model & Ring-Fenced Domestic / Foreign Unlevered Taxes"
    ws_op["A1"].font = FONT_TITLE
    ws_op.cell(row=3, column=1, value="Line Item")
    for i, lbl in enumerate(fy_labels):
        ws_op.cell(row=3, column=FORECAST_START_COL + i, value=lbl)
    _style_header_row(ws_op, 3, FORECAST_START_COL + n - 1)

    op_r = {k: 5 + off for off, k in enumerate([
        "p_rev", "t_rev", "rev", "cogs", "gp", "rd", "sm", "ga", "t_opex", "sbc",
        "cov_ebitda", "ebitda", "da", "ebit", "sub_ebit", "dom_ebit", "bt_diff",
        "warr_beg", "warr_prov", "warr_claims", "warr_end", "warr_delta",
        "dom_tb",
        "s382_beg", "s382_used", "s382_end", "p17_beg", "p17_used", "p17_gen", "p17_end",
        "nol_used", "dom_ti", "dom_ctax", "for_ctax", "cash_tax", "nopat"
    ])}
    for k, rr in op_r.items():
        ws_op.cell(row=rr, column=1, value=k)

    en_nol = aref["Enable NOL Carryforward (1/0)"]
    b382, c382, e382 = aref["Sec 382 Beginning NOL"], aref["Sec 382 Annual Cap"], aref["Sec 382 Expiry Year Index (0-based inclusive)"]
    bp17, tcja_cap, rd_cred = aref["Post-2017 Beginning NOL"], aref["TCJA NOL Cap (%)"], aref["Annual R&D Tax Credit"]
    rd_p_row, sm_p_row, ga_p_row = opex_pct_rows["R&D % of Continuing Rev"], opex_pct_rows["S&M % of Continuing Rev"], opex_pct_rows["G&A % of Continuing Rev"]
    sbc_p_row = ann_r["SBC % of Continuing Rev (incl. in OpEx)"]
    en_warr_ref = aref["Enable ASC 460 Warranty Reserve (1/0)"]
    warr0_ref = aref["FY0 Opening Product Warranty Reserve (GL 2080)"]
    warr_prov_ref = aref["Warranty Provision (% Parent Continuing Rev)"]
    warr_claim_ref = aref["Warranty Cash Claims (% Beginning Reserve)"]
    sec162m_ref = aref["IRC Sec. 162(m) Permanent Non-Deductible Exec SBC"]

    ws_op.cell(row=op_r["warr_end"], column=2, value=f"=IF({en_warr_ref}=1,{warr0_ref},0)").number_format = FMT_NUM

    for i in range(n):
        col = FORECAST_START_COL + i; cl = _col(col); prev_cl = _col(col - 1)
        ws_op.cell(row=op_r["p_rev"], column=col, value=f"=Revenue_Segments!{cl}{r_p_rev}").number_format = FMT_NUM
        ws_op.cell(row=op_r["t_rev"], column=col, value=f"=Acquisition_PPA!{cl}{aq_r['t_rev']}").number_format = FMT_NUM
        ws_op.cell(row=op_r["rev"], column=col, value=f"={cl}{op_r['p_rev']}+{cl}{op_r['t_rev']}").number_format = FMT_NUM
        ws_op.cell(row=op_r["cogs"], column=col, value=f"=Revenue_Segments!{cl}{r_p_cogs}+Acquisition_PPA!{cl}{aq_r['t_cogs']}").number_format = FMT_NUM
        ws_op.cell(row=op_r["gp"], column=col, value=f"={cl}{op_r['rev']}-{cl}{op_r['cogs']}").number_format = FMT_NUM
        ws_op.cell(row=op_r["rd"], column=col, value=f"={cl}{op_r['p_rev']}*Assumptions!{cl}{rd_p_row}").number_format = FMT_NUM
        ws_op.cell(row=op_r["sm"], column=col, value=f"={cl}{op_r['p_rev']}*Assumptions!{cl}{sm_p_row}").number_format = FMT_NUM
        ws_op.cell(row=op_r["ga"], column=col, value=f"={cl}{op_r['p_rev']}*Assumptions!{cl}{ga_p_row}").number_format = FMT_NUM
        ws_op.cell(row=op_r["t_opex"], column=col, value=f"=Acquisition_PPA!{cl}{aq_r['t_net_opex']}").number_format = FMT_NUM
        ws_op.cell(row=op_r["sbc"], column=col, value=f"={cl}{op_r['p_rev']}*Assumptions!{cl}{sbc_p_row}").number_format = FMT_NUM
        ws_op.cell(row=op_r["cov_ebitda"], column=col, value=f"={cl}{op_r['gp']}-{cl}{op_r['rd']}-{cl}{op_r['sm']}-{cl}{op_r['ga']}-{cl}{op_r['t_opex']}").number_format = FMT_NUM
        ws_op.cell(row=op_r["ebitda"], column=col, value=f"={cl}{op_r['cov_ebitda']}+IF({en_rd_cap}=1,{cl}{op_r['rd']},0)+IF({aref['Enable Operating Lease Capitalization (1/0)']}=1,{aref['Operating Lease Annual Rent Expense']},0)").number_format = FMT_NUM
        ws_op.cell(row=op_r["da"], column=col, value=f"=DA_Waterfall!{cl}{r_tot_da}").number_format = FMT_NUM
        ws_op.cell(row=op_r["ebit"], column=col, value=f"={cl}{op_r['ebitda']}-{cl}{op_r['da']}").number_format = FMT_NUM
        ws_op.cell(row=op_r["sub_ebit"], column=col, value=f"=IF({sub_en_abs}=1,SubCo_DCF!{cl}{sr['ebit']},0)").number_format = FMT_NUM
        ws_op.cell(row=op_r["dom_ebit"], column=col, value=f"={cl}{op_r['ebit']}-{cl}{op_r['sub_ebit']}").number_format = FMT_NUM
        ws_op.cell(row=op_r["bt_diff"], column=col, value=f"=DA_Waterfall!{cl}{r_bt_diff}").number_format = FMT_NUM
        ws_op.cell(row=op_r["warr_beg"], column=col, value=f"={prev_cl}{op_r['warr_end']}").number_format = FMT_NUM
        ws_op.cell(row=op_r["warr_prov"], column=col, value=f"=IF({en_warr_ref}=1,{cl}{op_r['p_rev']}*{warr_prov_ref},0)").number_format = FMT_NUM
        ws_op.cell(row=op_r["warr_claims"], column=col, value=f"=IF({en_warr_ref}=1,{cl}{op_r['warr_beg']}*{warr_claim_ref},0)").number_format = FMT_NUM
        ws_op.cell(row=op_r["warr_end"], column=col, value=f"={cl}{op_r['warr_beg']}+{cl}{op_r['warr_prov']}-{cl}{op_r['warr_claims']}").number_format = FMT_NUM
        ws_op.cell(row=op_r["warr_delta"], column=col, value=f"={cl}{op_r['warr_end']}-{cl}{op_r['warr_beg']}").number_format = FMT_NUM
        ws_op.cell(row=op_r["dom_tb"], column=col, value=f"={cl}{op_r['dom_ebit']}-{cl}{op_r['bt_diff']}+{cl}{op_r['warr_delta']}+{sec162m_ref}").number_format = FMT_NUM

        dtb = f"{cl}{op_r['dom_tb']}"
        ws_op.cell(row=op_r["s382_beg"], column=col, value=(f"=IF({en_nol}=1,{b382},0)" if i == 0 else f"={prev_cl}{op_r['s382_end']}")).number_format = FMT_NUM
        ws_op.cell(row=op_r["s382_used"], column=col, value=f"=IF(AND({en_nol}=1,{i}<={e382},{dtb}>0),MIN({cl}{op_r['s382_beg']},{c382},{dtb}),0)").number_format = FMT_NUM
        ws_op.cell(row=op_r["s382_end"], column=col, value=f"=IF({i}<{e382},{cl}{op_r['s382_beg']}-{cl}{op_r['s382_used']},0)").number_format = FMT_NUM
        ws_op.cell(row=op_r["p17_beg"], column=col, value=(f"=IF({en_nol}=1,{bp17},0)" if i == 0 else f"={prev_cl}{op_r['p17_end']}")).number_format = FMT_NUM
        ws_op.cell(row=op_r["p17_used"], column=col, value=f"=IF(AND({en_nol}=1,{dtb}>0),MIN({cl}{op_r['p17_beg']},{tcja_cap}*({dtb}-{cl}{op_r['s382_used']})),0)").number_format = FMT_NUM
        ws_op.cell(row=op_r["p17_gen"], column=col, value=f"=IF({en_nol}=1,MAX(0,-{dtb}),0)").number_format = FMT_NUM
        ws_op.cell(row=op_r["p17_end"], column=col, value=f"={cl}{op_r['p17_beg']}-{cl}{op_r['p17_used']}+{cl}{op_r['p17_gen']}").number_format = FMT_NUM

        ws_op.cell(row=op_r["nol_used"], column=col, value=f"={cl}{op_r['s382_used']}+{cl}{op_r['p17_used']}").number_format = FMT_NUM
        ws_op.cell(row=op_r["dom_ti"], column=col, value=f"=MAX(0,{dtb}-{cl}{op_r['nol_used']})").number_format = FMT_NUM
        ws_op.cell(row=op_r["dom_ctax"], column=col, value=f"=IF({dtb}>0,MAX(0,{cl}{op_r['dom_ti']}*{tax_ref}-{rd_cred}),0)").number_format = FMT_NUM
        ws_op.cell(row=op_r["for_ctax"], column=col, value=f"=IF({sub_en_abs}=1,SubCo_DCF!{cl}{sr['ftax']},0)").number_format = FMT_NUM
        ws_op.cell(row=op_r["cash_tax"], column=col, value=f"={cl}{op_r['dom_ctax']}+{cl}{op_r['for_ctax']}").number_format = FMT_NUM
        ws_op.cell(row=op_r["nopat"], column=col, value=f"={cl}{op_r['ebit']}-{cl}{op_r['cash_tax']}").number_format = FMT_NUM

    # =========================================================================
    # 7. NWC_Schedule Sheet (Jan 1 Pro Forma Post-Acquisition Opening NWC!)
    # =========================================================================
    ws_nwc["A1"] = "Consolidated Operating Net Working Capital (Jan 1 Pro Forma Opening Anchor)"
    ws_nwc["A1"].font = FONT_TITLE
    ws_nwc.cell(row=3, column=1, value="Line Item")
    ws_nwc.cell(row=3, column=2, value="Jan1_PF_Open")
    for i, lbl in enumerate(fy_labels):
        ws_nwc.cell(row=3, column=FORECAST_START_COL + i, value=lbl)
    _style_header_row(ws_nwc, 3, FORECAST_START_COL + n - 1)

    nwc_r = {"ar": 5, "inv": 6, "oca": 7, "tot_ca": 8, "ap": 10, "acc": 11, "def": 12, "warr": 13, "tot_cl": 14, "nwc": 16, "dnwc": 17}
    for k, lbl in [
        ("ar", "Accounts Receivable"), ("inv", "Inventory"), ("oca", "Other Current Operating Assets"), ("tot_ca", "Total Operating CA"),
        ("ap", "Accounts Payable"), ("acc", "Accrued Operating Liabilities"), ("def", "Deferred Revenue"), ("warr", "Product Warranty Reserve (ASC 460)"),
        ("tot_cl", "Total Operating CL"), ("nwc", "Operating NWC"), ("dnwc", "Change in NWC"),
    ]:
        ws_nwc.cell(row=nwc_r[k], column=1, value=lbl)
    ws_nwc.cell(row=nwc_r["ar"], column=2, value=f"={aref['FY0 Parent AR']}+IF({en_aq}=1,{qref['Target Opening AR']},0)").number_format = FMT_NUM
    ws_nwc.cell(row=nwc_r["inv"], column=2, value=f"={aref['FY0 Parent Inventory (FIFO Normalized)']}+IF({en_aq}=1,{qref['Target Opening Inventory']},0)").number_format = FMT_NUM
    ws_nwc.cell(row=nwc_r["oca"], column=2, value=h0.other_ca).font = FONT_INPUT
    ws_nwc.cell(row=nwc_r["tot_ca"], column=2, value=f"=SUM(B{nwc_r['ar']}:B{nwc_r['oca']})").number_format = FMT_NUM
    ws_nwc.cell(row=nwc_r["ap"], column=2, value=f"={aref['FY0 Parent AP']}+IF({en_aq}=1,{qref['Target Opening AP']},0)").number_format = FMT_NUM
    ws_nwc.cell(row=nwc_r["acc"], column=2, value=h0.accrued_liab).font = FONT_INPUT
    ws_nwc.cell(row=nwc_r["def"], column=2, value=h0.deferred_rev).font = FONT_INPUT
    ws_nwc.cell(row=nwc_r["warr"], column=2, value=f"=Operating_Model!B{op_r['warr_end']}").number_format = FMT_NUM
    ws_nwc.cell(row=nwc_r["tot_cl"], column=2, value=f"=SUM(B{nwc_r['ap']}:B{nwc_r['warr']})").number_format = FMT_NUM
    ws_nwc.cell(row=nwc_r["nwc"], column=2, value=f"=B{nwc_r['tot_ca']}-B{nwc_r['tot_cl']}").number_format = FMT_NUM

    for i in range(n):
        col = FORECAST_START_COL + i; cl = _col(col); prev_cl = _col(col - 1)
        ws_nwc.cell(row=nwc_r["ar"], column=col, value=f"=Operating_Model!{cl}{op_r['rev']}*Assumptions!{cl}{wc_days_r['DSO']}/365").number_format = FMT_NUM
        ws_nwc.cell(row=nwc_r["inv"], column=col, value=f"=Operating_Model!{cl}{op_r['cogs']}*Assumptions!{cl}{wc_days_r['DIO']}/365").number_format = FMT_NUM
        ws_nwc.cell(row=nwc_r["oca"], column=col, value=f"=Operating_Model!{cl}{op_r['rev']}*Assumptions!{cl}{ann_r['Other Current Operating Assets % Rev']}").number_format = FMT_NUM
        ws_nwc.cell(row=nwc_r["tot_ca"], column=col, value=f"=SUM({cl}{nwc_r['ar']}:{cl}{nwc_r['oca']})").number_format = FMT_NUM
        ws_nwc.cell(row=nwc_r["ap"], column=col, value=f"=Operating_Model!{cl}{op_r['cogs']}*Assumptions!{cl}{wc_days_r['DPO']}/365").number_format = FMT_NUM
        ws_nwc.cell(row=nwc_r["acc"], column=col, value=f"=Operating_Model!{cl}{op_r['rev']}*Assumptions!{cl}{ann_r['Accrued Operating Liabilities % Rev']}").number_format = FMT_NUM
        if spec.enable_def_rev_waterfall and seg0_end_def_row is not None:
            ws_nwc.cell(row=nwc_r["def"], column=col, value=f"=Revenue_Segments!{cl}{seg0_end_def_row}").number_format = FMT_NUM
        else:
            ws_nwc.cell(row=nwc_r["def"], column=col, value=f"=Operating_Model!{cl}{op_r['rev']}*Assumptions!{cl}{ann_r['Deferred Revenue % Rev']}").number_format = FMT_NUM
        ws_nwc.cell(row=nwc_r["warr"], column=col, value=f"=Operating_Model!{cl}{op_r['warr_end']}").number_format = FMT_NUM
        ws_nwc.cell(row=nwc_r["tot_cl"], column=col, value=f"=SUM({cl}{nwc_r['ap']}:{cl}{nwc_r['warr']})").number_format = FMT_NUM
        ws_nwc.cell(row=nwc_r["nwc"], column=col, value=f"={cl}{nwc_r['tot_ca']}-{cl}{nwc_r['tot_cl']}").number_format = FMT_NUM
        ws_nwc.cell(row=nwc_r["dnwc"], column=col, value=f"={cl}{nwc_r['nwc']}-{prev_cl}{nwc_r['nwc']}").number_format = FMT_NUM

    # =========================================================================
    # 8. Market_Betas Sheet (157 Split-Adjusted Weekly Prices -> SLOPE + Blume)
    # =========================================================================
    ws_mkt["A1"] = "3-Year Split-Adjusted Weekly Peer Prices -> OLS SLOPE & Blume Beta"
    ws_mkt["A2"] = "Raw OLS Beta"; ws_mkt["A3"] = "Blume Adjusted Beta"
    ws_mkt["A4"] = "Date"; ws_mkt["B4"] = "MKT_IDX Price"; ws_mkt["C4"] = "MKT_IDX Ret"
    dates, mkt_px = panel["dates"], panel["mkt_prices"]
    n_wk = len(dates)
    r_px_start, r_px_end = 5, 5 + n_wk - 1
    for idx_w in range(n_wk):
        rr = r_px_start + idx_w
        ws_mkt.cell(row=rr, column=1, value=dates[idx_w])
        ws_mkt.cell(row=rr, column=2, value=mkt_px[idx_w])
        if idx_w > 0:
            ws_mkt.cell(row=rr, column=3, value=f"=B{rr}/B{rr - 1}-1")

    peer_blume_refs: dict[str, str] = {}
    for j, p in enumerate(spec.peers):
        c_px, c_ret = 4 + 2 * j, 5 + 2 * j
        cl_px, cl_ret = _col(c_px), _col(c_ret)
        ws_mkt.cell(row=4, column=c_px, value=f"{p.ticker} Adj Px")
        ws_mkt.cell(row=4, column=c_ret, value=f"{p.ticker} Ret")
        adj_series = panel["adj_prices"][p.ticker]
        for idx_w in range(n_wk):
            rr = r_px_start + idx_w
            ws_mkt.cell(row=rr, column=c_px, value=adj_series[idx_w])
            if idx_w > 0:
                ws_mkt.cell(row=rr, column=c_ret, value=f"={cl_px}{rr}/{cl_px}{rr - 1}-1")
        ws_mkt.cell(row=2, column=c_ret, value=f"=SLOPE({cl_ret}{r_px_start + 1}:{cl_ret}{r_px_end},$C${r_px_start + 1}:$C${r_px_end})").number_format = FMT_DEC
        ws_mkt.cell(row=3, column=c_ret, value=f"=(2/3)*{cl_ret}2+(1/3)").number_format = FMT_DEC
        peer_blume_refs[p.ticker] = f"Market_Betas!{cl_ret}3"

    # =========================================================================
    # 9. WACC_Schedule Sheet (Incl. Acquisition PIK Mezzanine Note YTM!)
    # =========================================================================
    ws_wacc["A1"] = "Peer Beta Unlevering, Bond Semi-Annual YTM (incl. PIK Note) & Annual WACC"
    ws_wacc["A1"].font = FONT_TITLE
    headers_p = [
        "Ticker", "Peer Name", "Status", "Debt Ccy", "FX to USD", "Blume Levered Beta",
        "Debt (Local M)", "MCap (USD B)", "Tax Rate", "Debt (USD M)", "MCap (USD M)", "D/E",
        "Pure-Play Cash-Adj Unlev Beta (Active)", "Total Cash (Local M)", "Unrestr. Cash (USD M)", "Restr. Cash (Local M)",
    ]
    for ci, h in enumerate(headers_p, start=1):
        ws_wacc.cell(row=4, column=ci, value=h)
    _style_header_row(ws_wacc, 4, len(headers_p))

    bd_ref = aref["Debt Beta (beta_D)"]
    p_start = 5
    for idx_p, p in enumerate(spec.peers):
        rr = p_start + idx_p
        ws_wacc.cell(row=rr, column=1, value=p.ticker)
        ws_wacc.cell(row=rr, column=2, value=p.name)
        ws_wacc.cell(row=rr, column=3, value=p.status)
        ws_wacc.cell(row=rr, column=4, value=p.reporting_currency)
        ws_wacc.cell(row=rr, column=5, value=p.fx_to_usd).font = FONT_INPUT
        ws_wacc.cell(row=rr, column=6, value=f"={peer_blume_refs[p.ticker]}").number_format = FMT_DEC
        ws_wacc.cell(row=rr, column=7, value=p.total_debt_local_m).font = FONT_INPUT
        ws_wacc.cell(row=rr, column=8, value=p.market_cap_usd_b).font = FONT_INPUT
        ws_wacc.cell(row=rr, column=9, value=p.tax_rate).font = FONT_INPUT
        ws_wacc.cell(row=rr, column=10, value=f"=G{rr}*E{rr}").number_format = FMT_NUM
        ws_wacc.cell(row=rr, column=11, value=f"=H{rr}*1000").number_format = FMT_NUM
        ws_wacc.cell(row=rr, column=12, value=f"=J{rr}/K{rr}").number_format = FMT_DEC
        ws_wacc.cell(row=rr, column=14, value=p.cash_local_m).font = FONT_INPUT
        ws_wacc.cell(row=rr, column=16, value=p.restricted_cash_local_m).font = FONT_INPUT
        ws_wacc.cell(row=rr, column=15, value=f"=MAX(0,N{rr}-P{rr})*E{rr}").number_format = FMT_NUM
        ws_wacc.cell(row=rr, column=13, value=f'=IF(C{rr}="Active",((F{rr}+{bd_ref}*(1-I{rr})*L{rr})/(1+(1-I{rr})*L{rr}))/(1-O{rr}/(J{rr}+K{rr})),"")').number_format = FMT_DEC
    p_end = p_start + len(spec.peers) - 1

    d_hdr = p_end + 3
    headers_d = [
        "Debt Tranche", "BS/Open Principal", "Unamort Costs", "Subseq Repaid", "Pro Forma Principal",
        "Rate Type", "SOFR", "Stated Coupon/Mid", "Market Px (% Par)", "Yrs to Mat", "Market YTW (WACC)", "MV Weighted Product", "Valuation-Date MV"
    ]
    for ci, h in enumerate(headers_d, start=1):
        ws_wacc.cell(row=d_hdr, column=ci, value=h)
    _style_header_row(ws_wacc, d_hdr, len(headers_d))

    d_start = d_hdr + 1
    n_debt_rows = len(spec.debt_tranches) + (1 if acq.enabled else 0)
    d_end = d_start + n_debt_rows - 1
    d_parent_end = d_start + len(spec.debt_tranches) - 1

    pf_lev_expr = f"(SUM($E${d_start}:$E${d_end})/{aref['FY0 GAAP Covenant Adjusted EBITDA']})"
    grid_spread_pf = (
        f"IF({pf_lev_expr}>{aref['TLB Grid High Leverage Cutoff']},{aref['TLB Spread - High Leverage']},"
        f"IF({pf_lev_expr}>{aref['TLB Grid Low Leverage Cutoff']},{aref['TLB Spread - Mid Leverage']},{aref['TLB Spread - Low Leverage']}))"
    )

    for idx_d, dt in enumerate(spec.debt_tranches):
        rr = d_start + idx_d
        repaid_fml = f"={aref['Subsequent Event: Debt Repaid at Par']}" if (spec.subseq_debt_repaid_tranche_idx == idx_d and spec.subseq_debt_repaid_amount > 0) else 0.0
        ws_wacc.cell(row=rr, column=1, value=dt.name)
        ws_wacc.cell(row=rr, column=2, value=dt.principal).font = FONT_INPUT
        ws_wacc.cell(row=rr, column=3, value=dt.unamortized_discount_or_cost).font = FONT_INPUT
        ws_wacc.cell(row=rr, column=4, value=repaid_fml).number_format = FMT_NUM
        ws_wacc.cell(row=rr, column=5, value=f"=B{rr}-D{rr}").number_format = FMT_NUM
        ws_wacc.cell(row=rr, column=6, value=dt.rate_type)
        ws_wacc.cell(row=rr, column=7, value=dt.benchmark_rate).font = FONT_INPUT
        ws_wacc.cell(row=rr, column=8, value=dt.coupon_or_spread).font = FONT_INPUT
        ws_wacc.cell(row=rr, column=9, value=dt.market_price_pct_par).font = FONT_INPUT
        ws_wacc.cell(row=rr, column=10, value=dt.years_to_maturity).font = FONT_INPUT
        if dt.rate_type == "floating":
            ytw_fml = f"=G{rr}+{grid_spread_pf}"
            mv_fml = f"=E{rr}"
        elif dt.call_schedule:
            ytc_terms = [f"2*RATE(2*{yc},H{rr}*50,-I{rr},{cp})" for yc, cp in dt.call_schedule]
            ytw_fml = f"=MIN(2*RATE(2*J{rr},H{rr}*50,-I{rr},100),{','.join(ytc_terms)})"
            mv_fml = f"=E{rr}*I{rr}/100"
        else:
            ytw_fml = f"=2*RATE(2*J{rr},H{rr}*50,-I{rr},100)"
            mv_fml = f"=E{rr}*I{rr}/100"
        ws_wacc.cell(row=rr, column=11, value=ytw_fml).number_format = FMT_PCT
        ws_wacc.cell(row=rr, column=13, value=mv_fml).number_format = FMT_NUM
        ws_wacc.cell(row=rr, column=12, value=f"=M{rr}*K{rr}").number_format = FMT_NUM

    if acq.enabled:
        rr = d_end
        ws_wacc.cell(row=rr, column=1, value="Acquisition Senior Subordinated PIK Mezzanine Note")
        ws_wacc.cell(row=rr, column=2, value=f"={qref['New PIK Mezzanine Debt Issued']}").number_format = FMT_NUM
        ws_wacc.cell(row=rr, column=3, value=0.0).number_format = FMT_NUM
        ws_wacc.cell(row=rr, column=4, value=0.0).number_format = FMT_NUM
        ws_wacc.cell(row=rr, column=5, value=f"=B{rr}-D{rr}").number_format = FMT_NUM
        ws_wacc.cell(row=rr, column=6, value="fixed_pik")
        ws_wacc.cell(row=rr, column=7, value=0.0)
        ws_wacc.cell(row=rr, column=8, value=f"={qref['PIK Cash Coupon (%)']}+{qref['PIK Accrual Rate (%)']}").number_format = FMT_PCT
        ws_wacc.cell(row=rr, column=9, value=f"={qref['PIK Market Price (% Par)']}").number_format = FMT_DEC
        ws_wacc.cell(row=rr, column=10, value=f"={qref['PIK Remaining Maturity (Yrs)']}").number_format = FMT_NUM
        if acq.pik_call_schedule:
            pik_ytc_terms = [f"2*RATE(2*{yc},H{rr}*50,-I{rr},{cp})" for yc, cp in acq.pik_call_schedule]
            pik_ytw_fml = f"=MIN(2*RATE(2*J{rr},H{rr}*50,-I{rr},100),{','.join(pik_ytc_terms)})"
        else:
            pik_ytw_fml = f"=2*RATE(2*J{rr},H{rr}*50,-I{rr},100)"
        ws_wacc.cell(row=rr, column=11, value=pik_ytw_fml).number_format = FMT_PCT
        ws_wacc.cell(row=rr, column=13, value=f"=E{rr}*I{rr}/100").number_format = FMT_NUM
        ws_wacc.cell(row=rr, column=12, value=f"=M{rr}*K{rr}").number_format = FMT_NUM

    ws_r = d_end + 3
    r_med_bu, r_pre_kd, r_aft_kd = ws_r, ws_r + 1, ws_r + 2
    ws_wacc.cell(row=r_med_bu, column=1, value="Peer Median Unlevered Beta")
    ws_wacc.cell(row=r_med_bu, column=2, value=f"=MEDIAN(M{p_start}:M{p_end})").number_format = FMT_DEC
    en_opl = aref["Enable Operating Lease Capitalization (1/0)"]
    opl_pv = aref["Operating Lease PV Liability"]
    opl_ibr = aref["Operating Lease IBR"]
    fl_pv = aref["Finance Lease Liabilities (PV)"]
    fl_ibr = aref["Finance Lease IBR"]
    ws_wacc.cell(row=r_pre_kd, column=1, value="Pre-Tax Cost of Debt (Market-Value YTW Weighted incl. Fin & Op Leases)")
    ws_wacc.cell(row=r_pre_kd, column=2, value=f"=(SUM(L{d_start}:L{d_end})+{fl_pv}*{fl_ibr}+IF({en_opl}=1,{opl_pv}*{opl_ibr},0))/(SUM(M{d_start}:M{d_end})+{fl_pv}+IF({en_opl}=1,{opl_pv},0))").number_format = FMT_PCT
    ws_wacc.cell(row=r_aft_kd, column=1, value="After-Tax Cost of Debt")
    ws_wacc.cell(row=r_aft_kd, column=2, value=f"=B{r_pre_kd}*(1-{tax_ref})").number_format = FMT_PCT

    r_aw_hdr = r_aft_kd + 2
    r_aw_wd, r_aw_de, r_aw_bl, r_aw_ke, r_aw_wacc = range(r_aw_hdr + 1, r_aw_hdr + 6)
    ws_wacc.cell(row=r_aw_hdr, column=1, value="Annual Time-Varying WACC Curve")
    for i, lbl in enumerate(fy_labels):
        ws_wacc.cell(row=r_aw_hdr, column=FORECAST_START_COL + i, value=lbl)
    _style_header_row(ws_wacc, r_aw_hdr, FORECAST_START_COL + n - 1)

    sp_ref = aref["Size Premium (SP)"]
    consol_crp_ref = aref["Consolidated Revenue-Weighted Sovereign CRP"]
    wd_ann_r = ann_r["Target Debt Weight (w_D)"]
    for rr, lb in [(r_aw_wd, "w_D"), (r_aw_de, "D/E"), (r_aw_bl, "Re-levered Beta"), (r_aw_ke, "Ke"), (r_aw_wacc, "Annual WACC")]:
        ws_wacc.cell(row=rr, column=1, value=lb)
    for i in range(n):
        col = FORECAST_START_COL + i; cl = _col(col)
        ws_wacc.cell(row=r_aw_wd, column=col, value=f"=Assumptions!{cl}{wd_ann_r}").number_format = FMT_PCT
        ws_wacc.cell(row=r_aw_de, column=col, value=f"={cl}{r_aw_wd}/(1-{cl}{r_aw_wd})").number_format = FMT_DEC
        ws_wacc.cell(row=r_aw_bl, column=col, value=f"=$B${r_med_bu}+($B${r_med_bu}-{bd_ref})*(1-{tax_ref})*{cl}{r_aw_de}").number_format = FMT_DEC
        ws_wacc.cell(row=r_aw_ke, column=col, value=f"={rf_cell}+{cl}{r_aw_bl}*{erp_cell}+{sp_ref}+{consol_crp_ref}").number_format = FMT_PCT
        ws_wacc.cell(row=r_aw_wacc, column=col, value=f"=(1-{cl}{r_aw_wd})*{cl}{r_aw_ke}+{cl}{r_aw_wd}*$B${r_aft_kd}").number_format = FMT_PCT

    r_eoy_df = r_aw_wacc + 2
    ws_wacc.cell(row=r_eoy_df, column=1, value="EOY Cumulative DF")
    for i in range(n):
        col = FORECAST_START_COL + i; cl = _col(col); prev_cl = _col(col - 1)
        ws_wacc.cell(row=r_eoy_df, column=col, value=(f"=1/((1+{cl}{r_aw_wacc})^{stub_ref})" if i == 0 else f"={prev_cl}{r_eoy_df}/(1+{cl}{r_aw_wacc})")).number_format = FMT_DEC

    # =========================================================================
    # 10. ThreeStmt_Schedules Sheet (Jan 1 PF Opening + PIK + IRC 163(j) + Ring-Fenced Foreign Tax!)
    # =========================================================================
    ws_3s["A1"] = "Integrated 3-Statement Schedules (Jan 1 PF Post-Acq BS, PIK, IRC 163(j), DTA/DTL)"
    ws_3s["A1"].font = FONT_TITLE
    ws_3s.cell(row=3, column=1, value="Line Item")
    ws_3s.cell(row=3, column=2, value="Jan1_PF_Open")
    for i, lbl in enumerate(fy_labels):
        ws_3s.cell(row=3, column=FORECAST_START_COL + i, value=lbl)
    _style_header_row(ws_3s, 3, FORECAST_START_COL + n - 1)

    t3 = {k: 5 + off for off, k in enumerate([
        "beg_lev", "tlb_rate", "ebit", "cash_int", "pik_int", "nc_amort", "int_inc", "ebt",
        "dom_ebit", "dom_ebt", "dom_tax_ebit", "net_int_exp", "cap_163j",
        "s163j_beg", "s163j_new", "s163j_used", "s163j_end",
        "dom_lev_tb", "l382_beg", "l382_used", "l382_end", "lp17_beg", "lp17_used", "lp17_gen", "lp17_end",
        "tax_rd_beg", "tax_rd_end",
        "dom_lev_ctax", "for_ctax", "lev_ctax", "dta_beg", "dta_end", "dtl_beg", "dtl_end", "def_tax", "ni",
        "cfo", "cfi", "mand_amort", "divs", "pre_sweep", "rev_draw", "avail_ex", "rev_repay", "tlb_sweep", "cff", "d_cash",
        "tlb_beg", "tlb_end", "other_debt", "pik_beg", "pik_end", "unamort_beg", "unamort_end", "debt_carr", "rev_beg", "rev_end",
        "end_cash", "end_ppe", "end_int", "end_gw", "tot_assets", "tot_liab", "end_apic", "end_re", "tot_eq", "tot_le", "bal_chk",
    ])}
    for k, rr in t3.items():
        ws_3s.cell(row=rr, column=1, value=k)

    # Column B: Jan 1, 2026 Pro Forma Post-Acquisition Opening Balance Sheet!
    ws_3s.cell(row=t3["s163j_end"], column=2, value=0.0).number_format = FMT_NUM
    ws_3s.cell(row=t3["l382_end"], column=2, value=f"=IF({en_nol}=1,{b382},0)").number_format = FMT_NUM
    ws_3s.cell(row=t3["lp17_end"], column=2, value=f"=IF({en_nol}=1,{bp17},0)").number_format = FMT_NUM
    ws_3s.cell(row=t3["tax_rd_end"], column=2, value=f"={aref['FY0 Opening Sec. 174 Unamortized Tax R&D Basis']}").number_format = FMT_NUM
    ws_3s.cell(row=t3["dta_end"], column=2, value=f"=(B{t3['l382_end']}+B{t3['lp17_end']}+B{t3['s163j_end']}+B{t3['tax_rd_end']}+Operating_Model!B{op_r['warr_end']})*{tax_ref}").number_format = FMT_NUM
    lifo_fy0_ref = aref["FY0 LIFO Reserve (End of FY0)"]
    ra0_ref = aref["FY0 Opening Damodaran Research Asset (RA_0)"]
    fl_int_ref = aref["Finance Lease Annual Cash Interest"]
    ws_3s.cell(row=t3["dtl_end"], column=2, value=f"=({exist_ppe_ref}-{tx_exist_basis_ref})*{tax_ref}+{qref['ASC 805 Acquisition DTL Created']}+({lifo_fy0_ref}+{ra0_ref})*{tax_ref}").number_format = FMT_NUM
    ws_3s.cell(row=t3["tlb_end"], column=2, value=f"=WACC_Schedule!B{d_start}").number_format = FMT_NUM
    ws_3s.cell(row=t3["other_debt"], column=2, value=f"=SUM(WACC_Schedule!B{d_start + 1}:B{d_parent_end})").number_format = FMT_NUM
    ws_3s.cell(row=t3["pik_end"], column=2, value=f"=IF({en_aq}=1,{qref['New PIK Mezzanine Debt Issued']},0)").number_format = FMT_NUM
    ws_3s.cell(row=t3["unamort_end"], column=2, value=f"=SUM(WACC_Schedule!C{d_start}:C{d_parent_end})").number_format = FMT_NUM
    ws_3s.cell(row=t3["debt_carr"], column=2, value=f"=B{t3['tlb_end']}+B{t3['other_debt']}+B{t3['pik_end']}-B{t3['unamort_end']}").number_format = FMT_NUM
    ws_3s.cell(row=t3["rev_end"], column=2, value=0.0).number_format = FMT_NUM
    ws_3s.cell(row=t3["end_cash"], column=2, value=f"={aref['BS Unrestricted Cash (FY0 Parent)']}-IF({en_aq}=1,{qref['Cash Consideration Paid']},0)").number_format = FMT_NUM
    ws_3s.cell(row=t3["end_ppe"], column=2, value=f"={exist_ppe_ref}+IF({en_aq}=1,{qref['Target Opening Book PP&E (= Tax Basis)']}+{qref['PPA PP&E Fair Value Step-Up (Book Only)']},0)").number_format = FMT_NUM
    ws_3s.cell(row=t3["end_int"], column=2, value=f"=DA_Waterfall!B{r_parent_int_tot}+IF({en_aq}=1,{qref['PPA Intangibles Fair Value Step-Up (Book Only)']},0)+{ra0_ref}").number_format = FMT_NUM
    ws_3s.cell(row=t3["end_gw"], column=2, value=f"={aref['Goodwill (FY0 Parent)']}+{qref['ASC 805 Goodwill Created']}").number_format = FMT_NUM
    ws_3s.cell(row=t3["end_apic"], column=2, value=f"={aref['FY0 Parent Common Stock & APIC']}+IF({en_aq}=1,{qref['Parent Equity Consideration Issued']},0)").number_format = FMT_NUM
    ws_3s.cell(row=t3["end_re"], column=2, value=f"={aref['FY0 Parent Retained Earnings']}+({lifo_fy0_ref}+{ra0_ref})*(1-{tax_ref})").number_format = FMT_NUM

    pretax_pen_expr = f"MAX(0,{aref['Pension PBO (Pre-Tax)']}-{aref['Pension Plan Assets (Pre-Tax)']})"
    opl_pv_expr = f"IF({en_opl}=1,{opl_pv},0)"
    ws_3s.cell(row=t3["tot_assets"], column=2, value=f"=B{t3['end_cash']}+{aref['BS Restricted Cash']}+{aref['BS Short-Term Investments']}+NWC_Schedule!B{nwc_r['tot_ca']}+B{t3['end_ppe']}+B{t3['end_int']}+B{t3['end_gw']}+{aref['Equity-Method Associates']}+B{t3['dta_end']}+{opl_pv_expr}").number_format = FMT_NUM
    ws_3s.cell(row=t3["tot_liab"], column=2, value=f"=NWC_Schedule!B{nwc_r['tot_cl']}+B{t3['rev_end']}+B{t3['debt_carr']}+B{t3['dtl_end']}+{aref['Finance Lease Liabilities (PV)']}+{opl_pv_expr}+{pretax_pen_expr}").number_format = FMT_NUM
    ws_3s.cell(row=t3["tot_eq"], column=2, value=f"=B{t3['end_apic']}+B{t3['end_re']}+{aref['Preferred Stock Liquidation Pref']}+{aref['Book Non-Controlling Interest (FY0 BS)']}").number_format = FMT_NUM
    ws_3s.cell(row=t3["tot_le"], column=2, value=f"=B{t3['tot_liab']}+B{t3['tot_eq']}").number_format = FMT_NUM
    ws_3s.cell(row=t3["bal_chk"], column=2, value=f"=B{t3['tot_assets']}-B{t3['tot_le']}").number_format = FMT_NUM

    conv_int_expr = "+".join(f"(WACC_Schedule!$B${d_start + k}*WACC_Schedule!$H${d_start + k})" for k in range(2, len(spec.debt_tranches)))
    sun_p_ref = f"WACC_Schedule!$B${d_start + 1}"
    sun_c_ref = f"WACC_Schedule!$H${d_start + 1}"
    sun_cut_ref = aref["SUN Step-Up Leverage Cutoff"]
    sun_bps_ref = aref["SUN Step-Up Spread (bps)"]
    pik_cut_ref = aref["PIK-Toggle Leverage Cutoff"]
    pik_disc_ref = aref["PIK Cash-Pay Toggle Discount"]
    rev_cap_ref = aref["Revolver Committed Capacity"]
    rev_cfee_ref = aref["Revolver Undrawn Commitment Fee"]
    opl_int_ref = aref["Operating Lease Implied Interest"]
    sofr_ref = f"WACC_Schedule!$G${d_start}"
    rev_rate_expr = f"({sofr_ref}+{aref['Revolver Spread over SOFR']})"
    min_cash_ref = aref["Minimum Operating Cash (Amount)"]
    mand_pct_ref = aref["TLB Mandatory Amort (% Orig Principal)"]
    sweep_pct_ref = aref["Excess Cash Sweep (%)"]
    div_ratio_ref = aref["Dividend Payout Ratio (% Net Income)"]
    amort_yrs_ref = aref["Debt Issuance Cost Amort Life (Yrs)"]
    cash_yld_ref = aref["Cash Interest Yield"]
    en_163j = aref["Enable IRC Sec 163(j) 30% Cap (1/0)"]

    for i in range(n):
        col = FORECAST_START_COL + i; cl = _col(col); prev_cl = _col(col - 1)
        ws_3s.cell(row=t3["tlb_beg"], column=col, value=f"={prev_cl}{t3['tlb_end']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["other_debt"], column=col, value=f"=$B${t3['other_debt']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["pik_beg"], column=col, value=f"={prev_cl}{t3['pik_end']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["unamort_beg"], column=col, value=f"={prev_cl}{t3['unamort_end']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["rev_beg"], column=col, value=f"={prev_cl}{t3['rev_end']}").number_format = FMT_NUM

        prev_ebitda_ref = aref["FY0 GAAP Covenant Adjusted EBITDA"] if i == 0 else f"Operating_Model!{prev_cl}{op_r['cov_ebitda']}"
        ws_3s.cell(row=t3["beg_lev"], column=col, value=f"=({cl}{t3['tlb_beg']}+{cl}{t3['other_debt']}+{cl}{t3['pik_beg']}+{cl}{t3['rev_beg']})/MAX({prev_ebitda_ref},1)").number_format = FMT_DEC
        ws_3s.cell(row=t3["tlb_rate"], column=col, value=f"={sofr_ref}+IF({cl}{t3['beg_lev']}>{aref['TLB Grid High Leverage Cutoff']},{aref['TLB Spread - High Leverage']},IF({cl}{t3['beg_lev']}>{aref['TLB Grid Low Leverage Cutoff']},{aref['TLB Spread - Mid Leverage']},{aref['TLB Spread - Low Leverage']}))").number_format = FMT_PCT

        sun_int_fml = f"{sun_p_ref}*({sun_c_ref}+IF({cl}{t3['beg_lev']}>{sun_cut_ref},{sun_bps_ref},0))"
        pik_cash_fml = f"IF({en_aq}=1,IF({cl}{t3['beg_lev']}>{pik_cut_ref},{cl}{t3['pik_beg']}*{qref['PIK Cash Coupon (%)']},{cl}{t3['pik_beg']}*({qref['PIK Cash Coupon (%)']}+{qref['PIK Accrual Rate (%)']}-{pik_disc_ref})),0)"
        rev_cfee_fml = f"MAX(0,{rev_cap_ref}-{cl}{t3['rev_beg']})*{rev_cfee_ref}"

        ws_3s.cell(row=t3["ebit"], column=col, value=f"=Operating_Model!{cl}{op_r['ebit']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["cash_int"], column=col, value=f"={cl}{t3['tlb_beg']}*{cl}{t3['tlb_rate']}+{sun_int_fml}+{conv_int_expr}+{pik_cash_fml}+{cl}{t3['rev_beg']}*{rev_rate_expr}+{rev_cfee_fml}+{fl_int_ref}+{opl_int_ref}").number_format = FMT_NUM
        ws_3s.cell(row=t3["pik_int"], column=col, value=f"=IF(AND({en_aq}=1,{cl}{t3['beg_lev']}>{pik_cut_ref}),{cl}{t3['pik_beg']}*{qref['PIK Accrual Rate (%)']},0)").number_format = FMT_NUM
        ws_3s.cell(row=t3["nc_amort"], column=col, value=f"=MIN({cl}{t3['unamort_beg']},$B${t3['unamort_end']}/{amort_yrs_ref})").number_format = FMT_NUM
        ws_3s.cell(row=t3["int_inc"], column=col, value=f"={prev_cl}{t3['end_cash']}*{cash_yld_ref}").number_format = FMT_NUM
        ws_3s.cell(row=t3["ebt"], column=col, value=f"={cl}{t3['ebit']}-{cl}{t3['cash_int']}-{cl}{t3['pik_int']}-{cl}{t3['nc_amort']}+{cl}{t3['int_inc']}").number_format = FMT_NUM

        # Ring-fenced Domestic EBT & IRC Sec. 163(j) 30% Tax-EBIT Cap (op-lease rent excluded from bus. interest; fin-lease included!)
        ws_3s.cell(row=t3["dom_ebit"], column=col, value=f"=Operating_Model!{cl}{op_r['dom_ebit']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["dom_ebt"], column=col, value=f"={cl}{t3['dom_ebit']}-{cl}{t3['cash_int']}-{cl}{t3['pik_int']}-{cl}{t3['nc_amort']}+{cl}{t3['int_inc']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["dom_tax_ebit"], column=col, value=f"={cl}{t3['dom_ebit']}-{opl_int_ref}-DA_Waterfall!{cl}{r_bt_diff}+Operating_Model!{cl}{op_r['warr_delta']}+{sec162m_ref}").number_format = FMT_NUM
        ws_3s.cell(row=t3["net_int_exp"], column=col, value=f"=MAX(0,{cl}{t3['cash_int']}-{opl_int_ref}+{cl}{t3['pik_int']}+{cl}{t3['nc_amort']}-{cl}{t3['int_inc']})").number_format = FMT_NUM
        ws_3s.cell(row=t3["cap_163j"], column=col, value=f"=0.3*MAX(0,{cl}{t3['dom_tax_ebit']})").number_format = FMT_NUM
        ws_3s.cell(row=t3["s163j_beg"], column=col, value=f"={prev_cl}{t3['s163j_end']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["s163j_new"], column=col, value=f"=IF({en_163j}=1,MAX(0,{cl}{t3['net_int_exp']}-{cl}{t3['cap_163j']}),0)").number_format = FMT_NUM
        ws_3s.cell(row=t3["s163j_used"], column=col, value=f"=IF({en_163j}=1,MIN({cl}{t3['s163j_beg']},MAX(0,{cl}{t3['cap_163j']}-{cl}{t3['net_int_exp']})),0)").number_format = FMT_NUM
        ws_3s.cell(row=t3["s163j_end"], column=col, value=f"={cl}{t3['s163j_beg']}+{cl}{t3['s163j_new']}-{cl}{t3['s163j_used']}").number_format = FMT_NUM

        ws_3s.cell(row=t3["dom_lev_tb"], column=col, value=f"={cl}{t3['dom_ebt']}-DA_Waterfall!{cl}{r_bt_diff}+Operating_Model!{cl}{op_r['warr_delta']}+{sec162m_ref}+{cl}{t3['s163j_new']}-{cl}{t3['s163j_used']}").number_format = FMT_NUM
        ltb = f"{cl}{t3['dom_lev_tb']}"
        ws_3s.cell(row=t3["l382_beg"], column=col, value=f"={prev_cl}{t3['l382_end']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["l382_used"], column=col, value=f"=IF(AND({en_nol}=1,{i}<={e382},{ltb}>0),MIN({cl}{t3['l382_beg']},{c382},{ltb}),0)").number_format = FMT_NUM
        ws_3s.cell(row=t3["l382_end"], column=col, value=f"=IF({i}<{e382},{cl}{t3['l382_beg']}-{cl}{t3['l382_used']},0)").number_format = FMT_NUM
        ws_3s.cell(row=t3["lp17_beg"], column=col, value=f"={prev_cl}{t3['lp17_end']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["lp17_used"], column=col, value=f"=IF(AND({en_nol}=1,{ltb}>0),MIN({cl}{t3['lp17_beg']},{tcja_cap}*({ltb}-{cl}{t3['l382_used']})),0)").number_format = FMT_NUM
        ws_3s.cell(row=t3["lp17_gen"], column=col, value=f"=IF({en_nol}=1,MAX(0,-{ltb}),0)").number_format = FMT_NUM
        ws_3s.cell(row=t3["lp17_end"], column=col, value=f"={cl}{t3['lp17_beg']}-{cl}{t3['lp17_used']}+{cl}{t3['lp17_gen']}").number_format = FMT_NUM

        ws_3s.cell(row=t3["tax_rd_beg"], column=col, value=f"={prev_cl}{t3['tax_rd_end']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["tax_rd_end"], column=col, value=f"=IF({en_sec174}=1,{cl}{t3['tax_rd_beg']}+DA_Waterfall!{cl}{r_rd_cap}-DA_Waterfall!{cl}{r_rd_tax_ded},0)").number_format = FMT_NUM
        ws_3s.cell(row=t3["dom_lev_ctax"], column=col, value=f"=IF({ltb}>0,MAX(0,({ltb}-{cl}{t3['l382_used']}-{cl}{t3['lp17_used']})*{tax_ref}-{rd_cred}),0)").number_format = FMT_NUM
        ws_3s.cell(row=t3["for_ctax"], column=col, value=f"=Operating_Model!{cl}{op_r['for_ctax']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["lev_ctax"], column=col, value=f"={cl}{t3['dom_lev_ctax']}+{cl}{t3['for_ctax']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["dta_beg"], column=col, value=f"={prev_cl}{t3['dta_end']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["dta_end"], column=col, value=f"=(IF({en_nol}=1,{cl}{t3['l382_end']}+{cl}{t3['lp17_end']},0)+{cl}{t3['s163j_end']}+{cl}{t3['tax_rd_end']}+Operating_Model!{cl}{op_r['warr_end']})*{tax_ref}").number_format = FMT_NUM
        ws_3s.cell(row=t3["dtl_beg"], column=col, value=f"={prev_cl}{t3['dtl_end']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["dtl_end"], column=col, value=f"={cl}{t3['dtl_beg']}+DA_Waterfall!{cl}{r_dtl_delta_basis}*{tax_ref}").number_format = FMT_NUM
        ws_3s.cell(row=t3["def_tax"], column=col, value=f"=({cl}{t3['dta_beg']}-{cl}{t3['dta_end']})+({cl}{t3['dtl_end']}-{cl}{t3['dtl_beg']})").number_format = FMT_NUM
        ws_3s.cell(row=t3["ni"], column=col, value=f"={cl}{t3['ebt']}-{cl}{t3['lev_ctax']}-{cl}{t3['def_tax']}").number_format = FMT_NUM

        ws_3s.cell(row=t3["cfo"], column=col, value=f"={cl}{t3['ni']}+Operating_Model!{cl}{op_r['da']}+Operating_Model!{cl}{op_r['sbc']}+{cl}{t3['nc_amort']}+{cl}{t3['pik_int']}+{cl}{t3['def_tax']}-NWC_Schedule!{cl}{nwc_r['dnwc']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["cfi"], column=col, value=f"=-DA_Waterfall!{cl}{r_da_tot_capex}").number_format = FMT_NUM
        ws_3s.cell(row=t3["mand_amort"], column=col, value=f"=MIN({cl}{t3['tlb_beg']},$B${t3['tlb_end']}*{mand_pct_ref})").number_format = FMT_NUM
        ws_3s.cell(row=t3["divs"], column=col, value=f"={div_ratio_ref}*MAX(0,{cl}{t3['ni']})").number_format = FMT_NUM
        ws_3s.cell(row=t3["pre_sweep"], column=col, value=f"={prev_cl}{t3['end_cash']}+{cl}{t3['cfo']}+{cl}{t3['cfi']}-{cl}{t3['mand_amort']}-{cl}{t3['divs']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["rev_draw"], column=col, value=f"=MAX(0,{min_cash_ref}-{cl}{t3['pre_sweep']})").number_format = FMT_NUM
        ws_3s.cell(row=t3["avail_ex"], column=col, value=f"=MAX(0,{cl}{t3['pre_sweep']}-{min_cash_ref})").number_format = FMT_NUM
        ws_3s.cell(row=t3["rev_repay"], column=col, value=f"=MIN({cl}{t3['rev_beg']},{cl}{t3['avail_ex']})").number_format = FMT_NUM
        ws_3s.cell(row=t3["tlb_sweep"], column=col, value=f"=MIN({cl}{t3['tlb_beg']}-{cl}{t3['mand_amort']},{sweep_pct_ref}*({cl}{t3['avail_ex']}-{cl}{t3['rev_repay']}))").number_format = FMT_NUM
        ws_3s.cell(row=t3["cff"], column=col, value=f"=-{cl}{t3['mand_amort']}-{cl}{t3['tlb_sweep']}+{cl}{t3['rev_draw']}-{cl}{t3['rev_repay']}-{cl}{t3['divs']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["d_cash"], column=col, value=f"={cl}{t3['cfo']}+{cl}{t3['cfi']}+{cl}{t3['cff']}").number_format = FMT_NUM

        ws_3s.cell(row=t3["tlb_end"], column=col, value=f"={cl}{t3['tlb_beg']}-{cl}{t3['mand_amort']}-{cl}{t3['tlb_sweep']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["pik_end"], column=col, value=f"={cl}{t3['pik_beg']}+{cl}{t3['pik_int']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["unamort_end"], column=col, value=f"={cl}{t3['unamort_beg']}-{cl}{t3['nc_amort']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["debt_carr"], column=col, value=f"={cl}{t3['tlb_end']}+{cl}{t3['other_debt']}+{cl}{t3['pik_end']}-{cl}{t3['unamort_end']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["rev_end"], column=col, value=f"={cl}{t3['rev_beg']}+{cl}{t3['rev_draw']}-{cl}{t3['rev_repay']}").number_format = FMT_NUM

        ws_3s.cell(row=t3["end_cash"], column=col, value=f"={prev_cl}{t3['end_cash']}+{cl}{t3['d_cash']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["end_ppe"], column=col, value=f"={prev_cl}{t3['end_ppe']}+DA_Waterfall!{cl}{r_da_capex}-DA_Waterfall!{cl}{r_da_ppe_tot}").number_format = FMT_NUM
        ws_3s.cell(row=t3["end_int"], column=col, value=f"={prev_cl}{t3['end_int']}+DA_Waterfall!{cl}{r_rd_cap}-DA_Waterfall!{cl}{r_book_int_tot}-DA_Waterfall!{cl}{r_rd_amort}").number_format = FMT_NUM
        ws_3s.cell(row=t3["end_gw"], column=col, value=f"=$B${t3['end_gw']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["tot_assets"], column=col, value=f"={cl}{t3['end_cash']}+{aref['BS Restricted Cash']}+{aref['BS Short-Term Investments']}+NWC_Schedule!{cl}{nwc_r['tot_ca']}+{cl}{t3['end_ppe']}+{cl}{t3['end_int']}+{cl}{t3['end_gw']}+{aref['Equity-Method Associates']}+{cl}{t3['dta_end']}+{opl_pv_expr}").number_format = FMT_NUM
        ws_3s.cell(row=t3["tot_liab"], column=col, value=f"=NWC_Schedule!{cl}{nwc_r['tot_cl']}+{cl}{t3['rev_end']}+{cl}{t3['debt_carr']}+{cl}{t3['dtl_end']}+{aref['Finance Lease Liabilities (PV)']}+{opl_pv_expr}+{pretax_pen_expr}").number_format = FMT_NUM
        ws_3s.cell(row=t3["end_apic"], column=col, value=f"={prev_cl}{t3['end_apic']}+Operating_Model!{cl}{op_r['sbc']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["end_re"], column=col, value=f"={prev_cl}{t3['end_re']}+{cl}{t3['ni']}-{cl}{t3['divs']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["tot_eq"], column=col, value=f"={cl}{t3['end_apic']}+{cl}{t3['end_re']}+{aref['Preferred Stock Liquidation Pref']}+{aref['Book Non-Controlling Interest (FY0 BS)']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["tot_le"], column=col, value=f"={cl}{t3['tot_liab']}+{cl}{t3['tot_eq']}").number_format = FMT_NUM
        ws_3s.cell(row=t3["bal_chk"], column=col, value=f"={cl}{t3['tot_assets']}-{cl}{t3['tot_le']}").number_format = FMT_NUM

    # =========================================================================
    # 11. Three_Statement_Summary Sheet (EXACT v5 Output Contract)
    # =========================================================================
    ws_ts["A1"] = f"{spec.company_name} ({spec.fictional_ticker}) - Integrated 3-Statement Summary (Jan 1 PF Post-Acq)"
    ws_ts["A1"].font = FONT_TITLE
    ws_ts.cell(row=TS_HEADER_ROW, column=1, value=f"Line Item ({spec.currency}M)")
    for i, lbl in enumerate(fy_labels):
        ws_ts.cell(row=TS_HEADER_ROW, column=FORECAST_START_COL + i, value=lbl)
    _style_header_row(ws_ts, TS_HEADER_ROW, FORECAST_START_COL + n - 1)

    ts_map = [
        ("ebit", "EBIT", "ebit"), ("cash_interest_expense", "Cash Interest Expense", "cash_int"),
        ("pik_interest_expense", "PIK Interest Expense (Non-Cash Mezzanine)", "pik_int"),
        ("noncash_debt_cost_amort", "Non-Cash Debt Issuance Cost Amortization", "nc_amort"),
        ("interest_income", "Interest Income", "int_inc"), ("ebt", "Earnings Before Taxes (EBT)", "ebt"),
        ("levered_cash_taxes", "Levered Cash Income Taxes (Dom + Foreign)", "lev_ctax"),
        ("deferred_tax_expense", "Deferred Tax Expense (DTA + DTL Roll-Forward)", "def_tax"),
        ("net_income", "Net Income", "ni"),
        ("cfo", "Cash Flow from Operations (CFO)", "cfo"), ("cfi", "Cash Flow from Investing (CFI)", "cfi"),
        ("cff", "Cash Flow from Financing (CFF)", "cff"), ("net_change_in_cash", "Net Change in Cash", "d_cash"),
        ("ending_cash", "Ending Unrestricted Cash", "end_cash"), ("ending_net_ppe", "Ending Net PP&E", "end_ppe"),
        ("ending_intangibles", "Ending Finite-Lived Intangibles (incl. PPA & Capitalized R&D)", "end_int"), ("ending_goodwill", "Ending Goodwill (incl. ASC 805 PPA)", "end_gw"),
        ("ending_dta", "Ending Deferred Tax Assets (NOL + Sec 163(j) + Sec 174 + Warranty)", "dta_end"), ("total_assets", "Total Assets", "tot_assets"),
        ("ending_revolver", "Ending Revolving Credit Facility", "rev_end"), ("ending_debt_carrying", "Ending Total Debt (Carrying Value, incl. PIK)", "debt_carr"),
        ("ending_dtl", "Ending Deferred Tax Liabilities (Total: PP&E, PPA, LIFO & R&D)", "dtl_end"), ("total_liabilities", "Total Liabilities", "tot_liab"),
        ("ending_common_apic", "Ending Common Stock & APIC", "end_apic"), ("ending_retained_earnings", "Ending Retained Earnings", "end_re"),
        ("total_equity", "Total Stockholders' Equity", "tot_eq"), ("total_liab_and_equity", "Total Liabilities & Stockholders' Equity", "tot_le"),
        ("balance_check", "Balance Sheet Check (Assets - Liab & Equity)", "bal_chk"),
    ]
    for out_key, lbl, src_key in ts_map:
        rr = TS_ROWS[out_key]
        is_bold = out_key in ("net_income", "net_change_in_cash", "total_assets", "total_liabilities", "total_equity", "total_liab_and_equity", "balance_check")
        ws_ts.cell(row=rr, column=1, value=lbl).font = FONT_BOLD if is_bold else FONT_FORMULA
        for i in range(n):
            col = FORECAST_START_COL + i; cl = _col(col)
            fml = f"={cl}{TS_ROWS['total_assets']}-{cl}{TS_ROWS['total_liab_and_equity']}" if out_key == "balance_check" else f"=ThreeStmt_Schedules!{cl}{t3[src_key]}"
            c = ws_ts.cell(row=rr, column=col, value=fml)
            c.number_format = FMT_NUM
            if is_bold:
                c.font = FONT_BOLD; c.fill = FILL_TOTAL

    # =========================================================================
    # 12. Bridge_Dilution Sheet (Includes Jan 1 Acq Cash/PIK Debt/New Shares + Form 8-K Item 8.01!)
    # =========================================================================
    ws_br["A1"] = "Pro Forma Valuation-Date EV-to-Equity Bridge & Non-Circular Dilution Waterfall"
    ws_br["A1"].font = FONT_TITLE
    ws_br.cell(row=3, column=1, value="Pro Forma Unrestricted Cash")
    ws_br.cell(row=3, column=2, value=f"={aref['BS Unrestricted Cash (FY0 Parent)']}-IF({en_aq}=1,{qref['Cash Consideration Paid']},0)-{aref['Subsequent Event: Buyback Cash Spent']}-{aref['Subsequent Event: Debt Repaid at Par']}").number_format = FMT_NUM
    ws_br.cell(row=4, column=1, value="Less: Minimum Operating Cash")
    ws_br.cell(row=4, column=2, value=f"={aref['Minimum Operating Cash (Amount)']}").number_format = FMT_NUM
    ws_br.cell(row=5, column=1, value="Excess Cash & Short-Term Investments (Net of Foreign Repatriation WHT)")
    ws_br.cell(row=5, column=2, value=f"=MAX(0,B3-B4)+{aref['BS Short-Term Investments']}-{aref['Trapped Foreign Cash Subject to Repatriation WHT']}*{aref['Foreign Cash Repatriation WHT Rate']}").number_format = FMT_NUM
    ws_br.cell(row=6, column=1, value="Equity-Method Associates (Valuation-Date Fair Market Value)")
    ws_br.cell(row=6, column=2, value=f"={aref['Equity-Method Associates Fair Market Value (Bridge)']}").number_format = FMT_NUM
    ws_br.cell(row=7, column=1, value="Pro Forma Total Debt Principal (incl. PIK Note)")
    ws_br.cell(row=7, column=2, value=f"=SUM(WACC_Schedule!E{d_start}:E{d_end})").number_format = FMT_NUM
    ws_br.cell(row=8, column=1, value="NCI in EV Bridge (Intrinsic SubCo / Book NCI)")
    ws_br.cell(row=8, column=2, value=f"=SubCo_DCF!B{r_nci_bridge}").number_format = FMT_NUM
    ws_br.cell(row=9, column=1, value="After-Tax Unfunded Pension Liability")
    ws_br.cell(row=9, column=2, value=f"=MAX(0,{aref['Pension PBO (Pre-Tax)']}-{aref['Pension Plan Assets (Pre-Tax)']})*(1-{tax_ref})").number_format = FMT_NUM
    ws_br.cell(row=10, column=1, value="Other Debt-Like Claims (Fin & Op Leases + Pref incl. Arrears + AT Pension)")
    ws_br.cell(row=10, column=2, value=f"={aref['Finance Lease Liabilities (PV)']}+{opl_pv_expr}+{aref['Preferred Stock Total Liquidation Value (incl. Arrears)']}+B9").number_format = FMT_NUM
    ws_br.cell(row=11, column=1, value="Pro Forma Base Shares (Parent + Acq Shares - Buyback + RSU + PSU*Mult)")
    ws_br.cell(row=11, column=2, value=f"={aref['BS Basic Shares (M)']}+IF({en_aq}=1,{qref['New Parent Shares Issued (M)']},0)-{aref['Subsequent Event: Buyback Shares (M)']}+{aref['Unvested RSUs (M)']}+{aref['PSU Target Shares (M)']}*{aref['PSU Payout Multiplier']}").number_format = FMT_DEC

    # (name, eff_strike, fixed_shares_m_or_fml, face_fml, kind, rem_d, rem_p)
    instruments: list[tuple[str, float, float | str | None, str | None, str, int, int]] = []
    for opt in spec.option_tranches:
        if spec.enable_nqso_tax_shield and opt.instrument_type == "Option":
            instruments.append((f"{opt.name} (After-Tax Sec 83(h))", opt.strike_price, f"={opt.shares_m}*(1-{tax_ref})", None, "option", 0, 0))
        else:
            instruments.append((opt.name, opt.strike_price, opt.shares_m, None, "warrant", 0, 0))
    for idx_d, dt in enumerate(spec.debt_tranches):
        if dt.rate_type == "convertible_nss" and dt.conversion_price and dt.capped_call_upper_strike and dt.capped_call_upper_strike > dt.conversion_price:
            # NSS + Purchased Capped Call: underlying shares = Principal / K1, effective dilution trigger = Upper Cap K2!
            instruments.append((
                f"{dt.name} (Net of Capped Call @ {dt.capped_call_upper_strike:.2f})",
                dt.capped_call_upper_strike,
                f"=WACC_Schedule!$E${d_start + idx_d}/{dt.conversion_price}",
                None,
                "convertible_nss_capped",
                0,
                0,
            ))
        elif dt.rate_type in ("convertible_physical", "convertible_nss") and dt.conversion_price:
            instruments.append((dt.name, dt.conversion_price, None, f"=WACC_Schedule!$E${d_start + idx_d}", dt.rate_type, 1 if dt.rate_type == "convertible_physical" else 0, 0))
    if spec.preferred_stock_liq_pref > 0 and spec.preferred_conversion_price:
        instruments.append(("Convertible Preferred Stock (incl. Arrears)", spec.preferred_conversion_price, None, f"={aref['Preferred Stock Total Liquidation Value (incl. Arrears)']}", "conv_pref", 0, 1))
    instruments.sort(key=lambda x: x[1])

    def _emit_waterfall(start_row: int, title: str, ev_ref: str) -> dict[str, str]:
        ws_br.cell(row=start_row, column=1, value=title).font = FONT_SECTION
        hr = start_row + 1
        cols_h = ["Instrument", "Strike", "Shares (M)", "Proceeds/Face", "RemD", "RemP", "ITM", "CumE", "CumS", "P", "DebtRem", "PrefRem"]
        for ci, h in enumerate(cols_h, start=1):
            ws_br.cell(row=hr, column=ci, value=h)
        _style_header_row(ws_br, hr, len(cols_h))
        r0 = hr + 1
        ws_br.cell(row=r0, column=1, value="Step 0: Base")
        ws_br.cell(row=r0, column=8, value=f"={ev_ref}+$B$5+$B$6-$B$7-$B$8-$B$10").number_format = FMT_NUM
        ws_br.cell(row=r0, column=9, value="=$B$11").number_format = FMT_DEC
        ws_br.cell(row=r0, column=10, value=f"=H{r0}/I{r0}").number_format = FMT_PRICE
        ws_br.cell(row=r0, column=11, value=0.0); ws_br.cell(row=r0, column=12, value=0.0)
        last_r = r0
        for idx_i, (iname, strike, sh_m, face_fml, kind, rem_d, rem_p) in enumerate(instruments, start=1):
            rr = r0 + idx_i; prev = rr - 1
            ws_br.cell(row=rr, column=1, value=iname)
            ws_br.cell(row=rr, column=2, value=strike).font = FONT_INPUT
            if face_fml is not None:
                ws_br.cell(row=rr, column=4, value=face_fml).number_format = FMT_NUM
                ws_br.cell(row=rr, column=3, value=f"=D{rr}/B{rr}").number_format = FMT_DEC
            else:
                c_sh = ws_br.cell(row=rr, column=3, value=sh_m)
                c_sh.font = FONT_FORMULA if (isinstance(sh_m, str) and sh_m.startswith("=")) else FONT_INPUT
                c_sh.number_format = FMT_DEC
                ws_br.cell(row=rr, column=4, value=f"=C{rr}*B{rr}").number_format = FMT_NUM
            ws_br.cell(row=rr, column=5, value=rem_d).font = FONT_INPUT
            ws_br.cell(row=rr, column=6, value=rem_p).font = FONT_INPUT
            ws_br.cell(row=rr, column=7, value=f"=IF(J{prev}>B{rr},1,0)")
            ws_br.cell(row=rr, column=8, value=f"=H{prev}+G{rr}*D{rr}").number_format = FMT_NUM
            ws_br.cell(row=rr, column=9, value=f"=I{prev}+G{rr}*C{rr}").number_format = FMT_DEC
            ws_br.cell(row=rr, column=10, value=f"=H{rr}/I{rr}").number_format = FMT_PRICE
            ws_br.cell(row=rr, column=11, value=f"=K{prev}+G{rr}*E{rr}*D{rr}").number_format = FMT_NUM
            ws_br.cell(row=rr, column=12, value=f"=L{prev}+G{rr}*F{rr}*D{rr}").number_format = FMT_NUM
            last_r = rr
        s_debt, s_other, s_eq, s_px_rc, s_sh, s_px_out = range(last_r + 2, last_r + 8)
        ws_br.cell(row=s_debt, column=1, value="Debt in Bridge"); ws_br.cell(row=s_debt, column=2, value=f"=$B$7-K{last_r}").number_format = FMT_NUM
        ws_br.cell(row=s_other, column=1, value="Other Debt-Like"); ws_br.cell(row=s_other, column=2, value=f"=$B$10-L{last_r}").number_format = FMT_NUM
        ws_br.cell(row=s_eq, column=1, value="Implied Equity Value"); ws_br.cell(row=s_eq, column=2, value=f"={ev_ref}+$B$5+$B$6-B{s_debt}-$B$8-B{s_other}").number_format = FMT_NUM
        ws_br.cell(row=s_px_rc, column=1, value="Share Price (RC)"); ws_br.cell(row=s_px_rc, column=2, value=f"=J{last_r}").number_format = FMT_PRICE
        ws_br.cell(row=s_sh, column=1, value="Diluted Shares"); ws_br.cell(row=s_sh, column=2, value=f"=B{s_eq}/B{s_px_rc}").number_format = FMT_DEC
        ws_br.cell(row=s_px_out, column=1, value="Share Price (Final)"); ws_br.cell(row=s_px_out, column=2, value=f"=IF({aref['Report Final Share Price in USD? (1/0)']}=1,B{s_px_rc}*{aref['FX Rate (USD per Reporting Currency)']},B{s_px_rc})").number_format = FMT_PRICE
        return {"debt": f"Bridge_Dilution!B{s_debt}", "other": f"Bridge_Dilution!B{s_other}", "equity": f"Bridge_Dilution!B{s_eq}", "shares": f"Bridge_Dilution!B{s_sh}", "price_rc": f"Bridge_Dilution!B{s_px_rc}", "price_out": f"Bridge_Dilution!B{s_px_out}"}

    pgm_br = _emit_waterfall(13, "PGM Method Pro Forma Bridge & Dilution", f"{SUMMARY_SHEET}!{VALUATION_CELLS['pgm_ev']}")
    exit_br = _emit_waterfall(13 + len(instruments) + 12, "Exit Method Pro Forma Bridge & Dilution", f"{SUMMARY_SHEET}!{VALUATION_CELLS['exit_ev']}")

    # =========================================================================
    # 13. Valuation_Summary Sheet (EXACT v5 Output Contract)
    # =========================================================================
    ws_sum["A1"] = f"{spec.company_name} ({spec.fictional_ticker}) - Institutional DCF Valuation Summary"
    ws_sum["A1"].font = FONT_TITLE
    ws_sum["A2"] = f"Valuation Date: {spec.valuation_date} | Reporting Currency: {spec.currency}M | Final Share Price: {'USD' if spec.report_share_price_in_usd else spec.currency}"

    ws_sum["A3"] = "1. Key Model Drivers (Single Source of Truth Inputs)"
    ws_sum["A3"].font = FONT_SECTION; ws_sum["A3"].fill = FILL_SECTION
    for r, lbl, val, fmt in [
        (4, "Risk-Free Rate (Rf - 10Y Treasury)", spec.risk_free_rate, FMT_PCT),
        (5, "Equity Risk Premium (ERP)", spec.equity_risk_premium, FMT_PCT),
        (6, "Terminal Growth Rate (g)", spec.terminal_growth_rate, FMT_PCT),
        (7, "Exit EV/EBITDA Multiple", spec.exit_ebitda_multiple, FMT_MULT),
        (8, "Segment 1 Annual Growth Shock (L4 Stress Input)", spec.seg0_growth_shock, FMT_PCT),
    ]:
        ws_sum.cell(row=r, column=1, value=lbl)
        c = ws_sum.cell(row=r, column=2, value=val)
        c.font = FONT_INPUT; c.fill = FILL_INPUT; c.number_format = fmt

    ws_sum["A9"] = "2. Domestic Blended Tax & Terminal-Year WACC Summary"
    ws_sum["A9"].font = FONT_SECTION; ws_sum["A9"].fill = FILL_SECTION
    for key, lbl, formula, fmt in [
        ("blended_tax_rate", "Blended Domestic Statutory Tax Rate", f"={tax_ref}", FMT_PCT),
        ("median_unlevered_beta", "Peer Median Unlevered Beta", f"=WACC_Schedule!B{r_med_bu}", FMT_DEC),
        ("terminal_relevered_beta", "Terminal-Year Re-levered Equity Beta", f"=WACC_Schedule!{last_cl}{r_aw_bl}", FMT_DEC),
        ("terminal_cost_of_equity", "Terminal-Year Cost of Equity (Ke)", f"=WACC_Schedule!{last_cl}{r_aw_ke}", FMT_PCT),
        ("pretax_cost_of_debt", "Pre-Tax Cost of Debt (Pro Forma YTM Kd)", f"=WACC_Schedule!B{r_pre_kd}", FMT_PCT),
        ("aftertax_cost_of_debt", "After-Tax Cost of Debt", f"=WACC_Schedule!B{r_aft_kd}", FMT_PCT),
        ("terminal_wacc", "Terminal-Year WACC", f"=WACC_Schedule!{last_cl}{r_aw_wacc}", FMT_PCT),
    ]:
        cref = WACC_CELLS[key]
        ws_sum.cell(row=int(cref[1:]), column=1, value=lbl).font = FONT_BOLD if key == "terminal_wacc" else FONT_FORMULA
        c = ws_sum[cref]; c.value = formula; c.font = FONT_LINK; c.number_format = fmt

    ws_sum["A18"] = "3. Unlevered Free Cash Flow (UFCF) & Time-Varying Compound Discounting"
    ws_sum["A18"].font = FONT_SECTION; ws_sum["A18"].fill = FILL_SECTION
    ws_sum.cell(row=FORECAST_HEADER_ROW, column=1, value=f"Line Item ({spec.currency}M)")
    for i, lbl in enumerate(fy_labels):
        ws_sum.cell(row=FORECAST_HEADER_ROW, column=FORECAST_START_COL + i, value=lbl)
    _style_header_row(ws_sum, FORECAST_HEADER_ROW, FORECAST_START_COL + n - 1)

    for key, lbl in [
        ("revenue", "Consolidated Revenue (Parent + TargetCo)"), ("gross_profit", "Gross Profit"),
        ("ebitda", "EBITDA"), ("total_da", "Total Book D&A (incl. PPA Step-Ups)"), ("ebit", "Book EBIT"),
        ("nol_used", "Domestic Unlevered NOL Utilized"), ("cash_taxes", "Consolidated Unlevered Cash Taxes"),
        ("nopat", "NOPAT"), ("capex", "Total Consolidated CapEx"), ("delta_nwc", "Change in NWC (Delta NWC)"),
        ("ufcf_full_year", "Full-Year UFCF"), ("ufcf_discounted_basis", "Discounted-Basis UFCF (Post-Interim Stub Y1)"),
        ("annual_wacc", "Annual WACC"), ("discount_periods", "Elapsed Discount Period (Years)"),
        ("discount_factors", "Compound Discount Factor"), ("pv_ufcf", "Present Value of UFCF"),
    ]:
        ws_sum.cell(row=FORECAST_ROWS[key], column=1, value=lbl).font = FONT_BOLD if key in ("revenue", "ebitda", "ufcf_full_year", "pv_ufcf") else FONT_FORMULA

    q1_en_ref, q1_ufcf_ref = aref["Q1/H1 Actuals Enabled (1/0)"], aref["Q1/H1 Actual UFCF"]
    for i in range(n):
        col = FORECAST_START_COL + i; cl = _col(col); prev_cl = _col(col - 1)
        ws_sum.cell(row=FORECAST_ROWS["revenue"], column=col, value=f"=Operating_Model!{cl}{op_r['rev']}").number_format = FMT_NUM
        ws_sum.cell(row=FORECAST_ROWS["gross_profit"], column=col, value=f"=Operating_Model!{cl}{op_r['gp']}").number_format = FMT_NUM
        ws_sum.cell(row=FORECAST_ROWS["ebitda"], column=col, value=f"=Operating_Model!{cl}{op_r['ebitda']}").number_format = FMT_NUM
        ws_sum.cell(row=FORECAST_ROWS["total_da"], column=col, value=f"=Operating_Model!{cl}{op_r['da']}").number_format = FMT_NUM
        ws_sum.cell(row=FORECAST_ROWS["ebit"], column=col, value=f"=Operating_Model!{cl}{op_r['ebit']}").number_format = FMT_NUM
        ws_sum.cell(row=FORECAST_ROWS["nol_used"], column=col, value=f"=Operating_Model!{cl}{op_r['nol_used']}").number_format = FMT_NUM
        ws_sum.cell(row=FORECAST_ROWS["cash_taxes"], column=col, value=f"=Operating_Model!{cl}{op_r['cash_tax']}").number_format = FMT_NUM
        ws_sum.cell(row=FORECAST_ROWS["nopat"], column=col, value=f"=Operating_Model!{cl}{op_r['nopat']}").number_format = FMT_NUM
        ws_sum.cell(row=FORECAST_ROWS["capex"], column=col, value=f"=DA_Waterfall!{cl}{r_da_tot_capex}").number_format = FMT_NUM
        ws_sum.cell(row=FORECAST_ROWS["delta_nwc"], column=col, value=f"=NWC_Schedule!{cl}{nwc_r['dnwc']}").number_format = FMT_NUM
        ws_sum.cell(row=FORECAST_ROWS["ufcf_full_year"], column=col, value=f"={cl}{FORECAST_ROWS['nopat']}+{cl}{FORECAST_ROWS['total_da']}-{cl}{FORECAST_ROWS['capex']}-{cl}{FORECAST_ROWS['delta_nwc']}").number_format = FMT_NUM
        ws_sum.cell(row=FORECAST_ROWS["annual_wacc"], column=col, value=f"=WACC_Schedule!{cl}{r_aw_wacc}").number_format = FMT_PCT
        if i == 0:
            ws_sum.cell(row=FORECAST_ROWS["ufcf_discounted_basis"], column=col, value=f"=IF({q1_en_ref}=1,{cl}{FORECAST_ROWS['ufcf_full_year']}-{q1_ufcf_ref},{cl}{FORECAST_ROWS['ufcf_full_year']}*{stub_ref})").number_format = FMT_NUM
            ws_sum.cell(row=FORECAST_ROWS["discount_periods"], column=col, value=f"=IF({my_ref}=1,{stub_ref}/2,{stub_ref})").number_format = FMT_DEC
            ws_sum.cell(row=FORECAST_ROWS["discount_factors"], column=col, value=f"=1/((1+{cl}{FORECAST_ROWS['annual_wacc']})^{cl}{FORECAST_ROWS['discount_periods']})").number_format = FMT_DEC
        else:
            ws_sum.cell(row=FORECAST_ROWS["ufcf_discounted_basis"], column=col, value=f"={cl}{FORECAST_ROWS['ufcf_full_year']}").number_format = FMT_NUM
            ws_sum.cell(row=FORECAST_ROWS["discount_periods"], column=col, value=f"=IF({my_ref}=1,{stub_ref}+{i - 1}+0.5,{stub_ref}+{i})").number_format = FMT_DEC
            ws_sum.cell(row=FORECAST_ROWS["discount_factors"], column=col, value=f"=IF({my_ref}=1,WACC_Schedule!{prev_cl}{r_eoy_df}/((1+{cl}{FORECAST_ROWS['annual_wacc']})^0.5),WACC_Schedule!{cl}{r_eoy_df})").number_format = FMT_DEC
        ws_sum.cell(row=FORECAST_ROWS["pv_ufcf"], column=col, value=f"={cl}{FORECAST_ROWS['ufcf_discounted_basis']}*{cl}{FORECAST_ROWS['discount_factors']}").number_format = FMT_NUM

    ws_sum["A37"] = "4. Enterprise Value, Pro Forma EV-to-Equity Bridge & Implied Share Price"
    ws_sum["A37"].font = FONT_SECTION; ws_sum["A37"].fill = FILL_SECTION
    ws_sum["A38"] = "Valuation Metric"; ws_sum["B38"] = "PGM / Value-Driver"; ws_sum["C38"] = "Exit Multiple"
    _style_header_row(ws_sum, 38, 3)

    tax_cell, wacc_cell, tgr_cell, em_cell = "$B$10", "$B$16", "$B$6", "$B$7"
    mck_ref, ronic_ref = aref["Use McKinsey Value-Driver TV (1/0)"], aref["Terminal RONIC"]
    tv_pgm_formula = (
        f"=IF({mck_ref}=1,{last_cl}{FORECAST_ROWS['ebit']}*(1-{tax_cell})*(1+{tgr_cell})*(1-{tgr_cell}/{ronic_ref})/({wacc_cell}-{tgr_cell}),"
        f"{last_cl}{FORECAST_ROWS['ufcf_full_year']}*(1+{tgr_cell})/({wacc_cell}-{tgr_cell}))"
    )
    df_tv_pgm_expr = f"IF(AND({my_ref}=1,{pgm_my_ref}=1),{last_cl}{FORECAST_ROWS['discount_factors']},WACC_Schedule!{last_cl}{r_eoy_df})"
    df_tv_exit_expr = f"WACC_Schedule!{last_cl}{r_eoy_df}"

    s4_defs = [
        (39, "Sum of PV of Explicit UFCF", f"=SUM({first_cl}35:{last_cl}35)", f"=SUM({first_cl}35:{last_cl}35)", FMT_NUM, FMT_NUM),
        (40, "Terminal Value (Undiscounted)", tv_pgm_formula, f"={last_cl}22*{em_cell}", FMT_NUM, FMT_NUM),
        (41, "Present Value of Terminal Value", f"=B40*({df_tv_pgm_expr})", f"=C40*({df_tv_exit_expr})", FMT_NUM, FMT_NUM),
        (42, "Enterprise Value (EV)", "=B39+B41", "=C39+C41", FMT_NUM, FMT_NUM),
        (43, "Implied Exit Multiple (B43) / Implied Gordon TGR (C43)", f"=B40/{last_cl}22", f"=(C40*{wacc_cell}-{last_cl}30)/(C40+{last_cl}30)", FMT_MULT, FMT_PCT),
        (44, "Plus: Pro Forma Excess Cash & ST Investments", "=Bridge_Dilution!B5", "=Bridge_Dilution!B5", FMT_NUM, FMT_NUM),
        (45, "Plus: Equity-Method Associates", "=Bridge_Dilution!B6", "=Bridge_Dilution!B6", FMT_NUM, FMT_NUM),
        (46, "Less: Pro Forma Debt in Bridge (Post If-Converted)", f"={pgm_br['debt']}", f"={exit_br['debt']}", FMT_NUM, FMT_NUM),
        (47, "Less: Non-Controlling Interest (NCI)", "=Bridge_Dilution!B8", "=Bridge_Dilution!B8", FMT_NUM, FMT_NUM),
        (48, "Less: Finance Leases + Pref (Post Conv) + After-Tax Pension", f"={pgm_br['other']}", f"={exit_br['other']}", FMT_NUM, FMT_NUM),
        (49, "Implied Equity Value", f"={pgm_br['equity']}", f"={exit_br['equity']}", FMT_NUM, FMT_NUM),
        (50, "Fully Diluted Shares (M)", f"={pgm_br['shares']}", f"={exit_br['shares']}", FMT_DEC, FMT_DEC),
        (51, f"Implied Share Price ({spec.currency})", f"={pgm_br['price_rc']}", f"={exit_br['price_rc']}", FMT_PRICE, FMT_PRICE),
        (52, f"Implied Share Price (Final: {'USD' if spec.report_share_price_in_usd else spec.currency})", f"={pgm_br['price_out']}", f"={exit_br['price_out']}", FMT_PRICE, FMT_PRICE),
    ]
    for r, lbl, f_b, f_c, fmt_b, fmt_c in s4_defs:
        ws_sum.cell(row=r, column=1, value=lbl).font = FONT_BOLD if r in (42, 49, 52) else FONT_FORMULA
        cb = ws_sum.cell(row=r, column=2, value=f_b); cc = ws_sum.cell(row=r, column=3, value=f_c)
        cb.number_format = fmt_b; cc.number_format = fmt_c
        if r in (42, 49, 52):
            cb.font = FONT_BOLD; cc.font = FONT_BOLD; cb.fill = FILL_TOTAL; cc.fill = FILL_TOTAL

    # Section 5: 5x5 Sensitivity Table
    ws_sum["A54"] = "5. Sensitivity Table: PGM Enterprise Value (Parallel WACC Shift vs. TGR)"
    ws_sum["A54"].font = FONT_SECTION; ws_sum["A54"].fill = FILL_SECTION
    ws_sum.cell(row=SENS_TGR_HEADER_ROW, column=2, value="Term WACC \\ TGR").font = FONT_BOLD
    for ci, dg in enumerate(spec.sens_tgr_deltas):
        sign = "+" if dg >= 0 else ""
        c = ws_sum.cell(row=SENS_TGR_HEADER_ROW, column=SENS_MATRIX_START_COL + ci, value=f"={tgr_cell}{sign}{dg}")
        c.font = FONT_BOLD; c.number_format = FMT_PCT

    for ri, dw in enumerate(spec.sens_wacc_deltas):
        rr = SENS_WACC_START_ROW + ri
        sign = "+" if dw >= 0 else ""
        wh = ws_sum.cell(row=rr, column=2, value=f"={wacc_cell}{sign}{dw}")
        wh.font = FONT_BOLD; wh.number_format = FMT_PCT
        shift_expr = f"($B{rr}-{wacc_cell})"
        eoy_terms, cf_pv_terms, last_my_df_expr = [], [], ""
        for k in range(n):
            k_cl = forecast_col_letter(k); wk_s = f"(${k_cl}$32+{shift_expr})"
            if k == 0:
                df_k = f"(1/((1+{wk_s})^IF({my_ref}=1,{stub_ref}/2,{stub_ref})))"
                eoy_k = f"(1/((1+{wk_s})^{stub_ref}))"
            else:
                df_k = f"(({'*'.join(eoy_terms)})/((1+{wk_s})^IF({my_ref}=1,0.5,1)))"
                eoy_k = f"(1/(1+{wk_s}))"
            eoy_terms.append(eoy_k); cf_pv_terms.append(f"(${k_cl}$31*{df_k})"); last_my_df_expr = df_k
        df_tv_s = f"IF(AND({my_ref}=1,{pgm_my_ref}=1),{last_my_df_expr},({'*'.join(eoy_terms)}))"
        pv_cf_sum = "+".join(cf_pv_terms)
        for ci in range(len(spec.sens_tgr_deltas)):
            c_col = SENS_MATRIX_START_COL + ci; c_ltr = _col(c_col)
            tv_wg = f"IF({mck_ref}=1,${last_cl}$24*(1-{tax_cell})*(1+{c_ltr}${SENS_TGR_HEADER_ROW})*(1-{c_ltr}${SENS_TGR_HEADER_ROW}/{ronic_ref})/($B{rr}-{c_ltr}${SENS_TGR_HEADER_ROW}),${last_cl}$30*(1+{c_ltr}${SENS_TGR_HEADER_ROW})/($B{rr}-{c_ltr}${SENS_TGR_HEADER_ROW}))"
            ws_sum.cell(row=rr, column=c_col, value=f"=({pv_cf_sum})+({tv_wg})*({df_tv_s})").number_format = FMT_NUM

    for ws in wb.worksheets:
        ws.column_dimensions["A"].width = 52
        for col_i in range(2, 15):
            ws.column_dimensions[_col(col_i)].width = 18

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
