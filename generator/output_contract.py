"""Single source of truth for DCFEval v5 Output Contract (`Valuation_Summary` + `Three_Statement_Summary`)."""

from __future__ import annotations

from openpyxl.utils import get_column_letter

SUMMARY_SHEET = "Valuation_Summary"
THREE_STMT_SHEET = "Three_Statement_Summary"

INPUT_CELLS = {
    "risk_free_rate": "B4",
    "equity_risk_premium": "B5",
    "terminal_growth_rate": "B6",
    "exit_ebitda_multiple": "B7",
    "seg0_growth_shock": "B8",
}

WACC_CELLS = {
    "blended_tax_rate": "B10",
    "median_unlevered_beta": "B11",
    "terminal_relevered_beta": "B12",
    "terminal_cost_of_equity": "B13",
    "pretax_cost_of_debt": "B14",
    "aftertax_cost_of_debt": "B15",
    "terminal_wacc": "B16",
}

FORECAST_START_COL = 3
FORECAST_HEADER_ROW = 19
FORECAST_ROWS = {
    "revenue": 20,
    "gross_profit": 21,
    "ebitda": 22,
    "total_da": 23,
    "ebit": 24,
    "nol_used": 25,
    "cash_taxes": 26,
    "nopat": 27,
    "capex": 28,
    "delta_nwc": 29,
    "ufcf_full_year": 30,
    "ufcf_discounted_basis": 31,
    "annual_wacc": 32,
    "discount_periods": 33,
    "discount_factors": 34,
    "pv_ufcf": 35,
}

VALUATION_CELLS = {
    "pgm_sum_pv_ufcf": "B39",
    "pgm_tv": "B40",
    "pgm_pv_tv": "B41",
    "pgm_ev": "B42",
    "implied_exit_multiple_from_pgm": "B43",
    "pgm_excess_cash_and_st": "B44",
    "pgm_associates": "B45",
    "pgm_debt_in_bridge": "B46",
    "pgm_nci_in_bridge": "B47",
    "pgm_other_debt_like": "B48",
    "pgm_equity_value": "B49",
    "pgm_diluted_shares_m": "B50",
    "pgm_implied_share_price_rc": "B51",
    "pgm_implied_share_price_out": "B52",
    "exit_sum_pv_ufcf": "C39",
    "exit_tv": "C40",
    "exit_pv_tv": "C41",
    "exit_ev": "C42",
    "implied_tgr_from_exit": "C43",
    "exit_excess_cash_and_st": "C44",
    "exit_associates": "C45",
    "exit_debt_in_bridge": "C46",
    "exit_nci_in_bridge": "C47",
    "exit_other_debt_like": "C48",
    "exit_equity_value": "C49",
    "exit_diluted_shares_m": "C50",
    "exit_implied_share_price_rc": "C51",
    "exit_implied_share_price_out": "C52",
}

SENS_TGR_HEADER_ROW = 55       # C55:G55
SENS_WACC_START_ROW = 56       # B56:B60
SENS_MATRIX_START_COL = 3      # C56:G60
SENS_SIZE = 5

# Three_Statement_Summary Output Contract (Cols C..C+N-1 = FY1E..FYNE)
TS_HEADER_ROW = 4
TS_ROWS = {
    "ebit": 5,
    "cash_interest_expense": 6,
    "pik_interest_expense": 7,
    "noncash_debt_cost_amort": 8,
    "interest_income": 9,
    "ebt": 10,
    "levered_cash_taxes": 11,
    "deferred_tax_expense": 12,
    "net_income": 13,
    "cfo": 15,
    "cfi": 16,
    "cff": 17,
    "net_change_in_cash": 18,
    "ending_cash": 20,
    "ending_net_ppe": 21,
    "ending_intangibles": 22,
    "ending_goodwill": 23,
    "ending_dta": 24,
    "total_assets": 25,
    "ending_revolver": 27,
    "ending_debt_carrying": 28,
    "ending_dtl": 29,
    "total_liabilities": 30,
    "ending_common_apic": 31,
    "ending_retained_earnings": 32,
    "total_equity": 33,
    "total_liab_and_equity": 34,
    "balance_check": 35,
}


def forecast_col_letter(year_idx: int) -> str:
    return get_column_letter(FORECAST_START_COL + year_idx)
