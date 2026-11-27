"""Deterministic Market & Operational Raw-Data Simulators for DCFEval v4.

Shared identically by `dcf_engine.py`, `excel_builder.py`, and `data_renderer.py` so
Code-as-Truth Python, LibreOffice Excel formulas (`SLOPE`, `RATE`, `SUMIFS`), and
the CSV raw data exports agree to < 1e-10 with zero rounding drift.
"""

from __future__ import annotations

import datetime
import math
import random
from typing import Any

from generator.schema import TaskSpec


def price_semiannual_bond(annual_ytm: float, annual_coupon: float, years_to_maturity: float) -> float:
    """Clean bond price per 100 par with semi-annual coupons (exact integer semi-annual periods)."""
    n_per = int(round(years_to_maturity * 2))
    r = annual_ytm / 2.0
    c = (annual_coupon / 2.0) * 100.0
    if abs(r) < 1e-12:
        return c * n_per + 100.0
    pv_coupons = c * (1.0 - (1.0 + r) ** (-n_per)) / r
    pv_par = 100.0 / ((1.0 + r) ** n_per)
    return pv_coupons + pv_par


def solve_semiannual_ytm(
    clean_price_per_100: float,
    annual_coupon: float,
    years_to_maturity: float,
    redemption_per_100: float = 100.0,
) -> float:
    """Solve exact bond-equivalent semi-annual YTM/YTC matching Excel `=2*RATE(2*T, c*50, -P, FV)`."""
    n_per = int(round(years_to_maturity * 2))
    c = (annual_coupon / 2.0) * 100.0
    lo, hi = -0.05, 0.40
    for _ in range(100):
        mid = 0.5 * (lo + hi)
        if abs(mid) < 1e-12:
            val = c * n_per + redemption_per_100
        else:
            val = c * (1.0 - (1.0 + mid) ** (-n_per)) / mid + redemption_per_100 / ((1.0 + mid) ** n_per)
        if val > clean_price_per_100:
            lo = mid
        else:
            hi = mid
    return (lo + hi)  # 2 * semi-annual rate = lo + hi


def generate_peer_price_panel(spec: TaskSpec) -> dict[str, Any]:
    """Generate 157 weekly unadjusted close prices (156 weekly returns) for Market Index + all peers.

    Active peers flagged with `split_factor > 1` have pre-split raw close prices multiplied by
    `split_factor` (so dividing pre-split prices by `split_factor` recovers exact split-adjusted
    prices with zero rounding distortion!). Returns exact OLS `SLOPE` raw betas and Blume betas.
    """
    rng = random.Random(spec.seed + sum(ord(ch) for ch in spec.slug) * 131 + 9973)
    n_weeks = 157  # 156 weekly return observations (3 years)

    # Friday dates ending right before Valuation Date
    end_dt = datetime.date.fromisoformat(spec.valuation_date)
    dates = [end_dt - datetime.timedelta(days=7 * (n_weeks - 1 - k)) for k in range(n_weeks)]
    date_strs = [d.isoformat() for d in dates]

    # Market Index weekly prices
    mkt_prices = [4500.0]
    for _ in range(n_weeks - 1):
        r_m = rng.gauss(0.0022, 0.0210)
        r_m = max(-0.08, min(0.08, r_m))
        mkt_prices.append(round(mkt_prices[-1] * (1.0 + r_m), 2))
    mkt_rets = [(mkt_prices[t] / mkt_prices[t - 1]) - 1.0 for t in range(1, n_weeks)]
    m_mean = sum(mkt_rets) / len(mkt_rets)
    m_var = sum((x - m_mean) ** 2 for x in mkt_rets)

    raw_prices_by_ticker: dict[str, list[float]] = {}
    adj_prices_by_ticker: dict[str, list[float]] = {}
    raw_betas: dict[str, float] = {}
    blume_betas: dict[str, float] = {}
    corp_actions: list[dict[str, Any]] = []

    for p in spec.peers:
        # Target raw beta such that Blume (2/3)*raw + (1/3)*1 ≈ p.target_blume_beta
        target_raw = (p.target_blume_beta - 1.0 / 3.0) * 1.5
        eps = [rng.gauss(0.0, 0.018) for _ in range(n_weeks - 1)]
        # Orthogonalize eps against mkt_rets so realized OLS slope hits close to target_raw
        e_mean = sum(eps) / len(eps)
        cov_em = sum((e - e_mean) * (m - m_mean) for e, m in zip(eps, mkt_rets))
        slope_em = cov_em / max(m_var, 1e-12)
        eps_orth = [e - e_mean - slope_em * (m - m_mean) for e, m in zip(eps, mkt_rets)]

        p0 = round(rng.uniform(42.0, 210.0), 2)
        adj_p = [p0]
        for t in range(n_weeks - 1):
            r_p = 0.0005 + target_raw * mkt_rets[t] + eps_orth[t]
            r_p = max(-0.14, min(0.16, r_p))
            adj_p.append(round(adj_p[-1] * (1.0 + r_p), 2))

        # Apply exact corporate-action price adjustment factor (Forward Split, Reverse Split, or Stock Dividend)
        if abs(p.split_factor - 1.0) > 1e-6 and p.split_week_idx is not None:
            raw_p = [
                round(adj_p[k] * p.split_factor, 2) if k < p.split_week_idx else adj_p[k]
                for k in range(n_weeks)
            ]
            # Re-derive exact adjusted prices from rounded raw CSV feed so Excel/Python recovery matches to 1e-15!
            adj_p = [
                (raw_p[k] / p.split_factor) if k < p.split_week_idx else raw_p[k]
                for k in range(n_weeks)
            ]
            if p.split_factor < 1.0:
                inv_f = int(round(1.0 / p.split_factor))
                act_type = f"1-for-{inv_f} Reverse Stock Split"
                det_str = (
                    f"Board-approved 1-for-{inv_f} reverse stock split ({inv_f} old shares consolidated into 1 new share) "
                    f"effective {date_strs[p.split_week_idx]}; historical prices prior to effective date are unadjusted."
                )
            elif abs(p.split_factor - round(p.split_factor)) > 1e-6:
                pct_div = int(round((p.split_factor - 1.0) * 100))
                act_type = f"{pct_div}% Common Stock Dividend"
                det_str = (
                    f"Board-declared {pct_div}% stock dividend ({p.split_factor - 1.0:.2f} new shares issued per share held) "
                    f"effective {date_strs[p.split_week_idx]}; historical prices prior to effective date are unadjusted."
                )
            else:
                int_f = int(round(p.split_factor))
                act_type = f"{int_f}-for-1 Forward Stock Split"
                det_str = (
                    f"Board-approved {int_f}-for-1 forward stock split effective {date_strs[p.split_week_idx]}; "
                    "historical price feed prior to effective date reflects unadjusted pre-split quotation basis."
                )
            corp_actions.append({
                "ticker": p.ticker,
                "company_name": p.name,
                "effective_date": date_strs[p.split_week_idx],
                "action_type": act_type,
                "split_factor": f"{p.split_factor:.4f}".rstrip("0").rstrip("."),
                "details": det_str,
            })
        else:
            raw_p = list(adj_p)

        # Compute exact OLS SLOPE on split-adjusted weekly simple returns (matches Excel =SLOPE() to 1e-12!)
        p_rets = [(adj_p[t] / adj_p[t - 1]) - 1.0 for t in range(1, n_weeks)]
        p_mean = sum(p_rets) / len(p_rets)
        cov_pm = sum((x - p_mean) * (m - m_mean) for x, m in zip(p_rets, mkt_rets))
        raw_b = cov_pm / m_var
        blume_b = (2.0 / 3.0) * raw_b + (1.0 / 3.0) * 1.0

        raw_prices_by_ticker[p.ticker] = raw_p
        adj_prices_by_ticker[p.ticker] = adj_p
        raw_betas[p.ticker] = raw_b
        blume_betas[p.ticker] = blume_b

    # Inject realistic non-split corporate action noise rows (must NOT trigger price split adjustments!)
    non_split_peers = [p for p in spec.peers if abs(p.split_factor - 1.0) <= 1e-6][:4]
    noise_templates = [
        ("Quarterly Cash Dividend", "Regular quarterly cash dividend of $0.38/share declared; price feed reflects price-return close."),
        ("Annual General Meeting", "Shareholders ratified independent auditors and elected slate of nine directors."),
        ("Shelf Registration (Form S-3)", "Automatic mixed-securities shelf registration filed with SEC; no immediate issuance."),
        ("Share Repurchase Authorization", "Board authorized $500M open-market buyback program over 24 months."),
    ]
    for idx_n, (p_n, (act_t, det_t)) in enumerate(zip(non_split_peers, noise_templates)):
        wk_n = min(n_weeks - 10, 35 + idx_n * 28)
        corp_actions.append({
            "ticker": p_n.ticker,
            "company_name": p_n.name,
            "effective_date": date_strs[wk_n],
            "action_type": act_t,
            "split_factor": "1",
            "details": det_t,
        })
    corp_actions.sort(key=lambda r: (r["effective_date"], r["ticker"]))

    return {
        "dates": date_strs,
        "mkt_prices": mkt_prices,
        "raw_prices": raw_prices_by_ticker,
        "adj_prices": adj_prices_by_ticker,
        "raw_betas": raw_betas,
        "blume_betas": blume_betas,
        "corp_actions": corp_actions,
    }


def generate_treasury_curve_history(spec: TaskSpec) -> list[dict[str, Any]]:
    """Generate 10 business days of US Treasury Constant Maturity yields ending on Valuation Date."""
    rng = random.Random(spec.seed + sum(ord(ch) for ch in spec.slug) * 191 + 7717)
    end_dt = datetime.date.fromisoformat(spec.valuation_date)
    bdates: list[datetime.date] = []
    cur = end_dt
    while len(bdates) < 10:
        if cur.weekday() < 5:
            bdates.append(cur)
        cur -= datetime.timedelta(days=1)
    bdates.reverse()

    tenors = [
        ("1M", -0.0045), ("3M", -0.0040), ("6M", -0.0035), ("1Y", -0.0030),
        ("2Y", -0.0025), ("3Y", -0.0018), ("5Y", -0.0012), ("7Y", -0.0006),
        ("10Y", 0.0000), ("20Y", 0.0024), ("30Y", 0.0038),
    ]
    rows: list[dict[str, Any]] = []
    for idx_d, dt in enumerate(bdates):
        is_val = (idx_d == len(bdates) - 1)
        shift = 0.0 if is_val else round(rng.uniform(-0.0018, 0.0022), 4)
        rec: dict[str, Any] = {"Date": dt.isoformat()}
        for t_lbl, sp in tenors:
            y_val = round(spec.risk_free_rate + sp + shift, 4)
            rec[f"UST_{t_lbl}"] = f"{y_val:.4f}"
        rows.append(rec)
    return rows


def generate_trace_bond_trades(spec: TaskSpec) -> list[dict[str, Any]]:
    """Generate realistic FINRA TRACE bond trade log across 5 trading days ending on Valuation Date.

    For every non-floating tranche (Parent fixed/convertible notes + Acquisition PIK Mezzanine Note),
    the par-volume-weighted average clean price (`Dirty_Price_Pct_Par - Accrued_Interest_Pct_Par`)
    of `Status == 'SETTLED'` institutional block trades (`Trade_Size_Par_K >= 100`) on
    `Trade_Date == spec.valuation_date` equals the exact target `market_price_pct_par` to < 1e-10!
    """
    rng = random.Random(spec.seed + sum(ord(ch) for ch in spec.slug) * 313 + 6151)
    end_dt = datetime.date.fromisoformat(spec.valuation_date)
    bdates: list[datetime.date] = []
    cur = end_dt
    while len(bdates) < 5:
        if cur.weekday() < 5:
            bdates.append(cur)
        cur -= datetime.timedelta(days=1)
    bdates.reverse()

    instruments: list[tuple[str, str, float, float, float, float]] = []
    for idx_t, dt in enumerate(spec.debt_tranches):
        if dt.rate_type == "floating":
            continue
        cusip = f"{spec.fictional_ticker[:3].upper()}{100 + idx_t * 17:03d}A{idx_t + 1}"
        instruments.append((cusip, dt.name, dt.rate_type, dt.coupon_or_spread, dt.years_to_maturity, dt.market_price_pct_par))
    if spec.acquisition.enabled:
        acq = spec.acquisition
        cusip = f"{spec.fictional_ticker[:3].upper()}901P1"
        instruments.append((
            cusip,
            "Acquisition Senior Subordinated PIK Mezzanine Note",
            "pik_mezzanine",
            acq.pik_cash_coupon + acq.pik_accrual_rate,
            acq.pik_years_to_maturity,
            acq.pik_market_price_pct_par,
        ))

    rows: list[dict[str, Any]] = []
    tid = 80001
    for cusip, name, rtype, cpn, ytm_yrs, target_clean in instruments:
        # Accrued interest (% of par) accrued over ~65-115 days on semi-annual basis
        base_accrued = round((cpn * 100.0) * rng.uniform(0.16, 0.36), 4)
        for idx_d, d_obj in enumerate(bdates):
            d_str = d_obj.isoformat()
            is_val = (idx_d == len(bdates) - 1)
            accrued_d = round(base_accrued + (cpn * 100.0 / 360.0) * idx_d, 4)

            if is_val:
                # 6 valid SETTLED institutional block trades (>= $100K par) whose exact par-weighted clean VWAP == target_clean!
                sizes = [rng.choice([250, 500, 750, 1000, 1500, 2000]) for _ in range(6)]
                offsets = [round(rng.uniform(-0.35, 0.35), 4) for _ in range(5)]
                # Exact last offset so sum(size_i * clean_i) / sum(size_i) == target_clean
                weighted_err = sum(sz * off for sz, off in zip(sizes[:5], offsets))
                last_off = -weighted_err / sizes[5]
                # Ensure exact 6-decimal representation preserves 1e-10 VWAP accuracy
                clean_prices = [round(target_clean + off, 4) for off in offsets]
                rem_num = target_clean * sum(sizes) - sum(sz * cp for sz, cp in zip(sizes[:5], clean_prices))
                last_clean = rem_num / sizes[5]
                clean_prices.append(last_clean)

                for k_tr, (sz, cp) in enumerate(zip(sizes, clean_prices)):
                    dirty_p = cp + accrued_d
                    rows.append({
                        "Trade_ID": f"TR-{tid}",
                        "Trade_Date": d_str,
                        "CUSIP": cusip,
                        "Instrument_Name": name,
                        "Rate_Type": rtype,
                        "Stated_Annual_Coupon": f"{cpn:.4f}",
                        "Coupon_Freq": "2",
                        "Remaining_Yrs": f"{ytm_yrs:.1f}",
                        "Trade_Size_Par_K": f"{sz}",
                        "Side": rng.choice(["BUY", "SELL", "INTERDEALER"]),
                        "Status": "SETTLED",
                        "Accrued_Interest_Pct_Par": f"{accrued_d:.4f}",
                        "Dirty_Price_Pct_Par": f"{dirty_p:.6f}",
                    })
                    tid += 1

                # Inject Valuation-Date NOISE prints (retail odd-lots < $100K AND cancelled/reversed error prints!)
                for noise_kind in ("ODD_LOT_1", "ODD_LOT_2", "CANCELLED", "CORRECTION_REVERSAL"):
                    if noise_kind.startswith("ODD_LOT"):
                        sz_n = rng.choice([15, 25, 45, 75])
                        st_n = "SETTLED"
                        cp_n = target_clean + rng.choice([-2.85, -1.95, 2.35, 3.10])
                    else:
                        sz_n = rng.choice([500, 1250, 2500])
                        st_n = noise_kind
                        cp_n = target_clean + rng.choice([-6.50, -4.75, 5.20, 7.15])
                    rows.append({
                        "Trade_ID": f"TR-{tid}",
                        "Trade_Date": d_str,
                        "CUSIP": cusip,
                        "Instrument_Name": name,
                        "Rate_Type": rtype,
                        "Stated_Annual_Coupon": f"{cpn:.4f}",
                        "Coupon_Freq": "2",
                        "Remaining_Yrs": f"{ytm_yrs:.1f}",
                        "Trade_Size_Par_K": f"{sz_n}",
                        "Side": rng.choice(["BUY", "SELL"]),
                        "Status": st_n,
                        "Accrued_Interest_Pct_Par": f"{accrued_d:.4f}",
                        "Dirty_Price_Pct_Par": f"{cp_n + accrued_d:.6f}",
                    })
                    tid += 1
            else:
                # Prior 4 business days (stale pre-Valuation-Date market prints, shifted by 0.8-2.4 pts!)
                day_shift = rng.choice([-1.85, -1.20, 1.15, 1.95])
                for _ in range(5):
                    sz_p = rng.choice([50, 250, 500, 1000])
                    cp_p = target_clean + day_shift + rng.uniform(-0.4, 0.4)
                    rows.append({
                        "Trade_ID": f"TR-{tid}",
                        "Trade_Date": d_str,
                        "CUSIP": cusip,
                        "Instrument_Name": name,
                        "Rate_Type": rtype,
                        "Stated_Annual_Coupon": f"{cpn:.4f}",
                        "Coupon_Freq": "2",
                        "Remaining_Yrs": f"{ytm_yrs:.1f}",
                        "Trade_Size_Par_K": f"{sz_p}",
                        "Side": rng.choice(["BUY", "SELL", "INTERDEALER"]),
                        "Status": "SETTLED",
                        "Accrued_Interest_Pct_Par": f"{accrued_d:.4f}",
                        "Dirty_Price_Pct_Par": f"{cp_p + accrued_d:.6f}",
                    })
                    tid += 1

    # Shuffle deterministically within each Trade_Date so agent can't slice last N rows blindly
    rng.shuffle(rows)
    rows.sort(key=lambda r: (r["Trade_Date"], r["Trade_ID"]))
    return rows


def generate_raw_operating_ledger(spec: TaskSpec) -> list[dict[str, Any]]:
    """Generate ~420 granular FY2025 operational records (SKUs / Cohorts / Facilities).

    Includes realistic ERP noise rows (`Divested_Hardware_Unit`, `Free_Pilot_Unbilled`,
    `Churned_Prior_Year`, `VOIDED_INVOICE`, `INTERCOMPANY_TRANSFER`) that MUST be excluded
    so `Status == 'Continuing'` aggregates identically to each segment's `base_driver_a`,
    `base_driver_b`, and `base_utilization`.
    """
    rng = random.Random(spec.seed + sum(ord(ch) for ch in spec.slug) * 257 + 4421)
    rows: list[dict[str, Any]] = []
    regions = ["North_America", "EMEA", "APAC"]
    quarters = ["Q1_2025", "Q2_2025", "Q3_2025", "Q4_2025"]
    channels = ["Direct_Enterprise", "Channel_Partner", "OEM_Embedded"]
    rec_id = 1001

    def _split_exact(total: float, weights: list[float], digits: int = 4) -> list[float]:
        s_w = sum(weights)
        norm = [w / s_w for w in weights]
        parts = [round(total * w, digits) for w in norm[:-1]]
        parts.append(round(total - sum(parts), digits))
        return parts

    for s_idx, seg in enumerate(spec.segments):
        if seg.driver_type == "volume_price":
            # 36 continuing quarter x region x channel rows summing EXACTLY to base_driver_a and local rev M
            n_cells = 36
            w_cells = [rng.uniform(0.5, 1.6) for _ in range(n_cells)]
            vol_parts = _split_exact(seg.base_driver_a, w_cells, 4)
            tot_rev_loc = seg.base_driver_a * seg.base_driver_b / seg.unit_scale
            rev_weights = [v * rng.uniform(0.90, 1.10) for v in vol_parts]
            rev_parts = _split_exact(tot_rev_loc, rev_weights, 4)
            k = 0
            for q in quarters:
                for reg in regions:
                    for ch in channels:
                        rows.append({
                            "Record_ID": f"OP-{rec_id}",
                            "Segment": seg.name,
                            "Driver_Type": seg.driver_type,
                            "Period": q,
                            "Region": reg,
                            "SKU_or_Cohort": f"{seg.name.split()[0]}_{reg[:2]}_{ch[:3]}_{q[:2]}",
                            "Status": "Continuing",
                            "Local_Currency": seg.local_currency,
                            "Primary_Volume_or_Customers_or_Cap": f"{vol_parts[k]:.4f}",
                            "Utilized_Units_M": "",
                            "Local_Revenue_or_ARR_M": f"{rev_parts[k]:.4f}",
                        })
                        rec_id += 1
                        k += 1
            # Noise rows: Divested Hardware Unit, Free Pilot, Voided Invoices, Intercompany Transfers
            noise_defs = [
                ("Divested_Hardware_Unit", 0.045, 0.040),
                ("Free_Pilot_Unbilled", 0.032, 0.000),
                ("VOIDED_INVOICE", 0.028, 0.026),
                ("INTERCOMPANY_TRANSFER", 0.036, 0.034),
            ]
            for n_status, v_fac, r_fac in noise_defs:
                for q in quarters[:3]:
                    rows.append({
                        "Record_ID": f"OP-{rec_id}",
                        "Segment": seg.name,
                        "Driver_Type": seg.driver_type,
                        "Period": q,
                        "Region": rng.choice(regions),
                        "SKU_or_Cohort": f"{n_status[:10]}_{q[:2]}",
                        "Status": n_status,
                        "Local_Currency": seg.local_currency,
                        "Primary_Volume_or_Customers_or_Cap": f"{round(seg.base_driver_a * v_fac / 3.0, 4):.4f}",
                        "Utilized_Units_M": "",
                        "Local_Revenue_or_ARR_M": f"{round(tot_rev_loc * r_fac / 3.0, 4):.4f}",
                    })
                    rec_id += 1

        elif seg.driver_type == "customer_arpu":
            # 27 active Q4_2025 customer cohorts (3 tiers x 3 regions x 3 verticals) summing EXACTLY to base_driver_a & ARR
            tiers = ["Enterprise", "Mid_Market", "Commercial"]
            verticals = ["Core", "Regulated", "Strategic"]
            w_c = [rng.uniform(0.5, 1.5) for _ in range(27)]
            cust_parts = _split_exact(seg.base_driver_a, w_c, 4)
            tot_arr_loc = seg.base_driver_a * seg.base_driver_b / seg.unit_scale
            arr_w = [c * rng.uniform(0.85, 1.25) for c in cust_parts]
            arr_parts = _split_exact(tot_arr_loc, arr_w, 4)
            k = 0
            for tr in tiers:
                for reg in regions:
                    for vert in verticals:
                        rows.append({
                            "Record_ID": f"OP-{rec_id}",
                            "Segment": seg.name,
                            "Driver_Type": seg.driver_type,
                            "Period": "Q4_2025_Ending",
                            "Region": reg,
                            "SKU_or_Cohort": f"{tr}_{reg}_{vert}",
                            "Status": "Continuing",
                            "Local_Currency": seg.local_currency,
                            "Primary_Volume_or_Customers_or_Cap": f"{cust_parts[k]:.4f}",
                            "Utilized_Units_M": "",
                            "Local_Revenue_or_ARR_M": f"{arr_parts[k]:.4f}",
                        })
                        rec_id += 1
                        k += 1
            for n_status, c_fac, a_fac in [
                ("Free_Pilot_Unbilled", 0.065, 0.0),
                ("Churned_Prior_Year", 0.048, 0.0),
                ("VOIDED_INVOICE", 0.022, 0.021),
                ("INTERCOMPANY_TRANSFER", 0.018, 0.017),
            ]:
                for reg in regions:
                    rows.append({
                        "Record_ID": f"OP-{rec_id}",
                        "Segment": seg.name,
                        "Driver_Type": seg.driver_type,
                        "Period": "Q4_2025_Ending",
                        "Region": reg,
                        "SKU_or_Cohort": f"{n_status[:10]}_{reg}",
                        "Status": n_status,
                        "Local_Currency": seg.local_currency,
                        "Primary_Volume_or_Customers_or_Cap": f"{round(seg.base_driver_a * c_fac / 3.0, 4):.4f}",
                        "Utilized_Units_M": "",
                        "Local_Revenue_or_ARR_M": f"{round(tot_arr_loc * a_fac / 3.0, 4):.4f}",
                    })
                    rec_id += 1

        else:  # capacity_util
            # 18 active plants/lines summing EXACTLY to base_driver_a, utilized, and local rev
            w_p = [rng.uniform(0.6, 1.5) for _ in range(18)]
            cap_parts = _split_exact(seg.base_driver_a, w_p, 4)
            tot_util_units = seg.base_driver_a * seg.base_utilization
            u_w = [cp * rng.uniform(0.93, 1.07) for cp in cap_parts]
            util_parts = _split_exact(tot_util_units, u_w, 4)
            tot_rev_loc = tot_util_units * seg.base_driver_b / seg.unit_scale
            r_w = [up * rng.uniform(0.93, 1.07) for up in util_parts]
            rev_parts = _split_exact(tot_rev_loc, r_w, 4)
            for idx_p in range(18):
                reg = regions[idx_p % 3]
                rows.append({
                    "Record_ID": f"OP-{rec_id}",
                    "Segment": seg.name,
                    "Driver_Type": seg.driver_type,
                    "Period": "FY2025_FullYear",
                    "Region": reg,
                    "SKU_or_Cohort": f"Facility_{idx_p + 1:02d}_{reg}",
                    "Status": "Continuing",
                    "Local_Currency": seg.local_currency,
                    "Primary_Volume_or_Customers_or_Cap": f"{cap_parts[idx_p]:.4f}",
                    "Utilized_Units_M": f"{util_parts[idx_p]:.4f}",
                    "Local_Revenue_or_ARR_M": f"{rev_parts[idx_p]:.4f}",
                })
                rec_id += 1
            for n_status, fac in [("Divested_Hardware_Unit", 0.06), ("INTERCOMPANY_TRANSFER", 0.04), ("VOIDED_INVOICE", 0.025)]:
                for reg in regions[:2]:
                    rows.append({
                        "Record_ID": f"OP-{rec_id}",
                        "Segment": seg.name,
                        "Driver_Type": seg.driver_type,
                        "Period": "FY2025_FullYear",
                        "Region": reg,
                        "SKU_or_Cohort": f"Fac_{n_status[:8]}_{reg}",
                        "Status": n_status,
                        "Local_Currency": seg.local_currency,
                        "Primary_Volume_or_Customers_or_Cap": f"{round(seg.base_driver_a * fac / 2.0, 4):.4f}",
                        "Utilized_Units_M": f"{round(tot_util_units * fac / 2.0, 4):.4f}",
                        "Local_Revenue_or_ARR_M": f"{round(tot_rev_loc * fac / 2.0, 4):.4f}",
                    })
                    rec_id += 1

    rng.shuffle(rows)
    rows.sort(key=lambda r: r["Record_ID"])
    return rows
