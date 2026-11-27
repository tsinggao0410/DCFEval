"""Programmatic, scalable TaskSpec synthesizer v5 (Full Wall Street Buy-Side Mastery).

Synthesizes scale-safe institutional DCF + 3-Statement + M&A PPA + International Tax tasks:
  - Jan 1, 2026 Cash-Free Debt-Free Stock Acquisition (ASC 805 PPA non-tax-deductible
    PP&E & Intangible step-ups -> Acquisition DTL + PPA Goodwill + Phased Synergies + Y1 Integration)
  - Ring-Fenced Domestic (US) vs. Foreign Subsidiary (`SubCo`) Taxation
  - Senior Subordinated PIK Mezzanine Note + IRC Section 163(j) 30% Interest Cap + DTA
  - 3-year raw weekly peer prices + noisy corporate actions -> split-adj OLS SLOPE + Blume beta
  - Semi-annual Bond Price -> YTM (`2*RATE`) for WACC Kd vs. Stated Coupon for IS Cash Interest
  - 3-Tier TLB Leverage Pricing Grid + Book vs. Tax IRS Bonus Depreciation + ASC 842 Lease PV
"""

from __future__ import annotations

import math
import random
from typing import Any, Literal

from generator.dcf_engine import solve_dcf
from generator.market_sim import price_semiannual_bond
from generator.schema import (
    AcquisitionSpec,
    DebtTranche,
    GuidanceRevision,
    HistoricalYear,
    IntangibleTranche,
    OptionTranche,
    PeerComp,
    Q1ActualsSpec,
    SegmentSpec,
    SubCoSpec,
    TaskSpec,
)

COMPANY_PREFIXES = [
    "Helios", "Aurelia", "Vanguard", "Meridian", "Kestrel", "Boreal",
    "Solstice", "Cobalt", "Stratos", "Veridian", "Alcyon", "Cinder",
    "Orbis", "Nexa", "Tecton", "Valence", "Arcturus", "Sable",
    "Caldera", "Lumen", "Pyxis", "Corvus", "Altair", "Vesper",
]

TARGET_PREFIXES = [
    "NovaCore", "StrataLink", "QuantumGrid", "Veloce", "Aethel", "Cortexa",
    "Solvex", "Hyperion", "Kinetix", "Arboris", "Zentrix", "Veritas",
]

ASSOC_PREFIXES = [
    "Norda", "Vexel", "Altra", "Solara", "Kova", "Brevia",
    "Talis", "Miras", "Calyx", "Orlan", "Vanta", "Zelix",
]

FOREIGN_JURISDICTIONS = [
    # (jurisdiction, statutory_tax_rate, sov_default_spread, eq_bond_vol_ratio, local_ccy, fx_to_usd)
    ("Ireland", 0.1500, 0.0045, 1.35, "EUR", 1.0850),
    ("United Kingdom", 0.2500, 0.0055, 1.35, "GBP", 1.2650),
    ("Mexico", 0.3000, 0.0125, 1.50, "MXN", 0.0580),
    ("Brazil", 0.3400, 0.0185, 1.50, "BRL", 0.2000),
    ("India", 0.2517, 0.0110, 1.45, "INR", 0.0120),
    ("Poland", 0.1900, 0.0085, 1.40, "PLN", 0.2520),
    ("Italy", 0.2790, 0.0095, 1.40, "EUR", 1.0850),
    ("Singapore", 0.1700, 0.0035, 1.30, "SGD", 0.7450),
]

SECTOR_SUFFIXES: dict[str, list[str]] = {
    "Industrial Automation": ["Precision Robotics Corp.", "Industrial Systems Inc."],
    "Enterprise Cloud SaaS": ["Cloudware Inc.", "Enterprise Platforms Corp."],
    "MedTech Devices": ["Surgical Technologies Inc.", "MedSystems Corp."],
    "Specialty Semiconductors": ["Microelectronics Corp.", "Silicon Solutions Inc."],
    "Global Consumer Brand": ["Apparel & Lifestyle Group", "Consumer Brands Corp."],
    "Commercial Biopharma": ["Therapeutics Inc.", "BioSciences Corp."],
    "Clean Energy Infrastructure": ["Grid Power Holdings", "CleanEnergy Partners"],
    "Cloud Cybersecurity": ["CyberDefense Systems Inc.", "ZeroTrust Networks Corp."],
    "Rail Logistics & Freight": ["Freightways Corp.", "Intermodal Logistics Inc."],
    "Specialty Chemicals": ["Materials & Water Tech Corp.", "Specialty Chem Inc."],
    "Digital Commerce Platform": ["Digital Travel Holdings", "Commerce Network Inc."],
    "Precision Diagnostics": ["Life Sciences Instruments", "Analytical Bio Corp."],
    "Heavy Equipment Manufacturing": ["Heavy Machinery Corp.", "EarthWorks Industries"],
    "EDA Software & IP": ["Design Automation Inc.", "Semiconductor IP Corp."],
    "Membership Retail": ["Warehouse Clubs Corp.", "Wholesale Retail Group"],
}

SEGMENT_TEMPLATES: dict[str, list[tuple[str, Literal["volume_price", "customer_arpu", "capacity_util"]]]] = {
    "Industrial Automation": [("Autonomous Motion Systems", "volume_price"), ("Factory Telemetry Software", "customer_arpu"), ("Process Control Hardware", "capacity_util")],
    "Enterprise Cloud SaaS": [("Core Workflow Cloud", "customer_arpu"), ("Analytics & AI Modules", "customer_arpu"), ("Enterprise Integration Services", "volume_price")],
    "MedTech Devices": [("Orthopedic Implants", "volume_price"), ("Robotic Surgical Consoles", "volume_price"), ("Connected Monitoring Subscriptions", "customer_arpu")],
    "Specialty Semiconductors": [("Analog Power Management", "volume_price"), ("Embedded Processing MCUs", "capacity_util"), ("Automotive Sensor Modules", "volume_price")],
    "Global Consumer Brand": [("Performance Footwear", "volume_price"), ("Technical Apparel", "volume_price"), ("Direct-to-Consumer Membership", "customer_arpu")],
    "Commercial Biopharma": [("Immunology Biologics", "volume_price"), ("Oncology Franchise", "volume_price"), ("Rare Disease Therapies", "volume_price")],
    "Clean Energy Infrastructure": [("Utility-Scale Solar & Wind", "capacity_util"), ("Grid Battery Storage", "volume_price"), ("Commercial PPA Services", "customer_arpu")],
    "Cloud Cybersecurity": [("Zero-Trust Network Security", "customer_arpu"), ("Cloud Workload Protection", "customer_arpu"), ("Hardware Firewall Appliances", "volume_price")],
    "Rail Logistics & Freight": [("Intermodal Container Freight", "volume_price"), ("Bulk Industrial Rail", "capacity_util"), ("Supply-Chain SaaS Dispatch", "customer_arpu")],
    "Specialty Chemicals": [("Industrial Water Treatment", "volume_price"), ("Institutional Hygiene Solutions", "customer_arpu"), ("Performance Polymers", "capacity_util")],
    "Digital Commerce Platform": [("Merchant Accommodations", "volume_price"), ("Connected Mobility & Air", "volume_price"), ("Partner SaaS Tools", "customer_arpu")],
    "Precision Diagnostics": [("Mass Spectrometry Systems", "volume_price"), ("Clinical Assay Consumables", "volume_price"), ("Lab Informatics Subscriptions", "customer_arpu")],
    "Heavy Equipment Manufacturing": [("Construction Machinery", "volume_price"), ("Resource Mining Fleets", "capacity_util"), ("Aftermarket Parts & Telematics", "customer_arpu")],
    "EDA Software & IP": [("Design Verification Suites", "customer_arpu"), ("Silicon IP Licensing", "volume_price"), ("Hardware Emulation Systems", "volume_price")],
    "Membership Retail": [("Core Warehouse Merchandise", "volume_price"), ("Private-Label Consumables", "volume_price"), ("Annual Paid Memberships", "customer_arpu")],
}

PEER_PREFIXES = [
    "Apex", "Vertex", "Nova", "Omni", "Crest", "Atlas",
    "Titan", "Prism", "Zenith", "Vector", "Orion", "Aegis",
    "Krona", "Solis", "Vektor", "Halcyon",
]
PEER_CURRENCIES = [("USD", 1.0), ("EUR", 1.085), ("GBP", 1.265), ("CHF", 1.120)]
TSR_MULTIPLIER_TABLE = [(60, 1.20), (65, 1.30), (70, 1.40), (75, 1.50), (55, 1.10), (45, 0.90)]


def _r(val: float, digits: int = 4) -> float:
    return round(float(val), digits)


def _clamp(val: float, lo: float, hi: float) -> float:
    return max(lo, min(hi, val))


def synthesize_task_spec(
    baseline: dict[str, Any],
    index: int,
    tier: Literal[1, 2, 3],
    seed: int,
) -> TaskSpec:
    last_err: Exception | None = None
    for attempt in range(12):
        try:
            return _synthesize_task_spec_once(
                baseline=baseline, index=index, tier=tier, seed=seed + attempt * 104729,
            )
        except (AssertionError, ValueError, ZeroDivisionError) as exc:
            last_err = exc
    raise RuntimeError(f"Failed to synthesize valid v5 TaskSpec for index={index} tier={tier}: {last_err}") from last_err


def _synthesize_task_spec_once(
    baseline: dict[str, Any],
    index: int,
    tier: Literal[1, 2, 3],
    seed: int,
) -> TaskSpec:
    rng = random.Random(seed + index * 7919)

    sector = baseline["sector"]
    prefix = COMPANY_PREFIXES[index % len(COMPANY_PREFIXES)]
    suffix_choices = SECTOR_SUFFIXES.get(sector, ["Industries Corp.", "Holdings Inc."])
    company_name = f"{prefix} {suffix_choices[index % len(suffix_choices)]}"
    if index >= len(COMPANY_PREFIXES):
        company_name = f"{prefix} {index // len(COMPANY_PREFIXES) + 1} {suffix_choices[index % len(suffix_choices)]}"
    slug = f"dcf_{index + 1:02d}_{prefix.lower()}_{sector.lower().split()[0]}"
    fictional_ticker = (prefix[:3] + sector.split()[0][0]).upper()

    scale_k = _r(rng.uniform(0.72, 1.62), 3)
    share_m_scale = _r(rng.uniform(0.78, 1.42), 3)

    if tier == 1:
        forecast_years = 5
        elapsed_frac = 0.25
        stub_fraction = 0.75
        valuation_date = "2026-03-31"
        interim_label = "Q1 2026"
        mid_year = True
        pgm_tv_midyear = False
        enable_nol = True
        enable_acq = True
        enable_sec163j = True
        use_mckinsey_tv = (index % 3 == 2)
        has_conv_debt = True
        conv_debt_mode: Literal["convertible_physical", "convertible_nss"] = "convertible_nss" if (index % 3 != 2) else "convertible_physical"
        has_conv_pref = (index % 3 == 0)
        has_subseq_events = True
        has_cap_ceiling = False
        delever_wacc = (index % 3 == 0)
        enable_subco = (index % 3 != 2)
        enable_fx_seg = False
        enable_op_lease_cap = (index % 3 != 1)
        enable_rd_cap = True
        rd_amort_life = 3
        enable_def_rev_waterfall = (index % 3 != 2)
        n_peers = 10
        interseg_elim_pct = _r(-rng.uniform(0.015, 0.028), 4)
        currency, fx_to_usd, report_px_usd = "USD", 1.0, False
        share_unit_raw: Literal["millions", "thousands"] = "thousands"
        debt_beta = _r(rng.uniform(0.12, 0.18), 3)
    elif tier == 2:
        forecast_years = rng.choice([5, 6])
        elapsed_frac = rng.choice([0.25, 0.50])
        stub_fraction = 1.0 - elapsed_frac
        valuation_date = "2026-03-31" if elapsed_frac == 0.25 else "2026-06-30"
        interim_label = "Q1 2026" if elapsed_frac == 0.25 else "H1 2026"
        mid_year = True
        pgm_tv_midyear = True
        enable_nol = True
        enable_acq = True
        enable_sec163j = True
        use_mckinsey_tv = (index % 2 == 1)
        has_conv_debt = True
        conv_debt_mode = "convertible_nss" if (index % 3 != 2) else "convertible_physical"
        has_conv_pref = True
        has_subseq_events = True
        has_cap_ceiling = True
        delever_wacc = True
        enable_subco = True
        enable_fx_seg = True
        enable_op_lease_cap = (index % 12 != 5)
        enable_rd_cap = (index % 12 != 4)
        rd_amort_life = 4
        enable_def_rev_waterfall = (index % 12 != 7)
        n_peers = 11
        interseg_elim_pct = _r(-rng.uniform(0.020, 0.036), 4)
        currency, fx_to_usd, report_px_usd = "USD", 1.0, False
        share_unit_raw = "thousands"
        debt_beta = _r(rng.uniform(0.15, 0.24), 3)
    else:
        forecast_years = rng.choice([6, 7])
        elapsed_frac = rng.choice([0.25, 0.50])
        stub_fraction = 1.0 - elapsed_frac
        valuation_date = "2026-03-31" if elapsed_frac == 0.25 else "2026-06-30"
        interim_label = "Q1 2026" if elapsed_frac == 0.25 else "H1 2026"
        mid_year = True
        pgm_tv_midyear = True
        enable_nol = True
        enable_acq = True
        enable_sec163j = True
        use_mckinsey_tv = (index % 4 != 2)
        has_conv_debt = True
        conv_debt_mode = "convertible_nss" if (index % 3 != 2) else "convertible_physical"
        has_conv_pref = True
        has_subseq_events = True
        has_cap_ceiling = True
        delever_wacc = True
        enable_subco = True
        enable_fx_seg = True
        enable_op_lease_cap = True
        enable_rd_cap = (index % 12 != 10)
        rd_amort_life = 4
        enable_def_rev_waterfall = (index % 12 != 11)
        n_peers = 12
        interseg_elim_pct = _r(-rng.uniform(0.022, 0.042), 4)
        if index % 2 == 0:
            currency, fx_to_usd = rng.choice([("EUR", 1.085), ("GBP", 1.265), ("CHF", 1.120)])
            report_px_usd = True
        else:
            currency, fx_to_usd, report_px_usd = "USD", 1.0, False
        share_unit_raw = "thousands"
        debt_beta = _r(rng.uniform(0.18, 0.28), 3)

    base_fy = 2025
    raw_years = baseline["years"]
    n_hist = len(raw_years)
    hist_start_fy = base_fy - n_hist + 1

    historical: list[HistoricalYear] = []
    for idx_y, ry in enumerate(raw_years):
        fy = hist_start_fy + idx_y
        cont_rev = _r(ry["revenue"] * scale_k, 2)
        gm_raw = _clamp(1.0 - (ry["cogs"] / max(ry["revenue"], 1.0)), 0.36, 0.85)
        cont_cogs = _r(cont_rev * (1.0 - gm_raw), 2)

        disc_rev = _r(cont_rev * rng.uniform(0.045, 0.095), 2) if idx_y >= n_hist - 2 else 0.0
        disc_cogs = _r(disc_rev * rng.uniform(0.55, 0.72), 2) if disc_rev > 0 else 0.0

        rd_ratio = _clamp(ry["rd"] / max(ry["revenue"], 1.0), 0.025, 0.20)
        sm_ratio = _clamp(ry["sm"] / max(ry["revenue"], 1.0), 0.06, 0.21)
        ga_ratio = _clamp(ry["ga"] / max(ry["revenue"], 1.0), 0.045, 0.11)
        max_opex_r = gm_raw - rng.uniform(0.25, 0.32)
        if (rd_ratio + sm_ratio + ga_ratio) > max_opex_r and max_opex_r > 0.10:
            shrink = max_opex_r / (rd_ratio + sm_ratio + ga_ratio)
            rd_ratio *= shrink; sm_ratio *= shrink; ga_ratio *= shrink

        cont_rd = _r(cont_rev * rd_ratio, 2)
        cont_sm = _r(cont_rev * sm_ratio, 2)
        cont_ga = _r(cont_rev * ga_ratio, 2)
        rd_ot = _r(cont_rev * rng.uniform(0.008, 0.022), 2) if idx_y == n_hist - 1 else 0.0
        sm_ot = _r(cont_rev * rng.uniform(0.006, 0.016), 2) if (tier >= 2 and idx_y == n_hist - 1) else 0.0
        ga_ot = _r(cont_rev * rng.uniform(0.010, 0.025), 2) if idx_y >= n_hist - 2 else 0.0
        disc_rd = _r(disc_rev * 0.05, 2) if disc_rev > 0 else 0.0
        disc_sm = _r(disc_rev * 0.09, 2) if disc_rev > 0 else 0.0
        disc_ga = _r(disc_rev * 0.06, 2) if disc_rev > 0 else 0.0

        da = _r(_clamp(ry["da"] / max(ry["revenue"], 1.0), 0.03, 0.12) * cont_rev, 2)
        capex = _r(_clamp(ry["capex"] / max(ry["revenue"], 1.0), 0.03, 0.12) * cont_rev, 2)
        ar = _r(_clamp(ry["ar"] / max(ry["revenue"], 1.0), 0.08, 0.22) * cont_rev, 2)
        inv = _r(_clamp(ry["inventory"] / max(ry["cogs"], 1.0), 0.0, 0.32) * cont_cogs, 2)
        oca = _r(_clamp(ry["other_ca"] / max(ry["revenue"], 1.0), 0.020, 0.060) * cont_rev, 2)
        ap = _r(_clamp(ry["ap"] / max(ry["cogs"], 1.0), 0.09, 0.26) * cont_cogs, 2)
        acc = _r(_clamp(ry["accrued_liab"] / max(ry["revenue"], 1.0), 0.040, 0.125) * cont_rev, 2)
        def_rev = _r(_clamp(ry["deferred_rev"] / max(ry["revenue"], 1.0), 0.0, 0.24) * cont_rev, 2)
        net_ppe = _r(_clamp(ry["net_ppe"] * scale_k, cont_rev * 0.20, cont_rev * 0.62), 2)
        cash = _r(max(cont_rev * 0.22, ry["cash"] * scale_k), 2)
        rest_cash = _r(cash * rng.uniform(0.10, 0.20), 2)
        st_debt = _r(max(cont_rev * 0.03, ry["st_debt"] * scale_k), 2)
        lt_debt = _r(max(cont_rev * 0.22, ry["lt_debt"] * scale_k), 2)

        historical.append(
            HistoricalYear(
                year=fy, revenue_gaap=_r(cont_rev + disc_rev, 2), disc_ops_revenue=disc_rev,
                cogs_gaap=_r(cont_cogs + disc_cogs, 2), disc_ops_cogs=disc_cogs,
                rd_gaap_ex_da=_r(cont_rd + rd_ot + disc_rd, 2), rd_one_time=rd_ot, disc_ops_rd=disc_rd,
                sm_gaap_ex_da=_r(cont_sm + sm_ot + disc_sm, 2), sm_one_time=sm_ot, disc_ops_sm=disc_sm,
                ga_gaap_ex_da=_r(cont_ga + ga_ot + disc_ga, 2), ga_one_time=ga_ot, disc_ops_ga=disc_ga,
                da=da, capex=capex, ar=ar, inventory=inv, other_ca=oca, ap=ap,
                accrued_liab=acc, deferred_rev=def_rev, net_ppe=net_ppe, cash=cash,
                restricted_cash=rest_cash, short_term_debt_carrying=st_debt, long_term_debt_carrying=lt_debt,
            )
        )

    h0 = historical[-1]
    adj_rev0 = _r(h0.revenue_gaap - h0.disc_ops_revenue, 2)
    adj_cogs0 = _r(h0.cogs_gaap - h0.disc_ops_cogs, 2)
    base_gm = (adj_rev0 - adj_cogs0) / adj_rev0

    seg_defs = list(SEGMENT_TEMPLATES.get(sector, [
        ("Core Product Division", "volume_price"),
        ("Recurring Cloud & Services", "customer_arpu"),
        ("Industrial Capacity Solutions", "capacity_util"),
    ]))
    if tier == 3 and len(seg_defs) == 3:
        seg_defs.append(("Emerging Specialty Platform", "customer_arpu"))

    raw_w = [rng.uniform(0.24, 0.45) for _ in seg_defs]
    seg_weights = [w / sum(raw_w) for w in raw_w]
    gross_base_rev = adj_rev0 / (1.0 + interseg_elim_pct)

    if currency == "USD":
        fx_seg_ccy, fx_seg_base = rng.choice([("EUR", 1.0850), ("GBP", 1.2650)])
    else:
        fx_seg_ccy, fx_seg_base = ("USD", _r(1.0 / fx_to_usd, 4))

    # Select SubCo foreign jurisdiction & local functional currency (guaranteed != Parent reporting currency!)
    f_idx = index % len(FOREIGN_JURISDICTIONS)
    if FOREIGN_JURISDICTIONS[f_idx][4] == currency:
        f_idx = (f_idx + 1) % len(FOREIGN_JURISDICTIONS)
    f_jur, f_tax, f_sov_spread, f_vol_ratio, f_ccy, f_fx_to_usd = FOREIGN_JURISDICTIONS[f_idx]
    subco_spot_fx = _r(f_fx_to_usd / fx_to_usd, 4)

    segments: list[SegmentSpec] = []
    seg_base_revs_rc: list[float] = []
    cap_assigned = False

    for s_idx, ((seg_name, drv_type), sw) in enumerate(zip(seg_defs, seg_weights)):
        s_rev0_rc = gross_base_rev * sw
        seg_base_revs_rc.append(s_rev0_rc)

        if enable_subco and s_idx == 1:
            loc_ccy = f_ccy
            fx_drift = rng.choice([-0.018, -0.012, 0.010, 0.015])
            fwd_fx = [_r(subco_spot_fx * ((1.0 + fx_drift) ** (i + 1)), 4) for i in range(forecast_years)]
            s_rev0_local = s_rev0_rc / subco_spot_fx
        elif enable_fx_seg and s_idx == 2:
            loc_ccy = fx_seg_ccy
            fx_drift = rng.choice([-0.015, -0.010, 0.012, 0.018])
            fwd_fx = [_r(fx_seg_base * ((1.0 + fx_drift) ** (i + 1)), 4) for i in range(forecast_years)]
            s_rev0_local = s_rev0_rc / fx_seg_base
        else:
            loc_ccy = currency
            fwd_fx = [1.0] * forecast_years
            s_rev0_local = s_rev0_rc

        s_gm0 = _clamp(base_gm + rng.uniform(-0.05, 0.06), max(0.36, base_gm - 0.05), 0.88)
        gm_step = rng.uniform(-0.002, 0.006)
        gm_sched = [_r(_clamp(s_gm0 + gm_step * (i + 1), 0.30, 0.90), 4) for i in range(forecast_years)]

        if drv_type == "volume_price":
            asp0 = _r(rng.uniform(55.0, 560.0), 2)
            vol0 = _r(s_rev0_local / asp0, 3)
            g0 = rng.uniform(0.065, 0.130)
            vol_g = [_r(max(0.032, g0 - 0.009 * i + rng.uniform(-0.004, 0.004)), 4) for i in range(forecast_years)]
            px_g = [_r(rng.uniform(0.012, 0.030), 4) for _ in range(forecast_years)]
            vol_cap, exp_yr = None, None
            if has_cap_ceiling and not cap_assigned:
                vol_cap = _r(vol0 * (1.0 + vol_g[0]) * 1.028, 3)
                exp_yr = 3
                cap_assigned = True
            segments.append(SegmentSpec(
                name=seg_name, driver_type="volume_price", base_driver_a=vol0, base_driver_b=asp0,
                base_utilization=1.0, driver_a_growth=vol_g, driver_b_growth=px_g,
                retention_or_util=[1.0] * forecast_years, gross_margin=gm_sched,
                unit_scale=1.0, local_currency=loc_ccy, forward_fx_to_rc=fwd_fx,
                volume_cap_before_expansion=vol_cap, expansion_online_year_idx=exp_yr,
            ))
        elif drv_type == "customer_arpu":
            arpu0 = _r(rng.uniform(1400.0, 15000.0), 2)
            cust0 = _r((s_rev0_local * 1000.0) / arpu0, 2)
            ret_base = rng.uniform(0.89, 0.96)
            ret_sched = [_r(_clamp(ret_base + 0.0025 * i, 0.86, 0.98), 4) for i in range(forecast_years)]
            adds_sched = [_r(cust0 * rng.uniform(0.11, 0.20) * (1.03 ** i), 2) for i in range(forecast_years)]
            arpu_g = [_r(rng.uniform(0.022, 0.048), 4) for _ in range(forecast_years)]
            segments.append(SegmentSpec(
                name=seg_name, driver_type="customer_arpu", base_driver_a=cust0, base_driver_b=arpu0,
                base_utilization=1.0, driver_a_growth=adds_sched, driver_b_growth=arpu_g,
                retention_or_util=ret_sched, gross_margin=gm_sched,
                unit_scale=1000.0, local_currency=loc_ccy, forward_fx_to_rc=fwd_fx,
            ))
        else:
            util0 = _r(rng.uniform(0.72, 0.84), 3)
            rate0 = _r(rng.uniform(85.0, 390.0), 2)
            cap0 = _r(s_rev0_local / (util0 * rate0), 3)
            cap_g = [_r(rng.uniform(0.045, 0.090), 4) for _ in range(forecast_years)]
            rate_g = [_r(rng.uniform(0.015, 0.030), 4) for _ in range(forecast_years)]
            util_sched = [_r(_clamp(util0 + 0.014 * (i + 1), 0.70, 0.93), 4) for i in range(forecast_years)]
            segments.append(SegmentSpec(
                name=seg_name, driver_type="capacity_util", base_driver_a=cap0, base_driver_b=rate0,
                base_utilization=util0, driver_a_growth=cap_g, driver_b_growth=rate_g,
                retention_or_util=util_sched, gross_margin=gm_sched,
                unit_scale=1.0, local_currency=loc_ccy, forward_fx_to_rc=fwd_fx,
            ))

    rd_bps = [_r(-rng.choice([0.0015, 0.0020, 0.0025]), 4) if i < 3 else 0.0 for i in range(forecast_years)]
    sm_bps = [_r(-rng.choice([0.0020, 0.0030, 0.0035]), 4) if i < 4 else 0.0 for i in range(forecast_years)]
    ga_bps = [_r(-rng.choice([0.0010, 0.0015, 0.0020]), 4) if i < 3 else 0.0 for i in range(forecast_years)]
    sbc_base = _clamp(baseline["years"][-1]["sbc"] / max(baseline["years"][-1]["revenue"], 1.0), 0.015, 0.055)
    sbc_pct = [_r(_clamp(sbc_base - 0.0012 * i, 0.012, 0.055), 4) for i in range(forecast_years)]

    maint0 = _clamp(h0.capex / adj_rev0, 0.028, 0.088)
    maint_capex_pct = [_r(_clamp(maint0 - 0.001 * i, 0.025, 0.088), 4) for i in range(forecast_years)]
    expansion_capex = [0.0] * forecast_years
    expansion_capex[1] = _r(adj_rev0 * rng.uniform(0.022, 0.042), 2)
    expansion_capex[2] = _r(adj_rev0 * rng.uniform(0.028, 0.052), 2)

    existing_ppe_net = h0.net_ppe
    existing_ppe_life = rng.choice([6, 7])
    book_tax_gap_raw = max(200.0, existing_ppe_net * rng.uniform(0.22, 0.34))
    book_tax_gap_100 = round(book_tax_gap_raw / 100.0) * 100.0
    if book_tax_gap_100 >= existing_ppe_net * 0.50:
        book_tax_gap_100 = max(100.0, math.floor((existing_ppe_net * 0.40) / 100.0) * 100.0)
    existing_ppe_tax_basis = _r(existing_ppe_net - book_tax_gap_100, 2)
    existing_ppe_tax_life = rng.choice([4, 5])
    new_capex_life = rng.choice([6, 7])
    new_capex_hy = True
    tax_bonus_pct = rng.choice([0.50, 0.60])
    tax_capex_life = 5

    int_base = max(adj_rev0 * 0.07, baseline["years"][-1].get("intangibles", 0.0) * scale_k * 0.45)
    intangible_tranches = [
        IntangibleTranche("Acquired Customer Relationships", _r(int_base * 0.55, 2), rng.choice([3, 4])),
        IntangibleTranche("Developed Core Technology", _r(int_base * 0.45, 2), rng.choice([5, 6])),
    ]

    fed_tax = rng.choice([0.20, 0.21, 0.22])
    state_tax = rng.choice([0.04, 0.05, 0.06, 0.07])
    blended_tax = round(fed_tax + state_tax * (1.0 - fed_tax), 4)

    est_ebit_y1 = adj_rev0 * 0.16
    raw_tot_nol = max(300.0, est_ebit_y1 * rng.uniform(2.0, 3.2))
    tot_nol_100 = round(raw_tot_nol / 100.0) * 100.0
    sec382_beg = _r(max(100.0, round((tot_nol_100 * rng.uniform(0.24, 0.34)) / 25.0) * 25.0), 2)
    post2017_beg = _r(tot_nol_100 - sec382_beg, 2)
    sec382_cap = _r(sec382_beg * rng.uniform(0.30, 0.42), 2)
    sec382_exp = rng.choice([1, 2])
    rd_credit = _r(est_ebit_y1 * rng.uniform(0.015, 0.030), 2)

    dso_step = rng.choice([-1.0, -0.75, -0.5])
    dio_step = rng.choice([-1.0, -0.5, 0.0])
    dpo_step = rng.choice([0.5, 0.75, 1.0])
    oca0 = _clamp(h0.other_ca / adj_rev0, 0.020, 0.060)
    acc0 = _clamp(h0.accrued_liab / adj_rev0, 0.040, 0.125)
    if enable_def_rev_waterfall:
        seg0_defer_pct = rng.choice([0.35, 0.40])
        h0.deferred_rev = _r(seg_base_revs_rc[0] * seg0_defer_pct, 2)
    else:
        seg0_defer_pct = 0.0
    def0 = _clamp(h0.deferred_rev / adj_rev0, 0.0, 0.25)
    other_ca_pct = [_r(oca0, 4)] * forecast_years
    accrued_pct = [_r(acc0, 4)] * forecast_years
    deferred_pct = [_r(_clamp(def0 + (0.004 * (i + 1) if def0 > 0.03 else 0.0), 0.0, 0.26), 4) for i in range(forecast_years)]

    rf = _r(rng.uniform(0.0390, 0.0455), 4)
    erp = _r(rng.uniform(0.0500, 0.0570), 4)
    sp = _r(rng.choice([0.0050, 0.0075, 0.0100]), 4)
    crp = 0.0  # Derived dynamically from SubCo Sovereign Default Spread * (sigma_E / sigma_B) * Revenue Weight!

    w_d_end = _r(rng.uniform(0.16, 0.24), 4)
    if delever_wacc:
        w_d_start = _r(w_d_end + rng.uniform(0.12, 0.19), 4)
        wd_sched = [_r(w_d_start + (w_d_end - w_d_start) * (i / (forecast_years - 1)), 4) for i in range(forecast_years)]
    else:
        wd_sched = [w_d_end] * forecast_years

    base_beta = _clamp(baseline.get("beta", 1.05), 0.78, 1.44)
    peers: list[PeerComp] = []
    chosen_p = rng.sample(PEER_PREFIXES, n_peers)
    for j, pp in enumerate(chosen_p):
        p_ccy, p_fx = PEER_CURRENCIES[j % len(PEER_CURRENCIES)]
        mcap_usd_m = adj_rev0 * rng.uniform(2.0, 5.2)
        debt_usd_m = mcap_usd_m * rng.uniform(0.18, 0.58)
        cash_usd_m = mcap_usd_m * rng.uniform(0.14, 0.34)
        mcap_usd_b = _r(mcap_usd_m / 1000.0, 3)
        debt_local_m = _r(debt_usd_m / p_fx, 1)
        cash_local_m = _r(cash_usd_m / p_fx, 1)
        p_tax = rng.choice([0.21, 0.23, 0.25, 0.26])
        s_fac, s_wk = 1.0, None
        restr_cash_local_m = 0.0
        if j == n_peers - 3:
            status: Literal["Active", "Announced Takeout", "Distressed / Negative Equity", "Different Sub-Sector"] = "Announced Takeout"
            t_beta = _r(rng.uniform(0.32, 0.48), 3)
        elif j == n_peers - 2:
            status = "Distressed / Negative Equity"
            t_beta = _r(rng.uniform(2.15, 2.65), 3)
        elif j == n_peers - 1:
            status = "Different Sub-Sector"
            t_beta = _r(rng.uniform(0.52, 0.68) if base_beta > 1.0 else rng.uniform(1.62, 1.88), 3)
        else:
            status = "Active"
            t_beta = _r(_clamp(base_beta + rng.uniform(-0.20, 0.24), 0.72, 1.68), 3)
            if j == 1:
                s_fac = rng.choice([2.0, 3.0])       # Forward Stock Split
                s_wk = rng.randint(58, 118)
            elif j == 3:
                s_fac = rng.choice([0.25, 0.50])     # Reverse Stock Split (1-for-4 or 1-for-2)!
                s_wk = rng.randint(58, 118)
            elif j == 5:
                s_fac = rng.choice([1.10, 1.20])     # Common Stock Dividend (10% or 20%)!
                s_wk = rng.randint(58, 118)
            if j in (0, 2, 4, 6):
                restr_cash_local_m = _r(cash_local_m * rng.uniform(0.24, 0.38), 1)
        peers.append(PeerComp(
            ticker=f"{pp[:3].upper()}{j + 1}", name=f"{pp} {sector.split()[0]} Group",
            reporting_currency=p_ccy, fx_to_usd=p_fx, target_blume_beta=t_beta,
            total_debt_local_m=debt_local_m, market_cap_usd_b=mcap_usd_b,
            tax_rate=p_tax, status=status, split_factor=s_fac, split_week_idx=s_wk,
            cash_local_m=cash_local_m, restricted_cash_local_m=restr_cash_local_m,
        ))

    # Multi-Tranche Parent Debt (sized so Gross Interest + PIK + FinLease actively tests IRC 163(j) & covenants!)
    total_debt_target = max(adj_rev0 * 0.58, (h0.short_term_debt_carrying + h0.long_term_debt_carrying))
    sofr = _r(rng.uniform(0.0425, 0.0485), 4)
    tlb_spread_mid = _r(rng.uniform(0.0225, 0.0275), 4)
    tlb_spread_hi = _r(tlb_spread_mid + 0.0050, 4)
    tlb_spread_lo = _r(tlb_spread_mid - 0.0050, 4)
    tlb_grid_hi_lev, tlb_grid_lo_lev = 2.50, 1.50

    p1 = _r(total_debt_target * 0.42, 2)
    p2 = _r(total_debt_target * 0.33, 2)
    p3 = _r(total_debt_target * 0.25, 2)
    # Callable Senior Unsecured Notes (Optional Redemption: 2.0y @ 102, 3.0y @ 101, 4.0y @ 100 -> Yield-to-Worst!)
    sun_call_sched = [(2.0, 102.0), (3.0, 101.0), (4.0, 100.0)]
    if index % 4 != 3:
        # Premium trading price (> 105) so YTC_2yr < YTM by ~120-240 bps (YTW = YTC_2yr!)
        sun_coupon = _r(rng.uniform(0.0640, 0.0740), 4)
        sun_target_ytm = _r(sun_coupon - rng.uniform(0.0155, 0.0220), 4)
    else:
        # Discount trading price (< 96) so YTW == YTM (prevents blind YTC shortcut!)
        sun_coupon = _r(rng.uniform(0.0475, 0.0550), 4)
        sun_target_ytm = _r(sun_coupon + rng.uniform(0.0125, 0.0175), 4)
    sun_clean_px = _r(price_semiannual_bond(sun_target_ytm, sun_coupon, 5.0), 4)
    conv_coupon = _r(rng.uniform(0.0200, 0.0300), 4)
    conv_target_ytm = _r(conv_coupon + rng.uniform(0.0140, 0.0220), 4)
    conv_clean_px = _r(price_semiannual_bond(conv_target_ytm, conv_coupon, 4.0), 4)

    debt_tranches = [
        DebtTranche("Senior Secured Term Loan B", p1, _r(p1 * rng.uniform(0.018, 0.032), 2), "floating", tlb_spread_mid, sofr, 2029, 3.5, 100.0, None, True, 0.05),
        DebtTranche("Senior Unsecured Notes", p2, _r(p2 * rng.uniform(0.015, 0.028), 2), "fixed", sun_coupon, 0.0, 2031, 5.0, sun_clean_px, None, True, 0.0, None, sun_call_sched),
        DebtTranche(
            "Convertible Senior Notes (Net Share Settled)" if conv_debt_mode == "convertible_nss" else "Convertible Senior Notes (Physical Settlement)",
            p3, _r(p3 * rng.uniform(0.022, 0.036), 2), conv_debt_mode if has_conv_debt else "fixed",
            conv_coupon, 0.0, 2030, 4.0, conv_clean_px, 100.0 if has_conv_debt else None, True, 0.0,
        ),
    ]
    tot_carrying = _r(sum(dt.principal - dt.unamortized_discount_or_cost for dt in debt_tranches), 2)
    h0.short_term_debt_carrying = _r(p1 * 0.05, 2)
    h0.long_term_debt_carrying = _r(tot_carrying - h0.short_term_debt_carrying, 2)

    tgr = _r(rng.uniform(0.022, 0.030), 4)
    exit_mult = _r(rng.uniform(10.0, 15.0), 2)
    terminal_ronic = _r(rng.uniform(0.14, 0.22), 4)

    lease_ibr = _r(rng.choice([0.0550, 0.0600, 0.0625, 0.0650]), 4)
    base_lease_pmt = _r(adj_rev0 * rng.uniform(0.008, 0.015), 2)
    lease_payments = [_r(base_lease_pmt * (1.02 ** k), 2) for k in range(5)] + [_r(base_lease_pmt * 0.85, 2)] * 2
    fin_leases = _r(sum(pmt / ((1.0 + lease_ibr) ** (k + 1)) for k, pmt in enumerate(lease_payments)), 2)

    bs_cash = _r(max(h0.cash, adj_rev0 * 0.26), 2)
    h0.cash = bs_cash
    bs_st_inv = _r(adj_rev0 * rng.uniform(0.03, 0.065), 2)
    bs_restricted = h0.restricted_cash
    min_op_cash_pct = rng.choice([0.025, 0.030, 0.035])
    associates = _r(adj_rev0 * rng.uniform(0.045, 0.095), 2)
    pref_liq = _r(adj_rev0 * rng.uniform(0.045, 0.080), 2) if has_conv_pref else _r(adj_rev0 * 0.030, 2)
    nci_book = _r(adj_rev0 * rng.uniform(0.025, 0.055), 2)
    pension_pbo = _r(adj_rev0 * rng.uniform(0.065, 0.115), 2)
    pension_assets = _r(pension_pbo * rng.uniform(0.55, 0.72), 2)

    # v8/v9: Form 10-K/A R&D->COGS Reclass + Damodaran R&D Cap + IRC Sec. 174 5-Yr Mid-Year Tax R&D Basis (exact multiple of 100!)
    cont_rd0 = _r(h0.rd_gaap_ex_da - h0.rd_one_time - h0.disc_ops_rd, 2)
    raw_recl = min(cont_rd0 * rng.uniform(0.18, 0.28), max(10.0, cont_rd0 - adj_rev0 * 0.015))
    # Snap restatement so adj_rd0_v is an exact integer -> guarantees exact 2-decimal Sec. 174 Opening DTA (<1e-12 drift!)
    adj_rd0_int = max(10.0, round(cont_rd0 - raw_recl))
    restatement_rd_to_cogs = _r(cont_rd0 - adj_rd0_int, 2)
    adj_rd0_v = _r(cont_rd0 - restatement_rd_to_cogs, 2)

    enable_sec174 = enable_rd_cap
    if enable_rd_cap:
        rd_hist_g = rng.uniform(1.055, 1.095)
        r22 = float(max(10, round(adj_rd0_v / (rd_hist_g ** 3))))
        r24 = float(max(10, round(adj_rd0_v / rd_hist_g)))
        r23_approx = adj_rd0_v / (rd_hist_g ** 2)
        rem_174 = 0.30 * r22 + 0.70 * r24 + 0.90 * adj_rd0_v
        target_174 = round((rem_174 + 0.50 * r23_approx) / 100.0) * 100.0
        r23 = _r((target_174 - rem_174) / 0.50, 2)
        if r23 < 10.0:
            target_174 += 100.0
            r23 = _r((target_174 - rem_174) / 0.50, 2)
        hist_cont_rd_prior = [r22, r23, r24]  # [FY2022A, FY2023A, FY2024A]
        sec174_tax_basis_0 = 0.30 * r22 + 0.50 * r23 + 0.70 * r24 + 0.90 * adj_rd0_v
        assert abs(sec174_tax_basis_0 - target_174) < 1e-9
    else:
        hist_cont_rd_prior = []
        sec174_tax_basis_0 = 0.0

    # v10: ASC 460 / IRC Sec. 461(h) Product Warranty Reserve (exact multiple of 100 -> exact 2-dec Opening Warranty DTA!)
    enable_warranty_reserve = True
    warranty_reserve_fy0 = _r(max(100.0, round((adj_rev0 * rng.uniform(0.020, 0.035)) / 100.0) * 100.0), 2)
    warranty_prov_pct = _r(rng.uniform(0.0180, 0.0280), 4)
    warranty_claim_pct = _r(rng.choice([0.5000, 0.5500, 0.6000]), 4)
    sec162m_nondeduct_sbc = _r(max(20.0, round((adj_rev0 * rng.uniform(0.0040, 0.0085)) / 5.0) * 5.0), 2)

    # Exact FY0 Parent Balance Sheet Identity Calibration (GL 1810 DTA includes NOLs + Sec. 174 Tax R&D + ASC 460 Warranty!)
    beg_int_tot = _r(sum(t.remaining_book_value for t in intangible_tranches), 2)
    beg_dta_fy0 = _r((sec382_beg + post2017_beg + sec174_tax_basis_0 + warranty_reserve_fy0) * blended_tax, 2)
    assert abs(beg_dta_fy0 - (sec382_beg + post2017_beg + sec174_tax_basis_0 + warranty_reserve_fy0) * blended_tax) < 1e-9
    beg_dtl_fy0 = _r((existing_ppe_net - existing_ppe_tax_basis) * blended_tax, 2)
    pretax_pension_liab = _r(max(0.0, pension_pbo - pension_assets), 2)
    fy0_liab = _r(h0.ap + h0.accrued_liab + h0.deferred_rev + warranty_reserve_fy0 + tot_carrying + beg_dtl_fy0 + fin_leases + pretax_pension_liab, 2)
    fy0_assets_ex_gw = _r(bs_cash + bs_restricted + bs_st_inv + h0.ar + h0.inventory + h0.other_ca + existing_ppe_net + beg_int_tot + associates + beg_dta_fy0, 2)
    min_gw = _r(max(adj_rev0 * 0.28, (fy0_liab + pref_liq + nci_book + adj_rev0 * 0.30) - fy0_assets_ex_gw), 2)
    goodwill_fy0 = _r(min_gw + adj_rev0 * rng.uniform(0.04, 0.12), 2)
    fy0_assets = _r(fy0_assets_ex_gw + goodwill_fy0, 2)
    target_common_eq = _r(fy0_assets - fy0_liab - pref_liq - nci_book, 2)
    assert target_common_eq > adj_rev0 * 0.20
    base_apic_fy0 = _r(target_common_eq * 0.45, 2)
    base_re_fy0 = _r(target_common_eq - base_apic_fy0, 2)
    assert abs(fy0_assets - (fy0_liab + base_apic_fy0 + base_re_fy0 + pref_liq + nci_book)) < 1e-9

    revolver_spread = _r(rng.choice([0.0175, 0.0200, 0.0225]), 4)
    cash_yield = _r(rng.choice([0.0250, 0.0300, 0.0325]), 4)
    excess_sweep_pct = 0.50
    div_payout = _r(rng.choice([0.10, 0.15, 0.20]), 2)
    debt_cost_amort_yrs = rng.choice([5, 6])

    bs_basic_m = _r(max(30.0, baseline["years"][-1]["shares_m"] * share_m_scale), 3)
    rsu_m = _r(bs_basic_m * rng.uniform(0.012, 0.024), 3)
    psu_target_m = _r(bs_basic_m * rng.uniform(0.008, 0.018), 3)
    tsr_pct, psu_mult = rng.choice(TSR_MULTIPLIER_TABLE)

    # Jan 1, 2026 Cash-Free Debt-Free Stock Acquisition (ASC 805 PPA + PIK Mezzanine Note + Synergies!)
    t_rev_y1 = _r(adj_rev0 * rng.uniform(0.095, 0.145), 2)
    t_g = rng.uniform(0.075, 0.115)
    t_revs = [_r(t_rev_y1 * ((1.0 + max(0.04, t_g - 0.008 * i)) ** i), 2) for i in range(forecast_years)]
    t_gm = _r(_clamp(base_gm + rng.uniform(0.02, 0.08), 0.44, 0.84), 4)
    t_opex_pct = _r(_clamp(t_gm - rng.uniform(0.20, 0.26), 0.16, 0.52), 4)
    t_maint_capex = _r(rng.uniform(0.030, 0.055), 4)
    t_ebitda_y1 = t_rev_y1 * (t_gm - t_opex_pct)

    deal_ev = _r(t_ebitda_y1 * rng.uniform(10.5, 13.0), 2)
    acq_cash_paid = _r(min(bs_cash * 0.30, deal_ev * 0.25), 2)
    acq_pik_debt = _r(deal_ev * 0.50, 2)
    acq_eq_issued = _r(deal_ev - acq_cash_paid - acq_pik_debt, 2)
    acq_new_shares = _r(bs_basic_m * rng.uniform(0.022, 0.042), 3)

    pik_cash_c = _r(rng.choice([0.0550, 0.0600, 0.0650]), 4)
    pik_accr_c = _r(rng.choice([0.0300, 0.0350, 0.0400]), 4)
    pik_call_sched = [(2.0, 103.0), (3.0, 101.5), (4.0, 100.0)]
    if index % 2 == 1:
        # Premium high-yield trading price (> 105) so PIK YTW = YTC_2yr!
        pik_ytm_t = _r(pik_cash_c + pik_accr_c - rng.uniform(0.0135, 0.0195), 4)
    else:
        # Discount trading price (< 96) so PIK YTW = YTM!
        pik_ytm_t = _r(pik_cash_c + pik_accr_c + rng.uniform(0.0080, 0.0140), 4)
    pik_clean_px = _r(price_semiannual_bond(pik_ytm_t, pik_cash_c + pik_accr_c, 6.0), 4)

    t_book_ppe = _r(t_rev_y1 * rng.uniform(0.18, 0.26), 2)
    t_ar = _r(t_rev_y1 * 0.13, 2)
    t_inv = _r(t_rev_y1 * (1.0 - t_gm) * 0.14, 2)
    t_ap = _r(t_rev_y1 * (1.0 - t_gm) * 0.12, 2)
    # PPA step-ups as exact multiples of 100.0 so PPA DTL is an EXACT 2-decimal number!
    ppa_ppe_step = _r(max(100.0, round((deal_ev * 0.12) / 100.0) * 100.0), 2)
    ppa_int_step = _r(max(100.0, round((deal_ev * 0.28) / 100.0) * 100.0), 2)
    # Guarantee PPA Goodwill > 0
    t_book_eq = t_book_ppe + t_ar + t_inv - t_ap
    ppa_dtl_check = (ppa_ppe_step + ppa_int_step) * blended_tax
    if (deal_ev - t_book_eq - ppa_ppe_step - ppa_int_step + ppa_dtl_check) < deal_ev * 0.15:
        ppa_int_step = max(100.0, math.floor((deal_ev * 0.20) / 100.0) * 100.0)
        ppa_ppe_step = max(100.0, math.floor((deal_ev * 0.10) / 100.0) * 100.0)

    syn_phase = [0.25, 0.75] + [1.0] * (forecast_years - 2)
    run_rate_syn = _r(t_rev_y1 * rng.uniform(0.045, 0.075), 2)
    y1_integ_cost = _r(run_rate_syn * rng.uniform(0.75, 1.15), 2)

    # v10 ASC 805 Measurement Period Preliminary-to-Final Revisions (Jan 1 Exhibit 2.1 / Mar 10 8-K -> Mar 26 Form 8-K/A!)
    ppa_int_prelim_delta = -200.0 if ppa_int_step >= 300.0 else (-100.0 if ppa_int_step >= 200.0 else 100.0)
    ppa_int_life_prelim_delta = 1
    syn_prelim_delta = _r(run_rate_syn * rng.uniform(0.22, 0.34), 2)
    y1_integ_prelim_delta = _r(-y1_integ_cost * rng.uniform(0.25, 0.38), 2)

    acq = AcquisitionSpec(
        enabled=enable_acq,
        target_name=f"{TARGET_PREFIXES[index % len(TARGET_PREFIXES)]} {sector.split()[0]} Solutions Inc.",
        cash_paid=acq_cash_paid,
        new_pik_debt_principal=acq_pik_debt,
        pik_cash_coupon=pik_cash_c,
        pik_accrual_rate=pik_accr_c,
        pik_market_price_pct_par=pik_clean_px,
        pik_years_to_maturity=6.0,
        equity_value_issued=acq_eq_issued,
        new_shares_issued_m=acq_new_shares,
        target_book_ppe=t_book_ppe,
        target_ppe_life=5,
        target_ar=t_ar,
        target_inventory=t_inv,
        target_ap=t_ap,
        ppa_ppe_stepup=ppa_ppe_step,
        ppa_ppe_life=6,
        ppa_intang_stepup=ppa_int_step,
        ppa_intang_life=5,
        target_revenue=t_revs,
        target_gross_margin=t_gm,
        target_opex_pct_rev=t_opex_pct,
        target_maint_capex_pct_rev=t_maint_capex,
        run_rate_cost_synergies=run_rate_syn,
        synergy_phase_in=syn_phase,
        y1_integration_cost=y1_integ_cost,
        ppa_intang_prelim_delta=ppa_int_prelim_delta,
        ppa_intang_life_prelim_delta=ppa_int_life_prelim_delta,
        synergy_prelim_delta=syn_prelim_delta,
        y1_integ_prelim_delta=y1_integ_prelim_delta,
        pik_call_schedule=pik_call_sched,
    )

    # Ring-Fenced Foreign Subsidiary SubCo (Segment 1, Local Foreign Currency + Damodaran Sovereign CRP + CAPM WACC!)
    sub_idx = 1
    sub_seg = segments[sub_idx]
    sub_base_rev_local = _r(seg_base_revs_rc[sub_idx] / subco_spot_fx, 2) if enable_subco else _r(seg_base_revs_rc[sub_idx], 2)
    sub_base_rev = _r(sub_base_rev_local * subco_spot_fx, 2) if enable_subco else _r(seg_base_revs_rc[sub_idx], 2)
    sub_gm_avg = sum(sub_seg.gross_margin) / len(sub_seg.gross_margin)
    sub_opex_pct = _r(_clamp(sub_gm_avg - rng.uniform(0.20, 0.27), 0.12, 0.48), 4)
    sub_cash_local = _r((sub_base_rev * rng.uniform(0.08, 0.13)) / subco_spot_fx, 2) if enable_subco else 0.0
    sub_debt_local = _r((sub_base_rev * rng.uniform(0.14, 0.24)) / subco_spot_fx, 2) if enable_subco else 0.0
    subco = SubCoSpec(
        enabled=enable_subco,
        name=f"{prefix} {sub_seg.name.split()[0]} ({f_jur}) Ltd.",
        jurisdiction=f_jur,
        segment_index=sub_idx,
        parent_ownership_pct=rng.choice([0.70, 0.75, 0.80]),
        subco_opex_pct_rev=sub_opex_pct,
        subco_da_pct_rev=_r(rng.uniform(0.035, 0.060), 4),
        subco_capex_pct_rev=_r(rng.uniform(0.040, 0.070), 4),
        subco_nwc_pct_rev=_r(rng.uniform(0.065, 0.115), 4),
        subco_base_rev=sub_base_rev,
        subco_tax_rate=f_tax,
        subco_unlevered_beta=_r(rng.uniform(1.05, 1.32), 3),
        subco_debt_beta=_r(rng.uniform(0.12, 0.20), 3),
        subco_target_wd=_r(rng.uniform(0.15, 0.25), 4),
        subco_pretax_kd=_r(rng.uniform(0.0620, 0.0740), 4),
        subco_size_premium=_r(rng.choice([0.0100, 0.0125, 0.0150]), 4),
        subco_tgr=_r(rng.uniform(0.0250, 0.0310), 4),
        subco_cash=_r(sub_cash_local * subco_spot_fx, 2),
        subco_debt=_r(sub_debt_local * subco_spot_fx, 2),
        book_nci_on_bs=nci_book,
        sov_default_spread=f_sov_spread if enable_subco else 0.0,
        eq_bond_vol_ratio=f_vol_ratio,
        subco_local_currency=f_ccy if enable_subco else currency,
        subco_spot_fx_to_rc=subco_spot_fx if enable_subco else 1.0,
        subco_cash_local=sub_cash_local,
        subco_debt_local=sub_debt_local,
        subco_base_rev_local=sub_base_rev_local,
    )

    gm_delta_y1 = _r(rng.choice([-0.0140, -0.0110, -0.0085, 0.0095, 0.0125]), 4)
    gm_delta_y2 = _r(gm_delta_y1 * 0.5, 4)
    capex_shift = _r(expansion_capex[2] * rng.uniform(0.32, 0.55), 2)
    sofr_feb = _r(sofr + rng.choice([-0.0045, -0.0035, 0.0035, 0.0050]), 4)
    wd_feb_delta = _r(rng.choice([0.0350, 0.0450, -0.0350, -0.0400]), 4)
    guidance_rev = GuidanceRevision(gm_delta_y1, gm_delta_y2, capex_shift, sofr_feb, wd_feb_delta)

    # Post-Acquisition Completed Open-Market Buyback & Par Debt Redemption (Form 8-K Item 8.01)
    rem_cash_after_acq = bs_cash - (acq_cash_paid if enable_acq else 0.0)
    subseq_buyback_cash = _r(rem_cash_after_acq * rng.uniform(0.12, 0.20), 2) if has_subseq_events else 0.0
    subseq_buyback_sh = _r(bs_basic_m * rng.uniform(0.015, 0.028), 3) if has_subseq_events else 0.0
    if has_subseq_events and tier >= 2:
        subseq_debt_idx: int | None = 0
        subseq_debt_amt = _r(min(rem_cash_after_acq * 0.18, debt_tranches[0].principal * 0.18), 2)
    else:
        subseq_debt_idx, subseq_debt_amt = None, 0.0

    # v10 Economic Fair-Value EV-to-Equity Bridge Parameters (Associate FMV, Trapped Foreign Cash WHT, Preferred Arrears!)
    assoc_pfx = ASSOC_PREFIXES[index % len(ASSOC_PREFIXES)]
    assoc_name = f"{assoc_pfx} Industrial Affiliates plc"
    assoc_ticker = assoc_pfx[:4].upper()
    assoc_shares_m = _r(rng.uniform(12.0, 26.0), 2)
    assoc_market_price = _r((associates * rng.uniform(1.42, 1.85)) / assoc_shares_m, 2)
    pf_cash_after_subseq = bs_cash - (acq_cash_paid if enable_acq else 0.0) - subseq_buyback_cash - subseq_debt_amt
    trapped_foreign_cash = _r(max(100.0, pf_cash_after_subseq * rng.uniform(0.32, 0.45)), 2)
    repatriation_wht_rate = _r(rng.choice([0.1000, 0.1250, 0.1500]), 4)
    pref_cum_div_rate = _r(rng.choice([0.0650, 0.0700, 0.0750, 0.0800]), 4)
    pref_arrears_years = _r(rng.choice([2.0, 2.5, 3.0]), 1)

    # v7/v8: LIFO-to-FIFO Inventory Reserve (enabled whenever FY0 inventory >= 200M; multiple of 100 -> exact DTL/RE!)
    if h0.inventory >= 200.0:
        lifo_res_fy0 = _r(max(100.0, round((h0.inventory * rng.uniform(0.14, 0.22)) / 100.0) * 100.0), 2)
        delta_lifo_v = _r(lifo_res_fy0 * rng.uniform(0.16, 0.24), 2)
        lifo_res_prev = _r(lifo_res_fy0 - delta_lifo_v, 2)
    else:
        lifo_res_fy0, lifo_res_prev = 0.0, 0.0

    # v7/v10: ASC 842 Operating Lease Capitalization (realistic 3.2%-5.0% of rev -> material unlevered tax/EV impact!)
    op_lease_ibr = _r(rng.choice([0.0575, 0.0600, 0.0625, 0.0650]), 4)
    op_lease_avg_life = 7
    cont_sga0 = (h0.sm_gaap_ex_da - h0.sm_one_time - h0.disc_ops_sm) + (h0.ga_gaap_ex_da - h0.ga_one_time - h0.disc_ops_ga)
    base_op_pmt = _r(min(adj_rev0 * rng.uniform(0.032, 0.050), cont_sga0 * 0.48), 2)
    op_lease_payments = [_r(base_op_pmt * (1.02 ** k), 2) for k in range(5)] + [_r(base_op_pmt * 0.90, 2)] * 2
    op_lease_pv = _r(sum(pmt / ((1.0 + op_lease_ibr) ** (k + 1)) for k, pmt in enumerate(op_lease_payments)), 2)
    op_lease_annual_rent = _r(op_lease_pv / op_lease_avg_life + op_lease_pv * op_lease_ibr, 2)

    # v7/v8: Leveraged Finance Credit Agreement Covenants (Exhibit 10.1 — dynamically calibrated below!)
    revolver_capacity = _r(max(500.0, round((adj_rev0 * rng.uniform(0.10, 0.16)) / 50.0) * 50.0), 2)
    revolver_commitment_fee = 0.00375
    sun_stepup_lev_cutoff, sun_stepup_bps = 2.75, 0.0100
    pik_toggle_lev_cutoff, pik_cash_toggle_discount = 2.15, 0.0075

    q1_placeholder = Q1ActualsSpec(False, interim_label, elapsed_frac, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0)

    prelim_spec = TaskSpec(
        task_id=slug, slug=slug, tier=tier, seed=seed,
        source_ticker=baseline["symbol"], source_provider=baseline["provider"],
        company_name=company_name, fictional_ticker=fictional_ticker, sector=sector,
        currency=currency, fx_to_usd=fx_to_usd, report_share_price_in_usd=report_px_usd,
        share_unit_in_raw_schedule=share_unit_raw, valuation_date=valuation_date,
        base_fiscal_year=base_fy, forecast_years=forecast_years, stub_fraction=stub_fraction,
        mid_year_convention=mid_year, pgm_tv_midyear_discount=pgm_tv_midyear,
        acquisition=acq, q1_actuals=q1_placeholder, guidance_revision=guidance_rev,
        subco=subco, enable_sec163j=enable_sec163j,
        restatement_rd_to_cogs=restatement_rd_to_cogs,
        lifo_reserve_fy0=lifo_res_fy0, lifo_reserve_fy_prev=lifo_res_prev,
        enable_op_lease_cap=enable_op_lease_cap, op_lease_ibr=op_lease_ibr,
        op_lease_payments_schedule=op_lease_payments, op_lease_pv=op_lease_pv,
        op_lease_avg_life=op_lease_avg_life, op_lease_annual_rent=op_lease_annual_rent,
        revolver_capacity=revolver_capacity, revolver_commitment_fee=revolver_commitment_fee,
        sun_stepup_lev_cutoff=sun_stepup_lev_cutoff, sun_stepup_bps=sun_stepup_bps,
        pik_toggle_lev_cutoff=pik_toggle_lev_cutoff, pik_cash_toggle_discount=pik_cash_toggle_discount,
        enable_rd_cap=enable_rd_cap, rd_amort_life=rd_amort_life, hist_cont_rd_prior=hist_cont_rd_prior,
        enable_sec174=enable_sec174, enable_def_rev_waterfall=enable_def_rev_waterfall, seg0_defer_pct=seg0_defer_pct,
        historical=historical, segments=segments, intersegment_elim_pct=interseg_elim_pct,
        rd_bps_change=rd_bps, sm_bps_change=sm_bps, ga_bps_change=ga_bps, sbc_pct_included_in_opex=sbc_pct,
        existing_ppe_net=existing_ppe_net, existing_ppe_remaining_life=existing_ppe_life,
        existing_ppe_tax_basis=existing_ppe_tax_basis, existing_ppe_tax_life=existing_ppe_tax_life,
        maint_capex_pct_rev=maint_capex_pct, expansion_capex=expansion_capex,
        new_capex_useful_life=new_capex_life, new_capex_half_year_conv=new_capex_hy,
        tax_bonus_depr_pct=tax_bonus_pct, tax_capex_useful_life=tax_capex_life,
        intangible_tranches=intangible_tranches,
        tlb_grid_hi_lev=tlb_grid_hi_lev, tlb_grid_lo_lev=tlb_grid_lo_lev,
        tlb_spread_hi=tlb_spread_hi, tlb_spread_mid=tlb_spread_mid, tlb_spread_lo=tlb_spread_lo,
        goodwill_fy0=goodwill_fy0, revolver_spread_over_sofr=revolver_spread,
        cash_interest_yield=cash_yield, excess_cash_sweep_pct=excess_sweep_pct,
        dividend_payout_ratio=div_payout, debt_cost_amort_years=debt_cost_amort_yrs,
        base_common_apic_fy0=base_apic_fy0, base_retained_earnings_fy0=base_re_fy0,
        federal_tax_rate=fed_tax, state_tax_rate=state_tax, enable_nol=enable_nol,
        sec382_nol_beginning=sec382_beg, sec382_annual_cap=sec382_cap,
        sec382_expiry_year_idx=sec382_exp, post2017_nol_beginning=post2017_beg,
        nol_tcja_cap_pct=0.80, annual_rd_tax_credit=rd_credit,
        dso_step_days=dso_step, dio_step_days=dio_step, dpo_step_days=dpo_step,
        other_ca_pct=other_ca_pct, accrued_liab_pct=accrued_pct, deferred_rev_pct=deferred_pct,
        risk_free_rate=rf, equity_risk_premium=erp, size_premium=sp, country_risk_premium=crp,
        debt_beta=debt_beta, target_debt_weight_schedule=wd_sched,
        peers=peers, debt_tranches=debt_tranches,
        terminal_growth_rate=tgr, exit_ebitda_multiple=exit_mult,
        use_mckinsey_value_driver_tv=use_mckinsey_tv, terminal_ronic=terminal_ronic,
        bs_unrestricted_cash=bs_cash, bs_short_term_investments=bs_st_inv,
        bs_restricted_cash=bs_restricted, min_operating_cash_pct_adj_rev=min_op_cash_pct,
        equity_method_associates=associates, finance_lease_liabilities=fin_leases,
        lease_ibr=lease_ibr, lease_payments_schedule=lease_payments,
        preferred_stock_liq_pref=pref_liq, preferred_conversion_price=None,
        non_controlling_interest_book=nci_book, pension_pbo=pension_pbo, pension_plan_assets=pension_assets,
        subseq_buyback_cash_spent=subseq_buyback_cash, subseq_buyback_shares_m=subseq_buyback_sh,
        subseq_debt_repaid_tranche_idx=subseq_debt_idx, subseq_debt_repaid_amount=subseq_debt_amt,
        bs_basic_shares_m=bs_basic_m, rsu_shares_m=rsu_m,
        psu_target_shares_m=psu_target_m, psu_payout_multiplier=psu_mult,
        psu_actual_tsr_percentile=tsr_pct, option_tranches=[], seg0_growth_shock=0.0,
        enable_warranty_reserve=enable_warranty_reserve, warranty_reserve_fy0=warranty_reserve_fy0,
        warranty_prov_pct=warranty_prov_pct, warranty_claim_pct=warranty_claim_pct,
        sec162m_nondeduct_sbc=sec162m_nondeduct_sbc,
        assoc_name=assoc_name, assoc_ticker=assoc_ticker,
        assoc_shares_m=assoc_shares_m, assoc_market_price=assoc_market_price,
        trapped_foreign_cash=trapped_foreign_cash, repatriation_wht_rate=repatriation_wht_rate,
        pref_cum_div_rate=pref_cum_div_rate, pref_arrears_years=pref_arrears_years,
    )

    p1_truth = solve_dcf(prelim_spec)

    # v8 Dynamic Credit Agreement Covenant Calibration (ensures SUN Step-Up, PIK-Toggle & TLB 3-tier grid transition mid-forecast!)
    cov_eb0 = p1_truth.adj_fy0_continuing_ebitda - (adj_rd0_v if enable_rd_cap else 0.0) - (op_lease_annual_rent if enable_op_lease_cap else 0.0)
    cov_eb = [
        p1_truth.ebitda[k] - (p1_truth.rd_ex_da[k] if enable_rd_cap else 0.0) - (op_lease_annual_rent if enable_op_lease_cap else 0.0)
        for k in range(forecast_years)
    ]
    unam0 = sum(dt.unamortized_discount_or_cost for dt in debt_tranches)
    ann_unam = unam0 / max(debt_cost_amort_yrs, 1)
    d_y1 = sum(dt.principal for dt in debt_tranches) + (acq_pik_debt if enable_acq else 0.0)
    d_y2 = p1_truth.ts_ending_debt_carrying[0] + max(0.0, unam0 - ann_unam) + p1_truth.ts_ending_revolver[0]
    d_y3 = p1_truth.ts_ending_debt_carrying[1] + max(0.0, unam0 - 2.0 * ann_unam) + p1_truth.ts_ending_revolver[1]
    lev0 = d_y1 / max(cov_eb0, 1.0)
    lev1 = d_y2 / max(cov_eb[0], 1.0)
    lev2 = d_y3 / max(cov_eb[1], 1.0)

    cal_sun_cut = _r(round(_clamp(0.55 * lev0 + 0.45 * lev1, 1.65, 4.20) * 20.0) / 20.0, 2)
    cal_pik_cut = _r(round(_clamp(0.45 * lev1 + 0.55 * lev2, 1.25, max(1.25, cal_sun_cut - 0.15)) * 20.0) / 20.0, 2)
    cal_tlb_hi = _r(round(_clamp(cal_sun_cut - 0.10, 1.50, 4.00) * 20.0) / 20.0, 2)
    cal_tlb_lo = _r(round(_clamp(cal_pik_cut - 0.25, 0.90, max(0.90, cal_tlb_hi - 0.35)) * 20.0) / 20.0, 2)
    prelim_spec.sun_stepup_lev_cutoff = cal_sun_cut
    prelim_spec.pik_toggle_lev_cutoff = cal_pik_cut
    prelim_spec.tlb_grid_hi_lev = cal_tlb_hi
    prelim_spec.tlb_grid_lo_lev = cal_tlb_lo
    p1_truth = solve_dcf(prelim_spec)

    # Calibrate seasonal Q1/H1 actuals broken into 6 raw CFS working capital line items (realistic seasonal D&A — no 4x leak!)
    rev_y1, ebitda_y1, da_y1 = p1_truth.revenue[0], p1_truth.ebitda[0], p1_truth.total_da[0]
    ctax_y1, capex_y1, dnwc_y1 = p1_truth.cash_taxes[0], p1_truth.capex[0], p1_truth.delta_nwc[0]
    q1_rev = _r(rev_y1 * (elapsed_frac - rng.uniform(0.032, 0.055)), 2)
    q1_ebitda = _r(ebitda_y1 * (elapsed_frac - rng.uniform(0.042, 0.068)), 2)
    q1_da = _r(da_y1 * (elapsed_frac - rng.uniform(0.015, 0.028)), 2)
    q1_ebit = _r(q1_ebitda - q1_da, 2)
    q1_ctax = _r(max(0.0, ctax_y1 * max(0.05, elapsed_frac - 0.045)), 2)
    q1_capex = _r(capex_y1 * (elapsed_frac + rng.uniform(0.045, 0.085)), 2)
    target_q1_dnwc = _r(dnwc_y1 * elapsed_frac + rev_y1 * rng.uniform(0.015, 0.028), 2)
    q1_d_ar = _r(target_q1_dnwc * 0.65 + rev_y1 * 0.010, 2)
    q1_d_inv = _r(target_q1_dnwc * 0.45 + rev_y1 * 0.006, 2)
    q1_d_oca = _r(rev_y1 * 0.004, 2)
    q1_d_ap = _r(rev_y1 * 0.009, 2)
    q1_d_acc = _r(rev_y1 * 0.006, 2)
    q1_d_warr = _r(rev_y1 * 0.0025, 2) if enable_warranty_reserve else 0.0
    q1_d_def = _r((q1_d_ar + q1_d_inv + q1_d_oca) - (q1_d_ap + q1_d_acc + q1_d_warr) - target_q1_dnwc, 2)

    prelim_spec.q1_actuals = Q1ActualsSpec(
        True, interim_label, elapsed_frac, q1_rev, q1_ebitda, q1_da, q1_ebit, q1_ctax, q1_capex,
        q1_d_ar, q1_d_inv, q1_d_oca, q1_d_ap, q1_d_acc, q1_d_def, q1_d_warr,
    )

    p2_truth = solve_dcf(prelim_spec)
    imp_m = p2_truth.implied_exit_multiple_from_pgm
    if 3.5 < imp_m < 28.0:
        prelim_spec.exit_ebitda_multiple = _r(imp_m * rng.uniform(0.88, 1.14), 2)
        p2_truth = solve_dcf(prelim_spec)

    ref_px = max(5.0, min(p2_truth.pgm_implied_share_price_rc, p2_truth.exit_implied_share_price_rc))
    hi_px = max(p2_truth.pgm_implied_share_price_rc, p2_truth.exit_implied_share_price_rc)
    asym_gap = (hi_px - ref_px) / max(ref_px, 1.0)

    prelim_spec.option_tranches = [
        OptionTranche("Tranche A Employee Options (2021)", "Option", _r(bs_basic_m * rng.uniform(0.015, 0.025), 3), _r(ref_px * rng.uniform(0.46, 0.58), 2)),
        OptionTranche("Tranche B Employee Options (2023)", "Option", _r(bs_basic_m * rng.uniform(0.012, 0.022), 3), _r(ref_px * rng.uniform(0.71, 0.82), 2)),
        OptionTranche("Series 2024 Detachable Warrants", "Warrant", _r(bs_basic_m * rng.uniform(0.010, 0.020), 3), _r(ref_px * rng.uniform(0.83, 0.90), 2)),
        OptionTranche("Tranche C Out-of-Money Options (2025)", "Option", _r(bs_basic_m * rng.uniform(0.012, 0.022), 3), _r(hi_px * rng.uniform(1.24, 1.44), 2)),
    ]

    for dt in prelim_spec.debt_tranches:
        if dt.rate_type == "convertible_nss":
            dt.conversion_price = _r(ref_px * rng.uniform(0.60, 0.68), 2)
            if index % 3 == 1 and asym_gap >= 0.045:
                # Asymmetric Capped Call Cap strictly between PGM & Exit implied prices!
                dt.capped_call_upper_strike = _r(max(dt.conversion_price * 1.25, 0.5 * (ref_px + hi_px)), 2)
            elif index % 2 == 0:
                # Implied price > Upper Cap K2 -> Capped Call reduces dilution, net shares = (F/K1)*(P - K2)/P
                dt.capped_call_upper_strike = _r(max(dt.conversion_price * 1.25, ref_px * rng.uniform(0.84, 0.90)), 2)
            else:
                # K1 < Implied price < K2 -> Capped Call absorbs 100% of conversion dilution (0 net shares!)
                dt.capped_call_upper_strike = _r(max(dt.conversion_price * 1.40, hi_px * rng.uniform(1.16, 1.28)), 2)
        elif dt.rate_type == "convertible_physical":
            if index % 3 == 1 and asym_gap >= 0.045:
                dt.conversion_price = _r(0.5 * (ref_px + hi_px), 2)
            else:
                dt.conversion_price = _r(ref_px * rng.uniform(0.66, 0.78), 2) if (index % 4 != 3) else _r(hi_px * rng.uniform(1.25, 1.42), 2)
            dt.capped_call_upper_strike = None
    if has_conv_pref:
        prelim_spec.preferred_conversion_price = _r(ref_px * rng.uniform(0.64, 0.76), 2) if (index % 5 != 4) else _r(hi_px * rng.uniform(1.28, 1.45), 2)

    features = [
        f"tier_{tier}",
        "form_10ka_asc985_rd_to_cogs_restatement",
        "trace_bond_trade_log_dirty_to_clean_block_vwap_ytm",
        "capiq_mixed_unit_pdf_peer_comp_book",
        "exhibit10_1_credit_covenants_gaap_ebitda_commit_fee_stepup_pik_toggle",
        "asc805_stock_acquisition_ppa_nondeductible_dtl_synergies",
        "irc_163j_30pct_cap_dta_ex_oplease_incl_finlease",
        "weekly_prices_noisy_corp_actions_split_adj_ols_blume_beta",
        "tlb_leverage_pricing_grid_3tier_dynamic",
        "book_vs_tax_bonus_depreciation_and_dtl",
        "asc842_finance_lease_npv_interest_and_kd",
        "unlabelled_raw_gl_and_noisy_ops_ledger",
        "22file_exhibit_scattered_sec_dataroom_zero_forecast_csvs",
        "form_8ka_asc805_measurement_period_ppa_and_synergy_revision",
        "asc460_irc461h_product_warranty_reserve_nwc_and_dta",
        "irc162m_permanent_executive_sbc_tax_addback",
        "economic_fair_value_bridge_assoc_fmv_repat_wht_pref_arrears",
        "feb_to_may_conversational_superseding_guidance",
        f"seasonal_{interim_label.lower().replace(' ', '_')}_cfs_actual_stub",
        "dual_nol_sec382_expiry_tcja80_rd_credit",
        "l4_5way_incl_recession_minus25pct_stress_bs_balance",
    ]
    if enable_rd_cap:
        features.append(f"damodaran_rd_capitalization_{rd_amort_life}yr_5leg")
    if enable_sec174:
        features.append("irc_sec174_5yr_midyear_rd_tax_amortization_and_dta")
    features.append("callable_senior_notes_yield_to_worst_ytw")
    features.append("damodaran_cash_adjusted_pureplay_peer_beta")
    if enable_def_rev_waterfall:
        features.append(f"asc606_seg1_billings_deferred_rev_waterfall_{int(seg0_defer_pct * 100)}pct")
    if lifo_res_fy0 > 0:
        features.append("lifo_to_fifo_4leg_inventory_cogs_dtl_re")
    if enable_op_lease_cap:
        features.append("asc842_operating_lease_4leg_capitalization_npv_unprinted")
    if conv_debt_mode == "convertible_nss":
        features.append("convertible_nss_purchased_capped_call_overlay")
    if enable_subco:
        features.append(f"damodaran_sovereign_crp_ringfenced_foreign_tax_{f_jur.lower().replace(' ', '_')}_subco_nci")
    if enable_fx_seg:
        features.append(f"fx_segment_{fx_seg_ccy}_forward_curve")
    if delever_wacc:
        features.append("time_varying_deleveraging_wacc_compound_df")
    if use_mckinsey_tv:
        features.append("mckinsey_value_driver_ronic_tv")
    if has_cap_ceiling:
        features.append("capacity_ceiling_and_expansion_capex")
    if has_conv_pref:
        features.append("convertible_preferred_max_liq_vs_conv")
    features.append(conv_debt_mode)
    if report_px_usd:
        features.append(f"fx_{currency}_to_USD")
    prelim_spec.features_enabled = features

    final_truth = solve_dcf(prelim_spec)
    assert final_truth.ev_pgm > 0 and final_truth.ev_exit > 0
    assert final_truth.pgm_equity_value > 0 and final_truth.exit_equity_value > 0
    assert final_truth.pgm_implied_share_price_out > 1.0
    assert math.isfinite(final_truth.terminal_wacc) and 0.055 <= final_truth.terminal_wacc <= 0.220
    assert final_truth.ufcf_discounted_basis[0] > 0
    assert final_truth.ppa_goodwill_created > 0
    assert final_truth.perturb_tgr_plus_50bps_delta_ev > 0
    assert final_truth.perturb_exit_mult_plus_1x_delta_ev > 0
    assert final_truth.perturb_rf_plus_100bps_delta_ev < 0
    assert final_truth.perturb_growth_plus_100bps_delta_ev > 0
    assert final_truth.perturb_recession_minus_25pct_ev_pgm > 0
    assert final_truth.perturb_recession_minus_25pct_delta_ev < 0
    assert final_truth.perturb_recession_minus_25pct_price_out > 0.5
    assert max(abs(x) for x in final_truth.ts_balance_check) < 1e-8
    return prelim_spec
