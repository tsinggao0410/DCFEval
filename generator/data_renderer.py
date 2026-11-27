"""Programmatic multi-filing institutional dataroom renderer v6 (17 Realistic Files, ~280 KB).

Zero formula spoon-feeding; authentic Wall Street forensic complexity:
  1.  FY2025_Form_10K.pdf                  (~21pp: authentic SEC prose, Capped Call overlay, Ring-Fenced Foreign SubCo,
                                            3-Tier TLB Grid, IRC Sec. 163(j), Dual NOLs, Book/Tax Bonus Depr, ASC 842 Leases)
  2.  FY2025_Form_10KA_Amendment.pdf       (March 22 ASC 985-20 audit reclassification moving FY25 R&D -> COGS!)
  3.  Q1_2026_Form_10Q.pdf / H1_...        (Condensed IS + raw 6-line CFS working capital; NO pre-summed UFCF!)
  4.  Form_8K_Acquisition_and_Capital.pdf  (Item 2.01 Jan 1 Stock Acq ASC 805 PPA + PIK Note + Synergies; Item 8.01 Q1 Actions)
  5.  FY2026_DEF14A_Proxy_Statement.pdf    (Basic shares, RSUs, PSU TSR grid, Options/Warrants)
  6.  CapitalIQ_Peer_Comp_Book.pdf         (3pp mixed-scale USD B / EUR M / JPY B peer comp book + Footnote exclusions!)
  7.  Q4_2025_Investor_Day_Guidance.txt    (Feb 20 initial outlook -- partially superseded in Q1/H1 Earnings Call)
  8.  Q1_2026_Earnings_Call_Update.txt     (12-Q&A transcript with conversational bps/CapEx shifts, SOFR & w_D reset)
  9.  SellSide_Broker_Initiation_Jan2026.pdf (STALE Jan 15 pre-10-K/pre-8-K third-party broker report)
  10. Q3_2025_Earnings_Press_Release.pdf   (Historical Q3 2025 context / pre-divestiture press release)
  11. Raw_GL_Trial_Balance.csv             (Original pre-10-K/A GL trial balance, NO Statement_Section column)
  12. raw_operating_ledger.csv             (~420 granular rows incl. VOIDED, INTERCOMPANY, DIVESTED, FREE_PILOT noise)
  13. Form_8KA_PPA_and_Subseq_Amendment.pdf (Mar 26 final ASC 805 PPA & revised synergy/integration plan)
  14. Q4_2025_Investor_Day_Guidance.txt    (Appendix A segment operating framework + foreign FX curves)
  15. peer_weekly_prices.csv               (157 weekly unadjusted close prices: MKT_IDX + 10-12 peers)
  16. corporate_actions.csv                (Forward stock splits + non-split corporate action noise; NO formula hints)
  17. treasury_yield_curve.csv + trace_bond_trades.csv (10-day UST curve + ~250 raw TRACE dirty-price bond prints!)
"""

from __future__ import annotations

import csv
from pathlib import Path

from openpyxl.utils import get_column_letter

from generator.market_sim import (
    generate_peer_price_panel,
    generate_raw_operating_ledger,
    generate_trace_bond_trades,
    generate_treasury_curve_history,
)
from generator.output_contract import (
    FORECAST_HEADER_ROW,
    FORECAST_ROWS,
    INPUT_CELLS,
    SENS_MATRIX_START_COL,
    SENS_TGR_HEADER_ROW,
    SENS_WACC_START_ROW,
    SUMMARY_SHEET,
    THREE_STMT_SHEET,
    TS_HEADER_ROW,
    TS_ROWS,
    WACC_CELLS,
    forecast_col_letter,
)
from generator.pdf_writer import write_text_pdf
from generator.schema import TaskSpec


def _r2(v: float) -> float:
    return round(float(v), 2)


def _sec174_opening_basis(spec: TaskSpec) -> float:
    if not spec.enable_sec174 or len(spec.hist_cont_rd_prior) != 3:
        return 0.0
    h0 = spec.historical[-1]
    adj_rd0 = (h0.rd_gaap_ex_da - h0.rd_one_time - h0.disc_ops_rd) - spec.restatement_rd_to_cogs
    r22, r23, r24 = spec.hist_cont_rd_prior
    return 0.30 * r22 + 0.50 * r23 + 0.70 * r24 + 0.90 * adj_rd0


def _render_10k_pdf(spec: TaskSpec, out_pdf: Path) -> None:
    ccy = spec.currency
    h0 = spec.historical[-1]
    h1 = spec.historical[-2]
    h2 = spec.historical[-3]
    rev = spec.guidance_revision
    acq = spec.acquisition
    sc = spec.subco
    adj_rev0 = _r2(h0.revenue_gaap - h0.disc_ops_revenue)
    adj_rev1 = _r2(h1.revenue_gaap - h1.disc_ops_revenue)
    blended_tax = spec.federal_tax_rate + spec.state_tax_rate * (1.0 - spec.federal_tax_rate)
    sec174_0 = _sec174_opening_basis(spec)
    warr_0 = spec.warranty_reserve_fy0 if spec.enable_warranty_reserve else 0.0
    fy0_dta = _r2((spec.sec382_nol_beginning + spec.post2017_nol_beginning + sec174_0 + warr_0) * blended_tax)
    fy0_dtl = _r2((spec.existing_ppe_net - spec.existing_ppe_tax_basis) * blended_tax)

    lines: list[str] = [
        "UNITED STATES SECURITIES AND EXCHANGE COMMISSION",
        "Washington, D.C. 20549",
        "FORM 10-K -- ANNUAL REPORT PURSUANT TO SECTION 13 OR 15(d) OF THE SECURITIES EXCHANGE ACT OF 1934",
        f"Registrant: {spec.company_name} (Ticker: {spec.fictional_ticker}) | Industry: {spec.sector}",
        f"For the Fiscal Year Ended December 31, {spec.base_fiscal_year} | Filing Date: February 20, {spec.base_fiscal_year + 1}",
        f"Reporting Currency: {ccy} (amounts in millions, except per-share data and where expressly stated)",
        "=" * 92,
        "",
        "TABLE OF CONTENTS",
        "  PART I   -- Item 1. Business | Item 1A. Risk Factors | Item 2. Properties | Item 3. Legal",
        "  PART II  -- Item 7. MD&A | Item 7A. Market Risk | Item 8. Financial Statements & Notes 1-17",
        "  PART III -- Incorporated by reference to FY2026 Definitive Proxy Statement (DEF 14A)",
        "",
        "PART I -- ITEM 1. BUSINESS",
        f"{spec.company_name} ('the Company', 'we', or 'our') is a global provider of engineered platforms,",
        f"connected recurring solutions, and mission-critical lifecycle services across the {spec.sector}",
        "ecosystem. Our solutions serve enterprise, industrial, and institutional customers across",
        "North America, Europe, the Middle East, Africa (EMEA), and Asia-Pacific (APAC). We compete on",
        "product reliability, proprietary embedded software, installed-base switching costs, regulatory",
        "certifications, and global field-service responsiveness.",
        "",
        "Commercial Architecture and Reportable Segments:",
        "Management organizes operations around distinct commercial end-markets and product architectures,",
        "evaluating segment performance primarily on segment revenue and gross margin contribution.",
        f"As of December 31, {spec.base_fiscal_year}, the Company operated {len(spec.segments)} continuing reportable segments:",
    ]
    for s_idx, seg in enumerate(spec.segments, start=1):
        lines.append(f"  {s_idx}. {seg.name} (Primary Commercial Billing Currency: {seg.local_currency})")

    lines += [
        "",
        "Supply Chain, Manufacturing and Quality Assurance:",
        "We operate a hybrid manufacturing and fulfillment footprint balancing owned precision assembly",
        "facilities with qualified tier-one component suppliers across North America, Western Europe, and",
        "East Asia. Critical sub-assemblies undergo dual-source qualification to mitigate single-vendor",
        "disruptions, although specialized optical, semiconductor, and specialty alloy inputs remain",
        "subject to periodic global lead-time volatility. Quality management systems at all principal",
        "sites maintain ISO 9001 and sector-specific compliance certifications audited annually.",
        "",
        "Human Capital Resources:",
        f"As of December 31, {spec.base_fiscal_year}, we employed approximately 15,240 full-time employees globally, including",
        "4,180 research, software, and application engineers, 5,860 manufacturing and field-service",
        "technicians, 3,290 commercial sales and customer-success specialists, and 1,910 corporate",
        "finance, legal, and administrative personnel. Approximately 11% of our European workforce is",
        "covered by works councils or national collective bargaining frameworks. Voluntary turnover",
        f"declined by 140 basis points in FY{spec.base_fiscal_year} to 8.4%, supported by broad-based equity incentives.",
        "",
        "Intellectual Property and Regulatory Environment:",
        "We hold over 640 issued patents and 210 pending patent applications worldwide covering core",
        "hardware architectures, control algorithms, and telemetry protocols, supplemented by registered",
        "trademarks and trade secrets. Our operations are subject to environmental, occupational health,",
        "export control, data privacy (including GDPR and state privacy frameworks), and product safety",
        "regulations across each jurisdiction in which we operate.",
        "",
        "===PAGEBREAK===",
        "ITEM 1A. RISK FACTORS",
        "Investing in our securities involves significant risks. The principal operational, financial,",
        "regulatory, and macroeconomic risks facing the Company include the following:",
        "",
        "1. Cyclical Enterprise Capital Spending and Macroeconomic Slowdowns:",
        "   Demand for our flagship systems and capacity-linked platforms correlates with industrial",
        "   production, enterprise IT budgets, and credit availability. Extended macroeconomic downturns",
        "   or customer deferrals of large capital projects could depress order intake, lower factory",
        "   utilization, and compress consolidated operating margins.",
        "",
        "2. Component Cost Inflation, Trade Policy and Tariff Exposure:",
        "   Changes in bilateral tariffs, customs duties, and cross-border export controls can elevate",
        "   landed bill-of-materials costs faster than contractual price escalators pass through to",
        "   customers. Near-term segment gross margins may face temporary compression prior to supplier",
        "   re-negotiations and regional sourcing realignment.",
        "",
        "3. Capital Expansion Execution and Commissioning Delays:",
        "   Multi-year facility expansions require specialized equipment procurement, environmental",
        "   permitting, and utility interconnects. Vendor delivery bottlenecks can shift discrete",
        "   expansion capital expenditures across fiscal periods or temporarily cap unit shipment",
        "   volumes until new production lines achieve full commercial qualification.",
        "",
        "4. Foreign Exchange Translation and Cross-Border Tax Ring-Fencing:",
        "   International subsidiaries billing in foreign currencies expose consolidated revenue and",
        f"   earnings to translation volatility against our {ccy} reporting currency. Furthermore, statutory",
        "   tax losses, net operating loss carryforwards, or accelerated domestic tax depreciation in",
        "   one tax jurisdiction generally cannot offset taxable income earned by ring-fenced foreign",
        "   operating subsidiaries.",
        "",
        "5. Indebtedness, Floating-Rate Pricing Grids and Interest Deductibility Limitations:",
        "   Our capital structure incorporates floating-rate senior secured term debt, fixed-rate",
        "   notes, and acquisition financing. Fluctuations in benchmark SOFR and changes in our gross",
        "   leverage ratio directly alter contractual borrowing spreads under our credit agreement",
        "   pricing grid. Additionally, under Internal Revenue Code Section 163(j), annual US federal",
        "   business interest deductions are subject to statutory limitations based on adjusted taxable",
        "   income, potentially increasing near-term cash tax outflows during periods of elevated leverage.",
        "",
        "===PAGEBREAK===",
        "ITEM 1A. RISK FACTORS (CONTINUED)",
        "6. Acquisition Integration, Purchase Accounting and Synergy Realization:",
        "   Strategic acquisitions involve substantial integration risks, including retaining key target",
        "   engineering and sales personnel, harmonizing ERP systems, achieving projected cost synergies",
        "   within anticipated timeframes, and managing one-time restructuring costs. Stock acquisitions",
        "   without tax basis step-up elections generate non-tax-deductible purchase price allocation",
        "   depreciation and amortization alongside sizable deferred tax liabilities and goodwill.",
        "",
        "7. Tax Depreciation Unwind and Section 382 NOL Expiration Risk:",
        "   Accelerated first-year bonus depreciation under IRC Section 168(k) reduces near-term cash",
        "   taxes while generating deferred tax liabilities that reverse in subsequent periods. Pre-2018",
        "   acquired net operating losses subject to IRC Section 382 annual usage ceilings expire unused",
        "   if domestic taxable income is insufficient prior to statutory expiration dates.",
        "",
        "8. Cybersecurity, Cloud Service Continuity and Data Protection:",
        "   A material security breach, ransomware incident, or prolonged outage across our cloud",
        "   telemetry infrastructure could trigger customer SLA penalties, remediation expenses, and",
        "   reputational harm across enterprise accounts.",
        "",
        "ITEM 2. PROPERTIES",
        "Our corporate headquarters occupies 185,000 square feet of leased office and R&D laboratory",
        "space in the United States under a long-term agreement expiring in 2033. Globally, we operate",
        "14 owned and 17 leased manufacturing, engineering, and distribution facilities totaling",
        "approximately 4.8 million square feet. Management believes existing facilities, supplemented by",
        "planned capacity expansions, are adequate to meet projected multi-year demand.",
        "",
        "ITEM 3. LEGAL PROCEEDINGS",
        "From time to time, the Company is party to routine commercial disputes, employment claims, and",
        "intellectual property assertions arising in the ordinary course of business. During FY2025, the",
        "Company reached a final settlement resolving a legacy antitrust inquiry (reflected in Note 4).",
        f"As of December 31, {spec.base_fiscal_year}, management is not aware of any pending unaccrued legal proceeding",
        "reasonably expected to have a material adverse effect on consolidated financial position.",
        "",
        "===PAGEBREAK===",
        "PART II -- ITEM 7. MANAGEMENT'S DISCUSSION AND ANALYSIS OF FINANCIAL CONDITION AND RESULTS",
        "Executive Overview:",
        f"Fiscal year {spec.base_fiscal_year} marked a pivotal strategic transition for {spec.company_name}. During the fourth",
        f"quarter of FY{spec.base_fiscal_year}, we completed the divestiture of our legacy non-core hardware unit (Note 15)",
        "to sharpen focus on higher-margin recurring platforms and core engineered solutions.",
        f"GAAP consolidated revenue totaled {h0.revenue_gaap:,.2f} {ccy}M in FY{spec.base_fiscal_year}, compared with {h1.revenue_gaap:,.2f} {ccy}M in FY{spec.base_fiscal_year - 1}",
        f"and {h2.revenue_gaap:,.2f} {ccy}M in FY{spec.base_fiscal_year - 2}. Excluding discontinued operations, continuing consolidated revenue",
        f"was {adj_rev0:,.2f} {ccy}M in FY{spec.base_fiscal_year} versus {adj_rev1:,.2f} {ccy}M in FY{spec.base_fiscal_year - 1}.",
        "",
        "Supporting Trial Balance and Granular Operational Disclosures:",
        "Audited multi-year account-level general ledger balances underlying our financial statements",
        "are published in the accompanying data supplement `Raw_GL_Trial_Balance.csv`. Granular FY2025",
        "continuing shipment volumes, active customer cohorts, and facility utilization records are",
        "published in `raw_operating_ledger.csv` (which also records historical divested-unit and",
        "unbilled pilot activity flagged under the Status field).",
        "",
        "Operating Expense Discipline and Margin Drivers:",
        f"In FY{spec.base_fiscal_year}, GAAP operating expenses reflected both residual expenses of the divested hardware",
        "unit and discrete non-recurring charges associated with acquired IPR&D rationalization,",
        "distributor contract exits, and legal/M&A advisory settlements (detailed in Note 4 and Note 15).",
        "Management evaluates recurring cost leverage on a continuing adjusted basis (excluding",
        "discontinued operations and non-recurring items, while retaining stock-based compensation as an",
        "ongoing economic operating cost of attracting and retaining technical talent).",
        "",
        "Liquidity, Capital Resources and Post-Year-End Strategic Actions:",
        f"As of December 31, {spec.base_fiscal_year}, consolidated unrestricted cash and cash equivalents totaled {spec.bs_unrestricted_cash:,.2f} {ccy}M,",
        f"supplemented by {spec.bs_short_term_investments:,.2f} {ccy}M of short-term marketable securities and an undrawn senior revolving",
        "credit facility. Subsequent to year-end, the Company completed a strategic stock acquisition on",
        f"January 1, {spec.base_fiscal_year + 1} and executed secondary capital allocation transactions prior to the end of Q1,",
        "all formally reported on SEC Form 8-K (`Form_8K_Acquisition_and_Capital.pdf`).",
        "",
        "===PAGEBREAK===",
        "ITEM 7. MD&A -- CRITICAL ACCOUNTING POLICIES AND ESTIMATES",
        "Preparation of consolidated financial statements in conformity with US GAAP requires management",
        "to make estimates and assumptions affecting reported assets, liabilities, revenues, and expenses:",
        "  * Business Combinations (ASC 805): Identifiable tangible and intangible assets acquired in",
        "    business combinations are recorded at acquisition-date fair value based on independent",
        "    valuation appraisals. Any excess purchase price over fair value of identifiable net assets",
        "    (net of associated deferred tax liabilities on non-deductible basis differences) is",
        "    recorded as goodwill.",
        "  * Income Taxes and Deferred Tax Valuation (ASC 740): Deferred tax assets and liabilities are",
        "    recognized for temporary differences between financial reporting and income tax bases,",
        "    operating loss carryforwards, and disallowed interest carryforwards using enacted statutory",
        "    tax rates. Based on projected taxable earnings, no valuation allowance is recorded.",
        "  * Leases (ASC 842): Finance lease liabilities are measured at the present value of future",
        "    minimum lease payments discounted at the Company's incremental borrowing rate.",
        "  * Defined Benefit Pension Obligations (ASC 715): Net funded status equals Projected Benefit",
        "    Obligation less fair value of plan assets; employer contributions are tax-deductible.",
        "",
        "ITEM 7A. QUANTITATIVE AND QUALITATIVE DISCLOSURES ABOUT MARKET RISK",
        "Interest Rate Risk: Our Term Loan B and Revolving Credit Facility bear floating interest tied",
        "to benchmark SOFR plus an applicable leverage-based margin. Each 100 bps increase in SOFR raises",
        "annualized cash interest expense proportionately on floating-rate principal outstanding.",
        "Foreign Currency Risk: Approximately one-third of consolidated sales are invoiced in foreign",
        "currencies. We hedge short-dated (<90 day) balance-sheet receivables via currency forwards while",
        "leaving multi-year operating translation flows unhedged.",
        "Credit Risk: Cash equivalents and marketable securities are held exclusively in Tier-1 sovereign",
        "treasury bills, government money market funds, and A-/A3 or higher corporate instruments.",
    ]
    if sc.enabled:
        lines += [
            "",
            f"Sovereign Country Risk Exposure ({sc.jurisdiction} Operating Subsidiary):",
            f"  * Foreign Operating Jurisdiction:                    {sc.jurisdiction}",
            f"  * Sovereign 10-Year Default Spread (CDS / Rating):   {sc.sov_default_spread:.4%} ({sc.sov_default_spread * 10000:.0f} bps)",
            f"  * Foreign Equity-to-Bond Relative Volatility Ratio:  {sc.eq_bond_vol_ratio:.2f}x (sigma_E / sigma_B)",
        ]
    lines += [
        "",
        "===PAGEBREAK===",
        "PART II -- ITEM 8. NOTES TO CONSOLIDATED FINANCIAL STATEMENTS",
        "",
        "NOTE 1 -- SUMMARY OF SIGNIFICANT ACCOUNTING POLICIES",
        "Basis of Presentation and Consolidation:",
        "The consolidated financial statements include the accounts of the Company and all majority-owned",
        "subsidiaries. All material intercompany transactions and balances have been eliminated in",
        "consolidation. Equity interests held by third-party minority investors in consolidated",
        "subsidiaries are reported as Non-Controlling Interest within stockholders' equity (Note 8).",
        "",
        "Revenue Recognition (ASC 606):",
    ]
    if spec.enable_def_rev_waterfall:
        seg0_nm = spec.segments[0].name
        lines += [
            f"Upfront-Billed Annual Customer Contracts -- Segment 1 (`{seg0_nm}`):",
            f"Segment 1 contracts are billed annually upfront upon contract inception or renewal; operational",
            f"driver schedules (`Q4_{spec.base_fiscal_year}_Investor_Day_Guidance.txt` and `raw_operating_ledger.csv`) measure annual",
            f"Segment 1 Gross Billings. Pursuant to ASC 606, exactly {spec.seg0_defer_pct:.0%} of each fiscal year's Segment 1",
            f"Gross Billings is deferred into Current Deferred Revenue (GL 2040) at year-end and recognized",
            f"as GAAP revenue in the immediately following fiscal year, with the remaining {1.0 - spec.seg0_defer_pct:.0%} recognized",
            f"in the year billed. Opening December 31, {spec.base_fiscal_year} Deferred Revenue (GL 2040 = {h0.deferred_rev:,.2f} {ccy}M) is",
            f"recognized in full as Segment 1 GAAP revenue during FY{spec.base_fiscal_year + 1}E. Guided Segment 1 gross margins",
            "apply to GAAP recognized revenue. All other operating segments recognize revenue at delivery",
            "with zero deferred revenue balance.",
        ]
    else:
        lines += [
            "Product and hardware revenues are recognized at the point in time control transfers to the",
            "customer, generally upon shipment or customer acceptance. Subscription, software telemetry, and",
            "maintenance service contracts are recognized ratably over the contractual service period, with",
            "advance customer billings recorded as current Deferred Revenue until performance obligations",
            "are satisfied.",
        ]
    lines += [
        "",
        "Stock-Based Compensation (ASC 718):",
        "Equity awards (RSUs, PSUs, and options) are measured at grant-date fair value and expensed",
        "straight-line over requisite service periods within R&D, S&M, and G&A expenses. Non-cash SBC",
        "expense is added back within operating cash flows and credited to Common Stock and APIC.",
        "",
        "Inventories and Trade Receivables:",
        (
            "Parent manufacturing inventories (raw materials, work in process, finished goods) are carried "
            "on a Last-In, First-Out (LIFO) basis in the audited GAAP trial balance (see Note 5 for LIFO "
            "reserve disclosures). Trade accounts receivable are presented net of an allowance for credit losses."
            if spec.lifo_reserve_fy0 > 0
            else "Inventories (raw materials, work in process, finished goods) are stated at the lower of FIFO "
            "cost or net realizable value. Trade accounts receivable are presented net of an allowance for credit losses."
        ),
        "",
        "===PAGEBREAK===",
        "NOTE 2 -- CASH, MARKETABLE SECURITIES, TREASURY & DIVIDEND POLICY",
        f"As of December 31, {spec.base_fiscal_year}, consolidated cash and liquidity balances comprised:",
        f"  * Unrestricted Cash and Cash Equivalents (GL 1011 + 1012):    {spec.bs_unrestricted_cash:10,.2f} {ccy}M",
        f"  * Short-Term Marketable Investments (GL 1030):              {spec.bs_short_term_investments:10,.2f} {ccy}M",
        f"  * Restricted Cash Pledged as Collateral (GL 1020):          {spec.bs_restricted_cash:10,.2f} {ccy}M",
        "",
        "Restricted cash secures customs bonds, performance guarantees, and escrow agreements and is",
        "legally unavailable for debt service or general corporate liquidity. Short-term marketable",
        "investments consist of liquid 91-day to 12-month investment-grade fixed-income instruments",
        "maintained outside working capital (held constant on the projected Balance Sheet).",
        "",
        "Treasury Liquidity, Interest Income and Shareholder Return Policies:",
        f"  * Minimum Operating Cash Balance: Management maintains a minimum unrestricted operating cash",
        f"    buffer equal to {spec.min_operating_cash_pct_adj_rev:.2%} of FY{spec.base_fiscal_year}A Parent continuing adjusted revenue to fund",
        "    intraday global payroll and working capital timing.",
        f"  * Cash Interest Income Yield: Beginning-of-year unrestricted cash earns {spec.cash_interest_yield:.2%} per annum.",
        f"  * Standing Common Dividend Policy: Annual cash dividends equal {spec.dividend_payout_ratio:.2%} of positive annual",
        "    GAAP Net Income (zero dividend paid in any year where Net Income is zero or negative).",
        "",
        "NOTE 3 -- FAIR VALUE MEASUREMENTS (ASC 820)",
        f"At December 31, {spec.base_fiscal_year}, assets measured at fair value on a recurring basis consisted solely of",
        "Level 1 government money market funds (classified within GL 1012) and Level 2 investment-grade",
        f"short-term marketable securities (GL 1030, {spec.bs_short_term_investments:,.2f} {ccy}M). The Company held no Level 3 financial",
        f"instruments and recorded no transfers between fair value hierarchy levels during FY{spec.base_fiscal_year} or FY{spec.base_fiscal_year - 1}.",
        "",
        "===PAGEBREAK===",
        "NOTE 4 -- NON-RECURRING OPERATING CHARGES AND STOCK-BASED COMPENSATION",
        f"During FY{spec.base_fiscal_year}, GAAP operating expenses (excluding D&A) included the following non-recurring items",
        "isolated in dedicated General Ledger accounts (`Raw_GL_Trial_Balance.csv`):",
        f"  * GL 6185 (within GAAP R&D): {h0.rd_one_time:,.2f} {ccy}M one-time acquired IPR&D write-off and legacy lab closure.",
        f"  * GL 6285 (within GAAP S&M): {h0.sm_one_time:,.2f} {ccy}M one-time distributor contract termination charge.",
        f"  * GL 6385 (within GAAP G&A): {h0.ga_one_time:,.2f} {ccy}M one-time antitrust settlement and transaction advisory fees.",
        "",
        "Forecast Non-Cash Stock-Based Compensation (ASC 718):",
        "Projected non-cash SBC expense is embedded within Parent continuing R&D, S&M, and G&A operating",
        "expenses (not incremental to guided OpEx margins) and is budgeted as the following percentage of",
        "Parent Continuing Revenue (excluding acquired TargetCo revenue):",
        "  " + ", ".join(f"FY{spec.base_fiscal_year + 1 + i}E: {spec.sbc_pct_included_in_opex[i]:.2%}" for i in range(spec.forecast_years)),
        "",
        "Research & Development Programs (ASC 730 -- Commercial Useful Life & Historical Continuing Spend):",
    ]
    if spec.enable_rd_cap:
        L_rd = spec.rd_amort_life
        prior_parts = [
            f"FY{spec.base_fiscal_year - (len(spec.hist_cont_rd_prior) - j)}A: {val:,.2f} {ccy}M"
            for j, val in enumerate(spec.hist_cont_rd_prior)
        ]
        lines += [
            f"Parent continuing R&D engineering programs generate multi-year proprietary platforms with an",
            f"estimated commercial useful life of exactly {L_rd} years (straight-line). For US federal income",
            "tax purposes, qualifying domestic R&D expenditures incurred in tax years beginning after",
            "December 31, 2021 are subject to mandatory capitalization and amortization under IRC Section 174",
            "(see Note 12 -- Income Taxes).",
            f"Audited prior-year Parent continuing R&D expense (ex-D&A, continuing operations basis):",
            "  " + " | ".join(prior_parts),
            f"  (FY{spec.base_fiscal_year}A Parent continuing R&D derives from the audited FY{spec.base_fiscal_year} continuing P&L as amended.)",
            "",
        ]
    else:
        lines += [
            "Parent R&D expenditures consist solely of routine short-cycle maintenance and customer-specific",
            "configuration with commercial useful life under 1 year (expensed as incurred; no multi-year",
            "R&D capitalization life applies).",
            "",
        ]
    lines += [
        "NOTE 5 -- INVENTORIES (LIFO RESERVE) AND DERIVATIVE INSTRUMENTS",
    ]
    if spec.lifo_reserve_fy0 > 0:
        lines += [
            f"Parent inventory balances in `Raw_GL_Trial_Balance.csv` (GL 1210-1230) are accounted for under",
            "the Last-In, First-Out (LIFO) inventory valuation method pursuant to ASC 330. The excess of",
            "current replacement / FIFO cost over stated LIFO carrying values (the LIFO Reserve) was:",
            f"  * LIFO Reserve as of December 31, {spec.base_fiscal_year - 1}:  {spec.lifo_reserve_fy_prev:10,.2f} {ccy}M",
            f"  * LIFO Reserve as of December 31, {spec.base_fiscal_year}:  {spec.lifo_reserve_fy0:10,.2f} {ccy}M",
            f"No LIFO layer liquidations occurred in FY{spec.base_fiscal_year}.",
            "",
        ]
    else:
        lines += [
            "All inventories are accounted for under the FIFO method; LIFO reserve is $0.00.",
            "",
        ]
    lines += [
        f"Derivatives: At December 31, {spec.base_fiscal_year}, the Company held short-dated (<90 day) foreign exchange forward contracts",
        f"with aggregate notional value of {_r2(adj_rev0 * 0.04):,.2f} {ccy}M hedging balance-sheet monetary receivables and",
        "payables. Net fair value of open derivative positions was immaterial (<0.1M). The Company does",
        "not designate multi-year foreign earnings translation hedges.",
        "",
        "===PAGEBREAK===",
        "NOTE 6 -- PROPERTY, PLANT & EQUIPMENT (BOOK VS. TAX DEPRECIATION), INTANGIBLES & GOODWILL",
        f"GAAP Book Property, Plant & Equipment (as of December 31, {spec.base_fiscal_year}, prior to Jan 1, {spec.base_fiscal_year + 1} M&A):",
        f"  * Net Book PP&E at December 31, {spec.base_fiscal_year}: {spec.existing_ppe_net:,.2f} {ccy}M (GL 1510 gross + GL 1520 accum. depr.).",
        f"  * Existing Parent Net Book PP&E depreciates straight-line over exactly {spec.existing_ppe_remaining_life} remaining years.",
        f"  * All post-closing consolidated capital expenditures (Parent maintenance, Parent discrete",
        f"    expansion, and TargetCo maintenance CapEx) are depreciated straight-line for GAAP book",
        f"    purposes over {spec.new_capex_useful_life} years applying the half-year convention (half-year depreciation in",
        f"    placement year, full annual depreciation in intermediate years, and half-year in tail year).",
        "",
        "US Federal Income Tax PP&E & Accelerated Bonus Depreciation (IRC Sec. 168(k)):",
        f"  * Existing Parent Tax PP&E Basis at December 31, {spec.base_fiscal_year}: {spec.existing_ppe_tax_basis:,.2f} {ccy}M.",
        f"    The historical excess of GAAP book PP&E over tax PP&E basis ({spec.existing_ppe_net - spec.existing_ppe_tax_basis:,.2f} {ccy}M) accounts",
        f"    for the Company's December 31, {spec.base_fiscal_year} Deferred Tax Liability of {fy0_dtl:,.2f} {ccy}M (GL 2450).",
        f"    Existing Parent tax PP&E basis depreciates straight-line over {spec.existing_ppe_tax_life} remaining tax years",
        f"    (FY{spec.base_fiscal_year + 1}E through FY{spec.base_fiscal_year + spec.existing_ppe_tax_life}E).",
        f"  * New Consolidated Capital Expenditures Tax Depreciation: Eligible for {spec.tax_bonus_depr_pct:.0%} immediate",
        f"    first-year bonus depreciation under IRC Sec. 168(k) in the year placed in service; the",
        f"    remaining {1.0 - spec.tax_bonus_depr_pct:.0%} tax basis depreciates straight-line over {spec.tax_capex_useful_life} years under the",
        "    standard IRS half-year convention.",
        "",
        f"Finite-Lived Acquired Intangibles at December 31, {spec.base_fiscal_year} (Parent Pre-Acquisition):",
        "Book amortization equals tax-deductible amortization for existing Parent intangible tranches.",
        f"  {'Intangible Asset Class':44s} | {'Net Book Value (' + ccy + 'M)':>22s} | {'Remaining Life':>14s}",
        "  " + "-" * 86,
    ]
    for tr in spec.intangible_tranches:
        lines.append(f"  {tr.name:44s} | {tr.remaining_book_value:22,.2f} | {tr.remaining_years:>10d} yrs")

    lines += [
        "",
        f"Goodwill (GL 1650): {spec.goodwill_fy0:,.2f} {ccy}M at December 31, {spec.base_fiscal_year} (prior to January 1, {spec.base_fiscal_year + 1} acquisition",
        "disclosed on Form 8-K). Goodwill is indefinite-lived, non-amortizing, and tested annually for",
        "impairment under ASC 350; zero impairment charges were recorded or projected.",
        "",
        "===PAGEBREAK===",
        "NOTE 7 -- GEOGRAPHIC DISAGGREGATION AND CUSTOMER CONCENTRATION",
        "Continuing external revenue by customer domicile was distributed approximately as follows:",
        "North America 53.5%, EMEA 28.0%, and APAC / Rest of World 18.5%. Long-lived tangible assets",
        "located outside the United States represent approximately 34% of consolidated net PP&E.",
        f"No single external customer accounted for more than 6.5% of consolidated revenue in FY{spec.base_fiscal_year}",
        "or more than 7.0% of gross trade accounts receivable as of year-end.",
        "",
        "NOTE 8 -- CONSOLIDATED SUBSIDIARIES, RING-FENCED FOREIGN TAXATION & NON-CONTROLLING INTEREST",
    ]
    if sc.enabled:
        sub_seg = spec.segments[sc.segment_index]
        lines += [
            f"The Company holds a {sc.parent_ownership_pct:.1%} controlling equity ownership interest in {sc.name} ('SubCo'),",
            f"a standalone operating subsidiary domiciled in {sc.jurisdiction} whose commercial activities represent",
            f"100% of the `{sub_seg.name}` reporting segment. Unaffiliated minority institutional investors",
            f"hold the remaining {1.0 - sc.parent_ownership_pct:.1%} equity stake. SubCo is consolidated 100% line-by-line in the",
            f"Company's consolidated statements; on the GAAP Consolidated Balance Sheet (GL 3300), NCI is",
            f"carried at historical book value of {sc.book_nci_on_bs:,.2f} {ccy}M (held constant on forward GAAP Balance Sheets).",
            "",
            f"Ring-Fenced Foreign Corporate Taxation ({sc.jurisdiction}):",
            f"{sc.name} is legally incorporated and tax-resident in {sc.jurisdiction}, filing standalone corporate",
            f"income tax returns at a statutory corporate tax rate of {sc.subco_tax_rate:.2%} (no foreign NOL carryforwards;",
            "zero foreign tax if standalone EBIT <= 0). SubCo is excluded from the Company's US domestic",
            "consolidated federal/state tax return; all Parent and acquisition debt obligations are domiciled",
            "within the US domestic tax group.",
            "",
            f"Standalone Operating & Capital Structure Disclosures for {sc.name}:",
            f"  * Functional / Local Currency:                {sc.subco_local_currency} (Valuation-Date Spot FX = {sc.subco_spot_fx_to_rc:.4f} {ccy} per 1 {sc.subco_local_currency}; see 10-Q Note 4)",
            f"  * Standalone Revenue & Gross Profit:          100% of `{sub_seg.name}` segment projections (translated to {ccy} via Forward FX)",
            f"  * FY{spec.base_fiscal_year}A Standalone Base Revenue (Local Ccy): {sc.subco_base_rev_local:10,.2f} {sc.subco_local_currency}M (translate at Spot FX for {ccy}M base)",
            f"  * Standalone OpEx (ex-D&A, % SubCo Rev):      {sc.subco_opex_pct_rev:10.2%}",
            f"  * Standalone D&A (% SubCo Rev):               {sc.subco_da_pct_rev:10.2%}",
            f"  * Standalone CapEx (% SubCo Rev):             {sc.subco_capex_pct_rev:10.2%}",
            f"  * Standalone Operating NWC (% SubCo Rev):     {sc.subco_nwc_pct_rev:10.2%} (FY{spec.base_fiscal_year}A base NWC = pct x FY{spec.base_fiscal_year}A SubCo Rev in {ccy})",
            f"  * Foreign Statutory Tax Rate ({sc.jurisdiction}): {sc.subco_tax_rate:10.2%}",
            f"  * Standalone Unlevered Asset Beta:            {sc.subco_unlevered_beta:10.3f} (SubCo Debt Beta = {sc.subco_debt_beta:.3f})",
            f"  * Standalone Target Debt Weight (w_D):        {sc.subco_target_wd:10.2%}",
            f"  * Standalone Pre-Tax Cost of Debt ({ccy} Kd):  {sc.subco_pretax_kd:10.2%}",
            f"  * Standalone Size Premium (SP):               {sc.subco_size_premium:10.2%} (shares Parent Rf & US ERP; 100% {sc.jurisdiction} CRP per Item 7A)",
            f"  * Standalone Perpetuity Growth Rate (g):      {sc.subco_tgr:10.2%} (Standard Gordon Growth TV in {ccy})",
            f"  * Ring-Fenced Cash / Debt (Local Currency):   Cash = {sc.subco_cash_local:,.2f} {sc.subco_local_currency}M | Debt = {sc.subco_debt_local:,.2f} {sc.subco_local_currency}M",
            f"    (Translate local ring-fenced cash and debt at Valuation-Date Spot FX into {ccy} for SubCo EV-to-Equity bridge.)",
            "  * Seasonality: SubCo cash flow accrues evenly across fiscal quarters (pro-rata remaining year",
            "    stub fraction applies to Year 1 standalone discounting).",
        ]
    else:
        lines += [
            f"Non-Controlling Interest (GL 3300) of {spec.non_controlling_interest_book:,.2f} {ccy}M reflects passive legacy minority",
            "distribution interests whose book carrying amount approximates fair market value. All continuing",
            "operating segments are 100% consolidated within the domestic tax group.",
        ]

    lines += [
        "",
        "===PAGEBREAK===",
        "NOTE 9 -- COMMITMENTS, CONTINGENCIES & ASC 460 PRODUCT WARRANTY LIABILITY RESERVE",
        f"Unconditional cloud hosting, logistics, and component supply commitments total {_r2(adj_rev0 * 0.08):,.2f} {ccy}M",
        f"through FY{spec.base_fiscal_year + 4}, all incurred in the ordinary course of business and embedded within guided",
        "COGS and operating expenses. Standby letters of credit issued for customs guarantees totaled",
        f"{_r2(spec.bs_restricted_cash * 0.65):,.2f} {ccy}M with zero draws as of December 31, {spec.base_fiscal_year}.",
        "",
    ]
    if spec.enable_warranty_reserve:
        lines += [
            "Product Warranty Liability Reserve Roll-Forward (ASC 460 / GL 2080):",
            "The Company provides multi-year commercial equipment and service-level warranties on Parent",
            "continuing revenue streams. Estimated warranty obligations are accrued at point of sale within",
            "Parent Cost of Goods Sold (already embedded within guided Parent segment gross margins; do not",
            "double-count in COGS) and recorded as an operating current liability in GL 2080:",
            f"  * Opening Warranty Liability Reserve (Dec 31, {spec.base_fiscal_year}, GL 2080): {spec.warranty_reserve_fy0:10,.2f} {ccy}M",
            f"  * Annual GAAP Warranty Accrual Provision (Embedded in COGS):     {spec.warranty_prov_pct:10.2%} of Parent Continuing Revenue",
            f"  * Annual Cash Warranty Claims Settled (Paid in Cash):            {spec.warranty_claim_pct:10.2%} of Beginning-of-Year Reserve",
            "  * TargetCo assumes no warranty reserves at acquisition closing ($0 acquired warranty liability).",
            "  * Tax Deductibility: See Note 12 (IRC Section 461(h) economic performance timing & Warranty DTA).",
            "",
        ]
    lines += [
        "NOTE 10 -- DEBT, LEVERAGE PRICING GRID, REVOLVER AND UNAMORTIZED ISSUANCE COSTS",
        f"Long-term and short-term debt obligations as of December 31, {spec.base_fiscal_year} (prior to January 1, {spec.base_fiscal_year + 1}",
        f"acquisition financing and Q1 capital actions reported on Form 8-K; {ccy} millions):",
        "",
        f"  {'Tranche':44s} | {'Principal':>10s} | {'Unamort.':>8s} | {'Carrying':>10s} | {'Contractual Terms':>16s}",
        "  " + "-" * 94,
    ]
    tot_p, tot_u = 0.0, 0.0
    for dt in spec.debt_tranches:
        carr = dt.principal - dt.unamortized_discount_or_cost
        tot_p += dt.principal
        tot_u += dt.unamortized_discount_or_cost
        rterm = "SOFR+Grid" if dt.rate_type == "floating" else f"{dt.coupon_or_spread:.2%} semi-ann"
        lines.append(f"  {dt.name[:44]:44s} | {dt.principal:10,.2f} | {dt.unamortized_discount_or_cost:8,.2f} | {carr:10,.2f} | {rterm:>16s}")
    lines.append("  " + "-" * 94)
    lines.append(f"  {'Total Parent Balance Sheet Debt (GL 2210-2290)':44s} | {tot_p:10,.2f} | {tot_u:8,.2f} | {tot_p - tot_u:10,.2f} |")
    lines.append("")
    lines.append("Secondary market institutional credit transaction prints (FINRA TRACE) for fixed, convertible,")
    lines.append("and post-closing acquisition notes are published in `trace_bond_trades.csv` (US Treasury")
    lines.append("benchmark yields in `treasury_yield_curve.csv`). Complete leverage pricing grids, revolver")
    lines.append("commitment fees, step-up coupon covenants, cash-sweep waterfalls, and PIK-toggle provisions are")
    lines.append("filed as `Exhibit_10_1_Credit_Agreement_Extract.pdf`. Any equity-linked derivative overlays")
    lines.append("entered concurrently with convertible debt offerings are filed under `Exhibit_10_2_Capped_Call_Confirmation.pdf`.")
    lines.append("")

    for dt in spec.debt_tranches:
        if dt.rate_type == "floating":
            lines += [
                f"  * {dt.name} (Matures {dt.maturity_year}): Floating rate at SOFR + Leverage Pricing Grid",
                f"    (February 20, {spec.base_fiscal_year + 1} SOFR quote = {rev.sofr_feb_draft:.4%}; see Exhibit 10.1 for pricing tiers, mandatory",
                "    amortization, and excess cash sweep terms).",
            ]
        elif dt.rate_type == "convertible_physical":
            lines += [
                f"  * {dt.name} (Matures {dt.maturity_year}): Full Physical Settlement convertible notes bearing a",
                f"    contractual semi-annual coupon of {dt.coupon_or_spread:.4%}, convertible at {dt.conversion_price:,.2f} {ccy}/share",
                "    (principal settled 100% in common shares upon conversion if in-the-money).",
            ]
        elif dt.rate_type == "convertible_nss":
            lines += [
                f"  * {dt.name} (Matures {dt.maturity_year}): Net Share Settled (Instrument C) convertible notes",
                f"    bearing a contractual semi-annual coupon of {dt.coupon_or_spread:.4%}, with an initial conversion price of",
                f"    {dt.conversion_price:,.2f} {ccy}/share (principal settled in cash; excess value above par settled in common shares).",
                "    See Exhibit 10.2 for concurrent equity hedge / capped call transaction terms.",
            ]
        else:
            lines.append(
                f"  * {dt.name} (Matures {dt.maturity_year}): Base contractual semi-annual fixed coupon of {dt.coupon_or_spread:.4%};"
                " bullet maturity (subject to leverage step-up covenant in Exhibit 10.1)."
            )

    lines += [
        "",
        "Unamortized Debt Issuance Costs & Systematic Debt Beta:",
        f"  * Unamortized Debt Issuance Costs (GL 2290, {tot_u:,.2f} {ccy}M): Amortized straight-line over {spec.debt_cost_amort_years} years",
        f"    ({_r2(tot_u / spec.debt_cost_amort_years):,.2f} {ccy}M/yr until fully amortized) as non-cash Debt Cost Amortization.",
        f"  * Systematic Debt Beta (beta_D) for capital-structure beta unlevering/re-levering: {spec.debt_beta:.3f}.",
        "",
        "===PAGEBREAK===",
        "NOTE 11 -- ASC 842 FINANCE & OPERATING LEASES, ASSOCIATES & DEFINED BENEFIT PENSION",
        f"Finance Leases (ASC 842): Scheduled undiscounted future minimum annual finance lease payments",
        f"as of December 31, {spec.base_fiscal_year} (discounted at Incremental Borrowing Rate of {spec.lease_ibr:.2%}, reconciling to GL 2310):",
        f"  FY{spec.base_fiscal_year + 1}: {spec.lease_payments_schedule[0]:,.2f} | FY{spec.base_fiscal_year + 2}: {spec.lease_payments_schedule[1]:,.2f} | FY{spec.base_fiscal_year + 3}: {spec.lease_payments_schedule[2]:,.2f} | FY{spec.base_fiscal_year + 4}: {spec.lease_payments_schedule[3]:,.2f} | FY{spec.base_fiscal_year + 5}: {spec.lease_payments_schedule[4]:,.2f}",
        f"  Thereafter (two equal annual installments in FY{spec.base_fiscal_year + 6} and FY{spec.base_fiscal_year + 7}): {spec.lease_payments_schedule[5] + spec.lease_payments_schedule[6]:,.2f} {ccy}M total.",
        f"  Finance lease liabilities are held constant over the forecast horizon as leases roll and bear",
        f"  annual cash interest at the {spec.lease_ibr:.2%} IBR recognized within Cash Interest Expense (finance",
        "  lease ROU amortization is already embedded within Parent existing depreciation).",
        "",
    ]
    if spec.enable_op_lease_cap:
        lines += [
            f"Operating Leases (ASC 842 -- Off-EBITDA Rent Embedded in Parent G&A):",
            f"The Company leases regional logistics hubs and commercial facilities under non-cancellable",
            f"operating leases (NOT recorded in GL 2310 finance leases). Annual steady-state operating lease",
            f"rent expense embedded inside Parent continuing G&A (both FY{spec.base_fiscal_year}A and each forecast year) is",
            f"{spec.op_lease_annual_rent:,.2f} {ccy}M/yr, with a weighted-average remaining lease term of {spec.op_lease_avg_life} years.",
            f"Undiscounted future minimum operating lease payments as of December 31, {spec.base_fiscal_year} (Incremental",
            f"Borrowing Rate IBR = {spec.op_lease_ibr:.2%}):",
            f"  FY{spec.base_fiscal_year + 1}: {spec.op_lease_payments_schedule[0]:,.2f} | FY{spec.base_fiscal_year + 2}: {spec.op_lease_payments_schedule[1]:,.2f} | FY{spec.base_fiscal_year + 3}: {spec.op_lease_payments_schedule[2]:,.2f} | FY{spec.base_fiscal_year + 4}: {spec.op_lease_payments_schedule[3]:,.2f} | FY{spec.base_fiscal_year + 5}: {spec.op_lease_payments_schedule[4]:,.2f}",
            f"  Thereafter (two equal annual installments in FY{spec.base_fiscal_year + 6} and FY{spec.base_fiscal_year + 7}): {spec.op_lease_payments_schedule[5] + spec.op_lease_payments_schedule[6]:,.2f} {ccy}M total.",
            "",
        ]
    else:
        lines += [
            "Operating Leases: The Company holds no material long-term non-cancellable operating leases.",
            "",
        ]
    lines += [
        f"Equity-Method Investments in Unconsolidated Associates (GL 1710): {spec.equity_method_associates:,.2f} {ccy}M.",
        f"Represents a 35.0% non-controlling common equity stake ({spec.assoc_shares_m:,.2f} million common shares)",
        f"in publicly traded joint venture {spec.assoc_name} (Ticker: {spec.assoc_ticker}), carried at historical",
        "equity-method book cost on the GAAP Consolidated Balance Sheet (constant on forward GAAP",
        "Balance Sheets; no dividends modeled in explicit period). Management holds this strategic",
        "joint venture as a permanent long-term equity stake with no planned divestiture (no capital",
        f"gains tax deduction applies to quoted market value). See Form 10-Q Note 4 for {spec.valuation_date}",
        "publicly quoted market price per share.",
        "",
        f"Defined Benefit Pension Plan (ASC 715, as of December 31, {spec.base_fiscal_year}):",
        f"  Projected Benefit Obligation (PBO):                {spec.pension_pbo:10,.2f} {ccy}M",
        f"  Fair Value of Plan Assets:                         {spec.pension_plan_assets:10,.2f} {ccy}M",
        f"  Pre-Tax Unfunded Pension Liability (GL 2410):      {spec.pension_pbo - spec.pension_plan_assets:10,.2f} {ccy}M",
        "Employer pension contributions are fully tax-deductible at the domestic blended statutory tax",
        "rate. GL 2410 is held constant on forward GAAP Balance Sheets.",
        "",
        "===PAGEBREAK===",
        "NOTE 12 -- INCOME TAXES, IRC SEC. 163(j), SEC. 174, SEC. 461(h), SEC. 162(m) & ASC 740",
        f"Domestic Statutory Tax Rates: US Federal corporate statutory rate is {spec.federal_tax_rate:.4%}; weighted",
        f"state income tax rate is {spec.state_tax_rate:.4%} (deductible for US federal income tax purposes).",
        "Where a ring-fenced foreign subsidiary exists (Note 8), foreign operating profits are taxed",
        "separately in the foreign jurisdiction and excluded from the domestic US tax computation.",
        "",
        "Domestic Book-to-Tax Temporary & Permanent Differences:",
        "1. PP&E Bonus Depreciation & ASC 805 PPA Step-Ups: Domestic tax-basis income incorporates",
        "   temporary differences between GAAP book D&A and tax-deductible D&A (Parent bonus depreciation",
        "   per Note 6; non-tax-deductible ASC 805 PPA step-ups per Form 8-K / Form 8-K/A).",
        "2. Product Warranty Reserves (IRC Section 461(h) Economic Performance): Under US tax law, GAAP",
        "   warranty accruals embedded in COGS (Note 9) are NOT deductible when accrued; tax deductions",
        "   arise strictly when cash warranty claims are settled. Unsettled warranty reserve balances",
        "   generate a Deferred Tax Asset within GL 1810 measured at the domestic blended statutory rate.",
        f"3. Executive Compensation Limitation (IRC Section 162(m) Permanent Difference): Covered executive",
        f"   stock-based compensation embedded in Parent OpEx of {spec.sec162m_nondeduct_sbc:,.2f} {ccy}M/yr is permanently",
        "   non-deductible for US federal and state income tax purposes in every forecast year (increases",
        "   domestic taxable income and Sec. 163(j) ATI with $0 deferred tax asset or liability).",
        "",
        "Foreign Cash Repatriation & Statutory Dividend Withholding Taxes:",
        f"Of Valuation-Date pro forma unrestricted cash, {spec.trapped_foreign_cash:,.2f} {ccy}M is held across foreign operating",
        f"subsidiaries and designated for repatriation subject to a statutory {spec.repatriation_wht_rate:.2%} non-creditable",
        "foreign dividend withholding tax (zero residual US federal tax under IRC Section 245A; see",
        "Form 10-Q Note 5).",
        "",
        "IRC Section 163(j) Business Interest Limitation:",
        "The Company's domestic US tax group is subject to IRC Section 163(j), limiting annual deductible",
        "net business interest expense (contractual cash interest, PIK interest accrual, and debt issuance",
        "cost amortization net of interest income) to 30.0% of domestic adjusted taxable income computed",
        "on a post-2021 tax-basis EBIT standard. Disallowed business interest carries forward indefinitely",
        "as a Deferred Tax Asset and is utilized prior to NOL carryforwards whenever future Section 163(j)",
        "headroom permits.",
        "",
        "Domestic Dual-Bucket Net Operating Loss (NOL) Carryforwards Entering FY2026E:",
        f"  1. Pre-2018 Acquired Section 382 NOLs: Beginning balance of {spec.sec382_nol_beginning:,.2f} {ccy}M subject to an",
        f"     annual statutory usage cap of {spec.sec382_annual_cap:,.2f} {ccy}M/yr. Any unused balance expires worthless",
        f"     immediately following FY{spec.base_fiscal_year + 1 + spec.sec382_expiry_year_idx}E.",
        f"  2. Post-2017 Indefinite NOLs: Beginning balance of {spec.post2017_nol_beginning:,.2f} {ccy}M with indefinite life;",
        f"     under TCJA rules, annual utilization is limited to {spec.nol_tcja_cap_pct:.2%} of remaining positive domestic",
        "     taxable income after Section 382 NOL utilization. Any future domestic tax losses generated",
        "     accrue to the Post-2017 indefinite bucket.",
        "",
        f"Recurring Domestic R&D Tax Credit: {spec.annual_rd_tax_credit:,.2f} {ccy}M/yr direct reduction against domestic cash",
        "income tax liability in any year with positive domestic pre-NOL tax base (cash tax floored at 0).",
        "",
    ]
    if spec.enable_sec174:
        lines += [
            "IRC Section 174 Capitalization of Domestic Research & Experimental Expenditures:",
            "Pursuant to the Tax Cuts and Jobs Act amendments to IRC Section 174 effective for tax years",
            "beginning after December 31, 2021 (FY2022 onward), domestic qualifying continuing R&D",
            "expenditures (after excluding software COGS reclassifications) are no longer immediately",
            "deductible for US federal income tax purposes; instead, each annual vintage is capitalized and",
            "amortized ratably over 5 years using the statutory mid-year convention (midpoint of the taxable",
            "year incurred). Prior pre-2022 R&D was fully expensed when incurred ($0 remaining tax basis).",
            f"Unamortized IRC Section 174 tax basis as of December 31, {spec.base_fiscal_year} is recognized within GL 1810 DTA.",
            "",
        ]
    lines += [
        "ASC 740 Deferred Tax Assets and Liabilities:",
        f"  * Gross DTA (GL 1810, {fy0_dta:,.2f} {ccy}M at December 31, {spec.base_fiscal_year}) reflects domestic NOL carryforwards,",
        (
            "    unamortized IRC Section 174 domestic tax R&D basis, ASC 460 product warranty reserves (GL 2080),"
            if spec.enable_sec174
            else "    ASC 460 product warranty reserves (GL 2080),"
        ),
        "    and any IRC Section 163(j) disallowed interest carryforwards, measured at the domestic blended rate.",
        f"  * Gross DTL (GL 2450, {fy0_dtl:,.2f} {ccy}M at December 31, {spec.base_fiscal_year}, prior to January 1, {spec.base_fiscal_year + 1} PPA DTL)",
        "    reflects cumulative domestic Book-vs.-Tax D&A temporary basis differences (including ASC 805",
        "    acquisition step-up DTL recorded at closing and unwinding as PPA step-ups amortize).",
        "  * Annual GAAP Deferred Tax Expense reflects the period change in net deferred tax liabilities",
        "    (non-cash item reconciled within Cash Flow from Operations).",
        "",
        "===PAGEBREAK===",
        "NOTE 13 -- STOCKHOLDERS' EQUITY, CUMULATIVE PREFERRED STOCK & DEF 14A PROXY",
        f"Series A Cumulative Preferred Stock (GL 3200): Stated face value of {spec.preferred_stock_liq_pref:,.2f} {ccy}M carried at",
        "par on the GAAP Consolidated Balance Sheet (constant on projected GAAP Balance Sheets; no cash",
        "dividends projected during the explicit forecast period). Under the Certificate of Designation,",
        f"Series A Preferred accrues a {spec.pref_cum_div_rate:.2%} annual cumulative dividend; as of Valuation Date {spec.valuation_date},",
        f"exactly {spec.pref_arrears_years:.1f} years of simple (non-compounded) accrued unpaid cumulative dividends remain in",
        "arrears (off-balance-sheet footnote disclosure per ASC 505-10-50-5 until formally declared by the",
        "Board, legally senior to common equity upon liquidation and included in total liquidation value).",
        (
            f"Convertible at the holder's election into common shares based on Total Liquidation Value (stated face value plus accrued unpaid cumulative dividends in arrears) at a conversion price of {spec.preferred_conversion_price:,.2f} {ccy}/share whenever implied common share value exceeds conversion price."
            if spec.preferred_conversion_price
            else "Non-convertible perpetual cumulative preferred stock."
        ),
        f"Detailed share counts, RSU/PSU performance vesting grids, and employee option/warrant grants as",
        f"of December 31, {spec.base_fiscal_year} are presented in the FY{spec.base_fiscal_year + 1} Definitive Proxy Statement",
        f"(`FY{spec.base_fiscal_year + 1}_DEF14A_Proxy_Statement.pdf`).",
        "",
        "NOTE 14 -- SEGMENT REPORTING & INTERSEGMENT ELIMINATIONS",
        "Corporate intersegment product and telemetry transfers eliminate in consolidation at exactly",
        f"{spec.intersegment_elim_pct:.4%} of gross Parent segment revenue in every forecast year, with an equal",
        "offsetting elimination applied to Parent consolidated COGS so that Parent consolidated Gross",
        "Profit equals the exact sum of Parent segment Gross Profits.",
        "",
        "NOTE 15 -- DISCONTINUED OPERATIONS (DIVESTED LEGACY HARDWARE UNIT)",
        f"During Q4 {spec.base_fiscal_year}, the Company closed the divestiture of its legacy low-margin hardware unit.",
        f"The following FY{spec.base_fiscal_year} discontinued operations balances remain included in GAAP totals within",
        "`Raw_GL_Trial_Balance.csv` and must be excluded when establishing continuing operational baselines:",
        f"  * GL 4910 Disc Ops Revenue: {h0.disc_ops_revenue:10,.2f} {ccy}M | GL 5910 Disc Ops COGS: {h0.disc_ops_cogs:10,.2f} {ccy}M",
        f"  * GL 6190 Disc Ops R&D:     {h0.disc_ops_rd:10,.2f} {ccy}M | GL 6290 Disc Ops S&M:  {h0.disc_ops_sm:10,.2f} {ccy}M | GL 6390 Disc Ops G&A: {h0.disc_ops_ga:10,.2f} {ccy}M",
        "",
        "===PAGEBREAK===",
        "NOTE 16 -- RELATED PARTY TRANSACTIONS, GUARANTEES & QUARTERLY SEASONALITY",
        f"No material related-party transactions occurred during FY{spec.base_fiscal_year} or FY{spec.base_fiscal_year - 1}. Historical",
        "quarterly continuing revenue seasonality averaged roughly 21% in Q1, 24% in Q2, 26% in Q3, and",
        "29% in Q4, with working capital investment and scheduled maintenance typically front-loaded in",
        "the first half of the fiscal year.",
        "",
        "NOTE 17 -- SUBSEQUENT EVENTS (ASC 855)",
        f"1. Acquisition of {acq.target_name} (Closed January 1, {spec.base_fiscal_year + 1}): Cash-free, debt-free stock",
        "   acquisition financed with unrestricted cash, newly issued Senior Subordinated PIK Mezzanine",
        "   Notes, and newly issued common stock. Full transaction terms, opening target balance sheet,",
        "   and ASC 805 purchase price allocation fair value step-ups are filed under Item 2.01 of SEC",
        "   Form 8-K (`Form_8K_Acquisition_and_Capital.pdf`).",
        f"2. Post-Acquisition Capital Actions (February-March {spec.base_fiscal_year + 1}): Open-market share repurchases and",
        "   voluntary debt prepayments completed prior to the valuation date are disclosed under Item 8.01",
        "   of the same Form 8-K filing.",
        "",
        "===PAGEBREAK===",
        "REPORT OF INDEPENDENT REGISTERED PUBLIC ACCOUNTING FIRM",
        "To the Stockholders and the Board of Directors of " + spec.company_name + ":",
        "Opinion on the Financial Statements: We have audited the accompanying consolidated balance sheets",
        f"as of December 31, {spec.base_fiscal_year} and {spec.base_fiscal_year - 1}, and the related consolidated statements of operations,",
        "comprehensive income, stockholders' equity, and cash flows for each of the years presented in",
        "`Raw_GL_Trial_Balance.csv`, and the related notes. In our opinion, the financial statements",
        "present fairly, in all material respects, the financial position of the Company in conformity",
        "with accounting principles generally accepted in the United States of America (US GAAP).",
        "",
        "Basis for Opinion: These financial statements are the responsibility of the Company's management.",
        "We conducted our audits in accordance with the standards of the Public Company Accounting",
        "Oversight Board (United States) (PCAOB). Those standards require that we plan and perform the",
        "audit to obtain reasonable assurance about whether the financial statements are free of material",
        "misstatement, whether due to error or fraud.",
        "",
        "Critical Audit Matters: Valuation of acquired finite-lived intangible assets and testing of",
        "ASC 740 deferred tax balances and IRC Section 382 NOL limitations were evaluated through",
        "independent specialist review and mathematical recalculation.",
        "",
        "/s/ Meridian Assurance LLP",
        f"New York, New York | February 20, {spec.base_fiscal_year + 1}",
        "",
        "===PAGEBREAK===",
        "PART IV -- EXHIBITS, CERTIFICATIONS AND SIGNATURES",
        "Exhibit 21.1 -- List of Significant Operating Subsidiaries of " + spec.company_name,
        "Exhibit 23.1 -- Consent of Independent Registered Public Accounting Firm (Meridian Assurance LLP)",
        "Exhibit 31.1 -- Rule 13a-14(a) Certification of Chief Executive Officer",
        "Exhibit 31.2 -- Rule 13a-14(a) Certification of Chief Financial Officer",
        "Exhibit 32.1 -- Section 1350 Certifications Pursuant to Sarbanes-Oxley Act of 2002",
        "",
        "SIGNATURES: Pursuant to the requirements of Section 13 or 15(d) of the Securities Exchange Act",
        f"of 1934, the registrant has duly caused this report to be signed on February 20, {spec.base_fiscal_year + 1}.",
    ]

    write_text_pdf(
        out_path=out_pdf,
        title=f"{spec.company_name} ({spec.fictional_ticker}) -- FY{spec.base_fiscal_year} Form 10-K",
        header_right=f"Filed Feb 20, {spec.base_fiscal_year + 1}",
        lines=lines,
        lines_per_page=44,
    )


def _render_10q_pdf(spec: TaskSpec, out_pdf: Path) -> None:
    """Render realistic Form 10-Q with raw Condensed IS + 6 separate CFS Working Capital lines (NO pre-computed UFCF!)."""
    ccy = spec.currency
    q1 = spec.q1_actuals
    acq = spec.acquisition
    period_title = "THREE MONTHS ENDED MARCH 31, 2026" if q1.elapsed_fraction == 0.25 else "SIX MONTHS ENDED JUNE 30, 2026"
    filing_date = "May 5, 2026" if q1.elapsed_fraction == 0.25 else "August 4, 2026"

    lines = [
        "UNITED STATES SECURITIES AND EXCHANGE COMMISSION -- FORM 10-Q QUARTERLY REPORT",
        f"Registrant: {spec.company_name} ({spec.fictional_ticker}) | Period: {period_title}",
        f"Filing Date: {filing_date} | Reporting Currency: {ccy} Millions (Unaudited)",
        "=" * 92,
        "",
        f"PART I, ITEM 1 -- CONDENSED CONSOLIDATED STATEMENT OF OPERATIONS ({q1.period_label})",
        f"(Consolidates {acq.target_name} from January 1, {spec.base_fiscal_year + 1}; elapsed {q1.elapsed_fraction:.0%} of FY{spec.base_fiscal_year + 1})",
        "",
        f"  {'Condensed Operations Line Item (' + ccy + 'M)':58s} | {q1.period_label + ' Actual':>16s}",
        "  " + "-" * 78,
        f"  {'Consolidated Continuing Revenue':58s} | {q1.q1_revenue:16,.2f}",
        f"  {'Consolidated Continuing EBITDA (incl. TargetCo & Integ.)':58s} | {q1.q1_ebitda:16,.2f}",
        f"  {'Less: Depreciation & Amortization (incl. PPA Step-Up D&A)':58s} | {q1.q1_da:16,.2f}",
        "  " + "-" * 78,
        f"  {'Consolidated Operating Income (EBIT)':58s} | {q1.q1_ebit:16,.2f}",
        "",
        f"PART I, ITEM 1 -- CONDENSED CONSOLIDATED STATEMENT OF CASH FLOWS (OPERATING & INVESTING EXTRACTS)",
        f"(Cash flow impact in {ccy}M; negative values represent cash outflows / working capital uses)",
        "",
        f"  {'Cash Flow Statement Line Item (' + ccy + 'M)':58s} | {'Cash Flow Impact':>16s}",
        "  " + "-" * 78,
        "  Supplemental Unlevered Cash Tax Disclosure:",
        f"    {'Unlevered Cash Income Taxes Paid (Excl. Interest Shield)':56s} | {-q1.q1_cash_taxes:+16,.2f}",
        "",
        "  Changes in Operating Assets and Liabilities (Net of Jan 1 Acquired Balances):",
        f"    {'(Increase) / Decrease in Trade Accounts Receivable':56s} | {-q1.q1_d_ar:+16,.2f}",
        f"    {'(Increase) / Decrease in Inventory':56s} | {-q1.q1_d_inv:+16,.2f}",
        f"    {'(Increase) / Decrease in Prepaid & Other Current Assets':56s} | {-q1.q1_d_oca:+16,.2f}",
        f"    {'Increase / (Decrease) in Trade Accounts Payable':56s} | {q1.q1_d_ap:+16,.2f}",
        f"    {'Increase / (Decrease) in Accrued Operating Liabilities':56s} | {q1.q1_d_acc:+16,.2f}",
        f"    {'Increase / (Decrease) in Deferred Revenue':56s} | {q1.q1_d_def:+16,.2f}",
        f"    {'Increase / (Decrease) in Product Warranty Reserve':56s} | {q1.q1_d_warr:+16,.2f}",
        "",
        "  Cash Flows from Investing Activities (Excl. Jan 1 Business Acquisition):",
        f"    {'Purchases of Property, Plant & Equipment (CapEx)':56s} | {-q1.q1_capex:+16,.2f}",
        "  " + "-" * 78,
        "",
        "===PAGEBREAK===",
        "NOTE 2 -- INTERIM SEASONALITY & REMAINING FISCAL YEAR STUB",
        "Front-loaded capital expenditures and seasonal working capital investments across customer",
        f"receivables and inventory compressed realized {q1.period_label} unlevered free cash flow well below",
        f"straight-line annual run rates. Unlevered cash flow remaining in FY{spec.base_fiscal_year + 1}E after {spec.valuation_date}",
        f"equals projected full-year FY{spec.base_fiscal_year + 1}E unlevered free cash flow less realized {q1.period_label} unlevered",
        f"free cash flow derived from the condensed statements above, discounted across the remaining",
        f"{spec.stub_fraction:.2f}-year stub period.",
        "",
        "NOTE 3 -- INTERIM CAPITALIZATION, ACQUISITION CLOSE & CONTROLS",
        f"The acquisition of {acq.target_name} (Form 8-K Item 2.01, as amended by Form 8-K/A filed March 26,",
        f"{spec.base_fiscal_year + 1}) closed at the opening of business on January 1, {spec.base_fiscal_year + 1}. All secondary post-acquisition",
        f"capital allocation transactions disclosed under Item 8.01 of Form 8-K settled prior to {spec.valuation_date}.",
        "Intraday working-capital lines cleared at quarter-end with no net permanent effect on",
        "Valuation-Date unrestricted cash or debt principal beyond the completed Form 8-K transactions.",
        "",
        f"NOTE 4 -- FAIR VALUE MEASUREMENTS & FOREIGN EXCHANGE QUOTES (AS OF {spec.valuation_date})",
        f"  * Publicly Traded Unconsolidated Associate ({spec.assoc_name}, Ticker: {spec.assoc_ticker}):",
        f"    The Company holds {spec.assoc_shares_m:,.2f} million common shares (carried at equity-method book cost of",
        f"    {spec.equity_method_associates:,.2f} {ccy}M in GL 1710). Quoted exchange closing market price as of {spec.valuation_date}:",
        f"    {spec.assoc_market_price:,.2f} {ccy}/share (Level 1 observable market quote; permanent strategic stake with",
        "    no planned divestiture or capital-gains tax deduction).",
    ]
    if spec.subco.enabled:
        lines += [
            f"  * Foreign Subsidiary Spot FX ({spec.subco.name}): As of {spec.valuation_date}, Valuation-Date",
            f"    Spot FX rate is {spec.subco.subco_spot_fx_to_rc:.4f} {ccy} per 1 {spec.subco.subco_local_currency} (SubCo local Cash = {spec.subco.subco_cash_local:,.2f} {spec.subco.subco_local_currency}M;",
            f"    SubCo local Debt = {spec.subco.subco_debt_local:,.2f} {spec.subco.subco_local_currency}M).",
        ]
    else:
        lines += [f"  * Reporting Currency Spot FX: {spec.fx_to_usd:.4f} USD per 1 {ccy}."]
    lines += [
        "",
        f"NOTE 5 -- LIQUIDITY & TRAPPED FOREIGN CASH REPATRIATION TAX (AS OF {spec.valuation_date})",
        f"Of Valuation-Date pro forma unrestricted cash, {spec.trapped_foreign_cash:,.2f} {ccy}M is domiciled in foreign",
        f"jurisdictions designated for repatriation subject to a statutory {spec.repatriation_wht_rate:.2%} non-creditable",
        "foreign dividend withholding tax (zero US federal residual tax under IRC Section 245A).",
    ]

    write_text_pdf(
        out_path=out_pdf,
        title=f"{spec.company_name} ({spec.fictional_ticker}) -- {q1.period_label} Form 10-Q",
        header_right=f"Period Ended {spec.valuation_date}",
        lines=lines,
        lines_per_page=46,
    )


def _render_form_8k_pdf(spec: TaskSpec, out_pdf: Path) -> None:
    """Render 4-5 page SEC Form 8-K covering Item 2.01 Jan 1 Stock Acquisition + Item 8.01 Q1 Capital Actions."""
    ccy = spec.currency
    acq = spec.acquisition
    sh_mult = 1000.0 if spec.share_unit_in_raw_schedule == "thousands" else 1.0
    sh_lbl = "thousands" if spec.share_unit_in_raw_schedule == "thousands" else "millions"

    lines = [
        "UNITED STATES SECURITIES AND EXCHANGE COMMISSION -- FORM 8-K CURRENT REPORT",
        f"Registrant: {spec.company_name} ({spec.fictional_ticker}) | Filed: March 10, {spec.base_fiscal_year + 1}",
        "Item 2.01 (Completion of Acquisition of Assets) & Item 8.01 (Other Events)",
        "=" * 92,
        "",
        f"ITEM 2.01 -- COMPLETION OF ACQUISITION OF {acq.target_name.upper()} (JANUARY 1, {spec.base_fiscal_year + 1})",
        f"Effective at the opening of business on January 1, {spec.base_fiscal_year + 1}, {spec.company_name} completed the acquisition",
        f"of 100% of the issued and outstanding common stock of {acq.target_name} ('TargetCo'), a US",
        "domestic corporation, on a cash-free, debt-free basis pursuant to a Stock Purchase Agreement.",
        "",
        "Tax Structure Election:",
        "The transaction was structured as a taxable stock purchase with no IRC Section 338(h)(10) or",
        "Section 336(e) asset step-up election; TargetCo is consolidated into the Company's US domestic",
        f"tax group effective January 1, {spec.base_fiscal_year + 1}. Independent ASC 805 purchase price allocation fair value",
        "appraisals and TargetCo's opening cash-free, debt-free balance sheet are filed under Exhibit 2.1",
        "(`Exhibit_2_1_TargetCo_PPA_Appraisal.pdf`).",
        "",
        f"Purchase Consideration Transferred at Closing (January 1, {spec.base_fiscal_year + 1}):",
        f"  * Unrestricted Cash Consideration Paid at Closing:       {acq.cash_paid:12,.2f} {ccy}M",
        f"  * Newly Issued Senior Subordinated PIK Mezzanine Note:   {acq.new_pik_debt_principal:12,.2f} {ccy}M (par face value)",
        f"  * Newly Issued Common Stock (Fair Value Credited APIC):  {acq.equity_value_issued:12,.2f} {ccy}M",
        f"    (Representing {acq.new_shares_issued_m * sh_mult:,.3f} {sh_lbl} newly issued common shares added to Basic Shares",
        f"     outstanding effective January 1, {spec.base_fiscal_year + 1}.)",
        "",
        "Acquisition Senior Subordinated PIK Mezzanine Note Summary:",
        f"  * Original Principal Face Value: {acq.new_pik_debt_principal:,.2f} {ccy}M (issued at par, $0 OID); non-amortizing",
        f"    {acq.pik_years_to_maturity:.0f}-year bullet maturity (FY{spec.base_fiscal_year + 1 + int(round(acq.pik_years_to_maturity))}).",
        "  * Interest Rate & Leverage PIK-Toggle Covenant: Governed by Section 5.01 of",
        "    `Exhibit_10_1_Credit_Agreement_Extract.pdf`. Secondary FINRA TRACE institutional prints",
        "    are reported in `trace_bond_trades.csv`.",
        "",
        "TargetCo Standalone Operating Plan, Preliminary Cost Synergies & Integration Budget:",
        "  (Standalone revenue, margin, OpEx%, CapEx%, and synergy phasing schedule below; preliminary",
        "   run-rate synergies and integration budget subject to post-close operational audit finalization):",
        "",
        f"  {'TargetCo Metric':18s}|" + "|".join(f"{'FY' + str(spec.base_fiscal_year + 1 + i) + 'E':>9s}" for i in range(spec.forecast_years)),
        "  " + "-" * (19 + 10 * spec.forecast_years),
        f"  {'Revenue (' + ccy + 'M)':18s}|" + "|".join(f"{v:9,.2f}" for v in acq.target_revenue),
        f"  {'Gross Margin':18s}|" + "|".join(f"{acq.target_gross_margin:9.2%}" for _ in range(spec.forecast_years)),
        f"  {'OpEx ex-DA (%Rev)':18s}|" + "|".join(f"{acq.target_opex_pct_rev:9.2%}" for _ in range(spec.forecast_years)),
        f"  {'Maint CapEx %Rev':18s}|" + "|".join(f"{acq.target_maint_capex_pct_rev:9.2%}" for _ in range(spec.forecast_years)),
        f"  {'Synergy Phase-In':18s}|" + "|".join(f"{p:9.1%}" for p in acq.synergy_phase_in),
        "",
        f"  * Preliminary Run-Rate Cost Synergies (Mar 10 est.): {_r2(acq.run_rate_cost_synergies + acq.synergy_prelim_delta):,.2f} {ccy}M/yr (reduces OpEx",
        "    according to the phase-in percentages above).",
        f"  * Preliminary FY{spec.base_fiscal_year + 1}E Integration Cost (Mar 10 est.): {_r2(acq.y1_integration_cost + acq.y1_integ_prelim_delta):,.2f} {ccy}M incurred entirely",
        f"    in FY{spec.base_fiscal_year + 1}E (tax-deductible cash operating expense; $0 in FY{spec.base_fiscal_year + 2}E+).",
        "",
        "===PAGEBREAK===",
        f"ITEM 8.01 -- COMPLETED POST-ACQUISITION CAPITAL ALLOCATION ACTIONS (PRIOR TO {spec.valuation_date})",
        f"Subsequent to the January 1, {spec.base_fiscal_year + 1} acquisition closing and prior to {spec.valuation_date}, {spec.company_name}",
        "completed the following settled secondary capital allocation transactions:",
        "",
    ]
    if spec.subseq_buyback_cash_spent > 0:
        lines += [
            f"1. Settled Open-Market Share Repurchase (Completed February 14, {spec.base_fiscal_year + 1}):",
            f"   The Company deployed {spec.subseq_buyback_cash_spent:,.2f} {ccy}M of unrestricted cash to repurchase and",
            f"   permanently retire {spec.subseq_buyback_shares_m * sh_mult:,.3f} ({sh_lbl}) shares of common stock.",
            "",
        ]
    if spec.subseq_debt_repaid_tranche_idx is not None and spec.subseq_debt_repaid_amount > 0:
        tname = spec.debt_tranches[spec.subseq_debt_repaid_tranche_idx].name
        lines += [
            f"2. Settled Voluntary Debt Par Redemption (Completed March 1, {spec.base_fiscal_year + 1}):",
            f"   The Company deployed {spec.subseq_debt_repaid_amount:,.2f} {ccy}M of unrestricted cash to voluntarily prepay",
            f"   {spec.subseq_debt_repaid_amount:,.2f} {ccy}M principal face value of its {tname} at 100% of par.",
            "",
        ]
    lines += [
        "Accounting & Valuation Basis Boundary:",
        f"  * Integrated 3-Statement Forecast (FY{spec.base_fiscal_year + 1}E-FY{spec.base_fiscal_year + spec.forecast_years}E): Anchored on the January 1, {spec.base_fiscal_year + 1}",
        "    Pro Forma Post-Acquisition Opening Balance Sheet (incorporating Item 2.01 closing cash,",
        "    PIK Note, newly issued common equity, TargetCo assets/liabilities, PPA step-ups, PPA DTL,",
        "    and PPA Goodwill), excluding the mid-Q1 Item 8.01 buyback and voluntary TLB redemption from",
        f"    FY{spec.base_fiscal_year + 1}E Cash Flow from Financing.",
        f"  * Valuation-Date ({spec.valuation_date}) Pro Forma EV-to-Equity Bridge & WACC Kd: Incorporates BOTH",
        "    Item 2.01 (Jan 1 acquisition cash paid, PIK Note principal, newly issued shares) AND",
        "    Item 8.01 (Feb/Mar buyback cash/shares and voluntary TLB par redemption).",
    ]

    write_text_pdf(
        out_path=out_pdf,
        title=f"{spec.company_name} ({spec.fictional_ticker}) -- SEC Form 8-K (Items 2.01 & 8.01)",
        header_right=f"Filed Mar 10, {spec.base_fiscal_year + 1}",
        lines=lines,
        lines_per_page=46,
    )


def _render_def14a_proxy_pdf(spec: TaskSpec, out_pdf: Path) -> None:
    ccy = spec.currency
    sh_mult = 1000.0 if spec.share_unit_in_raw_schedule == "thousands" else 1.0
    sh_lbl = "thousands" if spec.share_unit_in_raw_schedule == "thousands" else "millions"

    lines = [
        "UNITED STATES SECURITIES AND EXCHANGE COMMISSION -- SCHEDULE 14A (DEF 14A)",
        f"Definitive Proxy Statement -- {spec.company_name} ({spec.fictional_ticker})",
        f"Filing Date: March 18, {spec.base_fiscal_year + 1} | Share Quantities Reported in {sh_lbl.upper()}",
        "=" * 92,
        "",
        "COMPENSATION DISCUSSION & ANALYSIS (CD&A) -- LONG-TERM EQUITY INCENTIVES",
        "The Compensation Committee aligns executive incentives with sustained shareholder value via",
        "time-vesting Restricted Stock Units (RSUs), Relative Total Shareholder Return (rTSR)",
        "Performance Stock Units (PSUs), and non-qualified employee stock options.",
        "",
        f"BENEFICIAL OWNERSHIP & EQUITY CAPITALIZATION AS OF DECEMBER 31, {spec.base_fiscal_year}",
        f"(PRIOR to Jan 1 acquisition share issuance and Feb/Mar share repurchases on Form 8-K; UNITS: {sh_lbl.upper()}):",
        f"  * Basic Common Shares Outstanding (Dec 31, {spec.base_fiscal_year}): {spec.bs_basic_shares_m * sh_mult:14,.3f} ({sh_lbl})",
        f"  * Unvested Restricted Stock Units (RSUs, $0 strike): {spec.rsu_shares_m * sh_mult:14,.3f} ({sh_lbl})",
        f"  * Performance Stock Units (PSUs, Target Units):      {spec.psu_target_shares_m * sh_mult:14,.3f} ({sh_lbl})",
        "",
        "===PAGEBREAK===",
        "PSU PERFORMANCE ATTAINMENT PAYOUT SCHEDULE (RELATIVE TSR VS. SECTOR INDEX)",
        "Earned PSU shares equal Target Units multiplied by the attainment payout multiplier below",
        "(straight-line linear interpolation applies between defined percentile anchors):",
        "",
        "  Relative TSR Percentile Rank   |   PSU Payout Multiplier (% of Target)",
        "  -------------------------------+--------------------------------------",
        "  Below 25th Percentile          |   0.00x (Forfeited)",
        "  25th Percentile (Threshold)    |   0.50x (50%)",
        "  50th Percentile (Target)       |   1.00x (100%)",
        "  75th Percentile (Stretch)      |   1.50x (150%)",
        "  90th Percentile+ (Maximum)     |   2.00x (200%)",
        "",
        f"Compensation Committee Certification (March {spec.base_fiscal_year + 1}): Based on audited multi-year performance",
        f"tracking through Q1 {spec.base_fiscal_year + 1}, outstanding PSU cohorts are tracking at the {spec.psu_actual_tsr_percentile}th percentile",
        "relative to the designated sector comparator index.",
        "",
        f"OUTSTANDING STOCK OPTIONS & WARRANTS AS OF DECEMBER 31, {spec.base_fiscal_year} (UNITS: {sh_lbl.upper()}):",
        f"  {'Award Tranche':42s} | {'Type':10s} | {'Units (' + sh_lbl + ')':>18s} | {'Strike (' + ccy + ')':>12s}",
        "  " + "-" * 90,
    ]
    for opt in spec.option_tranches:
        lines.append(f"  {opt.name:42s} | {opt.instrument_type:10s} | {opt.shares_m * sh_mult:18,.3f} | {opt.strike_price:12,.2f}")

    lines += [
        "",
        "US Federal Tax Deductibility of Dilutive Equity Awards (IRC Sec. 83(h) vs. Sec. 1032):",
        "  * Employee Stock Options (Type = 'Option'): Granted strictly as Non-Qualified Stock Options",
        "    (NQSOs). Upon exercise of in-the-money NQSOs, the Company receives a corporate income tax",
        "    deduction under IRC Section 83(h) equal to the intrinsic exercise spread (at the domestic",
        "    blended statutory tax rate), reducing net economic option dilution accordingly.",
        "  * Detachable Investor Warrants (Type = 'Warrant'): Issued to external institutional investors",
        "    in capital-raising transactions; zero corporate tax deduction arises under IRC Section 1032.",
        "",
        "===PAGEBREAK===",
        "CORPORATE GOVERNANCE, STOCK OWNERSHIP GUIDELINES & CLAWBACK POLICY",
        "Nine of eleven Board members qualify as independent under NYSE/Nasdaq listing standards.",
        "Executive stock ownership guidelines require the CEO to hold common equity valued at >= 6x base",
        "salary and other named executive officers to hold >= 3x base salary. Clawback policies comply",
        "fully with SEC Rule 10D-1; hedging and pledging of company shares are strictly prohibited.",
    ]

    write_text_pdf(
        out_path=out_pdf,
        title=f"{spec.company_name} ({spec.fictional_ticker}) -- FY{spec.base_fiscal_year + 1} DEF 14A Proxy",
        header_right=f"Filed Mar 18, {spec.base_fiscal_year + 1}",
        lines=lines,
        lines_per_page=46,
    )


def _render_stale_broker_note_pdf(spec: TaskSpec, out_pdf: Path) -> None:
    """Stale Jan 15, 2026 third-party sell-side broker initiation note (pre-10-K, pre-8-K, pre-10-Q)."""
    stale_rf = round(spec.risk_free_rate + 0.0055, 4)
    stale_tgr = round(spec.terminal_growth_rate - 0.0040, 4)
    stale_mult = round(spec.exit_ebitda_multiple - 1.5, 2)
    lines = [
        "PINNACLE CAPITAL MARKETS -- EQUITY RESEARCH (THIRD-PARTY SELL-SIDE INITIATION)",
        f"Subject: {spec.company_name} ({spec.fictional_ticker}) | Rating: OUTPERFORM",
        f"Publication Date: JANUARY 15, {spec.base_fiscal_year + 1} (PRE-AUDIT / PRIOR TO FY{spec.base_fiscal_year} FORM 10-K & FORM 8-K)",
        "=" * 92,
        "",
        "EXECUTIVE SUMMARY (PRELIMINARY PRE-FILING STREET ESTIMATES)",
        f"We initiate coverage of {spec.company_name} ahead of its February Form 10-K filing and formal M&A",
        "purchase accounting disclosures. Because audited FY2025 footnotes, Form 8-K purchase price",
        "allocation details, proxy schedules, and interim 2026 results have not yet been published, our",
        "preliminary street valuation relies on simplified sell-side shortcuts:",
        f"  * Preliminary Risk-Free Rate assumption:   {stale_rf:.2%} (Jan 15 desk estimate)",
        f"  * Preliminary Terminal Growth Rate:        {stale_tgr:.2%}",
        f"  * Preliminary Exit EV/EBITDA Multiple:     {stale_mult:.2f}x",
        "  * Preliminary Tax Rate:                    Flat 21.0% federal rate (ignoring state, foreign & Sec. 163(j))",
        "  * Preliminary Acquisition Accounting:      Pro forma TargetCo ignored pending Form 8-K PPA filing",
        "  * Preliminary Cash & Debt:                 Unadjusted Q3 2025 carrying values (pre-divestiture & pre-8-K)",
        "  * Preliminary NCI & Beta:                  Historical Book NCI & raw unadjusted 2-year beta without debt beta",
        "  * Preliminary SBC Treatment:               Added back to Adjusted EBITDA (non-GAAP street convention)",
        "",
        "===PAGEBREAK===",
        "IMPORTANT RESEARCH DISCLAIMER",
        "This third-party broker report reflects preliminary street estimates as of January 15, 2026",
        "prior to the release of audited Form 10-K financials, Form 8-K acquisition/capital disclosures,",
        "DEF 14A proxy statements, Form 10-Q interim actuals, and management guidance transcripts.",
        "Institutional investors should rely exclusively on primary SEC filings and management disclosures.",
    ]
    write_text_pdf(
        out_path=out_pdf,
        title=f"Pinnacle Capital Markets -- Preliminary Initiation ({spec.fictional_ticker})",
        header_right=f"DATED JAN 15, {spec.base_fiscal_year + 1} (PRE-10K)",
        lines=lines,
    )


def _render_investor_day_guidance(spec: TaskSpec, out_txt: Path) -> None:
    ccy = spec.currency
    n = spec.forecast_years
    fy_labels = [f"FY{spec.base_fiscal_year + 1 + i}E" for i in range(n)]
    rev = spec.guidance_revision
    acq = spec.acquisition

    exp_feb = list(spec.expansion_capex)
    exp_feb[1] = _r2(spec.expansion_capex[1] + rev.capex_shift_y1_to_y2)
    exp_feb[2] = _r2(spec.expansion_capex[2] - rev.capex_shift_y1_to_y2)

    wd_feb = list(spec.target_debt_weight_schedule)
    for i in range(1, n):
        frac = i / max(n - 1, 1)
        wd_feb[i] = round(max(0.08, min(0.55, spec.target_debt_weight_schedule[i] + rev.terminal_wd_feb_delta * frac)), 4)

    cap_segs = [s for s in spec.segments if s.volume_cap_before_expansion is not None]
    lines = [
        f"TRANSCRIPT -- {spec.company_name.upper()} ({spec.fictional_ticker}) Q4 {spec.base_fiscal_year} RESULTS & ANNUAL INVESTOR DAY",
        f"Date: February 20, {spec.base_fiscal_year + 1} | Currency: {ccy} (millions unless stated)",
        "=" * 90,
        "",
        "[CEO PREPARED REMARKS -- MULTI-YEAR OPERATING PLAN]",
        f"\"Entering FY{spec.base_fiscal_year + 1}E, our continuing Parent platform is well-positioned for durable top-line",
        f"compounding alongside our newly closed January 1 acquisition of {acq.target_name}. Audited FY2025",
        "granular shipment, customer cohort, and facility utilization baselines for our Parent segments",
        "are published in `raw_operating_ledger.csv` (continuing status records only), and our Parent",
        "multi-year segment operating framework (volume/customer/capacity drivers, pricing, margins, and",
        "forward FX curves) is tabulated in Appendix A below. Standalone financial projections for",
        f"{acq.target_name} are disclosed in our SEC Form 8-K Item 2.01 filing (as subsequently amended).\"",
    ]
    if cap_segs:
        cs = cap_segs[0]
        exp_yr_lbl = fy_labels[cs.expansion_online_year_idx]
        lines += [
            "",
            f"\"Regarding capacity constraints in `{cs.name}`: existing manufacturing lines impose a physical",
            f"shipment ceiling of {cs.volume_cap_before_expansion:,.3f} million units/year prior to {exp_yr_lbl}. Before {exp_yr_lbl},",
            f"annual shipped volume is capped at {cs.volume_cap_before_expansion:,.3f}M units while underlying unconstrained demand",
            f"continues compounding off prior-year unconstrained demand. Once our expansion commissions at",
            f"the start of {exp_yr_lbl}, the ceiling lifts completely and shipped volume tracks full unconstrained demand.\"",
        ]

    lines += [
        "",
        "[APPENDIX A -- PARENT SEGMENT MULTI-YEAR OPERATING FRAMEWORK (FEB 20 INVESTOR DAY BASELINE)]",
        "  (All rates shown as decimals unless noted; Gross Margin reflects initial Feb 20 deck prior to",
        "   subsequent Q1/H1 supplier contract updates.)",
    ]
    for s_idx, seg in enumerate(spec.segments):
        gm_feb = list(seg.gross_margin)
        if s_idx == 0:
            gm_feb[0] = round(seg.gross_margin[0] - rev.seg0_gm_delta_y1, 4)
            gm_feb[1] = round(seg.gross_margin[1] - rev.seg0_gm_delta_y2, 4)
        lines += [
            "",
            f"  Segment {s_idx + 1}: {seg.name} | Driver: {seg.driver_type} | Billing Ccy: {seg.local_currency}",
            f"  {'Metric':44s} | " + " | ".join(f"{lbl:>9s}" for lbl in fy_labels),
            "  " + "-" * (46 + 12 * n),
        ]
        if seg.driver_type == "volume_price":
            lines.append(f"  {'Unconstrained Demand Volume Growth (dec)':44s} | " + " | ".join(f"{v:9.4f}" for v in seg.driver_a_growth))
            lines.append(f"  {'ASP Growth (decimal)':44s} | " + " | ".join(f"{v:9.4f}" for v in seg.driver_b_growth))
        elif seg.driver_type == "customer_arpu":
            lines.append(f"  {'Annual Retention Rate (decimal)':44s} | " + " | ".join(f"{v:9.4f}" for v in seg.retention_or_util))
            lines.append(f"  {'New Customer Additions (Thousands)':44s} | " + " | ".join(f"{v:9.2f}" for v in seg.driver_a_growth))
            lines.append(f"  {'ARPU Growth (decimal)':44s} | " + " | ".join(f"{v:9.4f}" for v in seg.driver_b_growth))
        else:
            lines.append(f"  {'Capacity Growth (decimal)':44s} | " + " | ".join(f"{v:9.4f}" for v in seg.driver_a_growth))
            lines.append(f"  {'Utilization Rate (decimal)':44s} | " + " | ".join(f"{v:9.4f}" for v in seg.retention_or_util))
            lines.append(f"  {'Rate Growth (decimal)':44s} | " + " | ".join(f"{v:9.4f}" for v in seg.driver_b_growth))
        lines.append(f"  {'Segment Gross Margin - Feb Deck (decimal)':44s} | " + " | ".join(f"{v:9.4f}" for v in gm_feb))
        if seg.local_currency != ccy and seg.forward_fx_to_rc:
            lines.append(f"  {'Forward FX (' + ccy + ' per 1 ' + seg.local_currency + ')':44s} | " + " | ".join(f"{fx:9.4f}" for fx in seg.forward_fx_to_rc))

    lines += [
        "",
        "[CFO PREPARED REMARKS -- PARENT OPEX LEVERAGE, CAPEX & WORKING CAPITAL GUIDANCE]",
        f"\"For Parent operating expenses, anchor on FY{spec.base_fiscal_year}A Continuing Adjusted OpEx ratios (excluding",
        "Discontinued Operations and One-Time charges in Form 10-K Notes 4 and 15). Sequential annual",
        "Parent OpEx margin steps below apply to Parent Continuing Revenue (excluding TargetCo, whose",
        "standalone OpEx, phased cost synergies, and FY2026E integration cost are modeled separately per",
        "Form 8-K Item 2.01 and any subsequent Form 8-K/A amendments):\"",
        "",
        "  Year       | Parent R&D YoY | Parent S&M YoY | Parent G&A YoY",
        "  -----------+----------------+----------------+---------------",
    ]
    for i, lbl in enumerate(fy_labels):
        lines.append(
            f"  {lbl:10s} | {spec.rd_bps_change[i]*10000:+10.1f} bps | {spec.sm_bps_change[i]*10000:+10.1f} bps | {spec.ga_bps_change[i]*10000:+10.1f} bps"
        )

    lines += [
        "",
        "\"Parent Capital Expenditures (initial February budget): Maintenance CapEx (% of Parent",
        "Continuing Revenue) plus Discrete Parent Expansion CapEx (TargetCo maintenance CapEx is modeled",
        "separately on TargetCo revenue per Form 8-K Item 2.01):\"",
        "  Year       | Parent Maint CapEx % | Initial Feb Expansion CapEx (" + ccy + "M)",
        "  -----------+----------------------+-------------------------------------",
    ]
    for i, lbl in enumerate(fy_labels):
        lines.append(f"  {lbl:10s} | {spec.maint_capex_pct_rev[i]:19.2%} | {exp_feb[i]:35,.2f}")

    lines += [
        "",
        "\"Consolidated Operating Net Working Capital Guidance (365-day convention):\"",
        f"  * Anchor FY{spec.base_fiscal_year}A Parent Continuing DSO (AR / Parent Cont. Rev x 365), DIO (Inv / Parent Cont.",
        "    COGS x 365), and DPO (AP / Parent Cont. COGS x 365). Apply the annual step changes below to",
        "    derive forward consolidated DSO, DIO, and DPO applied to Consolidated Revenue and Consolidated",
        f"    COGS (Parent + TargetCo), measuring FY{spec.base_fiscal_year + 1}E Change in NWC relative to the January 1, {spec.base_fiscal_year + 1}",
        "    Pro Forma Post-Acquisition Opening NWC (Parent FY2025A + acquired TargetCo AR/Inventory less AP):",
        f"      - DSO annual change: {spec.dso_step_days:+.2f} days/yr (floor 15.0 days).",
        f"      - DIO annual change: {spec.dio_step_days:+.2f} days/yr (if FY{spec.base_fiscal_year}A DIO <= 5.0 days, hold constant; floor 0.0 days).",
        f"      - DPO annual change: {spec.dpo_step_days:+.2f} days/yr (floor 15.0 days).",
    ]
    if spec.enable_def_rev_waterfall:
        lines += [
            "  * Other Current Operating Assets % and Accrued Operating Liabilities % apply to Consolidated",
            "    Revenue (Parent + TargetCo); Deferred Revenue follows Form 10-K Note 1 (ASC 606):",
            "  Year       | Other_CA% | Accrued% | Deferred Revenue",
            "  -----------+-----------+----------+-----------------------------",
        ]
        for i, lbl in enumerate(fy_labels):
            lines.append(f"  {lbl:10s} | {spec.other_ca_pct[i]:9.4f} | {spec.accrued_liab_pct[i]:8.4f} | Per Form 10-K Note 1 ASC 606")
    else:
        lines += [
            "  * Other Current Operating Assets %, Accrued Operating Liabilities %, and Deferred Revenue %",
            "    below apply to Consolidated Revenue (Parent + TargetCo):",
            "  Year       | Other_CA% | Accrued% | DefRev%",
            "  -----------+-----------+----------+--------",
        ]
        for i, lbl in enumerate(fy_labels):
            lines.append(f"  {lbl:10s} | {spec.other_ca_pct[i]:9.4f} | {spec.accrued_liab_pct[i]:8.4f} | {spec.deferred_rev_pct[i]:7.4f}")

    lines += [
        "",
        "[CFO Q&A -- INITIAL CAPITAL STRUCTURE & VALUATION PARAMETERS]",
        "Initial February Target Debt-to-Total-Capital weight (w_D) trajectory:",
        "  " + ", ".join(f"{fy_labels[i]}: w_D={wd_feb[i]:.2%}" for i in range(n)),
        "",
        "Valuation Benchmarks (US Treasury Yield Curve in `treasury_yield_curve.csv`; FINRA TRACE Bond Prints in `trace_bond_trades.csv`):",
        f"  * Equity Risk Premium (ERP):           {spec.equity_risk_premium:.4%}",
        f"  * Size Premium (SP):                   {spec.size_premium:.4%}",
        (
            f"  * Sovereign Country Risk Premium (CRP): Per Form 10-K Item 7A ({spec.subco.jurisdiction} sovereign spread & vol ratio)"
            if spec.subco.enabled
            else f"  * Country Risk Premium (CRP):          {spec.country_risk_premium:.4%} (100% domestic US operations)"
        ),
        f"  * Benchmark SOFR (Feb 20 quote):       {rev.sofr_feb_draft:.4%}",
        f"  * Perpetuity Terminal Growth Rate (g): {spec.terminal_growth_rate:.4%}",
        f"  * Terminal Exit EV/EBITDA Multiple:    {spec.exit_ebitda_multiple:.2f}x",
        f"  * Steady-State Terminal RONIC:         {spec.terminal_ronic:.4%}",
        f"  * Valuation-Date Spot FX Rate:         {spec.fx_to_usd:.4f} USD per 1 {ccy}",
    ]
    out_txt.write_text("\n".join(lines) + "\n")


def _render_q1_earnings_call_update(spec: TaskSpec, out_txt: Path) -> None:
    """Realistic ~22 KB 12-Q&A earnings call transcript with conversational superseding revisions (NO final pre-summed outputs!)."""
    ccy = spec.currency
    n = spec.forecast_years
    fy_labels = [f"FY{spec.base_fiscal_year + 1 + i}E" for i in range(n)]
    q1 = spec.q1_actuals
    rev = spec.guidance_revision
    acq = spec.acquisition
    seg0 = spec.segments[0]
    call_date = "May 5, 2026" if q1.elapsed_fraction == 0.25 else "August 4, 2026"
    sofr_final = next((dt.benchmark_rate for dt in spec.debt_tranches if dt.rate_type == "floating"), 0.045)

    lines = [
        f"EARNINGS CALL TRANSCRIPT -- {spec.company_name.upper()} ({spec.fictional_ticker}) {q1.period_label} RESULTS & GUIDANCE UPDATE",
        f"Date: {call_date} | Reporting Period Ended: {spec.valuation_date} | Currency: {ccy}M",
        "Participants: Chief Executive Officer (CEO), Chief Financial Officer (CFO), VP Investor Relations (IR)",
        "=" * 94,
        "",
        "[OPERATOR & SAFE HARBOR]",
        f"Operator: Good afternoon, and welcome to the {spec.company_name} {q1.period_label} Financial Results",
        "Conference Call. All lines have been placed on listen-only mode until the Q&A session. I will",
        "now turn the call over to Investor Relations.",
        "",
        "IR: Thank you, Operator. Today's remarks contain forward-looking statements subject to risks",
        f"outlined in our FY{spec.base_fiscal_year} Form 10-K, Form 8-K, and {q1.period_label} Form 10-Q filed this morning.",
        "",
        "[CEO PREPARED REMARKS]",
        f"CEO: Good afternoon, everyone. We delivered a disciplined start to FY{spec.base_fiscal_year + 1} with {q1.period_label}",
        f"consolidated continuing revenue of {q1.q1_revenue:,.2f} {ccy}M and EBITDA of {q1.q1_ebitda:,.2f} {ccy}M, reflecting",
        f"our first interim reporting period consolidating {acq.target_name} following our January 1 close.",
        "Customer reception to our combined product roadmap has been highly constructive across both",
        "North America and Europe. Integration teams completed ERP chart-of-accounts mapping and",
        "procurement consolidation ahead of schedule, keeping our multi-year synergy plan squarely on track.",
        "",
        "Across our legacy Parent divisions, enterprise order backlogs remained healthy despite mixed",
        "macro headlines. Service attachment on newly deployed units exceeded 64%, reinforcing recurring",
        "annuity visibility. As reflected in this morning's Form 10-Q, scheduled first-half plant",
        "turnarounds and seasonal receivables/inventory build weighed on early-year free cash flow,",
        "consistent with historical patterns. Let me turn the call over to our CFO for financial updates.",
        "",
        "[CFO PREPARED REMARKS]",
        f"CFO: Thank you. Consolidated {q1.period_label} EBIT reached {q1.q1_ebit:,.2f} {ccy}M after {q1.q1_da:,.2f} {ccy}M of",
        "consolidated depreciation and amortization (which now reflects non-tax-deductible ASC 805 PPA",
        f"step-up amortization on {acq.target_name}).",
        "",
        "Looking at the full-year outlook, our core volume, customer retention, pricing, FX translation,",
        "Parent OpEx leverage steps, TargetCo standalone operating plan and synergy phasing, working",
        "capital day trajectories, tax assumptions, ERP, TGR, Exit Multiple, and steady-state RONIC from",
        "our February Investor Day and Form 8-K remain unchanged. However, we have three targeted updates",
        "arising from April supplier contract finalizations, capital equipment delivery schedules, and",
        "recent interest-rate and capital-structure board reviews, which I will detail during Q&A.",
        "",
        "[QUESTION AND ANSWER SESSION]",
        "",
        "Q1 -- Thomas Meyer (UBS): \"Congratulations on closing the TargetCo deal smoothly. Could you",
        "unpack regional demand trends across North America, EMEA, and APAC during the quarter?\"",
        "A1 (CEO): \"Sure, Thomas. North America industrial and enterprise accounts tracked slightly ahead",
        "of internal bookings targets, led by modernization upgrades. EMEA remained steady despite soft",
        "manufacturing PMI readings, particularly in regulated infrastructure verticals where replacement",
        "cycles are non-discretionary. APAC order intake rebounded sequentially in March as distributor",
        "inventories normalized. Overall cancellation rates remained below 1.2%, right in line with plan.\"",
        "",
        "Q2 -- Elena Rostova (Barclays): \"Following the January 1 close of TargetCo, how is day-one",
        "commercial cross-selling progressing, and is there any change to the integration budget or",
        "cost-synergy phase-in since your March 26 Form 8-K/A filing?\"",
        "A2 (CFO): \"Integration execution is tracking right on our finalized March 26 Form 8-K/A plan.",
        "Both the finalized FY2026E integration restructuring budget and the phased realization of our",
        "revised run-rate cost synergies (alongside the finalized ASC 805 purchase price allocation",
        "appraisal reported in our March 26 Form 8-K/A) remain completely intact, as does TargetCo's",
        "standalone revenue and margin schedule from our March 10 Form 8-K. We have already actioned",
        "duplicate corporate IT licenses and regional warehouse leases, and we have not layered",
        "speculative revenue synergies into our baseline plan.\"",
        "",
        "Q3 -- Priya Nair (Bernstein): \"On software and AI-assisted telemetry modules, what attach rates",
        "are you observing on new shipments, and does R&D need to step up above Investor Day guidance?\"",
        "A3 (CEO): \"Attach rates on new enterprise shipments surpassed 62%, up from 54% a year ago. All",
        "AI inference and edge-diagnostics development is fully funded within our guided R&D OpEx",
        "envelope by reallocating engineering headcount from legacy sustaining projects.\"",
        "",
        f"Q4 -- Sarah Lin (Morgan Stanley): \"Digging into gross margins for `{seg0.name}`, how did April",
        "supplier contract renewals and component tariff adjustments affect your February Investor Day",
        "Appendix A segment margin assumptions?\"",
        f"A4 (CFO): \"Good question, Sarah. Following final supplier renegotiations and tariff mitigation",
        f"agreements signed in April, we are revising `{seg0.name}` gross margin relative to the February",
        f"Investor Day Appendix A deck by exactly {rev.seg0_gm_delta_y1 * 10000:+.0f} basis points in {fy_labels[0]} and by",
        f"exactly {rev.seg0_gm_delta_y2 * 10000:+.0f} basis points in {fy_labels[1]}. Once our regional dual-sourcing qualification completes",
        f"by the end of {fy_labels[1]}, gross margins for `{seg0.name}` in {fy_labels[2]} and beyond -- as well as all",
        "other Parent segments and TargetCo -- remain completely unchanged from the February deck.\"",
        "",
        "Q5 -- Julian Mercer (Jefferies): \"Can you comment on customer payment behavior and whether",
        "macro tightening has caused any unusual bad-debt write-offs or elongated receivables?\"",
        "A5 (CFO): \"Credit quality across our enterprise receivables book remains pristine, with aged",
        "balances over 90 days below 2.1% of gross AR. The working capital build you see in the Form 10-Q",
        "cash flow statement reflects normal seasonal billing and pre-shipment inventory staging, not",
        "collection stress. Our multi-year DSO, DIO, and DPO step targets remain unchanged.\"",
        "",
        "Q6 -- Hannah Lindqvist (Nordea / Deutsche Bank): \"What competitive pricing dynamics are you",
        "seeing from lower-cost regional entrants in Europe and Southeast Asia?\"",
        "A6 (CEO): \"In mission-critical deployments where downtime costs exceed equipment price by an",
        "order of magnitude, customers prioritize lifecycle reliability and local certified technicians.",
        "We have held net realized pricing firmly in line with our Investor Day ASP curves without",
        "resorting to defensive discounting.\"",
        "",
        "Q7 -- Marcus Vance (Goldman Sachs): \"Turning to capital expenditures, have long-lead equipment",
        "vendors hit every milestone on your discrete expansion program, or is spending shifting?\"",
        "A7 (CFO): \"Total multi-year discrete expansion CapEx and the commercial commissioning year are",
        "completely unchanged, Marcus. However, specialized tooling vendor delivery schedules have shifted",
        f"exactly {rev.capex_shift_y1_to_y2:,.2f} {ccy}M of discrete Parent expansion CapEx out of {fy_labels[1]} and into {fy_labels[2]}",
        "relative to our February Investor Day CapEx table. All other years' discrete expansion CapEx and",
        "all Parent and TargetCo maintenance CapEx percentages remain unchanged.\"",
        "",
        "Q8 -- Victor Morales (Wells Fargo): \"Could you comment on supplier ESG compliance audits and",
        "scope-2 renewable electricity procurement milestones across your North American plants?\"",
        "A8 (CEO): \"We completed third-party environmental audits across 94% of tier-one component",
        "suppliers during the quarter with zero critical findings. Scope-2 renewable power sourcing",
        "reached 68% across North American assembly sites, keeping us ahead of our 2028 target with no",
        "incremental capital expenditures beyond our existing maintenance budget.\"",
        "",
        "Q9 -- David Chen (J.P. Morgan): \"Following your completed Form 8-K capital actions and current",
        "money-market rates, what benchmark SOFR and updated target capital structure schedule should",
        "analysts incorporate into valuation and debt models?\"",
        "A9 (CFO): \"Two formal updates here, David. First, benchmark SOFR has reset from our February 20",
        f"draft quote to exactly {sofr_final:.4%} as of our valuation date -- please apply {sofr_final:.4%} for both",
        "our Term Loan B leverage pricing grid and our Revolving Credit Facility. Second, following the",
        "TargetCo closing and Q1 deleveraging review, the Board approved an updated target Debt-to-Total-",
        "Capital (w_D) trajectory superseding the February Investor Day schedule:\"",
        "  " + ", ".join(f"{fy_labels[i]}: w_D={spec.target_debt_weight_schedule[i]:.2%}" for i in range(n)),
        "",
        "Q10 -- Rachel Kim (Bank of America): \"How are labor inflation and engineering hiring trends",
        "affecting your R&D and field-service headcount plans for the second half?\"",
        "A10 (CEO): \"Wage inflation has moderated to roughly 3.5% annually, down from 6% two years ago.",
        "We are expanding lower-cost engineering centers of excellence in Eastern Europe and India, which",
        "underpins the sequential OpEx margin leverage embedded in our February guidance.\"",
        "",
        "Q11 -- Olivier Dubois (BNP Paribas): \"With energy prices fluctuating in Europe, are factory",
        "utility costs creating any unexpected overhead drag on gross margins?\"",
        "A11 (CFO): \"Approximately 75% of our European manufacturing electricity requirements are locked",
        "under fixed-price renewable power purchase agreements through 2028, insulating factory overhead",
        "from spot power spikes.\"",
        "",
        "Q12 -- Kevin Patel (Citigroup): \"Last one from me: beyond the completed TargetCo acquisition and",
        "Form 8-K capital actions, are any additional unannounced M&A deals or special dividends planned?\"",
        "A12 (CFO): \"No additional M&A or special dividends are contemplated. Free cash flow allocation",
        f"remains strictly anchored to our {spec.dividend_payout_ratio:.0%} Net Income common dividend policy and our {spec.excess_cash_sweep_pct:.0%}",
        "excess cash sweep directed toward voluntary Term Loan B debt reduction.\"",
        "",
        "[CLOSING REMARKS]",
        f"CEO: Thank you all for joining our {q1.period_label} call. We look forward to updating you next quarter.",
        "Operator: This concludes today's conference call. You may now disconnect.",
    ]
    out_txt.write_text("\n".join(lines) + "\n")


def _render_raw_gl_trial_balance(spec: TaskSpec, out_csv: Path) -> None:
    """Emit ~61 GL accounts with ZERO Statement_Section or Mapping_Group cheat columns, balancing to exact 0.00."""
    ccy = spec.currency
    hists = spec.historical
    blended_tax = spec.federal_tax_rate + spec.state_tax_rate * (1.0 - spec.federal_tax_rate)
    warr_0 = spec.warranty_reserve_fy0 if spec.enable_warranty_reserve else 0.0
    fy0_dta = _r2((spec.sec382_nol_beginning + spec.post2017_nol_beginning + _sec174_opening_basis(spec) + warr_0) * blended_tax)
    fy0_dtl = _r2((spec.existing_ppe_net - spec.existing_ppe_tax_basis) * blended_tax)
    pretax_pen = _r2(max(0.0, spec.pension_pbo - spec.pension_plan_assets))
    tot_unamort = _r2(sum(dt.unamortized_discount_or_cost for dt in spec.debt_tranches))

    def _s2(tot: float, f: float) -> tuple[float, float]:
        a = _r2(tot * f)
        return a, _r2(tot - a)

    def _s3(tot: float, f1: float, f2: float) -> tuple[float, float, float]:
        a, b = _r2(tot * f1), _r2(tot * f2)
        return a, b, _r2(tot - a - b)

    rows_data: list[tuple[str, str, list[float]]] = []

    def _add(code: str, name: str, vals: list[float]) -> None:
        rows_data.append((code, name, [_r2(v) for v in vals]))

    rev_p, rev_s, rev_o, rev_d = [], [], [], []
    cg_m, cg_l, cg_o, cg_d = [], [], [], []
    rd_s, rd_sb, rd_f, rd_ot, rd_d = [], [], [], [], []
    sm_c, sm_sb, sm_m, sm_ot, sm_d = [], [], [], [], []
    ga_s, ga_sb, ga_p, ga_ot, ga_d = [], [], [], [], []
    da_p, da_i, cap_s = [], [], []

    for h in hists:
        r1, r2, r3 = _s3(_r2(h.revenue_gaap - h.disc_ops_revenue), 0.56, 0.31)
        rev_p.append(r1); rev_s.append(r2); rev_o.append(r3); rev_d.append(h.disc_ops_revenue)
        c1, c2, c3 = _s3(_r2(h.cogs_gaap - h.disc_ops_cogs), 0.54, 0.29)
        cg_m.append(c1); cg_l.append(c2); cg_o.append(c3); cg_d.append(h.disc_ops_cogs)
        d1, d2, d3 = _s3(_r2(h.rd_gaap_ex_da - h.rd_one_time - h.disc_ops_rd), 0.60, 0.16)
        rd_s.append(d1); rd_sb.append(d2); rd_f.append(d3); rd_ot.append(h.rd_one_time); rd_d.append(h.disc_ops_rd)
        m1, m2, m3 = _s3(_r2(h.sm_gaap_ex_da - h.sm_one_time - h.disc_ops_sm), 0.55, 0.14)
        sm_c.append(m1); sm_sb.append(m2); sm_m.append(m3); sm_ot.append(h.sm_one_time); sm_d.append(h.disc_ops_sm)
        g1, g2, g3 = _s3(_r2(h.ga_gaap_ex_da - h.ga_one_time - h.disc_ops_ga), 0.52, 0.18)
        ga_s.append(g1); ga_sb.append(g2); ga_p.append(g3); ga_ot.append(h.ga_one_time); ga_d.append(h.disc_ops_ga)
        dp1, dp2 = _s2(h.da, 0.78)
        da_p.append(dp1); da_i.append(dp2); cap_s.append(h.capex)

    _add("4010", "Product & Hardware Sales - Continuing", rev_p)
    _add("4020", "Subscription & Lifecycle Services Revenue - Continuing", rev_s)
    _add("4030", "Maintenance & Ancillary Revenue - Continuing", rev_o)
    _add("4910", "Discontinued Operations Revenue (Divested Hardware Unit)", rev_d)
    _add("5010", "Direct Materials & Components COGS (ex-D&A)", cg_m)
    _add("5020", "Direct Manufacturing & Fulfillment Labor COGS (ex-D&A)", cg_l)
    _add("5030", "Factory & Cloud Hosting Overhead COGS (ex-D&A)", cg_o)
    _add("5910", "Discontinued Operations COGS (ex-D&A)", cg_d)
    _add("6110", "R&D Engineering Payroll & Benefits (ex-D&A)", rd_s)
    _add("6120", "R&D Stock-Based Compensation", rd_sb)
    _add("6130", "R&D Prototyping, Lab & Cloud Compute", rd_f)
    _add("6185", "One-Time Acquired IPR&D Write-Off & Lab Closure", rd_ot)
    _add("6190", "Discontinued Operations R&D Expense", rd_d)
    _add("6210", "Sales Force Salaries & Commissions (ex-D&A)", sm_c)
    _add("6220", "S&M Stock-Based Compensation", sm_sb)
    _add("6230", "Commercial Marketing & Trade Shows", sm_m)
    _add("6285", "One-Time Distributor Contract Termination Fee", sm_ot)
    _add("6290", "Discontinued Operations S&M Expense", sm_d)
    _add("6310", "Corporate G&A Salaries & Executive Comp (ex-D&A)", ga_s)
    _add("6320", "G&A Stock-Based Compensation", ga_sb)
    _add("6330", "Audit, Legal, IT & Corporate Facilities", ga_p)
    _add("6385", "One-Time Antitrust Settlement & M&A Advisory Fees", ga_ot)
    _add("6390", "Discontinued Operations G&A Expense", ga_d)
    _add("6510", "Depreciation Expense - Property, Plant & Equipment", da_p)
    _add("6520", "Amortization Expense - Finite-Lived Intangibles", da_i)
    _add("7910", "Cash Capital Expenditures (Supplemental CFS Memo)", cap_s)

    n_h = len(hists)
    c_op, c_mm, c_res, st_inv = [], [], [], []
    ar_g, ar_al = [], []
    inv_r, inv_w, inv_f = [], [], []
    oc_p, oc_o = [], []
    pp_g, pp_a = [], []
    it0_s, it1_s, gw_s, as_s, dta_s = [], [], [], [], []
    ap_s, ac1_s, ac2_s, df_s, wr_s, rv_s = [], [], [], [], [], []
    d0_s, d1_s, d2_s, du_s, dtl_s, fl_s, pn_s = [], [], [], [], [], [], []
    ep_s, ea_s, er_s, epr_s, en_s = [], [], [], [], []

    for idx_y, h in enumerate(hists):
        is_last = (idx_y == n_h - 1)
        cash_v = spec.bs_unrestricted_cash if is_last else h.cash
        a1, a2 = _s2(cash_v, 0.58)
        c_op.append(a1); c_mm.append(a2)
        c_res.append(spec.bs_restricted_cash if is_last else h.restricted_cash)
        sti = spec.bs_short_term_investments if is_last else _r2(spec.bs_short_term_investments * (0.85 + 0.05 * idx_y))
        st_inv.append(sti)
        alw = _r2(-h.ar * 0.035)
        ar_g.append(_r2(h.ar - alw)); ar_al.append(alw)
        i1, i2, i3 = _s3(h.inventory, 0.34, 0.24)
        inv_r.append(i1); inv_w.append(i2); inv_f.append(i3)
        o1, o2 = _s2(h.other_ca, 0.62)
        oc_p.append(o1); oc_o.append(o2)
        pn = spec.existing_ppe_net if is_last else h.net_ppe
        ad = _r2(-pn * 0.68)
        pp_g.append(_r2(pn - ad)); pp_a.append(ad)
        i0v = spec.intangible_tranches[0].remaining_book_value if is_last else _r2(spec.intangible_tranches[0].remaining_book_value * (1.0 + 0.14 * (n_h - 1 - idx_y)))
        i1v = spec.intangible_tranches[1].remaining_book_value if is_last else _r2(spec.intangible_tranches[1].remaining_book_value * (1.0 + 0.10 * (n_h - 1 - idx_y)))
        it0_s.append(i0v); it1_s.append(i1v); gw_s.append(spec.goodwill_fy0); as_s.append(spec.equity_method_associates)
        dtav = fy0_dta if is_last else _r2(fy0_dta * (1.0 + 0.06 * (n_h - 1 - idx_y)))
        dta_s.append(dtav)

        ap_s.append(h.ap)
        k1, k2 = _s2(h.accrued_liab, 0.56)
        wr_v = warr_0 if is_last else _r2(warr_0 * (0.88 + 0.04 * idx_y))
        ac1_s.append(k1); ac2_s.append(k2); df_s.append(h.deferred_rev); wr_s.append(wr_v); rv_s.append(0.0)
        if is_last:
            t0, t1, t2 = spec.debt_tranches[0].principal, spec.debt_tranches[1].principal, spec.debt_tranches[2].principal
            unam = -tot_unamort
            dtlv = fy0_dtl
        else:
            tot_ch = _r2(h.short_term_debt_carrying + h.long_term_debt_carrying)
            unam = _r2(-tot_ch * 0.025)
            t0, t1, t2 = _s3(_r2(tot_ch - unam), 0.42, 0.33)
            dtlv = _r2(fy0_dtl * (0.90 + 0.03 * idx_y))
        d0_s.append(t0); d1_s.append(t1); d2_s.append(t2); du_s.append(unam)
        dtl_s.append(dtlv); fl_s.append(spec.finance_lease_liabilities); pn_s.append(pretax_pen)

        ta_y = _r2(cash_v + c_res[-1] + sti + h.ar + h.inventory + h.other_ca + pn + i0v + i1v + spec.goodwill_fy0 + spec.equity_method_associates + dtav)
        tl_y = _r2(h.ap + h.accrued_liab + h.deferred_rev + wr_v + t0 + t1 + t2 + unam + dtlv + spec.finance_lease_liabilities + pretax_pen)
        cs_par = _r2(spec.bs_basic_shares_m * 0.01)
        if is_last:
            apic_v = _r2(spec.base_common_apic_fy0 - cs_par)
            re_v = spec.base_retained_earnings_fy0
        else:
            apic_v = _r2(spec.base_common_apic_fy0 * (0.90 + 0.03 * idx_y) - cs_par)
            re_v = _r2(ta_y - tl_y - spec.preferred_stock_liq_pref - spec.non_controlling_interest_book - cs_par - apic_v)
        ep_s.append(cs_par); ea_s.append(apic_v); er_s.append(re_v)
        epr_s.append(spec.preferred_stock_liq_pref); en_s.append(spec.non_controlling_interest_book)

    _add("1011", "Operating Bank Cash (Unrestricted)", c_op)
    _add("1012", "Treasury Money Market Equivalents (Unrestricted)", c_mm)
    _add("1020", "Restricted Cash (Customs & Customer Escrow)", c_res)
    _add("1030", "Short-Term Marketable Investments (91d-12m)", st_inv)
    _add("1110", "Trade Accounts Receivable - Gross", ar_g)
    _add("1120", "Allowance for Doubtful Accounts (Contra-Asset)", ar_al)
    _add("1210", "Inventory - Raw Materials", inv_r)
    _add("1220", "Inventory - Work in Process", inv_w)
    _add("1230", "Inventory - Finished Goods", inv_f)
    _add("1310", "Prepaid Operating Expenses", oc_p)
    _add("1320", "Other Current Operating Assets", oc_o)
    _add("1510", "Property, Plant & Equipment - Gross", pp_g)
    _add("1520", "Accumulated Depreciation - PP&E (Contra-Asset)", pp_a)
    _add("1610", "Finite-Lived Intangibles - Acquired Customer Relationships (Net)", it0_s)
    _add("1620", "Finite-Lived Intangibles - Developed Core Technology (Net)", it1_s)
    _add("1650", "Goodwill", gw_s)
    _add("1710", "Equity-Method Investments in Unconsolidated Associates (Book Cost)", as_s)
    _add("1810", "Deferred Tax Assets (NOL + Sec 174 + ASC 460 Warranty)", dta_s)

    _add("2010", "Trade Accounts Payable", ap_s)
    _add("2020", "Accrued Compensation & Payroll Liabilities", ac1_s)
    _add("2030", "Other Accrued Operating Liabilities", ac2_s)
    _add("2040", "Deferred Revenue (Current)", df_s)
    if spec.enable_warranty_reserve:
        _add("2080", "Product Warranty Liability Reserve (ASC 460)", wr_s)
    _add("2100", "Senior Revolving Credit Facility Drawn", rv_s)
    _add("2210", "Senior Secured Term Loan B - Principal Face Value", d0_s)
    _add("2220", "Senior Unsecured Notes - Principal Face Value", d1_s)
    _add("2230", f"{spec.debt_tranches[2].name} - Principal Face Value", d2_s)
    _add("2290", "Unamortized Debt Issuance Costs & OID (Contra-Liability)", du_s)
    _add("2310", "Finance Lease Liabilities (ASC 842 PV)", fl_s)
    _add("2410", "Unfunded Defined Benefit Pension Liability (Pre-Tax)", pn_s)
    _add("2450", "Deferred Tax Liabilities (PP&E Book-Tax Timing Diff)", dtl_s)

    _add("3010", "Common Stock (Par Value)", ep_s)
    _add("3020", "Additional Paid-In Capital (APIC)", ea_s)
    _add("3100", "Retained Earnings", er_s)
    _add("3200", "Preferred Stock (Liquidation Preference)", epr_s)
    _add("3300", "Non-Controlling Interest (Historical Book Carrying Value)", en_s)

    with out_csv.open("w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["GL_Code", "Account_Name", "Currency_Unit"] + [f"FY{h.year}A" for h in hists])
        for code, name, vals in rows_data:
            w.writerow([code, name, f"{ccy} Millions"] + [f"{v:.2f}" for v in vals])


def _render_10ka_amendment_pdf(spec: TaskSpec, out_pdf: Path) -> None:
    """SEC Form 10-K/A Amendment No. 1 (ASC 985-20 / ASC 250 Audit Reclassification: R&D -> COGS)."""
    ccy = spec.currency
    h0 = spec.historical[-1]
    reclass = spec.restatement_rd_to_cogs
    orig_cont_cogs = _r2(h0.cogs_gaap - h0.disc_ops_cogs)
    rest_cont_cogs = _r2(orig_cont_cogs + reclass)
    orig_cont_rd = _r2(h0.rd_gaap_ex_da - h0.rd_one_time - h0.disc_ops_rd)
    rest_cont_rd = _r2(orig_cont_rd - reclass)

    lines = [
        "UNITED STATES SECURITIES AND EXCHANGE COMMISSION -- FORM 10-K/A (AMENDMENT NO. 1)",
        f"Registrant: {spec.company_name} ({spec.fictional_ticker}) | Fiscal Year Ended December 31, {spec.base_fiscal_year}",
        f"Filing Date: March 22, {spec.base_fiscal_year + 1} | Reporting Currency: {ccy} Millions",
        "=" * 92,
        "",
        "EXPLANATORY NOTE -- ASC 985-20 / ASC 250 STATEMENT OF OPERATIONS RECLASSIFICATION",
        f"This Amendment No. 1 on Form 10-K/A amends the Company's Annual Report on Form 10-K for the",
        f"fiscal year ended December 31, {spec.base_fiscal_year} originally filed on February 20, {spec.base_fiscal_year + 1} (and the accompanying",
        "original ERP general ledger extract `Raw_GL_Trial_Balance.csv`).",
        "",
        "During routine first-quarter internal audit review of cloud infrastructure cost allocations,",
        "management and the Audit Committee determined that certain FY2025 production hosting and",
        "internal-use software deployment expenses supporting live commercial delivery were",
        "inadvertently classified within Continuing Research & Development (GL 6130) rather than",
        "Continuing Cost of Goods Sold (GL 5030) under ASC 985-20.",
        "",
        f"SUMMARY OF AUDITED FY{spec.base_fiscal_year} CONTINUING RECLASSIFICATION ({ccy} Millions):",
        f"  {'FY' + str(spec.base_fiscal_year) + ' Continuing Line Item (Excl. Disc Ops & One-Time)':56s} | {'As Filed':>11s} | {'Adj.':>10s} | {'Restated':>11s}",
        "  " + "-" * 94,
        f"  {'Continuing Cost of Goods Sold (GL 5010-5030, ex-D&A)':56s} | {orig_cont_cogs:11,.2f} | {+reclass:+10,.2f} | {rest_cont_cogs:11,.2f}",
        f"  {'Continuing R&D Expense (GL 6110-6130, ex-D&A)':56s} | {orig_cont_rd:11,.2f} | {-reclass:+10,.2f} | {rest_cont_rd:11,.2f}",
        "  " + "-" * 94,
        f"  {'Net Impact on Continuing EBITDA, EBIT, Net Income & Cash':56s} | {'0.00':>11s} | {'0.00':>10s} | {'0.00':>11s}",
        "",
        "Scope of Amendment:",
        f"  * Reclassification Amount: {reclass:,.2f} {ccy}M reclassified from FY{spec.base_fiscal_year} Continuing R&D (GL 6130)",
        f"    to FY{spec.base_fiscal_year} Continuing COGS (GL 5030). Consolidated continuing revenue, operating income, EBITDA,",
        "    net income, cash flows, balance sheet accounts, and `raw_operating_ledger.csv` are unchanged.",
        f"  * Prospective Presentation: Forward segment gross margins published in `Q4_{spec.base_fiscal_year}_Investor_Day_Guidance.txt`",
        "    Appendix A were prepared prospectively on the corrected cost-of-sales presentation.",
    ]
    write_text_pdf(
        out_path=out_pdf,
        title=f"{spec.company_name} ({spec.fictional_ticker}) -- FY{spec.base_fiscal_year} Form 10-K/A (Amendment No. 1)",
        header_right=f"Filed Mar 22, {spec.base_fiscal_year + 1}",
        lines=lines,
        lines_per_page=46,
    )


def _render_capiq_peer_book_pdf(spec: TaskSpec, out_pdf: Path) -> None:
    """Realistic 3-page Capital IQ Comparable Company Tear Sheet with mixed scales (USD M, EUR B, JPY B, GBP M) & Footnote exclusions."""
    fn_map = {
        "Announced Takeout": "[1]",
        "Distressed / Negative Equity": "[2]",
        "Different Sub-Sector": "[3]",
    }
    lines = [
        "S&P CAPITAL IQ PRO -- COMPARABLE PUBLIC COMPANY CAPITALIZATION BOOK",
        f"Subject Peer Universe: {spec.sector} | Benchmark Reference: {spec.company_name} ({spec.fictional_ticker})",
        f"As of Market Close: {spec.valuation_date} | Note: Check Currency & Scale Units Carefully per Issuer!",
        "=" * 94,
        "",
        "TABLE 1: PUBLIC COMPARABLE CAPITALIZATION, TAX & CURRENCY SUMMARY",
        "(Weekly unadjusted equity price history in `peer_weekly_prices.csv`; corporate actions in `corporate_actions.csv`)",
        "",
        f" {'Tkr':5s} | {'Issuer':17s} | {'Debt (Rep.)':>16s} | {'Cash & ST':>15s} | {'FX':>7s} | {'MCap($B)':>8s} | {'Tax':>6s}",
        " " + "-" * 91,
    ]
    notes_present: dict[str, list[str]] = {}
    for p in spec.peers:
        tag = fn_map.get(p.status, "")
        if tag:
            notes_present.setdefault(p.status, []).append(f"{p.ticker} ({p.name})")
        disp_name = (p.name[:13] + (" " + tag if tag else ""))[:17]

        # Mix realistic reporting scales with ZERO rounding loss (local_m has 1 decimal -> /1000 has exact 4 decimals!)
        if p.reporting_currency in ("JPY", "CHF"):
            debt_str = f"{p.total_debt_local_m / 1000.0:9,.4f} {p.reporting_currency} B"
            cash_str = f"{p.cash_local_m / 1000.0:8,.4f} {p.reporting_currency} B"
        else:
            debt_str = f"{p.total_debt_local_m:9,.1f} {p.reporting_currency} M"
            cash_str = f"{p.cash_local_m:8,.1f} {p.reporting_currency} M"

        lines.append(
            f" {p.ticker:5s} | {disp_name:17s} | {debt_str:>16s} | {cash_str:>15s} | {p.fx_to_usd:7.4f} | {p.market_cap_usd_b:8.3f} | {p.tax_rate:6.2%}"
        )

    restr_notes: list[str] = []
    for p in spec.peers:
        if p.restricted_cash_local_m > 0:
            if p.reporting_currency in ("JPY", "CHF"):
                r_str = f"{p.restricted_cash_local_m / 1000.0:,.4f} {p.reporting_currency} B"
            else:
                r_str = f"{p.restricted_cash_local_m:,.1f} {p.reporting_currency} M"
            restr_notes.append(f"{p.ticker}: {r_str}")

    lines += [
        " " + "-" * 91,
        "  Scale Legend: 'M' = Millions of stated local currency; 'B' = Billions (1,000 Millions) of stated",
        "  local currency (applies to both Total Debt and Total Cash & ST Inv incl. Restricted Cash).",
        "  Market Cap in USD Billions. FX(USD/L) quotes US Dollars per 1 unit of stated local currency.",
        "",
        "===PAGEBREAK===",
        "ISSUER FOOTNOTES & CORPORATE STATUS DISCLOSURES",
        "",
    ]
    if "Announced Takeout" in notes_present:
        lines += [
            f"  [1] Pending Cash Acquisition: {', '.join(notes_present['Announced Takeout'])}.",
            "      Entered into a definitive all-cash merger agreement on February 4, 2026 at a fixed per-share",
            "      takeout price; shares have traded tightly around the merger-arbitrage spread since announcement.",
            "",
        ]
    if "Distressed / Negative Equity" in notes_present:
        lines += [
            f"  [2] Restructuring / Credit Distress: {', '.join(notes_present['Distressed / Negative Equity'])}.",
            "      Operating under lender covenant forbearance with negative book equity (-$1.4B) and ongoing",
            "      Chapter 11 restructuring negotiations.",
            "",
        ]
    if "Different Sub-Sector" in notes_present:
        lines += [
            f"  [3] Industry Classification Note: {', '.join(notes_present['Different Sub-Sector'])}.",
            "      Generates >80% of revenue from regulated municipal water distribution and retail grocery",
            f"      franchises rather than {spec.sector}.",
            "",
        ]
    if restr_notes:
        lines += [
            "  [4] Restricted Operating Escrow Cash Included Inside 'Cash & ST' Above:",
            "      Per each peer's latest Form 10-K/20-F Balance Sheet footnotes, the reported 'Cash & ST'",
            "      column in Table 1 includes legally restricted operating escrow and customs deposit cash",
            "      (NOT non-operating excess cash) for the following active peers:",
        ]
        for rn in restr_notes:
            lines.append(f"        * {rn}")
        lines += [
            "      All other active peers hold $0.0 restricted cash.",
            "",
        ]
    lines += [
        "  All unflagged issuers in Table 1 represent active pure-play public peers within the sector.",
    ]
    write_text_pdf(
        out_path=out_pdf,
        title=f"S&P Capital IQ -- {spec.sector} Peer Capitalization Book",
        header_right=f"As of {spec.valuation_date}",
        lines=lines,
        lines_per_page=46,
    )


def _render_exhibit_10_1_credit_agreement_pdf(spec: TaskSpec, out_pdf: Path) -> None:
    """SEC Exhibit 10.1 -- Senior Credit Agreement & Debt Indenture Extract (TLB Grid, Revolver Fee, SUN Step-Up, PIK-Toggle)."""
    ccy = spec.currency
    acq = spec.acquisition
    tlb = spec.debt_tranches[0]
    sun = spec.debt_tranches[1]
    rev = spec.guidance_revision
    lines = [
        "EXHIBIT 10.1 -- CONFORMED SENIOR CREDIT AGREEMENT & SUPPLEMENTAL DEBT INDENTURES (EXTRACTS)",
        f"Borrower / Issuer: {spec.company_name} ({spec.fictional_ticker}) | Currency: {ccy} Millions",
        "=" * 92,
        "",
        "SECTION 1.01 -- DEFINED TERMS (COVENANT FUNDED GROSS LEVERAGE RATIO)",
        "For all pricing grids, coupon step-up tests, and PIK-toggle determinations under the Credit",
        "Agreement and Indentures, 'Funded Gross Leverage Ratio' for any fiscal year means:",
        "  (Beginning-of-Year Consolidated Funded Debt Principal [Term Loan B + Senior Unsecured Notes",
        "   + Convertible Notes + Acquisition Mezzanine Note + Drawn Revolving Credit Facility])",
        "  divided by Prior-Year GAAP Consolidated EBITDA (net of actual cash integration and",
        "  restructuring costs incurred during the period; excluding non-GAAP analytical capitalizations",
        "  of R&D expense or operating lease rent; using FY2025A Parent Continuing GAAP Adjusted EBITDA",
        "  -- post-divestiture, post-one-time, post-10-K/A, FIFO basis -- for FY2026E and for",
        "  Valuation-Date Pro Forma pricing; ASC 842 Finance and Operating Lease liabilities are",
        "  excluded from Funded Debt Principal under bank covenant definitions).",
        "",
        "SECTION 2.04 -- SENIOR SECURED TERM LOAN B PRICING GRID, AMORTIZATION & CASH SWEEP",
        f"  * Original Principal at December 31, {spec.base_fiscal_year}: {tlb.principal:,.2f} {ccy}M | Maturity: {tlb.maturity_year}.",
        f"  * Applicable Interest Rate: Benchmark SOFR (initial Feb 20 draft quote = {rev.sofr_feb_draft:.4%}, subject to",
        "    quarterly reset) plus Applicable Margin determined annually by Funded Gross Leverage Ratio:",
        f"      - Funded Gross Leverage > {spec.tlb_grid_hi_lev:.2f}x:                   SOFR + {spec.tlb_spread_hi * 10000:.0f} bps",
        f"      - {spec.tlb_grid_lo_lev:.2f}x < Funded Gross Leverage <= {spec.tlb_grid_hi_lev:.2f}x:          SOFR + {spec.tlb_spread_mid * 10000:.0f} bps",
        f"      - Funded Gross Leverage <= {spec.tlb_grid_lo_lev:.2f}x:                  SOFR + {spec.tlb_spread_lo * 10000:.0f} bps",
        f"  * Mandatory Amortization: {tlb.mandatory_amort_pct:.2%} per annum of original December 31, {spec.base_fiscal_year} principal",
        f"    ({_r2(tlb.principal * tlb.mandatory_amort_pct):,.2f} {ccy}M/yr, capped at remaining TLB principal).",
        f"  * Excess Cash Flow Sweep: Following satisfaction of minimum operating cash, mandatory TLB",
        f"    amortization, standing common dividends, and full repayment of any drawn Revolver balance,",
        f"    {spec.excess_cash_sweep_pct:.0%} of remaining excess cash is applied annually to prepay TLB principal at par.",
        "",
        "SECTION 2.05 -- SENIOR REVOLVING CREDIT FACILITY & UNDRAWN COMMITMENT FEE",
        f"  * Aggregate Committed Revolver Capacity: {spec.revolver_capacity:,.2f} {ccy}M ($0.00 drawn at December 31, {spec.base_fiscal_year}).",
        f"  * Drawn Borrowing Margin: Benchmark SOFR + {spec.revolver_spread_over_sofr * 10000:.0f} bps on beginning-of-year drawn balance.",
        f"  * Undrawn Commitment Fee: {spec.revolver_commitment_fee * 10000:.1f} bps ({spec.revolver_commitment_fee:.5%}) per annum payable in cash on the",
        "    unused portion of Committed Revolver Capacity (Committed Capacity minus beginning drawn",
        "    Revolver balance, floored at zero), recognized within Cash Interest Expense.",
        "  * Liquidity Draw Mechanics: Draws automatically if pre-financing cash falls below minimum",
        "    operating cash and repays in full from excess cash prior to any voluntary TLB cash sweep.",
        "",
        "===PAGEBREAK===",
        "SECTION 4.02 -- SENIOR UNSECURED NOTES COVENANTS & OPTIONAL REDEMPTION (CALL SCHEDULE)",
        f"  * Instrument: {sun.name} (Principal: {sun.principal:,.2f} {ccy}M; Base Semi-Annual Coupon: {sun.coupon_or_spread:.4%}; Maturity: {sun.maturity_year}).",
        f"  * Step-Up Trigger: In any forecast fiscal year in which Beginning Funded Gross Leverage Ratio",
        f"    exceeds {spec.sun_stepup_lev_cutoff:.2f}x, the contractual annual cash coupon payable on the Senior Unsecured Notes",
        f"    automatically steps up by +{spec.sun_stepup_bps * 10000:.0f} bps (+{spec.sun_stepup_bps:.2%}) for that fiscal year. When Beginning",
        f"    Funded Gross Leverage Ratio is <= {spec.sun_stepup_lev_cutoff:.2f}x, the coupon reverts to the base rate of {sun.coupon_or_spread:.4%}.",
        "  * Optional Redemption (Call Schedule -- Measured from Valuation Date, Semi-Annual Compounding):",
        "      - First Call Date  (2.0 years from Valuation Date): Callable at 102.00% of Principal Par",
        "      - Second Call Date (3.0 years from Valuation Date): Callable at 101.00% of Principal Par",
        "      - Par Call Date    (4.0 years from Valuation Date): Callable at 100.00% of Principal Par",
        "      (Notes remain outstanding through maturity on projected balance sheets unless refinanced.)",
        "",
        "SECTION 5.01 -- ACQUISITION SENIOR SUBORDINATED MEZZANINE NOTE (PIK-TOGGLE COVENANT)",
        f"  * Instrument: Issued January 1, {spec.base_fiscal_year + 1} in principal amount of {acq.new_pik_debt_principal:,.2f} {ccy}M (Form 8-K Item 2.01).",
        f"  * Non-amortizing {acq.pik_years_to_maturity:.0f}-year bullet maturity; excluded from the TLB excess cash flow sweep.",
        f"  * Leverage-Based PIK-Toggle Interest Provision (tested annually on Beginning Funded Gross Leverage):",
        f"      1. PIK Election Period (Funded Gross Leverage > {spec.pik_toggle_lev_cutoff:.2f}x):",
        f"         Bears {acq.pik_cash_coupon:.4%} Cash-Pay interest plus {acq.pik_accrual_rate:.4%} non-cash PIK interest (capitalized",
        "         onto beginning principal at year-end and added back as non-cash expense in CFO).",
        f"      2. Cash-Pay Election Period (Funded Gross Leverage <= {spec.pik_toggle_lev_cutoff:.2f}x):",
        f"         Automatically switches to 100% Cash-Pay interest at a {spec.pik_cash_toggle_discount * 10000:.0f} bps ({spec.pik_cash_toggle_discount:.4%}) step-down",
        f"         below the combined PIK rate (i.e., {acq.pik_cash_coupon + acq.pik_accrual_rate - spec.pik_cash_toggle_discount:.4%} paid 100% in cash; $0.00 PIK accrual).",
        "  * Optional Redemption (NC-2 Call Schedule -- Measured from Valuation Date, Semi-Annual Compounding):",
        "      - First Call Date  (2.0 years from Valuation Date): Callable at 103.00% of Principal Par",
        "      - Second Call Date (3.0 years from Valuation Date): Callable at 101.50% of Principal Par",
        "      - Par Call Date    (4.0 years from Valuation Date): Callable at 100.00% of Principal Par",
        "      (Notes remain outstanding through maturity on projected balance sheets unless refinanced.)",
    ]
    write_text_pdf(
        out_path=out_pdf,
        title=f"{spec.company_name} ({spec.fictional_ticker}) -- Exhibit 10.1 Credit Agreement Extract",
        header_right=f"Filed Mar 10, {spec.base_fiscal_year + 1}",
        lines=lines,
        lines_per_page=46,
    )


def _render_exhibit_10_2_capped_call_pdf(spec: TaskSpec, out_pdf: Path) -> None:
    """SEC Exhibit 10.2 -- Dealer Capped Call Confirmation (or Convertible Settlement Confirmation)."""
    ccy = spec.currency
    conv = spec.debt_tranches[2]
    if conv.rate_type == "convertible_nss" and conv.capped_call_upper_strike and conv.conversion_price:
        lines = [
            "EXHIBIT 10.2 -- FORM OF PURCHASED CAPPED CALL TRANSACTION CONFIRMATION (ISDA)",
            f"Counterparty: Apex Global Derivatives Desk | Company: {spec.company_name} ({spec.fictional_ticker})",
            "=" * 92,
            "",
            "TRANSACTION SUMMARY -- EQUITY DERIVATIVE OVERLAY ON CONVERTIBLE SENIOR NOTES",
            f"Reference Debt Security: {conv.name}",
            f"Aggregate Principal Amount Covered: {conv.principal:,.2f} {ccy}M (100% of Outstanding Notes)",
            "",
            "Economic Terms:",
            "  * Option Style / Entitlement: Purchased European-style Capped Call Option covering 100% of",
            "    the underlying common shares initially issuable upon conversion of the Reference Notes",
            "    (calculated as Aggregate Principal Face Value divided by Initial Conversion Price).",
            f"  * Lower Strike Price:          {conv.conversion_price:10,.2f} {ccy} per share (matches Note conversion price)",
            f"  * Upper Cap Price:             {conv.capped_call_upper_strike:10,.2f} {ccy} per share",
            "  * Settlement Mechanism:        Net Share Settlement designed to offset potential economic",
            f"    common share dilution upon conversion of the Notes for share prices up to {conv.capped_call_upper_strike:,.2f} {ccy}/share.",
            "  * Accounting Classification:   Classified within Stockholders' Equity (APIC) under ASC 815-40;",
            "    initial option premium paid at issuance is already reflected in historical APIC.",
        ]
    else:
        lines = [
            "EXHIBIT 10.2 -- CONVERTIBLE NOTES SUPPLEMENTAL INDENTURE CONFIRMATION",
            f"Issuer: {spec.company_name} ({spec.fictional_ticker}) | Security: {conv.name}",
            "=" * 92,
            "",
            f"Confirmation of Settlement Terms: The {conv.name} (Principal: {conv.principal:,.2f} {ccy}M,",
            f"Conversion Price: {conv.conversion_price:,.2f} {ccy}/share) carry Full Physical Settlement with NO concurrent",
            "capped call, bond hedge, or warrant overlay transactions outstanding as of Valuation Date.",
        ]
    write_text_pdf(
        out_path=out_pdf,
        title=f"{spec.company_name} ({spec.fictional_ticker}) -- Exhibit 10.2 Convertible / Capped Call",
        header_right=f"Filed Feb 20, {spec.base_fiscal_year + 1}",
        lines=lines,
        lines_per_page=46,
    )


def _render_exhibit_2_1_ppa_appraisal_pdf(spec: TaskSpec, out_pdf: Path) -> None:
    """SEC Exhibit 2.1 -- PRELIMINARY Jan 1 ASC 805 PPA Appraisal (Intangibles superseded by Mar 26 Form 8-K/A!)."""
    ccy = spec.currency
    acq = spec.acquisition
    prelim_intang_step = _r2(acq.ppa_intang_stepup + acq.ppa_intang_prelim_delta)
    prelim_intang_life = acq.ppa_intang_life + acq.ppa_intang_life_prelim_delta
    lines = [
        "EXHIBIT 2.1 -- PRELIMINARY ASC 805 VALUATION APPRAISAL & OPENING BALANCE SHEET SCHEDULE",
        f"Acquirer: {spec.company_name} ({spec.fictional_ticker}) | Acquired Entity: {acq.target_name}",
        f"Acquisition Closing Date: January 1, {spec.base_fiscal_year + 1} | Prepared by: Valuation Advisory Partners LLC",
        "STATUS: PRELIMINARY CLOSING APPRAISAL SUBJECT TO ASC 805 MEASUREMENT PERIOD FINALIZATION",
        "=" * 92,
        "",
        f"SCHEDULE A -- TARGETCO HISTORICAL CARRYING BALANCES AT CLOSING (CASH-FREE, DEBT-FREE; {ccy}M)",
        f"  {'TargetCo Acquired Account':50s} | {'Carrying Value':>14s} | {'Remaining Life / Basis':>20s}",
        "  " + "-" * 90,
        f"  {'Existing Net PP&E (Tax Basis = Book Basis)':50s} | {acq.target_book_ppe:14,.2f} | {str(acq.target_ppe_life) + ' yrs SL (Book=Tax)':>20s}",
        f"  {'Trade Accounts Receivable':50s} | {acq.target_ar:14,.2f} | {'Current Operating':>20s}",
        f"  {'Inventory (FIFO Basis)':50s} | {acq.target_inventory:14,.2f} | {'Current Operating':>20s}",
        f"  {'Trade Accounts Payable':50s} | {acq.target_ap:14,.2f} | {'Current Liability':>20s}",
        "  " + "-" * 90,
        "  Note: Acquired cash-free and debt-free with $0 cash, $0 debt, $0 other current assets or",
        "  liabilities, $0 historical intangibles, $0 warranty reserve, and $0 historical goodwill.",
        "",
        f"SCHEDULE B -- PRELIMINARY ASC 805 IDENTIFIABLE ASSET FAIR VALUE STEP-UPS ({ccy}M)",
        "  (Taxable stock purchase with no Sec. 338(h)(10) election -> $0 tax basis on fair value step-ups)",
        f"  {'Appraised Identifiable Fair Value Write-Up':50s} | {'Prelim. Adj':>14s} | {'Prelim. GAAP Life':>20s}",
        "  " + "-" * 90,
        f"  {'Property, Plant & Equipment Step-Up':50s} | {acq.ppa_ppe_stepup:14,.2f} | {str(acq.ppa_ppe_life) + ' yrs SL (Book Only)':>20s}",
        f"  {'Identifiable Intangibles (Backlog & IP - PRELIM)':50s} | {prelim_intang_step:14,.2f} | {str(prelim_intang_life) + ' yrs SL (Book Only)':>20s}",
        "  " + "-" * 90,
        "  Residual purchase consideration over fair value of identifiable net assets (after ASC 740",
        "  deferred tax liabilities on non-tax-deductible step-ups) is allocated to indefinite-lived",
        "  non-amortizing Goodwill. Final appraisal revisions under ASC 805-10-25-13 will be filed via",
        "  Form 8-K/A upon completion of third-party intangible asset valuation review.",
    ]
    write_text_pdf(
        out_path=out_pdf,
        title=f"{spec.company_name} ({spec.fictional_ticker}) -- Exhibit 2.1 TargetCo ASC 805 Appraisal (Prelim)",
        header_right=f"Closing Date Jan 1, {spec.base_fiscal_year + 1}",
        lines=lines,
        lines_per_page=46,
    )


def _render_form_8ka_amendment_pdf(spec: TaskSpec, out_pdf: Path) -> None:
    """SEC Form 8-K/A (Filed March 26, 2026) -- Final ASC 805 Measurement Period Adjustment & Revised Synergy Plan!"""
    ccy = spec.currency
    acq = spec.acquisition
    prelim_intang_step = _r2(acq.ppa_intang_stepup + acq.ppa_intang_prelim_delta)
    prelim_intang_life = acq.ppa_intang_life + acq.ppa_intang_life_prelim_delta
    prelim_syn = _r2(acq.run_rate_cost_synergies + acq.synergy_prelim_delta)
    prelim_integ = _r2(acq.y1_integration_cost + acq.y1_integ_prelim_delta)
    lines = [
        "UNITED STATES SECURITIES AND EXCHANGE COMMISSION -- FORM 8-K/A (AMENDMENT NO. 1)",
        f"Registrant: {spec.company_name} ({spec.fictional_ticker}) | Filed: March 26, {spec.base_fiscal_year + 1}",
        "Item 2.01 -- Finalized ASC 805 Measurement Period Valuation & Revised Integration Plan",
        "=" * 92,
        "",
        "EXPLANATORY NOTE",
        f"This Amendment No. 1 on Form 8-K/A amends the Current Report on Form 8-K filed March 10, {spec.base_fiscal_year + 1}",
        "and the preliminary closing appraisal filed as Exhibit 2.1 (`Exhibit_2_1_TargetCo_PPA_Appraisal.pdf`)",
        f"regarding the January 1, {spec.base_fiscal_year + 1} stock acquisition of {acq.target_name} ('TargetCo').",
        "All revisions below are FINAL and supersede preliminary March 10 Form 8-K and Exhibit 2.1 figures.",
        "",
        "1. FINALIZED ASC 805-10-25-13 MEASUREMENT PERIOD ADJUSTMENT (RETROACTIVE TO JANUARY 1, 2026)",
        "Upon completion of third-party intellectual property and customer-backlog valuation audits by",
        "Valuation Advisory Partners LLC, the Company finalized the identifiable intangible asset",
        f"fair value step-up and useful life for {acq.target_name} retroactive to the January 1 closing date:",
        "",
        f"  {'ASC 805 PPA Parameter':44s} | {'Jan 1 Prelim.':>16s} | {'Mar 26 FINAL':>16s}",
        "  " + "-" * 82,
        f"  {'PP&E Fair Value Step-Up (' + ccy + 'M / Life)':44s} | {f'{acq.ppa_ppe_stepup:,.2f} / {acq.ppa_ppe_life}y':>16s} | {f'{acq.ppa_ppe_stepup:,.2f} / {acq.ppa_ppe_life}y':>16s}",
        f"  {'Identifiable Intangible Step-Up (' + ccy + 'M)':44s} | {prelim_intang_step:16,.2f} | {acq.ppa_intang_stepup:16,.2f}",
        f"  {'Identifiable Intangible Useful Life (SL)':44s} | {str(prelim_intang_life) + ' years':>16s} | {str(acq.ppa_intang_life) + ' years':>16s}",
        "  " + "-" * 82,
        "  (No Sec. 338(h)(10) election; finalized step-ups remain non-tax-deductible, adjusting January 1",
        "   opening PPA Deferred Tax Liability, Goodwill, and annual straight-line PPA amortization.)",
        "",
        "2. FINALIZED POST-CLOSE INTEGRATION & COST SYNERGY EXECUTION PLAN",
        "Following completion of day-60 operational diligence across TargetCo facilities and vendor",
        "contracts, management finalized its run-rate cost synergy target and FY2026E restructuring budget:",
        "",
        f"  {'Integration & Synergy Parameter':44s} | {'Mar 10 Prelim.':>16s} | {'Mar 26 FINAL':>16s}",
        "  " + "-" * 82,
        f"  {'Annual Run-Rate Cost Synergies (' + ccy + 'M/yr)':44s} | {prelim_syn:16,.2f} | {acq.run_rate_cost_synergies:16,.2f}",
        f"  {'FY' + str(spec.base_fiscal_year + 1) + 'E One-Time Integration Cost (' + ccy + 'M)':44s} | {prelim_integ:16,.2f} | {acq.y1_integration_cost:16,.2f}",
        "  " + "-" * 82,
        "  TargetCo standalone revenue, gross margin, pre-synergy OpEx%, maintenance CapEx%, synergy",
        "  phase-in percentages, purchase consideration, TargetCo opening carrying balances, and Item 8.01",
        "  capital actions from the March 10 Form 8-K remain unchanged.",
    ]
    write_text_pdf(
        out_path=out_pdf,
        title=f"{spec.company_name} ({spec.fictional_ticker}) -- SEC Form 8-K/A (Final ASC 805 PPA & Synergies)",
        header_right=f"Filed Mar 26, {spec.base_fiscal_year + 1}",
        lines=lines,
        lines_per_page=46,
    )


def _render_hist_press_release_pdf(spec: TaskSpec, quarter: str, dt_str: str, frac: float, out_pdf: Path) -> None:
    """Realistic historical FY2025 quarterly earnings press release (pre-divestiture context)."""
    ccy = spec.currency
    h0 = spec.historical[-1]
    q_rev = _r2(h0.revenue_gaap * frac)
    lines = [
        f"{spec.company_name.upper()} REPORTS {quarter} {spec.base_fiscal_year} FINANCIAL RESULTS",
        f"Press Release (Exhibit 99.1) | Dated: {dt_str} | Currency: {ccy} Millions",
        "=" * 92,
        "",
        f"NEW YORK -- {spec.company_name} ({spec.fictional_ticker}) today announced unaudited financial results for",
        f"{quarter} {spec.base_fiscal_year}. Total reported GAAP revenue (prior to completion of the Q4 legacy hardware",
        f"divestiture) was {q_rev:,.2f} {ccy}M. Management noted ongoing operational execution across core",
        "enterprise platforms and continued evaluation of strategic portfolio optimization.",
        "",
        f"NOTE TO INVESTORS: This press release reflects historical {quarter} {spec.base_fiscal_year} pre-divestiture and",
        "pre-acquisition results superseded by audited FY2025 Form 10-K, Form 10-K/A, Form 8-K, and 2026 10-Q filings.",
    ]
    write_text_pdf(
        out_path=out_pdf,
        title=f"{spec.company_name} ({spec.fictional_ticker}) -- {quarter} {spec.base_fiscal_year} Press Release",
        header_right=f"Dated {dt_str}",
        lines=lines,
    )


def render_raw_data_files(spec: TaskSpec, data_dir: Path) -> None:
    data_dir.mkdir(parents=True, exist_ok=True)
    ccy = spec.currency
    n = spec.forecast_years
    fy_labels = [f"FY{spec.base_fiscal_year + 1 + i}E" for i in range(n)]
    rev = spec.guidance_revision
    q1 = spec.q1_actuals
    acq = spec.acquisition
    interim_prefix = "Q1" if q1.elapsed_fraction == 0.25 else "H1"

    # 1-15. Primary SEC Filings, Amendments 10-K/A & 8-K/A, Exhibits 2.1/10.1/10.2, Comp Book PDF, Transcripts & Historical Context
    _render_10k_pdf(spec, data_dir / f"FY{spec.base_fiscal_year}_Form_10K.pdf")
    _render_10ka_amendment_pdf(spec, data_dir / f"FY{spec.base_fiscal_year}_Form_10KA_Amendment.pdf")
    _render_10q_pdf(spec, data_dir / f"{interim_prefix}_{spec.base_fiscal_year + 1}_Form_10Q.pdf")
    _render_form_8k_pdf(spec, data_dir / "Form_8K_Acquisition_and_Capital.pdf")
    _render_form_8ka_amendment_pdf(spec, data_dir / "Form_8KA_PPA_and_Subseq_Amendment.pdf")
    _render_exhibit_2_1_ppa_appraisal_pdf(spec, data_dir / "Exhibit_2_1_TargetCo_PPA_Appraisal.pdf")
    _render_exhibit_10_1_credit_agreement_pdf(spec, data_dir / "Exhibit_10_1_Credit_Agreement_Extract.pdf")
    _render_exhibit_10_2_capped_call_pdf(spec, data_dir / "Exhibit_10_2_Capped_Call_Confirmation.pdf")
    _render_def14a_proxy_pdf(spec, data_dir / f"FY{spec.base_fiscal_year + 1}_DEF14A_Proxy_Statement.pdf")
    _render_capiq_peer_book_pdf(spec, data_dir / "CapitalIQ_Peer_Comp_Book.pdf")
    _render_investor_day_guidance(spec, data_dir / f"Q4_{spec.base_fiscal_year}_Investor_Day_Guidance.txt")
    _render_q1_earnings_call_update(spec, data_dir / f"{interim_prefix}_{spec.base_fiscal_year + 1}_Earnings_Call_Update.txt")
    _render_stale_broker_note_pdf(spec, data_dir / f"SellSide_Broker_Initiation_Jan{spec.base_fiscal_year + 1}.pdf")
    _render_hist_press_release_pdf(spec, "Q1", f"May 6, {spec.base_fiscal_year}", 0.214, data_dir / f"Q1_{spec.base_fiscal_year}_Earnings_Press_Release.pdf")
    _render_hist_press_release_pdf(spec, "Q2", f"August 5, {spec.base_fiscal_year}", 0.239, data_dir / f"Q2_{spec.base_fiscal_year}_Earnings_Press_Release.pdf")
    _render_hist_press_release_pdf(spec, "Q3", f"November 4, {spec.base_fiscal_year}", 0.258, data_dir / f"Q3_{spec.base_fiscal_year}_Earnings_Press_Release.pdf")

    # 16. Unlabelled Raw GL Trial Balance (Original pre-10-K/A ERP close)
    _render_raw_gl_trial_balance(spec, data_dir / "Raw_GL_Trial_Balance.csv")

    # 17. Raw Granular FY2025 Operating Ledger (~420 rows incl. VOIDED, INTERCOMPANY, DIVESTED, FREE_PILOT noise)
    ledger_rows = generate_raw_operating_ledger(spec)
    with (data_dir / "raw_operating_ledger.csv").open("w", newline="") as f:
        cols = [
            "Record_ID", "Segment", "Driver_Type", "Period", "Region", "SKU_or_Cohort",
            "Status", "Local_Currency", "Primary_Volume_or_Customers_or_Cap",
            "Utilized_Units_M", "Local_Revenue_or_ARR_M",
        ]
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        for row in ledger_rows:
            w.writerow(row)

    # 18-19. Raw Weekly Peer Prices + Noisy Corporate Actions (Note: Forecast driver schedules live in Investor Day & Form 8-K/8-K/A!)
    panel = generate_peer_price_panel(spec)
    with (data_dir / "peer_weekly_prices.csv").open("w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["Date", "MKT_IDX"] + [p.ticker for p in spec.peers])
        for idx_w, dt_str in enumerate(panel["dates"]):
            w.writerow([dt_str, f"{panel['mkt_prices'][idx_w]:.2f}"] + [f"{panel['raw_prices'][p.ticker][idx_w]:.2f}" for p in spec.peers])

    with (data_dir / "corporate_actions.csv").open("w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["ticker", "company_name", "effective_date", "action_type", "split_factor", "details"])
        w.writeheader()
        for ca in panel["corp_actions"]:
            w.writerow(ca)

    # 17a. Historical US Treasury Yield Curve (10 business days ending on Valuation Date)
    ust_rows = generate_treasury_curve_history(spec)
    with (data_dir / "treasury_yield_curve.csv").open("w", newline="") as f:
        ust_cols = list(ust_rows[0].keys())
        w = csv.DictWriter(f, fieldnames=ust_cols)
        w.writeheader()
        for r in ust_rows:
            w.writerow(r)

    # 17b. FINRA TRACE Secondary Bond Trade Log (dirty prices + accrued interest + odd-lots + cancelled prints!)
    trace_rows = generate_trace_bond_trades(spec)
    with (data_dir / "trace_bond_trades.csv").open("w", newline="") as f:
        t_cols = list(trace_rows[0].keys())
        w = csv.DictWriter(f, fieldnames=t_cols)
        w.writeheader()
        for r in trace_rows:
            w.writerow(r)


def render_instruction_md(spec: TaskSpec) -> str:
    """Render concise institutional MD-to-Associate assignment (ZERO footnote checklist; ZERO Excel function hints)."""
    n = spec.forecast_years
    ccy = spec.currency
    first_cl = forecast_col_letter(0)
    last_cl = forecast_col_letter(n - 1)
    fy_cols = ", ".join(f"`{forecast_col_letter(i)}` = `FY{spec.base_fiscal_year + 1 + i}E`" for i in range(n))
    final_px_ccy = "USD" if spec.report_share_price_in_usd else ccy
    sens_w_str = ", ".join(f"{d:+.2%}" for d in spec.sens_wacc_deltas)
    sens_g_str = ", ".join(f"{d:+.2%}" for d in spec.sens_tgr_deltas)
    interim_prefix = "Q1" if spec.q1_actuals.elapsed_fraction == 0.25 else "H1"
    seg0_type = spec.segments[0].driver_type
    seg0_shock_def = (
        "multiplies Segment 1's annual new customer additions by `(1 + B8)`"
        if seg0_type == "customer_arpu"
        else "adds directly to Segment 1's annual volume/capacity growth rate (`g + B8`)"
    )

    tv_policy = (
        "McKinsey Value-Driver Formula using normalized Year N+1 NOPLAT (at the domestic blended statutory tax rate) and disclosed steady-state RONIC"
        if spec.use_mckinsey_value_driver_tv
        else "Standard Gordon Growth Formula based on Full-Year Terminal UFCF"
    )
    pgm_tv_disc_policy = (
        "mid-year convention (same compound discount factor as final-year mid-year cash flow)"
        if (spec.mid_year_convention and spec.pgm_tv_midyear_discount)
        else "end-of-period convention (full cumulative end-of-year discount factor through Year N)"
    )

    return rf"""# Investment Committee Assignment: Integrated 3-Statement, M&A PPA & Institutional DCF Valuation — {spec.company_name} ({spec.fictional_ticker})

## Mandate
Build a complete, auditable, **100% formula-driven** Integrated 3-Statement and Discounted Cash Flow (DCF) valuation workbook from a **blank spreadsheet** for **{spec.company_name}** (`{spec.fictional_ticker}`, Sector: *{spec.sector}*) as of Valuation Date **`{spec.valuation_date}`**, and save the deliverable to:

```text
/workspace/output.xlsx
```

No starter template or formula skeleton is provided. Design your supporting tabs freely, subject to:
1. **Offline Corporate Dataroom**: Work strictly offline using the corporate dataroom located in `/workspace/data/` (SEC filings, amendments, credit/acquisition/equity exhibits, proxy statements, transcripts, peer comp book, and raw market/GL/operational exports).
2. **Required Summary Tabs**: Include **`{SUMMARY_SHEET}`** and **`{THREE_STMT_SHEET}`** strictly conforming to the Output Contract below.
3. **Model Integrity**:
   - Every computed cell on `{SUMMARY_SHEET}` and `{THREE_STMT_SHEET}` must be a live, LibreOffice-compatible Excel formula (`=...`; avoid `{chr(123)}=TABLE(...){chr(125)}` data tables and circular references).
   - Zero spreadsheet error values (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`) anywhere in the workbook.
   - `B4:B8` on `{SUMMARY_SHEET}` must serve as Single Source of Truth inputs dynamically driving WACC, SubCo WACC (if applicable), Segment 1 operating growth, UFCF, EV, Equity Value, Share Price, Sensitivity Matrix, and the balanced 3-Statement financial model — including under severe downside operating stress shocks.
   - The Integrated Balance Sheet on `{THREE_STMT_SHEET}` must balance (`Total Assets - Total Liab & Equity = 0.00`) in every forecast year, both at baseline and under operating stress shocks.

---

## Standard Conventions & Policy Tie-Breakers
Apply institutional buy-side valuation and US GAAP / IRS tax accounting standards across all dataroom documents. **Hierarchy of Sources**: latest primary SEC filings, amendments, exhibits, and management call updates govern over earlier decks, press releases, or third-party sell-side reports. Where legitimate institutional conventions diverge, apply these explicit tie-breakers:
1. **Discounting & Terminal Value**: Use the Valuation-Date 10-Year US Treasury benchmark yield as $R_f$ and compound period-by-period discounting under the **{'Mid-Year Convention' if spec.mid_year_convention else 'End-of-Year Convention'}** (remaining Year 1 stub span $s = {spec.stub_fraction:.4f}$). For PGM Terminal Value, apply the **{tv_policy}**, discounted via the **{pgm_tv_disc_policy}** (apply the same mid-year vs. end-of-period TV discounting convention consistently to any standalone subsidiary DCF). For Exit Multiple TV, apply Terminal EBITDA $\times$ Exit Multiple discounted at end-of-period Year {n}. Report Implied Gordon TGR in `C43` from Exit TV, Terminal WACC, and Full-Year Terminal UFCF.
2. **Peer Beta, Sovereign CRP & Cost of Debt ($K_d$)**: Estimate each peer's levered beta via OLS regression of 3-year corporate-action-adjusted weekly simple returns against `MKT_IDX`, apply the Bloomberg Blume adjustment, unlever active comparable peers via the **tax-adjusted Hamada / Modigliani-Miller debt-beta convention** (incorporating $(1-t)$ tax shields on debt beta, applied symmetrically when re-levering equity beta) and adjust for **unrestricted** non-operating cash to a **Damodaran pure-play operating asset beta**, aggregating via the **median**. Where foreign subsidiary sovereign risk parameters are disclosed, incorporate Damodaran relative-volatility Sovereign Country Risk Premiums (100% in standalone SubCo $K_e$, revenue-weighted by FY0 foreign subsidiary share of Parent continuing revenue in Consolidated $K_e$). For WACC Pre-Tax Cost of Debt ($K_d$), weight all Valuation-Date pro forma debt obligations (prior to potential conversion, including ASC 842 Finance Leases and capitalized debt-equivalent Operating Leases where disclosed) by **Valuation-Date market value** (traded clean market value for fixed/convertible/PIK notes; par for floating term loans; PV for Finance and capitalized Operating Leases) using each instrument's Valuation-Date market **Yield to Worst (YTW)** (semi-annual bond-equivalent basis from settled institutional block TRACE trades $\ge \$100\text{{K}}$ par on the Valuation Date reflecting optional call schedules where applicable; Valuation-Date SOFR + pro forma leverage grid spread for floating term debt; respective IBRs for Finance and capitalized Operating Leases).
3. **Accounting Basis, Tax Law & 3-Statement Anchor**: Normalize financials consistently across **both `{SUMMARY_SHEET}` and `{THREE_STMT_SHEET}`** onto a **FIFO inventory basis** (where LIFO reserves exist), a **debt-equivalent capitalized operating lease basis** (Damodaran/McKinsey steady-state convention where long-term operating leases are disclosed), and a **Damodaran straight-line capitalized R&D basis** (where a multi-year commercial useful life $L$ is disclosed). Follow US GAAP and US IRC statutory rules disclosed across the filings for cash income taxes and deferred tax assets/liabilities; for levered 3-Statement IRC §163(j) calculations, treat Finance Lease interest as business interest and capitalized Operating Lease rent as deductible operating rent in domestic ATI. Anchor `{THREE_STMT_SHEET}` (`FY{spec.base_fiscal_year + 1}E`–`FY{spec.base_fiscal_year + n}E`) on the **January 1, {spec.base_fiscal_year + 1} Pro Forma Post-Acquisition Opening Balance Sheet** (excluding mid-Q1 Form 8-K Item 8.01 secondary buybacks and voluntary TLB redemptions from FY{spec.base_fiscal_year + 1}E CFF). Use **beginning-of-period** balances for contractual interest, commitment fees, covenant tests, and interest income (non-circular); assume non-TLB bullet maturities refinance at par on identical terms. Use **Valuation-Date ({spec.valuation_date}) Pro Forma** capitalization and liquidity for the EV-to-Equity bridge (debt at principal face value per institutional IB convention; non-operating bridge assets and claims at economic fair value per footnote disclosures, translated at Valuation-Date Spot FX where foreign-currency balances are disclosed).
4. **Operating, FX & Equity Conventions**: Compute customer-ARPU segment revenues from average (beginning + ending) annual customers times annual ARPU; translate foreign-currency segment revenues into `{ccy}` via disclosed forward FX curves. Treat SBC as a real operating expense (retained inside EBITDA and UFCF; added back in CFO and credited to Common Stock & APIC). Apply Treasury Stock Method / If-Converted dilution reflecting the US federal tax deductibility distinctions disclosed in DEF 14A (IRC §83(h) vs. §1032).
5. **Final Share Price Currency**: Report Row 51 Share Price in reporting currency (`{ccy}`) and Row 52 Share Price in **`{final_px_ccy}`**.

---

## Output Contract 1: `{SUMMARY_SHEET}` Cell Map
All monetary amounts in **`{ccy}` millions**, shares in **millions**, percentages as **decimals**, multiples as plain numbers, Row 52 Share Price in **`{final_px_ccy}`/share**.

### Section 1: Single-Source-of-Truth Inputs (Plain Numbers)
- `{INPUT_CELLS['risk_free_rate']}`: Risk-Free Rate ($R_f$, 10Y US Treasury)
- `{INPUT_CELLS['equity_risk_premium']}`: Equity Risk Premium ($\text{{ERP}}$)
- `{INPUT_CELLS['terminal_growth_rate']}`: Terminal Growth Rate ($g$)
- `{INPUT_CELLS['exit_ebitda_multiple']}`: Exit EV/EBITDA Multiple
- `{INPUT_CELLS['seg0_growth_shock']}`: Segment 1 Annual Growth Shock (default `0.0000`; {seg0_shock_def}, flowing dynamically into DCF and 3-Statement tabs)

### Section 2: Tax & Terminal WACC Summary (Formulas)
- `{WACC_CELLS['blended_tax_rate']}`: Domestic Blended Statutory Tax Rate
- `{WACC_CELLS['median_unlevered_beta']}`: Peer Median Unlevered Beta
- `{WACC_CELLS['terminal_relevered_beta']}`: Terminal-Year Re-levered Equity Beta
- `{WACC_CELLS['terminal_cost_of_equity']}`: Terminal-Year Cost of Equity ($K_e$)
- `{WACC_CELLS['pretax_cost_of_debt']}`: Pre-Tax Cost of Debt (Pro Forma YTM $K_d$)
- `{WACC_CELLS['aftertax_cost_of_debt']}`: After-Tax Cost of Debt
- `{WACC_CELLS['terminal_wacc']}`: Terminal-Year WACC

### Section 3: Annual DCF Forecast Summary (Columns `{first_cl}:{last_cl}`, Header Row `{FORECAST_HEADER_ROW}`: {fy_cols})
| Row | Metric (`{first_cl}:{last_cl}`, Formulas) |
| :---: | :--- |
| `{FORECAST_ROWS['revenue']}` | Consolidated Continuing Revenue (Parent + TargetCo) |
| `{FORECAST_ROWS['gross_profit']}` | Consolidated Gross Profit |
| `{FORECAST_ROWS['ebitda']}` | Consolidated EBITDA |
| `{FORECAST_ROWS['total_da']}` | Total Consolidated Book D&A (incl. PPA Step-Ups) |
| `{FORECAST_ROWS['ebit']}` | Consolidated Book EBIT |
| `{FORECAST_ROWS['nol_used']}` | Total Domestic Unlevered NOL Utilized |
| `{FORECAST_ROWS['cash_taxes']}` | Total Unlevered Cash Income Taxes (Domestic + Foreign) |
| `{FORECAST_ROWS['nopat']}` | Consolidated NOPAT |
| `{FORECAST_ROWS['capex']}` | Total Consolidated CapEx & Capitalized Reinvestment (PP&E + Expansion + TargetCo + Cap. R&D + Lease Repl.) |
| `{FORECAST_ROWS['delta_nwc']}` | Change in Operating NWC ($\Delta\text{{NWC}}$) |
| `{FORECAST_ROWS['ufcf_full_year']}` | Full-Year Consolidated UFCF |
| `{FORECAST_ROWS['ufcf_discounted_basis']}` | Discounted-Basis UFCF (Post-Interim Stub Year 1) |
| `{FORECAST_ROWS['annual_wacc']}` | Annual WACC |
| `{FORECAST_ROWS['discount_periods']}` | Elapsed Discount Period (Years from Valuation Date) |
| `{FORECAST_ROWS['discount_factors']}` | Compound Discount Factor |
| `{FORECAST_ROWS['pv_ufcf']}` | Present Value of UFCF |

### Section 4: Dual Valuation & Pro Forma EV-to-Equity Bridge (`B` = PGM/Value-Driver, `C` = Exit Multiple, Formulas)
| Row | Metric | Col B (PGM) | Col C (Exit) |
| :---: | :--- | :---: | :---: |
| `39` | Sum of PV of Explicit UFCF | `B39` | `C39` |
| `40` | Terminal Value (Undiscounted) | `B40` | `C40` |
| `41` | Present Value of Terminal Value | `B41` | `C41` |
| `42` | Enterprise Value (EV) | `B42` | `C42` |
| `43` | Implied Exit Multiple (`B43`) / Implied Gordon TGR (`C43`) | `B43` | `C43` |
| `44` | Plus: Pro Forma Excess Cash & ST Investments (Economic After-Tax Basis) | `B44` | `C44` |
| `45` | Plus: Equity-Method Associates (Economic Fair Value) | `B45` | `C45` |
| `46` | Less: Pro Forma Debt in Bridge (Post If-Converted, positive magnitude) | `B46` | `C46` |
| `47` | Less: Non-Controlling Interest (NCI, positive magnitude) | `B47` | `C47` |
| `48` | Less: Finance & Capitalized Operating Leases + Preferred (Post Conv) + After-Tax Pension (positive magnitude) | `B48` | `C48` |
| `49` | Implied Equity Value | `B49` | `C49` |
| `50` | Fully Diluted Shares (Millions) | `B50` | `C50` |
| `51` | Implied Share Price ({ccy}/share) | `B51` | `C51` |
| `52` | Implied Share Price (Final: {final_px_ccy}/share) | `B52` | `C52` |

### Section 5: 5×5 Sensitivity Matrix — PGM Enterprise Value (Formulas)
- TGR header row `{SENS_TGR_HEADER_ROW}`: `{get_column_letter(SENS_MATRIX_START_COL)}{SENS_TGR_HEADER_ROW}:{get_column_letter(SENS_MATRIX_START_COL + 4)}{SENS_TGR_HEADER_ROW}` (`B6` + `{sens_g_str}`)
- Terminal WACC column `B`: `B{SENS_WACC_START_ROW}:B{SENS_WACC_START_ROW + 4}` (`B16` + `{sens_w_str}`, parallel shifts to annual WACC curve)
- Matrix `{get_column_letter(SENS_MATRIX_START_COL)}{SENS_WACC_START_ROW}:{get_column_letter(SENS_MATRIX_START_COL + 4)}{SENS_WACC_START_ROW + 4}`: PGM Enterprise Value at each `(WACC_shift, TGR)` pair.

---

## Output Contract 2: `{THREE_STMT_SHEET}` Cell Map
Annual integrated forecast (`{first_cl}:{last_cl}`, Header Row `{TS_HEADER_ROW}`: {fy_cols}, all in **`{ccy}` millions**, live formulas):

| Row | Metric (`{first_cl}:{last_cl}`, Formulas) |
| :---: | :--- |
| `{TS_ROWS['ebit']}` | Consolidated EBIT |
| `{TS_ROWS['cash_interest_expense']}` | Cash Interest Expense |
| `{TS_ROWS['pik_interest_expense']}` | Non-Cash PIK Interest Expense |
| `{TS_ROWS['noncash_debt_cost_amort']}` | Non-Cash Debt Issuance Cost Amortization |
| `{TS_ROWS['interest_income']}` | Interest Income |
| `{TS_ROWS['ebt']}` | Earnings Before Taxes (EBT) |
| `{TS_ROWS['levered_cash_taxes']}` | Levered Cash Income Taxes (Domestic + Foreign) |
| `{TS_ROWS['deferred_tax_expense']}` | Deferred Tax Expense (ASC 740 DTA + DTL Roll-Forward) |
| `{TS_ROWS['net_income']}` | Net Income |
| `{TS_ROWS['cfo']}` | Cash Flow from Operations (CFO) |
| `{TS_ROWS['cfi']}` | Cash Flow from Investing (CFI) |
| `{TS_ROWS['cff']}` | Cash Flow from Financing (CFF) |
| `{TS_ROWS['net_change_in_cash']}` | Net Change in Cash |
| `{TS_ROWS['ending_cash']}` | Ending Unrestricted Cash |
| `{TS_ROWS['ending_net_ppe']}` | Ending Net PP&E (incl. TargetCo & PPA Step-Up) |
| `{TS_ROWS['ending_intangibles']}` | Ending Finite-Lived Intangibles (incl. PPA Step-Up & Capitalized R&D Research Asset) |
| `{TS_ROWS['ending_goodwill']}` | Ending Goodwill (incl. Acquisition PPA Goodwill) |
| `{TS_ROWS['ending_dta']}` | Ending Deferred Tax Assets (Total ASC 740 DTA) |
| `{TS_ROWS['total_assets']}` | Total Assets |
| `{TS_ROWS['ending_revolver']}` | Ending Revolving Credit Facility |
| `{TS_ROWS['ending_debt_carrying']}` | Ending Total Debt (Carrying Value, incl. Accreted PIK) |
| `{TS_ROWS['ending_dtl']}` | Ending Deferred Tax Liabilities (Total ASC 740 DTL) |
| `{TS_ROWS['total_liabilities']}` | Total Liabilities |
| `{TS_ROWS['ending_common_apic']}` | Ending Common Stock & APIC |
| `{TS_ROWS['ending_retained_earnings']}` | Ending Retained Earnings |
| `{TS_ROWS['total_equity']}` | Total Stockholders' Equity |
| `{TS_ROWS['total_liab_and_equity']}` | Total Liabilities & Stockholders' Equity |
| `{TS_ROWS['balance_check']}` | Balance Sheet Check (`Total Assets - Total Liab & Equity`, must equal `0.00`) |
"""
