# Investment Committee Assignment: Integrated 3-Statement, M&A PPA & Institutional DCF Valuation — Cinder Analytical Bio Corp. (CINP)

## Mandate
Build a complete, auditable, **100% formula-driven** Integrated 3-Statement and Discounted Cash Flow (DCF) valuation workbook from a **blank spreadsheet** for **Cinder Analytical Bio Corp.** (`CINP`, Sector: *Precision Diagnostics*) as of Valuation Date **`2026-03-31`**, and save the deliverable to:

```text
/workspace/output.xlsx
```

No starter template or formula skeleton is provided. Design your supporting tabs freely, subject to:
1. **Offline Corporate Dataroom**: Work strictly offline using the corporate dataroom located in `/workspace/data/` (SEC filings, amendments, credit/acquisition/equity exhibits, proxy statements, transcripts, peer comp book, and raw market/GL/operational exports).
2. **Required Summary Tabs**: Include **`Valuation_Summary`** and **`Three_Statement_Summary`** strictly conforming to the Output Contract below.
3. **Model Integrity**:
   - Every computed cell on `Valuation_Summary` and `Three_Statement_Summary` must be a live, LibreOffice-compatible Excel formula (`=...`; avoid `{=TABLE(...)}` data tables and circular references).
   - Zero spreadsheet error values (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`) anywhere in the workbook.
   - `B4:B8` on `Valuation_Summary` must serve as Single Source of Truth inputs dynamically driving WACC, SubCo WACC (if applicable), Segment 1 operating growth, UFCF, EV, Equity Value, Share Price, Sensitivity Matrix, and the balanced 3-Statement financial model — including under severe downside operating stress shocks.
   - The Integrated Balance Sheet on `Three_Statement_Summary` must balance (`Total Assets - Total Liab & Equity = 0.00`) in every forecast year, both at baseline and under operating stress shocks.

---

## Standard Conventions & Policy Tie-Breakers
Apply institutional buy-side valuation and US GAAP / IRS tax accounting standards across all dataroom documents. **Hierarchy of Sources**: latest primary SEC filings, amendments, exhibits, and management call updates govern over earlier decks, press releases, or third-party sell-side reports. Where legitimate institutional conventions diverge, apply these explicit tie-breakers:
1. **Discounting & Terminal Value**: Use the Valuation-Date 10-Year US Treasury benchmark yield as $R_f$ and compound period-by-period discounting under the **Mid-Year Convention** (remaining Year 1 stub span $s = 0.7500$). For PGM Terminal Value, apply the **McKinsey Value-Driver Formula using normalized Year N+1 NOPLAT (at the domestic blended statutory tax rate) and disclosed steady-state RONIC**, discounted via the **mid-year convention (same compound discount factor as final-year mid-year cash flow)** (apply the same mid-year vs. end-of-period TV discounting convention consistently to any standalone subsidiary DCF). For Exit Multiple TV, apply Terminal EBITDA $\times$ Exit Multiple discounted at end-of-period Year 7. Report Implied Gordon TGR in `C43` from Exit TV, Terminal WACC, and Full-Year Terminal UFCF.
2. **Peer Beta, Sovereign CRP & Cost of Debt ($K_d$)**: Estimate each peer's levered beta via OLS regression of 3-year corporate-action-adjusted weekly simple returns against `MKT_IDX`, apply the Bloomberg Blume adjustment, unlever active comparable peers via the **tax-adjusted Hamada / Modigliani-Miller debt-beta convention** (incorporating $(1-t)$ tax shields on debt beta, applied symmetrically when re-levering equity beta) and adjust for **unrestricted** non-operating cash to a **Damodaran pure-play operating asset beta**, aggregating via the **median**. Where foreign subsidiary sovereign risk parameters are disclosed, incorporate Damodaran relative-volatility Sovereign Country Risk Premiums (100% in standalone SubCo $K_e$, revenue-weighted by FY0 foreign subsidiary share of Parent continuing revenue in Consolidated $K_e$). For WACC Pre-Tax Cost of Debt ($K_d$), weight all Valuation-Date pro forma debt obligations (prior to potential conversion, including ASC 842 Finance Leases and capitalized debt-equivalent Operating Leases where disclosed) by **Valuation-Date market value** (traded clean market value for fixed/convertible/PIK notes; par for floating term loans; PV for Finance and capitalized Operating Leases) using each instrument's Valuation-Date market **Yield to Worst (YTW)** (semi-annual bond-equivalent basis from settled institutional block TRACE trades $\ge \$100\text{K}$ par on the Valuation Date reflecting optional call schedules where applicable; Valuation-Date SOFR + pro forma leverage grid spread for floating term debt; respective IBRs for Finance and capitalized Operating Leases).
3. **Accounting Basis, Tax Law & 3-Statement Anchor**: Normalize financials consistently across **both `Valuation_Summary` and `Three_Statement_Summary`** onto a **FIFO inventory basis** (where LIFO reserves exist), a **debt-equivalent capitalized operating lease basis** (Damodaran/McKinsey steady-state convention where long-term operating leases are disclosed), and a **Damodaran straight-line capitalized R&D basis** (where a multi-year commercial useful life $L$ is disclosed). Follow US GAAP and US IRC statutory rules disclosed across the filings for cash income taxes and deferred tax assets/liabilities; for levered 3-Statement IRC §163(j) calculations, treat Finance Lease interest as business interest and capitalized Operating Lease rent as deductible operating rent in domestic ATI. Anchor `Three_Statement_Summary` (`FY2026E`–`FY2032E`) on the **January 1, 2026 Pro Forma Post-Acquisition Opening Balance Sheet** (excluding mid-Q1 Form 8-K Item 8.01 secondary buybacks and voluntary TLB redemptions from FY2026E CFF). Use **beginning-of-period** balances for contractual interest, commitment fees, covenant tests, and interest income (non-circular); assume non-TLB bullet maturities refinance at par on identical terms. Use **Valuation-Date (2026-03-31) Pro Forma** capitalization and liquidity for the EV-to-Equity bridge (debt at principal face value per institutional IB convention; non-operating bridge assets and claims at economic fair value per footnote disclosures, translated at Valuation-Date Spot FX where foreign-currency balances are disclosed).
4. **Operating, FX & Equity Conventions**: Compute customer-ARPU segment revenues from average (beginning + ending) annual customers times annual ARPU; translate foreign-currency segment revenues into `USD` via disclosed forward FX curves. Treat SBC as a real operating expense (retained inside EBITDA and UFCF; added back in CFO and credited to Common Stock & APIC). Apply Treasury Stock Method / If-Converted dilution reflecting the US federal tax deductibility distinctions disclosed in DEF 14A (IRC §83(h) vs. §1032).
5. **Final Share Price Currency**: Report Row 51 Share Price in reporting currency (`USD`) and Row 52 Share Price in **`USD`**.

---

## Output Contract 1: `Valuation_Summary` Cell Map
All monetary amounts in **`USD` millions**, shares in **millions**, percentages as **decimals**, multiples as plain numbers, Row 52 Share Price in **`USD`/share**.

### Section 1: Single-Source-of-Truth Inputs (Plain Numbers)
- `B4`: Risk-Free Rate ($R_f$, 10Y US Treasury)
- `B5`: Equity Risk Premium ($\text{ERP}$)
- `B6`: Terminal Growth Rate ($g$)
- `B7`: Exit EV/EBITDA Multiple
- `B8`: Segment 1 Annual Growth Shock (default `0.0000`; adds directly to Segment 1's annual volume/capacity growth rate (`g + B8`), flowing dynamically into DCF and 3-Statement tabs)

### Section 2: Tax & Terminal WACC Summary (Formulas)
- `B10`: Domestic Blended Statutory Tax Rate
- `B11`: Peer Median Unlevered Beta
- `B12`: Terminal-Year Re-levered Equity Beta
- `B13`: Terminal-Year Cost of Equity ($K_e$)
- `B14`: Pre-Tax Cost of Debt (Pro Forma YTM $K_d$)
- `B15`: After-Tax Cost of Debt
- `B16`: Terminal-Year WACC

### Section 3: Annual DCF Forecast Summary (Columns `C:I`, Header Row `19`: `C` = `FY2026E`, `D` = `FY2027E`, `E` = `FY2028E`, `F` = `FY2029E`, `G` = `FY2030E`, `H` = `FY2031E`, `I` = `FY2032E`)
| Row | Metric (`C:I`, Formulas) |
| :---: | :--- |
| `20` | Consolidated Continuing Revenue (Parent + TargetCo) |
| `21` | Consolidated Gross Profit |
| `22` | Consolidated EBITDA |
| `23` | Total Consolidated Book D&A (incl. PPA Step-Ups) |
| `24` | Consolidated Book EBIT |
| `25` | Total Domestic Unlevered NOL Utilized |
| `26` | Total Unlevered Cash Income Taxes (Domestic + Foreign) |
| `27` | Consolidated NOPAT |
| `28` | Total Consolidated CapEx & Capitalized Reinvestment (PP&E + Expansion + TargetCo + Cap. R&D + Lease Repl.) |
| `29` | Change in Operating NWC ($\Delta\text{NWC}$) |
| `30` | Full-Year Consolidated UFCF |
| `31` | Discounted-Basis UFCF (Post-Interim Stub Year 1) |
| `32` | Annual WACC |
| `33` | Elapsed Discount Period (Years from Valuation Date) |
| `34` | Compound Discount Factor |
| `35` | Present Value of UFCF |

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
| `51` | Implied Share Price (USD/share) | `B51` | `C51` |
| `52` | Implied Share Price (Final: USD/share) | `B52` | `C52` |

### Section 5: 5×5 Sensitivity Matrix — PGM Enterprise Value (Formulas)
- TGR header row `55`: `C55:G55` (`B6` + `-0.50%, -0.25%, +0.00%, +0.25%, +0.50%`)
- Terminal WACC column `B`: `B56:B60` (`B16` + `-1.00%, -0.50%, +0.00%, +0.50%, +1.00%`, parallel shifts to annual WACC curve)
- Matrix `C56:G60`: PGM Enterprise Value at each `(WACC_shift, TGR)` pair.

---

## Output Contract 2: `Three_Statement_Summary` Cell Map
Annual integrated forecast (`C:I`, Header Row `4`: `C` = `FY2026E`, `D` = `FY2027E`, `E` = `FY2028E`, `F` = `FY2029E`, `G` = `FY2030E`, `H` = `FY2031E`, `I` = `FY2032E`, all in **`USD` millions**, live formulas):

| Row | Metric (`C:I`, Formulas) |
| :---: | :--- |
| `5` | Consolidated EBIT |
| `6` | Cash Interest Expense |
| `7` | Non-Cash PIK Interest Expense |
| `8` | Non-Cash Debt Issuance Cost Amortization |
| `9` | Interest Income |
| `10` | Earnings Before Taxes (EBT) |
| `11` | Levered Cash Income Taxes (Domestic + Foreign) |
| `12` | Deferred Tax Expense (ASC 740 DTA + DTL Roll-Forward) |
| `13` | Net Income |
| `15` | Cash Flow from Operations (CFO) |
| `16` | Cash Flow from Investing (CFI) |
| `17` | Cash Flow from Financing (CFF) |
| `18` | Net Change in Cash |
| `20` | Ending Unrestricted Cash |
| `21` | Ending Net PP&E (incl. TargetCo & PPA Step-Up) |
| `22` | Ending Finite-Lived Intangibles (incl. PPA Step-Up & Capitalized R&D Research Asset) |
| `23` | Ending Goodwill (incl. Acquisition PPA Goodwill) |
| `24` | Ending Deferred Tax Assets (Total ASC 740 DTA) |
| `25` | Total Assets |
| `27` | Ending Revolving Credit Facility |
| `28` | Ending Total Debt (Carrying Value, incl. Accreted PIK) |
| `29` | Ending Deferred Tax Liabilities (Total ASC 740 DTL) |
| `30` | Total Liabilities |
| `31` | Ending Common Stock & APIC |
| `32` | Ending Retained Earnings |
| `33` | Total Stockholders' Equity |
| `34` | Total Liabilities & Stockholders' Equity |
| `35` | Balance Sheet Check (`Total Assets - Total Liab & Equity`, must equal `0.00`) |
