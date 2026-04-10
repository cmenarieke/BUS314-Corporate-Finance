# Stage 3 – Technical Specification
## Caterpillar Inc. (CAT) Accounting Ratio Model

**Author:** Claudia Mena Rieke
**Course:** BUS 314 – Corporate Finance
**Date:** 2026-04-10
**LLM Used:** Claude Sonnet 4.6

---

## 1. Problem Statement

This specification documents the Excel ratio model built in Stage 2 for Caterpillar Inc. (NYSE: CAT), the world's largest manufacturer of construction and mining equipment. The analytical period is fiscal year 2023 (ended December 31, 2023), with fiscal year 2022 included as the prior-year baseline for average and start-of-year calculations.

The objective is to produce a complete, auditable ratio model that translates CAT's FY2023 10-K financials into six structured ratio categories — Performance, Profitability, Efficiency, Leverage, Liquidity, and DuPont — enabling management and analysts to assess operating performance, capital efficiency, and financial risk heading into fiscal year 2024.

---

## 2. Inputs (Known Variables)

All inputs are sourced from CAT's FY2023 Form 10-K (SEC EDGAR) via StockAnalysis.com. Values are in USD millions unless noted.

### Balance Sheet

| Item | FY 2023 | FY 2022 |
|------|--------:|--------:|
| Cash & Cash Equivalents | 6,978 | 7,004 |
| Trade Receivables (net) | 9,310 | 8,856 |
| Finance Receivables (CAT Financial) | 9,510 | 9,013 |
| Inventories | 16,565 | 16,270 |
| Total Current Assets | 46,949 | 43,785 |
| Net PP&E | 12,680 | 12,028 |
| Total Assets | 87,476 | 81,943 |
| Accounts Payable | 7,906 | 8,689 |
| Short-Term Debt & Current LTD | 4,643 | 5,957 |
| Total Current Liabilities | 34,728 | 31,531 |
| Long-Term Debt | 24,472 | 25,714 |
| Total Liabilities | 67,973 | 66,052 |
| Total Shareholders' Equity | 19,503 | 15,891 |

### Income Statement

| Item | FY 2023 |
|------|--------:|
| Sales & Revenues | 67,060 |
| Cost of Goods Sold | 42,767 |
| Gross Profit | 24,293 |
| SG&A & Other Operating Expenses | 11,327 |
| EBIT | 12,966 |
| Depreciation & Amortization | 2,144 |
| Interest Expense | 511 |
| Other Income (Net) | 595 |
| Pre-Tax Income | 13,050 |
| Income Tax Provision | 2,781 |
| Net Income | 10,335 |

### Cash Flow Statement

| Item | FY 2023 |
|------|--------:|
| Operating Cash Flow | 12,885 |
| Capital Expenditures | (3,092) |
| Free Cash Flow | 9,793 |

### Market & Analyst Inputs

| Item | Value | Source |
|------|------:|--------|
| Share Price (Dec 29, 2023) | $284.72 | Historical market data |
| Basic Shares Outstanding | 497M | CAT FY2023 10-K, cover page |
| Market Capitalization | $141,506M | Share Price × Shares |
| WACC | 7.70% | Damodaran (NYU Stern), Jan 2024 — Machinery sector |
| Effective Tax Rate | 21.31% | Income Tax / Pre-Tax Income, FY2023 actual |

---

## 3. Named Range Conventions

Named ranges are defined on the **Ratios** tab and follow a prefix convention by category. All balance sheet and income statement inputs are pulled via cross-sheet references (`='Balance Sheet'!`, `='Income Statement'!`) rather than hardcoded, preserving a single source of truth.

### Market Inputs
`MKT_share_price` · `MKT_shares_outstanding` · `MKT_market_cap` · `WACC` · `TAX_rate`

### Start-of-Year (FY2022 Balance Sheet)
`startYear_equity` · `startYear_inventory` · `startYear_receivables` · `startYear_assets_total` · `startYear_LTD` · `startYear_cap_total`

### Current-Year (FY2023)
`currentYear_NI` · `currentYear_revenue` · `currentYear_EBIT` · `currentYear_interest` · `currentYear_DA` · `currentYear_pretax` · `currentYear_COGS` · `currentYear_OCF` · `currentYear_daily_sales` · `currentYear_NOPAT` · `currentYear_cash` · `currentYear_receivables` · `currentYear_inventory` · `currentYear_assets_current` · `currentYear_liabilities_current` · `currentYear_NWC` · `currentYear_LTD` · `currentYear_assets_total` · `currentYear_liabilities_total` · `currentYear_equity` · `currentYear_cap_total`

### Averages & Derived
`avg_total_assets` · `avg_equity` · `avg_cap_total` · `avg_inventory` · `avg_receivables` · `LTD_plus_equity`

---

## 4. Assumptions & Constraints

- **NOPAT:** Computed as `currentYear_EBIT × (1 – TAX_rate)`. Uses the actual effective tax rate (21.31%), not a statutory rate.
- **Invested Capital (EVA):** Defined as `LTD_plus_equity` (Long-Term Debt + Equity, end-of-year). This avoids inflating the capital base with CAT Financial's operating assets, which function more like a bank than an industrial operation.
- **Receivables (Efficiency ratios):** Only Trade Receivables are used. Finance Receivables (~$9.5B) are excluded to prevent CAT Financial from distorting collection period calculations.
- **Average balances:** All average-based ratios use `(start-of-year + end-of-year) / 2`. Start-of-year equals end-of-FY2022.
- **Debt Burden > 1.0:** Pre-Tax Income ($13,050M) exceeds EBIT ($12,966M) because CAT Financial generates net interest income (~$595M) that more than offsets the $511M corporate interest expense. A Debt Burden above 1.0 is arithmetically correct in this context.
- **Market cap:** Calculated from basic (not diluted) shares outstanding per course convention for MVA and Market-to-Book.
- **WACC:** Industry-level estimate (Damodaran, Machinery, 105 firms). A firm-specific WACC using CAT's actual capital structure would be more precise but requires additional inputs not in scope for this stage.

---

## 5. Calculation Flow

### Derived Inputs
```
currentYear_daily_sales  = currentYear_revenue / 365
currentYear_NOPAT        = currentYear_EBIT × (1 – TAX_rate)
currentYear_NWC          = currentYear_assets_current – currentYear_liabilities_current
currentYear_cap_total    = currentYear_LTD + currentYear_equity
startYear_cap_total      = startYear_LTD + startYear_equity
MKT_market_cap           = MKT_share_price × MKT_shares_outstanding
avg_total_assets         = (startYear_assets_total + currentYear_assets_total) / 2
avg_equity               = (startYear_equity + currentYear_equity) / 2
avg_cap_total            = (startYear_cap_total + currentYear_cap_total) / 2
avg_inventory            = (startYear_inventory + currentYear_inventory) / 2
avg_receivables          = (startYear_receivables + currentYear_receivables) / 2
LTD_plus_equity          = currentYear_LTD + currentYear_equity
```

### Performance
```
MVA              = MKT_market_cap – currentYear_equity
Market_to_Book   = MKT_market_cap / currentYear_equity
EVA              = currentYear_NOPAT – (WACC × LTD_plus_equity)
```

### Profitability
```
ROA_start  = currentYear_NI / startYear_assets_total
ROA_avg    = currentYear_NI / avg_total_assets
ROC_start  = currentYear_NOPAT / startYear_cap_total
ROC_avg    = currentYear_NOPAT / avg_cap_total
ROE_start  = currentYear_NI / startYear_equity
ROE_avg    = currentYear_NI / avg_equity
```

### Efficiency
```
Asset_Turnover          = currentYear_revenue / avg_total_assets
Receivables_Turnover    = currentYear_revenue / avg_receivables
Avg_Collection_Period   = 365 / Receivables_Turnover
Inventory_Turnover      = currentYear_COGS / avg_inventory
Days_in_Inventory       = 365 / Inventory_Turnover
Net_Profit_Margin       = currentYear_NI / currentYear_revenue
Operating_Profit_Margin = currentYear_EBIT / currentYear_revenue
```

### Leverage
```
LT_Debt_Ratio   = currentYear_LTD / (currentYear_LTD + currentYear_equity)
Debt_Equity     = currentYear_LTD / currentYear_equity
Total_Debt_Ratio = currentYear_liabilities_total / currentYear_assets_total
TIE             = currentYear_EBIT / currentYear_interest
Cash_Coverage   = (currentYear_EBIT + currentYear_DA) / currentYear_interest
Debt_Burden     = currentYear_pretax / currentYear_EBIT
Leverage_Ratio  = avg_total_assets / avg_equity
```

### Liquidity
```
NWC_to_Assets  = currentYear_NWC / currentYear_assets_total
Current_Ratio  = currentYear_assets_current / currentYear_liabilities_current
Quick_Ratio    = (currentYear_assets_current – currentYear_inventory) / currentYear_liabilities_current
Cash_Ratio     = currentYear_cash / currentYear_liabilities_current
```

### DuPont Decompositions
```
DuPont_ROA     = Net_Profit_Margin × Asset_Turnover
DuPont_ROE_3F  = Net_Profit_Margin × Asset_Turnover × Leverage_Ratio
DuPont_ROE_5F  = (currentYear_NI / currentYear_pretax)
               × (currentYear_pretax / currentYear_EBIT)
               × (currentYear_EBIT / currentYear_revenue)
               × (currentYear_revenue / avg_total_assets)
               × (avg_total_assets / avg_equity)
```

**Reconciliation checks (all should equal 0):**
- `ROA_start – ROA_avg` → near zero (not identical; denominator differs)
- `DuPont_ROA – ROA_avg` → 0
- `DuPont_ROE_3F – ROE_avg` → 0
- `DuPont_ROE_5F – ROE_avg` → 0

---

## 6. Outputs

The model produces the following on the **Ratios** tab:

- **27 ratio values** across 6 categories, formatted as gray output cells
- **Named-range formula column** documenting each ratio's pseudocode for auditability
- **4 reconciliation checks** confirming internal consistency of DuPont decompositions
- **Notes tab** with full data source citations, methodology notes, and color-coding legend

---

## 7. Model Review

### What Worked
- All 6 ratio categories compute correctly with live cross-sheet references to the financial statement tabs.
- The named range framework is clean and consistent; 40+ ranges are defined and usable in Stage 4 AI prompts.
- DuPont reconciliation checks pass — 3-factor and 5-factor ROE both reconcile to direct ROE (average) within rounding tolerance.
- The Notes tab adequately documents the CAT Financial distortion and the Debt Burden > 1.0 anomaly, both of which require explanation in Stage 4.

### Issues Found and Fixed During Build
1. **`TOTAL ASSETS` key lookup mismatch** — Two references in the Ratios tab used `"  TOTAL ASSETS"` (with leading spaces) rather than `"TOTAL ASSETS"`, causing the start-of-year and current-year total asset cells to resolve as `N/A`. This silently broke ROA, Asset Turnover, DuPont, and all average-asset calculations. Fixed by correcting the lookup key.
2. **DuPont result rows not captured** — The row indices for "DuPont ROE (3-factor)" and "DuPont ROA (2-factor)" were never saved to variables before incrementing the row counter. The reasonableness checks consequently referenced wrong cells via fragile relative offsets (`row-4`, `row-13`). Fixed by saving `R_DP_ROE_3F`, `R_DP_ROA_2F`, and `R_DP_ROE_5F` immediately after each result row.
3. **`#NAME?` errors in Income Statement notes column** — Three documentation strings (`INC_tax / INC_pretax`, etc.) were prefixed with `=`, causing Excel to evaluate them as formulas rather than plain text. Fixed by removing the leading `=`.

### Improvements for Future Iterations
- Add `BAL_` and `INC_` prefix named ranges directly on the financial statement tabs to eliminate fragile cross-sheet string lookups.
- Include a second year of ratio data (FY2022) for trend analysis, which would strengthen Stage 4 recommendations.
- Isolate CAT Financial segment data to produce consolidated vs. industrial-only ratio sets, addressing the leverage and liquidity distortion noted in Assumptions.
- Add a peer comparison column (Deere & Co.) as suggested in the Stage 1 memo.

---

## 8. Limitations & Next Steps

**Key limitations:**
- **Single-period snapshot:** FY2023 ratios reflect a peak earnings year; without multi-year context, cyclicality risk is underweighted.
- **CAT Financial distortion:** The captive finance subsidiary inflates total assets (~$87B consolidated vs. ~$50B industrial), compressing ROA and asset turnover relative to pure-play peers. Ratios are calculated on a consolidated basis.
- **Industry WACC:** The 7.70% WACC is a sector average (Damodaran, 105 Machinery firms, Jan 2024), not a CAT-specific estimate. A bottom-up WACC using CAT's actual beta, capital structure, and credit spread would be more precise.
- **Stock price approximation:** The year-end 2023 closing price of $284.72 should be verified against a brokerage or Bloomberg terminal before finalizing MVA and Market-to-Book values.

**Next steps (Stage 4):**
The calculation flow in Section 5 is structured to feed directly into a Stage 4 AI prompt. The model review in Section 7 identifies the highest-priority analytical caveats — CAT Financial distortion and single-year snapshot risk — that should anchor the CFO-level interpretation and recommendations.

---

## References

Caterpillar Inc. (2024). *2023 Annual Report (Form 10-K)*. U.S. Securities and Exchange Commission EDGAR.

StockAnalysis.com. (2024). *Caterpillar Inc. (CAT) Financials*. https://stockanalysis.com/stocks/cat/financials/

Damodaran, A. (2024, January). *Cost of Capital by Sector (US)*. NYU Stern School of Business. https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/wacc.html
