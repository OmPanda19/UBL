# Change Log – reconstruction of the UBL equity research workbook

Original: `original/UBL_original_Sep2024.xlsx` (8 sheets, kept byte-for-byte). Rebuilt: `model/UBL_Equity_Research_Model_Sep2024.xlsx` (21 sheets). Information cutoff: 30 September 2024.

This log explains what changed and why, in the order you would rebuild it yourself. `build/build_model.py` regenerates the workbook from the verified inputs in `build/ubl_data.py`, so every step below can be reproduced.

---

## 1. Worksheet map

### 1.1 Original sheets and what happened to them

| Original sheet | Status | Replaced by | Reason |
|---|---|---|---|
| `COVER` | Rebuilt | `Cover` | Title, rating, PT, price, scenario, check status, hyperlinked navigation, colour legend, disclaimer |
| `Assumptions` (GDP and CPI tables) | Removed | `Drivers`, `Assumptions_Research` | USD nominal GDP growth is not a defensible proxy for INR beer revenue; replaced by volume × realisation drivers and a documented register |
| `Scenarios` | Rebuilt | `Drivers` (bear/base/bull rows), `Scenarios` | Scenarios now change every material driver consistently, not just sales growth and cost inflation |
| `Ke` | Rebuilt | `WACC` | Beta regression kept but re-estimated (60 monthly returns vs Nifty 50); unsourced 17.6% market return replaced by a sourced ERP; market-value weights |
| `FSs` | Rebuilt | `Hist_Data` | Mixed standalone/consolidated data replaced with consolidated FY19–FY24 from five annual reports; reconciles to printed totals |
| `Model` | Split and rebuilt | `IS`, `BS`, `CF`, `Rev_Cost`, `WC`, `Capex_DA`, `Debt_Tax_Equity` | Original projections were not integrated and did not balance |
| `DCF` | Rebuilt | `DCF` | FCFF sign errors fixed, FCFE leg removed, value-driver terminal value, full EV-to-equity bridge, reverse DCF |
| `RELATIVE` | Rebuilt | `Comps` | Trailing reported multiples, UBL excluded from its own average, peer inclusion rationale, global brewer reference, UBL's own P/E history |

### 1.2 New sheets

| Sheet | Purpose |
|---|---|
| `Summary` | Rating, price target, valuation summary with weights, football-field chart, key financials FY22A–FY29E, investment view and risks |
| `Assumptions_Research` | Register of 19 material assumptions: history, forecast, bear/base/bull, rationale, guidance, industry evidence, sources, dates, judgement, valuation impact |
| `Sensitivity` | Seven grids: WACC × g, g × RONIC, sales growth × EBITDA margin, volume × realisation, capex × margin, exit multiple × WACC, P/E and EV/EBITDA multiples × earnings basis |
| `Engine` | Re-computes FCFF and value for each sensitivity cell and each scenario, so the grids are real formulas (no Excel data tables or macros) |
| `Hist_Analysis` | Growth, margins, ROE/ROCE/ROIC, working-capital days, cash conversion, capital allocation, leverage, industry data table, four charts |
| `Sources` | 21 sources with publisher, date, period, URL, extracted information, sheets supported, access status; plus how conflicting evidence was resolved |
| `Checks` | 59 PASS/FAIL checks and a master check shown on the Cover |

### 1.3 Final sheet order

Cover → Summary → Drivers → Assumptions_Research → IS → BS → CF → Rev_Cost → WC → Capex_DA → Debt_Tax_Equity → WACC → DCF → Comps → Sensitivity → Scenarios → Engine → Hist_Analysis → Hist_Data → Sources → Checks

## 2. Structural changes

1. **One time axis on every statement and schedule.** Columns E:J are FY19A–FY24A, K:T are FY25E–FY34E. A heavy vertical line separates actuals from estimates; header colours differ (blue = actual, navy = estimate).
2. **Units.** `Hist_Data` stays in Rs lakh exactly as printed, so it can be ticked against the annual reports. All model sheets are in Rs crore (Hist_Data / 100). The original mixed lakh and crore within the same sheet (`RELATIVE`).
3. **Single source of inputs.** Forecast inputs live only on `Drivers` (blue); `IS`, `BS`, `CF` and the schedules contain formulas only (confirmed by `ISFORMULA` checks).
4. **Scenario switch.** `Drivers!E5` (1 = bear, 2 = base, 3 = bull). Each driver has a live row (`CHOOSE`) and three input rows. The scenario engine values all three cases at once, so the Scenarios sheet shows them side by side.
5. **Integrated three statements.** Revenue build → IS → working capital, capex and debt schedules → BS and CF. Cash comes from the CF; borrowings from a minimum-cash revolver; equity from PAT less dividends. The balance sheet balances in all 16 years.
6. **No circularity.** Interest expense and treasury income use opening balances.
7. **Formatting.** Arial 9, navy/blue/grey palette, blue inputs / black same-sheet formulas / green cross-sheet links, negatives in parentheses, zeros as dashes, consistent %, x and days formats, freeze panes, no gridlines, merged cells only for long text.

## 3. Historical data corrected

| Year | Change | Source |
|---|---|---|
| FY19, FY20 | Replaced standalone figures with consolidated (e.g. FY20 revenue 14,64,646 → 14,65,115 lakh; PAT 42,723 → 42,829) | AR FY20 and FY21 comparatives (S05, S04) |
| FY21 | Standalone → consolidated, using restated comparatives (revenue 10,18,576; PAT 11,383; trade payables 62,947 incl. MSME; current borrowings 14,267 incl. current maturities). Fixed the Rs10 cr imbalance | AR FY22 (S03) |
| FY18 | Dropped. Only available as standalone in the original and the FY19 annual report could not be retrieved; FY19 consolidated comes from the FY20 report | – |
| FY22 | Goodwill moved from financial assets to intangibles | AR FY23 (S02) |
| FY24 | Non-current lease liabilities, other financial liabilities and provisions put back on the correct lines; interest paid +598 kept as printed (flagged) | AR FY24 (S01) |
| FY19, FY20 | Current maturities of long-term debt (Rs130 cr, Rs83 cr) reclassified from other financial liabilities to borrowings in the model balance sheet | Borrowings notes (S04, S05) |
| All | Employee costs include contract-employee expense (separate line from FY23) | S01, S02 |
| All | Added other-expense components (rates & taxes, sales promotion, freight, distribution, power, stores) | Consolidated notes, S01–S05 |
| All | Added full reported cash flow statements, interest income, DPS declared, reported EPS and printed totals for reconciliation | S01–S05 |
| Q1 FY25 | Added the latest quarter before the cutoff (Apr–Jun 2024) and the LTM to June 2024 | S09 |

## 4. Formulas corrected

| Area | Original | Rebuilt |
|---|---|---|
| FCFF | `NI + D&A + Int(1-t) - ΔWC - Capex` with negative ΔWC and capex (adds them back) | `EBIT(1-t) + D&A - capex - ΔNWC`, each from a schedule |
| FCFF projection | Each component × (1 + sales growth) from FY24 | Each component from the integrated model |
| Terminal value | `FCFF_FY33 / (WACC - 9.5%)`, discounted 8 years | `NOPAT_FY35 × (1 - g/RONIC) / (WACC - g)`, discounted 10.0 years |
| FCFE TV | Discounted at (1+g)^8 | FCFE removed (FCFF is the appropriate method for an all-equity company) |
| Equity bridge | None for FCFF | EV + cash + bank + investments - borrowings - leases - NCI, rolled to 30-Sep-24 at Ke, less dividend paid Aug-24 |
| Costs | COGS and opex grown at CPI | Ratios to net sales (gross margin, employee %, other %) |
| Excise | Inside "S, G & A" | Separate line; net sales = gross revenue - excise |
| Tax | Tax expense × (1 + inflation) | PBT × statutory 25.17% |
| Interest | Prior year × (1 + inflation) | Cost of debt × opening debt |
| Retained earnings, NCI | Grown 3.1% / typed values | Opening + PAT - dividends; NCI + NCI share of PAT |
| Peer forward EPS | Trailing EPS × (1 + India GDP growth) | Reported LTM to Jun-2024 |
| Peer EV | UBL debt Rs2,870 cr; cash ignored in equity value | Mar-24 debt and cash for each company |
| Ke | Rm 17.6% (unsourced), hard-coded copy in `FSs!R10` | Sourced Rf, beta, ERP; one cell feeds every use |
| WACC weights | Book equity | Market capitalisation at 30-Sep-24 |

## 5. Assumptions changed

| Assumption | Original | Rebuilt base (bear / bull) |
|---|---|---|
| Revenue growth | India USD nominal GDP growth, 9.5–11% | Volume 5.5–7% fading to 5% × realisation 3.5–4% → net sales 9–11% (bear 6%, bull 13.5% FY24–29E CAGR) |
| Margins | Implicit; EBITDA margin rising to 33% | EBITDA margin 8.6% FY24A → 13.2% FY29E → 14% (bear ~9%, bull ~17%) |
| Capex | Grown with sales from FY24 | 3.5–4.5% of net sales, fading to 3% |
| Working capital | FY24 change grown with sales | Days-based; receivable days 46 → 36 |
| Dividends | Payout blank (zero) | 65% of EPS, paid next year |
| Risk-free rate | 7.0% (unsourced) | 6.83% (Sep-24 average, S11) less 2.07% default spread |
| Beta | 0.74 (BSE 100, log returns, 65 months) | 0.71 raw / 0.81 Blume (Nifty 50, 60 months) |
| ERP | 10.6% (17.6% - 7%) | 6.80% (Damodaran Jul-24) |
| Cost of equity / WACC | 14.8% / 14.6% | 10.3% / 10.3% |
| Terminal growth | 9.5% | 6.0% (5% / 7%) |
| Terminal RONIC | n.a. | 20% (15% / 25%) |
| Price | Rs1,602.25 and Rs2,008 (undated) | Rs2,175.45 (close 30-Sep-2024) |

## 6. Valuation methodology changes

- FCFF DCF is the primary method (70%). Explicit forecast extended to FY34E (10 years) because margin recovery and category growth play out over a long period.
- Mid-year discounting to 31-Mar-2024 (latest audited balance sheet), rolled forward to the 30-Sep-2024 valuation date.
- Reverse DCF added: market-implied perpetual growth (~9.4%) and exit multiple (~46x EBITDA).
- Relative valuation (P/E and EV/EBITDA at 15% each) uses the median of four Indian alcoholic-beverage peers; global brewers are a reference for the terminal multiple.
- Rating derived by a stated rule (±15% around the 12-month price target) instead of being asserted.

Result: blended fair value Rs799 per share; 12-month price target Rs870; **Underweight** (–60% versus Rs2,175). Original conclusions: DCF Rs1,528, relative Rs1,126–1,163.

## 7. New analytical schedules

- Revenue build: volume and realisation decomposition of net-sales growth (where disclosed), volume and price indices.
- Cost structure: COGS, employee and other expenses as % of net sales, with six other-expense components FY19–FY24.
- Working capital, capex and PP&E roll-forward, D&A rate, debt/revolver, treasury income, tax, equity roll-forward, book value per share.
- Return ratios (ROE, ROCE, ROIC), cash conversion (CFO/EBITDA, FCF/PAT), capital allocation (capex/D&A, dividends/FCF), leverage and liquidity.
- Industry and positioning table (industry volumes, market shares, premium share, per-capita consumption, regulation, Telangana dues).
- Peer benchmarking (margins, ROE, leverage) and UBL's own trailing P/E history.

## 8. Main findings from the historical research

1. The Indian beer market grew about 3.6% a year in volume from 2019 to 2023 (300m → 345m cases), slower than the company's own 7% (2015–20) description (S04, S05, S14).
2. UBL's volume share is ~50%, but UB and AB InBev together lost ~400bp to regional value brands in 2023 (S03, S06, S14).
3. FY19–FY24 net sales grew 4.6% a year while gross margin fell 1,090bp; EBITDA fell from Rs1,138 cr to Rs696 cr (S01–S05).
4. FY24 free cash flow was negative (–Rs122 cr) because Telangana's state corporation delayed ~Rs700–900 cr of payments (S06, S07).
5. Management targets 10–11% EBIT margin within two to three years from ~6% today and sees high-single-digit category growth (S06, 26-Jul-2024).
6. Regulation is the main external risk: states set prices in more than 60% of markets, and duties keep rising (Karnataka AED 175% → 195% in seven months) (S04, S16).
