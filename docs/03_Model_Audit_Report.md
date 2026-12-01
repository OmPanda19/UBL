# Model Audit Report – United Breweries Ltd (UBL) equity research model

Information cutoff: **30 September 2024**. Original file: `original/UBL_original_Sep2024.xlsx` (unchanged, SHA-256 `9e045b4b…fb49e87`). Rebuilt file: `model/UBL_Equity_Research_Model_Sep2024.xlsx`.

All amounts in the original workbook are in Rs lakh; amounts quoted from the rebuilt model are in Rs crore (1 crore = 100 lakh) unless stated.

---

## 1. Scope of the audit

Every cell of the eight original sheets was dumped (value and formula) and reviewed: `COVER`, `Assumptions`, `Scenarios`, `Ke`, `FSs`, `Model`, `DCF`, `RELATIVE` (1,968 populated cells, 970 formulas). Historical figures were re-verified against the consolidated financial statements in the FY20–FY24 annual reports (sources S01–S05 on the `Sources` sheet).

## 2. Summary of findings

The original workbook's conclusions (DCF Rs1,528 per share, relative values Rs1,126–1,163, versus a quoted price of Rs1,602) did not follow from correct calculations. The two largest problems were:

1. **The DCF added working-capital investment and capex instead of subtracting them.** FY24 FCFF was computed as Rs1,344 cr. With the correct signs the same inputs give **–Rs88 cr** (FY24 was a negative free-cash-flow year because receivables rose by Rs919 cr).
2. **The projection model grew revenue at ~10% but grew all costs at 4% "inflation"**, so FY30 EBITDA reached Rs11,055 cr on Rs33,486 cr of revenue (a 33% margin) against Rs770 cr and a 4.2% margin in FY24. The projected balance sheet did not balance and the projected cash-flow statement had no capex or dividends.

The full list follows, grouped by severity.

### 2.1 Critical errors (change the valuation conclusion)

| # | Sheet / cell | Finding | Effect |
|---|---|---|---|
| C1 | `DCF!D16:M16` | FCFF = NI + D&A + interest(1–t) **– ΔWC – Capex**, but ΔWC and Capex were already negative numbers, so they were added. | FCFF overstated every year (FY24: Rs1,344 cr vs –Rs88 cr). |
| C2 | `DCF!E10:M14` | Every FCFF component (net income, D&A, ΔWC, capex, interest) was grown at the sales-growth rate from FY24, ignoring the separate `Model` sheet. | DCF disconnected from the three-statement model; FY24's abnormal ΔWC (–Rs524 cr) was compounded for 9 years. |
| C3 | `Model!I10:N12` | COGS and "SG&A" (which wrongly included excise duty) grown at CPI (3.5–4.6%) while revenue grew 10–12%. | EBITDA margin explodes from 4.2% to 33%; PAT from Rs411 cr to Rs10,600 cr by FY30. |
| C4 | `DCF!M23`, `L24` | Terminal growth = FY33 sales growth (9.5%) against WACC 14.6%; terminal value used FY33 FCFF without (1+g) and was discounted 8 years although FY33 is year 9. | Arbitrary, internally inconsistent TV. |
| C5 | `DCF!L29` | FCFE terminal value discounted at **(1+g)^8** instead of (1+Ke)^8. | PV of FCFE terminal value overstated by ~46% (Rs30,936 cr vs ~Rs21,180 cr). |
| C6 | `DCF!D30:D32` | The headline "per share value" came from the FCFE leg; the FCFF "value of the firm" was never bridged to equity (no cash, debt or NCI adjustment). | Two inconsistent valuations; neither complete. |
| C7 | `Model!I82:N102` | Projected balance sheet does not balance (FY25 assets Rs4,631 cr vs liabilities + equity Rs4,313 cr); PP&E, non-current assets, current liabilities and long-term liabilities are zero in all forecast years; retained earnings grown at a hard-coded 3.1% (`=H99*1.031`); NCI typed in (600, 658, 710…). | No integrated three-statement model existed. |
| C8 | `Model!I44:N52` | Projected capex, other investing, debt flows and dividends are all zero (`FSs!J93:O93` "expected" payout ratio left blank). | Cash accumulates to Rs34,676 cr by FY30. |
| C9 | `RELATIVE!E9:E14` | "Forward EPS" for **every** peer = trailing EPS × (1 + India nominal GDP growth in USD). | Peer forward multiples are not forecasts. |
| C10 | `RELATIVE!F16`, `I36` | UBL included in its own peer average. | Circular benchmark. |
| C11 | `RELATIVE!E29`, `C40` | UBL debt entered as Rs2,869.81 cr (actual Rs102 cr incl. leases); equity value = EV – debt, ignoring cash. | Relative EV/EBITDA value understated. |
| C12 | `RELATIVE!C9` vs `C20`, `DCF!D35` | Price Rs2,008 used for multiples, Rs1,602.25 used as "current market price". Neither is dated; UBL closed at Rs2,175.45 on 30-Sep-2024. | Upside/downside statements inconsistent. |

### 2.2 Data errors (historical financials)

| # | Finding | Evidence |
|---|---|---|
| D1 | **Mixed reporting basis.** FY18–FY21 entered from the **standalone** statements, FY22–FY24 from **consolidated** statements. | FY20 revenue 14,64,646 and PAT 42,723 match the standalone P&L in AR FY20 (S05); consolidated are 14,65,115 and 42,829. FY21 revenue 10,18,340 and PAT 11,285 are standalone (AR FY21); consolidated 10,18,576 and 11,383. |
| D2 | FY21 total equity & liabilities 5,83,453 ≠ total assets 5,84,453 (Rs10 cr gap). | `FSs!F48` vs `F24`. |
| D3 | FY21 trade payables 5,193 = MSME dues only; non-MSME creditors (55,572) were added to "other financial liabilities". | AR FY21 / restated in AR FY22 (S03). |
| D4 | FY24 non-current liabilities shifted one row: lease liabilities (1,690) shown as "financial liabilities", other financial liabilities (1,461) as "provisions", provisions (917) as "deferred tax liabilities". | AR FY24 balance sheet (S01, pdf p.94). |
| D5 | FY22 goodwill (645) included in "financial assets"; FY23–FY24 included in intangibles. | AR FY23 (S02). |
| D6 | FY24 interest paid entered as –598; the annual report prints +598 and only that figure reconciles the printed financing total (–12,240) and cash movement. The original financing total (–13,436) therefore does not reconcile. | AR FY24 cash flow statement (S01, pdf p.95). |
| D7 | FY21 restatement in AR FY22 (MSME reclassification, current maturities moved into current borrowings) not reflected. | S03. |
| D8 | `Assumptions!I11` contains the text `'4..53%'` instead of a number. | Typing error. |
| D9 | EPS computed on total PAT including NCI (FY24 Rs15.54 vs reported Rs15.51). | Minor. |
| D10 | Debt in current maturities (FY19 Rs130 cr, FY20 Rs83 cr) sat inside "other financial liabilities" and was missed as debt. | Borrowings reconciliation notes, S04/S05. |

### 2.3 Methodology weaknesses

| # | Finding |
|---|---|
| M1 | Sales growth was set equal to **India's nominal GDP growth in US dollars** (IMF series, e.g. 2024 = 3,937 USD bn), so INR revenue forecasts embedded exchange-rate assumptions and had no link to beer volumes, pricing or UBL's history. |
| M2 | Cost of equity used a market return Rm of 17.6% with no source, implying a 10.6% equity risk premium. The Ke cell on `FSs!R10` (14.8154%) was a hard-coded copy of the `Ke` sheet result (14.8190%). |
| M3 | WACC used book-value equity; cost of debt = finance costs / debt including leases. |
| M4 | Bear/bull cases were ±2% on sales growth and ±1% on cost inflation, typed as copies of formula results (`Scenarios!I11:R12`). No margin, capex, working-capital or terminal assumptions changed by scenario. |
| M5 | Peer group was spirits-only and included bulk-alcohol and sugar companies (Globus Spirits, Piccadilly Agro) without justification; no beer-specific peer or global brewer reference. |
| M6 | No sensitivity tables, no source list, no model checks, no documentation of any assumption. |
| M7 | `COVER` titled "Corporate Restructuring & Business Valuation"; there was no investment summary. |

### 2.4 Useful work retained

- The beta regression idea (monthly returns of UBL against a broad index over ~5 years) was kept and re-estimated with a cleaner window and index (60 monthly returns to Sep-2024 vs Nifty 50). The original BSE 100 beta (0.74) is shown on the `WACC` sheet as a cross-check; the new raw beta is 0.71.
- FY22–FY24 consolidated line items in `FSs` were correct apart from D4–D6 and were used to cross-check the rebuilt `Hist_Data`.
- The original peer list was kept (USL, Radico, Tilaknagar, Globus, Piccadilly) and extended with Som Distilleries; inclusion and exclusion are now explained per company.
- The dividend-payout analysis (`FSs!B82:I93`) was kept in concept: payout is now a documented driver (65%, per management).

## 3. Corrections made

Each critical item above is resolved in the rebuilt model:

| Item | Resolution in rebuilt model |
|---|---|
| C1, C2 | `DCF` takes EBIT, D&A, capex and ΔNWC directly from the integrated schedules; FCFF = NOPAT + D&A – capex – ΔNWC, with the sign of each line shown. A check recomputes FCFF independently (Checks #24). |
| C3 | Costs are driven by margin ratios on net sales (gross margin, employee %, other expenses %); excise duty is separated from operating costs. |
| C4, C5 | Value-driver terminal value: FCFF(FY35) = NOPAT × (1+g) × (1 – g/RONIC), discounted 10.0 years; g = 6% (base), RONIC = 20%. FCFE leg removed. |
| C6 | Full EV-to-equity bridge at 31-Mar-2024 (cash, bank balances, investments, borrowings, leases, NCI), rolled forward to 30-Sep-2024 at Ke less the Rs10 dividend paid in Aug-2024. |
| C7, C8 | Integrated BS / CF with PP&E roll-forward, working capital, revolver debt, equity roll-forward and dividends. Balance sheet balances in every year FY19A–FY34E. |
| C9–C12 | Peer multiples are trailing LTM (Jun-2024) from reported data; UBL excluded from statistics; debt and cash from 31-Mar-2024 balance sheets; one dated price (30-Sep-2024) used throughout. |
| D1–D10 | `Hist_Data` rebuilt from the consolidated statements of five annual reports, using restated comparatives. Total assets, total equity & liabilities, PAT and CFO all reconcile to printed totals (Checks #2–#7). |
| M1–M7 | See the Change Log and the Assumption Research Note. |

## 4. Final validation results

### 4.1 Model checks sheet (`Checks`)

59 formula-based checks, each comparing a computed difference with a tolerance. Result: **ALL PASS** in all three scenarios (switch `Drivers!E5` = 1, 2, 3). The checks cover:

- Balance sheet balancing in every year (max absolute difference 0.000).
- Historical totals (assets, equity & liabilities, PAT, CFO, CFI) versus printed annual-report figures, and EPS versus reported EPS (max difference Rs0.009).
- Cash reconciliation (CF closing cash = BS cash, historical and forecast), cash roll-forward, debt schedule = BS borrowings, borrowings ≥ 0, cash ≥ minimum cash.
- PP&E and equity roll-forwards, share-count consistency, IS arithmetic, revenue build = IS, driver-to-schedule links (gross margin, receivable days, D&A rate).
- DCF: FCFF recomputation, EV-to-equity bridge, engine and scenario-engine reconciliation to the DCF sheet, centre cell of each sensitivity grid = DCF value, WACC > g, RONIC > g, valuation weights = 100%, scenario switch validation.
- `ISERROR` counts on every sheet (no #REF!, #DIV/0!, #VALUE!, #N/A).
- `ISFORMULA` counts confirming no typed numbers in the forecast columns of IS, BS, CF, WC, Capex_DA, Debt_Tax_Equity and Rev_Cost.

### 4.2 Independent audit (`build/audit_model.py`)

Run outside Excel, without relying on the model's own checks:

| Test | Result |
|---|---|
| Hard-coded numbers in calculation areas (forecast columns of statements and schedules, DCF, Summary, Scenarios) | 1 intended input: `DCF!E23` = 0.5 (mid-year discounting convention, blue) |
| External workbook links | None |
| References to missing sheets | None |
| Circular references (dependency graph of 11,463 formula cells) | None |
| Font-colour convention (blue inputs / black same-sheet formulas / green cross-sheet links) | 0 exceptions |
| Recalculation of all three scenarios with an independent formula engine (pycel) | All checks pass; DCF value Rs223 (bear), Rs670 (base), Rs1,351 (bull) equal the scenario engine values |

Excel itself was not available in the build environment. The workbook is saved with "recalculate on open", so Excel computes every value when the file is first opened. The independent engine reproduces the model's arithmetic, but `ISFORMULA` was stubbed in that engine; the no-hard-code result was confirmed separately by inspecting cell contents with openpyxl.

### 4.3 Residual limitations

- Volumes: UBL does not disclose absolute volumes or FY20/FY22 volume growth. These are left as "n.d." rather than estimated.
- Quarterly and peer data are from secondary compilations (Screener.in, Yahoo Finance) because the BSE/NSE APIs refused access from the build environment. UBL's figures reconcile to its annual report where both exist.
- Two sources (S15, S16) and the RBI repo-rate reference (S20) were verified from search-result extracts only; they support context, not model inputs.
- No pre-cutoff consensus estimates were used, so peer multiples are trailing rather than forward.
