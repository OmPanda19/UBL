# Assumption Research Note – United Breweries Ltd (UBL)

Information cutoff: **30 September 2024**. Every piece of evidence below was published on or before that date. Source IDs (S01…S21) refer to the `Sources` sheet of the model, which holds full titles, dates and URLs. Numbers are for the **base case** unless stated; Rs crore unless stated.

The model's live numbers are on the `Drivers` sheet (inputs) and the `Assumptions_Research` sheet (register, linked to the model). This note explains the reasoning behind them.

---

## 1. Starting point: what the history says

| FY (March) | FY19 | FY20 | FY21 | FY22 | FY23 | FY24 |
|---|---|---|---|---|---|---|
| Net sales (Rs cr) | 6,475 | 6,509 | 4,243 | 5,838 | 7,500 | 8,123 |
| Volume growth (disclosed) | n.d. | n.d. | –38% | n.d. | +31% | +1.8% |
| Implied realisation growth | n.d. | n.d. | +5.1% | n.d. | –1.9% | +6.4% |
| Gross margin | 53.6% | 51.6% | 52.2% | 49.9% | 43.1% | 42.7% |
| EBITDA margin | 17.6% | 13.5% | 9.0% | 11.9% | 8.2% | 8.6% |
| EBIT margin | 13.6% | 9.1% | 3.5% | 8.2% | 5.4% | 6.0% |
| ROIC (post-tax) | – | 12.5% | 3.2% | 11.2% | 9.2% | 9.5% |
| Receivable days (gross revenue) | 39 | 34 | 50 | 35 | 31 | 46 |

Source: consolidated statements, S01–S05; ratios computed in `Hist_Analysis`.

Three things drove the last five years:

1. **Volume was flat-to-up over five years** despite two extreme years (FY21 lockdowns, FY23 reopening). FY24 volume grew only 1.8% because Q1 was disrupted by route-to-market changes in Tamil Nadu and Andhra Pradesh (S01, S02).
2. **Gross margin fell 1,090bp** from FY19 to FY24. Management attributes this to barley/malt shortages (farmers switched crops during COVID), glass-bottle inflation and poor bottle-return rates that forced more new-glass purchases (S01, S02). Q4 FY24 (+312bp) and Q1 FY25 (+247bp) show the first year-on-year recovery (S06, S07).
3. **Working capital deteriorated in FY24**: receivables rose by Rs919 cr, mainly unpaid dues from the Telangana state beverages corporation (~Rs700–800 cr in May-2024, ~Rs900 cr in July-2024; industry total >Rs5,000 cr) (S06, S07).

The latest quarter before the cutoff (Q1 FY25, Apr–Jun 2024, filed 25-Jul-2024) showed net sales Rs2,475 cr (+8.7% YoY), volume +5%, premium volume +44%, EBITDA Rs285 cr (11.5% margin, seasonal peak) (S06, S09).

## 2. Revenue assumptions

### 2.1 Volume growth

| | FY25E | FY26E | FY27E | FY28E | FY29E | FY30–34E |
|---|---|---|---|---|---|---|
| Bear | 3.5% | 4.0% | 4.0% | 4.0% | 3.5% | 3.5% |
| **Base** | **5.5%** | **7.0%** | **7.0%** | **6.5%** | **6.0%** | **6.0% → 5.0%** |
| Bull | 7.0% | 9.0% | 9.0% | 8.5% | 8.0% | 7.5% → 6.0% |

**Evidence.**
- Industry volume grew from ~100m cases (2005) to >300m (2019) (S05) and 345m in CY2023 (IWSR, S14): about **3.6% a year from 2019 to 2023**. AR FY21 cites ~7% CAGR for 2015–20 (S04), while the CEO describes seven-year pre-COVID category growth as "low single digit" (S06). The two company statements conflict; we treat 3.5–7% as the range of history.
- Management's outlook is "high single-digit volume growth in the category" and states that Q1 FY25 national volume would have been 8–9% without election restrictions (S06).
- Constraints: UBL ran out of capacity in several states and could not transfer stock interstate during elections (~15% of UBL volume normally moves between states, S07). Capacity work is under way in ~10 states, but a new brewery takes about 2.5 years (S06).
- Market share is under pressure in the value segment: UB + AB InBev combined share fell from 71.9% to 67.8% in 2023 as regional brands grew (S14).

**Judgement.** The base case sits between the historical industry trend (~3.5%) and management's aspiration (high single digit). FY25E is held at 5.5% because Q1 was election-affected (+5%); growth then rises to 7% as capacity is added and fades to 5% by FY33E. **Valuation impact:** ±1pp volume growth in every year moves the DCF value by about –Rs54/+Rs58 per share (Sensitivity grid 4).

**Data limitation.** UBL does not disclose absolute volumes, and FY20/FY22 volume growth is not disclosed. The model therefore forecasts growth rates and keeps a volume index (FY24A = 100) rather than inventing case volumes.

### 2.2 Net realisation growth (price + mix)

Base 3.5% (FY25E), 4.0% (FY26–29E), 3.5% (FY30–34E); bear 2.0–2.5%; bull 4.5–5.0%.

**Evidence.** FY24 implied realisation +6.4% (net sales +8.3% on volume +1.8%), helped by price increases taken in 2023 (S01, S07). FY23 was –1.9% because ~6% pricing was offset by adverse state mix (S02). Q1 FY25 implied ~+3.8%. Prices are set or approved by state governments in more than 60% of markets (S04, S05), and approvals were delayed by the 2024 elections (S07). Premium beer is less than 15% of industry volume (S14) and a single-digit share of UBL's portfolio (S07), so mix gains compound slowly.

**Judgement.** Base pricing near the RBI's 4% inflation target plus a small premium-mix contribution. Bear case assumes duty hikes absorb pricing headroom. **Impact:** ±1pp ≈ –Rs54/+Rs60 per share (grid 4).

### 2.3 Excise duty

Held at FY24A's ratio (1.26x net sales). Excise does not affect EBITDA (UBL reports net sales after excise), but it sets gross revenue, which drives receivables and duty-linked payables. Rising duty is treated as a volume/affordability risk in the bear case rather than as a separate driver. Example: Karnataka's additional excise duty on beer went from 175% to 185% (July 2023) and 195% (February 2024), with a further strong-beer levy proposed in September 2024 (S16).

## 3. Cost and margin assumptions

| Base case | FY24A | FY25E | FY26E | FY27E | FY28E | FY29E | FY31E+ |
|---|---|---|---|---|---|---|---|
| Gross margin | 42.7% | 43.8% | 44.3% | 44.8% | 45.3% | 45.8% | 46.0% |
| Employee costs / NS | 8.0% | 8.0% | 7.8% | 7.6% | 7.4% | 7.2% | 7.0% |
| Other expenses / NS | 26.2% | 26.2% | 26.0% | 25.8% | 25.6% | 25.4% | 25.0% |
| **EBITDA margin** | **8.6%** | **9.6%** | **10.5%** | **11.4%** | **12.3%** | **13.2%** | **14.0%** |
| EBIT margin | 6.0% | 7.4% | 8.4% | 9.2% | 10.1% | 11.0% | ~12% |

### 3.1 Gross margin

**Evidence.** Barley/malt costs eased in FY24 H2 and Q1 FY25; can and bottle inflation was "very modest"; bottle-return rates are improving but are not back to pre-COVID levels (S06). Heineken's CEO described 2024 as a normalisation of input costs (S08).

**Judgement.** Recovery of ~330bp to 46% by FY30E, still ~760bp below FY19. We do not assume a return to FY19 because state price caps limit pass-through, can mix has risen and new-glass intensity remains higher. Bull 48.5% (FY22 level), bear ~43% (no recovery).

### 3.2 Employee and other operating costs

Management is investing in trade marketing, procurement, consumer insight and quality while starting an efficiency programme (S06), and plans to triple cold-fridge placements within 12–18 months (S06). We therefore keep other expenses flat at 26.2% in FY25E and allow operating leverage only gradually (to 25.0% by FY31E). Employee costs fall from 8.0% to 7.0% of net sales by FY31E (FY19: 6.9%).

### 3.3 Cross-check against guidance

The CEO said on 26-Jul-2024 that UBL's internally reported operating margin is "around 6%" and "should go to at least 10–11% in the next two to three years" (S06). Our base case reaches 9.2% EBIT margin in FY27E and 10.1% in FY28E, about a year behind guidance, because UBL has missed margin expectations repeatedly since FY20 and faces regulatory pricing risk. The bull case meets the guidance on time (11.2% in FY27E). **Impact:** ±100bp of EBITDA margin in every year ≈ ±Rs66 per share (grid 3).

## 4. Capital expenditure and depreciation

Capex / net sales: FY19–20 6.2–6.8% (brewery expansion), FY22–24 2.1–3.0%. Base forecast 3.5% (FY25E), 4.5% (FY26–27E), fading to 3.0% by FY34E; bull 5.0% peak; bear 3.5% peak.

**Evidence.** FY24 capex Rs190 cr (S01). Management: capacity expansion is the "number one priority", ~10 states under evaluation, fridges to triple, and "whatever capex we will need … we will get it" (S06).

D&A = 11.3% of opening PP&E, the FY22–24 average (11.1–11.6%). All capex and depreciation run through PP&E; CWIP and intangibles are held at FY24A. **Impact:** ±0.5pp of capex intensity ≈ ∓Rs25 per share (grid 5).

## 5. Working capital

| Driver | History | Base forecast | Rationale |
|---|---|---|---|
| Receivable days (gross revenue) | 31–39 (FY19–23 ex-COVID), 46 (FY24) | 44 → 40 → 38 → 36 (FY28E+) | Telangana dues assumed to be cleared gradually; bear keeps 46; bull falls to 32 |
| Inventory days (COGS) | 107–127 ex-FY21 | 110 | Glass bottles and malt; partial normalisation |
| Payable days (COGS + other expenses) | 39–51 ex-FY21 | 48 | Mid-range of history |
| Other current assets / gross revenue | 2.1–3.1% | 2.80% (FY24A) | Held |
| Other current liabilities / gross revenue | 8.2–13.4% | 9.77% (FY24A) | Statutory dues, deposits, provisions; held |

Receivables are measured on gross revenue because state corporations pay duty-inclusive invoices. Each 5 days of receivables is about Rs300 cr of cash (FY26E).

## 6. Tax, dividends, treasury and debt

- **Tax:** statutory 25.17% under section 115BAA (S01 tax note); FY24 effective rate 25.5%. Cash tax = book tax (deferred tax assets held flat).
- **Dividend payout:** 65% of EPS, paid the following year; management described FY23 and FY24 dividends as "circa 65% payout" (S01, S02). The FY24 dividend (Rs10/share, Rs264 cr) was paid in August 2024 and is deducted in the valuation bridge.
- **Treasury yield:** 6.5% on opening cash and bank balances, anchored on the RBI repo rate of 6.50% (S20).
- **Debt:** minimum-cash revolver (minimum cash Rs150 cr). The FY24 short-term loan (Rs77 cr) is repaid by FY26E. Leases held flat. Interest = pre-tax cost of debt × opening debt. No circular references.

## 7. Valuation assumptions

### 7.1 Cost of capital

| Input | Value | Source / method |
|---|---|---|
| Risk-free rate | 6.83% | India 10-year G-sec, September-2024 average (OECD via FRED, S11) |
| Sovereign default spread | 2.07% | Damodaran, July-2024 (India Baa3, S12) |
| Default-free INR rate | 4.76% | Rf – default spread |
| Raw beta | 0.71 (R² 0.28) | 60 monthly returns, Oct-2019 to Sep-2024, vs Nifty 50 (S10) |
| Adjusted beta | 0.81 | Blume: 0.67 × raw + 0.33 |
| Equity risk premium (India total) | 6.80% | Damodaran, July-2024 (mature 4.12% + country 2.68%, S12) |
| **Cost of equity** | **10.3%** | 4.76% + 0.81 × 6.80% |
| Pre-tax cost of debt | 7.83% | Rf + 100bp (analyst) |
| Debt weight (market values) | 0.2% | Debt incl. leases Rs102 cr vs market cap Rs57,520 cr |
| **WACC** | **10.3%** | |

**Why strip the default spread from Rf.** The Indian G-sec yield already contains a sovereign default premium, and the total ERP adds country risk again. Damodaran's local-currency method removes the default spread from the government yield before adding beta × total ERP. A second consistent method (G-sec yield + beta × mature-market ERP) gives 10.2%, which confirms the choice. The unadjusted combination (G-sec + beta × total ERP = 12.3%) double-counts country risk; it is shown on the `WACC` sheet as an upper bound and covered by Sensitivity grid 1 (WACC +2pp → Rs447 per share).

The original workbook's 14.8% cost of equity relied on an unsourced 17.6% market return (implied ERP 10.6%).

**Impact:** WACC –1pp → +32% (Rs886); +1pp → –20% (Rs537).

### 7.2 Terminal value

- **Terminal growth 6.0%** (bear 5%, bull 7%): roughly the RBI's 4% inflation target plus ~2% real growth for a category with ~2–3 litres per capita consumption against ~30 litres globally (S01, S05, S14). It is deliberately below India's nominal GDP growth. The original 9.5% was the forecast sales growth rate and sat too close to the discount rate.
- **RONIC 20%** (bear 15%, bull 25%): ROIC was ~9.5% in FY24 and 12.5% in FY20; the base forecast reaches ~26% by FY34E as margins recover. The terminal value assumes new investment earns 20%, so 30% of NOPAT is reinvested to support 6% growth.
- The resulting terminal value equals **11.2x FY34E EBITDA**, close to the 10.5x median of Heineken, AB InBev and Carlsberg (S18, S19). This is a sanity check that the terminal value is not aggressive.

**Impact:** g ±1pp → Rs602 / Rs780; RONIC 15% / 25% → Rs601 / Rs712 (grids 1 and 2).

### 7.3 Relative valuation

Peers (in statistics): United Spirits, Radico Khaitan, Som Distilleries & Breweries, Tilaknagar Industries. Excluded: Globus Spirits (mostly bulk alcohol), Piccadilly Agro (sugar business). Global brewers shown for context only. Multiples are trailing LTM to June 2024 because no pre-cutoff consensus forecasts were accessed.

| | Peer median | UBL metric | Implied value |
|---|---|---|---|
| P/E (LTM) | 58.9x | EPS Rs17.0 | Rs1,001 |
| EV/EBITDA (LTM) | 41.6x | EBITDA Rs758 cr | Rs1,197 |

UBL trades at 128x LTM earnings and 76x LTM EBITDA, a 117% and 82% premium to the peer medians. Its own median year-end trailing P/E over FY19–FY24 was 110x, which would imply about Rs1,860 on LTM EPS.

### 7.4 Weighting and rating

DCF 70%, P/E 15%, EV/EBITDA 15%. The DCF carries most of the weight because UBL's current earnings sit at a cyclical margin trough, so trailing multiples understate normalised earnings, and the peers are spirits companies with different economics. Rating rule: Overweight if the 12-month price target is more than 15% above the price, Underweight if more than 15% below, Equal-weight otherwise.

## 8. Resulting valuation

| | Rs / share | vs Rs2,175 |
|---|---|---|
| DCF – bear / base / bull | 223 / 670 / 1,351 | –90% / –69% / –38% |
| P/E (peer median) | 1,001 | –54% |
| EV/EBITDA (peer median) | 1,197 | –45% |
| Blended fair value (30-Sep-2024) | 799 | –63% |
| **12-month price target** | **870** | **–60% → Underweight** |

**Reverse DCF.** At Rs2,175 the market implies either ~9.4% perpetual growth after FY34E (with 20% RONIC) or a 46x FY34E EBITDA exit multiple, against 10.5x for global brewers today. In other words, the price assumes UBL keeps growing close to its cost of capital indefinitely, or that margins recover far beyond the bull case.

**How robust is the conclusion?** Every method, every scenario and the full width of the WACC/terminal-growth grid give values below the share price. The highest values in the model are the exit-multiple grid at 40–45x (Rs1,920–2,138 at base WACC) and the bull case (Rs1,351). The rating would change if the evidence moved towards the bull case: two consecutive quarters of >8% volume growth with gross margin above 45%, a material excise rationalisation in a large state, or clearance of the Telangana dues.

## 9. Assumptions that are judgement rather than evidence

- The 70/15/15 valuation weights and the ±15% rating thresholds.
- Minimum cash (Rs150 cr) and the 100bp credit spread (both immaterial).
- Inventory (110) and payable (48) days, chosen within the historical range.
- The speed of the gross-margin and receivables recovery in each scenario.
- Scenario probabilities (25/50/25), used only for an information line.
