# Reconciliation report: equity research report vs Excel model

Model: `United_Breweries_Limited_Model.xlsx` (GitHub issue #2), base case active (`Drivers!D5` = 2), integrity checks `Checks!C5` = **ALL PASS (59/59)**. Report: `UBL_Equity_Research_Sep2024.pdf` / `.docx`, data as of 30-Sep-2024.

## How the reconciliation works

Every model number in the report text, tables and charts is read from the workbook's saved values by `report/build/data.py`, which records the sheet and cell. Numbers are inserted into the text through one function that logs each use. The full log (sheet, cell, unrounded value, figure as shown, page) is in `UBL_Report_Model_Reconciliation.xlsx`. Before using the saved values, 30 key cells were recalculated from their formulas with an independent engine (pycel); all 30 matched.

- Figures logged: **1182** (1153 direct cell uses, the rest derived)
- Mismatches between report and model: **0**
- Charts: 17, each with a CSV of the plotted data in `assets/`


## Core metrics

| Report metric | Excel worksheet | Excel cell | Model value | Shown in report | Status |
|---|---|---|---|---|---|
| Net sales FY24A | IS | I10 | 8122.68 | ₹8,123cr | Matched |
| Net sales FY25E | IS | J10 | 8869.3574 | ₹8,869cr | Matched |
| Net sales FY26E | IS | K10 | 9869.8209 | ₹9,870cr | Matched |
| EBITDA FY24A | IS | I20 | 696.19 | ₹696cr | Matched |
| EBITDA FY25E | IS | J20 | 851.4583 | ₹851cr | Matched |
| EBITDA FY26E | IS | K20 | 1036.3312 | ₹1,036cr | Matched |
| PAT FY24A | IS | I35 | 410.03 | ₹410cr | Matched |
| PAT FY25E | IS | J35 | 509.2224 | ₹509cr | Matched |
| EPS FY24A | IS | I40 | 15.5076 | 15.5 | Matched |
| EPS FY25E | IS | J40 | 19.2592 | 19.3 | Matched |
| EPS FY26E | IS | K40 | 24.2529 | 24.3 | Matched |
| Share price | Summary | B8 | 2175.45 | ₹2,175.45 | Matched |
| Target price | Summary | B7 | 870 | ₹870 | Matched |
| Upside/downside | Summary | B9 | -0.6009 | (60.1%) | Matched |
| Rating | Summary | B6 | Underweight | Underweight | Matched |
| WACC | WACC | D42 | 0.1025 | 10.3% | Matched |
| Cost of equity | WACC | D25 | 0.1026 | 10.3% | Matched |
| Terminal growth | DCF | D29 | 0.06 | 6.0% | Matched |
| Enterprise value | DCF | D43 | 17012.7141 | ₹17,013cr | Matched |
| Equity value Sep-24 | DCF | D57 | 17722.971 | ₹17,723cr | Matched |
| DCF per share | DCF | D59 | 670.296 | ₹670 | Matched |
| Bear / base / bull | Scenarios | B35 | 223.3995 | ₹223 | Matched |
| Base DCF | Scenarios | C35 | 670.296 | ₹670 | Matched |
| Bull DCF | Scenarios | D35 | 1350.8846 | ₹1,351 | Matched |
| Peer median P/E | Comps | Q13 | 58.9297 | 58.9x | Matched |
| Peer median EV/EBITDA | Comps | R13 | 41.6031 | 41.6x | Matched |
| Model checks | Checks | C5 | ALL PASS | ALL PASS | Matched |

## Valuation chain

| Step | Cell | Value |
|---|---|---|
| Sum PV FCFF | DCF!D42 | 4,783.7600 |
| PV of TV | DCF!D37 | 12,228.9542 |
| Enterprise value | DCF!D43 | 17,012.7141 |
| Net adjustments | DCF!D51 | 114.9200 |
| Equity value Mar-24 | DCF!D52 | 17,127.6341 |
| Equity rolled forward | DCF!D55 | 17,987.3762 |
| FY24 dividend paid Aug-24 | DCF!D56 | -264.4051 |
| Equity value Sep-24 | DCF!D57 | 17,722.9710 |
| Shares outstanding (mn) | DCF!D58 | 264.4051 |
| DCF fair value/share | DCF!D59 | 670.2960 |
| P/E value/share | Summary!B18 | 1,000.7164 |
| EV/EBITDA value/share | Summary!B19 | 1,197.0299 |
| Blended fair value | Summary!B20 | 798.8691 |
| 12-month PT (unrounded) | Summary!B21 | 868.3282 |
| 12-month price target (rounded) | Summary!B7 | 870.0000 |
| Upside/(downside) to PT | Summary!B9 | -0.6009 |
| Market-implied perpetual growth | DCF!D78 | 0.0945 |
| Market-implied exit EV/EBITDA | DCF!D77 | 45.8687 |

## Derived figures (computed from model cells, not stored in the model)

| Report page | Figure | Shown | Derivation |
|---|---|---|---|
| Cover | Bull DCF discount to CMP | 38% | `-Scenarios!D36` |
| Investment summary | P/E FY22A at CMP | 157x | `Summary!B8 / IS EPS FY22A` |
| Investment summary | P/E FY23A at CMP | 189x | `Summary!B8 / IS EPS FY23A` |
| Investment summary | P/E FY24A at CMP | 140x | `Summary!B8 / IS EPS FY24A` |
| Investment summary | P/E FY25E at CMP | 113x | `Summary!B8 / IS EPS FY25E` |
| Investment summary | P/E FY26E at CMP | 90x | `Summary!B8 / IS EPS FY26E` |
| Investment summary | P/E FY27E at CMP | 73x | `Summary!B8 / IS EPS FY27E` |
| Investment summary | DCF vs CMP | -69% | `Summary!E17` |
| Investment summary | P/E vs CMP | -54% | `Summary!E18` |
| Investment summary | EV/EBITDA vs CMP | -45% | `Summary!E19` |
| Investment summary | EPS CAGR FY24-29E | 23% | `(IS!N40/IS!I40)^(1/5)-1` |
| Investment summary | Gap WACC less implied g | 81bp | `WACC!D42 - DCF!D78` |
| Investment summary | EPS CAGR FY24-27E | 25% | `(IS!L40/IS!I40)^(1/3)-1` |
| Investment summary | Gross margin decline FY19-24 | 1,083bp | `IS!D15-IS!I15` |
| Investment summary | FCF FY23+FY24 outflow | ₹398cr | `-(CF!H30+CF!I30)` |
| Investment thesis | Gross margin recovery FY24-30E | 328bp | `IS!O15-IS!I15` |
| Investment thesis | PAT FY23+FY24 | ₹714cr | `IS!H35+IS!I35` |
| Investment thesis | FCF FY23+FY24 (thesis) | (₹398cr) | `CF!H30+CF!I30` |
| Investment thesis | Dividends paid FY23+FY24 | ₹476cr | `-(CF!H22+CF!I22)` |
| Investment thesis | Fall in cash & bank FY22-24 | ₹695cr | `(BS!G17+BS!G18)-(BS!I17+BS!I18)` |
| Investment thesis | Increase in receivables FY24 | ₹907cr | `BS!I16-BS!H16` |
| Investment thesis | Average FCF/PAT FY25-29E | 69% | `AVERAGE(CF!J30:N30 / IS!J35:N35)` |
| Company overview | Excise share of gross revenue FY24 | 56% | `IS!I9/IS!I8` |
| Financial performance | EBITDA change FY19-24 | 39% | `1-IS!I20/IS!D20` |
| Financial performance | Gross margin decline FY22-23 | 675bp | `IS!G15-IS!H15` |
| Financial performance II | COGS % NS FY19A | 46.4% | `1-IS gross margin FY19` |
| Financial performance II | COGS % NS FY22A | 50.1% | `1-IS gross margin FY22` |
| Financial performance II | COGS % NS FY23A | 56.9% | `1-IS gross margin FY23` |
| Financial performance II | COGS % NS FY24A | 57.3% | `1-IS gross margin FY24` |
| Financial performance II | COGS % change FY19-24 | +1,083bp | `(1-IS!I15)-(1-IS!D15)` |
| Financial performance II | Employee costs change FY19-24 | +104bp | `IS emp_pct FY24-FY19` |
| Financial performance II | Other expenses change FY19-24 | –286bp | `IS oth_pct FY24-FY19` |
| Financial performance II | EBITDA margin change FY19-24 | –901bp | `IS ebitda_m FY24-FY19` |
| Financial performance II | of which sales promotion change FY19-24 | –120bp | `Rev_Cost c_ap FY24-FY19` |
| Financial performance II | of which freight change FY19-24 | –115bp | `Rev_Cost c_freight FY24-FY19` |
| Financial performance II | of which distribution change FY19-24 | –222bp | `Rev_Cost c_dist FY24-FY19` |
| Financial performance II | of which rates & taxes change FY19-24 | +138bp | `Rev_Cost c_rates FY24-FY19` |
| Financial performance II | Share of COGS increase offset by opex | 17% | `((IS!D17+IS!D19)-(IS!I17+IS!I19))/(IS!D15-IS!I15)` |
| Forecasts and assumptions | EBITDA margin gain FY24-29E | 463bp | `IS!N21-IS!I21` |
| Forecasts and assumptions | Gross margin gap FY30E vs FY19A | 755bp | `IS!D15-IS!O15` |
| Valuation | Default spread (negative) | (2.07%) | `-WACC!D23` |
| Valuation II | Cash+bank Mar-24 | ₹214cr | `DCF!D45+DCF!D46` |
| Valuation II | FY24 dividend paid (abs) | ₹264cr | `-DCF!D56` |
| Valuation II | Exit multiple 45x value | ₹2,138 | `Sensitivity!H56` |
| Scenarios and sensitivity | Bull discount (headline) | 38% | `-Scenarios!D36` |
| Scenarios and sensitivity | Value of +100bp EBITDA margin | ₹66 | `Sensitivity!G29-DCF!D59` |
| Scenarios and sensitivity | Value of +1pp volume | ₹58 | `Sensitivity!F39-DCF!D59` |
| Scenarios and sensitivity | Value of -1pp WACC | ₹216 | `Sensitivity!F9-DCF!D59` |
| Scenarios and sensitivity | Gap CMP less DCF | ₹1,505 | `Summary!B8-DCF!D59` |
| Scenarios and sensitivity | Extra EBITDA margin needed to reach CMP | 2,291bp | `(Summary!B8-DCF!D59)/((Sensitivity!G29-DCF!D59)/1%)` |
| Risks | Risk: +100bp margin | +₹66 | `Sensitivity!G29-DCF!D59` |
| Risks | Risk: -1pp volume | –₹54 | `Sensitivity!F37-DCF!D59` |
| Risks | Risk: -100bp margin | –₹66 | `Sensitivity!E29-DCF!D59` |
| Risks | GM change FY22-23 (risk) | –675bp | `IS!H15-IS!G15` |
| Risks | Cash in 5 receivable days FY26E | ₹306cr | `5/365 x IS!K8` |
| Risks | Risk: +0.5pp capex | –₹25 | `Sensitivity!F48-DCF!D59` |
| Investment thesis | FCF FY23+FY24 (graphic) | (₹398cr) | `CF!H30+CF!I30` |
| Investment thesis | Receivables increase (graphic) | ₹907cr | `BS!I16-BS!H16` |

## Discrepancies found during review and how they were resolved

| # | Issue | Resolution |
|---|---|---|
| 1 | Draft headline said opex savings offset "half" the gross-margin loss. Model: employee + other expenses fell a net 182bp vs a 1,083bp COGS increase (17%). | Headline now computed from the model (17%). |
| 2 | Draft said UBL's ROE was below two peers only. Model: 10.7% is the lowest of the five (Radico 11.0%). | Text corrected. |
| 3 | FY24 company bridge components (2% + 5% + 2%) sum to 9% but the company reports +8% total (rounding). | Chart shows company-reported totals (+8%, +21%, +9%); components as disclosed. |
| 4 | FY23 gross-margin decline: annual report says "close to 700bp"; model gives 675bp. | Report uses the model figure (675bp). |
| 5 | Draft referred to a "~Rs447" DCF value for the unadjusted cost of equity (12.33% WACC); the nearest grid point is 12.25% (Rs447). | Text now cites the grid point explicitly. |
| 6 | A claim that margin alone would need ">30% EBITDA margin" to justify the price was not model-derived. | Replaced with a computed linear extrapolation from grid 3 (~2,291bp). |
| 7 | Spirits-duty explanation for peer margin gap was unsourced. | Removed. |
| 8 | Earlier copy of the model in issue #2 was saved in the bull scenario with two failing checks. | Report uses the updated file in the issue (base case, all checks pass). |

## Conventions

- Rs crore, consolidated, fiscal year to 31 March. A = reported, E = estimate. Investor-presentation bridges and quarterly volume growth are standalone and labelled as such.
- LTM = Q2 FY24 to Q1 FY25 (four quarters to June 2024). Peer multiples are trailing.
- Rounding: values are rounded only at display; reconciliation compares unrounded model values.
