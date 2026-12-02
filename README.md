# United Breweries Ltd (UBL) – equity research model, information cutoff 30-Sep-2024

| Item | Location |
|---|---|
| Rebuilt Excel model | [`model/UBL_Equity_Research_Model_Sep2024.xlsx`](model/UBL_Equity_Research_Model_Sep2024.xlsx) |
| Original workbook (unchanged) | [`original/UBL_original_Sep2024.xlsx`](original/UBL_original_Sep2024.xlsx) |
| Deliverable 2 – Change Log | [`docs/01_Change_Log.md`](docs/01_Change_Log.md) |
| Deliverable 3 – Assumption Research Note | [`docs/02_Assumption_Research_Note.md`](docs/02_Assumption_Research_Note.md) |
| Deliverable 4 – Model Audit Report | [`docs/03_Model_Audit_Report.md`](docs/03_Model_Audit_Report.md) |
| Build and audit scripts | [`build/`](build/) |

## Result (base case, 30-Sep-2024)

| | Rs / share |
|---|---|
| Share price (NSE close) | 2,175 |
| DCF (FCFF) – bear / base / bull | 223 / 670 / 1,351 |
| P/E and EV/EBITDA at Indian alcobev peer medians | 1,001 / 1,197 |
| Blended fair value | 799 |
| 12-month price target | 870 |
| Rule-based rating | Underweight |

All 59 model checks pass in all three scenarios. Change `Drivers!E5` (1 = bear, 2 = base, 3 = bull) to switch scenario.

## Opening the workbook

The file is saved with "recalculate on open". Open it in Excel 2016 or later (Excel 2024 recommended, because the hard-code checks use `ISFORMULA` over ranges) and let it calculate. Values are not cached in the file, so previews outside Excel (for example GitHub's file viewer) show formulas without results.

## Rebuilding

```
pip install openpyxl pycel
cd build
python build_model.py                                   # writes ../model/UBL_Equity_Research_Model_Sep2024.xlsx
python evaluate.py ../model/UBL_Equity_Research_Model_Sep2024.xlsx    # recalculates and prints every check
python audit_model.py ../model/UBL_Equity_Research_Model_Sep2024.xlsx # hard-codes, links, circularity, colours, scenario recalculation
```

`build/ubl_data.py` holds every reported figure used, with the annual-report page reference for each year. `build/src/` holds the price history and peer data pulls.

## Equity research report (data as of 30-Sep-2024)

| Deliverable | Location |
|---|---|
| A. Report (PDF, 20 pages) | [`report/UBL_Equity_Research_Sep2024.pdf`](report/UBL_Equity_Research_Sep2024.pdf) |
| B. Editable report (DOCX) | [`report/UBL_Equity_Research_Sep2024.docx`](report/UBL_Equity_Research_Sep2024.docx) |
| C. Charts (PNG, SVG, CSV of plotted data) | [`report/assets/`](report/assets/) |
| D. Reconciliation to the model | [`report/UBL_Reconciliation_Report.md`](report/UBL_Reconciliation_Report.md), full log in [`report/UBL_Report_Model_Reconciliation.xlsx`](report/UBL_Report_Model_Reconciliation.xlsx) |
| E. Source appendix | [`report/UBL_Source_Appendix.md`](report/UBL_Source_Appendix.md) |
| Model used | [`model/United_Breweries_Limited_Model.xlsx`](model/United_Breweries_Limited_Model.xlsx) (issue #2, base case, 59/59 checks) |

Rebuild: `cd report/build && python build.py` (needs openpyxl, matplotlib, reportlab, python-docx, Pillow).
