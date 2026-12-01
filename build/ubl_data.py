"""Verified source data for the UBL model (information cutoff 30-Sep-2024).

All historical financials are CONSOLIDATED, Rs lakh, taken from the latest annual report
that presents each year (i.e. restated comparatives are preferred over first-published numbers):
  FY19 -> AR FY2019-20 comparatives (S05)   FY20 -> AR FY2020-21 comparatives (S04)
  FY21 -> AR FY2021-22 comparatives (S03)   FY22 -> AR FY2022-23 comparatives (S02)
  FY23 -> AR FY2023-24 comparatives (S01)   FY24 -> AR FY2023-24 current year (S01)
"""
import json, os

HERE = os.path.dirname(os.path.abspath(__file__))
HIST_YEARS = ['FY19', 'FY20', 'FY21', 'FY22', 'FY23', 'FY24']
FCST_YEARS = ['FY25', 'FY26', 'FY27', 'FY28', 'FY29', 'FY30', 'FY31', 'FY32', 'FY33', 'FY34']

COL_SOURCE = {
    'FY19': 'S05 AR FY20 (consol., comparatives) pdf p.140-142',
    'FY20': 'S04 AR FY21 (consol., comparatives) pdf p.133-135',
    'FY21': 'S03 AR FY22 (consol., restated comparatives) pdf p.151-153',
    'FY22': 'S02 AR FY23 (consol., comparatives) pdf p.166-168',
    'FY23': 'S01 AR FY24 (consol., comparatives) pdf p.94-95',
    'FY24': 'S01 AR FY24 (consol.) pdf p.94-95',
}

# ---------------- Income statement (Rs lakh) ----------------
PL = {
    'rev_gross':  [1413982, 1465115, 1018576, 1312392, 1665109, 1837953],
    'other_inc':  [3201, 930, 5025, 2979, 4943, 7374],
    'mat':        [291731, 296605, 196516, 270729, 422476, 456755],
    'purch':      [16477, 19497, 7371, 19582, 9247, 11825],
    'dinv':       [-7442, -989, -950, 2301, -5187, -3345],
    'excise':     [766439, 814191, 594267, 728548, 915117, 1025685],
    'emp':        [44843, 50412, 48549, 52312, 59551, 64735],   # FY22-24 = employee benefits + contract employee expense
    'fin':        [3120, 3112, 2267, 1478, 464, 689],
    'da':         [25986, 28510, 23201, 21719, 21059, 21190],
    'oth':        [188098, 197815, 134717, 169258, 202282, 212679],
    'exceptional':[0, 0, -722, 0, -3312, 0],
    'tax_curr':   [32261, 17597, 6779, 13203, 12035, 14879],
    'tax_def':    [-661, -3534, -1221, -367, -772, -851],
    'pat_rep':    [56331, 42829, 11383, 36608, 30468, 41086],
    'pat_nci':    [37, 56, 61, 62, 70, 83],
    'eps_rep':    [21.30, 16.18, 4.28, 13.82, 11.50, 15.51],
    'dps_decl':   [2.50, 2.50, 0.50, 10.50, 7.50, 10.00],   # dividend declared for the fiscal year (Rs/share)
}

# Other expenses breakdown (Rs lakh) - consolidated notes
OTHEXP = {
    'rates_taxes': [23875, 27491, 22870, 30855, 36126, 41123],
    'sales_promo': [34911, 36728, 21095, 27606, 30893, 34017],
    'freight':     [39310, 37225, 23098, 30246, 41487, 40005],
    'distribution':[22715, 24458, 16451, 16490, 16065, 10469],
    'power_fuel':  [18975, 17892, 11774, 14779, 22776, 22712],
    'stores':      [13302, 13531, 7980, 11300, 16386, 18232],
}

# ---------------- Balance sheet (Rs lakh) ----------------
BS = {
    'ppe':        [172599, 187794, 192203, 189008, 183235, 176009],
    'cwip':       [18992, 19912, 12879, 10989, 7713, 17268],
    'intang':     [2694, 2393, 2098, 1638, 1223, 904],
    'goodwill':   [2421, 2421, 645, 645, 645, 645],
    'nc_inv':     [27, 27, 606, 835, 805, 797],
    'nc_ofa':     [6231, 4929, 4711, 4816, 4676, 3937],
    'ita':        [17516, 18946, 20395, 20199, 22138, 21135],
    'dta':        [0, 2777, 3497, 3844, 4501, 5293],
    'onca':       [17824, 19739, 15826, 25044, 34458, 37802],
    'inventory':  [103246, 109393, 113668, 93581, 142781, 136874],
    'receivables':[151099, 135038, 139499, 125486, 140732, 231384],
    'cash':       [1920, 2936, 40970, 86260, 32986, 12915],
    'bank_oth':   [2697, 4923, 5958, 4708, 6543, 8505],
    'c_ofa':      [71, 366, 84, 115, 104, 254],
    'oca':        [41104, 42775, 31689, 27275, 45013, 51122],
    'ahs':        [0, 714, 488, 488, 486, 493],
    'total_assets_rep': [538441, 555083, 585216, 594931, 628039, 705337],
    'share_cap':  [2644, 2644, 2644, 2644, 2644, 2644],
    'oth_equity': [315733, 349382, 355584, 390868, 393845, 415190],
    'nci':        [304, 334, 375, 414, 461, 522],
    'nc_borr':    [7543, 890, 10750, 0, 0, 0],
    'nc_lease':   [0, 0, 774, 606, 1074, 1690],
    'nc_ofl':     [955, 1131, 1109, 2497, 1845, 1461],
    'nc_prov':    [163, 1658, 160, 441, 424, 917],
    'dtl':        [1144, 0, 0, 0, 0, 0],
    'c_borr':     [600, 16015, 14267, 0, 0, 7741],
    'c_lease':    [0, 0, 406, 368, 488, 772],
    'payables':   [59022, 54504, 62947, 63800, 71698, 94845],
    'c_ofl':      [70079, 56699, 52382, 55810, 77835, 86664],
    'ocl':        [72157, 62840, 74710, 67261, 67518, 83327],
    'c_prov':     [8097, 8986, 9108, 10222, 10207, 9564],
    # current maturities of long-term debt (incl. lease) sitting inside 'other current financial liabilities'
    # FY19: 20,549 LT debt incl. CM at 31-Mar-19 less NC 7,543 (S04/S05 borrowings reconciliation note)
    # FY20: 9,202 LT debt incl. CM & lease at 31-Mar-20 less NC 890 (S04 note). FY21+ presented within current borrowings.
    'cm_in_ofl':  [13006, 8312, 0, 0, 0, 0],
}

# ---------------- Cash flow statement (Rs lakh) ----------------
CF = {
    'pbt':          [87931, 56892, 16941, 49444, 41731, 55114],
    'da':           [25986, 28510, 23201, 21719, 21059, 21190],
    'op_before_wc': [114291, 91769, 40497, 73030, 63619, 73271],
    'wc_inv':       [-22446, -6147, -4275, 20087, -49200, 5907],
    'wc_rec':       [260, 12816, -1570, 12169, -16132, -91877],
    'wc_ofa':       [440, 921, 862, -76, 300, 224],
    'wc_oa':        [-14997, -4741, 9198, -4574, -27564, -10314],
    'wc_pay':       [7348, -4604, 7546, 1676, 8425, 22601],
    'wc_ofl':       [5730, -11737, 4756, 6631, 21887, 5123],
    'wc_ocl':       [12660, -8471, 13242, -5974, 682, 15891],
    'tax_paid':     [-38982, -19027, -8228, -13007, -13974, -13876],
    'cfo_rep':      [64304, 50779, 62028, 89962, -11957, 6950],
    'capex':        [-43793, -40391, -20066, -17355, -15628, -19150],
    'oth_inv':      [755, 147, 4911, 1348, 3545, 4369],
    'cfi_rep':      [-43038, -40244, -15155, -16007, -12083, -14781],
    'borr_net':     [-10057, 1912, 1459, -25017, 0, 7741],   # LT proceeds - LT repayments + ST net
    'lease_prin':   [0, -761, -853, -492, -998, -727],
    'int_paid':     [-3131, -2675, -2813, -1812, -451, 598],   # FY24 +598 as printed in AR (see audit note)
    'div_paid':     [-6404, -7995, -6632, -1344, -27785, -19852],  # incl. dividend distribution tax FY19-20
    'cff_rep':      [-19592, -9519, -8839, -28665, -29234, -12240],
    'open_cash':    [246, 1920, 2936, 40970, 86260, 32986],
    'int_income':   [731, 241, 462, 1528, 3341, 4535],   # 'Interest income' adjustment in CFO
}

# Disclosed UBL volume growth (None = not disclosed in a source available before the cutoff)
VOLUME_GROWTH = [None, None, -0.38, None, 0.31, 0.018]
VOLUME_SRC = ['n.d.', 'n.d. (AR FY20: net turnover +0.5%, industry shrank)', 'S04 AR FY21 MD&A', 'n.d. (AR FY22: Q3 back to pre-COVID)', 'S02 AR FY23 Board report', 'S01 AR FY24 Board report']
SHARES = 264405149

# Q1 FY25 (Apr-Jun 2024) and Q1 FY24, Rs crore, consolidated (S09 Screener, from BSE filing of 25-Jul-2024)
QTR = {
    'labels': ['Q2FY24', 'Q3FY24', 'Q4FY24', 'Q1FY25'],
    'sales':  [1890, 1824, 2133, 2475],
    'ebitda': [184, 146, 143, 285],
    'oi':     [12, 25, 26, 7],
    'int':    [1, 2, 2, 2],
    'da':     [51, 52, 58, 58],
    'pbt':    [144, 117, 110, 233],
    'pat':    [107, 86, 82, 174],
    'eps':    [4.06, 3.23, 3.07, 6.56],
}

# Month-end closes (S10 Yahoo Finance; daily closes, last trading day of month), Aug-2019..Sep-2024
_me = json.load(open(os.path.join(HERE, 'src', 'monthend.json')))
MONTHLY = [(u[0], u[1], n[1]) for u, n in zip(_me['UBL.NS'], _me['^NSEI'])]

CMP = 2175.45            # UBL close 30-Sep-2024 (S10)
HI52, LO52 = 2180.90, 1549.40   # 52-week closing high/low to 30-Sep-2024 (S10)
MAR_PRICES = {'FY19': 1374.90, 'FY20': 918.85, 'FY21': 1241.45, 'FY22': 1489.55, 'FY23': 1424.45, 'FY24': 1735.95}

# Peer data. Screener (S18): FY24 and LTM (Q2FY24..Q1FY25) Rs crore; Yahoo (S19): Mar-24 balance sheet, shares.
_p = json.load(open(os.path.join(HERE, 'src', 'peers.json')))
def _y(code, key, date='2024-03-31'):
    return _p[code]['yahoo'].get(key, {}).get(date)

PEERS = []
_meta = [
    ('UBL', 'United Breweries', 'UBL', 'Beer (subject)', 'Subject', 2175.45,
     'Subject company - excluded from statistics'),
    ('UNITDSPR', 'United Spirits (Diageo India)', 'UNITDSPR', 'Spirits (IMFL)', 'Yes', 1589.90,
     'MNC-controlled national alcobev leader; same state excise/route-to-market regime; premiumisation story'),
    ('RADICO', 'Radico Khaitan', 'RADICO', 'Spirits (IMFL)', 'Yes', 2045.45,
     'Scaled branded alcobev with premiumisation; same regulatory environment'),
    ('SDBL', 'Som Distilleries & Breweries', 'SDBL', 'Beer-led (beer ~majority) + spirits', 'Yes', 116.12,
     'Only other listed brewer in India (Hunter, Black Fort); direct beer comparability but small scale/governance discount'),
    ('TI', 'Tilaknagar Industries', 'TI', 'Spirits (brandy)', 'Yes', 300.30,
     'Branded alcobev, state-regulated; regional concentration (South) similar to UBL exposure'),
    ('GLOBUSSPR', 'Globus Spirits', 'GLOBUSSPR', 'Bulk alcohol / regional IMIL', 'No', 1233.75,
     'Excluded: majority of revenue from bulk alcohol/ENA (commodity), earnings trough distorts multiples'),
    ('PICCADIL', 'Piccadilly Agro Industries', 'PICCADIL', 'Sugar + malt spirits', 'No', 745.45,
     'Excluded: sugar business and small malt-spirit franchise; low comparability'),
]
for code, name, tick, cat, inc, px, why in _meta:
    d = _p[code]
    PEERS.append(dict(
        code=code, name=name, ticker=tick, cat=cat, include=inc, price=px, why=why,
        shares_mn=(_y(code, 'annualOrdinarySharesNumber') or 0) / 1e6,
        debt=(_y(code, 'annualTotalDebt') or 0) / 1e7,
        cash=((_y(code, 'annualCashAndCashEquivalents') or 0) + max(_y(code, 'annualOtherShortTermInvestments') or 0, 0)) / 1e7,
        nci=(_y(code, 'annualMinorityInterest') or 0) / 1e7,
        equity=d.get('BS24_Equity Capital', 0) + d.get('BS24_Reserves', 0),
        fy24_sales=d['FY24_Sales'], fy24_ebitda=d['FY24_Operating Profit'],
        ltm_sales=d['LTM_Sales'], ltm_ebitda=d['LTM_Operating Profit'], ltm_da=d['LTM_Depreciation'],
        ltm_pat=d['LTM_Net Profit'], ltm_eps=d['LTM_EPS in Rs'],
        fy23_sales=None,
    ))
# Piccadilly price: BSE close 30-Sep-2024 (PICCADIL.BO, S20).

GLOBAL = [
    # name, ticker, reporting ccy, price ccy, price 30-Sep-24, fx (reporting per price ccy), shares (mn)
    dict(name='Heineken N.V.', ticker='HEIA.AS', rep='EUR', pxc='EUR', price=79.64, fx=1.0,
         shares=_y('HEIA', 'annualOrdinarySharesNumber', '2023-12-31') / 1e6,
         debt=_y('HEIA', 'annualTotalDebt', '2023-12-31') / 1e6, cash=_y('HEIA', 'annualCashAndCashEquivalents', '2023-12-31') / 1e6,
         nci=_y('HEIA', 'annualMinorityInterest', '2023-12-31') / 1e6, sales=_y('HEIA', 'annualTotalRevenue', '2023-12-31') / 1e6,
         ebitda=_y('HEIA', 'annualEBITDA', '2023-12-31') / 1e6, ni=_y('HEIA', 'annualNetIncomeCommonStockholders', '2023-12-31') / 1e6,
         why='Parent (61.5% owner of UBL); global premium brewer - reference only'),
    dict(name='Anheuser-Busch InBev', ticker='ABI.BR', rep='USD', pxc='EUR', price=59.38, fx=1.1170,
         shares=_y('ABI', 'annualOrdinarySharesNumber', '2023-12-31') / 1e6,
         debt=_y('ABI', 'annualTotalDebt', '2023-12-31') / 1e6, cash=_y('ABI', 'annualCashAndCashEquivalents', '2023-12-31') / 1e6,
         nci=_y('ABI', 'annualMinorityInterest', '2023-12-31') / 1e6, sales=_y('ABI', 'annualTotalRevenue', '2023-12-31') / 1e6,
         ebitda=_y('ABI', 'annualEBITDA', '2023-12-31') / 1e6, ni=_y('ABI', 'annualNetIncomeCommonStockholders', '2023-12-31') / 1e6,
         why='No.2 brewer in India (Budweiser) via unlisted subsidiary; reference only'),
    dict(name='Carlsberg A/S', ticker='CARL-B.CO', rep='DKK', pxc='DKK', price=797.60, fx=1.0,
         shares=_y('CARL', 'annualOrdinarySharesNumber', '2023-12-31') / 1e6,
         debt=_y('CARL', 'annualTotalDebt', '2023-12-31') / 1e6, cash=_y('CARL', 'annualCashAndCashEquivalents', '2023-12-31') / 1e6,
         nci=_y('CARL', 'annualMinorityInterest', '2023-12-31') / 1e6, sales=_y('CARL', 'annualTotalRevenue', '2023-12-31') / 1e6,
         ebitda=_y('CARL', 'annualEBITDA', '2023-12-31') / 1e6, ni=_y('CARL', 'annualNetIncomeCommonStockholders', '2023-12-31') / 1e6,
         why='No.3 brewer in India (Tuborg, Carlsberg) via unlisted subsidiary; CY23 reported loss (Russia exit) - P/E n.m.'),
]
