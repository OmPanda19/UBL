"""Single extraction layer: every model number used in the report is read here, with its cell reference.

Source workbook: United_Breweries_Limited_Model.xlsx (issue #2, cached values, base case active, 59/59 checks pass).
"""
import os
import openpyxl

WB_PATH = os.environ.get('UBL_WB', os.path.join(os.path.dirname(__file__), '..', '..', 'model', 'United_Breweries_Limited_Model.xlsx'))
_wv = openpyxl.load_workbook(WB_PATH, data_only=True)

YEARS = ['FY19', 'FY20', 'FY21', 'FY22', 'FY23', 'FY24', 'FY25', 'FY26', 'FY27', 'FY28', 'FY29', 'FY30', 'FY31', 'FY32', 'FY33', 'FY34']
YCOL = {y: c for y, c in zip(YEARS, 'DEFGHIJKLMNOPQRS')}
DCF_COL = {y: c for y, c in zip(YEARS[6:], 'DEFGHIJKLM')}
HIST = YEARS[:6]
FCST = YEARS[6:]


def lab(y):
    return y + ('A' if y in HIST else 'E')


REG = {}          # key -> dict(sheet, cell, value, label)


def cell(sheet, addr, key=None, label=None):
    v = _wv[sheet][addr].value
    if key:
        REG[key] = dict(sheet=sheet, cell=addr, value=v, label=label or key)
    return v


def series(sheet, row, key, label, years=YEARS, colmap=None):
    colmap = colmap or YCOL
    out = {}
    for y in years:
        a = f'{colmap[y]}{row}'
        v = _wv[sheet][a].value
        out[y] = v
        REG[f'{key}.{y}'] = dict(sheet=sheet, cell=a, value=v, label=f'{label} {lab(y)}')
    return out


# ---------------------------------------------------------------- income statement (IS)
IS = {k: series('IS', r, 'IS.' + k, l) for k, r, l in [
    ('gross', 8, 'Gross revenue'), ('excise', 9, 'Excise duty'), ('ns', 10, 'Net sales'), ('ns_g', 11, 'Net sales growth'),
    ('cogs', 13, 'COGS'), ('gp', 14, 'Gross profit'), ('gm', 15, 'Gross margin'), ('emp', 16, 'Employee costs'),
    ('emp_pct', 17, 'Employee costs % NS'), ('oth', 18, 'Other expenses'), ('oth_pct', 19, 'Other expenses % NS'),
    ('ebitda', 20, 'EBITDA'), ('ebitda_m', 21, 'EBITDA margin'), ('ebitda_g', 22, 'EBITDA growth'), ('da', 23, 'D&A'),
    ('ebit', 24, 'EBIT'), ('ebit_m', 25, 'EBIT margin'), ('oi', 26, 'Other income'), ('fin', 27, 'Finance costs'),
    ('exc', 29, 'Exceptional items'), ('pbt', 30, 'PBT'), ('tax', 31, 'Tax'), ('etr', 32, 'Effective tax rate'),
    ('pat_c', 33, 'PAT (consolidated)'), ('pat', 35, 'PAT attributable'), ('pat_m', 36, 'PAT margin'),
    ('pat_g', 37, 'PAT growth'), ('eps', 40, 'EPS'), ('eps_g', 41, 'EPS growth'), ('dps', 43, 'DPS')]}

BS = {k: series('BS', r, 'BS.' + k, l) for k, r, l in [
    ('ppe', 8, 'PP&E'), ('cwip', 9, 'CWIP'), ('intang', 10, 'Intangibles'), ('ncfin', 11, 'Investments & other NC fin. assets'),
    ('taxa', 12, 'Tax assets'), ('onca', 13, 'Other NC assets'), ('nca', 14, 'Non-current assets'), ('inv', 15, 'Inventories'),
    ('rec', 16, 'Trade receivables'), ('cash', 17, 'Cash'), ('bank', 18, 'Other bank balances'), ('oca', 19, 'Other current assets'),
    ('ahs', 20, 'Assets held for sale'), ('ca', 21, 'Current assets'), ('ta', 22, 'Total assets'), ('eqp', 26, 'Shareholders equity'),
    ('nci', 27, 'NCI'), ('te', 28, 'Total equity'), ('borr', 29, 'Borrowings'), ('lease', 30, 'Lease liabilities'),
    ('oncl', 31, 'Other NC liabilities'), ('pay', 32, 'Trade payables'), ('ocl', 33, 'Other current liabilities'),
    ('tl', 34, 'Total liabilities'), ('tel', 35, 'Total equity & liabilities'), ('netcash', 38, 'Net cash')]}

CF = {k: series('CF', r, 'CF.' + k, l) for k, r, l in [
    ('pbt', 8, 'PBT (CF)'), ('da', 9, 'D&A (CF)'), ('adj', 10, 'Other non-cash'), ('wc', 11, 'Change in WC'), ('tax', 12, 'Taxes paid'),
    ('cfo', 13, 'CFO'), ('capex', 15, 'Capex (CF)'), ('othinv', 16, 'Other investing'), ('cfi', 17, 'CFI'), ('borr', 19, 'Borrowings flow'),
    ('lease', 20, 'Lease principal'), ('int', 21, 'Interest paid'), ('div', 22, 'Dividends paid'), ('cff', 23, 'CFF'),
    ('net', 25, 'Net change in cash'), ('close', 27, 'Closing cash'), ('fcf', 30, 'FCF'), ('cfo_ebitda', 32, 'CFO/EBITDA')]}

RC = {k: series('Rev_Cost', r, 'RC.' + k, l) for k, r, l in [
    ('vol_g', 8, 'Volume growth'), ('vol_idx', 9, 'Volume index'), ('real_g', 10, 'Realisation growth'),
    ('excise_ns', 16, 'Excise per Re1 NS'), ('c_rates', 21, 'Rates & taxes % NS'), ('c_ap', 22, 'Sales promotion % NS'),
    ('c_freight', 23, 'Freight % NS'), ('c_dist', 24, 'Distribution % NS'), ('c_power', 25, 'Power & fuel % NS'),
    ('c_stores', 26, 'Stores % NS'), ('c_rest', 27, 'Other % NS')]}

WC = {k: series('WC', r, 'WC.' + k, l) for k, r, l in [
    ('nwc', 17, 'NWC'), ('d_nwc', 18, 'Change in NWC'), ('nwc_pct', 19, 'NWC % NS'), ('rec_days', 21, 'Receivable days'),
    ('inv_days', 22, 'Inventory days'), ('pay_days', 23, 'Payable days')]}

CX = {k: series('Capex_DA', r, 'CX.' + k, l) for k, r, l in [
    ('capex', 8, 'Capex'), ('capex_pct', 9, 'Capex % NS'), ('da_rate', 20, 'D&A % opening PP&E'), ('capex_da', 22, 'Capex/D&A')]}

HA = {k: series('Hist_Analysis', r, 'HA.' + k, l) for k, r, l in [
    ('roe', 21, 'ROE'), ('roce', 22, 'ROCE'), ('roic', 23, 'ROIC'), ('fat', 29, 'Fixed asset turnover'),
    ('payout', 36, 'Payout'), ('nd_ebitda', 40, 'Net debt/EBITDA')]}

DT = {k: series('Debt_Tax_Equity', r, 'DT.' + k, l) for k, r, l in [('bvps', 35, 'BVPS'), ('div_paid', 28, 'Dividends paid (sched)')]}

# ---------------------------------------------------------------- scalars
S = {}
def sc(key, sheet, addr, label):
    S[key] = cell(sheet, addr, key, label)

for key, sheet, addr, label in [
    ('rating', 'Summary', 'B6', 'Rating'), ('pt', 'Summary', 'B7', '12-month price target (rounded)'), ('cmp', 'Summary', 'B8', 'Share price 30-Sep-2024'),
    ('upside', 'Summary', 'B9', 'Upside/(downside) to PT'), ('mcap', 'Summary', 'B10', 'Market capitalisation'),
    ('range52', 'Summary', 'B11', '52-week range'), ('scenario', 'Summary', 'B12', 'Active scenario'),
    ('v_dcf', 'Summary', 'B17', 'DCF value/share'), ('w_dcf', 'Summary', 'C17', 'DCF weight'), ('c_dcf', 'Summary', 'D17', 'DCF contribution'),
    ('v_pe', 'Summary', 'B18', 'P/E value/share'), ('w_pe', 'Summary', 'C18', 'P/E weight'), ('c_pe', 'Summary', 'D18', 'P/E contribution'),
    ('v_ev', 'Summary', 'B19', 'EV/EBITDA value/share'), ('w_ev', 'Summary', 'C19', 'EV/EBITDA weight'), ('c_ev', 'Summary', 'D19', 'EV/EBITDA contribution'),
    ('blend', 'Summary', 'B20', 'Blended fair value'), ('blend_up', 'Summary', 'E20', 'Blended FV vs CMP'),
    ('pt_raw', 'Summary', 'B21', '12-month PT (unrounded)'), ('pw_dcf', 'Summary', 'B22', 'Probability-weighted DCF'),
    ('ubl_pe_med', 'Summary', 'C22', 'UBL median trailing P/E FY19-24'), ('ubl_pe_ltm', 'Summary', 'D22', 'UBL trailing P/E at CMP'),
    ('ff_scn_lo', 'Summary', 'B26', 'FF DCF scenarios low'), ('ff_scn_hi', 'Summary', 'C26', 'FF DCF scenarios high'),
    ('ff_wg_lo', 'Summary', 'B27', 'FF WACC/g low'), ('ff_wg_hi', 'Summary', 'C27', 'FF WACC/g high'),
    ('ff_gm_lo', 'Summary', 'B28', 'FF growth/margin low'), ('ff_gm_hi', 'Summary', 'C28', 'FF growth/margin high'),
    ('ff_pe_lo', 'Summary', 'B29', 'FF P/E low'), ('ff_pe_hi', 'Summary', 'C29', 'FF P/E high'),
    ('ff_ev_lo', 'Summary', 'B30', 'FF EV/EBITDA low'), ('ff_ev_hi', 'Summary', 'C30', 'FF EV/EBITDA high'),
    ('ff_52_lo', 'Summary', 'B31', '52-week low'), ('ff_52_hi', 'Summary', 'C31', '52-week high'),
    ('pe_fy25', 'Summary', 'E46', 'P/E FY25E at CMP'), ('pe_fy26', 'Summary', 'F46', 'P/E FY26E at CMP'), ('pe_fy27', 'Summary', 'G46', 'P/E FY27E at CMP'),
    ('pe_fy24', 'Summary', 'D46', 'P/E FY24A at CMP'),
    ('eveb_fy24', 'Summary', 'D47', 'EV/EBITDA FY24A at CMP'), ('eveb_fy25', 'Summary', 'E47', 'EV/EBITDA FY25E at CMP'),
    ('eveb_fy26', 'Summary', 'F47', 'EV/EBITDA FY26E at CMP'), ('eveb_fy27', 'Summary', 'G47', 'EV/EBITDA FY27E at CMP'),
    # WACC
    ('rf', 'WACC', 'D16', 'Risk-free rate (10y G-sec, Sep-24 avg)'), ('beta_raw', 'WACC', 'D17', 'Raw beta'), ('r2', 'WACC', 'D18', 'Beta R-squared'),
    ('nobs', 'WACC', 'D19', 'Beta observations'), ('blume', 'WACC', 'D20', 'Blume weight'), ('beta', 'WACC', 'D21', 'Adjusted beta'),
    ('erp', 'WACC', 'D22', 'India total ERP'), ('def_spread', 'WACC', 'D23', 'Sovereign default spread'), ('rf_adj', 'WACC', 'D24', 'Default-free Rf'),
    ('ke', 'WACC', 'D25', 'Cost of equity'), ('ke_alt', 'WACC', 'D29', 'Ke alternative (G-sec + beta x mature ERP)'),
    ('ke_unadj', 'WACC', 'D30', 'Ke unadjusted (double count)'), ('erp_mature', 'WACC', 'D28', 'Mature ERP'),
    ('kd_pre', 'WACC', 'D37', 'Pre-tax cost of debt'), ('kd_post', 'WACC', 'D39', 'Post-tax cost of debt'), ('spread', 'WACC', 'D36', 'Credit spread'),
    ('wd', 'WACC', 'D12', 'Debt weight'), ('we', 'WACC', 'D13', 'Equity weight'), ('debt_wacc', 'WACC', 'D11', 'Debt incl. leases Mar-24'),
    ('wacc', 'WACC', 'D42', 'WACC'), ('tax_stat', 'WACC', 'D38', 'Statutory tax rate'),
    # DCF
    ('g', 'DCF', 'D29', 'Terminal growth'), ('ronic', 'DCF', 'D30', 'Terminal RONIC'), ('ebit_n', 'DCF', 'D31', 'EBIT FY34E'),
    ('nopat_n1', 'DCF', 'D32', 'NOPAT FY35E'), ('reinv_n1', 'DCF', 'D33', 'Terminal reinvestment rate'), ('fcff_n1', 'DCF', 'D34', 'FCFF FY35E'),
    ('tv', 'DCF', 'D35', 'Terminal value Mar-34'), ('df_tv', 'DCF', 'D36', 'TV discount factor'), ('pv_tv', 'DCF', 'D37', 'PV of TV'),
    ('tv_mult', 'DCF', 'D38', 'Implied exit EV/EBITDA'), ('tv_mult_nopat', 'DCF', 'D39', 'Implied exit EV/NOPAT'),
    ('sum_pv', 'DCF', 'D42', 'Sum PV FCFF'), ('ev', 'DCF', 'D43', 'Enterprise value'), ('tv_share', 'DCF', 'D44', 'TV % EV'),
    ('b_cash', 'DCF', 'D45', 'Bridge: cash'), ('b_bank', 'DCF', 'D46', 'Bridge: bank'), ('b_inv', 'DCF', 'D47', 'Bridge: investments'),
    ('b_borr', 'DCF', 'D48', 'Bridge: borrowings'), ('b_lease', 'DCF', 'D49', 'Bridge: leases'), ('b_nci', 'DCF', 'D50', 'Bridge: NCI'),
    ('bridge', 'DCF', 'D51', 'Net adjustments'), ('eq_mar', 'DCF', 'D52', 'Equity value Mar-24'), ('yf', 'DCF', 'D54', 'Year fraction'),
    ('eq_roll', 'DCF', 'D55', 'Equity rolled forward'), ('div_aug', 'DCF', 'D56', 'FY24 dividend paid Aug-24'),
    ('eq_sep', 'DCF', 'D57', 'Equity value Sep-24'), ('shares', 'DCF', 'D58', 'Shares outstanding (mn)'), ('dcf_fv', 'DCF', 'D59', 'DCF fair value/share'),
    ('dcf_up', 'DCF', 'D61', 'DCF vs CMP'), ('dcf_fv12', 'DCF', 'D62', 'DCF 12m forward'), ('dcf_pe25', 'DCF', 'D65', 'Implied P/E FY25E at DCF'),
    ('dcf_pe26', 'DCF', 'D66', 'Implied P/E FY26E at DCF'), ('dcf_ev25', 'DCF', 'D68', 'Implied EV/EBITDA FY25E at DCF'), ('dcf_ev26', 'DCF', 'D69', 'Implied EV/EBITDA FY26E at DCF'),
    ('mkt_ev', 'DCF', 'D74', 'Market-implied EV'), ('mkt_tv', 'DCF', 'D76', 'Market-implied TV'), ('mkt_mult', 'DCF', 'D77', 'Market-implied exit EV/EBITDA'),
    ('mkt_g', 'DCF', 'D78', 'Market-implied perpetual growth'), ('ebitm_34', 'DCF', 'D79', 'EBITDA margin FY34E'),
    # Comps
    ('pe_med', 'Comps', 'Q13', 'Peer median P/E'), ('ev_med', 'Comps', 'R13', 'Peer median EV/EBITDA'), ('evebit_med', 'Comps', 'S13', 'Peer median EV/EBIT'),
    ('evs_med', 'Comps', 'T13', 'Peer median EV/Sales'), ('ubl_pe', 'Comps', 'Q7', 'UBL LTM P/E'), ('ubl_ev', 'Comps', 'R7', 'UBL LTM EV/EBITDA'),
    ('ubl_evebit', 'Comps', 'S7', 'UBL LTM EV/EBIT'), ('ubl_evs', 'Comps', 'T7', 'UBL LTM EV/Sales'), ('prem_pe', 'Comps', 'Q17', 'UBL premium to peer P/E'),
    ('prem_ev', 'Comps', 'R17', 'UBL premium to peer EV/EBITDA'), ('ltm_eps', 'Comps', 'B32', 'UBL LTM EPS'), ('ltm_ebitda', 'Comps', 'B33', 'UBL LTM EBITDA'),
    ('glob_ev_med', 'Comps', 'O28', 'Global brewers median EV/EBITDA'), ('pe_lo', 'Comps', 'B38', 'P/E range low'), ('pe_hi', 'Comps', 'C38', 'P/E range high'),
    ('ev_lo', 'Comps', 'B39', 'EV/EBITDA range low'), ('ev_hi', 'Comps', 'C39', 'EV/EBITDA range high'),
    # Scenarios
    ('scn_bear', 'Scenarios', 'B35', 'Bear DCF'), ('scn_base', 'Scenarios', 'C35', 'Base DCF'), ('scn_bull', 'Scenarios', 'D35', 'Bull DCF'),
    ('scn_bear_up', 'Scenarios', 'B36', 'Bear vs CMP'), ('scn_base_up', 'Scenarios', 'C36', 'Base vs CMP'), ('scn_bull_up', 'Scenarios', 'D36', 'Bull vs CMP'),
    ('checks', 'Checks', 'C5', 'Master check'), ('checks_n', 'Checks', 'D5', 'Checks passed'),
    # quarterly (Hist_Data)
    ('q1_ns', 'Hist_Data', 'G117', 'Q1FY25 net sales'), ('q1_ns_yoy', 'Hist_Data', 'J117', 'Q1FY25 net sales YoY'),
    ('q1_ebitda', 'Hist_Data', 'G118', 'Q1FY25 EBITDA'), ('q1_ebitda_yoy', 'Hist_Data', 'J118', 'Q1FY25 EBITDA YoY'),
    ('q1_margin', 'Hist_Data', 'G125', 'Q1FY25 EBITDA margin'), ('q1_pat', 'Hist_Data', 'G123', 'Q1FY25 net profit'),
    ('q1_pat_yoy', 'Hist_Data', 'J123', 'Q1FY25 net profit YoY'), ('q1fy24_margin', 'Hist_Data', 'I125', 'Q1FY24 EBITDA margin (derived)'),
    ('ltm_ns', 'Hist_Data', 'H117', 'LTM Jun-24 net sales'), ('ltm_pat', 'Hist_Data', 'H123', 'LTM Jun-24 net profit'),
    ('ltm_margin', 'Hist_Data', 'H125', 'LTM Jun-24 EBITDA margin'), ('q1_share', 'Hist_Data', 'I126', 'Q1 share of FY sales'),
    ('ind_cagr', 'Hist_Analysis', 'B50', 'Industry volume CAGR 2019-23'), ('ubl_ns_cagr', 'Hist_Analysis', 'B52', 'UBL NS CAGR FY19-24'),
]:
    sc(key, sheet, addr, label)

# Scenario driver comparisons (Scenarios B14:D24) and engine paths
SCN = {}
for r, k in [(14, 'vol'), (15, 'real'), (16, 'ns_cagr'), (17, 'gm29'), (18, 'emp29'), (19, 'oth29'), (20, 'ebitdam29'), (21, 'capex'),
             (22, 'recd27'), (23, 'g'), (24, 'ronic'), (28, 'ns27'), (29, 'ns29'), (30, 'ebitda29'), (31, 'ebitm27'), (32, 'ebitm29'),
             (34, 'fcff5')]:
    for c, nm in zip('BCD', ['bear', 'base', 'bull']):
        SCN[f'{nm}.{k}'] = cell('Scenarios', f'{c}{r}', f'SCN.{nm}.{k}', f'Scenario {nm} {k}')

ENG = {}
for nm, rows in [('bear', (769, 774)), ('base', (788, 793)), ('bull', (807, 812))]:
    ENG[nm] = {'ns': series('Engine', rows[0], f'ENG.{nm}.ns', f'{nm} net sales', FCST, DCF_COL),
               'ebitda': series('Engine', rows[1], f'ENG.{nm}.ebitda', f'{nm} EBITDA', FCST, DCF_COL)}

DCFS = {k: series('DCF', r, 'DCF.' + k, l, FCST, DCF_COL) for k, r, l in [
    ('ebit', 13, 'EBIT'), ('nopat', 16, 'NOPAT'), ('da', 17, 'D&A add-back'), ('capex', 18, 'Capex (DCF)'), ('dnwc', 19, 'Change in NWC (DCF)'),
    ('fcff', 20, 'FCFF'), ('df', 24, 'Discount factor'), ('pv', 25, 'PV of FCFF')]}

# Sensitivity grid 1 (WACC x g) D9:H13, rows C9:C13, cols D8:H8; grid 3 D27:H31; grid 4 D36:H40
def grid(r0, c_row_vals, hdr_row):
    rows = [cell('Sensitivity', f'C{r0+k}') for k in range(5)]
    cols = [cell('Sensitivity', f'{c}{hdr_row}') for c in 'DEFGH']
    vals = [[cell('Sensitivity', f'{c}{r0+k}', f'SENS.{r0}.{k}.{c}', f'Sensitivity {r0} r{k} {c}') for c in 'DEFGH'] for k in range(5)]
    return dict(rows=rows, cols=cols, vals=vals, r0=r0)

G1 = grid(9, None, 8)     # WACC x g
G2 = grid(18, None, 17)   # g x RONIC
G3 = grid(27, None, 26)   # NS growth x EBITDA margin
G4 = grid(36, None, 35)   # volume x realisation
G5 = grid(45, None, 44)   # capex x margin

# Peers (Comps rows 7, 9-12)
PEERS = []
for r in (7, 9, 10, 11, 12):
    d = {k: cell('Comps', f'{c}{r}', f'COMPS.{r}.{k}', f'Comps row {r} {k}') for k, c in
         [('name', 'A'), ('price', 'E'), ('mcap', 'G'), ('ev', 'K'), ('sales', 'L'), ('ebitda', 'M'), ('pat', 'O'), ('eq', 'P'),
          ('pe', 'Q'), ('eveb', 'R'), ('evebit', 'S'), ('evs', 'T'), ('pb', 'U'), ('m', 'V'), ('roe', 'W'), ('nd', 'X')]}
    PEERS.append(d)
GLOBAL = []
for r in (25, 26, 27):
    GLOBAL.append({k: cell('Comps', f'{c}{r}', f'COMPS.{r}.{k}', f'Global row {r} {k}') for k, c in
                   [('name', 'A'), ('eveb', 'O'), ('evs', 'P'), ('pe', 'Q'), ('m', 'R')]})

PE_HIST = {y: cell('Comps', f'{c}45', f'COMPS.pehist.{y}', f'UBL trailing P/E {y}A') for y, c in zip(HIST, 'BCDEFG')}

assert S['scenario'] == 'Base case', 'Workbook must be saved in the base case'
assert S['checks'] == 'ALL PASS', S['checks']
