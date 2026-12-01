"""Builds the reconstructed UBL equity research model (UBL_Equity_Research_Model_Sep2024.xlsx).

Design rules
- Every forecast number is a formula driven by the Drivers sheet; hardcodes only exist as blue inputs
  on Hist_Data, Drivers, WACC (market data), Comps (peer data) and Checks tolerances.
- Units: Hist_Data in Rs lakh (as reported). All model sheets in Rs crore (1 crore = 100 lakh).
- Columns E:J = FY19A-FY24A (historical), K:T = FY25E-FY34E (forecast) on every time-series sheet.
- No circular references: interest and treasury income are computed on opening balances.
"""
import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.worksheet.properties import PageSetupProperties
import ubl_data as D

import os
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'model', 'UBL_Equity_Research_Model_Sep2024.xlsx')

# ----------------------------------------------------------------------------- style
NAVY, BLUE2, GREY, LGREY, LBLUE, WHITE = '1F3864', '2F5597', 'F2F2F2', 'D9D9D9', 'DEEAF6', 'FFFFFF'
INPUT_FILL = 'FFF9E5'          # pale yellow behind key scenario inputs
FNT = 'Arial'
C_INPUT, C_CALC, C_LINK, C_EXT = '0000FF', '000000', '008000', '7F7F7F'
NUM = '#,##0;(#,##0);"–"'
NUM1 = '#,##0.0;(#,##0.0);"–"'
NUM2 = '#,##0.00;(#,##0.00);"–"'
PCT = '0.0%;(0.0%);"–"'
PCT2 = '0.00%;(0.00%);"–"'
MULT = '0.0"x";(0.0"x");"–"'
DAYS = '0.0;(0.0);"–"'
INT = '0;(0);"–"'
DATE = 'dd-mmm-yy'
thin = Side(style='thin', color='808080')
hair = Side(style='hair', color='A6A6A6')
med = Side(style='medium', color=NAVY)

NH, NF = 6, 10
YEARS = D.HIST_YEARS + D.FCST_YEARS
YLAB = [y + ('A' if i < NH else 'E') for i, y in enumerate(YEARS)]
FIRST_COL = 5           # column E
def col(i):
    return CL(FIRST_COL + i)
HC = [col(i) for i in range(NH)]
FCOLS = [col(NH + j) for j in range(NF)]
LASTC = col(NH + NF - 1)   # T


def f(color=C_CALC, bold=False, italic=False, size=9, underline=None):
    return Font(name=FNT, color=color, bold=bold, italic=italic, size=size, underline=underline)


def kind_color(v):
    if isinstance(v, str) and v.startswith('='):
        return C_LINK if '!' in v else C_CALC
    if isinstance(v, (int, float)):
        return C_INPUT
    return C_CALC


def put(ws, addr, v, fmt=None, bold=False, color=None, italic=False, fill=None, align=None, wrap=False, size=9, border=None):
    c = ws[addr]
    c.value = v
    c.font = f(color or kind_color(v), bold=bold, italic=italic, size=size)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = PatternFill('solid', fgColor=fill)
    if align or wrap:
        c.alignment = Alignment(horizontal=align, vertical='top' if wrap else None, wrap_text=wrap)
    if border:
        c.border = border
    return c


def setup(ws, title, subtitle, units=None, widths=None, tab=None):
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85
    ws.column_dimensions['A'].width = 2
    put(ws, 'B1', title, bold=True, color=NAVY, size=13)
    put(ws, 'B2', subtitle, italic=True, color='595959')
    if units:
        put(ws, 'B3', units, italic=True, color='595959')
    for i in range(1, 30):
        ws.cell(4, i).border = Border(bottom=med) if i >= 2 else Border()
    if widths:
        for k, w in widths.items():
            ws.column_dimensions[k].width = w
    if tab:
        ws.sheet_properties.tabColor = tab


def ts_setup(ws, title, subtitle, units='Rs crore unless stated; FY = year ending 31 March', tab=None, hdr_row=5):
    setup(ws, title, subtitle, units, tab=tab)
    ws.column_dimensions['B'].width = 46
    ws.column_dimensions['C'].width = 9
    ws.column_dimensions['D'].width = 30
    for i in range(NH + NF):
        ws.column_dimensions[col(i)].width = 10.5
    year_header(ws, hdr_row)
    ws.freeze_panes = ws[f'E{hdr_row + 1}']


def year_header(ws, r):
    put(ws, f'B{r}', 'Fiscal year (March)', bold=True, color=WHITE, fill=NAVY)
    put(ws, f'C{r}', 'Unit', bold=True, color=WHITE, fill=NAVY)
    put(ws, f'D{r}', 'Basis / source', bold=True, color=WHITE, fill=NAVY)
    for i, lab in enumerate(YLAB):
        c = put(ws, f'{col(i)}{r}', lab, bold=True, color=WHITE, fill=(BLUE2 if i < NH else NAVY), align='right')
    ws[f'{col(NH)}{r}'].border = Border(left=med)
    put(ws, f'{col(0)}{r-1}', 'Historical (reported)', italic=True, color='595959', size=8)
    put(ws, f'{col(NH)}{r-1}', 'Forecast (analyst estimates)', italic=True, color='595959', size=8)


def section(ws, r, text):
    put(ws, f'B{r}', text, bold=True, color=NAVY)
    for i in range(2, FIRST_COL + NH + NF):
        ws.cell(r, i).border = Border(bottom=thin)


# ----------------------------------------------------------------------------- layout engine
class TS:
    """Time-series sheet built from a spec; rows are assigned before any formula is rendered."""
    registry = {}

    def __init__(self, name, title, subtitle, tab=None, start=7):
        self.name, self.title, self.subtitle, self.tab = name, title, subtitle, tab
        self.items, self.rows, self.start = [], {}, start
        TS.registry[name] = self

    def sec(self, text):
        self.items.append(('sec', text)); return self

    def blank(self):
        self.items.append(('blank',)); return self

    def note(self, text):
        self.items.append(('note', text)); return self

    def line(self, key, label, hist=None, fcst=None, fmt=NUM, unit='Rs cr', basis='', bold=False, top=False, italic=False, keep_blank_hist=False):
        self.items.append(('line', key, label, hist, fcst, fmt, unit, basis, bold, top, italic))
        return self

    def layout(self):
        r = self.start
        for it in self.items:
            if it[0] == 'line':
                self.rows[it[1]] = r
            r += 1
        self.end = r

    def render(self, wb):
        ws = wb.create_sheet(self.name)
        self.ws = ws
        CUR[0] = self.name
        ts_setup(ws, self.title, self.subtitle, tab=self.tab)
        r = self.start
        for it in self.items:
            if it[0] == 'sec':
                section(ws, r, it[1])
            elif it[0] == 'note':
                put(ws, f'B{r}', it[1], italic=True, color='595959', size=8)
            elif it[0] == 'line':
                _, key, label, hist, fcst, fmt, unit, basis, bold, top, italic = it
                put(ws, f'B{r}', label, bold=bold, italic=italic, color=C_CALC)
                put(ws, f'C{r}', unit, italic=True, color='595959', size=8)
                put(ws, f'D{r}', basis, italic=True, color='595959', size=8)
                for i in range(NH):
                    v = hist(i) if callable(hist) else (hist[i] if hist is not None else None)
                    if v is not None:
                        put(ws, f'{col(i)}{r}', v, fmt=fmt, bold=bold, italic=italic)
                for j in range(NF):
                    v = fcst(NH + j) if callable(fcst) else (fcst[j] if fcst is not None else None)
                    if v is not None:
                        put(ws, f'{col(NH + j)}{r}', v, fmt=fmt, bold=bold, italic=italic)
                for i in range(NH + NF):
                    c = ws[f'{col(i)}{r}']
                    b = Border(left=med if i == NH else None, top=thin if top else None)
                    c.border = b
                    if fmt == '@':
                        c.alignment = Alignment(wrap_text=True, vertical='top', horizontal='left')
                        c.font = f(C_EXT, italic=True, size=7)
                if fmt == '@':
                    ws.row_dimensions[r].height = 44
            r += 1
        return ws


def R(sheet, key, i, absolute=False):
    """Reference to row `key` of time-series `sheet` in year index i (0=FY19 .. 15=FY34)."""
    s = TS.registry[sheet]
    c = col(i)
    rr = s.rows[key]
    a = f'${c}${rr}' if absolute else f'{c}{rr}'
    return a if sheet == CUR[0] else f'{sheet}!{a}'


CUR = [None]   # sheet currently being rendered (for local vs cross-sheet refs)


def L(sheet, key, i):
    """Local or cross-sheet reference respecting CUR."""
    return R(sheet, key, i)


def prev(i):
    return i - 1


# scalar named cells (sheet, address)
NM = {}
def N(name):
    sh, a = NM[name]
    return a if sh == CUR[0] else f'{sh}!{a}'


# ============================================================================= DRIVER VALUES
def rep(v, n=10):
    return [v] * n

SCEN = ['Bear', 'Base', 'Bull']
# per-scenario forecast drivers (FY25E..FY34E). Values in decimals.
DRV_SCEN = {
    'vol':  {'Bear': [.035, .04, .04, .04, .035, .035, .035, .035, .035, .035],
             'Base': [.055, .07, .07, .065, .06, .06, .055, .055, .05, .05],
             'Bull': [.07, .09, .09, .085, .08, .075, .07, .065, .06, .06]},
    'real': {'Bear': [.02] + rep(.025, 9),
             'Base': [.035, .04, .04, .04, .04, .035, .035, .035, .035, .035],
             'Bull': [.045, .05, .05, .05, .045, .045, .04, .04, .04, .04]},
    'gm':   {'Bear': [.428, .428] + rep(.43, 8),
             'Base': [.438, .443, .448, .453, .458] + rep(.46, 5),
             'Bull': [.442, .45, .46, .47, .48] + rep(.485, 5)},
    'emp':  {'Bear': [.082, .082, .081] + rep(.08, 7),
             'Base': [.080, .078, .076, .074, .072, .071] + rep(.07, 4),
             'Bull': [.079, .076, .073, .070, .068, .066] + rep(.065, 4)},
    'oth':  {'Bear': [.266, .265, .263] + rep(.26, 7),
             'Base': [.262, .260, .258, .256, .254, .252] + rep(.25, 4),
             'Bull': [.260, .257, .254, .250, .247] + rep(.245, 5)},
    'capex': {'Bear': [.03, .035, .035, .0325] + rep(.03, 6),
              'Base': [.035, .045, .045, .04, .0375, .035, .035, .0325, .0325, .03],
              'Bull': [.04, .05, .05, .045, .04, .04, .0375, .035, .035, .0325]},
    'rec_days': {'Bear': rep(46.0),
                 'Base': [44.0, 40.0, 38.0] + rep(36.0, 7),
                 'Bull': [40.0, 35.0, 33.0] + rep(32.0, 7)},
}
SCALAR_SCEN = {   # bear, base, bull
    'tg':    ('Terminal growth rate (nominal, INR)', [.05, .06, .07], PCT),
    'ronic': ('Return on new invested capital in terminal period', [.15, .20, .25], PCT),
    'prob':  ('Scenario probability (information only - not used in PT)', [.25, .50, .25], PCT),
}


# ============================================================================= TIME-SERIES SPECS
HD, IS, BSs, CFs, RC, WC, CX, DT, HA = ('Hist_Data', 'IS', 'BS', 'CF', 'Rev_Cost', 'WC', 'Capex_DA', 'Debt_Tax_Equity', 'Hist_Analysis')
DRV = 'Drivers'


def g(sheet, key):            # same-year reference helper -> function of i
    return lambda i: '=' + R(sheet, key, i)


def hd(key, div=100):
    return lambda i: f'={R(HD, key, i)}/{div}' if div != 1 else f'={R(HD, key, i)}'


def drv(key):
    return lambda i: f'={R(DRV, key, i)}'


def growth(sheet, key):
    return lambda i: (f'=IFERROR({R(sheet, key, i)}/{R(sheet, key, i-1)}-1,"n.m.")' if i > 0 else None)


def ratio(sheet_a, ka, sheet_b, kb, mult=''):
    return lambda i: f'=IFERROR({R(sheet_a, ka, i)}/{R(sheet_b, kb, i)}{mult},0)'


def build_specs():
    # ---------------------------------------------------------------- Hist_Data (Rs lakh, as reported)
    h = TS(HD, 'Historical financial data - as reported (consolidated)',
           'Source: UBL annual reports (S01-S05). Each year taken from the latest report presenting it (restated comparatives preferred). Blue = hard-coded reported figures.',
           tab='7F7F7F')
    P, B, C = D.PL, D.BS, D.CF
    h.sec('Statement of profit and loss (Rs lakh)')
    h.line('src', 'Source document for this column', hist=[D.COL_SOURCE[y] for y in D.HIST_YEARS], fmt='@', unit='text')
    h.line('rev_gross', 'Revenue from contracts with customers (incl. excise duty)', hist=P['rev_gross'], unit='Rs lakh')
    h.line('other_inc', 'Other income', hist=P['other_inc'], unit='Rs lakh')
    h.line('tot_inc', 'Total income', hist=lambda i: f'={R(HD,"rev_gross",i)}+{R(HD,"other_inc",i)}', unit='Rs lakh', bold=True)
    h.line('mat', 'Cost of materials consumed', hist=P['mat'], unit='Rs lakh')
    h.line('purch', 'Purchase of traded goods / stock-in-trade', hist=P['purch'], unit='Rs lakh')
    h.line('dinv', 'Changes in inventories of FG, WIP and stock-in-trade', hist=P['dinv'], unit='Rs lakh')
    h.line('excise', 'Excise duty on sale of goods', hist=P['excise'], unit='Rs lakh')
    h.line('emp', 'Employee benefits expense (incl. contract employee expense)', hist=P['emp'], unit='Rs lakh',
           basis='FY22-24: 2 lines combined')
    h.line('fin', 'Finance costs', hist=P['fin'], unit='Rs lakh')
    h.line('da', 'Depreciation and amortisation expense', hist=P['da'], unit='Rs lakh')
    h.line('oth', 'Other expenses', hist=P['oth'], unit='Rs lakh')
    h.line('tot_exp', 'Total expenses', hist=lambda i: f'=SUM({col(i)}{TS.registry[HD].rows["mat"]}:{col(i)}{TS.registry[HD].rows["oth"]})', unit='Rs lakh', bold=True)
    h.line('pbt_pre', 'Profit before exceptional items and tax', hist=lambda i: f'={R(HD,"tot_inc",i)}-{R(HD,"tot_exp",i)}', unit='Rs lakh')
    h.line('exc', 'Exceptional items', hist=P['exceptional'], unit='Rs lakh', basis='FY21 net impairment/gain; FY23 TN/AP impairment')
    h.line('pbt', 'Profit before tax', hist=lambda i: f'={R(HD,"pbt_pre",i)}+{R(HD,"exc",i)}', unit='Rs lakh', bold=True)
    h.line('tax_curr', 'Current tax', hist=P['tax_curr'], unit='Rs lakh')
    h.line('tax_def', 'Deferred tax (credit)', hist=P['tax_def'], unit='Rs lakh')
    h.line('tax', 'Total tax expense', hist=lambda i: f'={R(HD,"tax_curr",i)}+{R(HD,"tax_def",i)}', unit='Rs lakh')
    h.line('pat', 'Profit for the year (computed)', hist=lambda i: f'={R(HD,"pbt",i)}-{R(HD,"tax",i)}', unit='Rs lakh', bold=True)
    h.line('pat_rep', 'Profit for the year (as printed in annual report)', hist=P['pat_rep'], unit='Rs lakh', basis='Check value')
    h.line('pat_nci', 'of which: non-controlling interest', hist=P['pat_nci'], unit='Rs lakh')
    h.line('eps_rep', 'Basic EPS as reported', hist=P['eps_rep'], fmt=NUM2, unit='Rs')
    h.line('dps', 'Dividend per share declared for the year', hist=P['dps_decl'], fmt=NUM2, unit='Rs',
           basis='Board reports (paid in following FY)')
    h.blank()
    h.sec('Other expenses - selected components (Rs lakh, consolidated notes)')
    labels = {'rates_taxes': 'Rates and taxes', 'sales_promo': 'Sales promotion expenses', 'freight': 'Outward freight, halting & breakage',
              'distribution': 'Distribution expenses', 'power_fuel': 'Power and fuel', 'stores': 'Consumption of stores and spares'}
    for k, lab in labels.items():
        h.line('ox_' + k, lab, hist=D.OTHEXP[k], unit='Rs lakh')
    h.line('ox_rest', 'All other (rent, repairs, legal, CSR, provisions, misc.)',
           hist=lambda i: f'={R(HD,"oth",i)}-SUM({col(i)}{TS.registry[HD].rows["ox_rates_taxes"]}:{col(i)}{TS.registry[HD].rows["ox_stores"]})', unit='Rs lakh')
    h.blank()
    h.sec('Balance sheet - assets (Rs lakh)')
    bs_a = [('ppe', 'Property, plant & equipment (incl. right-of-use)'), ('cwip', 'Capital work-in-progress'), ('intang', 'Intangible assets'),
            ('goodwill', 'Goodwill on consolidation'), ('nc_inv', 'Non-current investments'), ('nc_ofa', 'Other non-current financial assets'),
            ('ita', 'Income tax assets (net)'), ('dta', 'Deferred tax assets (net)'), ('onca', 'Other non-current assets'),
            ('inventory', 'Inventories'), ('receivables', 'Trade receivables'), ('cash', 'Cash and cash equivalents'),
            ('bank_oth', 'Bank balances other than cash & equivalents'), ('c_ofa', 'Other current financial assets'),
            ('oca', 'Other current assets'), ('ahs', 'Assets held for sale')]
    for k, lab in bs_a:
        h.line('bs_' + k, lab, hist=B[k], unit='Rs lakh')
    h.line('bs_ta', 'Total assets (computed)', hist=lambda i: f'=SUM({col(i)}{TS.registry[HD].rows["bs_ppe"]}:{col(i)}{TS.registry[HD].rows["bs_ahs"]})', unit='Rs lakh', bold=True, top=True)
    h.line('bs_ta_rep', 'Total assets (as printed)', hist=B['total_assets_rep'], unit='Rs lakh', basis='Check value')
    h.blank()
    h.sec('Balance sheet - equity and liabilities (Rs lakh)')
    bs_l = [('share_cap', 'Equity share capital'), ('oth_equity', 'Other equity'), ('nci', 'Non-controlling interest'),
            ('nc_borr', 'Non-current borrowings'), ('nc_lease', 'Non-current lease liabilities'), ('nc_ofl', 'Other non-current financial liabilities'),
            ('nc_prov', 'Non-current provisions'), ('dtl', 'Deferred tax liabilities (net)'), ('c_borr', 'Current borrowings'),
            ('c_lease', 'Current lease liabilities'), ('payables', 'Trade payables (MSME + others)'), ('c_ofl', 'Other current financial liabilities'),
            ('ocl', 'Other current liabilities'), ('c_prov', 'Current provisions')]
    for k, lab in bs_l:
        h.line('bs_' + k, lab, hist=B[k], unit='Rs lakh')
    h.line('bs_tel', 'Total equity and liabilities (computed)', hist=lambda i: f'=SUM({col(i)}{TS.registry[HD].rows["bs_share_cap"]}:{col(i)}{TS.registry[HD].rows["bs_c_prov"]})', unit='Rs lakh', bold=True, top=True)
    h.line('bs_cm', 'Memo: current maturities of LT debt inside other current financial liabilities', hist=B['cm_in_ofl'], unit='Rs lakh',
           basis='Borrowings reconciliation notes (S04/S05)')
    h.blank()
    h.sec('Cash flow statement (Rs lakh, indirect method as reported)')
    h.line('cf_pbt', 'Profit before tax', hist=C['pbt'], unit='Rs lakh')
    h.line('cf_da', 'Depreciation and amortisation', hist=C['da'], unit='Rs lakh')
    h.line('cf_adj', 'Other non-cash adjustments, interest (net)', hist=lambda i: f'={R(HD,"cf_opwc",i)}-{R(HD,"cf_pbt",i)}-{R(HD,"cf_da",i)}', unit='Rs lakh')
    h.line('cf_opwc', 'Operating profit before working capital changes', hist=C['op_before_wc'], unit='Rs lakh', bold=True)
    for k, lab in [('wc_inv', '(Inc)/dec in inventories'), ('wc_rec', '(Inc)/dec in trade receivables'), ('wc_ofa', '(Inc)/dec in other financial assets'),
                   ('wc_oa', '(Inc)/dec in other assets'), ('wc_pay', 'Inc/(dec) in trade payables'), ('wc_ofl', 'Inc/(dec) in other financial liabilities'),
                   ('wc_ocl', 'Inc/(dec) in other current liabilities & provisions')]:
        h.line('cf_' + k, lab, hist=C[k], unit='Rs lakh')
    h.line('cf_wc', 'Total working capital change', hist=lambda i: f'=SUM({col(i)}{TS.registry[HD].rows["cf_wc_inv"]}:{col(i)}{TS.registry[HD].rows["cf_wc_ocl"]})', unit='Rs lakh')
    h.line('cf_tax', 'Direct taxes paid (net of refunds)', hist=C['tax_paid'], unit='Rs lakh')
    h.line('cf_cfo', 'Net cash from operating activities (computed)', hist=lambda i: f'={R(HD,"cf_opwc",i)}+{R(HD,"cf_wc",i)}+{R(HD,"cf_tax",i)}', unit='Rs lakh', bold=True)
    h.line('cf_cfo_rep', 'Net cash from operating activities (as printed)', hist=C['cfo_rep'], unit='Rs lakh', basis='Check value')
    h.line('cf_capex', 'Purchase of PP&E, CWIP, intangibles, capital advances', hist=C['capex'], unit='Rs lakh')
    h.line('cf_othinv', 'Other investing (disposals, deposits, interest received)', hist=C['oth_inv'], unit='Rs lakh')
    h.line('cf_cfi', 'Net cash used in investing activities', hist=lambda i: f'={R(HD,"cf_capex",i)}+{R(HD,"cf_othinv",i)}', unit='Rs lakh', bold=True)
    h.line('cf_borr', 'Borrowings: proceeds less repayments (LT + ST, net)', hist=C['borr_net'], unit='Rs lakh')
    h.line('cf_lease', 'Principal portion of lease liabilities', hist=C['lease_prin'], unit='Rs lakh')
    h.line('cf_int', 'Interest paid', hist=C['int_paid'], unit='Rs lakh', basis='FY24 printed as +598 (see audit)')
    h.line('cf_div', 'Dividends paid (incl. DDT FY19-20)', hist=C['div_paid'], unit='Rs lakh')
    h.line('cf_cff', 'Net cash used in financing activities', hist=lambda i: f'=SUM({col(i)}{TS.registry[HD].rows["cf_borr"]}:{col(i)}{TS.registry[HD].rows["cf_div"]})', unit='Rs lakh', bold=True)
    h.line('cf_net', 'Net change in cash and cash equivalents', hist=lambda i: f'={R(HD,"cf_cfo",i)}+{R(HD,"cf_cfi",i)}+{R(HD,"cf_cff",i)}', unit='Rs lakh')
    h.line('cf_open', 'Opening cash and cash equivalents', hist=C['open_cash'], unit='Rs lakh')
    h.line('cf_close', 'Closing cash and cash equivalents', hist=lambda i: f'={R(HD,"cf_open",i)}+{R(HD,"cf_net",i)}', unit='Rs lakh', bold=True)
    h.line('cf_intinc', 'Memo: interest income (CFO adjustment)', hist=C['int_income'], unit='Rs lakh')
    h.blank()
    h.sec('Operating disclosures')
    h.line('vol_g', 'UBL sales volume growth (disclosed)', hist=[v for v in D.VOLUME_GROWTH], fmt=PCT, unit='%')
    h.line('vol_src', 'Volume disclosure source', hist=D.VOLUME_SRC, fmt='@', unit='text')
    h.line('shares', 'Equity shares outstanding (Re 1 each)', hist=rep(D.SHARES, 6), fmt=NUM, unit='no.', basis='Unchanged FY19-FY24 (SOCE)')

    # ---------------------------------------------------------------- IS
    s = TS(IS, 'Income statement', 'Consolidated. Historical columns link to Hist_Data (green); forecast columns are formulas driven by Drivers and schedules.', tab=NAVY)
    s.sec('Revenue')
    s.line('gross', 'Gross revenue from operations (incl. excise)', hist=hd('rev_gross'), fcst=lambda i: f'={R(IS,"ns",i)}+{R(IS,"excise",i)}')
    s.line('excise', 'Less: excise duty', hist=hd('excise'), fcst=lambda i: f'={R(IS,"ns",i)}*{R(DRV,"excise",i)}', basis='Excise as % of net sales (Drivers)')
    s.line('ns', 'Net sales (net of excise)', hist=lambda i: f'={R(IS,"gross",i)}-{R(IS,"excise",i)}', fcst=g(RC, 'ns'), bold=True, top=True,
           basis='Volume x realisation (Rev_Cost)')
    s.line('ns_g', '  Net sales growth', hist=growth(IS, 'ns'), fcst=growth(IS, 'ns'), fmt=PCT, unit='%', italic=True)
    s.sec('Operating costs')
    s.line('cogs', 'Cost of goods sold (materials + traded goods + inventory change)',
           hist=lambda i: f'=({R(HD,"mat",i)}+{R(HD,"purch",i)}+{R(HD,"dinv",i)})/100',
           fcst=lambda i: f'={R(IS,"ns",i)}*(1-{R(DRV,"gm",i)})', basis='1 - gross margin (Drivers)')
    s.line('gp', 'Gross profit', hist=lambda i: f'={R(IS,"ns",i)}-{R(IS,"cogs",i)}', fcst=lambda i: f'={R(IS,"ns",i)}-{R(IS,"cogs",i)}', bold=True)
    s.line('gm', '  Gross margin (% net sales)', hist=ratio(IS, 'gp', IS, 'ns'), fcst=ratio(IS, 'gp', IS, 'ns'), fmt=PCT, unit='%', italic=True)
    s.line('emp', 'Employee costs (incl. contract labour)', hist=hd('emp'), fcst=lambda i: f'={R(IS,"ns",i)}*{R(DRV,"emp",i)}', basis='% of net sales (Drivers)')
    s.line('emp_pct', '  Employee costs (% net sales)', hist=ratio(IS, 'emp', IS, 'ns'), fcst=ratio(IS, 'emp', IS, 'ns'), fmt=PCT, unit='%', italic=True)
    s.line('oth', 'Other expenses (A&P, freight, power, rates & taxes, etc.)', hist=hd('oth'), fcst=lambda i: f'={R(IS,"ns",i)}*{R(DRV,"oth",i)}', basis='% of net sales (Drivers)')
    s.line('oth_pct', '  Other expenses (% net sales)', hist=ratio(IS, 'oth', IS, 'ns'), fcst=ratio(IS, 'oth', IS, 'ns'), fmt=PCT, unit='%', italic=True)
    ebitda = lambda i: f'={R(IS,"gp",i)}-{R(IS,"emp",i)}-{R(IS,"oth",i)}'
    s.line('ebitda', 'EBITDA (excl. other income)', hist=ebitda, fcst=ebitda, bold=True, top=True)
    s.line('ebitda_m', '  EBITDA margin (% net sales)', hist=ratio(IS, 'ebitda', IS, 'ns'), fcst=ratio(IS, 'ebitda', IS, 'ns'), fmt=PCT, unit='%', italic=True)
    s.line('ebitda_g', '  EBITDA growth', hist=growth(IS, 'ebitda'), fcst=growth(IS, 'ebitda'), fmt=PCT, unit='%', italic=True)
    s.line('da', 'Depreciation & amortisation', hist=hd('da'), fcst=g(CX, 'da'), basis='Capex_DA schedule')
    ebit = lambda i: f'={R(IS,"ebitda",i)}-{R(IS,"da",i)}'
    s.line('ebit', 'EBIT (excl. other income)', hist=ebit, fcst=ebit, bold=True, top=True)
    s.line('ebit_m', '  EBIT margin (% net sales)', hist=ratio(IS, 'ebit', IS, 'ns'), fcst=ratio(IS, 'ebit', IS, 'ns'), fmt=PCT, unit='%', italic=True)
    s.line('oi', 'Other income', hist=hd('other_inc'), fcst=g(DT, 'oi'), basis='Treasury yield x opening cash + non-op income')
    s.line('fin', 'Finance costs', hist=hd('fin'), fcst=g(DT, 'fin'), basis='Kd x opening debt (Debt_Tax_Equity)')
    pbtp = lambda i: f'={R(IS,"ebit",i)}+{R(IS,"oi",i)}-{R(IS,"fin",i)}'
    s.line('pbt_pre', 'Profit before exceptional items and tax', hist=pbtp, fcst=pbtp)
    s.line('exc', 'Exceptional items', hist=hd('exc'), fcst=lambda i: f'={R(DRV,"exc",i)}', basis='None forecast')
    s.line('pbt', 'Profit before tax', hist=lambda i: f'={R(IS,"pbt_pre",i)}+{R(IS,"exc",i)}', fcst=lambda i: f'={R(IS,"pbt_pre",i)}+{R(IS,"exc",i)}', bold=True, top=True)
    s.line('tax', 'Tax expense', hist=hd('tax'), fcst=lambda i: f'={R(IS,"pbt",i)}*{R(DRV,"tax",i)}', basis='Statutory 25.17% (s.115BAA)')
    s.line('etr', '  Effective tax rate', hist=ratio(IS, 'tax', IS, 'pbt'), fcst=ratio(IS, 'tax', IS, 'pbt'), fmt=PCT, unit='%', italic=True)
    pat = lambda i: f'={R(IS,"pbt",i)}-{R(IS,"tax",i)}'
    s.line('pat', 'Profit after tax (consolidated)', hist=pat, fcst=pat, bold=True)
    s.line('nci', 'Less: non-controlling interest', hist=hd('pat_nci'), fcst=lambda i: f'={R(IS,"pat",i)}*{R(DRV,"nci",i)}')
    patp = lambda i: f'={R(IS,"pat",i)}-{R(IS,"nci",i)}'
    s.line('pat_p', 'PAT attributable to shareholders', hist=patp, fcst=patp, bold=True, top=True)
    s.line('pat_m', '  PAT margin (% net sales)', hist=ratio(IS, 'pat_p', IS, 'ns'), fcst=ratio(IS, 'pat_p', IS, 'ns'), fmt=PCT, unit='%', italic=True)
    s.line('pat_g', '  PAT growth', hist=growth(IS, 'pat_p'), fcst=growth(IS, 'pat_p'), fmt=PCT, unit='%', italic=True)
    s.sec('Per share')
    s.line('shares', 'Weighted average shares outstanding', hist=g(DT, 'shares'), fcst=g(DT, 'shares'), fmt=NUM2, unit='mn')
    eps = lambda i: f'={R(IS,"pat_p",i)}*10/{R(IS,"shares",i)}'
    s.line('eps', 'EPS (basic = diluted)', hist=eps, fcst=eps, fmt=NUM2, unit='Rs', bold=True)
    s.line('eps_g', '  EPS growth', hist=growth(IS, 'eps'), fcst=growth(IS, 'eps'), fmt=PCT, unit='%', italic=True)
    s.line('eps_rep', 'Memo: EPS as reported', hist=hd('eps_rep', 1), fmt=NUM2, unit='Rs', italic=True)
    s.line('dps', 'Dividend per share declared for the year', hist=hd('dps', 1), fcst=lambda i: f'={R(IS,"eps",i)}*{R(DRV,"payout",i)}', fmt=NUM2, unit='Rs',
           basis='Payout ratio (Drivers)')

    # ---------------------------------------------------------------- Rev_Cost
    s = TS(RC, 'Revenue build-up and cost structure', 'Net sales = prior year x (1 + volume growth) x (1 + realisation growth). UBL does not disclose absolute volumes; growth rates are from disclosures.', tab=BLUE2)
    s.sec('Volume and realisation')
    s.line('vol_g', 'Sales volume growth', hist=lambda i: f'=IF(ISNUMBER({R(HD,"vol_g",i)}),{R(HD,"vol_g",i)},"n.d.")',
           fcst=drv('vol'), fmt=PCT, unit='%', basis='Disclosed (hist) / Drivers (fcst)')
    s.line('vol_idx', 'Volume index (FY24A = 100)',
           hist=lambda i: (100 if i == NH - 1 else (f'=IFERROR({R(RC,"vol_idx",i+1)}/(1+{R(RC,"vol_g",i+1)}),"n.d.")' if i >= 3 else 'n.d.')),
           fcst=lambda i: f'={R(RC,"vol_idx",i-1)}*(1+{R(RC,"vol_g",i)})', fmt=NUM1, unit='index', basis='FY22A-FY24A back-cast from disclosed growth')
    s.line('real_g', 'Net realisation growth (price + brand/state mix)',
           hist=lambda i: (f'=IF(ISNUMBER({R(RC,"vol_g",i)}),(1+{R(IS,"ns_g",i)})/(1+{R(RC,"vol_g",i)})-1,"n.d.")' if i > 0 else 'n.d.'),
           fcst=drv('real'), fmt=PCT, unit='%', basis='Implied = (1+NS growth)/(1+vol growth)-1')
    s.line('real_idx', 'Realisation index (FY24A = 100)', hist=lambda i: (100 if i == NH - 1 else None),
           fcst=lambda i: f'={R(RC,"real_idx",i-1)}*(1+{R(RC,"real_g",i)})', fmt=NUM1, unit='index')
    s.line('ns', 'Net sales', hist=g(IS, 'ns') if False else (lambda i: f'={R(IS,"ns",i)}'),
           fcst=lambda i: f'={R(RC,"ns",i-1)}*(1+{R(RC,"vol_g",i)})*(1+{R(RC,"real_g",i)})', bold=True, top=True)
    s.line('ns_g', '  Net sales growth', hist=growth(RC, 'ns'), fcst=growth(RC, 'ns'), fmt=PCT, unit='%', italic=True)
    s.line('vol_contrib', '  of which volume contribution', hist=lambda i: (f'=IF(ISNUMBER({R(RC,"vol_g",i)}),{R(RC,"vol_g",i)},"n.d.")' if i > 0 else None),
           fcst=lambda i: f'={R(RC,"vol_g",i)}', fmt=PCT, unit='%', italic=True)
    s.line('real_contrib', '  of which realisation + interaction', hist=lambda i: (f'=IF(ISNUMBER({R(RC,"vol_g",i)}),{R(RC,"ns_g",i)}-{R(RC,"vol_g",i)},"n.d.")' if i > 0 else None),
           fcst=lambda i: f'={R(RC,"ns_g",i)}-{R(RC,"vol_g",i)}', fmt=PCT, unit='%', italic=True)
    s.line('excise_ns', 'Excise duty per Re 1 of net sales', hist=ratio(IS, 'excise', IS, 'ns'), fcst=ratio(IS, 'excise', IS, 'ns'), fmt=NUM2, unit='x',
           basis='Duty burden; state tax hikes raise this')
    s.sec('Cost structure (% of net sales)')
    s.line('c_cogs', 'COGS', hist=ratio(IS, 'cogs', IS, 'ns'), fcst=ratio(IS, 'cogs', IS, 'ns'), fmt=PCT, unit='%')
    s.line('c_emp', 'Employee costs', hist=ratio(IS, 'emp', IS, 'ns'), fcst=ratio(IS, 'emp', IS, 'ns'), fmt=PCT, unit='%')
    s.line('c_oth', 'Other expenses (total)', hist=ratio(IS, 'oth', IS, 'ns'), fcst=ratio(IS, 'oth', IS, 'ns'), fmt=PCT, unit='%')
    for k, lab in [('rates_taxes', '  Rates and taxes'), ('sales_promo', '  Sales promotion (A&P proxy)'), ('freight', '  Outward freight, halting & breakage'),
                   ('distribution', '  Distribution expenses'), ('power_fuel', '  Power and fuel'), ('stores', '  Stores and spares'), ('rest', '  All other')]:
        s.line('c_' + k, lab, hist=(lambda kk: (lambda i: f'=IFERROR({R(HD,"ox_"+kk,i)}/100/{R(IS,"ns",i)},0)'))(k), fmt=PCT, unit='%', italic=True,
               basis='Hist only; forecast at total level')
    s.line('c_ebitda', 'EBITDA margin', hist=ratio(IS, 'ebitda', IS, 'ns'), fcst=ratio(IS, 'ebitda', IS, 'ns'), fmt=PCT, unit='%', bold=True, top=True)

    # ---------------------------------------------------------------- WC
    s = TS(WC, 'Working capital schedule', 'Receivables and other current items scale with gross revenue (state corporations pay duty-inclusive prices); inventory and payables scale with costs.', tab=BLUE2)
    s.sec('Base quantities')
    s.line('gross', 'Gross revenue (incl. excise)', hist=g(IS, 'gross') if False else (lambda i: f'={R(IS,"gross",i)}'), fcst=lambda i: f'={R(IS,"gross",i)}')
    s.line('cogs', 'COGS', hist=lambda i: f'={R(IS,"cogs",i)}', fcst=lambda i: f'={R(IS,"cogs",i)}')
    s.line('cogs_oth', 'COGS + other expenses (payables base)', hist=lambda i: f'={R(IS,"cogs",i)}+{R(IS,"oth",i)}', fcst=lambda i: f'={R(IS,"cogs",i)}+{R(IS,"oth",i)}')
    s.sec('Balances')
    s.line('rec', 'Trade receivables', hist=hd('bs_receivables'), fcst=lambda i: f'={R(DRV,"rec_days",i)}*{R(WC,"gross",i)}/365', basis='Days x gross revenue / 365')
    s.line('inv', 'Inventories', hist=hd('bs_inventory'), fcst=lambda i: f'={R(DRV,"inv_days",i)}*{R(WC,"cogs",i)}/365', basis='Days x COGS / 365')
    s.line('oca', 'Other current assets (incl. other current fin. assets)', hist=lambda i: f'=({R(HD,"bs_oca",i)}+{R(HD,"bs_c_ofa",i)})/100',
           fcst=lambda i: f'={R(DRV,"oca",i)}*{R(WC,"gross",i)}', basis='% gross revenue')
    s.line('pay', 'Trade payables', hist=hd('bs_payables'), fcst=lambda i: f'={R(DRV,"pay_days",i)}*{R(WC,"cogs_oth",i)}/365', basis='Days x (COGS + other exp.) / 365')
    s.line('ocl', 'Other current liabilities & provisions (ex. debt)', hist=lambda i: f'=({R(HD,"bs_c_ofl",i)}-{R(HD,"bs_cm",i)}+{R(HD,"bs_ocl",i)}+{R(HD,"bs_c_prov",i)})/100',
           fcst=lambda i: f'={R(DRV,"ocl",i)}*{R(WC,"gross",i)}', basis='% gross revenue; excludes current maturities of debt')
    nwc = lambda i: f'={R(WC,"rec",i)}+{R(WC,"inv",i)}+{R(WC,"oca",i)}-{R(WC,"pay",i)}-{R(WC,"ocl",i)}'
    s.line('nwc', 'Net working capital', hist=nwc, fcst=nwc, bold=True, top=True)
    s.line('d_nwc', '(Increase)/decrease in NWC - cash flow impact', hist=lambda i: (f'=-({R(WC,"nwc",i)}-{R(WC,"nwc",i-1)})' if i > 0 else None),
           fcst=lambda i: f'=-({R(WC,"nwc",i)}-{R(WC,"nwc",i-1)})')
    s.line('nwc_pct', 'NWC as % of net sales', hist=ratio(WC, 'nwc', IS, 'ns'), fcst=ratio(WC, 'nwc', IS, 'ns'), fmt=PCT, unit='%')
    s.sec('Efficiency ratios')
    s.line('rec_days', 'Receivable days (on gross revenue)', hist=lambda i: f'={R(WC,"rec",i)}/{R(WC,"gross",i)}*365', fcst=lambda i: f'={R(WC,"rec",i)}/{R(WC,"gross",i)}*365', fmt=DAYS, unit='days')
    s.line('inv_days', 'Inventory days (on COGS)', hist=lambda i: f'={R(WC,"inv",i)}/{R(WC,"cogs",i)}*365', fcst=lambda i: f'={R(WC,"inv",i)}/{R(WC,"cogs",i)}*365', fmt=DAYS, unit='days')
    s.line('pay_days', 'Payable days (on COGS + other expenses)', hist=lambda i: f'={R(WC,"pay",i)}/{R(WC,"cogs_oth",i)}*365', fcst=lambda i: f'={R(WC,"pay",i)}/{R(WC,"cogs_oth",i)}*365', fmt=DAYS, unit='days')
    s.line('oca_pct', 'Other current assets (% gross revenue)', hist=ratio(WC, 'oca', WC, 'gross'), fcst=ratio(WC, 'oca', WC, 'gross'), fmt=PCT2, unit='%')
    s.line('ocl_pct', 'Other current liabilities (% gross revenue)', hist=ratio(WC, 'ocl', WC, 'gross'), fcst=ratio(WC, 'ocl', WC, 'gross'), fmt=PCT2, unit='%')
    s.line('rec_days_ns', 'Memo: receivable days on net sales', hist=lambda i: f'={R(WC,"rec",i)}/{R(IS,"ns",i)}*365', fcst=lambda i: f'={R(WC,"rec",i)}/{R(IS,"ns",i)}*365', fmt=DAYS, unit='days', italic=True)

    # ---------------------------------------------------------------- Capex_DA
    s = TS(CX, 'Capital expenditure, fixed assets and depreciation', 'Forecast: all capex and D&A run through PP&E; CWIP and intangibles held at FY24A. D&A = rate x opening PP&E.', tab=BLUE2)
    s.sec('Capital expenditure')
    s.line('capex', 'Capital expenditure (cash)', hist=lambda i: f'=-{R(HD,"cf_capex",i)}/100', fcst=lambda i: f'={R(IS,"ns",i)}*{R(DRV,"capex",i)}', basis='% of net sales (Drivers)')
    s.line('capex_pct', '  Capex (% net sales)', hist=ratio(CX, 'capex', IS, 'ns'), fcst=ratio(CX, 'capex', IS, 'ns'), fmt=PCT, unit='%', italic=True)
    s.sec('PP&E roll-forward (incl. right-of-use assets)')
    s.line('ppe_open', 'Opening PP&E', hist=lambda i: (f'={R(CX,"ppe_close",i-1)}' if i > 0 else None), fcst=lambda i: f'={R(CX,"ppe_close",i-1)}')
    s.line('ppe_add', 'Add: capex', hist=lambda i: (f'={R(CX,"capex",i)}' if i > 0 else None), fcst=lambda i: f'={R(CX,"capex",i)}')
    s.line('ppe_da', 'Less: depreciation & amortisation', hist=lambda i: (f'=-{R(CX,"da",i)}' if i > 0 else None), fcst=lambda i: f'=-{R(CX,"da",i)}')
    s.line('ppe_oth', 'Other movements (CWIP/intangibles, ROU additions, disposals, impairments)',
           hist=lambda i: (f'={R(CX,"ppe_close",i)}-{R(CX,"ppe_open",i)}-{R(CX,"ppe_add",i)}-{R(CX,"ppe_da",i)}' if i > 0 else None), basis='Hist balancing item; nil in forecast')
    s.line('ppe_close', 'Closing PP&E', hist=hd('bs_ppe'), fcst=lambda i: f'={R(CX,"ppe_open",i)}+{R(CX,"ppe_add",i)}+{R(CX,"ppe_da",i)}', bold=True, top=True)
    s.line('cwip', 'Capital work-in-progress', hist=hd('bs_cwip'), fcst=lambda i: f'={R(CX,"cwip",i-1)}', basis='Held flat')
    s.line('intang', 'Intangibles incl. goodwill', hist=lambda i: f'=({R(HD,"bs_intang",i)}+{R(HD,"bs_goodwill",i)})/100', fcst=lambda i: f'={R(CX,"intang",i-1)}', basis='Held flat')
    s.sec('Depreciation')
    s.line('da', 'Depreciation & amortisation', hist=hd('da'), fcst=lambda i: f'={R(DRV,"da_rate",i)}*{R(CX,"ppe_open",i)}', bold=True)
    s.line('da_rate', '  D&A as % of opening PP&E', hist=lambda i: (f'={R(CX,"da",i)}/{R(CX,"ppe_open",i)}' if i > 0 else None),
           fcst=lambda i: f'={R(CX,"da",i)}/{R(CX,"ppe_open",i)}', fmt=PCT, unit='%', italic=True)
    s.line('da_pct', '  D&A as % of net sales', hist=ratio(CX, 'da', IS, 'ns'), fcst=ratio(CX, 'da', IS, 'ns'), fmt=PCT, unit='%', italic=True)
    s.line('capex_da', '  Capex / D&A', hist=ratio(CX, 'capex', CX, 'da'), fcst=ratio(CX, 'capex', CX, 'da'), fmt=MULT, unit='x', italic=True)
    s.line('fat', '  Net sales / (PP&E + CWIP)', hist=lambda i: f'={R(IS,"ns",i)}/({R(CX,"ppe_close",i)}+{R(CX,"cwip",i)})',
           fcst=lambda i: f'={R(IS,"ns",i)}/({R(CX,"ppe_close",i)}+{R(CX,"cwip",i)})', fmt=MULT, unit='x', italic=True)

    # ---------------------------------------------------------------- Debt_Tax_Equity
    s = TS(DT, 'Debt, interest, treasury income, tax, share count and dividends', 'Borrowings follow a minimum-cash revolver (draw if cash would fall below the minimum, repay when surplus). Interest on opening balances avoids circularity.', tab=BLUE2)
    s.sec('Borrowings (incl. current maturities) and leases')
    s.line('borr_open', 'Opening borrowings', hist=lambda i: (f'={R(DT,"borr_close",i-1)}' if i > 0 else None), fcst=lambda i: f'={R(DT,"borr_close",i-1)}')
    s.line('borr_draw', 'Draw / (repayment)', hist=lambda i: (f'={R(DT,"borr_close",i)}-{R(DT,"borr_open",i)}' if i > 0 else None),
           fcst=lambda i: f'=MAX({N("min_cash")}-{R(CFs,"cash_pre",i)},-{R(DT,"borr_open",i)})', basis='Revolver: MAX(min cash - pre-financing cash, -opening)')
    s.line('borr_close', 'Closing borrowings', hist=lambda i: f'=({R(HD,"bs_nc_borr",i)}+{R(HD,"bs_c_borr",i)}+{R(HD,"bs_cm",i)})/100',
           fcst=lambda i: f'={R(DT,"borr_open",i)}+{R(DT,"borr_draw",i)}', bold=True)
    s.line('lease', 'Lease liabilities (current + non-current)', hist=lambda i: f'=({R(HD,"bs_nc_lease",i)}+{R(HD,"bs_c_lease",i)})/100',
           fcst=lambda i: f'={R(DT,"lease",i-1)}', basis='Held flat (additions = repayments)')
    s.line('debt', 'Total debt incl. leases', hist=lambda i: f'={R(DT,"borr_close",i)}+{R(DT,"lease",i)}', fcst=lambda i: f'={R(DT,"borr_close",i)}+{R(DT,"lease",i)}', bold=True, top=True)
    s.line('kd', 'Interest rate on opening debt', hist=lambda i: (f'=IFERROR({R(IS,"fin",i)}/{R(DT,"debt",i-1)},0)' if i > 0 else None),
           fcst=lambda i: f'={N("kd_pre")}', fmt=PCT, unit='%', basis='Hist includes non-debt finance charges; fcst = pre-tax Kd (WACC)')
    s.line('fin', 'Finance costs', hist=hd('fin'), fcst=lambda i: f'={R(DT,"kd",i)}*{R(DT,"debt",i-1)}')
    s.sec('Treasury income')
    s.line('cash_bank', 'Cash & bank balances (closing, from BS)', hist=lambda i: f'={R(BSs,"cash",i)}+{R(BSs,"bank",i)}', fcst=lambda i: f'={R(BSs,"cash",i)}+{R(BSs,"bank",i)}')
    s.line('yield', 'Yield on opening cash & bank balances', hist=lambda i: (f'=IFERROR({R(DT,"int_inc",i)}/{R(DT,"cash_bank",i-1)},0)' if i > 0 else None),
           fcst=drv('yield'), fmt=PCT, unit='%', basis='Hist incl. interest on tax refunds/deposits')
    s.line('int_inc', 'Interest income', hist=hd('cf_intinc'), fcst=lambda i: f'={R(DT,"yield",i)}*{R(DT,"cash_bank",i-1)}')
    s.line('nonop', 'Other non-operating income (scrap, write-backs, royalty, etc.)', hist=lambda i: f'={R(DT,"oi",i)}-{R(DT,"int_inc",i)}',
           fcst=lambda i: f'={R(DRV,"nonop",i)}*{R(IS,"ns",i)}', basis='% of net sales (Drivers)')
    s.line('oi', 'Other income', hist=hd('other_inc'), fcst=lambda i: f'={R(DT,"int_inc",i)}+{R(DT,"nonop",i)}', bold=True, top=True)
    s.sec('Tax')
    s.line('tax_rate', 'Effective tax rate', hist=lambda i: f'={R(IS,"etr",i)}', fcst=lambda i: f'={R(IS,"etr",i)}', fmt=PCT, unit='%')
    s.line('tax_paid', 'Cash taxes (forecast = P&L tax; DTA held flat)', hist=lambda i: f'=-{R(HD,"cf_tax",i)}/100', fcst=lambda i: f'={R(IS,"tax",i)}')
    s.sec('Share count, dividends and equity')
    s.line('shares', 'Shares outstanding', hist=lambda i: f'={R(HD,"shares",i)}/1000000', fcst=lambda i: f'={R(DT,"shares",i-1)}', fmt=NUM2, unit='mn', basis='No dilutive instruments outstanding')
    s.line('dps', 'DPS declared for the year', hist=lambda i: f'={R(IS,"dps",i)}', fcst=lambda i: f'={R(IS,"dps",i)}', fmt=NUM2, unit='Rs')
    s.line('payout', 'Payout ratio (DPS / EPS)', hist=lambda i: f'=IFERROR({R(IS,"dps",i)}/{R(IS,"eps",i)},0)', fcst=lambda i: f'=IFERROR({R(IS,"dps",i)}/{R(IS,"eps",i)},0)', fmt=PCT, unit='%')
    s.line('div_paid', 'Dividends paid in the year (prior-year DPS x shares)', hist=lambda i: f'=-{R(HD,"cf_div",i)}/100',
           fcst=lambda i: f'={R(DT,"dps",i-1)}*{R(DT,"shares",i)}/10', basis='Final dividend paid after AGM (Jul/Aug)')
    s.line('eq_open', 'Opening shareholders equity', hist=lambda i: (f'={R(DT,"eq_close",i-1)}' if i > 0 else None), fcst=lambda i: f'={R(DT,"eq_close",i-1)}')
    s.line('eq_pat', 'Add: PAT attributable', hist=lambda i: (f'={R(IS,"pat_p",i)}' if i > 0 else None), fcst=lambda i: f'={R(IS,"pat_p",i)}')
    s.line('eq_div', 'Less: dividends paid', hist=lambda i: (f'=-{R(DT,"div_paid",i)}' if i > 0 else None), fcst=lambda i: f'=-{R(DT,"div_paid",i)}')
    s.line('eq_oth', 'Other movements (OCI, NCI dividends, DDT)', hist=lambda i: (f'={R(DT,"eq_close",i)}-{R(DT,"eq_open",i)}-{R(DT,"eq_pat",i)}-{R(DT,"eq_div",i)}' if i > 0 else None),
           basis='Hist balancing item; nil in forecast')
    s.line('eq_close', 'Closing shareholders equity', hist=lambda i: f'=({R(HD,"bs_share_cap",i)}+{R(HD,"bs_oth_equity",i)})/100',
           fcst=lambda i: f'={R(DT,"eq_open",i)}+{R(DT,"eq_pat",i)}+{R(DT,"eq_div",i)}', bold=True, top=True)
    s.line('nci_close', 'Non-controlling interest (closing)', hist=hd('bs_nci'), fcst=lambda i: f'={R(DT,"nci_close",i-1)}+{R(IS,"nci",i)}')
    s.line('bvps', 'Book value per share', hist=lambda i: f'={R(DT,"eq_close",i)}*10/{R(DT,"shares",i)}', fcst=lambda i: f'={R(DT,"eq_close",i)}*10/{R(DT,"shares",i)}', fmt=NUM2, unit='Rs')

    # ---------------------------------------------------------------- CF
    s = TS(CFs, 'Cash flow statement', 'Historical = condensed as reported (Hist_Data). Forecast = indirect method; interest received/paid included in CFO; leases held flat.', tab=NAVY)
    s.sec('Operating activities')
    s.line('pbt', 'Profit before tax', hist=hd('cf_pbt'), fcst=lambda i: f'={R(IS,"pbt",i)}')
    s.line('da', 'Depreciation & amortisation', hist=hd('cf_da'), fcst=lambda i: f'={R(IS,"da",i)}')
    s.line('adj', 'Other non-cash items, net interest (hist only)', hist=hd('cf_adj'))
    s.line('wc', 'Change in working capital', hist=hd('cf_wc'), fcst=lambda i: f'={R(WC,"d_nwc",i)}')
    s.line('tax', 'Taxes paid', hist=hd('cf_tax'), fcst=lambda i: f'=-{R(DT,"tax_paid",i)}')
    cfo = lambda i: f'=SUM({col(i)}{TS.registry[CFs].rows["pbt"]}:{col(i)}{TS.registry[CFs].rows["tax"]})'
    s.line('cfo', 'Net cash from operating activities', hist=cfo, fcst=cfo, bold=True, top=True)
    s.sec('Investing activities')
    s.line('capex', 'Capital expenditure', hist=hd('cf_capex'), fcst=lambda i: f'=-{R(CX,"capex",i)}')
    s.line('othinv', 'Other investing (deposits, disposals, interest received)', hist=hd('cf_othinv'))
    cfi = lambda i: f'={R(CFs,"capex",i)}+{R(CFs,"othinv",i)}'
    s.line('cfi', 'Net cash used in investing activities', hist=cfi, fcst=cfi, bold=True, top=True)
    s.sec('Financing activities')
    s.line('borr', 'Borrowings drawn / (repaid)', hist=hd('cf_borr'), fcst=lambda i: f'={R(DT,"borr_draw",i)}')
    s.line('lease', 'Lease principal repaid', hist=hd('cf_lease'))
    s.line('int', 'Interest paid (hist only)', hist=hd('cf_int'))
    s.line('div', 'Dividends paid', hist=hd('cf_div'), fcst=lambda i: f'=-{R(DT,"div_paid",i)}')
    cff = lambda i: f'=SUM({col(i)}{TS.registry[CFs].rows["borr"]}:{col(i)}{TS.registry[CFs].rows["div"]})'
    s.line('cff', 'Net cash used in financing activities', hist=cff, fcst=cff, bold=True, top=True)
    s.sec('Cash reconciliation')
    net = lambda i: f'={R(CFs,"cfo",i)}+{R(CFs,"cfi",i)}+{R(CFs,"cff",i)}'
    s.line('net', 'Net change in cash', hist=net, fcst=net)
    s.line('open', 'Opening cash & cash equivalents', hist=hd('cf_open'), fcst=lambda i: f'={R(CFs,"close",i-1)}')
    s.line('close', 'Closing cash & cash equivalents', hist=lambda i: f'={R(CFs,"open",i)}+{R(CFs,"net",i)}', fcst=lambda i: f'={R(CFs,"open",i)}+{R(CFs,"net",i)}', bold=True, top=True)
    s.line('cash_pre', 'Memo: cash before revolver (open + CFO + CFI + dividends)', fcst=lambda i: f'={R(CFs,"open",i)}+{R(CFs,"cfo",i)}+{R(CFs,"cfi",i)}+{R(CFs,"div",i)}', italic=True)
    s.sec('Free cash flow')
    s.line('fcf', 'Free cash flow (CFO - capex)', hist=lambda i: f'={R(CFs,"cfo",i)}+{R(CFs,"capex",i)}', fcst=lambda i: f'={R(CFs,"cfo",i)}+{R(CFs,"capex",i)}', bold=True)
    s.line('fcf_ps', 'FCF per share', hist=lambda i: f'={R(CFs,"fcf",i)}*10/{R(IS,"shares",i)}', fcst=lambda i: f'={R(CFs,"fcf",i)}*10/{R(IS,"shares",i)}', fmt=NUM2, unit='Rs')
    s.line('cfo_ebitda', 'CFO / EBITDA (cash conversion)', hist=ratio(CFs, 'cfo', IS, 'ebitda'), fcst=ratio(CFs, 'cfo', IS, 'ebitda'), fmt=PCT, unit='%')
    s.line('fcf_pat', 'FCF / PAT', hist=ratio(CFs, 'fcf', IS, 'pat_p'), fcst=ratio(CFs, 'fcf', IS, 'pat_p'), fmt=PCT, unit='%')

    # ---------------------------------------------------------------- BS
    s = TS(BSs, 'Balance sheet', 'Consolidated, condensed. Current maturities of debt (FY19-20) reclassified from other financial liabilities to borrowings. Forecast balances come from schedules.', tab=NAVY)
    s.sec('Assets')
    s.line('ppe', 'Property, plant & equipment (incl. ROU)', hist=hd('bs_ppe'), fcst=lambda i: f'={R(CX,"ppe_close",i)}')
    s.line('cwip', 'Capital work-in-progress', hist=hd('bs_cwip'), fcst=lambda i: f'={R(CX,"cwip",i)}')
    s.line('intang', 'Intangible assets incl. goodwill', hist=lambda i: f'=({R(HD,"bs_intang",i)}+{R(HD,"bs_goodwill",i)})/100', fcst=lambda i: f'={R(CX,"intang",i)}')
    s.line('ncfin', 'Investments & other non-current financial assets', hist=lambda i: f'=({R(HD,"bs_nc_inv",i)}+{R(HD,"bs_nc_ofa",i)})/100', fcst=lambda i: f'={R(BSs,"ncfin",i-1)}', basis='Held flat')
    s.line('taxa', 'Income tax assets & deferred tax assets (net)', hist=lambda i: f'=({R(HD,"bs_ita",i)}+{R(HD,"bs_dta",i)})/100', fcst=lambda i: f'={R(BSs,"taxa",i-1)}', basis='Held flat')
    s.line('onca', 'Other non-current assets (capital advances, deposits)', hist=hd('bs_onca'), fcst=lambda i: f'={R(BSs,"onca",i-1)}', basis='Held flat')
    nca = lambda i: f'=SUM({col(i)}{TS.registry[BSs].rows["ppe"]}:{col(i)}{TS.registry[BSs].rows["onca"]})'
    s.line('nca', 'Total non-current assets', hist=nca, fcst=nca, bold=True, top=True)
    s.line('inv', 'Inventories', hist=hd('bs_inventory'), fcst=lambda i: f'={R(WC,"inv",i)}')
    s.line('rec', 'Trade receivables', hist=hd('bs_receivables'), fcst=lambda i: f'={R(WC,"rec",i)}')
    s.line('cash', 'Cash & cash equivalents', hist=hd('bs_cash'), fcst=lambda i: f'={R(CFs,"close",i)}')
    s.line('bank', 'Other bank balances', hist=hd('bs_bank_oth'), fcst=lambda i: f'={R(BSs,"bank",i-1)}', basis='Held flat (earmarked)')
    s.line('oca', 'Other current assets (incl. other current fin. assets)', hist=lambda i: f'=({R(HD,"bs_oca",i)}+{R(HD,"bs_c_ofa",i)})/100', fcst=lambda i: f'={R(WC,"oca",i)}')
    s.line('ahs', 'Assets held for sale', hist=hd('bs_ahs'), fcst=lambda i: f'={R(BSs,"ahs",i-1)}', basis='Held flat')
    ca = lambda i: f'=SUM({col(i)}{TS.registry[BSs].rows["inv"]}:{col(i)}{TS.registry[BSs].rows["ahs"]})'
    s.line('ca', 'Total current assets', hist=ca, fcst=ca, bold=True, top=True)
    ta = lambda i: f'={R(BSs,"nca",i)}+{R(BSs,"ca",i)}'
    s.line('ta', 'TOTAL ASSETS', hist=ta, fcst=ta, bold=True, top=True)
    s.sec('Equity and liabilities')
    s.line('sc', 'Equity share capital', hist=hd('bs_share_cap'), fcst=lambda i: f'={R(BSs,"sc",i-1)}')
    s.line('oe', 'Other equity (reserves & surplus)', hist=hd('bs_oth_equity'), fcst=lambda i: f'={R(DT,"eq_close",i)}-{R(BSs,"sc",i)}')
    s.line('eqp', 'Equity attributable to shareholders', hist=lambda i: f'={R(BSs,"sc",i)}+{R(BSs,"oe",i)}', fcst=lambda i: f'={R(BSs,"sc",i)}+{R(BSs,"oe",i)}', bold=True)
    s.line('nci', 'Non-controlling interest', hist=hd('bs_nci'), fcst=lambda i: f'={R(DT,"nci_close",i)}')
    s.line('te', 'Total equity', hist=lambda i: f'={R(BSs,"eqp",i)}+{R(BSs,"nci",i)}', fcst=lambda i: f'={R(BSs,"eqp",i)}+{R(BSs,"nci",i)}', bold=True, top=True)
    s.line('borr', 'Borrowings (incl. current maturities)', hist=lambda i: f'={R(DT,"borr_close",i)}', fcst=lambda i: f'={R(DT,"borr_close",i)}')
    s.line('lease', 'Lease liabilities', hist=lambda i: f'={R(DT,"lease",i)}', fcst=lambda i: f'={R(DT,"lease",i)}')
    s.line('oncl', 'Other non-current liabilities & provisions (incl. DTL)', hist=lambda i: f'=({R(HD,"bs_nc_ofl",i)}+{R(HD,"bs_nc_prov",i)}+{R(HD,"bs_dtl",i)})/100',
           fcst=lambda i: f'={R(BSs,"oncl",i-1)}', basis='Held flat')
    s.line('pay', 'Trade payables', hist=hd('bs_payables'), fcst=lambda i: f'={R(WC,"pay",i)}')
    s.line('ocl', 'Other current liabilities & provisions (ex. debt)', hist=lambda i: f'={R(WC,"ocl",i)}', fcst=lambda i: f'={R(WC,"ocl",i)}')
    tl = lambda i: f'=SUM({col(i)}{TS.registry[BSs].rows["borr"]}:{col(i)}{TS.registry[BSs].rows["ocl"]})'
    s.line('tl', 'Total liabilities', hist=tl, fcst=tl, bold=True, top=True)
    tel = lambda i: f'={R(BSs,"te",i)}+{R(BSs,"tl",i)}'
    s.line('tel', 'TOTAL EQUITY AND LIABILITIES', hist=tel, fcst=tel, bold=True, top=True)
    s.line('chk', 'Balance check (assets - equity & liabilities)', hist=lambda i: f'=ROUND({R(BSs,"ta",i)}-{R(BSs,"tel",i)},3)', fcst=lambda i: f'=ROUND({R(BSs,"ta",i)}-{R(BSs,"tel",i)},3)', fmt=NUM2, italic=True)
    s.sec('Memo')
    s.line('netcash', 'Net cash / (net debt) incl. leases', hist=lambda i: f'={R(BSs,"cash",i)}+{R(BSs,"bank",i)}-{R(BSs,"borr",i)}-{R(BSs,"lease",i)}',
           fcst=lambda i: f'={R(BSs,"cash",i)}+{R(BSs,"bank",i)}-{R(BSs,"borr",i)}-{R(BSs,"lease",i)}', bold=True)
    s.line('ic', 'Invested capital (equity + debt - cash & bank)', hist=lambda i: f'={R(BSs,"te",i)}-{R(BSs,"netcash",i)}', fcst=lambda i: f'={R(BSs,"te",i)}-{R(BSs,"netcash",i)}')

    # ---------------------------------------------------------------- Hist_Analysis
    s = TS(HA, 'Historical and forecast financial analysis', 'Ratios computed from the model. FY21 distorted by COVID lockdowns; FY23 by record input-cost inflation; FY24 by Telangana receivable build-up.', tab='548235')
    s.sec('Growth')
    s.line('ns_g', 'Net sales growth', hist=lambda i: f'={R(IS,"ns_g",i)}' if i > 0 else None, fcst=lambda i: f'={R(IS,"ns_g",i)}', fmt=PCT, unit='%')
    s.line('vol_g', '  Volume growth', hist=lambda i: f'={R(RC,"vol_g",i)}', fcst=lambda i: f'={R(RC,"vol_g",i)}', fmt=PCT, unit='%')
    s.line('real_g', '  Realisation growth', hist=lambda i: f'={R(RC,"real_g",i)}', fcst=lambda i: f'={R(RC,"real_g",i)}', fmt=PCT, unit='%')
    s.line('ebitda_g', 'EBITDA growth', hist=lambda i: f'={R(IS,"ebitda_g",i)}' if i > 0 else None, fcst=lambda i: f'={R(IS,"ebitda_g",i)}', fmt=PCT, unit='%')
    s.line('eps_g', 'EPS growth', hist=lambda i: f'={R(IS,"eps_g",i)}' if i > 0 else None, fcst=lambda i: f'={R(IS,"eps_g",i)}', fmt=PCT, unit='%')
    s.sec('Profitability')
    for k, lab in [('gm', 'Gross margin'), ('ebitda_m', 'EBITDA margin'), ('ebit_m', 'EBIT margin'), ('pat_m', 'PAT margin')]:
        s.line(k, lab, hist=(lambda kk: lambda i: f'={R(IS,kk,i)}')(k), fcst=(lambda kk: lambda i: f'={R(IS,kk,i)}')(k), fmt=PCT, unit='%')
    s.line('ebitda_ps', 'EBITDA per share', hist=lambda i: f'={R(IS,"ebitda",i)}*10/{R(IS,"shares",i)}', fcst=lambda i: f'={R(IS,"ebitda",i)}*10/{R(IS,"shares",i)}', fmt=NUM2, unit='Rs')
    s.line('ap', 'Sales promotion (% net sales)', hist=lambda i: f'={R(RC,"c_sales_promo",i)}', fmt=PCT, unit='%')
    s.sec('Returns (on average balances)')
    roe = lambda i: (f'=IFERROR({R(IS,"pat_p",i)}/AVERAGE({R(BSs,"eqp",i-1)},{R(BSs,"eqp",i)}),0)' if i > 0 else None)
    s.line('roe', 'Return on equity (ROE)', hist=roe, fcst=roe, fmt=PCT, unit='%')
    roce = lambda i: (f'=IFERROR({R(IS,"ebit",i)}/AVERAGE({R(BSs,"te",i-1)}+{R(BSs,"borr",i-1)}+{R(BSs,"lease",i-1)},{R(BSs,"te",i)}+{R(BSs,"borr",i)}+{R(BSs,"lease",i)}),0)' if i > 0 else None)
    s.line('roce', 'ROCE (pre-tax EBIT / avg capital employed)', hist=roce, fcst=roce, fmt=PCT, unit='%')
    roic = lambda i: (f'=IFERROR({R(IS,"ebit",i)}*(1-{N("tax_stat")})/AVERAGE({R(BSs,"ic",i-1)},{R(BSs,"ic",i)}),0)' if i > 0 else None)
    s.line('roic', 'ROIC (post-tax EBIT / avg invested capital ex-cash)', hist=roic, fcst=roic, fmt=PCT, unit='%')
    s.sec('Working capital and asset efficiency')
    for k, lab, fm in [('rec_days', 'Receivable days (gross revenue)', DAYS), ('inv_days', 'Inventory days (COGS)', DAYS), ('pay_days', 'Payable days (COGS + other exp.)', DAYS), ('nwc_pct', 'NWC (% net sales)', PCT)]:
        s.line(k, lab, hist=(lambda kk: lambda i: f'={R(WC,kk,i)}')(k), fcst=(lambda kk: lambda i: f'={R(WC,kk,i)}')(k), fmt=fm, unit='days' if fm == DAYS else '%')
    s.line('fat', 'Fixed asset turnover', hist=lambda i: f'={R(CX,"fat",i)}', fcst=lambda i: f'={R(CX,"fat",i)}', fmt=MULT, unit='x')
    s.sec('Cash generation and capital allocation')
    s.line('cfo_ebitda', 'CFO / EBITDA', hist=lambda i: f'={R(CFs,"cfo_ebitda",i)}', fcst=lambda i: f'={R(CFs,"cfo_ebitda",i)}', fmt=PCT, unit='%')
    s.line('fcf', 'Free cash flow (CFO - capex)', hist=lambda i: f'={R(CFs,"fcf",i)}', fcst=lambda i: f'={R(CFs,"fcf",i)}')
    s.line('fcf_pat', 'FCF / PAT', hist=lambda i: f'={R(CFs,"fcf_pat",i)}', fcst=lambda i: f'={R(CFs,"fcf_pat",i)}', fmt=PCT, unit='%')
    s.line('capex_pct', 'Capex (% net sales)', hist=lambda i: f'={R(CX,"capex_pct",i)}', fcst=lambda i: f'={R(CX,"capex_pct",i)}', fmt=PCT, unit='%')
    s.line('capex_da', 'Capex / D&A', hist=lambda i: f'={R(CX,"capex_da",i)}', fcst=lambda i: f'={R(CX,"capex_da",i)}', fmt=MULT, unit='x')
    s.line('payout', 'Dividend payout (DPS / EPS)', hist=lambda i: f'={R(DT,"payout",i)}', fcst=lambda i: f'={R(DT,"payout",i)}', fmt=PCT, unit='%')
    s.line('div_cf', 'Dividends paid / FCF', hist=lambda i: f'=IFERROR({R(DT,"div_paid",i)}/{R(CFs,"fcf",i)},0)', fcst=lambda i: f'=IFERROR({R(DT,"div_paid",i)}/{R(CFs,"fcf",i)},0)', fmt=PCT, unit='%')
    s.sec('Liquidity and leverage')
    s.line('netcash', 'Net cash / (net debt) incl. leases', hist=lambda i: f'={R(BSs,"netcash",i)}', fcst=lambda i: f'={R(BSs,"netcash",i)}')
    s.line('nd_ebitda', 'Net debt / EBITDA (negative = net cash)', hist=lambda i: f'=-{R(BSs,"netcash",i)}/{R(IS,"ebitda",i)}', fcst=lambda i: f'=-{R(BSs,"netcash",i)}/{R(IS,"ebitda",i)}', fmt=MULT, unit='x')
    s.line('cur_ratio', 'Current ratio', hist=lambda i: f'={R(BSs,"ca",i)}/({R(BSs,"pay",i)}+{R(BSs,"ocl",i)}+{R(BSs,"borr",i)})',
           fcst=lambda i: f'={R(BSs,"ca",i)}/({R(BSs,"pay",i)}+{R(BSs,"ocl",i)}+{R(BSs,"borr",i)})', fmt=MULT, unit='x', basis='Borrowings treated as current')
    s.line('int_cov', 'Interest cover (EBIT / finance costs)', hist=lambda i: f'=IFERROR({R(IS,"ebit",i)}/{R(IS,"fin",i)},0)', fcst=lambda i: f'=IFERROR({R(IS,"ebit",i)}/{R(IS,"fin",i)},0)', fmt=MULT, unit='x')

    for t in TS.registry.values():
        t.layout()


# ============================================================================= DRIVERS (custom layout, registered for R())
class Reg:
    def __init__(self, name):
        self.name, self.rows = name, {}
        TS.registry[name] = self


DRIVER_LIST = [
    # key, label, fmt, mode, hist link fn, single value (or 'hold'/'avg3'), short rationale
    ('vol', 'Sales volume growth', PCT, 'scen', lambda i: R(RC, 'vol_g', i), None,
     'Industry ~3.5% CAGR CY19-23 (S14 vs S05); mgmt sees high-single-digit category growth (S06); Q1FY25 +5% despite elections'),
    ('real', 'Net realisation growth (price + mix)', PCT, 'scen', lambda i: R(RC, 'real_g', i), None,
     'FY24 implied +6.4%, FY23 -1.9% (state mix), Q1FY25 ~+3.8%; state-controlled pricing; premium +44% in Q1FY25 (S06)'),
    ('gm', 'Gross margin (% net sales)', PCT, 'scen', lambda i: R(IS, 'gm', i), None,
     'FY19 53.6% -> FY24 42.7% on barley/glass inflation & low bottle returns; Q1FY25 +247bp YoY (S06)'),
    ('emp', 'Employee costs (% net sales)', PCT, 'scen', lambda i: R(IS, 'emp_pct', i), None,
     'FY24 8.0%; mgmt investing in capabilities (S06); operating leverage thereafter'),
    ('oth', 'Other expenses (% net sales)', PCT, 'scen', lambda i: R(IS, 'oth_pct', i), None,
     'FY24 26.2%; step-up in fridges/A&P (S06) offset by freight & distribution efficiencies'),
    ('capex', 'Capex (% net sales)', PCT, 'scen', lambda i: R(CX, 'capex_pct', i), None,
     'FY22-24 2.1-3.0%; capacity in ~10 states is No.1 priority, fridges to triple (S06)'),
    ('rec_days', 'Receivable days (on gross revenue)', DAYS, 'scen', lambda i: R(WC, 'rec_days', i), None,
     'FY24 46 days on Telangana dues (~Rs900cr, S06) vs 31-35 days FY22-23'),
    ('excise', 'Excise duty (x net sales)', NUM2, 'hold', lambda i: R(RC, 'excise_ns', i), None,
     'Held at FY24A ratio; only affects gross revenue and duty-linked working capital'),
    ('da_rate', 'D&A (% opening PP&E)', PCT, 'avg3', lambda i: (R(CX, 'da_rate', i) if i > 0 else None), None,
     'Average FY22A-FY24A (11.1-11.6%)'),
    ('inv_days', 'Inventory days (on COGS)', DAYS, 'input', lambda i: R(WC, 'inv_days', i), 110.0,
     'FY24 107, FY19-23 ex-COVID 117-127; 110 assumes partial normalisation of glass-bottle stock'),
    ('pay_days', 'Payable days (on COGS + other exp.)', DAYS, 'input', lambda i: R(WC, 'pay_days', i), 48.0,
     'FY19-24 range 39-68 (FY21 COVID outlier); FY24 51'),
    ('oca', 'Other current assets (% gross revenue)', PCT2, 'hold', lambda i: R(WC, 'oca_pct', i), None, 'Held at FY24A'),
    ('ocl', 'Other current liabilities (% gross revenue)', PCT2, 'hold', lambda i: R(WC, 'ocl_pct', i), None, 'Held at FY24A (statutory dues, deposits, provisions)'),
    ('tax', 'Effective tax rate', PCT, 'stat', lambda i: R(IS, 'etr', i), None, 'Statutory 25.17% (S01 tax note); FY24A ETR 25.5%'),
    ('payout', 'Dividend payout (DPS / EPS)', PCT, 'input', lambda i: R(DT, 'payout', i), 0.65, '"circa 65% payout" for FY23 and FY24 (S01, S02)'),
    ('yield', 'Yield on opening cash & bank', PCT, 'input', lambda i: (R(DT, 'yield', i) if i > 0 else None), 0.065, 'RBI repo 6.50% (S20); hist yield inflated by tax-refund interest'),
    ('nonop', 'Non-interest other income (% net sales)', PCT2, 'avg3', lambda i: f'IFERROR({R(DT,"nonop",i)}/{R(IS,"ns",i)},0)', None, 'Average FY22A-FY24A'),
    ('nci', 'NCI share of PAT', PCT2, 'avg3', lambda i: f'IFERROR({R(IS,"nci",i)}/{R(IS,"pat",i)},0)', None, 'Average FY22A-FY24A (subsidiary minorities)'),
    ('exc', 'Exceptional items (Rs cr)', NUM, 'input', lambda i: R(IS, 'exc', i), 0.0, 'None forecast (no visibility)'),
]


def build_drivers(wb):
    reg = Reg(DRV)
    ws = wb.create_sheet(DRV)
    CUR[0] = DRV
    setup(ws, 'Forecast drivers and scenario control', 'Every forecast in the model is driven from this sheet. Blue = input, black = formula, green = link. Change E5 to switch scenario.',
          'Live row = active scenario (CHOOSE). Historical columns show actuals for context.', tab='C00000')
    ws.column_dimensions['B'].width = 46
    ws.column_dimensions['C'].width = 9
    ws.column_dimensions['D'].width = 60
    for i in range(NH + NF):
        ws.column_dimensions[col(i)].width = 9.5
    put(ws, 'B5', 'ACTIVE SCENARIO  (1 = Bear, 2 = Base, 3 = Bull)', bold=True, color=NAVY)
    put(ws, 'E5', 2, fmt='0', bold=True, fill=INPUT_FILL)
    ws['E5'].border = Border(left=thin, right=thin, top=thin, bottom=thin)
    put(ws, 'F5', '=CHOOSE($E$5,"Bear case","Base case","Bull case")', bold=True)
    NM['scen'] = (DRV, '$E$5')
    NM['scen_name'] = (DRV, '$F$5')
    year_header(ws, 8)
    ws.freeze_panes = 'E9'
    r = 10
    for key, label, fmt, mode, hfn, val, why in DRIVER_LIST:
        section(ws, r, label)
        put(ws, f'D{r}', why, italic=True, color='595959', size=8)
        live = r + 1
        reg.rows[key] = live
        put(ws, f'B{live}', 'Live (active scenario)', bold=True)
        put(ws, f'C{live}', 'live', italic=True, color='595959', size=8)
        for i in range(NH):
            ref = hfn(i)
            if ref:
                put(ws, f'{col(i)}{live}', f'={ref}', fmt=fmt)
        if mode == 'scen':
            rows = {}
            for k, sc in enumerate(SCEN):
                rr = live + 1 + k
                rows[sc] = rr
                put(ws, f'B{rr}', f'  {sc} case', color='404040')
                for j, v in enumerate(DRV_SCEN[key][sc]):
                    c = put(ws, f'{col(NH+j)}{rr}', v, fmt=fmt)
                    if sc == 'Base':
                        c.fill = PatternFill('solid', fgColor=INPUT_FILL)
            for j in range(NF):
                cc = col(NH + j)
                put(ws, f'{cc}{live}', f'=CHOOSE($E$5,{cc}{rows["Bear"]},{cc}{rows["Base"]},{cc}{rows["Bull"]})', fmt=fmt, bold=True)
            r = live + 5
        else:
            rr = live + 1
            put(ws, f'B{rr}', '  All scenarios', color='404040')
            for j in range(NF):
                cc = col(NH + j)
                if mode == 'hold':
                    v = f'=${col(NH-1)}${live}'
                elif mode == 'avg3':
                    v = f'=AVERAGE(${col(NH-3)}${live}:${col(NH-1)}${live})'
                elif mode == 'stat':
                    v = '=' + 'TAXSTAT'
                else:
                    v = val
                if v == '=TAXSTAT':
                    v = None  # filled after scalar table is placed
                if v is not None:
                    put(ws, f'{cc}{rr}', v, fmt=fmt)
                put(ws, f'{cc}{live}', f'={cc}{rr}', fmt=fmt, bold=True)
            reg.rows[key + '_all'] = rr
            r = live + 3
        for i in range(NH + NF):
            ws[f'{col(i)}{live}'].border = Border(left=med if i == NH else None)
    # ---------------- scalar per-scenario table
    r += 1
    section(ws, r, 'Valuation drivers by scenario')
    r += 1
    for k, h in zip(['E', 'F', 'G', 'H'], ['Bear', 'Base', 'Bull', 'Live']):
        put(ws, f'{k}{r}', h, bold=True, color=WHITE, fill=NAVY, align='right')
    r += 1
    for key, (label, vals, fm) in SCALAR_SCEN.items():
        put(ws, f'B{r}', label)
        for k, v in zip(['E', 'F', 'G'], vals):
            put(ws, f'{k}{r}', v, fmt=fm)
        put(ws, f'H{r}', f'=CHOOSE($E$5,E{r},F{r},G{r})', fmt=fm, bold=True)
        NM[key] = (DRV, f'$H${r}')
        NM[key + '_bear'], NM[key + '_base'], NM[key + '_bull'] = (DRV, f'$E${r}'), (DRV, f'$F${r}'), (DRV, f'$G${r}')
        r += 1
    put(ws, f'D{r-3}', 'g: RBI 4% CPI target + ~2% real; well below India nominal GDP growth', italic=True, color='595959', size=8)
    put(ws, f'D{r-2}', 'RONIC: ROIC ~9% FY24A, ~13% FY20A, ~26% FY34E in base; terminal fades toward 20%', italic=True, color='595959', size=8)
    # ---------------- other scalars
    r += 1
    section(ws, r, 'Other model inputs')
    r += 1
    others = [
        ('tax_stat', 'Statutory corporate tax rate (s.115BAA: 22% + 10% surcharge + 4% cess)', 0.2517, PCT2, 'S01 tax reconciliation note'),
        ('min_cash', 'Minimum operating cash balance (Rs cr)', 150.0, NUM, 'Analyst judgement: ~FY24A cash of Rs129cr'),
        ('val_date', 'Valuation date (information cutoff)', datetime.date(2024, 9, 30), DATE, 'Project cutoff'),
        ('bs_date', 'Latest audited balance sheet date', datetime.date(2024, 3, 31), DATE, 'S01 (H1FY25 BS not published before cutoff)'),
        ('w_dcf', 'Valuation weight: DCF (FCFF)', 0.70, PCT, 'Primary method - margins at cyclical trough'),
        ('w_pe', 'Valuation weight: P/E (peer median, LTM)', 0.15, PCT, 'Cross-check'),
        ('w_ev', 'Valuation weight: EV/EBITDA (peer median, LTM)', 0.15, PCT, 'Cross-check'),
        ('thr_ow', 'Rating threshold: Overweight if upside to PT >', 0.15, PCT, 'Analyst rating framework'),
        ('thr_uw', 'Rating threshold: Underweight if upside to PT <', -0.15, PCT, 'Analyst rating framework'),
    ]
    for key, label, v, fm, src in others:
        put(ws, f'B{r}', label)
        put(ws, f'E{r}', v, fmt=fm)
        put(ws, f'D{r}', src, italic=True, color='595959', size=8)
        NM[key] = (DRV, f'$E${r}')
        r += 1
    # fill the tax driver with the statutory rate link
    trow = reg.rows['tax_all']
    for j in range(NF):
        put(ws, f'{col(NH+j)}{trow}', f'={NM["tax_stat"][1]}', fmt=PCT)
    reg.end = r
    return ws


# ============================================================================= WACC
def build_wacc(wb):
    ws = wb.create_sheet('WACC')
    CUR[0] = 'WACC'
    setup(ws, 'Cost of capital (WACC)', 'CAPM cost of equity with a regression beta; market-value weights at the 30-Sep-2024 cutoff.', 'Rates in % p.a.; values in Rs crore', tab='7030A0')
    for k, w in {'B': 52, 'C': 14, 'D': 14, 'E': 13, 'F': 13, 'G': 70}.items():
        ws.column_dimensions[k].width = w
    rows = [
        ('sec', 'Market data at valuation date'),
        ('val_date', 'Valuation date', f'={N("val_date")}', DATE, 'Drivers'),
        ('cmp', 'UBL share price (NSE close, 30-Sep-2024)', D.CMP, NUM2, 'S10 Yahoo Finance UBL.NS daily close'),
        ('shares_mn', 'Shares outstanding (mn)', f'={R(DT,"shares",NH-1)}', NUM2, 'Debt_Tax_Equity (S01 SOCE: 264,405,149)'),
        ('mcap', 'Market capitalisation (Rs cr)', None, NUM, 'Price x shares'),
        ('debt', 'Debt incl. lease liabilities, 31-Mar-2024 (Rs cr)', f'={R(BSs,"borr",NH-1)}+{R(BSs,"lease",NH-1)}', NUM, 'BS (latest audited)'),
        ('wd', 'Debt / (debt + equity) - market weights', None, PCT2, ''),
        ('we', 'Equity / (debt + equity) - market weights', None, PCT2, ''),
        ('blank',),
        ('sec', 'Cost of equity (CAPM)'),
        ('rf', 'Risk-free rate: India 10-year G-sec yield (Sep-2024 average)', 0.068325, PCT2, 'S11 OECD/FRED INDIRLTLT01STM, Sep-2024 = 6.8325%'),
        ('beta_raw', 'Raw beta: 60 monthly returns vs Nifty 50 (Oct-19 to Sep-24)', None, NUM2, 'SLOPE of regression table below (S10 prices)'),
        ('r2', 'Regression R-squared', None, NUM2, 'Low R2 is typical for consumer staples; adjust toward 1'),
        ('nobs', 'Number of monthly observations', None, INT, ''),
        ('blume', 'Blume adjustment: weight on raw beta', 0.67, NUM2, 'Standard Blume (1971) 2/3 raw + 1/3 market'),
        ('beta', 'Adjusted beta (used)', None, NUM2, 'Adjusted = w x raw + (1 - w) x 1.0'),
        ('erp', 'Equity risk premium for India (total ERP = mature 4.12% + country 2.68%)', 0.06804258551892428, PCT2, 'S12 Damodaran country ERP, July-2024 update: India total ERP 6.80%'),
        ('def_spread', 'Less: India sovereign default spread embedded in the G-sec yield (Baa3)', 0.020679214707827093, PCT2, 'S12 Damodaran July-2024 rating-based default spread'),
        ('rf_adj', 'Default-free INR rate = G-sec yield - default spread', None, PCT2, 'Damodaran local-currency method: avoids counting country risk twice'),
        ('ke', 'Cost of equity = default-free Rf + beta x total ERP', None, PCT2, 'Base case'),
        ('blank',),
        ('sec', 'Cost of equity - cross-checks (not used)'),
        ('erp_mature', 'Mature-market ERP (implied S&P 500)', 0.0412, PCT2, 'S12'),
        ('ke_alt', 'Ke = G-sec yield + beta x mature ERP (alternative consistent method)', None, PCT2, 'Country risk carried by the G-sec yield instead of the ERP'),
        ('ke_unadj', 'Ke = G-sec yield + beta x total ERP (double-counts sovereign risk)', None, PCT2, 'Upper bound; covered by sensitivity grid 1'),
        ('erp_jan', 'India total ERP, Damodaran Jan-2024 update', 0.07814384852085662, PCT2, 'S13'),
        ('ke_jan', 'Ke using Jan-2024 ERP (default-free Rf)', None, PCT2, 'Earlier, higher-ERP estimate'),
        ('ke_orig', 'Original workbook cost of equity (Rf 7%, Rm 17.6%, beta 0.74)', 0.148153603631062, PCT2, 'S21 - Rm unsourced; implies 10.6% ERP'),
        ('blank',),
        ('sec', 'Cost of debt'),
        ('spread', 'Credit spread over G-sec (AA+/AAA corporate, analyst)', 0.01, PCT2, 'Analyst judgement; immaterial (debt <0.2% of capital)'),
        ('kd_pre', 'Pre-tax cost of debt', None, PCT2, 'Rf + spread; also used for forecast interest'),
        ('tax', 'Tax rate', f'={N("tax_stat")}', PCT2, 'Drivers'),
        ('kd_post', 'Post-tax cost of debt', None, PCT2, ''),
        ('blank',),
        ('sec', 'Weighted average cost of capital'),
        ('wacc', 'WACC', None, PCT2, 'Market weights; UBL is net cash, so WACC ~ Ke'),
    ]
    r = 6
    pos = {}
    for it in rows:
        if it[0] == 'sec':
            put(ws, f'B{r}', it[1], bold=True, color=NAVY)
            for c in 'BCDEFG':
                ws[f'{c}{r}'].border = Border(bottom=thin)
        elif it[0] == 'blank':
            pass
        else:
            key, label, v, fm, src = it
            pos[key] = r
            put(ws, f'B{r}', label)
            if v is not None:
                put(ws, f'E{r}', v, fmt=fm)
            put(ws, f'G{r}', src, italic=True, color='595959', size=8)
            ws[f'E{r}'].number_format = fm
        r += 1
    NM.update({('w_' + k if k in ('tax', 'debt') else k): ('WACC', f'$E${pos[k]}') for k in pos})
    # data table
    r0 = r + 2
    put(ws, f'B{r0-1}', 'Beta regression data: month-end closes (S10). Simple monthly price returns.', bold=True, color=NAVY)
    for c, h in zip('BCDEF', ['Month-end (last trading day)', 'UBL close (Rs)', 'Nifty 50 close', 'UBL return', 'Nifty 50 return']):
        put(ws, f'{c}{r0}', h, bold=True, color=WHITE, fill=NAVY, align='center')
    data = D.MONTHLY
    for k, (dt, pu, pn) in enumerate(data):
        rr = r0 + 1 + k
        put(ws, f'B{rr}', datetime.datetime.strptime(dt, '%Y-%m-%d').date(), fmt=DATE, color=C_INPUT)
        put(ws, f'C{rr}', round(pu, 2), fmt=NUM2)
        put(ws, f'D{rr}', round(pn, 2), fmt=NUM2)
        if k > 0:
            put(ws, f'E{rr}', f'=C{rr}/C{rr-1}-1', fmt=PCT)
            put(ws, f'F{rr}', f'=D{rr}/D{rr-1}-1', fmt=PCT)
    r1, r2 = r0 + 3, r0 + len(data)   # skip Aug-19 and Sep-19 first return -> 60 returns Oct-19..Sep-24
    yr, xr = f'E{r1}:E{r2}', f'F{r1}:F{r2}'
    put(ws, f'E{pos["beta_raw"]}', f'=SLOPE({yr},{xr})', fmt=NUM2)
    put(ws, f'E{pos["r2"]}', f'=RSQ({yr},{xr})', fmt=NUM2)
    put(ws, f'E{pos["nobs"]}', f'=COUNT({yr})', fmt=INT)
    put(ws, f'E{pos["beta"]}', f'=E{pos["blume"]}*E{pos["beta_raw"]}+(1-E{pos["blume"]})*1', fmt=NUM2)
    put(ws, f'E{pos["rf_adj"]}', f'=E{pos["rf"]}-E{pos["def_spread"]}', fmt=PCT2)
    put(ws, f'E{pos["ke"]}', f'=E{pos["rf_adj"]}+E{pos["beta"]}*E{pos["erp"]}', fmt=PCT2, bold=True)
    put(ws, f'E{pos["ke_alt"]}', f'=E{pos["rf"]}+E{pos["beta"]}*E{pos["erp_mature"]}', fmt=PCT2)
    put(ws, f'E{pos["ke_unadj"]}', f'=E{pos["rf"]}+E{pos["beta"]}*E{pos["erp"]}', fmt=PCT2)
    put(ws, f'E{pos["ke_jan"]}', f'=E{pos["rf_adj"]}+E{pos["beta"]}*E{pos["erp_jan"]}', fmt=PCT2)
    put(ws, f'E{pos["mcap"]}', f'=E{pos["cmp"]}*E{pos["shares_mn"]}/10', fmt=NUM)
    put(ws, f'E{pos["wd"]}', f'=E{pos["debt"]}/(E{pos["debt"]}+E{pos["mcap"]})', fmt=PCT2)
    put(ws, f'E{pos["we"]}', f'=1-E{pos["wd"]}', fmt=PCT2)
    put(ws, f'E{pos["kd_pre"]}', f'=E{pos["rf"]}+E{pos["spread"]}', fmt=PCT2)
    put(ws, f'E{pos["kd_post"]}', f'=E{pos["kd_pre"]}*(1-E{pos["tax"]})', fmt=PCT2)
    put(ws, f'E{pos["wacc"]}', f'=E{pos["we"]}*E{pos["ke"]}+E{pos["wd"]}*E{pos["kd_post"]}', fmt=PCT2, bold=True)
    ws[f'E{pos["wacc"]}'].fill = PatternFill('solid', fgColor=LBLUE)
    NM['beta_rng'] = ('WACC', f'{yr}')
    ws.freeze_panes = 'C6'
    return ws


# ============================================================================= DCF
DCFR = {}
def dc(j):          # DCF/Engine year column for forecast year j (0 = FY25E)
    return col(j)


def ti(j):          # time-series index for forecast year j
    return NH + j


def build_dcf(wb):
    ws = wb.create_sheet('DCF')
    CUR[0] = 'DCF'
    setup(ws, 'Discounted cash flow valuation (FCFF)', 'Explicit forecast FY25E-FY34E (10 years) + value-driver terminal value. Cash flows discounted to 31-Mar-2024 (mid-year), equity rolled forward to 30-Sep-2024.',
          'Rs crore unless stated', tab='C00000')
    ws.column_dimensions['B'].width = 52
    ws.column_dimensions['C'].width = 9
    ws.column_dimensions['D'].width = 34
    for j in range(NF + 2):
        ws.column_dimensions[col(j)].width = 10.5
    r = 6
    put(ws, f'B{r}', 'Fiscal year (March)', bold=True, color=WHITE, fill=NAVY)
    for c in 'CD':
        put(ws, f'{c}{r}', '', fill=NAVY)
    for j in range(NF):
        put(ws, f'{dc(j)}{r}', D.FCST_YEARS[j] + 'E', bold=True, color=WHITE, fill=NAVY, align='right')
    ws.freeze_panes = 'E7'
    r = 7

    def row(key, label, fn, fmt=NUM, bold=False, top=False, basis='', unit='Rs cr'):
        nonlocal r
        DCFR[key] = r
        put(ws, f'B{r}', label, bold=bold)
        put(ws, f'C{r}', unit, italic=True, color='595959', size=8)
        put(ws, f'D{r}', basis, italic=True, color='595959', size=8)
        for j in range(NF):
            v = fn(j)
            if v is not None:
                put(ws, f'{dc(j)}{r}', v, fmt=fmt, bold=bold)
                if top:
                    ws[f'{dc(j)}{r}'].border = Border(top=thin)
        r += 1

    def sec(t):
        nonlocal r
        put(ws, f'B{r}', t, bold=True, color=NAVY)
        for k in range(2, 5 + NF):
            ws.cell(r, k).border = Border(bottom=thin)
        r += 1

    sec('Free cash flow to the firm')
    row('ns', 'Net sales', lambda j: f'={R(IS,"ns",ti(j))}')
    row('ns_g', '  growth', lambda j: f'={R(IS,"ns_g",ti(j))}', PCT, unit='%')
    row('ebitda', 'EBITDA (excl. other income)', lambda j: f'={R(IS,"ebitda",ti(j))}')
    row('ebitda_m', '  EBITDA margin', lambda j: f'={dc(j)}{DCFR["ebitda"]}/{dc(j)}{DCFR["ns"]}', PCT, unit='%')
    row('da', 'Less: D&A', lambda j: f'=-{R(IS,"da",ti(j))}')
    row('ebit', 'EBIT (operating; other income excluded - cash valued separately)', lambda j: f'={dc(j)}{DCFR["ebitda"]}+{dc(j)}{DCFR["da"]}', bold=True, top=True)
    row('ebit_m', '  EBIT margin', lambda j: f'={dc(j)}{DCFR["ebit"]}/{dc(j)}{DCFR["ns"]}', PCT, unit='%')
    row('t', 'Tax rate on EBIT', lambda j: f'={R(DRV,"tax",ti(j))}', PCT, unit='%')
    row('nopat', 'NOPAT = EBIT x (1 - t)', lambda j: f'={dc(j)}{DCFR["ebit"]}*(1-{dc(j)}{DCFR["t"]})', bold=True)
    row('add_da', 'Add: D&A', lambda j: f'=-{dc(j)}{DCFR["da"]}')
    row('capex', 'Less: capex', lambda j: f'=-{R(CX,"capex",ti(j))}')
    row('dnwc', 'Less: increase in net working capital', lambda j: f'={R(WC,"d_nwc",ti(j))}')
    row('fcff', 'Free cash flow to firm (FCFF)', lambda j: f'={dc(j)}{DCFR["nopat"]}+{dc(j)}{DCFR["add_da"]}+{dc(j)}{DCFR["capex"]}+{dc(j)}{DCFR["dnwc"]}', bold=True, top=True)
    row('reinv', '  Reinvestment rate (net capex + NWC) / NOPAT', lambda j: f'=IFERROR(-({dc(j)}{DCFR["add_da"]}+{dc(j)}{DCFR["capex"]}+{dc(j)}{DCFR["dnwc"]})/{dc(j)}{DCFR["nopat"]},0)', PCT, unit='%')
    sec('Discounting (to 31-Mar-2024, mid-year convention)')
    row('per', 'Discount period (years)', lambda j: (0.5 if j == 0 else f'={dc(j-1)}{r}+1'), NUM2, unit='yrs', basis='Cash flows assumed mid-year')
    row('df', 'Discount factor at WACC', lambda j: f'=1/(1+{N("wacc")})^{dc(j)}{DCFR["per"]}', '0.0000', unit='x')
    row('pv', 'PV of FCFF', lambda j: f'={dc(j)}{DCFR["fcff"]}*{dc(j)}{DCFR["df"]}', bold=True)
    last = dc(NF - 1)
    first = dc(0)
    r += 1
    # scalar blocks in column E (value) with label in B
    def sc(key, label, v, fmt=NUM, bold=False, basis='', fill=None):
        nonlocal r
        DCFR[key] = r
        put(ws, f'B{r}', label, bold=bold)
        put(ws, f'D{r}', basis, italic=True, color='595959', size=8)
        c = put(ws, f'E{r}', v, fmt=fmt, bold=bold, fill=fill)
        NM['dcf_' + key] = ('DCF', f'$E${r}')
        r += 1
    sec('Terminal value (value-driver formula: FCFF = NOPAT x (1 - g / RONIC))')
    sc('wacc', 'WACC', f'={N("wacc")}', PCT2, basis='WACC sheet')
    sc('g', 'Terminal growth (g)', f'={N("tg")}', PCT2, basis='Drivers (scenario)')
    sc('ronic', 'RONIC', f'={N("ronic")}', PCT2, basis='Drivers (scenario)')
    sc('ebit_n', 'EBIT FY34E', f'={last}{DCFR["ebit"]}')
    sc('nopat_n1', 'NOPAT FY35E = EBIT FY34E x (1 + g) x (1 - t)', f'=E{DCFR["ebit_n"]}*(1+E{DCFR["g"]})*(1-{last}{DCFR["t"]})')
    sc('reinv_n1', 'Terminal reinvestment rate = g / RONIC', f'=E{DCFR["g"]}/E{DCFR["ronic"]}', PCT)
    sc('fcff_n1', 'FCFF FY35E', f'=E{DCFR["nopat_n1"]}*(1-E{DCFR["reinv_n1"]})')
    sc('tv', 'Terminal value at 31-Mar-2034', f'=E{DCFR["fcff_n1"]}/(E{DCFR["wacc"]}-E{DCFR["g"]})', bold=True)
    sc('df_tv', 'Discount factor (10.0 years)', f'=1/(1+E{DCFR["wacc"]})^({last}{DCFR["per"]}+0.5)', '0.0000')
    sc('pv_tv', 'PV of terminal value', f'=E{DCFR["tv"]}*E{DCFR["df_tv"]}', bold=True)
    sc('tv_mult', 'Implied exit EV / EBITDA FY34E', f'=E{DCFR["tv"]}/{last}{DCFR["ebitda"]}', MULT)
    sc('tv_mult_fwd', 'Implied exit EV / NOPAT FY35E', f'=E{DCFR["tv"]}/E{DCFR["nopat_n1"]}', MULT)
    r += 1
    sec('Enterprise value to equity value bridge')
    sc('sum_pv', 'Sum of PV of FCFF (FY25E-FY34E)', f'=SUM({first}{DCFR["pv"]}:{last}{DCFR["pv"]})')
    sc('ev', 'Enterprise value (31-Mar-2024 basis)', f'=E{DCFR["sum_pv"]}+E{DCFR["pv_tv"]}', bold=True)
    sc('tv_share', '  Terminal value as % of EV', f'=E{DCFR["pv_tv"]}/E{DCFR["ev"]}', PCT)
    sc('cash', 'Add: cash & cash equivalents (31-Mar-24)', f'={R(BSs,"cash",NH-1)}', basis='BS FY24A')
    sc('bank', 'Add: other bank balances', f'={R(BSs,"bank",NH-1)}')
    sc('inv', 'Add: non-current investments', f'={R(HD,"bs_nc_inv",NH-1)}/100')
    sc('borr', 'Less: borrowings', f'=-{R(BSs,"borr",NH-1)}')
    sc('lease', 'Less: lease liabilities', f'=-{R(BSs,"lease",NH-1)}')
    sc('nci', 'Less: non-controlling interest (book value)', f'=-{R(BSs,"nci",NH-1)}')
    sc('bridge', 'Net adjustments', f'=SUM(E{DCFR["cash"]}:E{DCFR["nci"]})', bold=True)
    sc('eq_mar', 'Equity value at 31-Mar-2024', f'=E{DCFR["ev"]}+E{DCFR["bridge"]}', bold=True)
    sc('ke', 'Cost of equity', f'={N("ke")}', PCT2)
    sc('yf', 'Year fraction 31-Mar-24 to valuation date', f'=({N("val_date")}-{N("bs_date")})/365', '0.000')
    sc('eq_roll', 'Equity value rolled forward at Ke', f'=E{DCFR["eq_mar"]}*(1+E{DCFR["ke"]})^E{DCFR["yf"]}')
    sc('div', 'Less: FY24 final dividend paid Jul/Aug-2024 (Rs10/share)', f'=-{R(DT,"div_paid",NH)}', basis='Paid before cutoff (AGM 1-Aug-24)')
    sc('eq_sep', 'Equity value at 30-Sep-2024', f'=E{DCFR["eq_roll"]}+E{DCFR["div"]}', bold=True)
    sc('shares', 'Shares outstanding (mn)', f'={R(DT,"shares",NH-1)}', NUM2)
    sc('fv', 'DCF fair value per share (Rs)', f'=E{DCFR["eq_sep"]}*10/E{DCFR["shares"]}', NUM, bold=True, fill=LBLUE)
    sc('cmp', 'Current market price (30-Sep-2024)', f'={N("cmp")}', NUM2)
    sc('updown', 'Upside / (downside) to fair value', f'=E{DCFR["fv"]}/E{DCFR["cmp"]}-1', PCT, bold=True)
    sc('fv12', '12-month forward DCF value (Sep-2025) = FV x (1+Ke) - FY25E DPS', f'=E{DCFR["fv"]}*(1+E{DCFR["ke"]})-{R(IS,"dps",NH)}', NUM)
    r += 1
    sec('Implied multiples at DCF fair value')
    sc('pe25', 'P/E FY25E', f'=E{DCFR["fv"]}/{R(IS,"eps",NH)}', MULT)
    sc('pe26', 'P/E FY26E', f'=E{DCFR["fv"]}/{R(IS,"eps",NH+1)}', MULT)
    sc('ev_sep', 'Implied EV at fair value (equity at 30-Sep-24 less Mar-24 net adjustments)', f'=E{DCFR["eq_sep"]}-E{DCFR["bridge"]}')
    sc('eveb25', 'EV / EBITDA FY25E', f'=E{DCFR["ev_sep"]}/{R(IS,"ebitda",NH)}', MULT)
    sc('eveb26', 'EV / EBITDA FY26E', f'=E{DCFR["ev_sep"]}/{R(IS,"ebitda",NH+1)}', MULT)
    r += 1
    sec('Reverse DCF - what the share price implies')
    sc('mcap', 'Market capitalisation at CMP', f'={N("mcap")}')
    sc('eq_mar_mkt', 'Implied equity value at 31-Mar-24 = (mcap + dividend paid) / (1+Ke)^t', f'=(E{DCFR["mcap"]}-E{DCFR["div"]})/(1+E{DCFR["ke"]})^E{DCFR["yf"]}')
    sc('ev_mkt', 'Implied enterprise value (31-Mar-24 basis)', f'=E{DCFR["eq_mar_mkt"]}-E{DCFR["bridge"]}')
    sc('pvtv_mkt', 'Implied PV of terminal value (market EV - PV of explicit FCFF)', f'=E{DCFR["ev_mkt"]}-E{DCFR["sum_pv"]}')
    sc('tv_mkt', 'Implied terminal value at 31-Mar-2034', f'=E{DCFR["pvtv_mkt"]}/E{DCFR["df_tv"]}')
    sc('mult_mkt', 'Implied exit EV / EBITDA FY34E', f'=E{DCFR["tv_mkt"]}/{last}{DCFR["ebitda"]}', MULT)
    A = f'(E{DCFR["ebit_n"]}*(1-{last}{DCFR["t"]}))'
    RR = f'E{DCFR["ronic"]}'
    TV = f'E{DCFR["tv_mkt"]}'
    W = f'E{DCFR["wacc"]}'
    a = f'({A}/{RR})'
    b = f'({A}/{RR}-{A}-{TV})'
    c = f'({TV}*{W}-{A})'
    sc('g_mkt', 'Implied perpetual growth (value-driver formula, base RONIC)', f'=IFERROR((-{b}-SQRT({b}^2-4*{a}*{c}))/(2*{a}),"n.m.")', PCT2, bold=True,
       basis='Solves TV = EBIT(1+g)(1-t)(1-g/RONIC)/(WACC-g)')
    sc('ebitm_mkt', 'Memo: FY34E EBITDA margin in model', f'={last}{DCFR["ebitda_m"]}', PCT)
    return ws


# ============================================================================= ENGINE + SENSITIVITY
def dref(key, j=None, absolute=True):
    """Reference to a DCF cell. j=None -> scalar in column E; else forecast column."""
    c = 'E' if j is None else dc(j)
    a = f'${c}${DCFR[key]}' if absolute else f'{c}{DCFR[key]}'
    return a if CUR[0] == 'DCF' else f'DCF!{a}'


def nosh(a):
    return a.split('!')[-1]


def fv_closed(w, g, ronic, tv_mult=None):
    pv = f'SUMPRODUCT({dref("fcff",0)}:{nosh(dref("fcff",NF-1))},1/(1+{w})^{dref("per",0)}:{nosh(dref("per",NF-1))})'
    tn = f'({dref("per",NF-1)}+0.5)'
    if tv_mult is None:
        tv = f'{dref("ebit_n")}*(1+{g})*(1-{dref("t",NF-1)})*(1-{g}/{ronic})/({w}-{g})'
    else:
        tv = f'{tv_mult}*{dref("ebitda",NF-1)}'
    eq = f'(({pv})+({tv})/(1+{w})^{tn}+{dref("bridge")})*(1+{dref("ke")}+({w}-{dref("wacc")}))^{dref("yf")}+{dref("div")}'
    return f'=({eq})*10/{dref("shares")}'


ENG_ROWS = ['ns', 'ebitda', 'capex', 'da', 'ppe', 'nwc', 'fcff', 'pv']
SCN_ROWS = ['ns', 'gross', 'cogs', 'emp', 'oth', 'ebitda', 'capex', 'da', 'ppe', 'rec', 'inv', 'oca', 'pay', 'ocl', 'nwc', 'fcff', 'pv']


def build_sens_engine(wb):
    sens = wb.create_sheet('Sensitivity')
    eng = wb.create_sheet('Engine')
    # ---------------- Sensitivity layout
    CUR[0] = 'Sensitivity'
    setup(sens, 'Sensitivity analysis', 'Value per share (Rs) at 30-Sep-2024. Grids 1, 2 and 6 are closed-form on the DCF cash flows; grids 3-5 re-run a full FCFF engine per cell (Engine sheet). All grids are centred on the live scenario.',
          'Shaded cell = live model output (checked on Checks sheet)', tab='C00000')
    for k, w in {'B': 44, 'C': 11, 'D': 11, 'E': 11, 'F': 11, 'G': 11, 'H': 11, 'I': 11, 'J': 4, 'K': 60}.items():
        sens.column_dimensions[k].width = w
    grids = [
        ('g1', 'Grid 1 - WACC vs terminal growth (DCF)', 'closed', 'WACC (row)', [-.01, -.005, 0, .01, .02], 'Terminal growth (col)', [-.01, -.005, 0, .005, .01], PCT2, PCT2),
        ('g2', 'Grid 2 - Terminal growth vs terminal RONIC (DCF)', 'closed2', 'Terminal growth (row)', [-.01, -.005, 0, .005, .01], 'RONIC (col)', [-.05, -.025, 0, .05, .10], PCT2, PCT2),
        ('g3', 'Grid 3 - Net sales growth vs EBITDA margin (all forecast years)', 'eng', 'Delta net sales growth p.a. via volume (row)', [-.03, -.015, 0, .015, .03], 'Delta EBITDA margin (col)', [-.02, -.01, 0, .01, .02], PCT, PCT),
        ('g4', 'Grid 4 - Volume growth vs realisation growth', 'eng', 'Delta volume growth p.a. (row)', [-.02, -.01, 0, .01, .02], 'Delta realisation growth p.a. (col)', [-.02, -.01, 0, .01, .02], PCT, PCT),
        ('g5', 'Grid 5 - Capex intensity vs EBITDA margin', 'eng', 'Delta capex % of net sales (row)', [-.01, -.005, 0, .005, .01], 'Delta EBITDA margin (col)', [-.02, -.01, 0, .01, .02], PCT, PCT),
        ('g6', 'Grid 6 - Exit EV/EBITDA multiple vs WACC (cross-check to perpetuity method)', 'mult', 'WACC (row)', [-.01, -.005, 0, .01, .02], 'Exit EV/EBITDA FY34E (col)', [25.0, 30.0, 35.0, 40.0, 45.0], PCT2, MULT),
    ]
    GL = {}
    r = 6
    for gid, title, typ, rlab, rd, clab, cd, rf, cf in grids:
        put(sens, f'B{r}', title, bold=True, color=NAVY)
        for c in 'BCDEFGHI':
            sens[f'{c}{r}'].border = Border(bottom=thin)
        put(sens, f'B{r+1}', clab + ': delta / value', italic=True, color='595959', size=8)
        put(sens, f'B{r+2}', rlab, italic=True, color='595959', size=8)
        put(sens, f'C{r+2}', 'Delta', bold=True, color=WHITE, fill=NAVY, align='center')
        put(sens, f'D{r+2}', 'Value', bold=True, color=WHITE, fill=NAVY, align='center')
        cols = 'EFGHI'
        GL[gid] = dict(r=r, typ=typ, rows=[r + 3 + k for k in range(5)], cols=cols, rd=rd, cd=cd)
        for k, c in enumerate(cols):
            put(sens, f'{c}{r+1}', cd[k], fmt=cf)
        r += 9
    # ---------------- Engine
    CUR[0] = 'Engine'
    setup(eng, 'Calculation engine for sensitivities and scenarios', 'Each block re-computes FCFF and DCF value for one parameter set. Variant (0,0,0,0) must equal the DCF sheet; each scenario block must equal the full model when that scenario is live.',
          'Rs crore; columns E:N = FY25E-FY34E; O = PV of TV; P = value per share (Rs)', tab='7F7F7F')
    eng.column_dimensions['B'].width = 40
    eng.column_dimensions['C'].width = 9
    for j in range(NF + 2):
        eng.column_dimensions[col(j)].width = 10
    hdr = 6
    put(eng, f'B{hdr}', 'Row / year', bold=True, color=WHITE, fill=NAVY)
    for j in range(NF):
        put(eng, f'{dc(j)}{hdr}', D.FCST_YEARS[j] + 'E', bold=True, color=WHITE, fill=NAVY, align='right')
    put(eng, f'O{hdr}', 'PV of TV', bold=True, color=WHITE, fill=NAVY, align='right')
    put(eng, f'P{hdr}', 'Rs/share', bold=True, color=WHITE, fill=NAVY, align='right')
    eng.freeze_panes = 'E7'
    er = [hdr + 2]
    tax = lambda j: R(DRV, 'tax', ti(j))
    g_ = N('tg'); ron = N('ronic')

    def variant(title, dvol, dreal, dm, dcap):
        r0 = er[0]
        put(eng, f'B{r0}', title, bold=True, color=NAVY)
        for c, v, lab in zip('EFGH', [dvol, dreal, dm, dcap], ['dVol', 'dReal', 'dMargin', 'dCapex']):
            put(eng, f'{c}{r0}', v, fmt=PCT)
        put(eng, f'I{r0}', '<- dVol | dReal | dMargin | dCapex', italic=True, color='595959', size=8)
        rr = {k: r0 + 1 + n for n, k in enumerate(ENG_ROWS)}
        labels = {'ns': 'Net sales', 'ebitda': 'EBITDA', 'capex': 'Capex', 'da': 'D&A', 'ppe': 'PP&E (closing)', 'nwc': 'Net working capital', 'fcff': 'FCFF', 'pv': 'PV of FCFF'}
        for k in ENG_ROWS:
            put(eng, f'B{rr[k]}', '  ' + labels[k])
        for j in range(NF):
            c = dc(j); p = dc(j - 1) if j > 0 else None
            i = ti(j)
            ns_prev = f'{p}{rr["ns"]}' if j > 0 else R(IS, 'ns', NH - 1)
            put(eng, f'{c}{rr["ns"]}', f'={ns_prev}*(1+{R(DRV,"vol",i)}+$E${r0})*(1+{R(DRV,"real",i)}+$F${r0})', fmt=NUM)
            put(eng, f'{c}{rr["ebitda"]}', f'={c}{rr["ns"]}*({R(IS,"ebitda_m",i)}+$G${r0})', fmt=NUM)
            put(eng, f'{c}{rr["capex"]}', f'={c}{rr["ns"]}*({R(DRV,"capex",i)}+$H${r0})', fmt=NUM)
            ppe_prev = f'{p}{rr["ppe"]}' if j > 0 else R(CX, 'ppe_close', NH - 1)
            put(eng, f'{c}{rr["da"]}', f'={R(DRV,"da_rate",i)}*{ppe_prev}', fmt=NUM)
            put(eng, f'{c}{rr["ppe"]}', f'={ppe_prev}+{c}{rr["capex"]}-{c}{rr["da"]}', fmt=NUM)
            put(eng, f'{c}{rr["nwc"]}', f'={c}{rr["ns"]}*{R(WC,"nwc_pct",i)}', fmt=NUM)
            nwc_prev = f'{p}{rr["nwc"]}' if j > 0 else R(WC, 'nwc', NH - 1)
            put(eng, f'{c}{rr["fcff"]}', f'=({c}{rr["ebitda"]}-{c}{rr["da"]})*(1-{tax(j)})+{c}{rr["da"]}-{c}{rr["capex"]}-({c}{rr["nwc"]}-{nwc_prev})', fmt=NUM)
            put(eng, f'{c}{rr["pv"]}', f'={c}{rr["fcff"]}*{dref("df",j)}', fmt=NUM)
        last = dc(NF - 1)
        tv = f'({last}{rr["ebitda"]}-{last}{rr["da"]})*(1+{g_})*(1-{tax(NF-1)})*(1-{g_}/{ron})/({N("wacc")}-{g_})*{dref("df_tv")}'
        put(eng, f'O{rr["pv"]}', f'={tv}', fmt=NUM)
        put(eng, f'P{rr["pv"]}', f'=((SUM(E{rr["pv"]}:{last}{rr["pv"]})+O{rr["pv"]}+{dref("bridge")})*(1+{dref("ke")})^{dref("yf")}+{dref("div")})*10/{dref("shares")}', fmt=NUM, bold=True)
        er[0] = rr['pv'] + 2
        return f'Engine!$P${rr["pv"]}', r0

    # base check variant
    base_val, _ = variant('Check variant: zero shifts (must equal DCF fair value)', 0, 0, 0, 0)
    NM['eng_base'] = ('Engine', base_val.split('!')[1])
    # sensitivity variants
    for gid in ('g3', 'g4', 'g5'):
        G = GL[gid]
        G['cells'] = {}
        for a, rv in enumerate(G['rd']):
            for b, cv in enumerate(G['cd']):
                ra = f'Sensitivity!$C${G["rows"][a]}'
                cb = f'Sensitivity!${G["cols"][b]}${G["r"]+1}'
                if gid == 'g3':
                    params = (ra, 0, cb, 0)
                elif gid == 'g4':
                    params = (ra, cb, 0, 0)
                else:
                    params = (0, 0, cb, ra)
                p = ['=' + x if isinstance(x, str) else x for x in params]
                ref, _ = variant(f'{gid} r{a+1} c{b+1}', *p)
                G['cells'][(a, b)] = ref
    # scenario engine
    SC = {}
    for k, scn in enumerate(SCEN):
        r0 = er[0]
        put(eng, f'B{r0}', f'Scenario engine - {scn} case (all drivers from Drivers {scn} rows)', bold=True, color=NAVY)
        rr = {key: r0 + 1 + n for n, key in enumerate(SCN_ROWS)}
        labels = {'ns': 'Net sales', 'gross': 'Gross revenue', 'cogs': 'COGS', 'emp': 'Employee costs', 'oth': 'Other expenses', 'ebitda': 'EBITDA',
                  'capex': 'Capex', 'da': 'D&A', 'ppe': 'PP&E', 'rec': 'Receivables', 'inv': 'Inventory', 'oca': 'Other current assets', 'pay': 'Payables',
                  'ocl': 'Other current liabilities', 'nwc': 'NWC', 'fcff': 'FCFF', 'pv': 'PV of FCFF'}
        for key in SCN_ROWS:
            put(eng, f'B{rr[key]}', '  ' + labels[key])
        drow = lambda key: TS.registry[DRV].rows[key] + 1 + k        # Bear/Base/Bull row
        arow = lambda key: TS.registry[DRV].rows[key + '_all']
        for j in range(NF):
            c = dc(j); p = dc(j - 1) if j > 0 else None; tc = col(ti(j))
            dv = lambda key: f'Drivers!{tc}{drow(key)}'
            da_ = lambda key: f'Drivers!{tc}{arow(key)}'
            ns_prev = f'{p}{rr["ns"]}' if j > 0 else R(IS, 'ns', NH - 1)
            put(eng, f'{c}{rr["ns"]}', f'={ns_prev}*(1+{dv("vol")})*(1+{dv("real")})', fmt=NUM)
            put(eng, f'{c}{rr["gross"]}', f'={c}{rr["ns"]}*(1+{da_("excise")})', fmt=NUM)
            put(eng, f'{c}{rr["cogs"]}', f'={c}{rr["ns"]}*(1-{dv("gm")})', fmt=NUM)
            put(eng, f'{c}{rr["emp"]}', f'={c}{rr["ns"]}*{dv("emp")}', fmt=NUM)
            put(eng, f'{c}{rr["oth"]}', f'={c}{rr["ns"]}*{dv("oth")}', fmt=NUM)
            put(eng, f'{c}{rr["ebitda"]}', f'={c}{rr["ns"]}-{c}{rr["cogs"]}-{c}{rr["emp"]}-{c}{rr["oth"]}', fmt=NUM)
            put(eng, f'{c}{rr["capex"]}', f'={c}{rr["ns"]}*{dv("capex")}', fmt=NUM)
            ppe_prev = f'{p}{rr["ppe"]}' if j > 0 else R(CX, 'ppe_close', NH - 1)
            put(eng, f'{c}{rr["da"]}', f'={da_("da_rate")}*{ppe_prev}', fmt=NUM)
            put(eng, f'{c}{rr["ppe"]}', f'={ppe_prev}+{c}{rr["capex"]}-{c}{rr["da"]}', fmt=NUM)
            put(eng, f'{c}{rr["rec"]}', f'={dv("rec_days")}*{c}{rr["gross"]}/365', fmt=NUM)
            put(eng, f'{c}{rr["inv"]}', f'={da_("inv_days")}*{c}{rr["cogs"]}/365', fmt=NUM)
            put(eng, f'{c}{rr["oca"]}', f'={da_("oca")}*{c}{rr["gross"]}', fmt=NUM)
            put(eng, f'{c}{rr["pay"]}', f'={da_("pay_days")}*({c}{rr["cogs"]}+{c}{rr["oth"]})/365', fmt=NUM)
            put(eng, f'{c}{rr["ocl"]}', f'={da_("ocl")}*{c}{rr["gross"]}', fmt=NUM)
            put(eng, f'{c}{rr["nwc"]}', f'={c}{rr["rec"]}+{c}{rr["inv"]}+{c}{rr["oca"]}-{c}{rr["pay"]}-{c}{rr["ocl"]}', fmt=NUM)
            nwc_prev = f'{p}{rr["nwc"]}' if j > 0 else R(WC, 'nwc', NH - 1)
            put(eng, f'{c}{rr["fcff"]}', f'=({c}{rr["ebitda"]}-{c}{rr["da"]})*(1-{da_("tax")})+{c}{rr["da"]}-{c}{rr["capex"]}-({c}{rr["nwc"]}-{nwc_prev})', fmt=NUM)
            put(eng, f'{c}{rr["pv"]}', f'={c}{rr["fcff"]}*{dref("df",j)}', fmt=NUM)
        last = dc(NF - 1)
        gs, rs = N('tg_' + scn.lower()), N('ronic_' + scn.lower())
        tlast = f'Drivers!{col(ti(NF-1))}{arow("tax")}'
        put(eng, f'O{rr["pv"]}', f'=({last}{rr["ebitda"]}-{last}{rr["da"]})*(1+{gs})*(1-{tlast})*(1-{gs}/{rs})/({N("wacc")}-{gs})*{dref("df_tv")}', fmt=NUM)
        put(eng, f'P{rr["pv"]}', f'=((SUM(E{rr["pv"]}:{last}{rr["pv"]})+O{rr["pv"]}+{dref("bridge")})*(1+{dref("ke")})^{dref("yf")}+{dref("div")})*10/{dref("shares")}', fmt=NUM, bold=True)
        SC[scn] = dict(rows=rr, val=f'Engine!$P${rr["pv"]}')
        er[0] = rr['pv'] + 2
    # ---------------- Sensitivity grid formulas
    CUR[0] = 'Sensitivity'
    for gid, title, typ, rlab, rd, clab, cd, rf, cf in grids:
        G = GL[gid]
        r = G['r']
        for a, rv in enumerate(rd):
            rrw = G['rows'][a]
            put(sens, f'C{rrw}', rv, fmt=rf)
            if typ in ('closed', 'mult'):
                put(sens, f'D{rrw}', f'={dref("wacc")}+C{rrw}', fmt=PCT2)
            elif typ == 'closed2':
                put(sens, f'D{rrw}', f'={dref("g")}+C{rrw}', fmt=PCT2)
            elif gid == 'g3':
                put(sens, f'D{rrw}', f'={R(IS,"ns_g",NH+1)}+C{rrw}', fmt=PCT)
            elif gid == 'g4':
                put(sens, f'D{rrw}', f'={R(DRV,"vol",NH+1)}+C{rrw}', fmt=PCT)
            elif gid == 'g5':
                put(sens, f'D{rrw}', f'={R(DRV,"capex",NH+1)}+C{rrw}', fmt=PCT)
        for b, c in enumerate(G['cols']):
            hr = r + 2
            if typ == 'closed':
                put(sens, f'{c}{hr}', f'={dref("g")}+{c}{r+1}', fmt=PCT2, bold=True, fill=LGREY)
            elif typ == 'closed2':
                put(sens, f'{c}{hr}', f'={dref("ronic")}+{c}{r+1}', fmt=PCT2, bold=True, fill=LGREY)
            elif typ == 'mult':
                put(sens, f'{c}{hr}', f'={c}{r+1}', fmt=MULT, bold=True, fill=LGREY)
            elif gid in ('g3', 'g5'):
                put(sens, f'{c}{hr}', f'={R(IS,"ebitda_m",NH+1)}+{c}{r+1}', fmt=PCT, bold=True, fill=LGREY)
            elif gid == 'g4':
                put(sens, f'{c}{hr}', f'={R(DRV,"real",NH+1)}+{c}{r+1}', fmt=PCT, bold=True, fill=LGREY)
        for a in range(5):
            for b, c in enumerate(G['cols']):
                rrw = G['rows'][a]
                if typ == 'closed':
                    v = fv_closed(f'$D{rrw}', f'{c}${r+2}', dref('ronic'))
                elif typ == 'closed2':
                    v = fv_closed(dref('wacc'), f'$D{rrw}', f'{c}${r+2}')
                elif typ == 'mult':
                    v = fv_closed(f'$D{rrw}', None, None, tv_mult=f'{c}${r+2}')
                else:
                    v = '=' + G['cells'][(a, b)]
                cell = put(sens, f'{c}{rrw}', v, fmt=NUM)
                if a == 2 and b == 2 and typ != 'mult':
                    cell.fill = PatternFill('solid', fgColor=LBLUE)
                    cell.font = f(kind_color(v), bold=True)
                    NM['sens_' + gid] = ('Sensitivity', f'${c}${rrw}')
        note = {'g1': 'Value-driver TV; Ke shifted in parallel with WACC for the roll-forward.',
                'g2': 'Higher RONIC lowers required reinvestment for the same growth.',
                'g3': 'Row: shift applied to volume growth every year (~equal shift in NS growth). D column shows FY26E. Col header shows FY26E margin.',
                'g4': 'D column / header show FY26E driver values after the shift.',
                'g5': 'Capex shift also changes D&A through the PP&E roll-forward.',
                'g6': 'Exit multiple replaces the perpetuity TV; compare with implied exit multiple on DCF sheet.'}[gid]
        put(sens, f'K{r+3}', note, italic=True, color='595959', size=8, wrap=True)
    # ---------------- relative valuation sensitivity (P/E and EV/EBITDA) - filled after comps (needs comps refs)
    sens_rel_row = 6 + 9 * len(grids)
    return sens, eng, SC, GL, sens_rel_row


# ============================================================================= QUARTERLY BLOCK (Hist_Data) + COMPS
QB = {}
def quarterly_block(ws):
    CUR[0] = HD
    r = TS.registry[HD].end + 2
    section(ws, r, 'Latest reported quarters - consolidated, Rs crore (S09 Screener.in compilation of BSE filings; Q1FY25 results filed 25-Jul-2024)')
    r += 1
    labels = D.QTR['labels']
    for k, lab in enumerate(labels):
        put(ws, f'{col(k)}{r}', lab, bold=True, color=WHITE, fill=BLUE2, align='right')
    put(ws, f'{col(4)}{r}', 'LTM Jun-24', bold=True, color=WHITE, fill=NAVY, align='right')
    put(ws, f'{col(5)}{r}', 'Q1FY24 (derived)', bold=True, color=WHITE, fill=BLUE2, align='right')
    put(ws, f'{col(6)}{r}', 'Q1 YoY', bold=True, color=WHITE, fill=BLUE2, align='right')
    QB['hdr'] = r
    r += 1
    rows = [('sales', 'Net sales', NUM, 'ns'), ('ebitda', 'EBITDA (excl. other income)', NUM, 'ebitda'), ('oi', 'Other income', NUM, 'oi'),
            ('int', 'Finance costs', NUM, 'fin'), ('da', 'D&A', NUM, 'da'), ('pbt', 'Profit before tax', NUM, 'pbt'), ('pat', 'Net profit', NUM, 'pat'),
            ('eps', 'EPS (Rs)', NUM2, 'eps')]
    for key, lab, fm, iskey in rows:
        put(ws, f'B{r}', lab)
        put(ws, f'C{r}', 'Rs cr' if key != 'eps' else 'Rs', italic=True, color='595959', size=8)
        for k, v in enumerate(D.QTR[key]):
            put(ws, f'{col(k)}{r}', v, fmt=fm)
        put(ws, f'{col(4)}{r}', f'=SUM({col(0)}{r}:{col(3)}{r})', fmt=fm, bold=True)
        put(ws, f'{col(5)}{r}', f'={R(IS,iskey,NH-1)}-SUM({col(0)}{r}:{col(2)}{r})', fmt=fm)
        put(ws, f'{col(6)}{r}', f'=IFERROR({col(3)}{r}/{col(5)}{r}-1,0)', fmt=PCT)
        QB[key] = r
        r += 1
    put(ws, f'B{r}', 'EBITDA margin', italic=True)
    for k in range(6):
        put(ws, f'{col(k)}{r}', f'=IFERROR({col(k)}{QB["ebitda"]}/{col(k)}{QB["sales"]},0)', fmt=PCT, italic=True)
    QB['margin'] = r
    r += 1
    put(ws, f'B{r}', 'Q1 share of fiscal-year net sales (FY24A: Q1FY24 / FY24)', italic=True)
    put(ws, f'{col(5)}{r}', f'={col(5)}{QB["sales"]}/{R(IS,"ns",NH-1)}', fmt=PCT, italic=True)
    QB['q1share'] = r
    r += 1
    put(ws, f'B{r}', 'Note: Q1FY24 = FY24A (annual report) less Q2-Q4FY24 (Screener). Q1 is the seasonal peak (summer); do not annualise.', italic=True, color='595959', size=8)


def build_comps(wb):
    ws = wb.create_sheet('Comps')
    CUR[0] = 'Comps'
    setup(ws, 'Relative valuation - trading comparables', 'Prices at 30-Sep-2024 close (S10/S19). LTM = four quarters to Jun-2024 (S17). Balance sheet items at 31-Mar-2024 (S18). Indian peers drive the valuation; global brewers are shown for context only.',
          'Rs crore unless stated; multiples in x', tab='C00000')
    widths = {'B': 30, 'C': 11, 'D': 22, 'E': 8, 'F': 9, 'G': 9, 'H': 10, 'I': 8, 'J': 8, 'K': 7, 'L': 10, 'M': 9, 'N': 9, 'O': 8, 'P': 8, 'Q': 9,
              'R': 8, 'S': 8, 'T': 8, 'U': 8, 'V': 7, 'W': 8, 'X': 7, 'Y': 8, 'Z': 70}
    for k, w in widths.items():
        ws.column_dimensions[k].width = w
    hdrs = ['Company', 'Ticker', 'Category', 'In stats?', 'Price (Rs)', 'Shares (mn)', 'Mkt cap', 'Debt', 'Cash+inv', 'NCI', 'EV',
            'LTM sales', 'LTM EBITDA', 'LTM D&A', 'LTM PAT', 'Book equity', 'P/E', 'EV/EBITDA', 'EV/EBIT', 'EV/Sales', 'P/B',
            'EBITDA mgn', 'ROE', 'ND/EBITDA', 'Inclusion / exclusion rationale']
    r = 6
    put(ws, f'B{r-1}', 'A. Indian listed alcoholic-beverage peers', bold=True, color=NAVY)
    for k, h in enumerate(hdrs):
        put(ws, f'{CL(2+k)}{r}', h, bold=True, color=WHITE, fill=NAVY, align='center', wrap=True)
    ws.row_dimensions[r].height = 30
    rows = {}

    def peer_row(rr, p, ubl=False):
        put(ws, f'B{rr}', p['name'], bold=ubl)
        put(ws, f'C{rr}', p['ticker'])
        put(ws, f'D{rr}', p['cat'])
        put(ws, f'E{rr}', p['include'])
        put(ws, f'Z{rr}', p['why'], italic=True, color='595959', size=8)
        if ubl:
            put(ws, f'F{rr}', f'={N("cmp")}', fmt=NUM2)
            put(ws, f'G{rr}', f'={R(DT,"shares",NH-1)}', fmt=NUM1)
            put(ws, f'I{rr}', f'={R(BSs,"borr",NH-1)}+{R(BSs,"lease",NH-1)}', fmt=NUM)
            put(ws, f'J{rr}', f'={R(BSs,"cash",NH-1)}+{R(BSs,"bank",NH-1)}+{R(HD,"bs_nc_inv",NH-1)}/100', fmt=NUM)
            put(ws, f'K{rr}', f'={R(BSs,"nci",NH-1)}', fmt=NUM)
            for c, k in zip('MNOP', ['sales', 'ebitda', 'da', 'pat']):
                put(ws, f'{c}{rr}', f'={HD}!{col(4)}{QB[k]}', fmt=NUM)
            put(ws, f'Q{rr}', f'={R(BSs,"eqp",NH-1)}', fmt=NUM)
        else:
            put(ws, f'F{rr}', p['price'], fmt=NUM2)
            put(ws, f'G{rr}', round(p['shares_mn'], 2), fmt=NUM1)
            put(ws, f'I{rr}', round(p['debt'], 1), fmt=NUM)
            put(ws, f'J{rr}', round(p['cash'], 1), fmt=NUM)
            put(ws, f'K{rr}', round(p['nci'], 1), fmt=NUM)
            put(ws, f'M{rr}', p['ltm_sales'], fmt=NUM)
            put(ws, f'N{rr}', p['ltm_ebitda'], fmt=NUM)
            put(ws, f'O{rr}', p['ltm_da'], fmt=NUM)
            put(ws, f'P{rr}', p['ltm_pat'], fmt=NUM)
            put(ws, f'Q{rr}', p['equity'], fmt=NUM)
        put(ws, f'H{rr}', f'=F{rr}*G{rr}/10', fmt=NUM)
        put(ws, f'L{rr}', f'=H{rr}+I{rr}-J{rr}+K{rr}', fmt=NUM)
        put(ws, f'R{rr}', f'=IF(P{rr}>0,H{rr}/P{rr},"n.m.")', fmt=MULT)
        put(ws, f'S{rr}', f'=IF(N{rr}>0,L{rr}/N{rr},"n.m.")', fmt=MULT)
        put(ws, f'T{rr}', f'=IF(N{rr}-O{rr}>0,L{rr}/(N{rr}-O{rr}),"n.m.")', fmt=MULT)
        put(ws, f'U{rr}', f'=L{rr}/M{rr}', fmt=MULT)
        put(ws, f'V{rr}', f'=H{rr}/Q{rr}', fmt=MULT)
        put(ws, f'W{rr}', f'=N{rr}/M{rr}', fmt=PCT)
        put(ws, f'X{rr}', f'=P{rr}/Q{rr}', fmt=PCT)
        put(ws, f'Y{rr}', f'=(I{rr}-J{rr})/N{rr}', fmt=MULT)

    peers = {p['code']: p for p in D.PEERS}
    r = 7
    peer_row(r, peers['UBL'], ubl=True); rows['UBL'] = r
    for c in 'BCDEFGHIJKLMNOPQRSTUVWXYZ':
        ws[f'{c}{r}'].fill = PatternFill('solid', fgColor=LBLUE)
    r = 9
    inc = ['UNITDSPR', 'RADICO', 'SDBL', 'TI']
    for code in inc:
        peer_row(r, peers[code]); rows[code] = r; r += 1
    i0, i1 = rows[inc[0]], rows[inc[-1]]
    for lab, fn in [('Median - included peers', 'MEDIAN'), ('Mean - included peers', 'AVERAGE'), ('Min', 'MIN'), ('Max', 'MAX')]:
        put(ws, f'B{r}', lab, bold=True)
        for c in 'RSTUVWXY':
            put(ws, f'{c}{r}', f'={fn}({c}{i0}:{c}{i1})', fmt=(PCT if c in 'WX' else MULT), bold=True)
            ws[f'{c}{r}'].border = Border(top=thin) if fn == 'MEDIAN' else Border()
        rows[fn] = r
        r += 1
    put(ws, f'B{r}', 'UBL premium / (discount) to peer median at CMP', italic=True)
    for c in 'RSTUV':
        put(ws, f'{c}{r}', f'=IFERROR({c}{rows["UBL"]}/{c}{rows["MEDIAN"]}-1,"n.m.")', fmt=PCT, italic=True)
    rows['prem'] = r
    r += 2
    put(ws, f'B{r}', 'Excluded (shown for completeness)', bold=True, color=NAVY)
    r += 1
    for code in ['GLOBUSSPR', 'PICCADIL']:
        peer_row(r, peers[code]); rows[code] = r; r += 1
    NM.update({'pe_med': ('Comps', f'$R${rows["MEDIAN"]}'), 'ev_med': ('Comps', f'$S${rows["MEDIAN"]}'),
               'pe_min': ('Comps', f'$R${rows["MIN"]}'), 'pe_max': ('Comps', f'$R${rows["MAX"]}'),
               'ev_min': ('Comps', f'$S${rows["MIN"]}'), 'ev_max': ('Comps', f'$S${rows["MAX"]}'),
               'ubl_pe': ('Comps', f'$R${rows["UBL"]}'), 'ubl_ev': ('Comps', f'$S${rows["UBL"]}')})
    # ---------------- B. global brewers
    r += 1
    put(ws, f'B{r}', 'B. Global brewers - reference only (CY2023 reported, S18; prices 30-Sep-2024, S19). Not used in valuation: different growth, maturity and capital structure.', bold=True, color=NAVY)
    r += 1
    gh = ['Company', 'Ticker', 'Rep. ccy', 'Price (local)', 'FX to rep. ccy', 'Shares (mn)', 'Mkt cap', 'Debt', 'Cash', 'NCI', 'EV', 'Sales', 'EBITDA', 'Net income', 'EV/EBITDA', 'EV/Sales', 'P/E', 'EBITDA mgn']
    for k, h in enumerate(gh):
        put(ws, f'{CL(2+k)}{r}', h, bold=True, color=WHITE, fill=BLUE2, align='center', wrap=True)
    ws.row_dimensions[r].height = 30
    r += 1
    g0 = r
    for gpe in D.GLOBAL:
        put(ws, f'B{r}', gpe['name']); put(ws, f'C{r}', gpe['ticker']); put(ws, f'D{r}', gpe['rep'])
        put(ws, f'E{r}', gpe['price'], fmt=NUM2); put(ws, f'F{r}', gpe['fx'], fmt='0.0000'); put(ws, f'G{r}', round(gpe['shares'], 1), fmt=NUM1)
        put(ws, f'H{r}', f'=E{r}*F{r}*G{r}', fmt=NUM)
        for c, k in zip('IJKMNO', ['debt', 'cash', 'nci', 'sales', 'ebitda', 'ni']):
            put(ws, f'{c}{r}', round(gpe[k], 0), fmt=NUM)
        put(ws, f'L{r}', f'=H{r}+I{r}-J{r}+K{r}', fmt=NUM)
        put(ws, f'P{r}', f'=L{r}/N{r}', fmt=MULT); put(ws, f'Q{r}', f'=L{r}/M{r}', fmt=MULT)
        put(ws, f'R{r}', f'=IF(O{r}>0,H{r}/O{r},"n.m.")', fmt=MULT); put(ws, f'S{r}', f'=N{r}/M{r}', fmt=PCT)
        put(ws, f'Z{r}', gpe['why'], italic=True, color='595959', size=8)
        r += 1
    put(ws, f'B{r}', 'Median', bold=True)
    for c in 'PQS':
        put(ws, f'{c}{r}', f'=MEDIAN({c}{g0}:{c}{r-1})', fmt=(PCT if c == 'S' else MULT), bold=True)
    put(ws, f'Z{r}', 'Reported (not before-exceptional) figures; Heineken and Carlsberg CY23 include impairments - EV/EBITDA is the cleaner reference.', italic=True, color='595959', size=8)
    r += 2
    # ---------------- C. implied valuation
    put(ws, f'B{r}', 'C. Implied UBL value per share from Indian peer multiples (LTM to Jun-2024)', bold=True, color=NAVY)
    r += 1
    for k, h in enumerate(['Method', 'UBL metric', 'Peer median', 'Implied EV', 'Net adjustments', 'Equity value', 'Rs / share', 'vs CMP']):
        put(ws, f'{CL(2+k)}{r}', h, bold=True, color=WHITE, fill=NAVY, align='center')
    r += 1
    u = rows['UBL']
    bridge = dref('bridge')
    sh = f'{N("shares_mn")}'
    imp = [
        ('pe', 'P/E x LTM EPS', f'=P{u}*10/G{u}', 'R', None),
        ('ev', 'EV/EBITDA x LTM EBITDA', f'=N{u}', 'S', True),
        ('evebit', 'EV/EBIT x LTM EBIT (info)', f'=N{u}-O{u}', 'T', True),
        ('evs', 'EV/Sales x LTM sales (info)', f'=M{u}', 'U', True),
        ('pb', 'P/B x book equity (info)', f'=Q{u}', 'V', None),
    ]
    for key, lab, metric, mc, is_ev in imp:
        put(ws, f'B{r}', lab)
        put(ws, f'C{r}', metric, fmt=NUM2 if key == 'pe' else NUM)
        put(ws, f'D{r}', f'={mc}{rows["MEDIAN"]}', fmt=MULT)
        if is_ev:
            put(ws, f'E{r}', f'=C{r}*D{r}', fmt=NUM)
            put(ws, f'F{r}', f'={bridge}', fmt=NUM)
            put(ws, f'G{r}', f'=E{r}+F{r}', fmt=NUM)
            put(ws, f'H{r}', f'=G{r}*10/{sh}', fmt=NUM, bold=True)
        elif key == 'pe':
            put(ws, f'H{r}', f'=C{r}*D{r}', fmt=NUM, bold=True)
            put(ws, f'G{r}', f'=H{r}*{sh}/10', fmt=NUM)
        else:
            put(ws, f'G{r}', f'=C{r}*D{r}', fmt=NUM)
            put(ws, f'H{r}', f'=G{r}*10/{sh}', fmt=NUM, bold=True)
        put(ws, f'I{r}', f'=H{r}/{N("cmp")}-1', fmt=PCT)
        NM['rel_' + key] = ('Comps', f'$H${r}')
        if key == 'pe':
            NM['ubl_ltm_eps'] = ('Comps', f'$C${r}')
        if key == 'ev':
            NM['ubl_ltm_ebitda'] = ('Comps', f'$C${r}')
        r += 1
    put(ws, f'B{r}', 'Ranges for football field: min and max included-peer multiple applied to the same UBL metric.', italic=True, color='595959', size=8)
    r += 1
    put(ws, f'B{r}', 'P/E range (Rs/share): low / high'); put(ws, f'C{r}', f'={N("ubl_ltm_eps")}*{N("pe_min")}', fmt=NUM); put(ws, f'D{r}', f'={N("ubl_ltm_eps")}*{N("pe_max")}', fmt=NUM)
    NM['pe_lo'], NM['pe_hi'] = ('Comps', f'$C${r}'), ('Comps', f'$D${r}')
    r += 1
    put(ws, f'B{r}', 'EV/EBITDA range (Rs/share): low / high')
    put(ws, f'C{r}', f'=({N("ubl_ltm_ebitda")}*{N("ev_min")}+{bridge})*10/{sh}', fmt=NUM)
    put(ws, f'D{r}', f'=({N("ubl_ltm_ebitda")}*{N("ev_max")}+{bridge})*10/{sh}', fmt=NUM)
    NM['ev_lo'], NM['ev_hi'] = ('Comps', f'$C${r}'), ('Comps', f'$D${r}')
    r += 2
    # ---------------- D. UBL own trading history
    put(ws, f'B{r}', 'D. UBL trailing P/E at fiscal year-ends (price at last March trading day, S10 / reported EPS)', bold=True, color=NAVY)
    r += 1
    for k, y in enumerate(D.HIST_YEARS):
        put(ws, f'{CL(3+k)}{r}', y + 'A', bold=True, color=WHITE, fill=BLUE2, align='right')
    put(ws, f'{CL(9)}{r}', 'Average', bold=True, color=WHITE, fill=NAVY, align='right')
    put(ws, f'{CL(10)}{r}', 'Sep-24 LTM', bold=True, color=WHITE, fill=NAVY, align='right')
    r += 1
    put(ws, f'B{r}', 'Share price (Rs)')
    for k, y in enumerate(D.HIST_YEARS):
        put(ws, f'{CL(3+k)}{r}', D.MAR_PRICES[y], fmt=NUM2)
    put(ws, f'{CL(10)}{r}', f'={N("cmp")}', fmt=NUM2)
    pr = r; r += 1
    put(ws, f'B{r}', 'EPS (Rs)')
    for k in range(NH):
        put(ws, f'{CL(3+k)}{r}', f'={R(IS,"eps",k)}', fmt=NUM2)
    put(ws, f'{CL(10)}{r}', f'={N("ubl_ltm_eps")}', fmt=NUM2)
    er_ = r; r += 1
    put(ws, f'B{r}', 'Trailing P/E', bold=True)
    for k in range(NH + 1):
        c = CL(3 + k) if k < NH else CL(10)
        put(ws, f'{c}{r}', f'={c}{pr}/{c}{er_}', fmt=MULT, bold=True)
    put(ws, f'{CL(9)}{r}', f'=AVERAGE({CL(3)}{r}:{CL(8)}{r})', fmt=MULT, bold=True)
    NM['ubl_pe_hist_avg'] = ('Comps', f'${CL(9)}${r}')
    r += 1
    put(ws, f'B{r}', 'FY21 (COVID trough EPS) inflates the average; median shown for robustness:', italic=True, color='595959', size=8)
    put(ws, f'{CL(9)}{r}', f'=MEDIAN({CL(3)}{r-1}:{CL(8)}{r-1})', fmt=MULT, italic=True)
    NM['ubl_pe_hist_med'] = ('Comps', f'${CL(9)}${r}')
    ws.freeze_panes = 'C7'
    return ws


# ============================================================================= SCENARIOS
def avg_drv(key, k, j0=0, j1=4, all_row=False):
    reg = TS.registry[DRV]
    rr = reg.rows[key + '_all'] if all_row else reg.rows[key] + 1 + k
    return f'AVERAGE(Drivers!{col(ti(j0))}{rr}:{col(ti(j1))}{rr})'


def at_drv(key, k, j):
    reg = TS.registry[DRV]
    return f'Drivers!{col(ti(j))}{reg.rows[key] + 1 + k}'


def build_scenarios(wb, SC):
    ws = wb.create_sheet('Scenarios')
    CUR[0] = 'Scenarios'
    setup(ws, 'Scenario analysis - bear / base / bull', 'Each scenario is an internally consistent set of drivers (Drivers sheet rows). Outputs are computed simultaneously by the scenario engine; the live scenario reconciles to the full model.',
          'Rs crore unless stated', tab='C00000')
    for k, w in {'B': 44, 'C': 14, 'D': 14, 'E': 14, 'F': 4, 'G': 95}.items():
        ws.column_dimensions[k].width = w
    r = 6
    put(ws, f'B{r}', 'A. What each scenario represents', bold=True, color=NAVY)
    r += 1
    narratives = [
        ('Bear', 'Affordability squeeze: further state excise hikes (Karnataka AED went 175% -> 185% -> 195% in seven months, S16), regional value brands keep taking share (UB + AB InBev share fell from 71.9% to 67.8% in 2023, S14) and Telangana dues stay unpaid. Volume grows ~3.5-4% (the CY19-23 industry trend), pricing lags CPI, gross margin stays near 43% (no bottle-return recovery) and A&P cannot be cut. EBIT margin stays at 6-7%, barely above FY24A.'),
        ('Base', 'Gradual normalisation: volume 5.5-7% (between the ~3.5% industry history and management\'s high-single-digit aspiration, S06), realisation +3.5-4% (pricing near CPI plus premium mix), gross margin recovers ~330bp to 46% by FY30E (barley deflation, better bottle returns, S06/S01) but stays ~760bp below FY19. EBIT margin 9.2% in FY27E and 10.1% in FY28E, i.e. management\'s 10-11% target (S06) is reached about a year late. Receivable days ease from 46 to 36 as Telangana dues are cleared.'),
        ('Bull', 'Category inflection: high-single-digit volume growth with premium (Ultra, Heineken Silver) compounding, pricing approvals arrive after the elections, gross margin returns to 48.5% (FY22 level; FY19 was 53.6%), and cost programmes deliver operating leverage. EBIT margin 11.2% in FY27E, in line with management\'s 10-11% target (S06), rising to ~15% (pre-COVID level). Higher growth capex (5% of sales) and faster receivable normalisation (32 days).'),
    ]
    put(ws, f'B{r}', 'Scenario', bold=True, color=WHITE, fill=NAVY)
    put(ws, f'G{r}', 'Operating and industry conditions', bold=True, color=WHITE, fill=NAVY)
    r += 1
    for name, txt in narratives:
        put(ws, f'B{r}', name, bold=True)
        put(ws, f'G{r}', txt, wrap=True)
        ws.row_dimensions[r].height = 64
        r += 1
    r += 1
    put(ws, f'B{r}', 'B. Driver comparison (from Drivers sheet)', bold=True, color=NAVY)
    r += 1
    for c, h in zip('CDE', SCEN):
        put(ws, f'{c}{r}', h, bold=True, color=WHITE, fill=NAVY, align='right')
    put(ws, f'B{r}', 'Driver', bold=True, color=WHITE, fill=NAVY)
    r += 1
    comp = [
        ('Volume growth, avg FY25E-29E', lambda k: '=' + avg_drv('vol', k), PCT),
        ('Realisation growth, avg FY25E-29E', lambda k: '=' + avg_drv('real', k), PCT),
        ('Net sales CAGR implied, FY24A-29E', lambda k: f'=({SC[SCEN[k]]["val"].split("!")[0]}!{dc(4)}{SC[SCEN[k]]["rows"]["ns"]}/{R(IS,"ns",NH-1)})^(1/5)-1', PCT),
        ('Gross margin FY29E', lambda k: '=' + at_drv('gm', k, 4), PCT),
        ('Employee costs % NS FY29E', lambda k: '=' + at_drv('emp', k, 4), PCT),
        ('Other expenses % NS FY29E', lambda k: '=' + at_drv('oth', k, 4), PCT),
        ('EBITDA margin FY29E', lambda k: f'={at_drv("gm",k,4)}-{at_drv("emp",k,4)}-{at_drv("oth",k,4)}', PCT),
        ('Capex % NS, avg FY25E-29E', lambda k: '=' + avg_drv('capex', k), PCT),
        ('Receivable days FY27E', lambda k: '=' + at_drv('rec_days', k, 2), DAYS),
        ('Terminal growth', lambda k: f'={N("tg_" + SCEN[k].lower())}', PCT),
        ('Terminal RONIC', lambda k: f'={N("ronic_" + SCEN[k].lower())}', PCT),
    ]
    for lab, fn, fm in comp:
        put(ws, f'B{r}', lab)
        for k, c in enumerate('CDE'):
            put(ws, f'{c}{r}', fn(k), fmt=fm)
        r += 1
    r += 1
    put(ws, f'B{r}', 'C. Scenario outputs (scenario engine)', bold=True, color=NAVY)
    r += 1
    for c, h in zip('CDE', SCEN):
        put(ws, f'{c}{r}', h, bold=True, color=WHITE, fill=NAVY, align='right')
    put(ws, f'B{r}', 'Output', bold=True, color=WHITE, fill=NAVY)
    r += 1
    out_rows = {}
    def e(k, key, j):
        return f'Engine!{dc(j)}{SC[SCEN[k]]["rows"][key]}'
    outs = [
        ('ns27', 'Net sales FY27E', lambda k: f'={e(k,"ns",2)}', NUM),
        ('ns29', 'Net sales FY29E', lambda k: f'={e(k,"ns",4)}', NUM),
        ('ebitda29', 'EBITDA FY29E', lambda k: f'={e(k,"ebitda",4)}', NUM),
        ('ebitm27', 'EBIT margin FY27E', lambda k: f'=({e(k,"ebitda",2)}-{e(k,"da",2)})/{e(k,"ns",2)}', PCT),
        ('ebitm29', 'EBIT margin FY29E', lambda k: f'=({e(k,"ebitda",4)}-{e(k,"da",4)})/{e(k,"ns",4)}', PCT),
        ('nopatps26', 'NOPAT per share FY26E (Rs)', lambda k: f'=({e(k,"ebitda",1)}-{e(k,"da",1)})*(1-{N("tax_stat")})*10/{N("shares_mn")}', NUM2),
        ('fcff5', 'Cumulative FCFF FY25E-29E', lambda k: f'=SUM({e(k,"fcff",0)}:{nosh(e(k,"fcff",4))})', NUM),
        ('fv', 'DCF value per share (Rs, 30-Sep-24)', lambda k: f'={SC[SCEN[k]]["val"]}', NUM),
        ('updown', 'Upside / (downside) vs CMP', lambda k: f'={CL(3+k)}{{fv}}/{N("cmp")}-1', PCT),
        ('pe26', 'Implied P/E on FY26E NOPAT per share', lambda k: f'={CL(3+k)}{{fv}}/{CL(3+k)}{{nopatps26}}', MULT),
    ]
    for key, lab, fn, fm in outs:
        out_rows[key] = r
        put(ws, f'B{r}', lab, bold=(key == 'fv'))
        for k, c in enumerate('CDE'):
            v = fn(k).replace('{fv}', str(out_rows.get('fv', 0))).replace('{nopatps26}', str(out_rows.get('nopatps26', 0)))
            put(ws, f'{c}{r}', v, fmt=fm, bold=(key == 'fv'))
        r += 1
    NM['scn_bear'], NM['scn_base'], NM['scn_bull'] = [('Scenarios', f'${c}${out_rows["fv"]}') for c in 'CDE']
    r += 1
    put(ws, f'B{r}', 'Scenario probabilities (Drivers) - information only')
    for k, c in enumerate('CDE'):
        put(ws, f'{c}{r}', f'={N("prob_" + SCEN[k].lower())}', fmt=PCT)
    pr = r; r += 1
    put(ws, f'B{r}', 'Probability-weighted DCF value (Rs/share)', bold=True)
    put(ws, f'C{r}', f'=SUMPRODUCT(C{pr}:E{pr},C{out_rows["fv"]}:E{out_rows["fv"]})', fmt=NUM, bold=True)
    NM['scn_pw'] = ('Scenarios', f'$C${r}')
    r += 1
    put(ws, f'B{r}', 'Live-scenario reconciliation: scenario engine minus DCF sheet', italic=True)
    put(ws, f'C{r}', f'=CHOOSE({N("scen")},C{out_rows["fv"]},D{out_rows["fv"]},E{out_rows["fv"]})-{dref("fv")}', fmt=NUM2, italic=True)
    NM['scn_recon'] = ('Scenarios', f'$C${r}')
    r += 2
    put(ws, f'B{r}', 'D. What would change our view', bold=True, color=NAVY)
    r += 1
    for t in ['Upside: two consecutive quarters of >8% volume growth with gross margin >45% (evidence of the bull case); excise rationalisation in a large state; Telangana dues cleared (cash release ~Rs700-900cr, S06/S07).',
              'Downside: further duty hikes without pricing pass-through (Karnataka, West Bengal, S06/S16); market-share loss in value segment beyond 2023 trend (S14); glass/barley inflation re-emerging; capex step-up without volume.']:
        put(ws, f'B{r}', t, wrap=True)
        ws.merge_cells(f'B{r}:G{r}')
        ws.row_dimensions[r].height = 30
        r += 1
    return ws


# ============================================================================= RELATIVE SENSITIVITY (on Sensitivity sheet)
def build_rel_sens(sens, r):
    CUR[0] = 'Sensitivity'
    put(sens, f'B{r}', 'Grid 7 - Relative valuation: multiple applied vs earnings basis (Rs/share, undiscounted)', bold=True, color=NAVY)
    for c in 'BCDEFGHI':
        sens[f'{c}{r}'].border = Border(bottom=thin)
    r += 1
    put(sens, f'B{r}', 'P/E multiple (row) x EPS basis (col)', italic=True, color='595959', size=8)
    for c, h, v in zip('EFG', ['LTM Jun-24', 'FY25E', 'FY26E'], [f'={N("ubl_ltm_eps")}', f'={R(IS,"eps",NH)}', f'={R(IS,"eps",NH+1)}']):
        put(sens, f'{c}{r}', h, bold=True, color=WHITE, fill=NAVY, align='right')
        put(sens, f'{c}{r+1}', v, fmt=NUM2, bold=True, fill=LGREY)
    put(sens, f'D{r+1}', 'EPS (Rs)', italic=True, color='595959', size=8)
    r += 2
    for m in [40.0, 50.0, 60.0, 70.0, 80.0]:
        put(sens, f'D{r}', m, fmt=MULT)
        for c in 'EFG':
            put(sens, f'{c}{r}', f'=$D{r}*{c}${r-1-([40.0,50.0,60.0,70.0,80.0].index(m))}', fmt=NUM)
        r += 1
    r += 1
    put(sens, f'B{r}', 'EV/EBITDA multiple (row) x EBITDA basis (col); net cash added at 31-Mar-24', italic=True, color='595959', size=8)
    for c, h, v in zip('EFG', ['LTM Jun-24', 'FY25E', 'FY26E'], [f'={N("ubl_ltm_ebitda")}', f'={R(IS,"ebitda",NH)}', f'={R(IS,"ebitda",NH+1)}']):
        put(sens, f'{c}{r}', h, bold=True, color=WHITE, fill=NAVY, align='right')
        put(sens, f'{c}{r+1}', v, fmt=NUM, bold=True, fill=LGREY)
    put(sens, f'D{r+1}', 'EBITDA (Rs cr)', italic=True, color='595959', size=8)
    base = r + 1
    r += 2
    for m in [30.0, 35.0, 40.0, 45.0, 50.0]:
        put(sens, f'D{r}', m, fmt=MULT)
        for c in 'EFG':
            put(sens, f'{c}{r}', f'=($D{r}*{c}${base}+{dref("bridge")})*10/{N("shares_mn")}', fmt=NUM)
        r += 1
    put(sens, f'K{base}', 'Peer median LTM multiples are on the Comps sheet; UBL historically traded at a premium to spirits peers.', italic=True, color='595959', size=8, wrap=True)


# ============================================================================= SUMMARY
def build_summary(wb, SC, GL):
    ws = wb.create_sheet('Summary', 1)
    CUR[0] = 'Summary'
    setup(ws, 'United Breweries Ltd (UBL IN) - Investment and valuation summary', 'Information cutoff: 30-Sep-2024. All market data, financials and commentary pre-date the cutoff. Figures update live with the scenario switch (Drivers!E5).',
          'Rs crore unless stated', tab=NAVY)
    for k, w in {'B': 40, 'C': 13, 'D': 13, 'E': 13, 'F': 13, 'G': 13, 'H': 13, 'I': 13, 'J': 13, 'K': 4, 'L': 70}.items():
        ws.column_dimensions[k].width = w
    r = 6
    put(ws, f'B{r}', 'Snapshot', bold=True, color=NAVY)
    r += 1
    snap = [
        ('Rating (rule-based on 12-month PT)', f'=IF(C{{up}}>{N("thr_ow")},"Overweight",IF(C{{up}}<{N("thr_uw")},"Underweight","Equal-weight"))', None),
        ('12-month price target (Rs, rounded)', '=ROUND(C{pt},-1)', NUM),
        ('Current market price (Rs, 30-Sep-24)', f'={N("cmp")}', NUM2),
        ('Upside / (downside) to PT', '=C{pt}/C{cmp}-1', PCT),
        ('Market capitalisation (Rs cr)', f'={N("mcap")}', NUM),
        ('52-week closing range (Rs)', f'=TEXT({D.LO52},"#,##0")&" - "&TEXT({D.HI52},"#,##0")', None),
        ('Active scenario', f'={N("scen_name")}', None),
        ('Major shareholder', 'Heineken group 61.5% (since Jun-2021, S03)', None),
    ]
    pos = {}
    for lab, v, fm in snap:
        pos[lab] = r
        put(ws, f'B{r}', lab)
        r += 1
    r += 1
    put(ws, f'B{r}', 'Valuation summary', bold=True, color=NAVY)
    r += 1
    for c, h in zip('BCDEFG', ['Method', 'Rs / share', 'Weight', 'Contribution', 'vs CMP', 'Basis']):
        put(ws, f'{c}{r}', h, bold=True, color=WHITE, fill=NAVY, align='center')
    r += 1
    v0 = r
    meth = [
        ('DCF - FCFF (value-driver TV)', dref('fv'), N('w_dcf'), 'WACC, 10-yr explicit, TV at g/RONIC; Ke roll-forward to 30-Sep-24'),
        ('P/E - Indian alcobev peer median (LTM)', N('rel_pe'), N('w_pe'), 'Peer median x UBL LTM EPS'),
        ('EV/EBITDA - Indian alcobev peer median (LTM)', N('rel_ev'), N('w_ev'), 'Peer median x UBL LTM EBITDA + net cash'),
    ]
    for lab, v, w, basis in meth:
        put(ws, f'B{r}', lab)
        put(ws, f'C{r}', f'={v}', fmt=NUM)
        put(ws, f'D{r}', f'={w}', fmt=PCT)
        put(ws, f'E{r}', f'=C{r}*D{r}', fmt=NUM)
        put(ws, f'F{r}', f'=C{r}/{N("cmp")}-1', fmt=PCT)
        put(ws, f'G{r}', basis, italic=True, color='595959', size=8)
        r += 1
    put(ws, f'B{r}', 'Blended fair value at 30-Sep-2024', bold=True)
    put(ws, f'C{r}', f'=E{r}', fmt=NUM, bold=True)
    put(ws, f'D{r}', f'=SUM(D{v0}:D{r-1})', fmt=PCT, bold=True)
    put(ws, f'E{r}', f'=SUM(E{v0}:E{r-1})', fmt=NUM, bold=True)
    put(ws, f'F{r}', f'=E{r}/{N("cmp")}-1', fmt=PCT, bold=True)
    for c in 'BCDEF':
        ws[f'{c}{r}'].border = Border(top=thin)
    NM['blend'] = ('Summary', f'$E${r}')
    NM['w_sum'] = ('Summary', f'$D${r}')
    bl = r
    r += 1
    put(ws, f'B{r}', '12-month price target = blended FV x (1 + Ke) - FY25E DPS', bold=True)
    put(ws, f'C{r}', f'=E{bl}*(1+{N("ke")})-{R(IS,"dps",NH)}', fmt=NUM, bold=True, fill=LBLUE)
    put(ws, f'F{r}', f'=C{r}/{N("cmp")}-1', fmt=PCT, bold=True)
    NM['pt'] = ('Summary', f'$C${r}')
    ptr = r
    r += 1
    put(ws, f'B{r}', 'Memo: probability-weighted DCF (Scenarios) / UBL 6-yr median trailing P/E', italic=True)
    put(ws, f'C{r}', f'={N("scn_pw")}', fmt=NUM, italic=True)
    put(ws, f'D{r}', f'={N("ubl_pe_hist_med")}', fmt=MULT, italic=True)
    put(ws, f'E{r}', f'={N("ubl_pe")}', fmt=MULT, italic=True)
    put(ws, f'G{r}', 'D = median FY19-24 year-end trailing P/E; E = trailing P/E at CMP', italic=True, color='595959', size=8)
    r += 1
    # fill snapshot formulas
    for lab, v, fm in snap:
        rr = pos[lab]
        vv = v.replace('{pt}', str(ptr)).replace('{cmp}', str(pos['Current market price (Rs, 30-Sep-24)'])).replace('{up}', str(pos['Upside / (downside) to PT']))
        put(ws, f'C{rr}', vv, fmt=fm, bold=(rr == pos['Rating (rule-based on 12-month PT)']))
    NM['rating'] = ('Summary', f'$C${pos["Rating (rule-based on 12-month PT)"]}')
    NM['pt_round'] = ('Summary', f'$C${pos["12-month price target (Rs, rounded)"]}')
    NM['upside'] = ('Summary', f'$C${pos["Upside / (downside) to PT"]}')
    r += 1
    # ---------------- football field
    put(ws, f'B{r}', 'Valuation range ("football field"), Rs/share at 30-Sep-2024', bold=True, color=NAVY)
    r += 1
    for c, h in zip('BCDE', ['Method', 'Low', 'High', 'Range']):
        put(ws, f'{c}{r}', h, bold=True, color=WHITE, fill=NAVY, align='center')
    r += 1
    ff0 = r
    g1 = GL['g1']; g3 = GL['g3']
    g1rng = f'Sensitivity!E{g1["rows"][0]}:I{g1["rows"][-1]}'
    g3rng = f'Sensitivity!E{g3["rows"][0]}:I{g3["rows"][-1]}'
    ff = [
        ('DCF - bear to bull scenario', f'=MIN({N("scn_bear")},{N("scn_bull")})', f'=MAX({N("scn_bear")},{N("scn_bull")})'),
        ('DCF - WACC -1% to +2%, g +/-1%', f'=MIN({g1rng})', f'=MAX({g1rng})'),
        ('DCF - growth +/-3pp, margin +/-200bp', f'=MIN({g3rng})', f'=MAX({g3rng})'),
        ('P/E - peer min to max (LTM)', f'={N("pe_lo")}', f'={N("pe_hi")}'),
        ('EV/EBITDA - peer min to max (LTM)', f'={N("ev_lo")}', f'={N("ev_hi")}'),
        ('52-week trading range', f'={D.LO52}', f'={D.HI52}'),
    ]
    for lab, lo, hi in ff:
        put(ws, f'B{r}', lab)
        put(ws, f'C{r}', lo, fmt=NUM)
        put(ws, f'D{r}', hi, fmt=NUM)
        put(ws, f'E{r}', f'=D{r}-C{r}', fmt=NUM)
        r += 1
    put(ws, f'B{r}', 'Current market price', italic=True)
    put(ws, f'C{r}', f'={N("cmp")}', fmt=NUM, italic=True)
    put(ws, f'B{r+1}', '12-month price target', italic=True)
    put(ws, f'C{r+1}', f'=C{ptr}', fmt=NUM, italic=True)
    ch = BarChart()
    ch.type = 'bar'; ch.grouping = 'stacked'; ch.overlap = 100
    ch.title = 'Valuation range (Rs/share) vs CMP Rs2,175'
    data = Reference(ws, min_col=3, max_col=3, min_row=ff0, max_row=ff0 + len(ff) - 1)
    data2 = Reference(ws, min_col=5, max_col=5, min_row=ff0, max_row=ff0 + len(ff) - 1)
    cats = Reference(ws, min_col=2, min_row=ff0, max_row=ff0 + len(ff) - 1)
    ch.add_data(data, titles_from_data=False)
    ch.add_data(data2, titles_from_data=False)
    ch.set_categories(cats)
    ch.series[0].graphicalProperties.noFill = True
    ch.series[0].graphicalProperties.line.noFill = True
    ch.series[1].graphicalProperties.solidFill = BLUE2
    ch.legend = None
    ch.y_axis.majorGridlines = None
    ch.y_axis.title = 'Rs / share'
    ch.height, ch.width = 7.5, 16
    ws.add_chart(ch, f'G{ff0-2}')
    r += 3
    # ---------------- key financials
    put(ws, f'B{r}', 'Key financials and valuation at CMP', bold=True, color=NAVY)
    r += 1
    yrs = list(range(NH - 3, NH + 5))   # FY22A..FY29E
    put(ws, f'B{r}', 'Year to March', bold=True, color=WHITE, fill=NAVY)
    for k, i in enumerate(yrs):
        put(ws, f'{CL(3+k)}{r}', YLAB[i], bold=True, color=WHITE, fill=(BLUE2 if i < NH else NAVY), align='right')
    r += 1
    ev_cmp = f'({N("mcap")}-{dref("bridge")})'
    kf = [
        ('Net sales', lambda i: f'={R(IS,"ns",i)}', NUM),
        ('  growth', lambda i: f'={R(IS,"ns_g",i)}', PCT),
        ('EBITDA', lambda i: f'={R(IS,"ebitda",i)}', NUM),
        ('  EBITDA margin', lambda i: f'={R(IS,"ebitda_m",i)}', PCT),
        ('EBIT margin', lambda i: f'={R(IS,"ebit_m",i)}', PCT),
        ('PAT (attributable)', lambda i: f'={R(IS,"pat_p",i)}', NUM),
        ('EPS (Rs)', lambda i: f'={R(IS,"eps",i)}', NUM2),
        ('  EPS growth', lambda i: f'={R(IS,"eps_g",i)}', PCT),
        ('DPS (Rs)', lambda i: f'={R(IS,"dps",i)}', NUM2),
        ('P/E at CMP', lambda i: f'={N("cmp")}/{R(IS,"eps",i)}', MULT),
        ('EV/EBITDA at CMP (Mar-24 net cash)', lambda i: f'={ev_cmp}/{R(IS,"ebitda",i)}', MULT),
        ('ROE', lambda i: f'={R(HA,"roe",i)}', PCT),
        ('ROCE (pre-tax)', lambda i: f'={R(HA,"roce",i)}', PCT),
        ('Free cash flow (CFO - capex)', lambda i: f'={R(CFs,"fcf",i)}', NUM),
        ('Net cash / (debt)', lambda i: f'={R(BSs,"netcash",i)}', NUM),
    ]
    for lab, fn, fm in kf:
        put(ws, f'B{r}', lab)
        for k, i in enumerate(yrs):
            put(ws, f'{CL(3+k)}{r}', fn(i), fmt=fm)
        r += 1
    r += 1
    # ---------------- thesis
    put(ws, f'B{r}', 'Investment view (as at 30-Sep-2024)', bold=True, color=NAVY)
    r += 1
    thesis = [
        ('Franchise', 'India\'s largest brewer (~50% volume share; 50.5% FY21 -> 54% FY22 per S03; ~48-49% after Q1FY25 election disruption, S06), ~20 breweries, Kingfisher the largest beer brand. Heineken owns 61.5% and supplies the premium portfolio (Heineken, Heineken Silver, Amstel).'),
        ('What drove history', '=CONCATENATE("Net sales grew only ",TEXT((' + R(IS, 'ns', NH - 1) + '/' + R(IS, 'ns', 0) + ')^(1/5)-1,"0.0%")," CAGR FY19-24 (Rs",TEXT(' + R(IS, 'ns', 0) + ',"#,##0"),"cr to Rs",TEXT(' + R(IS, 'ns', NH - 1) + ',"#,##0"),"cr) while gross margin fell from ",TEXT(' + R(IS, 'gm', 0) + ',"0.0%")," to ",TEXT(' + R(IS, 'gm', NH - 1) + ',"0.0%")," on barley/glass inflation and weak bottle returns; EBITDA fell from Rs",TEXT(' + R(IS, 'ebitda', 0) + ',"#,##0"),"cr to Rs",TEXT(' + R(IS, 'ebitda', NH - 1) + ',"#,##0"),"cr. COVID (FY21 volume -38%) and record input inflation (FY23 gross margin -700bp) dominate the record.")'),
        ('Base-case thesis', '=CONCATENATE("Volume recovery plus premiumisation lift net sales ",TEXT((' + R(IS, 'ns', NH + 4) + '/' + R(IS, 'ns', NH - 1) + ')^(1/5)-1,"0.0%")," p.a. FY24-29E; gross margin recovers to ",TEXT(' + R(IS, 'gm', NH + 5) + ',"0.0%")," by FY30E; EBITDA margin rises from ",TEXT(' + R(IS, 'ebitda_m', NH - 1) + ',"0.0%")," (FY24A) to ",TEXT(' + R(IS, 'ebitda_m', NH + 4) + ',"0.0%")," (FY29E). EPS CAGR FY24-27E ",TEXT((' + R(IS, 'eps', NH + 2) + '/' + R(IS, 'eps', NH - 1) + ')^(1/3)-1,"0%"),". Management\'s 10-11% EBIT-margin target (S06) is reached about a year late in our base case.")'),
        ('Valuation', '=CONCATENATE("At Rs",TEXT(' + N('cmp') + ',"#,##0")," UBL trades on ",TEXT(' + N('cmp') + '/' + R(IS, 'eps', NH + 1) + ',"0")," x FY26E EPS. DCF fair value Rs",TEXT(' + dref('fv') + ',"#,##0")," and peer multiples (Rs",TEXT(' + N('rel_pe') + ',"#,##0"),"-",TEXT(' + N('rel_ev') + ',"#,##0"),") all sit below the share price. Reverse DCF: the price implies ~",TEXT(' + dref('g_mkt') + ',"0.0%")," perpetual growth from FY34E, or ",TEXT(' + dref('mult_mkt') + ',"0"),"x FY34E EBITDA.")'),
        ('Conclusion', '=CONCATENATE("Rule-based rating: ",' + N('rating') + ',". The share price discounts a margin and growth path well beyond our base case: even the bull-case DCF (Rs",TEXT(' + N('scn_bull') + ',"#,##0"),") is ",TEXT(1-' + N('scn_bull') + '/' + N('cmp') + ',"0%")," below it, and peer multiples point the same way.")'),
        ('Key upside risks', 'Faster margin recovery (barley deflation, bottle returns), excise rationalisation, Heineken brand scale-up, M&A interest from parent, sustained high-single-digit category growth.'),
        ('Key downside risks', 'State excise hikes and price controls (Karnataka AED 175% -> 195% in 7 months, S16), Telangana receivables (~Rs900cr, S06), share loss to regional value brands (S14), election-related supply restrictions, capacity bottlenecks.'),
    ]
    for lab, txt in thesis:
        put(ws, f'B{r}', lab, bold=True)
        put(ws, f'C{r}', txt, wrap=True)
        ws.merge_cells(f'C{r}:J{r}')
        ws.row_dimensions[r].height = 42
        r += 1
    ws.freeze_panes = 'A6'
    return ws


# ============================================================================= HIST_ANALYSIS extras
def hist_analysis_extras(ws):
    CUR[0] = HA
    r = TS.registry[HA].end + 2
    section(ws, r, 'Indian beer industry and UBL positioning - data points available before the cutoff')
    r += 1
    for c, h in zip('BCDEF', ['Metric', 'Value', 'Period', 'Source', '']):
        put(ws, f'{c}{r}', h, bold=True, color=WHITE, fill=NAVY)
    ws.merge_cells(f'F{r}:T{r}')
    put(ws, f'F{r}', 'Comment', bold=True, color=WHITE, fill=NAVY)
    r += 1
    items = [
        ('Industry volume (million cases)', 100, '2005', 'S05', 'Board report, AR FY20'),
        ('Industry volume (million cases)', 300, '2019', 'S05/S04', '"crossed 300 million cases"; lower bound'),
        ('Industry volume (million cases)', 345, 'CY2023', 'S14', 'IWSR data cited by Economic Times, 22-Jul-2024'),
        ('Implied industry volume CAGR 2019-2023', '=(C{r2}/C{r1})^(1/4)-1', '2019-23', 'Derived', 'Upper bound because 2019 is ">300"; COVID years included'),
        ('Industry volume CAGR (company estimate)', 0.07, '2015-2020', 'S04', 'Conflicts with CEO view that 7-year pre-COVID growth was "low single digit" (S06); we treat 3.5-7% as the range'),
        ('UBL net sales CAGR FY19-FY24', f'=({R(IS,"ns",NH-1)}/{R(IS,"ns",0)})^(1/5)-1', 'FY19-24', 'Model', 'Value growth; volume roughly flat-to-up over the period'),
        ('UBL market share (volume)', 0.52, 'FY20', 'S05', 'AR FY20 MD&A (citing Business Standard)'),
        ('UBL market share (volume)', 0.505, 'FY21', 'S03', 'AR FY22 sustainability report'),
        ('UBL market share (volume)', 0.54, 'FY22', 'S03', 'AR FY22 sustainability report'),
        ('UBL market share (volume)', '~48-49%', 'Q1FY25', 'S06', 'Analyst citing media interview on Q1FY25 call; mgmt: ~50% "over the last few years"'),
        ('UB + AB InBev combined share', 0.719, 'CY2022', 'S14', 'IWSR'),
        ('UB + AB InBev combined share', 0.678, 'CY2023', 'S14', 'Regional value brands gained ~400bp'),
        ('Top-3 brewers (UBL, AB InBev, Carlsberg) share of sales', 0.85, '2024', 'S15', 'Brewers Association of India formed May-2024'),
        ('Premium share of industry volume', '<15%', 'CY2023', 'S14', 'IWSR; strong beer >80% of consumption (S04)'),
        ('Per-capita beer consumption (litres)', 2, 'FY24', 'S01', 'IWSR via ET cites ~3 litres (S14); global average ~30 litres (S05)'),
        ('Markets where the state sets the retail price', '>60%', 'FY20-21', 'S04/S05', 'Plus state monopolies in wholesale/retail in many states'),
        ('Share of UBL volume moved interstate', 0.15, 'FY24', 'S07', 'Exposes UBL to inter-state transfer restrictions (election period)'),
        ('UBL premium segment volume growth', 0.60, 'FY23', 'S02', '"close to 60%"'),
        ('UBL premium segment volume growth', 0.03, 'FY24', 'S01', '"close to 3%"; Q4FY24 +21% (S07)'),
        ('UBL premium segment volume growth', 0.44, 'Q1FY25', 'S06', 'Ultra/Ultra Max >50% in season'),
        ('Karnataka additional excise duty on beer', '175% -> 185% -> 195%', 'Jul-23 / Feb-24', 'S16', 'Further strong-beer levy proposed Sep-24'),
        ('Telangana receivables overdue (UBL)', '~Rs700-900 cr', 'May-24 / Jul-24', 'S07/S06', 'Industry dues >Rs5,000cr; drove FY24 receivable days to 46'),
    ]
    first = r
    rmap = {}
    for k, (m, v, per, src, cm) in enumerate(items):
        rr = r + k
        rmap[k] = rr
    for k, (m, v, per, src, cm) in enumerate(items):
        rr = rmap[k]
        put(ws, f'B{rr}', m)
        if isinstance(v, str) and v.startswith('=') and '{r1}' in v:
            v = v.replace('{r1}', str(rmap[1])).replace('{r2}', str(rmap[2]))
        fm = PCT if (isinstance(v, float) and v < 1) or (isinstance(v, str) and v.startswith('=')) else NUM
        put(ws, f'C{rr}', v, fmt=fm, align='right')
        put(ws, f'D{rr}', per)
        put(ws, f'E{rr}', src)
        put(ws, f'F{rr}', cm, italic=True, color='595959', size=8)
    r = r + len(items) + 2
    # charts
    i0, i1 = FIRST_COL, FIRST_COL + NH + NF - 1
    hdr_row = 5

    def line_chart(title, keys, anchor, ytitle, fmt='0%', bar_key=None, sheet_for_bar=IS):
        ch = LineChart()
        ch.title = title
        ch.height, ch.width = 7, 15
        for key, lab in keys:
            rr = TS.registry[HA].rows[key]
            ref = Reference(ws, min_col=i0, max_col=i1, min_row=rr, max_row=rr)
            ch.add_data(ref, from_rows=True, titles_from_data=False)
        from openpyxl.chart.series import SeriesLabel
        for s, (key, lab) in zip(ch.series, keys):
            s.tx = SeriesLabel(v=lab)
            s.smooth = False
        ch.set_categories(Reference(ws, min_col=i0, max_col=i1, min_row=hdr_row, max_row=hdr_row))
        ch.y_axis.number_format = fmt
        ch.y_axis.title = ytitle
        ch.y_axis.majorGridlines = None
        ch.legend.position = 'b'
        ws.add_chart(ch, anchor)

    line_chart('Gross, EBITDA and EBIT margin (FY19A-FY34E)', [('gm', 'Gross margin'), ('ebitda_m', 'EBITDA margin'), ('ebit_m', 'EBIT margin')], f'B{r}', '% of net sales')
    line_chart('Return ratios', [('roe', 'ROE'), ('roce', 'ROCE'), ('roic', 'ROIC')], f'J{r}', '%')
    line_chart('Working capital days', [('rec_days', 'Receivable days'), ('inv_days', 'Inventory days'), ('pay_days', 'Payable days')], f'B{r+16}', 'days', fmt='0')
    # net sales bar
    ch = BarChart()
    ch.title = 'Net sales (Rs cr) - FY19A-FY34E'
    ch.height, ch.width = 7, 15
    isws = ws.parent[IS]
    rr = TS.registry[IS].rows['ns']
    ch.add_data(Reference(isws, min_col=i0, max_col=i1, min_row=rr, max_row=rr), from_rows=True, titles_from_data=False)
    ch.set_categories(Reference(ws, min_col=i0, max_col=i1, min_row=hdr_row, max_row=hdr_row))
    ch.series[0].graphicalProperties.solidFill = BLUE2
    ch.legend = None
    ch.y_axis.majorGridlines = None
    ch.y_axis.number_format = '#,##0'
    ws.add_chart(ch, f'J{r+16}')


# ============================================================================= SOURCES
SOURCES = [
    ('S01', 'Annual Report 2023-24 (incl. audited consolidated financial statements)', 'United Breweries Ltd', 'FS approved 07-May-2024; report dated Jul-2024 (AGM 01-Aug-2024)', 'FY24 (FY23 comparatives)',
     'https://files.tijorifinance.com/india/company/4454/2811/AR-24.pdf', 'Consolidated P&L/BS/CF (pdf p.94-95); other-expense note 28; tax note (25.17%); MD&A: volume +1.8%, NS +8%, premium +~3%, capex Rs190cr, DPS Rs10 (~65% payout), per-capita ~2 litres, delayed collections from a state beverages corporation', 'Hist_Data, Drivers, Assumptions_Research', 'Accessed (mirror of exchange filing)'),
    ('S02', 'Annual Report 2022-23', 'United Breweries Ltd', 'FS approved 04-May-2023', 'FY23 (FY22 comparatives)',
     'https://files.tijorifinance.com/india/company/4454/2811/AR-23.pdf', 'FY22 comparatives; FY23 volume +31%, pricing ~6%, gross margin -~700bp, TN/AP impairment Rs33cr, capex Rs156cr, premium +~60%', 'Hist_Data, Hist_Analysis', 'Accessed'),
    ('S03', 'Annual Report 2021-22', 'United Breweries Ltd', 'FS approved 26-Apr-2022', 'FY22 (FY21 restated comparatives)',
     'https://files.tijorifinance.com/india/company/4454/2811/AR-22.pdf', 'FY21 restated BS (MSME payables and current maturities reclassified); Heineken stake 46.5% -> 61.5% (Jun-2021); market share 50.5% (FY21) -> 54.0% (FY22); DPS Rs10.50', 'Hist_Data, Hist_Analysis, Summary', 'Accessed'),
    ('S04', 'Annual Report 2020-21', 'United Breweries Ltd', 'FS approved 27-Apr-2021', 'FY21 (FY20 comparatives)',
     'https://files.tijorifinance.com/india/company/4454/2811/AR-21.pdf', 'FY20 comparatives; FY21 volume -38%; industry CAGR ~7% (2015-20); >60% of markets with state-set prices; strong beer >80%; LT borrowings incl. current maturities Rs9,202 lakh at 31-Mar-20', 'Hist_Data, Hist_Analysis', 'Accessed'),
    ('S05', 'Annual Report 2019-20', 'United Breweries Ltd', 'FS approved 24-Jun-2020', 'FY20 (FY19 comparatives)',
     'https://files.tijorifinance.com/india/company/4454/2811/AR-20.pdf', 'FY19 comparatives; industry ~100m cases (2005) -> >300m (2019), ~320m current; UBL share ~52%; LT borrowings incl. current maturities Rs20,549 lakh at 31-Mar-19', 'Hist_Data, Hist_Analysis', 'Accessed'),
    ('S06', 'Q1 FY25 earnings call transcript', 'United Breweries Ltd (transcript via Quartr / stockanalysis.com)', '26-Jul-2024', 'Q1 FY25 (Apr-Jun 2024)',
     'https://stockanalysis.com/quote/bom/532478/transcripts/197065-q1-24-25/', 'NS +9%, volume +5%, premium +44%, GM +247bp, EBIT +29%; 3-4pt election impact; EBIT margin ~6% -> 10-11% in 2-3 years; high-single-digit category volume outlook; Telangana dues ~Rs900cr (industry >Rs5,000cr); fridges to triple; capacity work in ~10 states; ~48-49% share cited', 'Drivers, Assumptions_Research, Scenarios', 'Accessed. Official PDF on unitedbreweries.com returned HTTP 403 to the build environment'),
    ('S07', 'Q4 FY24 earnings call transcript', 'United Breweries Ltd (transcript via Quartr / stockanalysis.com)', '08-May-2024', 'Q4 FY24 / FY24',
     'https://stockanalysis.com/quote/bom/532478/transcripts/197002-q4-23-24/', 'FY24 volume ~+2%, NS +8%; Q4 volume +11%, NS +21%, GM +312bp; Telangana ~Rs700-800cr unpaid; ~15% of volume moved interstate; premium a single-digit share of portfolio', 'Drivers, Hist_Analysis', 'Accessed'),
    ('S08', '"Beer is at the beginning of an era of growth in India: Heineken CEO"', 'Mint', '31-Mar-2024', 'Q3 FY24',
     'https://www.livemint.com/companies/people/beer-is-at-the-beginning-of-an-era-of-growth-in-india-heineken-ceo-11711873852873.html', 'Q3FY24 volume +8%; Heineken views India as near an inflection point; local sourcing insulated India from barley shock', 'Assumptions_Research', 'Accessed'),
    ('S09', 'UBL consolidated quarterly results (compilation of BSE filings)', 'Screener.in', 'Q1 FY25 results filed 25-Jul-2024 (page accessed Dec-2026)', 'Q2 FY24 - Q1 FY25',
     'https://www.screener.in/company/UBL/consolidated/', 'Quarterly net sales, EBITDA, D&A, PBT, PAT, EPS. Later quarters on the same page were ignored.', 'Hist_Data (quarterly block), Comps', 'Accessed. Secondary compilation - primary BSE PDF not retrievable (API access denied)'),
    ('S10', 'Historical prices UBL.NS and Nifty 50 (^NSEI)', 'Yahoo Finance', 'Daily closes to 30-Sep-2024', 'Aug-2019 - Sep-2024',
     'https://finance.yahoo.com/quote/UBL.NS/history', 'CMP Rs2,175.45 (30-Sep-24); 60 month-end returns for beta; March year-end prices; 52-week range Rs1,549-2,181', 'WACC, Comps, Summary', 'Accessed (chart API)'),
    ('S11', 'Long-term government bond yields: 10-year, India (INDIRLTLT01STM)', 'OECD via FRED, Federal Reserve Bank of St. Louis', 'Sep-2024 observation', 'Sep-2024 monthly average',
     'https://fred.stlouisfed.org/series/INDIRLTLT01STM', 'India 10-year yield 6.8325% (Sep-2024)', 'WACC', 'Accessed'),
    ('S12', 'Country Default Spreads and Risk Premiums - July 2024 update', 'A. Damodaran, NYU Stern', '01-Jul-2024', 'Jul-2024',
     'https://pages.stern.nyu.edu/~adamodar/pc/datasets/ctrypremJuly24.xlsx', 'India (Baa3): total ERP 6.80%, CRP 2.68%, rating default spread 2.07%; mature-market ERP 4.12%', 'WACC', 'Accessed'),
    ('S13', 'Country Default Spreads and Risk Premiums - January 2024 update', 'A. Damodaran, NYU Stern', '01-Jan-2024', 'Jan-2024',
     'https://pages.stern.nyu.edu/~adamodar/pc/archives/ctryprem23.xlsx', 'India total ERP 7.81% (cross-check only)', 'WACC', 'Accessed'),
    ('S14', '"Local beer makers call the shots in value segments; gain combined mkt share by 400 bps"', 'The Economic Times (citing IWSR)', '22-Jul-2024', 'CY2023',
     'https://economictimes.indiatimes.com/industry/cons-products/liquor/local-beer-makers-call-the-shots-in-value-segments-gain-combined-mkt-share-by-400-bps/articleshow/111909278.cms', '345m cases sold in 2023; premium <15%; UB + AB InBev share 67.8% (2023) vs 71.9% (2022); value segment +1.2%; per-capita ~3 litres', 'Hist_Analysis, Drivers, Scenarios', 'Accessed'),
    ('S15', '"UBL, AB-InBev, Carlsberg jointly form Brewers\' Association of India"', 'Outlook Business / The Economic Times', '30-May-2024', '2024',
     'https://www.outlookbusiness.com/news/ubl-ab-inbev-carlsberg-jointly-form-brewers-association-of-india', 'Three brewers ~85% of Indian beer sales', 'Hist_Analysis', 'Verified via search-result extract only'),
    ('S16', '"Karnataka government to increase the excise duty on strong beer rates"', 'The Hindu', '14-Sep-2024', '2023-24',
     'https://www.thehindu.com/news/national/karnataka/karnataka-keen-to-levy-higher-excise-duty-on-strong-beer-with-higher-alcohol-content/article68641402.ece', 'Karnataka AED on beer 175% -> 185% (Jul-2023) -> 195% (Feb-2024); strong-beer levy proposed', 'Hist_Analysis, Scenarios', 'Verified via search-result extract only'),
    ('S17', 'Peer company pages: United Spirits, Radico Khaitan, Som Distilleries, Tilaknagar, Globus Spirits, Piccadilly Agro', 'Screener.in', 'FY24 annual and quarters to Jun-2024 (accessed Dec-2026)', 'FY24; LTM Jun-2024',
     'https://www.screener.in/company/UNITDSPR/consolidated/', 'LTM net sales, EBITDA, D&A, PAT, EPS; equity capital + reserves at Mar-24', 'Comps', 'Accessed; later periods ignored'),
    ('S18', 'Fundamentals time series (balance sheet / income statement)', 'Yahoo Finance', 'FY ending 31-Mar-2024 (India); CY2023 (global)', 'Mar-2024 / Dec-2023',
     'https://query2.finance.yahoo.com/ws/fundamentals-timeseries/v1/finance/timeseries/UNITDSPR.NS', 'Total debt, cash & short-term investments, NCI, shares for peers; CY23 revenue, EBITDA, net income for Heineken, AB InBev, Carlsberg', 'Comps', 'Accessed; secondary data'),
    ('S19', 'Closing prices 30-Sep-2024 for peers and EURUSD', 'Yahoo Finance', '30-Sep-2024', '30-Sep-2024',
     'https://finance.yahoo.com/quote/UNITDSPR.NS/history', 'USL 1,589.90; Radico 2,045.45; SDBL 116.12; Tilaknagar 300.30; Globus 1,233.75; Piccadilly 745.45 (BSE); Heineken EUR79.64; AB InBev EUR59.38; Carlsberg DKK797.60; EURUSD 1.1170', 'Comps', 'Accessed (chart API)'),
    ('S20', 'Monetary and Credit Information Review, August 2024', 'Reserve Bank of India', 'Aug-2024', 'Aug-2024',
     'https://website.rbi.org.in/documents/87730/106503723/MCIR+August+2024.pdf', 'MPC kept the policy repo rate at 6.50% (used to anchor treasury yield)', 'Drivers', 'Verified via search-result extract only (PDF redirect blocked)'),
    ('S21', 'Original student workbook "UBL.xlsx"', 'Project author (GitHub issue #1)', 'Sep-2024', 'FY18-FY24',
     'https://github.com/user-attachments/files/35683238/UBL.xlsx', 'Audited; prior beta 0.738 vs BSE 100, Ke 14.8%, DCF Rs1,528, relative Rs1,126-1,163 vs CMP Rs1,602', 'WACC, Model Audit Report', 'Accessed; preserved unchanged in /original'),
]
# keep IDs consistent with text above: S16 Hindu, S20 RBI. Map earlier references used in labels.


def build_sources(wb):
    ws = wb.create_sheet('Sources')
    CUR[0] = 'Sources'
    setup(ws, 'Source database', 'Every external input is traceable to one of these sources. Only material published on or before 30-Sep-2024 is used as evidence; access dates after the cutoff relate to retrieval only.', tab='7F7F7F')
    hdr = ['ID', 'Title', 'Publisher', 'Publication date', 'Period covered', 'URL', 'Information extracted', 'Used in', 'Access / verification status']
    widths = [6, 42, 26, 22, 18, 50, 70, 26, 30]
    for k, (h, w) in enumerate(zip(hdr, widths)):
        c = CL(2 + k)
        ws.column_dimensions[c].width = w
        put(ws, f'{c}6', h, bold=True, color=WHITE, fill=NAVY, wrap=True)
    for n, s in enumerate(SOURCES):
        rr = 7 + n
        for k, v in enumerate(s):
            c = put(ws, f'{CL(2+k)}{rr}', v, wrap=True, color=(C_EXT if k == 5 else C_CALC))
            if k == 5:
                c.hyperlink = v
                c.font = f(color='0563C1', underline='single')
        ws.row_dimensions[rr].height = 48
    r = 8 + len(SOURCES)
    put(ws, f'B{r}', 'Conflicting evidence and how it was resolved', bold=True, color=NAVY)
    conflicts = [
        'FY19-FY21 historicals: the original workbook used STANDALONE figures for FY18-FY21 and CONSOLIDATED for FY22-FY24. Rebuilt model uses consolidated for all years, taking each year from the latest report that presents it (FY21 from restated comparatives in S03).',
        'Industry growth: AR FY21 cites ~7% volume CAGR 2015-20 (S04) while the CEO describes 7-year pre-COVID category growth as "low single digit" (S06), and 300m (2019) -> 345m (2023) cases implies ~3.6% p.a. (S05/S14). The base case (5.5-7%) sits between history and management\'s aspiration; bear case uses the historical ~3.5%.',
        'Per-capita consumption: ~2 litres (S01, company) vs ~3 litres (IWSR via S14). Not used numerically; both shown.',
        'Market share: 52% (FY20, S05), 54% (FY22, S03), ~48-49% after Q1FY25 (S06). We do not model share explicitly; volume growth captures it.',
        'FY24 cash flow statement prints interest paid as +598 (S01). The printed financing total (-12,240) and cash reconciliation only work with +598, so the figure is kept as printed and flagged; the original workbook entered -598, breaking its cash reconciliation by Rs12cr.',
        'Q1FY25 net sales: Rs2,475cr (Screener consolidated, S09) vs "9% growth" (S06). Consistent (2,475 / derived Q1FY24 2,276 = +8.7%).',
        'Risk premium: Damodaran India ERP fell from 7.81% (Jan-24, S13) to 6.80% (Jul-24, S12). The latest pre-cutoff estimate (Jul-24) is used.',
    ]
    for k, t in enumerate(conflicts):
        put(ws, f'B{r+1+k}', f'{k+1}.')
        put(ws, f'C{r+1+k}', t, wrap=True)
        ws.merge_cells(f'C{r+1+k}:H{r+1+k}')
        ws.row_dimensions[r + 1 + k].height = 36
    ws.freeze_panes = 'C7'
    return ws


# ============================================================================= ASSUMPTIONS & RESEARCH REGISTER
def txt_series(sheet, key, idxs, fmt):
    parts = []
    for i in idxs:
        parts.append(f'"{YLAB[i]} "&IFERROR(TEXT({R(sheet,key,i)},"{fmt}"),{R(sheet,key,i)})')
    return '=' + '&" | "&'.join(parts)


def build_assumptions(wb):
    ws = wb.create_sheet('Assumptions_Research')
    CUR[0] = 'Assumptions_Research'
    setup(ws, 'Assumptions and research register', 'Central record of every material assumption: evidence, guidance, source and judgement. Numeric values are live links to the model (they change with the scenario switch).', tab='C00000')
    hdr = ['#', 'Assumption', 'Historical actuals', 'Forecast (live scenario)', 'Bear / Base / Bull', 'Reason for the assumption', 'Historical trend', 'Management guidance (pre-cutoff)',
           'Industry / macro evidence', 'Sources', 'Source dates', 'Analyst judgement', 'Valuation impact']
    widths = [4, 24, 34, 34, 26, 44, 36, 40, 40, 10, 16, 40, 30]
    for k, (h, w) in enumerate(zip(hdr, widths)):
        c = CL(2 + k)
        ws.column_dimensions[c].width = w
        put(ws, f'{c}6', h, bold=True, color=WHITE, fill=NAVY, wrap=True)
    hy = list(range(1, NH))
    fy = [NH, NH + 1, NH + 2, NH + 4, NH + 9]

    def bbb(key, fm, j=2):
        reg = TS.registry[DRV]
        cc = col(ti(j))
        return '=' + '&" / "&'.join([f'TEXT(Drivers!{cc}{reg.rows[key]+1+k},"{fm}")' for k in range(3)]) + f'&" ({D.FCST_YEARS[j]}E)"'

    A = [
        ('Volume growth', txt_series(RC, 'vol_g', hy, '0.0%'), txt_series(DRV, 'vol', fy, '0.0%'), bbb('vol', '0.0%', 1),
         'Volume is the main lever for a business with ~50% share; UBL does not disclose absolute volume, so growth rates are modelled directly.',
         'FY21 -38% (COVID), FY23 +31% (reopening), FY24 +1.8%; FY20 and FY22 not disclosed. Q1FY25 +5%, Q4FY24 +11%.',
         'High-single-digit category volume growth "outlook"; national volume would have been 8-9% in Q1FY25 ex-elections; capacity constrained in several states.',
         'Industry 300m (2019) -> 345m cases (2023) = ~3.6% p.a.; company cited ~7% 2015-20; value brands gaining share.', 'S01 S04 S05 S06 S07 S14', 'Jul-24 / 26-Jul-24 / 22-Jul-24',
         'Base 5.5% FY25E (election-hit Q1) rising to 7% while capacity is added, fading to 5% by FY33E. Below management aspiration, above long-run history.', 'Grid 4: +/-1pp volume growth every year = c.+/-Rs55/share (base)'),
        ('Net realisation growth', txt_series(RC, 'real_g', hy, '0.0%'), txt_series(DRV, 'real', fy, '0.0%'), bbb('real', '0.0%', 1),
         'Captures state-approved price increases plus brand/state mix (premiumisation).',
         'Implied +6.4% FY24 and ~+3.8% Q1FY25; FY23 -1.9% as ~6% pricing was offset by adverse state mix.',
         'Revenue management and premium mix drove Q1 margins; price approvals delayed by elections; pricing "ad hoc" and state-dependent (S07).',
         'Premium <15% of industry volume (S14); RBI CPI target 4%.', 'S01 S02 S06 S07 S14', 'May-24 / Jul-24',
         'Base 3.5-4%: near CPI plus modest mix. Bull 4.5-5% if premium (Heineken, Ultra) compounds; bear 2-2.5% if duty hikes block pass-through.', 'Grid 4'),
        ('Gross margin', txt_series(IS, 'gm', hy, '0.0%'), txt_series(DRV, 'gm', fy, '0.0%'), bbb('gm', '0.0%', 4),
         'Largest swing factor: barley/malt, glass bottles (new vs returned), cans and packaging.',
         '53.6% FY19 -> 49.9% FY22 -> 43.1% FY23 -> 42.7% FY24; Q4FY24 +312bp, Q1FY25 +247bp YoY.',
         'Barley/malt tailwind, modest bottle/can inflation, improving bottle return rates but not back to pre-COVID (S06).',
         'Heineken CEO: cost normalisation in 2024 (S08).', 'S01 S06 S07 S08', 'Mar-24 / May-24 / Jul-24',
         'Base: ~330bp recovery to 46% by FY30E, still ~760bp below FY19 (price caps, higher can mix, more new glass). Bull 48.5% (near FY22), bear 43% (no recovery).', 'Grid 3: +/-100bp EBITDA margin every year = c.+/-Rs66/share (base)'),
        ('Employee costs (% NS)', txt_series(IS, 'emp_pct', hy, '0.0%'), txt_series(DRV, 'emp', fy, '0.0%'), bbb('emp', '0.0%', 4),
         'Mostly fixed; includes contract labour from FY22.', '6.9% FY19, 11.4% FY21 (COVID), 8.0% FY24.',
         'Deliberate investment in trade marketing, procurement, consumer insights; efficiency/duplication removal planned (S06).', 'n.a.', 'S01 S06', 'Jul-24',
         'Base: 8.0% FY25E falling to 7.0% by FY31E on operating leverage (FY19: 6.9%).', 'Via EBITDA margin'),
        ('Other expenses (% NS)', txt_series(IS, 'oth_pct', hy, '0.0%'), txt_series(DRV, 'oth', fy, '0.0%'), bbb('oth', '0.0%', 4),
         'A&P, freight, distribution, power, rates & taxes; partly variable.', '29.0% FY19 -> 26.2% FY24 (distribution cost fell from 3.5% to 1.3% of NS).',
         'Plan to triple cold-fridge investment in 12-18 months; more BTL and feet-on-street (S06).', 'n.a.', 'S01 S06', 'Jul-24',
         'Base: 26.2% FY25E easing to 25.0% by FY31E as freight/distribution efficiencies offset higher A&P and fridges.', 'Via EBITDA margin'),
        ('EBITDA / EBIT margin (output)', txt_series(IS, 'ebit_m', hy, '0.0%'), txt_series(IS, 'ebit_m', fy, '0.0%'), 'Output of the three cost drivers',
         'Cross-check of cost drivers against guidance.', 'EBIT margin 6.0% FY24 vs ~13% FY19.',
         '"Internally we report around 6% operating margins today... should go to at least 10-11% in the next two to three years" - CEO, 26-Jul-2024 (S06).', 'n.a.', 'S06', '26-Jul-24',
         'Base: 9.2% EBIT margin FY27E, 10.1% FY28E - guidance met about a year late. Bull meets it on time (11.2% FY27E); bear stays ~6-7%.', 'Main driver of the gap to market price'),
        ('Capex (% NS)', txt_series(CX, 'capex_pct', hy, '0.0%'), txt_series(DRV, 'capex', fy, '0.0%'), bbb('capex', '0.0%', 1),
         'Capacity expansion in ~10 states, fridges, brewery upgrades.', '6.6% FY19-6.4% FY20 (expansion), 2.1-3.0% FY22-24.',
         '"Whatever capex we will need ... we will get it"; new brewery takes ~2.5 years (S06).', 'n.a.', 'S06', '26-Jul-24',
         'Base 4.5% FY26-27E peak, fading to 3% (near D&A) by FY34E.', 'Grid 5'),
        ('D&A rate', txt_series(CX, 'da_rate', hy, '0.0%'), txt_series(DRV, 'da_rate', fy, '0.0%'), 'Same all scenarios',
         'Links depreciation to the asset base.', '11.1-11.6% of opening PP&E FY22-24.', 'n.a.', 'n.a.', 'S01-S03', 'n.a.', 'Average FY22-24A.', 'Small'),
        ('Receivable days', txt_series(WC, 'rec_days', hy, '0'), txt_series(DRV, 'rec_days', fy, '0.0'), bbb('rec_days', '0', 2),
         'State corporations pay duty-inclusive invoices; delays tie up cash.', '39 FY19, 31 FY23, 46 FY24 (Telangana).',
         'Telangana unpaid ~Rs700-800cr (May-24) -> ~Rs900cr (Jul-24); no provision needed (government counterparty) (S06/S07).', 'Industry dues >Rs5,000cr in Telangana (S06).', 'S06 S07', 'May-24 / Jul-24',
         'Base: gradual normalisation to 36 days by FY28E; bear: no recovery.', 'Each 5 days = c.Rs300cr of cash (FY26E gross revenue)'),
        ('Inventory / payable days', txt_series(WC, 'inv_days', hy, '0'), txt_series(WC, 'pay_days', fy, '0'), 'Same all scenarios',
         'Inventory includes returnable glass; payables on COGS + other expenses.', 'Inventory 107-127 days ex-FY21; payables 39-51 days ex-FY21.', 'n.a.', 'n.a.', 'S01-S05', 'n.a.',
         'Inventory 110 days, payables 48 days.', 'Small'),
        ('Tax rate', txt_series(IS, 'etr', hy, '0.0%'), txt_series(DRV, 'tax', fy, '0.0%'), 'Same all scenarios',
         'Statutory rate under s.115BAA.', 'ETR 25.4-36% FY19-24 (FY19 pre-115BAA at 35.9%).', 'n.a.', 'Statutory 25.17% (S01).', 'S01', 'Jul-24', 'Statutory rate; cash tax = book tax.', 'Small'),
        ('Dividend payout', txt_series(DT, 'payout', hy, '0%'), txt_series(DRV, 'payout', fy, '0%'), 'Same all scenarios',
         'Cash return; does not affect FCFF value.', '12% FY20, 76% FY22, ~65% FY23-24.', '"circa 65% pay out of profit after tax" (S01/S02).', 'n.a.', 'S01 S02', 'Jul-24', '65% maintained.', 'None on DCF (affects cash/other income only)'),
        ('Risk-free rate', f'="India 10-yr G-sec Sep-24 avg: "&TEXT({N("rf")},"0.00%")', f'=TEXT({N("rf")},"0.00%")', 'n.a.',
         'Local-currency Rf for INR cash flows.', 'Jun-24 ~6.98%, Sep-24 average 6.83% (falling).', 'n.a.', 'OECD/FRED series (S11).', 'S11', 'Sep-24', 'No normalisation applied.', 'Grid 1 (via WACC)'),
        ('Equity risk premium', f'=TEXT({N("erp")},"0.00%")', f'=TEXT({N("erp")},"0.00%")', 'n.a.',
         'India total ERP (mature 4.12% + CRP 2.68%).', 'Jan-24 7.81% -> Jul-24 6.80% (S12/S13).', 'n.a.', 'Damodaran Jul-2024 (S12).', 'S12 S13', '01-Jul-24',
         'Combining local Rf with a total ERP partly double-counts country risk; Ke_alt (stripping the default spread) shown on WACC sheet as a lower bound.', 'Grid 1'),
        ('Beta', f'="Raw "&TEXT({N("beta_raw")},"0.00")&", R2 "&TEXT({N("r2")},"0.00")', f'="Blume-adjusted "&TEXT({N("beta")},"0.00")', 'n.a.',
         'Regression on 60 monthly returns vs Nifty 50 (Oct-19 to Sep-24).', 'Original workbook: 0.74 vs BSE 100 (log returns).', 'n.a.', 'Consumer-staple betas typically <1.', 'S10', 'Sep-24', 'Blume adjustment for estimation error.', 'Grid 1'),
        ('Cost of equity / WACC', f'="Ke "&TEXT({N("ke")},"0.0%")&"; WACC "&TEXT({N("wacc")},"0.0%")', f'="Alt Ke "&TEXT({N("ke_alt")},"0.0%")', 'n.a.',
         'CAPM; market-value weights; debt <0.2% of capital.', 'Original workbook WACC 14.6% (book weights, Rm 17.6%).', 'n.a.', 'n.a.', 'S10-S12', 'Sep-24', 'WACC ~ Ke as UBL is net cash.', 'Grid 1: WACC -1pp = +32%, +1pp = -20% (base)'),
        ('Cost of debt', f'=TEXT({N("kd_pre")},"0.00%")&" pre-tax"', f'=TEXT({N("kd_post")},"0.00%")&" post-tax"', 'n.a.',
         'Rf + 100bp; also used for forecast interest.', 'Reported finance cost includes non-debt charges.', 'n.a.', 'n.a.', 'S11', 'Sep-24', 'Immaterial.', 'Negligible'),
        ('Terminal growth', f'="Bear/Base/Bull "&TEXT({N("tg_bear")},"0%")&" / "&TEXT({N("tg_base")},"0%")&" / "&TEXT({N("tg_bull")},"0%")', f'=TEXT({N("tg")},"0.0%")', 'see col C',
         'Long-run nominal growth after FY34E.', 'Original workbook used 9.5% (sales growth) - too close to WACC.', 'n.a.', 'RBI 4% CPI target + ~2% real; low per-capita consumption supports growth above inflation.', 'S01 S20', 'Jul-24',
         'Base 6%: deliberately below India nominal GDP growth.', 'Grid 1/2'),
        ('Terminal RONIC', f'="Bear/Base/Bull "&TEXT({N("ronic_bear")},"0%")&" / "&TEXT({N("ronic_base")},"0%")&" / "&TEXT({N("ronic_bull")},"0%")', f'=TEXT({N("ronic")},"0.0%")', 'see col C',
         'Sets reinvestment needed to sustain terminal growth (g/RONIC).', 'ROIC 9.5% FY24A, 12.5% FY20A; base forecast ~26% by FY34E (Hist_Analysis).', 'n.a.', 'Global brewers trade ~10.5x EV/EBITDA; base TV = 11.2x FY34E EBITDA (Comps/DCF).', 'Model, S18', 'n.a.', 'Base 20%: incremental returns fade below the ~26% FY34E ROIC but stay above FY24A.', 'Grid 2: 15% / 25% = Rs601 / Rs712'),
    ]
    for n, row in enumerate(A):
        rr = 7 + n
        put(ws, f'B{rr}', n + 1)
        for k, v in enumerate(row):
            put(ws, f'{CL(3+k)}{rr}', v, wrap=True, bold=(k == 0))
        ws.row_dimensions[rr].height = 75
    r = 8 + len(A)
    put(ws, f'B{r}', 'Data limitations', bold=True, color=NAVY)
    lims = ['UBL does not publish absolute volumes, realisation per case, state-wise revenue or segment margins. Volume growth is only disclosed for FY21, FY23, FY24 and quarters; FY20 and FY22 are not disclosed and are left as "n.d." rather than estimated.',
            'No pre-cutoff consensus forecasts were accessed; peer multiples are therefore trailing (LTM Jun-2024), not forward.',
            'The H1FY25 balance sheet was published after the cutoff (Oct-2024); the valuation bridge uses 31-Mar-2024 balances and rolls equity forward at Ke.',
            'Quarterly data and peer data come from secondary compilations (Screener.in, Yahoo Finance) because the exchange APIs were not accessible; figures reconcile to annual reports where both exist (UBL FY24 net sales Rs8,123cr).']
    for k, t in enumerate(lims):
        put(ws, f'B{r+1+k}', f'{k+1}.')
        put(ws, f'C{r+1+k}', t, wrap=True)
        ws.merge_cells(f'C{r+1+k}:I{r+1+k}')
        ws.row_dimensions[r + 1 + k].height = 30
    ws.freeze_panes = 'D7'
    return ws


# ============================================================================= CHECKS
def rng_row(sheet, key, i0, i1):
    s = TS.registry[sheet]
    return f'{sheet}!{col(i0)}{s.rows[key]}:{col(i1)}{s.rows[key]}'


def block(sheet, k0, k1, i0, i1):
    s = TS.registry[sheet]
    return f'{sheet}!{col(i0)}{s.rows[k0]}:{col(i1)}{s.rows[k1]}'


def build_checks(wb, sheets_for_errors):
    ws = wb.create_sheet('Checks')
    CUR[0] = 'Checks'
    setup(ws, 'Model integrity checks', 'Each check computes a difference (or count) and compares it with a tolerance. No check is forced: a FAIL means the model needs fixing.', tab='00B050')
    for k, w in {'B': 6, 'C': 70, 'D': 16, 'E': 12, 'F': 10, 'G': 60}.items():
        ws.column_dimensions[k].width = w
    for c, h in zip('BCDEFG', ['#', 'Check', 'Result', 'Tolerance', 'Status', 'How it is computed']):
        put(ws, f'{c}7', h, bold=True, color=WHITE, fill=NAVY)
    H0, H1, F0, F1 = 0, NH - 1, NH, NH + NF - 1
    T = TS.registry
    def maxabs(sheet, key, i0, i1):
        return f'=MAX(ABS(MAX({rng_row(sheet,key,i0,i1)})),ABS(MIN({rng_row(sheet,key,i0,i1)})))'
    def maxabs_diff(a, b):
        return f'=SUMPRODUCT(ABS({a}-{b}))'
    ckl = [
        ('Balance sheet balances - all years FY19A-FY34E (max abs difference, Rs cr)', maxabs(BSs, 'chk', H0, F1), 0.01, 'BS!chk row'),
        ('Historical total assets = total assets printed in annual reports (sum abs diff, Rs lakh)', maxabs_diff(rng_row(HD, 'bs_ta', H0, H1), rng_row(HD, 'bs_ta_rep', H0, H1)), 0.5, 'Hist_Data computed vs printed'),
        ('Historical total equity & liabilities = total assets printed (sum abs diff, Rs lakh)', maxabs_diff(rng_row(HD, 'bs_tel', H0, H1), rng_row(HD, 'bs_ta_rep', H0, H1)), 0.5, 'Hist_Data'),
        ('Model BS total assets (hist) = printed total assets / 100 (sum abs diff, Rs cr)', f'=SUMPRODUCT(ABS({rng_row(BSs,"ta",H0,H1)}-{rng_row(HD,"bs_ta_rep",H0,H1)}/100))', 0.01, 'Condensed BS reconciles to reported'),
        ('Historical PAT recomputed from line items = PAT printed (sum abs diff, Rs lakh)', maxabs_diff(rng_row(HD, 'pat', H0, H1), rng_row(HD, 'pat_rep', H0, H1)), 0.5, 'Income statement integrity'),
        ('Historical EPS (model) vs reported EPS (max abs diff, Rs)', f'=MAX(ABS(MAX({rng_row(IS,"eps",H0,H1)}-{rng_row(IS,"eps_rep",H0,H1)})),ABS(MIN({rng_row(IS,"eps",H0,H1)}-{rng_row(IS,"eps_rep",H0,H1)})))', 0.02, 'Share count consistency'),
        ('Historical CFO recomputed = CFO printed (sum abs diff, Rs lakh)', maxabs_diff(rng_row(HD, 'cf_cfo', H0, H1), rng_row(HD, 'cf_cfo_rep', H0, H1)), 0.5, 'Cash flow integrity'),
        ('Historical CFI recomputed = CFI printed (sum abs diff, Rs lakh)', maxabs_diff(rng_row(HD, 'cf_cfi', H0, H1), f'{HD}!{col(H0)}{0}:{col(H1)}{0}'), 0.5, 'Cash flow integrity'),
        ('Historical closing cash per cash flow = BS cash (sum abs diff, Rs cr)', f'=SUMPRODUCT(ABS({rng_row(CFs,"close",H0,H1)}-{rng_row(BSs,"cash",H0,H1)}))', 0.01, 'Cash balance reconciliation'),
        ('Forecast closing cash per cash flow = BS cash (sum abs diff, Rs cr)', f'=SUMPRODUCT(ABS({rng_row(CFs,"close",F0,F1)}-{rng_row(BSs,"cash",F0,F1)}))', 0.01, 'Cash balance reconciliation'),
        ('Forecast opening cash = prior-year closing cash (sum abs diff)', f'=SUMPRODUCT(ABS({rng_row(CFs,"open",F0,F1)}-{CFs}!{col(F0-1)}{T[CFs].rows["close"]}:{col(F1-1)}{T[CFs].rows["close"]}))', 0.01, 'Cash roll-forward'),
        ('Debt schedule closing borrowings = BS borrowings (sum abs diff)', f'=SUMPRODUCT(ABS({rng_row(DT,"borr_close",F0,F1)}-{rng_row(BSs,"borr",F0,F1)}))', 0.01, 'Debt schedule reconciliation'),
        ('Borrowings never negative (minimum forecast balance)', f'=MIN({rng_row(DT,"borr_close",F0,F1)})', 0, '>= 0 required', 'min'),
        ('Forecast cash >= minimum cash balance less tolerance (min of cash - minimum)', f'=MIN({rng_row(BSs,"cash",F0,F1)})-{N("min_cash")}', -0.01, '>= 0 required', 'min'),
        ('PP&E roll-forward closes (forecast, sum abs diff)', f'=SUMPRODUCT(ABS({rng_row(CX,"ppe_close",F0,F1)}-{rng_row(CX,"ppe_open",F0,F1)}-{rng_row(CX,"ppe_add",F0,F1)}-{rng_row(CX,"ppe_da",F0,F1)}))', 0.01, 'Capex & D&A schedule'),
        ('Equity roll-forward = BS equity attributable (forecast, sum abs diff)', f'=SUMPRODUCT(ABS({rng_row(DT,"eq_close",F0,F1)}-{rng_row(BSs,"eqp",F0,F1)}))', 0.01, 'Equity schedule'),
        ('Share count constant and consistent (IS vs Debt_Tax_Equity vs DCF)', f'=SUMPRODUCT(ABS({rng_row(IS,"shares",H0,F1)}-{dref("shares")}))', 0.0001, 'Share count consistency'),
        ('IS integrity: EBITDA = net sales - COGS - employee - other (forecast, sum abs diff)', f'=SUMPRODUCT(ABS({rng_row(IS,"ebitda",F0,F1)}-({rng_row(IS,"ns",F0,F1)}-{rng_row(IS,"cogs",F0,F1)}-{rng_row(IS,"emp",F0,F1)}-{rng_row(IS,"oth",F0,F1)})))', 0.01, 'Recompute'),
        ('IS integrity: PAT = PBT - tax (all years)', f'=SUMPRODUCT(ABS({rng_row(IS,"pat",H0,F1)}-({rng_row(IS,"pbt",H0,F1)}-{rng_row(IS,"tax",H0,F1)})))', 0.01, 'Recompute'),
        ('Revenue build net sales = income statement net sales (all years)', f'=SUMPRODUCT(ABS({rng_row(RC,"ns",H0,F1)}-{rng_row(IS,"ns",H0,F1)}))', 0.01, 'Assumptions linked to schedules'),
        ('Forecast gross margin = live driver (sum abs diff)', f'=SUMPRODUCT(ABS({rng_row(IS,"gm",F0,F1)}-{rng_row(DRV,"gm",F0,F1)}))', 0.000001, 'Assumptions linked to schedules'),
        ('Forecast receivable days = live driver (sum abs diff)', f'=SUMPRODUCT(ABS({rng_row(WC,"rec_days",F0,F1)}-{rng_row(DRV,"rec_days",F0,F1)}))', 0.0001, 'Assumptions linked to schedules'),
        ('Forecast D&A rate = live driver (sum abs diff)', f'=SUMPRODUCT(ABS({rng_row(CX,"da_rate",F0,F1)}-{rng_row(DRV,"da_rate",F0,F1)}))', 0.000001, 'Assumptions linked to schedules'),
        ('DCF FCFF = NOPAT + D&A - capex - increase in NWC (recomputed, sum abs diff)', f'=SUMPRODUCT(ABS(DCF!{dc(0)}{DCFR["fcff"]}:{dc(NF-1)}{DCFR["fcff"]}-((({rng_row(IS,"ebitda",F0,F1)}-{rng_row(IS,"da",F0,F1)})*(1-{rng_row(DRV,"tax",F0,F1)}))+{rng_row(IS,"da",F0,F1)}-{rng_row(CX,"capex",F0,F1)}+{rng_row(WC,"d_nwc",F0,F1)})))', 0.01, 'DCF integrity'),
        ('EV-to-equity bridge: equity (Mar-24) = EV + cash + bank + investments - debt - leases - NCI', f'={dref("eq_mar")}-({dref("ev")}+{R(BSs,"cash",H1)}+{R(BSs,"bank",H1)}+{R(HD,"bs_nc_inv",H1)}/100-{R(BSs,"borr",H1)}-{R(BSs,"lease",H1)}-{R(BSs,"nci",H1)})', 0.01, 'EV bridge'),
        ('DCF engine (zero shifts) = DCF fair value', f'={N("eng_base")}-{dref("fv")}', 0.01, 'Engine reconciles to DCF'),
        ('Scenario engine (live scenario) = DCF fair value', f'={N("scn_recon")}', 0.01, 'Scenario consistency'),
        ('Sensitivity grid 1 centre = DCF fair value', f'={N("sens_g1")}-{dref("fv")}', 0.01, 'Sensitivity integrity'),
        ('Sensitivity grid 2 centre = DCF fair value', f'={N("sens_g2")}-{dref("fv")}', 0.01, 'Sensitivity integrity'),
        ('Sensitivity grids 3-5 centre = DCF fair value (sum abs diff)', f'=ABS({N("sens_g3")}-{dref("fv")})+ABS({N("sens_g4")}-{dref("fv")})+ABS({N("sens_g5")}-{dref("fv")})', 0.01, 'Sensitivity integrity'),
        ('WACC exceeds terminal growth in every scenario (min spread)', f'={N("wacc")}-MAX({N("tg_bear")},{N("tg_base")},{N("tg_bull")})', 0.0, '> 0 required', 'min'),
        ('Terminal RONIC exceeds terminal growth (reinvestment rate < 100%)', f'=MIN({N("ronic_bear")}-{N("tg_bear")},{N("ronic_base")}-{N("tg_base")},{N("ronic_bull")}-{N("tg_bull")})', 0.0, '> 0 required', 'min'),
        ('Valuation weights sum to 100%', f'={N("w_sum")}-1', 0.000001, 'Valuation summary'),
        ('Scenario switch is 1, 2 or 3', f'=IF(OR({N("scen")}=1,{N("scen")}=2,{N("scen")}=3),0,1)', 0, 'Input validation'),
    ]
    # formula-error counts per sheet
    for sh, rngs in sheets_for_errors:
        ckl.append((f'No formula errors (#REF!, #DIV/0!, #VALUE! ...) on {sh}', '=' + '+'.join([f'SUMPRODUCT(--ISERROR({sh}!{x}))' for x in rngs]), 0, 'ISERROR count'))
    # hard-code checks on forecast columns
    for sh, k0, k1 in [(IS, 'gross', 'dps'), (BSs, 'ppe', 'ic'), (CFs, 'pbt', 'fcf_pat'), (WC, 'gross', 'rec_days_ns'), (CX, 'capex', 'fat'), (DT, 'borr_open', 'bvps'), (RC, 'vol_g', 'c_ebitda')]:
        rg = block(sh, k0, k1, F0, F1)
        ckl.append((f'No hard-coded numbers in forecast columns of {sh} (count of non-formula, non-blank cells)', f'=SUMPRODUCT((1-ISFORMULA({rg}))*(LEN({rg})>0))', 0, 'ISFORMULA (Excel 2013+)'))
    r = 8
    status_cells = []
    for n, item in enumerate(ckl):
        lab, fml, tol, how = item[:4]
        mode = item[4] if len(item) > 4 else 'abs'
        if 'CFI recomputed' in lab:
            fml = maxabs_diff(rng_row(HD, 'cf_cfi', H0, H1), f'{HD}!{col(H0)}{T[HD].rows["cf_cfi"]}:{col(H1)}{T[HD].rows["cf_cfi"]}')
            # compare computed CFI with printed values (hard-coded on this sheet would be wrong) -> use printed list
            vals = D.CF['cfi_rep']
            fml = '=' + '+'.join([f'ABS({HD}!{col(i)}{T[HD].rows["cf_cfi"]}-({vals[i]}))' for i in range(NH)])
            how = 'Hist_Data computed CFI vs printed totals (tolerance values typed here from S01-S05)'
        put(ws, f'B{r}', n + 1)
        put(ws, f'C{r}', lab, wrap=True)
        put(ws, f'D{r}', fml, fmt='#,##0.0000;(#,##0.0000);"0"')
        put(ws, f'E{r}', tol, fmt='0.0000')
        if mode == 'min':
            st = f'=IF(D{r}>=E{r},"PASS","FAIL")' if tol != 0.0 or '>= 0' in how else f'=IF(D{r}>E{r},"PASS","FAIL")'
            if '> 0 required' in how:
                st = f'=IF(D{r}>E{r},"PASS","FAIL")'
        else:
            st = f'=IF(ABS(D{r})<=E{r},"PASS","FAIL")'
        put(ws, f'F{r}', st, bold=True)
        put(ws, f'G{r}', how, italic=True, color='595959', size=8)
        status_cells.append(f'F{r}')
        r += 1
    r += 1
    put(ws, f'C{r}', 'Checks requiring external audit (cannot be computed by a worksheet formula)', bold=True, color=NAVY)
    r += 1
    for t, res in [('Circular references: none by design (interest/treasury income on opening balances). Verified by the build audit script and by Excel opening without a circularity warning.', 'See Model Audit Report'),
                   ('External links / broken links: workbook contains no external workbook links (verified by audit script).', 'See Model Audit Report')]:
        put(ws, f'C{r}', t, wrap=True)
        put(ws, f'D{r}', res, italic=True)
        ws.row_dimensions[r].height = 30
        r += 1
    put(ws, f'C5', 'MASTER CHECK', bold=True, color=NAVY, size=11)
    put(ws, 'D5', f'=IF(COUNTIF(F8:F{8+len(ckl)-1},"PASS")={len(ckl)},"ALL PASS","FAIL - "&({len(ckl)}-COUNTIF(F8:F{8+len(ckl)-1},"PASS"))&" check(s)")', bold=True, size=11)
    put(ws, 'E5', f'=COUNTIF(F8:F{8+len(ckl)-1},"PASS")&" / {len(ckl)} pass"', italic=True)
    NM['master'] = ('Checks', '$D$5')
    ws.freeze_panes = 'C8'
    return ws, len(ckl)


# ============================================================================= COVER
SHEET_GUIDE = [
    ('Summary', 'Investment and valuation summary: rating, PT, football field, key financials, thesis and risks'),
    ('Drivers', 'Scenario switch and every forecast driver (bear/base/bull), valuation inputs'),
    ('Assumptions_Research', 'Assumption register: history, guidance, evidence, sources, judgement'),
    ('IS', 'Income statement FY19A-FY34E'),
    ('BS', 'Balance sheet FY19A-FY34E'),
    ('CF', 'Cash flow statement FY19A-FY34E'),
    ('Rev_Cost', 'Revenue build (volume x realisation) and cost structure'),
    ('WC', 'Working capital schedule and efficiency ratios'),
    ('Capex_DA', 'Capex, PP&E roll-forward and depreciation'),
    ('Debt_Tax_Equity', 'Debt/revolver, interest, treasury income, tax, share count, dividends, equity'),
    ('WACC', 'Cost of capital incl. beta regression on 60 monthly returns'),
    ('DCF', 'FCFF DCF, terminal value, EV-equity bridge, reverse DCF'),
    ('Comps', 'Trading comparables (Indian alcobev peers; global brewers for reference)'),
    ('Sensitivity', 'Seven sensitivity grids (WACC/g, RONIC, growth/margin, volume/price, capex, exit multiple, multiples)'),
    ('Scenarios', 'Bear/base/bull narratives, drivers and outputs'),
    ('Engine', 'Calculation engine behind sensitivity grids 3-5 and scenarios'),
    ('Hist_Analysis', 'Ratio analysis, industry data and charts'),
    ('Hist_Data', 'Reported consolidated financial statements FY19-FY24 (Rs lakh) and latest quarters'),
    ('Sources', 'Source database and treatment of conflicting evidence'),
    ('Checks', 'Integrity checks (PASS/FAIL)'),
]


def build_cover(wb, nchecks):
    ws = wb.create_sheet('Cover', 0)
    CUR[0] = 'Cover'
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = NAVY
    for k, w in {'A': 2, 'B': 28, 'C': 18, 'D': 18, 'E': 18, 'F': 70}.items():
        ws.column_dimensions[k].width = w
    for rr in range(1, 5):
        for c in 'ABCDEF':
            ws[f'{c}{rr}'].fill = PatternFill('solid', fgColor=NAVY)
    put(ws, 'B2', 'United Breweries Ltd (NSE: UBL | BSE: 532478)', bold=True, color=WHITE, size=16, fill=NAVY)
    put(ws, 'B3', 'Equity research model - India Consumer / Alcoholic Beverages', color=WHITE, size=11, fill=NAVY)
    put(ws, 'B6', 'Information cutoff', bold=True); put(ws, 'C6', f'={N("val_date")}', fmt='dd-mmm-yyyy')
    put(ws, 'B7', 'Rating (rule-based)', bold=True); put(ws, 'C7', f'={N("rating")}', bold=True)
    put(ws, 'B8', '12-month price target (Rs)', bold=True); put(ws, 'C8', f'={N("pt_round")}', fmt=NUM)
    put(ws, 'B9', 'Price at cutoff (Rs)', bold=True); put(ws, 'C9', f'={N("cmp")}', fmt=NUM2)
    put(ws, 'B10', 'Upside / (downside)', bold=True); put(ws, 'C10', f'={N("upside")}', fmt=PCT)
    put(ws, 'B11', 'Active scenario', bold=True); put(ws, 'C11', f'={N("scen_name")}')
    put(ws, 'B12', 'Model checks', bold=True); put(ws, 'C12', f'={N("master")}', bold=True)
    put(ws, 'B14', 'Model navigation', bold=True, color=NAVY, size=11)
    for k, (sh, desc) in enumerate(SHEET_GUIDE):
        rr = 15 + k
        c = put(ws, f'B{rr}', sh, color='0563C1')
        c.hyperlink = f'#\'{sh}\'!A1'
        c.font = f(color='0563C1', underline='single')
        put(ws, f'C{rr}', desc)
        ws.merge_cells(f'C{rr}:F{rr}')
    r = 16 + len(SHEET_GUIDE)
    put(ws, f'B{r}', 'Formatting conventions', bold=True, color=NAVY, size=11)
    leg = [('1,234', C_INPUT, 'Hard-coded input (reported data, market data, analyst assumption)'),
           ('1,234', C_CALC, 'Formula calculated within the same sheet'),
           ('1,234', C_LINK, 'Formula linking to another sheet'),
           ('www...', '0563C1', 'Hyperlink to an external source (Sources sheet)')]
    for k, (t, colr, d) in enumerate(leg):
        put(ws, f'B{r+1+k}', t, color=colr, bold=True)
        put(ws, f'C{r+1+k}', d)
    r += 6
    put(ws, f'B{r}', 'FYxxA = reported (consolidated); FYxxE = estimate. Fiscal year ends 31 March. Rs crore unless stated (Hist_Data in Rs lakh as reported; 1 crore = 100 lakh). Negative numbers in parentheses; zero shown as a dash.', wrap=True)
    ws.merge_cells(f'B{r}:F{r}'); ws.row_dimensions[r].height = 30
    r += 1
    put(ws, f'B{r}', 'Shaded yellow cells on Drivers are the key scenario inputs. Change Drivers!E5 (1/2/3) to switch scenario; every sheet updates.', wrap=True)
    ws.merge_cells(f'B{r}:F{r}')
    r += 2
    put(ws, f'B{r}', 'Disclaimer: academic reconstruction of a student equity research project. Styled on institutional sell-side conventions; not affiliated with, endorsed by, or using proprietary material of Morgan Stanley or any bank. Not investment advice. All evidence pre-dates 30-Sep-2024; later events are deliberately excluded.', italic=True, color='595959', wrap=True)
    ws.merge_cells(f'B{r}:F{r}'); ws.row_dimensions[r].height = 42
    return ws


# ============================================================================= MAIN
def main():
    wb = Workbook()
    wb.remove(wb.active)
    build_specs()
    build_drivers(wb)
    build_wacc(wb)
    order = [IS, BSs, CFs, RC, WC, CX, DT]
    for name in order:
        TS.registry[name].render(wb)
    build_dcf(wb)
    sens, eng, SC, GL, rel_row = build_sens_engine(wb)
    TS.registry[HD].render(wb)
    quarterly_block(wb[HD])
    build_comps(wb)
    build_rel_sens(sens, rel_row)
    build_scenarios(wb, SC)
    TS.registry[HA].render(wb)
    hist_analysis_extras(wb[HA])
    build_sources(wb)
    build_assumptions(wb)
    build_summary(wb, SC, GL)
    err = [(n, ['B5:Z400']) for n in ['Summary', 'Drivers', 'IS', 'BS', 'CF', 'Rev_Cost', 'WC', 'Capex_DA', 'Debt_Tax_Equity', 'WACC', 'DCF', 'Comps', 'Sensitivity', 'Scenarios', 'Hist_Analysis', 'Hist_Data', 'Assumptions_Research']]
    err.append(('Engine', ['B5:P1000']))
    _, nchk = build_checks(wb, err)
    build_cover(wb, nchk)
    # sheet order
    desired = ['Cover', 'Summary', 'Drivers', 'Assumptions_Research', 'IS', 'BS', 'CF', 'Rev_Cost', 'WC', 'Capex_DA', 'Debt_Tax_Equity', 'WACC', 'DCF', 'Comps',
               'Sensitivity', 'Scenarios', 'Engine', 'Hist_Analysis', 'Hist_Data', 'Sources', 'Checks']
    wb._sheets = [wb[n] for n in desired]
    for ws in wb.worksheets:
        ws.sheet_view.zoomScale = 85
        ws.page_setup.orientation = 'landscape'
        ws.page_setup.fitToWidth = 1
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    wb.calculation.fullCalcOnLoad = True
    wb.save(OUT)
    print('saved', OUT)


if __name__ == '__main__':
    main()
