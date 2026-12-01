"""Independent structural audit of the rebuilt workbook (no reliance on the model's own checks).

1. Formula inventory and input inventory by sheet.
2. Hard-coded numbers inside forecast/calculation areas.
3. External links and references to missing sheets.
4. Circular references (dependency graph + cycle search).
5. Font-colour convention (inputs blue, same-sheet formulas black, cross-sheet formulas green).
6. Scenario switching: recalculate bear/base/bull with pycel and confirm all checks pass.
"""
import re, sys, json
from collections import defaultdict
import openpyxl
from openpyxl.utils import range_boundaries, get_column_letter

FN = sys.argv[1] if len(sys.argv) > 1 else 'UBL_Equity_Research_Model_Sep2024.xlsx'
wb = openpyxl.load_workbook(FN)
report = {}

# ---------------------------------------------------------------- 1 inventory
inv = {}
for ws in wb.worksheets:
    nf = ni = nt = 0
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if isinstance(v, str) and v.startswith('='):
                nf += 1
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                ni += 1
            elif v is not None:
                nt += 1
    inv[ws.title] = dict(formulas=nf, numeric_inputs=ni, text=nt)
report['inventory'] = inv

# ---------------------------------------------------------------- 2 hard-codes in calc areas
CALC_SHEETS = {'IS': 'K:T', 'BS': 'K:T', 'CF': 'K:T', 'WC': 'K:T', 'Capex_DA': 'K:T', 'Debt_Tax_Equity': 'K:T', 'Rev_Cost': 'K:T', 'Hist_Analysis': 'E:T',
               'DCF': 'E:N', 'Summary': 'C:J', 'Scenarios': 'C:E'}
hard = []
for sh, cols in CALC_SHEETS.items():
    ws = wb[sh]
    c0, c1 = [openpyxl.utils.column_index_from_string(x) for x in cols.split(':')]
    for row in ws.iter_rows(min_row=6, min_col=c0, max_col=c1):
        for c in row:
            v = c.value
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                hard.append(f'{sh}!{c.coordinate}={v}')
report['hardcodes_in_calc_areas'] = hard

# ---------------------------------------------------------------- 3 links
names = set(wb.sheetnames)
ext, missing = [], []
ref_sheet = re.compile(r"(?:'([^']+)'|([A-Za-z_][A-Za-z0-9_]*))!")
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if isinstance(v, str) and v.startswith('='):
                if '[' in v and ']' in v:
                    ext.append(f'{ws.title}!{c.coordinate}')
                for m in ref_sheet.finditer(v):
                    s = m.group(1) or m.group(2)
                    if s not in names:
                        missing.append(f'{ws.title}!{c.coordinate}->{s}')
report['external_links'] = ext
report['missing_sheet_refs'] = missing

# ---------------------------------------------------------------- 4 circularity
tok = re.compile(r"(?:(?:'([^']+)'|([A-Za-z_][A-Za-z0-9_]*))!)?(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)")
graph = defaultdict(set)
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if not (isinstance(v, str) and v.startswith('=')):
                continue
            body = re.sub(r'"[^"]*"', '', v)
            node = (ws.title, c.coordinate)
            for m in tok.finditer(body):
                s = m.group(1) or m.group(2) or ws.title
                rg = m.group(3).replace('$', '')
                if ':' in rg:
                    a, b, cc, d = range_boundaries(rg)
                    if (cc - a + 1) * (d - b + 1) > 5000:
                        continue
                    for rr in range(b, d + 1):
                        for k in range(a, cc + 1):
                            graph[node].add((s, f'{get_column_letter(k)}{rr}'))
                else:
                    graph[node].add((s, rg))
# iterative DFS cycle detection
sys.setrecursionlimit(100000)
WHITE, GREY, BLACK = 0, 1, 2
color = defaultdict(int)
cycles = []
for start in list(graph):
    if color[start]:
        continue
    stack = [(start, iter(graph[start]))]
    color[start] = GREY
    path = [start]
    while stack:
        node, it = stack[-1]
        nxt = next(it, None)
        if nxt is None:
            color[node] = BLACK
            stack.pop(); path.pop()
            continue
        if color[nxt] == GREY:
            cycles.append(path[path.index(nxt):] + [nxt])
            if len(cycles) > 5:
                break
        elif color[nxt] == WHITE:
            color[nxt] = GREY
            stack.append((nxt, iter(graph.get(nxt, ()))))
            path.append(nxt)
    if len(cycles) > 5:
        break
report['dependency_nodes'] = len(graph)
report['circular_references'] = [' -> '.join(f'{a}!{b}' for a, b in cyc) for cyc in cycles]

# ---------------------------------------------------------------- 5 colour convention
bad = []
for ws in wb.worksheets:
    if ws.title in ('Cover', 'Sources'):
        continue
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            col = (c.font.color.rgb if c.font and c.font.color and c.font.color.type == 'rgb' else None) or ''
            col = col[-6:]
            if isinstance(v, str) and v.startswith('='):
                want = '008000' if '!' in v else '000000'
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                want = '0000FF'
            else:
                continue
            if col.upper() != want and not (want == '000000' and col in ('', 'FFFFFF')):
                bad.append(f'{ws.title}!{c.coordinate} {col} want {want}')
report['colour_convention_exceptions'] = bad[:50]
report['colour_convention_exception_count'] = len(bad)

# ---------------------------------------------------------------- 6 scenario recalculation
try:
    from pycel import ExcelCompiler
    xl = ExcelCompiler(filename=FN, plugins=['pycel_plugins'])
    out = {}
    wsck = wb['Checks']
    status_rows = [r for r in range(8, wsck.max_row + 1) if isinstance(wsck[f'F{r}'].value, str) and wsck[f'F{r}'].value.startswith('=')]
    dcf = wb['DCF']
    fv_row = next(r for r in range(1, dcf.max_row + 1) if dcf[f'B{r}'].value == 'DCF fair value per share (Rs)')
    for r in status_rows:
        xl.evaluate(f'Checks!F{r}')
    xl.evaluate('Drivers!E5'); xl.evaluate('Summary!C8'); xl.evaluate('Summary!C7')
    for sc in (1, 2, 3):
        xl.set_value('Drivers!E5', sc)
        st = [xl.evaluate(f'Checks!F{r}') for r in status_rows]
        out[sc] = dict(master=xl.evaluate('Checks!D5'), fails=[r for r, s in zip(status_rows, st) if s != 'PASS'],
                       dcf_fv=round(float(xl.evaluate(f'DCF!E{fv_row}')), 1),
                       pt=xl.evaluate('Summary!C8'), rating=xl.evaluate('Summary!C7'))
    xl.set_value('Drivers!E5', 2)
    report['scenario_recalc'] = out
except Exception as e:
    report['scenario_recalc'] = f'error: {e}'

print(json.dumps(report, indent=1, default=str))
