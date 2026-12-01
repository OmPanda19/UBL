"""Recalculate the model with pycel and print key outputs + all checks."""
import sys, time
import openpyxl
from pycel import ExcelCompiler

FN = sys.argv[1] if len(sys.argv) > 1 else 'UBL_Equity_Research_Model_Sep2024.xlsx'
t = time.time()
xl = ExcelCompiler(filename=FN, plugins=['pycel_plugins'])
wb = openpyxl.load_workbook(FN)


def ev(addr):
    try:
        return xl.evaluate(addr)
    except Exception as e:
        return f'ERR {type(e).__name__}: {str(e)[:120]}'


ws = wb['Checks']
fails = 0
for r in range(8, ws.max_row + 1):
    lab = ws[f'C{r}'].value
    if lab and ws[f'F{r}'].value:
        d = ev(f'Checks!D{r}'); s = ev(f'Checks!F{r}')
        if s != 'PASS':
            fails += 1
        print(f'{r:3d} {s!s:5} {d!s:>22}  {lab[:95]}')
print('MASTER', ev('Checks!D5'), '| fails', fails)
print('elapsed', round(time.time() - t, 1))
