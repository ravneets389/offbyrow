"""Independent check of table references and hidden rows: writes engine_tables.xlsx, recalculates it with LibreOffice, saves engine_tables.json.

    python3 test/fixtures/engine_tables.py            (needs openpyxl and soffice)
"""
import json, os, subprocess, tempfile
import openpyxl
from openpyxl.worksheet.table import Table
from openpyxl.worksheet.filters import AutoFilter, CustomFilter, CustomFilters, FilterColumn, Filters

HERE = os.path.dirname(os.path.abspath(__file__))
HEAD = ['Item', 'Qty', 'Unit price', "It's [x] #1", 'Amount']
ROWS = [['a', 2, 10, 1, None], ['b', 3, 20, 2, None], ['a', 5, 30, 3, None], ['c', 7, 40, 4, None], ['b', 11, 50, 5, None]]
X = "It''s '[x'] '#1"

REFS = ['SUM(Sales[Qty])', 'SUM(Sales[Amount])', 'SUM(sales[QTY])', 'SUM(Sales[[Qty]:[Unit price]])', f'SUM(Sales[{X}])', f'SUM(Sales[[Qty]:[{X}]])', 'ROWS(Sales)', 'COLUMNS(Sales[#All])', 'ROWS(Sales[#All])',
        'COUNTA(Sales[#Headers])', 'Sales[[#Headers],[Qty]]', 'SUM(Sales[#Totals])', 'Sales[[#Totals],[Qty]]', 'ROWS(Sales[#Data])', 'SUM(Sales[[#Data],[Qty]])', 'ROWS(Sales[[#Headers],[#Data],[Qty]])', 'SUM(Sales[[#Data],[#Totals],[Qty]])',
        'SUM(Sales[[#All],[Qty]:[Unit price]])', 'SUMIF(Sales[Item],"a",Sales[Amount])', 'VLOOKUP("c",Sales,2,FALSE)', 'INDEX(Sales[Qty],3)', 'SUMPRODUCT(Sales[Qty],Sales[Unit price])', 'MAX(Sales[Qty])-MIN(Sales[Qty])',
        'COUNTIF(Sales[Item],"b")', 'SUM(Sales[Qty],Plain[v])', 'SUM(Plain[])', 'SUM(Plain[#All])']
SUBS = [f'SUBTOTAL({n},{{}})' for n in (1, 2, 3, 4, 9, 101, 102, 103, 104, 109)] + [f'AGGREGATE(9,{o},{{}})' for o in (1, 3, 5, 7)] + ['SUM({})', 'SUBTOTAL(9,{})*2']

def build(path):
    wb = openpyxl.Workbook(); s = wb.active; s.title = 'Sales data'
    s['A1'] = 'title'
    for j, h in enumerate(HEAD): s.cell(3, 2 + j, h)
    for i, r in enumerate(ROWS):
        for j, v in enumerate(r): s.cell(4 + i, 2 + j, v)
        s.cell(4 + i, 6, '=Sales[[#This Row],[Qty]]*Sales[[#This Row],[Unit price]]')
    s['B9'] = 'Total'; s['C9'] = '=SUBTOTAL(109,Sales[Qty])'
    t = Table(displayName='Sales', ref='B3:F9', totalsRowCount=1); t._initialise_columns()
    for c, h in zip(t.tableColumns, HEAD): c.name = h
    t.autoFilter = AutoFilter(ref='B3:F8'); s.add_table(t)
    s['H3'] = 'v'; s['H4'] = 100; s['H5'] = 200; s.add_table(Table(displayName='Plain', ref='H3:H5'))
    out = wb.create_sheet('Out')
    for i, f in enumerate(REFS, 1): out.cell(i, 1, '=' + f)

    def rows(name, hidden, flt=None, start=1):
        w = wb.create_sheet(name); w['A1'] = 'k'; w['B1'] = 'n'
        for r in range(2, 10): w.cell(r, 1, 'xyz'[r % 3]); w.cell(r, 2, r * r)
        if flt: w.auto_filter.ref = 'A1:B9'; w.auto_filter.filterColumn.append(flt)
        for r in hidden: w.row_dimensions[r].hidden = True
        for i, f in enumerate(SUBS): w.cell(12 + i, 4, '=' + f.format('B2:B9').replace('AGGREGATE', '_xlfn.AGGREGATE'))
    rows('manual', [3, 6])
    rows('values', [r for r in range(2, 10) if 'xyz'[r % 3] != 'x'], FilterColumn(colId=0, filters=Filters(filter=['x'])))
    rows('custom', [r for r in range(2, 10) if not r * r > 30], FilterColumn(colId=1, customFilters=CustomFilters(customFilter=[CustomFilter(operator='greaterThan', val='30')])))
    wb.save(path)

def main():
    src = os.path.join(HERE, 'engine_tables.xlsx'); build(src)
    with tempfile.TemporaryDirectory() as t:
        subprocess.run(['timeout', '100', 'soffice', f'-env:UserInstallation=file://{t}/profile', '--headless', '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', t, src], check=True, capture_output=True)
        f, v = openpyxl.load_workbook(src), openpyxl.load_workbook(os.path.join(t, 'engine_tables.xlsx'), data_only=True)
        out = {f'{s.title}!{c.coordinate}': [c.value, v[s.title][c.coordinate].value] for s in f for row in s for c in row if isinstance(c.value, str) and c.value.startswith('=')}
    with open(os.path.join(HERE, 'engine_tables.json'), 'w') as h: h.write('{\n' + ',\n'.join(f'{json.dumps(k)}: {json.dumps(x)}' for k, x in out.items()) + '\n}\n')
    print(len(out), 'cases')

if __name__ == '__main__': main()
