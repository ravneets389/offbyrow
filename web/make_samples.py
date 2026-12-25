"""Builds web/samples.js: invented workbooks, recalculated by LibreOffice so the saved values are independent of our engine."""
import json, subprocess, sys, tempfile, pathlib
from openpyxl import Workbook, load_workbook
INR = '[>=10000000]"₹"##\\,##\\,##\\,##0;[>=100000]"₹"##\\,##\\,##0;"₹"##,##0'

def put(ws, rows, top=1, fmt=None):
    for r, row in enumerate(rows, top):
        for c, v in enumerate(row, 1):
            if v is None: continue
            cell = ws.cell(r, c, v)
            if fmt and c in fmt and (isinstance(v, (int, float)) or str(v).startswith('=')): cell.number_format = fmt[c]

def camp():
    wb = Workbook(); b = wb.active; b.title = 'Costs'
    items = [('Doctors, day fee', 6, 3500), ('Nurses, day fee', 10, 1400), ('Blood sugar test kits', 450, 38), ('Reading glasses', 220, 95),
             ('Medicines, basic pack', 450, 62), ('Tent and chairs', 2, 14500), ('Printing and banners', 1, 8600), ('Lunch, volunteers', 45, 120), ('Ambulance on standby', 2, 9500)]
    put(b, [['Village health camp, two days'], [], ['Item', 'Quantity', 'Rate', 'Cost']])
    put(b, [[n, q, p, f'=B{i}*C{i}'] for i, (n, q, p) in enumerate(items, 4)], 4, {3: INR, 4: INR})
    b['D8'] = 2790; b['D8'].number_format = INR            # typed over: a dropped digit, should be 27,900
    put(b, [['Total cost', None, None, '=SUM(D4:D11)']], 13, {4: INR})   # leaves out the ambulance in row 12
    d = wb.create_sheet('Donations')
    put(d, [['Donor', 'Pledged', 'Received'], ['Rotary group', 60000, 60000], ['Local pharmacy', 25000, 25000], ['Alumni batch', 40000, 32000], ['Temple and gurdwara trust', 30000, 30000], ['Online, small gifts', 15000, '11500'], ['Total', '=SUM(B2:B6)', '=SUM(C2:C6)']], 1, {2: INR, 3: INR})
    s = wb.create_sheet('Summary')
    put(s, [['Summary', 'Amount'], ['Money received', '=Donations!C7'], ['Total cost', '=Costs!D13'], ['Left over (or short)', '=B2-B3']], 1, {2: INR})
    return wb

def salary():
    wb = Workbook(); w = wb.active; w.title = 'March'
    put(w, [['Salaries, March'], ['Housing allowance', 0.4], ['Provident fund', 0.12], [], ['Name', 'Basic', 'Housing', 'Gross', 'Provident fund', 'Net pay']])
    w['B2'].number_format = w['B3'].number_format = '0%'
    staff = [('Asha', 42000), ('Bilal', 38000), ('Charan', 31000), ('Deepa', 55000), ('Elias', 29000), ('Farida', 47000), ('Gurpreet', 36000), ('Hema', 33500)]
    for i, (n, p) in enumerate(staff, 6):
        put(w, [[n, p, f'=B{i}*$B$2', f'=B{i}+C{i}', f'=B{i}*$B$3', f'=D{i}-E{i}']], i, {k: INR for k in range(2, 7)})
    w['F10'] = '=D10+E10'                                  # adds the deduction instead of taking it off
    put(w, [['Total'] + [f'=SUM({c}6:{c}13)' for c in 'BCDEF']], 14, {k: INR for k in range(2, 7)})
    return wb

def shop():
    wb = Workbook(); w = wb.active; w.title = 'Sales'
    put(w, [['Corner shop sales'], [], ['Month', 'Groceries', 'Snacks', 'Dairy', 'Total', 'Change']])
    data = [(182000, 41000, 63500), (176500, 43800, 61200), (191200, 45100, 66900), (188300, 47600, 68400), (203900, 49900, 71800), (211400, 52300, 70600)]
    for i, (m, row) in enumerate(zip(['January', 'February', 'March', 'April', 'May', 'June'], data), 4):
        put(w, [[m, *row, f'=SUM(B{i}:D{i})', f'=E{i}/E{i-1}-1' if i > 4 else None]], i, {2: INR, 3: INR, 4: INR, 5: INR, 6: '0.0%'})
    put(w, [['Total'] + [f'=SUM({c}4:{c}9)' for c in 'BCDE']], 10, {k: INR for k in range(2, 6)})
    return wb

def lastrow():
    wb = Workbook(); w = wb.active; w.title = 'Costs'
    rows = [('Hall hire', 18000), ('Food', 26500), ('Sound system', 9000), ('Decoration', 7400), ('Printing', 3200), ('Photographer', 12000)]
    put(w, [['Item', 'Cost'], *rows], 1, {2: '#,##0'}); put(w, [['Total', '=SUM(B2:B6)']], 8, {2: '#,##0'})
    return wb

def astext():
    wb = Workbook(); w = wb.active; w.title = 'Sales'
    put(w, [['Day', 'Sales'], ['Monday', 1240], ['Tuesday', 980], ['Wednesday', '1375'], ['Thursday', 1110], ['Friday', 1690], ['Saturday', 2205], ['Total', '=SUM(B2:B7)']], 1, {2: '#,##0'})
    return wb

def copied():
    wb = Workbook(); w = wb.active; w.title = 'Prices'
    put(w, [['Tax rate', 0.18], [], ['Product', 'Price', 'Tax']]); w['B1'].number_format = '0%'
    for i, (n, p) in enumerate([('Lamp', 1200), ('Chair', 3400), ('Desk', 8900), ('Shelf', 2600), ('Rug', 4100)], 4):
        put(w, [[n, p, f'=B{i}*B{i-3}']], i, {2: '#,##0', 3: '#,##0'})
    put(w, [['Total', '=SUM(B4:B8)', '=SUM(C4:C8)']], 9, {2: '#,##0', 3: '#,##0'})
    return wb

def subtotal():
    wb = Workbook(); w = wb.active; w.title = 'Budget'
    put(w, [['Item', 'Amount'], ['Rent', 40000], ['Electricity', 6500], ['Internet', 1500], ['Office subtotal', '=SUM(B2:B4)'], ['Laptops', 90000], ['Phones', 24000], ['Equipment subtotal', '=SUM(B6:B7)'], ['Grand total', '=SUM(B2:B8)']], 1, {2: '#,##0'})
    return wb

out = {}
with tempfile.TemporaryDirectory() as t:
    t = pathlib.Path(t); (t / 'o').mkdir()
    for name, fn in dict(camp=camp, salary=salary, shop=shop, lastrow=lastrow, astext=astext, copied=copied, subtotal=subtotal).items(): fn().save(t / f'{name}.xlsx')
    subprocess.run(['soffice', '--headless', '--convert-to', 'xlsx', '--outdir', str(t / 'o'), *map(str, t.glob('*.xlsx'))], check=True, capture_output=True)
    for name in ('camp', 'salary', 'shop', 'lastrow', 'astext', 'copied', 'subtotal'):
        src, val = load_workbook(t / f'{name}.xlsx'), load_workbook(t / 'o' / f'{name}.xlsx', data_only=True)
        out[name] = [{'name': ws.title, 'cells': {c.coordinate: [val[ws.title][c.coordinate].value, c.value[1:] if isinstance(c.value, str) and c.value.startswith('=') else None, c.number_format]
                      for row in ws.iter_rows() for c in row if c.value is not None}} for ws in src]
        if len(sys.argv) > 1: src.save(pathlib.Path(sys.argv[1]) / f'{name}.xlsx')
pathlib.Path(__file__).with_name('samples.js').write_text('// Generated by make_samples.py. Invented data.\nexport const SAMPLES = ' + json.dumps(out, ensure_ascii=False) + ';\n')
print({k: [len(s['cells']) for s in v] for k, v in out.items()}, out['camp'][2])
