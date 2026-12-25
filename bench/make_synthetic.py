"""Synthetic benchmark: realistic workbooks that are correct, and copies with exactly one injected fault.

    python3 -I bench/make_synthetic.py [--seed 7] [--per-type 45] [--out bench/out/synthetic]

Every formula comes from this file, so the truth is known by construction. LibreOffice recalculates every file, both to store
values and to check that each injected fault really changes a number. Output: *.xlsx and truth.json. See bench/README.md.
"""
import argparse, glob, json, os, random, re, shutil, subprocess, sys, tempfile
from datetime import date, timedelta
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import column_index_from_string as cn, get_column_letter as L

INR = '[>=10000000]"₹"##\\,##\\,##\\,##0;[>=100000]"₹"##\\,##\\,##0;"₹"##,##0'
INR2 = '[>=10000000]##\\,##\\,##\\,##0.00;[>=100000]##\\,##\\,##0.00;##,##0.00'
USD, EUR, N0, N2, PCT, PCT1, DATE = '"$"#,##0.00', '#,##0.00 "€"', '#,##0', '#,##0.00', '0%', '0.0%', 'dd-mmm-yyyy'
MONTHS = 'Apr May Jun Jul Aug Sep Oct Nov Dec Jan Feb Mar'.split()
NAMES = ('Asha Verma,Imran Khan,Gurpreet Kaur,Daniel Okafor,Meena Iyer,Ravi Shetty,Lucía Romero,Harjit Singh,Fatima Noor,John Mathew,'
         'Priya Das,Tom Becker,Sunita Rao,Karan Gill,Grace Mwangi,Anil Joshi,Nadia Haddad,Vikram Sethi,Leela Nair,Omar Farouk,'
         'Pooja Bhatt,Chen Wei,Balwinder Kaur,Rohit Kulkarni,Maria Silva,Zoya Ali,Peter Novak,Deepa Menon,Arjun Reddy,Ines Costa').split(',')


def A(r, c, ar=False, ac=False):
    return f"{'$' if ac else ''}{L(c)}{'$' if ar else ''}{r}"


class Book:
    def __init__(self, v, rng):
        self.wb, self.v, self.rng, self.keys, self.grands = Workbook(), v, rng, [], []
        self.wb.remove(self.wb.active)

    def sheet(self, name):
        return self.wb.create_sheet(name)

    def put(self, ws, r, c, val, fmt=None, bold=False, note=None, fill=None):
        x = ws.cell(r, c, val)
        if fmt: x.number_format = fmt
        if bold: x.font = Font(bold=True)
        if fill: x.fill = PatternFill('solid', fgColor=fill)
        if note: x.comment = Comment(note, 'Accounts')
        return x

    def row(self, ws, r, c, vals, fmt=None, bold=False, fill=None):
        for i, val in enumerate(vals):
            if val is not None: self.put(ws, r, c + i, val, fmt, bold, fill=fill)

    def head(self, ws, r, c, vals):
        self.row(ws, r, c, vals, bold=True, fill='DDE6F0')
        for i in range(len(vals)): ws.column_dimensions[L(c + i)].width = 26 if i == 0 else 13

    def title(self, ws, r, c, text, width=5):
        self.put(ws, r, c, text, bold=True).font = Font(bold=True, size=14)
        if width > 1: ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c + width - 1)

    def key(self, ws, r, c):
        self.keys.append(f'{ws.title}!{A(r, c)}')

    def grand(self, ws, r, c, wrong):
        """The cell holds a correct grand total; `wrong` is the same total with subtotals counted twice."""
        self.grands.append((ws.title, A(r, c), wrong))


# ---------------------------------------------------------------- families. b.v in 0..3 picks size, layout and currency.

def household_budget(b):
    v, R = b.v, b.rng
    ws = b.sheet(['Budget', 'Home 2025-26', 'Sheet1', 'Family budget'][v])
    n = [6, 12, 12, 9][v]; r0, c0 = [(3, 1), (5, 2), (4, 1), (9, 1)][v]; f = [INR, USD, INR, EUR][v]
    b.title(ws, 1, c0, 'Household budget')
    tot, avg, last, chg = c0 + n + 1, c0 + n + 2, c0 + n + 4, c0 + n + 5          # one empty column before "Last year"
    b.head(ws, r0, c0, ['Item'] + MONTHS[:n] + ['Total', 'Monthly avg', None, 'Last year', 'Change'])
    secs = [('Income', ['Salary', 'Rent received', 'Freelance work', 'Interest'], 60000), ('Housing', ['Home loan EMI', 'Maintenance', 'Electricity', 'Water', 'Internet'], 9000),
            ('Food', ['Groceries', 'Milk', 'Vegetables', 'Eating out'], 5000), ('Transport', ['Fuel', 'Metro card', 'Service', 'Insurance'], 3000),
            ('Other', ['School fees', 'Doctor', 'Gifts', 'Clothes', 'Laptop repair (one-off)'], 4000)][:[4, 5, 5, 4][v]]
    r, subs = r0 + 1, []
    for name, items, scale in secs:
        b.put(ws, r, c0, name, bold=True); r += 1; first = r
        for it in items:
            b.put(ws, r, c0, it)
            fixed = it in ('Salary', 'Home loan EMI', 'Internet', 'Rent received'); base = round(scale * R.uniform(.3, 1.6), -1)
            for m in range(n):
                if 'one-off' in it and m != 3: continue
                b.put(ws, r, c0 + 1 + m, base if fixed else round(base * R.uniform(.7, 1.3)), f)
            b.put(ws, r, tot, f'=SUM({A(r, c0 + 1)}:{A(r, c0 + n)})', f)
            b.put(ws, r, avg, f'={A(r, tot)}/{n}', f)
            b.put(ws, r, last, round(base * n * R.uniform(.8, 1.1)), f)
            b.put(ws, r, chg, f'={A(r, tot)}/{A(r, last)}-1', PCT1); r += 1
        b.put(ws, r, c0, f'Total {name.lower()}', bold=True)
        for c in list(range(c0 + 1, avg + 1)) + [last]: b.put(ws, r, c, f'=SUM({A(first, c)}:{A(r - 1, c)})', f, True)
        b.put(ws, r, chg, f'={A(r, tot)}/{A(r, last)}-1', PCT1)
        subs.append((first, r)); r += 2
    b.put(ws, r, c0, 'Total spending', bold=True)
    for c in range(c0 + 1, tot + 1):
        b.put(ws, r, c, '=' + '+'.join(A(s, c) for _, s in subs[1:]), f, True)
        b.grand(ws, r, c, f'=SUM({A(subs[1][0], c)}:{A(subs[-1][1], c)})')
    sp = r; b.put(ws, r + 1, c0, 'Left over', bold=True); b.put(ws, r + 2, c0, 'Savings balance')
    for c in range(c0 + 1, tot + 1): b.put(ws, r + 1, c, f'={A(subs[0][1], c)}-{A(sp, c)}', f, True)
    b.put(ws, r + 3, c0, 'Opening savings (from bank statement)'); b.put(ws, r + 3, c0 + 1, R.randrange(20000, 90000, 500), f)
    b.put(ws, r + 2, c0 + 1, f'={A(r + 3, c0 + 1)}+{A(r + 1, c0 + 1)}', f)
    for c in range(c0 + 2, c0 + n + 1): b.put(ws, r + 2, c, f'={A(r + 2, c - 1)}+{A(r + 1, c)}', f)
    b.key(ws, r + 1, tot); b.key(ws, r + 2, c0 + n)
    if v == 3:                                                     # headline figures above the table
        b.put(ws, 4, 1, 'Spent so far'); b.put(ws, 4, 2, f'={A(sp, tot)}', f, True)
        b.put(ws, 5, 1, 'Saved so far'); b.put(ws, 5, 2, f'={A(sp + 1, tot)}', f, True)
        b.put(ws, 6, 1, 'Savings rate'); b.put(ws, 6, 2, f'=ROUND({A(sp + 1, tot)}/{A(subs[0][1], tot)},4)', PCT1)


def ngo_grants(b):
    v, R = b.v, b.rng
    nd, nl = [3, 4, 5, 3][v], [7, 12, 18, 9][v]; f = INR
    donors = ['Tata Trusts', 'GIZ', 'Local donors', 'Azim Premji Fdn', 'UNICEF'][:nd]
    s = b.sheet('Summary') if v == 3 else None
    ws = b.sheet('Budget'); r0, c0 = [(8, 1), (10, 2), (9, 1), (8, 1)][v]
    b.title(ws, 1, c0, 'Village learning centres: annual budget', 6)
    b.put(ws, 3, c0, 'Working months'); b.put(ws, 3, c0 + 1, 12 if v != 1 else 10)
    b.put(ws, 4, c0, 'Inflation allowance'); b.put(ws, 4, c0 + 1, .05, PCT)
    b.put(ws, 5, c0, 'Prepared by'); b.put(ws, 5, c0 + 1, NAMES[v])
    d0 = c0 + 5
    b.head(ws, r0, c0, ['Budget line', 'Units', 'Unit cost / month', 'Annual cost', 'With inflation'] + donors + ['Check'])
    for d in range(nd): b.put(ws, r0 - 1, d0 + d, f'Grant {R.randrange(101, 999)}/25')
    lines = ['Centre coordinators', 'Teachers', 'Community mobilisers', 'Rent of centres', 'Books and kits', 'Mid-day snacks', 'Travel', 'Training days', 'Phones and data',
             'Assessment tools', 'Library corners', 'Electricity', 'Furniture repair', 'Parent meetings', 'Bank charges', 'Printing', 'Volunteers\' stipend', 'Health camps']
    r = r0 + 1; subs = []; blocks = [nl] if v == 0 else [nl // 2, nl - nl // 2]; k = 0
    for bi, m in enumerate(blocks):
        b.put(ws, r, c0, ['Programme costs', 'Support costs'][bi], bold=True); r += 1; first = r
        for _ in range(m):
            b.put(ws, r, c0, lines[k]); k += 1
            b.put(ws, r, c0 + 1, R.randrange(1, 14)); b.put(ws, r, c0 + 2, R.randrange(800, 22000, 50), f)
            b.put(ws, r, c0 + 3, f'={A(r, c0 + 1)}*{A(r, c0 + 2)}*{A(3, c0 + 1, 1, 1)}', f)
            b.put(ws, r, c0 + 4, f'={A(r, c0 + 3)}*(1+{A(4, c0 + 1, 1, 1)})', f)
            cut = sorted(R.sample(range(1, 20), nd - 1)); sh = [y - x for x, y in zip([0] + cut, cut + [20])]
            for d in range(nd): b.put(ws, r, d0 + d, f'={A(r, c0 + 4, 0, 1)}*{sh[d] * 5}%', f)
            b.put(ws, r, d0 + nd, f'=ROUND({A(r, c0 + 4)}-SUM({A(r, d0)}:{A(r, d0 + nd - 1)}),0)', N0); r += 1
        b.put(ws, r, c0, 'Subtotal', bold=True)
        for c in range(c0 + 3, d0 + nd): b.put(ws, r, c, f'=SUM({A(first, c)}:{A(r - 1, c)})', f, True)
        subs.append((first, r)); r += 1
    d = r + 1; b.put(ws, d, c0, 'Direct costs', bold=True)
    for c in range(c0 + 3, d0 + nd):
        b.put(ws, d, c, '=' + '+'.join(A(x, c) for _, x in subs), f, True)
        b.grand(ws, d, c, f'=SUM({A(subs[0][0], c)}:{A(subs[-1][1], c)})')
    b.put(ws, d + 1, c0, 'Overhead rate (as per each agreement)'); b.put(ws, d + 2, c0, 'Overheads'); b.put(ws, d + 3, c0, 'Audit adjustment (letter dated 14 May)')
    b.put(ws, d + 4, c0, 'Grant requested', bold=True)
    for i in range(nd):
        c = d0 + i
        if i == 2: b.put(ws, d + 1, c, 'lump sum'); b.put(ws, d + 2, c, 15000, f, note='Fixed amount agreed with donor')
        else: b.put(ws, d + 1, c, [.07, .1, 0, .08, .12][i], PCT); b.put(ws, d + 2, c, f'={A(d, c)}*{A(d + 1, c)}', f)
        if i == 1: b.put(ws, d + 3, c, -R.randrange(2000, 9000, 100), f)
        b.put(ws, d + 4, c, f'=SUM({A(d, c)},{A(d + 2, c)}:{A(d + 3, c)})', f, True)
    b.put(ws, d + 6, c0, 'Total requested, all donors', bold=True)
    b.put(ws, d + 6, c0 + 3, f'=SUM({A(d + 4, d0)}:{A(d + 4, d0 + nd - 1)})', f, True); b.key(ws, d + 6, c0 + 3)
    s = s or b.sheet('Burn rate'); b.title(s, 1, 1, 'Grant utilisation', 4)
    b.head(s, 3, 1, ['Donor', 'Budget', 'Spent to date', 'Committed', 'Balance', '% used'])
    for i in range(nd):
        q = 4 + i; b.put(s, q, 1, donors[i]); b.put(s, q, 2, f'=Budget!{A(d + 4, d0 + i)}', f)
        b.put(s, q, 3, R.randrange(100000, 900000, 250), f); b.put(s, q, 4, R.randrange(5000, 60000, 250), f)
        b.put(s, q, 5, f'={A(q, 2)}-{A(q, 3)}-{A(q, 4)}', f); b.put(s, q, 6, f'={A(q, 3)}/{A(q, 2)}', PCT1)
    q = 4 + nd; b.put(s, q, 1, 'All donors', bold=True)
    for c in range(2, 6): b.put(s, q, c, f'=SUM({A(4, c)}:{A(q - 1, c)})', f, True)
    b.put(s, q, 6, f'={A(q, 3)}/{A(q, 2)}', PCT1); b.key(s, q, 5)


def payroll(b):
    v, R = b.v, b.rng
    n = [8, 14, 26, 18][v]; ws = b.sheet('Salary register'); r0, c0 = [(8, 1), (10, 1), (9, 2), (9, 1)][v]; f = INR if v != 1 else INR2
    b.title(ws, 1, c0, f'Salary register: {MONTHS[v * 2]} 2025')
    for i, (t, x, fm) in enumerate([('PF rate', .12, PCT), ('PF wage ceiling', 15000, N0), ('ESI rate (employee)', .0075, '0.00%'), ('ESI gross limit', 21000, N0), ('Days in month', 30, N0)]):
        b.put(ws, 2 + i, c0, t); b.put(ws, 2 + i, c0 + 1, x, fm)
    P = lambda i: A(2 + i, c0 + 1, 1, 1)
    H = ['Name', 'Days paid', 'Monthly basic', 'HRA', 'Allowance', 'Gross', 'PF', 'ESI', 'Prof. tax', 'TDS', 'Deductions', 'Net pay']
    b.head(ws, r0, c0, H); r = r0 + 1; subs = []; k = 0
    deps = [('', n)] if v == 0 else [('Field staff', n // 2), ('Office', n - n // 2)] if v != 2 else [('Production', 10), ('Dispatch', 9), ('Accounts', 7)]
    late = R.randrange(2, n - 2)
    for dep, m in deps:
        if dep: b.put(ws, r, c0, dep, bold=True); r += 1
        first = r
        for _ in range(m):
            C = lambda i, ar=0: A(r, c0 + i)
            basic = R.randrange(9000, 42000, 250); b.put(ws, r, c0, NAMES[k])
            b.put(ws, r, c0 + 1, 18 if k == late else R.choice([30, 30, 30, 30, 29, 28]), note='Joined on the 13th' if k == late else None)
            b.put(ws, r, c0 + 2, basic, f); b.put(ws, r, c0 + 3, f'=ROUND({C(2)}*40%,0)', f); b.put(ws, r, c0 + 4, R.randrange(0, 5000, 100), f)
            b.put(ws, r, c0 + 5, f'=ROUND(({C(2)}+{C(3)}+{C(4)})*{C(1)}/{P(4)},0)', f, True)
            b.put(ws, r, c0 + 6, f'=ROUND(MIN({C(2)}*{C(1)}/{P(4)},{P(1)})*{P(0)},0)', f)
            b.put(ws, r, c0 + 7, f'=IF({C(5)}<={P(3)},ROUNDUP({C(5)}*{P(2)},0),0)', f)
            b.put(ws, r, c0 + 8, f'=IF({C(5)}>15000,200,0)', f); b.put(ws, r, c0 + 9, R.randrange(500, 6000, 50) if basic > 30000 else 0, f)
            b.put(ws, r, c0 + 10, f'=SUM({C(6)}:{C(9)})', f); b.put(ws, r, c0 + 11, f'={C(5)}-{C(10)}', f, True); r += 1; k += 1
        b.put(ws, r, c0, f'Total {dep}'.strip(), bold=True)
        for c in range(c0 + 2, c0 + 12): b.put(ws, r, c, f'=SUM({A(first, c)}:{A(r - 1, c)})', f, True)
        subs.append((first, r)); r += 1 if v == 1 else 2
    if len(subs) > 1:
        b.put(ws, r, c0, 'All departments', bold=True)
        for c in range(c0 + 2, c0 + 12):
            b.put(ws, r, c, '=' + '+'.join(A(x, c) for _, x in subs), f, True)
            b.grand(ws, r, c, f'=SUM({A(subs[0][0], c)}:{A(subs[-1][1], c)})')
        g = r; r += 2
    else: g = subs[0][1]
    b.put(ws, r, c0, 'Employer PF'); b.put(ws, r, c0 + 2, f'={A(g, c0 + 6)}', f)
    b.put(ws, r + 1, c0, 'Festival advance paid in cash (one-off)'); b.put(ws, r + 1, c0 + 2, -5000, f)
    b.put(ws, r + 2, c0, 'Bank transfer total', bold=True); b.put(ws, r + 2, c0 + 2, f'={A(g, c0 + 11)}+{A(r + 1, c0 + 2)}', f, True)
    b.put(ws, r + 3, c0, 'Cost to company'); b.put(ws, r + 3, c0 + 2, f'={A(g, c0 + 5)}+{A(r, c0 + 2)}', f)
    b.key(ws, r + 2, c0 + 2); b.key(ws, r + 3, c0 + 2)


def sales_region(b):
    v, R = b.v, b.rng
    f = [USD, INR, N0, EUR][v]; ws = b.sheet(['Sales', 'FY26 sales', 'Data', 'Verkauf'][v]); r0, c0 = [(4, 1), (6, 2), (3, 1), (5, 3)][v]
    regs = [('North', ['Delhi', 'Punjab', 'Haryana', 'Rajasthan', 'UP West']), ('South', ['Karnataka', 'Kerala', 'Tamil Nadu', 'Telangana']), ('West', ['Goa', 'Gujarat', 'Mumbai', 'Pune']),
            ('East', ['Bihar', 'Odisha', 'Kolkata', 'Assam', 'Jharkhand'])][:[2, 3, 4, 3][v]]
    b.title(ws, 1, c0, 'Sales by region and month')
    qs = 4 if v != 0 else 2; cols = []; c = c0 + 1; hd = ['Region']; qcols = []
    for q in range(qs):
        cols.append(range(c, c + 3)); hd += MONTHS[q * 3:q * 3 + 3] + [f'Q{q + 1}']; qcols.append(c + 3); c += 4
    yr, prev, gr, tgt, ach = c, c + 1, c + 2, c + 3, c + 4
    b.head(ws, r0, c0, hd + ['Year', 'Previous year', 'Growth', 'Target', 'Achieved'])
    r = r0 + 1; subs = []
    for name, places in regs:
        first = r
        for p in places:
            b.put(ws, r, c0, p); base = R.randrange(20000, 160000, 100)
            for q in range(qs):
                for m in cols[q]: b.put(ws, r, m, round(base * R.uniform(.75, 1.3)), f)
                b.put(ws, r, qcols[q], f'=SUM({A(r, cols[q][0])}:{A(r, cols[q][-1])})', f, True)
            b.put(ws, r, prev, round(base * 3 * qs * R.uniform(.8, 1.05)), f); r += 1
        b.put(ws, r, c0, f'{name} total', bold=True)
        for c in range(c0 + 1, yr): b.put(ws, r, c, f'=SUM({A(first, c)}:{A(r - 1, c)})', f, True)
        b.put(ws, r, prev, f'=SUM({A(first, prev)}:{A(r - 1, prev)})', f, True)
        for x in range(first, r + 1):
            b.put(ws, x, yr, '=' + '+'.join(A(x, q) for q in qcols), f, True); b.grand(ws, x, yr, f'=SUM({A(x, c0 + 1)}:{A(x, yr - 1)})')
            b.put(ws, x, gr, f'={A(x, yr)}/{A(x, prev)}-1', PCT1); b.put(ws, x, tgt, f'={A(x, prev)}*1.1', f); b.put(ws, x, ach, f'={A(x, yr)}/{A(x, tgt)}', PCT)
        subs.append((name, first, r)); r += 1 if v == 2 else 2
    b.put(ws, r, c0, 'Adjustment: returns booked late (manual)'); adj = r; b.put(ws, r, yr, -R.randrange(1000, 9000, 10), f); r += 1
    b.put(ws, r, c0, 'Company total', bold=True)
    for c in list(range(c0 + 1, yr + 1)) + [prev]:
        b.put(ws, r, c, '=' + '+'.join(A(x, c) for _, _, x in subs) + (f'+{A(adj, c)}' if c == yr else ''), f, True)
        if c < yr: b.grand(ws, r, c, f'=SUM({A(subs[0][1], c)}:{A(subs[-1][2], c)})')
    b.put(ws, r, gr, f'={A(r, yr)}/{A(r, prev)}-1', PCT1); b.key(ws, r, yr)
    s = b.sheet('Overview'); q = "'" + ws.title + "'!"; b.head(s, 2, 2, ['Region', 'Year', 'Share', 'Growth', 'Commission'])
    b.put(s, 1, 2, 'Commission rate'); b.put(s, 1, 3, .015, PCT1)
    e = 3 + len(subs)
    for i, (name, _, x) in enumerate(subs):
        b.put(s, 3 + i, 2, name); b.put(s, 3 + i, 3, f'={q}{A(x, yr)}', f); b.put(s, 3 + i, 4, f'=C{3 + i}/C${e}', PCT1); b.put(s, 3 + i, 5, f'={q}{A(x, gr)}', PCT1)
        b.put(s, 3 + i, 6, f'=C{3 + i}*$C$1', f)
    b.put(s, e, 2, 'Total', bold=True); b.put(s, e, 3, f'=SUM(C3:C{e - 1})', f, True); b.put(s, e, 4, f'=SUM(D3:D{e - 1})', PCT1); b.put(s, e, 6, f'=SUM(F3:F{e - 1})', f, True); b.key(s, e, 6)


def invoice(b):
    v, R = b.v, b.rng
    n = [5, 9, 16, 11][v]; ws = b.sheet('Invoice'); r0, c0 = [(12, 1), (10, 1), (13, 2), (12, 1)][v]; f = [INR2, INR2, USD, EUR][v]
    b.title(ws, 1, c0, ['Sharma Traders', 'Kaveri Electricals', 'Brightline Studio', 'Atelier Nord'][v])
    b.row(ws, 3, c0, ['Invoice no.', f'INV-{R.randrange(100, 999)}']); b.row(ws, 4, c0, ['Date']); b.put(ws, 4, c0 + 1, date(2025, 6, 3 + v), DATE)
    b.row(ws, 5, c0, ['Due date']); b.put(ws, 5, c0 + 1, f'={A(4, c0 + 1)}+30', DATE); b.row(ws, 7, c0, ['Bill to', NAMES[v + 5]])
    items = ['LED panel 18W', 'Copper wire 1.5 sqmm (roll)', 'MCB 16A', 'Switch board 8M', 'Ceiling fan', 'Installation labour', 'Junction box', 'Earthing kit', 'Conduit pipe 3m', 'Extension cord',
             'Distribution board', 'Cable ties (pack)', 'Flood light 50W', 'Dimmer', 'Meter box', 'Transport']
    b.head(ws, r0, c0, ['Description', 'HSN', 'Qty', 'Rate', 'Discount', 'Amount']); r = r0 + 1
    for i in range(n):
        if v == 2 and i in (6, 11): r += 1                                      # visual gap between item groups
        b.put(ws, r, c0, items[i]); b.put(ws, r, c0 + 1, str(R.choice([8539, 8544, 8536, 9987]))); b.put(ws, r, c0 + 2, R.randrange(1, 40)); b.put(ws, r, c0 + 3, R.randrange(90, 6000, 5), f)
        b.put(ws, r, c0 + 4, R.choice([0, 0, .05, .1]), PCT); b.put(ws, r, c0 + 5, f'=ROUND({A(r, c0 + 2)}*{A(r, c0 + 3)}*(1-{A(r, c0 + 4)}),2)', f); r += 1
    b.put(ws, r, c0, 'Less: goods returned, credit note 14'); b.put(ws, r, c0 + 5, -R.randrange(200, 1500, 10), f); r += 1
    t = r + 1; a = lambda x: A(x, c0 + 5)
    b.put(ws, t, c0 + 3, 'Subtotal'); b.put(ws, t, c0 + 5, f'=SUM({a(r0 + 1)}:{a(r - 1)})', f, True)
    b.put(ws, t + 1, c0 + 3, 'Festival discount (one-off)'); b.put(ws, t + 1, c0 + 5, -500, f)
    b.put(ws, t + 2, c0 + 3, 'Taxable value'); b.put(ws, t + 2, c0 + 5, f'=SUM({a(t)}:{a(t + 1)})', f)
    taxes = [('CGST', .09), ('SGST', .09)] if v < 2 else [('Sales tax', .0725)] if v == 2 else [('VAT', .2)]
    for i, (nm, x) in enumerate(taxes):
        b.put(ws, t + 3 + i, c0 + 3, nm); b.put(ws, t + 3 + i, c0 + 4, x, '0.00%'); b.put(ws, t + 3 + i, c0 + 5, f'=ROUND({A(t + 2, c0 + 5, 1, 1)}*{A(t + 3 + i, c0 + 4)},2)', f)
    e = t + 3 + len(taxes); b.put(ws, e, c0 + 3, 'Total payable', bold=True); b.put(ws, e, c0 + 5, f'=SUM({a(t + 2)}:{a(e - 1)})', f, True)
    b.put(ws, e + 1, c0 + 3, 'Advance received'); b.put(ws, e + 1, c0 + 5, 2000, f); b.put(ws, e + 2, c0 + 3, 'Balance due', bold=True); b.put(ws, e + 2, c0 + 5, f'={a(e)}-{a(e + 1)}', f, True)
    b.key(ws, e + 2, c0 + 5); b.put(ws, e + 4, c0, 'Bank: Canara Bank. Please pay within 30 days.')


def loan(b):
    v, R = b.v, b.rng
    n = [12, 36, 60, 24][v]; ws = b.sheet('Loan'); f = INR2 if v != 2 else USD; r0 = [9, 9, 10, 12][v]; c0 = [1, 2, 1, 1][v]; K = c0 + 1
    b.title(ws, 1, c0, ['Two-wheeler loan', 'Car loan', 'Business loan', 'Gold loan'][v], 4)
    b.put(ws, 3, c0, 'Loan amount'); b.put(ws, 3, K, R.randrange(80000, 900000, 5000), f); b.put(ws, 4, c0, 'Annual interest'); b.put(ws, 4, K, R.choice([.085, .092, .105, .12]), '0.00%')
    b.put(ws, 5, c0, 'Months'); b.put(ws, 5, K, n); b.put(ws, 6, c0, 'EMI'); b.put(ws, 6, K, f'=ROUND(-PMT({A(4, K)}/12,{A(5, K)},{A(3, K)}),2)', f, True)
    b.head(ws, r0, c0, ['Month', 'Due date', 'Opening', 'Interest', 'Principal', 'Prepayment', 'Closing', 'Interest paid to date'])
    d = date(2025, 4, 5)
    for i in range(n):
        r = r0 + 1 + i; C = lambda k: A(r, c0 + k)
        b.put(ws, r, c0, i + 1 if i == 0 else f'={A(r - 1, c0)}+1'); b.put(ws, r, K, d if i == 0 else f'=EDATE({A(r - 1, K)},1)', DATE)
        b.put(ws, r, c0 + 2, f'={A(3, K)}' if i == 0 else f'={A(r - 1, c0 + 6)}', f); b.put(ws, r, c0 + 3, f'=ROUND({C(2)}*{A(4, K, 1, 1)}/12,2)', f)
        # The last instalment clears whatever is left, so its principal is the opening balance.
        b.put(ws, r, c0 + 4, f'={C(2)}' if i == n - 1 else f'=MIN({A(6, K, 1, 1)}-{C(3)},{C(2)})', f, note='Final instalment clears the balance' if i == n - 1 else None)
        if i in (n // 3, n // 2): b.put(ws, r, c0 + 5, R.randrange(1000, 6000, 500), f)
        b.put(ws, r, c0 + 6, f'={C(2)}-{C(4)}-{C(5)}', f); b.put(ws, r, c0 + 7, f'={C(3)}' if i == 0 else f'={A(r - 1, c0 + 7)}+{C(3)}', f)
    e = r0 + n + 2; b.put(ws, e, c0, 'Totals', bold=True)
    for k in (3, 4, 5): b.put(ws, e, c0 + k, f'=SUM({A(r0 + 1, c0 + k)}:{A(r0 + n, c0 + k)})', f, True)
    q = r0 - 2; b.put(ws, q, c0, 'Total interest'); b.put(ws, q, K, f'={A(e, c0 + 3)}', f, True); b.key(ws, q, K)
    b.put(ws, e + 1, c0, 'Total paid to bank'); b.put(ws, e + 1, c0 + 4, f'={A(e, c0 + 3)}+{A(e, c0 + 4)}+{A(e, c0 + 5)}', f); b.key(ws, e + 1, c0 + 4)


def inventory(b):
    v, R = b.v, b.rng
    ws = b.sheet('Stock valuation'); f = [INR, USD, INR, INR2][v]; r0, c0 = [(6, 1), (7, 2), (6, 1), (10, 1)][v]
    cats = [('Grains', ['Basmati rice', 'Wheat flour', 'Toor dal', 'Chana dal', 'Rajma']), ('Oils', ['Mustard oil', 'Sunflower oil', 'Ghee', 'Coconut oil']), ('Spices', ['Turmeric', 'Red chilli', 'Cumin', 'Coriander', 'Garam masala', 'Hing']),
            ('Snacks', ['Namkeen', 'Biscuits', 'Papad', 'Rusk', 'Chips']), ('Cleaning', ['Soap bars', 'Detergent', 'Phenyl', 'Scrubbers'])][:[2, 3, 5, 4][v]]
    b.title(ws, 1, c0, 'Closing stock valuation'); b.put(ws, 2, c0, 'As on'); b.put(ws, 2, c0 + 1, date(2026, 3, 31), DATE)
    b.put(ws, 3, c0, 'Handling charge'); b.put(ws, 3, c0 + 1, .02, PCT); b.put(ws, 4, c0, 'Storage per unit'); b.put(ws, 4, c0 + 1, 1.5, N2)
    b.head(ws, r0, c0, ['Item', 'Opening', 'Received', 'Issued', 'Closing', 'Unit cost', 'Value', 'Landed value', 'Reorder level', 'Reorder?'])
    r = r0 + 1; subs = []; dmg = 2
    for name, items in cats:
        b.put(ws, r, c0, name, bold=True); r += 1; first = r
        for i, it in enumerate(items):
            C = lambda k: A(r, c0 + k); bad = name == 'Grains' and i == dmg
            b.put(ws, r, c0, it + (' (water damaged, valued at 50%)' if bad else ''))
            b.row(ws, r, c0 + 1, [R.randrange(40, 200), R.randrange(50, 300), R.randrange(30, 90)], N0); b.put(ws, r, c0 + 4, f'={C(1)}+{C(2)}-{C(3)}', N0)
            b.put(ws, r, c0 + 5, round(R.uniform(20, 600), 2), N2); b.put(ws, r, c0 + 6, f'={C(4)}*{C(5)}' + ('*50%' if bad else ''), f)
            b.put(ws, r, c0 + 7, f'={C(6)}*(1+{A(3, c0 + 1, 1, 1)})+{C(4)}*{A(4, c0 + 1, 1, 1)}', f); b.put(ws, r, c0 + 8, R.randrange(100, 300, 10), N0)
            b.put(ws, r, c0 + 9, f'=IF({C(4)}<{C(8)},"Order","")'); r += 1
        fn = 'SUBTOTAL(9,' if v == 2 else 'SUM('
        b.put(ws, r, c0, f'{name} subtotal', bold=True)
        for c in (c0 + 6, c0 + 7): b.put(ws, r, c, f'={fn}{A(first, c)}:{A(r - 1, c)})', f, True)
        subs.append((first, r)); r += 2
    b.put(ws, r, c0, 'Total stock', bold=True)
    for c in (c0 + 6, c0 + 7):
        # SUBTOTAL ignores nested SUBTOTALs, so the whole column is the correct range in that variant.
        b.put(ws, r, c, f'=SUBTOTAL(9,{A(r0 + 1, c)}:{A(r - 1, c)})' if v == 2 else '=' + '+'.join(A(x, c) for _, x in subs), f, True)
        b.grand(ws, r, c, f'=SUM({A(subs[0][0], c)}:{A(subs[-1][1], c)})')
    b.put(ws, r + 1, c0, 'Less: provision for slow stock (manager\'s estimate)'); b.put(ws, r + 1, c0 + 7, -R.randrange(500, 4000, 100), f)
    b.put(ws, r + 2, c0, 'Value for balance sheet', bold=True); b.put(ws, r + 2, c0 + 7, f'={A(r, c0 + 7)}+{A(r + 1, c0 + 7)}', f, True); b.key(ws, r + 2, c0 + 7); b.key(ws, r, c0 + 6)
    if v == 3: b.put(ws, 6, c0, 'Balance sheet value'); b.put(ws, 6, c0 + 1, f'={A(r + 2, c0 + 7)}', f, True); b.put(ws, 7, c0, 'Items to reorder'); b.put(ws, 7, c0 + 1, f'=COUNTIF({A(r0 + 1, c0 + 9)}:{A(r - 1, c0 + 9)},"Order")')


def gradebook(b):
    v, R = b.v, b.rng
    n, nh = [10, 18, 30, 24][v], [3, 4, 5, 4][v]; ws = b.sheet(['Class 8B', 'Grades', 'Physics 101', 'Marks'][v]); r0, c0 = [(4, 1), (6, 2), (5, 1), (5, 1)][v]
    b.title(ws, 1, c0, 'Term marks'); H = [f'HW{i + 1}' for i in range(nh)] + ['Mid-term', 'Final']; h1, hn = c0 + 1, c0 + nh; mid, fin, hw, tot, gr = hn + 1, hn + 2, hn + 3, hn + 4, hn + 5
    b.put(ws, r0 - 2, c0, 'Out of'); b.row(ws, r0 - 2, h1, [20] * nh + [50, 100]); b.put(ws, r0 - 1, c0, 'Weight')
    for c, w in ((mid, .3), (fin, .5), (hw, .2)): b.put(ws, r0 - 1, c, w, PCT)
    b.head(ws, r0, c0, ['Student'] + H + ['HW %', 'Weighted %', 'Grade'])
    g = b.sheet('Scale'); b.head(g, 1, 1, ['From', 'Grade']); [b.row(g, 2 + i, 1, [x, y]) for i, (x, y) in enumerate([(0, 'E'), (.35, 'D'), (.5, 'C'), (.65, 'B'), (.8, 'A'), (.9, 'A+')])]
    ex = R.randrange(3, n - 2)
    for i in range(n):
        r = r0 + 1 + i; ability = R.uniform(.4, .95); b.put(ws, r, c0, NAMES[i] + (' (excused HW1)' if i == ex else ''))
        for c, m in zip(range(h1, fin + 1), [20] * nh + [50, 100]):
            if i == ex and c == h1: continue
            b.put(ws, r, c, min(m, max(0, round(m * (ability + R.uniform(-.15, .15))))))
        s = h1 + 1 if i == ex else h1
        b.put(ws, r, hw, f'=SUM({A(r, s)}:{A(r, hn)})/SUM({A(r0 - 2, s, 1, 1)}:{A(r0 - 2, hn, 1, 1)})', PCT1)
        b.put(ws, r, tot, f'={A(r, hw)}*{A(r0 - 1, hw, 1, 1)}+{A(r, mid)}/{A(r0 - 2, mid, 1, 1)}*{A(r0 - 1, mid, 1, 1)}+{A(r, fin)}/{A(r0 - 2, fin, 1, 1)}*{A(r0 - 1, fin, 1, 1)}', PCT1)
        b.put(ws, r, gr, f'=VLOOKUP({A(r, tot)},Scale!$A$2:$B$7,2)')
    e = r0 + n + 2
    for i, (t, fn) in enumerate([('Class average', 'AVERAGE'), ('Highest', 'MAX'), ('Lowest', 'MIN')]):
        b.put(ws, e + i, c0, t, bold=True)
        for c in range(h1, tot + 1): b.put(ws, e + i, c, f'={fn}({A(r0 + 1, c)}:{A(r0 + n, c)})', PCT1 if c >= hw else '0.0')
    b.key(ws, e, tot)
    b.head(ws, e + 4, c0, ['Grade', 'Students'])
    for i, x in enumerate(['A+', 'A', 'B', 'C', 'D', 'E']): b.put(ws, e + 5 + i, c0, x); b.put(ws, e + 5 + i, h1, f'=COUNTIF({A(r0 + 1, gr, 1, 1)}:{A(r0 + n, gr, 1, 1)},{A(e + 5 + i, c0)})')
    b.put(ws, e + 11, c0, 'All', bold=True); b.put(ws, e + 11, h1, f'=SUM({A(e + 5, h1)}:{A(e + 10, h1)})')


def timesheet(b):
    v, R = b.v, b.rng
    n = [6, 10, 20, 14][v]; nw = [1, 2, 4, 2][v]; rs = b.sheet('Rates'); f = [USD, INR, EUR, INR][v]
    b.head(rs, 1, 1, ['Role', 'Rate per hour']); roles = ['Developer', 'Designer', 'Tester', 'Manager']
    for i, x in enumerate(roles): b.put(rs, 2 + i, 1, x); b.put(rs, 2 + i, 2, R.randrange(400, 1900, 25), f)
    b.put(rs, 7, 1, 'Overtime multiplier'); b.put(rs, 7, 2, 1.5); b.put(rs, 8, 1, 'Standard hours per week'); b.put(rs, 8, 2, 40)
    wk = []
    for w in range(nw):
        ws = b.sheet(f'Week {w + 1}'); r0, c0 = [(4, 1), (5, 2), (4, 1), (3, 1)][v]; b.title(ws, 1, c0, f'Project timesheet, week {w + 1}')
        b.head(ws, r0, c0, ['Name', 'Role', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun', 'Hours', 'Overtime', 'Rate', 'Pay'])
        for i in range(n):
            r = r0 + 1 + i; C = lambda k: A(r, c0 + k); flat = i == n - 1
            b.put(ws, r, c0, NAMES[i]); b.put(ws, r, c0 + 1, 'Consultant' if flat else roles[(i * 7 + v) % 4])
            for d in range(5):
                if not (R.random() < .06): b.put(ws, r, c0 + 2 + d, R.choice([7, 7.5, 8, 8, 8, 8.5, 9, 10]))
            if R.random() < .2: b.put(ws, r, c0 + 7, R.choice([3, 4, 5]))
            b.put(ws, r, c0 + 9, f'=SUM({C(2)}:{C(8)})', '0.0'); b.put(ws, r, c0 + 10, f'=MAX({C(9)}-Rates!$B$8,0)', '0.0')
            if flat: b.put(ws, r, c0 + 11, 'flat fee'); b.put(ws, r, c0 + 12, 25000, f, note='Monthly retainer, not hourly')
            else:
                b.put(ws, r, c0 + 11, f'=VLOOKUP({C(1)},Rates!$A$2:$B$5,2,FALSE)', f); b.put(ws, r, c0 + 12, f'=({C(9)}-{C(10)})*{C(11)}+{C(10)}*{C(11)}*Rates!$B$7', f)
        e = r0 + n + 1; b.put(ws, e, c0, 'Total', bold=True)
        for k in list(range(2, 11)) + [12]: b.put(ws, e, c0 + k, f'=SUM({A(r0 + 1, c0 + k)}:{A(e - 1, c0 + k)})', f if k == 12 else '0.0', True)
        wk.append((ws.title, A(e, c0 + 9), A(e, c0 + 10), A(e, c0 + 12)))
        if nw == 1: b.key(ws, e, c0 + 12)
    s = b.sheet('Billing'); b.head(s, 3, 1, ['Week', 'Hours', 'Overtime', 'Cost', 'Margin', 'Bill to client']); b.put(s, 1, 1, 'Margin'); b.put(s, 1, 2, .18, PCT)
    for i, (t, *cs) in enumerate(wk):
        b.put(s, 4 + i, 1, t)
        for k, x in enumerate(cs): b.put(s, 4 + i, 2 + k, f"='{t}'!{x}", '0.0' if k < 2 else f)
        b.put(s, 4 + i, 5, f'=D{4 + i}*$B$1', f); b.put(s, 4 + i, 6, f'=D{4 + i}+E{4 + i}', f)
    e = 4 + nw; b.put(s, e, 1, 'Software licences (billed at cost)'); b.put(s, e, 4, 4200, f); b.put(s, e, 6, f'=D{e}', f)
    b.put(s, e + 1, 1, 'Total', bold=True)
    for c in range(2, 7): b.put(s, e + 1, c, f'=SUM({A(4, c)}:{A(e, c)})', f if c > 3 else '0.0', True)
    b.key(s, e + 1, 6)


def cash_flow(b):
    v, R = b.v, b.rng
    n, act = [(8, 3), (12, 5), (12, 6), (12, 4)][v]; ws = b.sheet('Cash flow'); f = [INR, USD, INR, EUR][v]; r0, c0 = [(8, 1), (9, 2), (8, 1), (13, 1)][v]
    b.title(ws, 1, c0, '12-month cash flow' if n == 12 else 'Cash flow'); gi, go = A(3, c0 + 1, 1, 1), A(4, c0 + 1, 1, 1)
    b.put(ws, 3, c0, 'Sales growth per month'); b.put(ws, 3, c0 + 1, .03, PCT1); b.put(ws, 4, c0, 'Cost growth per month'); b.put(ws, 4, c0 + 1, .01, PCT1); b.put(ws, 5, c0, 'GST rate'); b.put(ws, 5, c0 + 1, .18, PCT)
    b.head(ws, r0, c0, ['Month'] + MONTHS[:n] + ['Total']); b.row(ws, r0 - 1, c0 + 1, ['Actual'] * act + ['Forecast'] * (n - act)); T = c0 + n + 1
    r = r0 + 1; b.put(ws, r, c0, 'Opening balance'); op = r; r += 1
    ins = ['Shop sales', 'Online sales', 'Repairs income'][:[2, 3, 3, 2][v]]; outs = ['Stock purchases', 'Wages', 'Rent', 'Electricity', 'Marketing', 'Loan EMI', 'Delivery'][:[4, 6, 7, 5][v]]
    S = {}
    for sec, items, g, scale in (('Cash in', ins + ['Income tax refund (one-off)'], gi, 90000), ('Cash out', outs, go, 24000)):
        b.put(ws, r, c0, sec, bold=True); r += 1; first = r
        for it in items:
            b.put(ws, r, c0, it); base = R.randrange(int(scale * .4), int(scale * 1.4), 50); flat = it in ('Rent', 'Loan EMI')
            for m in range(n):
                c = c0 + 1 + m
                if 'one-off' in it:
                    if m == act + 1: b.put(ws, r, c, 18000, f)
                elif flat: b.put(ws, r, c, base if m < act or m == act else f'={A(r, c - 1)}', f)
                else: b.put(ws, r, c, round(base * R.uniform(.85, 1.15)) if m < act else f'={A(r, c - 1)}*(1+{g})', f)
            b.put(ws, r, T, f'=SUM({A(r, c0 + 1)}:{A(r, T - 1)})', f); r += 1
        b.put(ws, r, c0, f'Total {sec.lower()}', bold=True); S[sec] = (first, r)
        for c in range(c0 + 1, T + 1): b.put(ws, r, c, f'=SUM({A(first, c)}:{A(r - 1, c)})', f, True)
        r += 1 if v == 0 else 2
    i, o = S['Cash in'][1], S['Cash out'][1]; b.put(ws, r, c0, 'Net cash flow', bold=True); b.put(ws, r + 1, c0, 'Closing balance', bold=True); b.put(ws, r + 2, c0, 'GST on sales')
    for c in range(c0 + 1, T + 1):
        b.put(ws, r, c, f'={A(i, c)}-{A(o, c)}', f, True)
        if c < T:
            b.put(ws, op, c, 75000 if c == c0 + 1 else f'={A(r + 1, c - 1)}', f); b.put(ws, r + 1, c, f'={A(op, c)}+{A(r, c)}', f, True)
            b.put(ws, r + 2, c, f'=SUM({A(S["Cash in"][0], c)}:{A(S["Cash in"][0] + len(ins) - 1, c)})*{A(5, c0 + 1, 1, 1)}', f)
    b.put(ws, r + 2, T, f'=SUM({A(r + 2, c0 + 1)}:{A(r + 2, T - 1)})', f); b.key(ws, r + 1, T - 1); b.key(ws, r + 2, T)
    if v == 3:
        b.put(ws, 7, c0, 'Lowest closing balance'); b.put(ws, 7, c0 + 1, f'=MIN({A(r + 1, c0 + 1)}:{A(r + 1, T - 1)})', f); b.put(ws, 8, c0, 'Balance at year end'); b.put(ws, 8, c0 + 1, f'={A(r + 1, T - 1)}', f)


def cap_table(b):
    v, R = b.v, b.rng
    ws = b.sheet('Cap table'); f = USD if v % 2 else INR; r0, c0 = [(3, 1), (3, 2), (4, 1), (3, 1)][v]; nr = [1, 2, 3, 2][v]
    a = b.sheet('Rounds'); b.head(a, 1, 1, ['Round', 'Pre-money', 'Raised', 'Price per share', 'New shares', 'Post-money', 'Option top-up'])
    founders = NAMES[v * 3:v * 3 + [3, 3, 4, 3][v]]; angels = ['Indus Angels', 'Meridian Ventures', 'Northstar Fund', 'Harbour Capital', 'Kite Partners', 'Blue Ridge LP'][:2 + nr]
    holders = founders + ['Option pool'] + angels + ['Convertible note (A. Bose)']; n = len(holders)
    b.title(ws, 1, c0, 'Capitalisation table'); hd = ['Holder', 'Founding shares', '% founding']; c = c0 + 3; cols = []
    for k in range(nr): nm = ['Seed', 'Series A', 'Series B'][k]; hd += [f'{nm} new', f'{nm} total', f'{nm} %']; cols.append((c, c + 1, c + 2)); c += 3
    b.head(ws, r0, c0, hd + ['Value at last price']); val = c; e = r0 + n + 1
    for i, h in enumerate(holders):
        r = r0 + 1 + i; b.put(ws, r, c0, h)
        if i < len(founders): b.put(ws, r, c0 + 1, R.randrange(200000, 500000, 10000), N0)
        elif h == 'Option pool': b.put(ws, r, c0 + 1, 100000, N0)
        else: b.put(ws, r, c0 + 1, 0, N0)
        b.put(ws, r, c0 + 2, f'={A(r, c0 + 1)}/{A(e, c0 + 1, 1, 0)}', '0.00%')
        for k, (nw, tt, pc) in enumerate(cols):
            prev = c0 + 1 if k == 0 else cols[k - 1][1]
            if h == 'Option pool': b.put(ws, r, nw, f'=Rounds!$G${2 + k}', N0)
            elif h.startswith('Conv'):
                if k == 0: b.put(ws, r, nw, 41250, N0, note='Converted as per note agreement, clause 4')
            elif h in angels:
                j = angels.index(h); sh = [[.6, .4], [.1, .15, .75], [0, .1, .3, .6]][k] if j < k + 2 else None
                if sh and sh[j]: b.put(ws, r, nw, f'=ROUND(Rounds!$E${2 + k}*{round(sh[j] * 100)}%,0)', N0)
            b.put(ws, r, tt, f'={A(r, prev)}+{A(r, nw)}', N0); b.put(ws, r, pc, f'={A(r, tt)}/{A(e, tt, 1, 0)}', '0.00%')
        b.put(ws, r, val, f'={A(r, cols[-1][1])}*Rounds!$D${1 + nr}', f)
    b.put(ws, e, c0, 'Total', bold=True)
    for c in range(c0 + 1, val + 1): b.put(ws, e, c, f'=SUM({A(r0 + 1, c)}:{A(e - 1, c)})', '0.00%' if '%' in hd[min(c - c0, len(hd) - 1)] and c != val else f if c == val else N0, True)
    for k in range(nr):
        r = 2 + k; pre = [4e6, 1.5e7, 6e7][k] * (1 + v % 3); b.put(a, r, 1, ['Seed', 'Series A', 'Series B'][k]); b.put(a, r, 2, pre, f); b.put(a, r, 3, pre / 4, f)
        b.put(a, r, 4, f"=ROUND(B{r}/'Cap table'!{A(e, c0 + 1 if k == 0 else cols[k - 1][1])},4)", '0.0000'); b.put(a, r, 5, f'=ROUND(C{r}/D{r},0)', N0); b.put(a, r, 6, f'=B{r}+C{r}', f); b.put(a, r, 7, [50000, 80000, 0][k], N0)
    b.put(a, 3 + nr, 1, 'Total raised', bold=True); b.put(a, 3 + nr, 3, f'=SUM(C2:C{1 + nr})', f, True); b.key(ws, e, val); b.key(ws, e, cols[-1][1])
    b.put(ws, e + 2, c0, 'Founders together'); b.put(ws, e + 2, cols[-1][2], f'=SUM({A(r0 + 1, cols[-1][2])}:{A(r0 + len(founders), cols[-1][2])})', '0.00%'); b.key(ws, e + 2, cols[-1][2])


def quotation(b):
    v, R = b.v, b.rng
    ws = b.sheet('Quotation'); f = INR2 if v != 1 else INR; r0, c0 = [(6, 1), (8, 2), (7, 1), (9, 1)][v]
    b.title(ws, 1, c0, 'Quotation: ' + ['kitchen renovation', 'office wiring', 'school furniture', 'rooftop solar'][v]); b.put(ws, 3, c0, 'Valid until'); b.put(ws, 3, c0 + 1, date(2025, 9, 30), DATE)
    b.put(ws, 4, c0, 'Trade discount'); b.put(ws, 4, c0 + 1, .06, PCT)
    parts = [('Materials', ['Plywood 19mm', 'Laminate sheets', 'Hinges', 'Adhesive', 'Drawer channels', 'Edge banding', 'Tiles']), ('Labour', ['Carpenter days', 'Electrician days', 'Helper days', 'Painting', 'Tiling']), ('Site costs', ['Scaffolding', 'Debris removal', 'Transport', 'Permits'])][:[1, 2, 3, 3][v]]
    b.head(ws, r0, c0, ['Item', 'Unit', 'Qty', 'Rate', 'Amount', 'After discount', 'GST %', 'GST', 'Total']); r = r0 + 1; subs = []
    for name, items in parts:
        b.put(ws, r, c0, name, bold=True); r += 1; first = r
        for it in items:
            C = lambda k: A(r, c0 + k); b.put(ws, r, c0, it); b.put(ws, r, c0 + 1, 'day' if 'days' in it else 'nos'); b.put(ws, r, c0 + 2, R.randrange(1, 45)); b.put(ws, r, c0 + 3, R.randrange(60, 4500, 5), f)
            b.put(ws, r, c0 + 4, f'={C(2)}*{C(3)}', f); net = name == 'Site costs' or it == 'Painting'
            b.put(ws, r, c0 + 5, f'={C(4)}*(1-{A(4, c0 + 1, 1, 1)})', f); b.put(ws, r, c0 + 6, R.choice([.05, .12, .18, .18]), PCT); b.put(ws, r, c0 + 7, f'=ROUND({C(5)}*{C(6)},2)', f); b.put(ws, r, c0 + 8, f'={C(5)}+{C(7)}', f); r += 1
        b.put(ws, r, c0, f'{name} total', bold=True)
        for k in (4, 5, 7, 8): b.put(ws, r, c0 + k, f'=SUM({A(first, c0 + k)}:{A(r - 1, c0 + k)})', f, True)
        subs.append((first, r)); r += 2
    g = r
    if len(subs) > 1:
        b.put(ws, r, c0, 'Grand total', bold=True)
        for k in (4, 5, 7, 8):
            c = c0 + k; b.put(ws, r, c, '=' + '+'.join(A(x, c) for _, x in subs) if v != 2 else f'=SUM({",".join(A(x, c) for _, x in subs)})', f, True)
            b.grand(ws, r, c, f'=SUM({A(subs[0][0], c)}:{A(subs[-1][1], c)})')
        r += 1
    else: g = subs[0][1]; r -= 1
    b.put(ws, r, c0, 'Round off'); b.put(ws, r, c0 + 8, f'=ROUND({A(g, c0 + 8)},0)-{A(g, c0 + 8)}', N2); b.put(ws, r + 1, c0, 'Quoted price', bold=True); b.put(ws, r + 1, c0 + 8, f'={A(g, c0 + 8)}+{A(r, c0 + 8)}', f, True); b.key(ws, r + 1, c0 + 8)
    b.put(ws, r + 3, c0, 'Optional extras (not included in the price above)', bold=True)
    for i, it in enumerate(['Water-resistant ply upgrade', 'Three-year service contract']):
        q = r + 4 + i; b.put(ws, q, c0, it); b.put(ws, q, c0 + 2, 1); b.put(ws, q, c0 + 3, R.randrange(4000, 9000, 100), f); b.put(ws, q, c0 + 4, f'={A(q, c0 + 2)}*{A(q, c0 + 3)}', f)
    b.put(ws, r + 7, c0, '50% advance'); b.put(ws, r + 7, c0 + 8, f'={A(r + 1, c0 + 8)}*50%', f)


def utility_split(b):
    v, R = b.v, b.rng
    n = [6, 10, 16, 12][v]; ws = b.sheet(['Electricity', 'June bill', 'Meters', 'Split'][v]); f = INR2; r0, c0 = [(9, 1), (9, 2), (10, 1), (10, 1)][v]; K = c0 + 1
    b.title(ws, 1, c0, 'Electricity bill split')
    for i, (t, x, fm) in enumerate([('Rate per unit', 7.85, N2), ('Fixed charge per flat', 120, N2), ('Common area units', R.randrange(180, 420), N0), ('Minimum bill', 250, N2), ('Total residents', None, N0)]):
        b.put(ws, 3 + i, c0, t); b.put(ws, 3 + i, K, x, fm)
    b.head(ws, r0, c0, ['Flat', 'Residents', 'Previous reading', 'Current reading', 'Units', 'Energy charge', 'Common share', 'Fixed', 'Bill', 'Arrears', 'To pay'])
    b.put(ws, 7, K, f'=SUM({A(r0 + 1, K)}:{A(r0 + n, K)})', N0); shut = R.randrange(1, n - 1); P = lambda i: A(3 + i, K, 1, 1)
    for i in range(n):
        r = r0 + 1 + i; C = lambda k: A(r, c0 + k); prev = R.randrange(2000, 9000); b.put(ws, r, c0, f'{101 + i % 4 + 100 * (i // 4)}' + (' (vacant)' if i == shut else '')); b.put(ws, r, K, 0 if i == shut else R.randrange(1, 6))
        b.put(ws, r, c0 + 2, prev, N0); b.put(ws, r, c0 + 3, prev if i == shut else prev + R.randrange(60, 420), N0); b.put(ws, r, c0 + 4, f'={C(3)}-{C(2)}', N0)
        b.put(ws, r, c0 + 5, f'={C(4)}*{P(0)}', f); b.put(ws, r, c0 + 6, f'=ROUND({P(2)}*{P(0)}*{C(1)}/{P(4)},2)', f); b.put(ws, r, c0 + 7, f'={P(1)}', f)
        b.put(ws, r, c0 + 8, 250 if i == shut else f'=MAX(SUM({C(5)}:{C(7)}),{P(3)})', f, note='Vacant: minimum bill only' if i == shut else None)
        if i % 5 == 2: b.put(ws, r, c0 + 9, R.randrange(100, 900, 10), f)
        b.put(ws, r, c0 + 10, f'={C(8)}+{C(9)}', f, True)
    e = r0 + n + 1 + (v == 2); b.put(ws, e, c0, 'Total', bold=True)
    for k in [1] + list(range(4, 11)): b.put(ws, e, c0 + k, f'=SUM({A(r0 + 1, c0 + k)}:{A(r0 + n, c0 + k)})', f if k > 4 else N0, True)
    b.put(ws, e + 2, c0, 'Bill from electricity board'); b.put(ws, e + 2, c0 + 10, f'=ROUND({A(e, c0 + 8)}*0.97,0)', f); b.put(ws, e + 3, c0, 'Left in society fund'); b.put(ws, e + 3, c0 + 10, f'={A(e, c0 + 10)}-{A(e + 2, c0 + 10)}', f, True); b.key(ws, e, c0 + 10); b.key(ws, e + 3, c0 + 10)


def clinic_stock(b):
    v, R = b.v, b.rng
    n = [8, 14, 24, 16][v]; ws = b.sheet('Medicines'); f = INR2; r0, c0 = [(5, 1), (6, 2), (5, 1), (6, 1)][v]
    meds = ['Paracetamol 500', 'ORS sachets', 'Amoxicillin 250', 'Zinc tablets', 'Iron folic acid', 'Cetirizine', 'Metformin 500', 'Amlodipine 5', 'Ibuprofen 400', 'Albendazole', 'Vitamin A', 'Salbutamol inhaler', 'Gauze rolls', 'Syringes 5ml', 'Gloves (box)',
            'Doxycycline', 'Antiseptic 500ml', 'Bandages', 'Glucose IV', 'Cough syrup', 'Eye drops', 'Calcium', 'Insulin vials', 'Test strips']
    b.title(ws, 1, c0, 'Clinic pharmacy: quarterly stock'); b.put(ws, 3, c0, 'Days in quarter'); b.put(ws, 3, c0 + 1, 91); b.put(ws, 3, c0 + 3, 'Lead time (days)'); b.put(ws, 3, c0 + 4, 21)
    b.head(ws, r0, c0, ['Medicine', 'Opening', 'Received', 'Dispensed', 'Expired', 'Count correction', 'Closing', 'Unit price', 'Stock value', 'Daily use', 'Days left', 'Reorder point'])
    for i in range(n):
        r = r0 + 1 + i; C = lambda k: A(r, c0 + k); b.put(ws, r, c0, meds[i]); op, rec = R.randrange(100, 900, 10), R.randrange(100, 900, 50); b.row(ws, r, c0 + 1, [op, rec, R.randrange(80, op + rec - 60)], N0)
        if R.random() < .4: b.put(ws, r, c0 + 4, R.randrange(2, 30), N0)
        if i in (3, 6): b.put(ws, r, c0 + 5, [-4, 7][i // 6], N0, note='Physical count 30 June')
        b.put(ws, r, c0 + 6, f'={C(1)}+{C(2)}-{C(3)}-{C(4)}+{C(5)}', N0); b.put(ws, r, c0 + 7, round(R.uniform(1, 180), 2), f); b.put(ws, r, c0 + 8, f'={C(6)}*{C(7)}', f)
        b.put(ws, r, c0 + 9, f'={C(3)}/{A(3, c0 + 1, 1, 1)}', '0.0'); b.put(ws, r, c0 + 10, f'=IF({C(9)}=0,"n/a",ROUND({C(6)}/{C(9)},0))', N0); b.put(ws, r, c0 + 11, f'=ROUNDUP({C(9)}*{A(3, c0 + 4, 1, 1)},0)', N0)
    e = r0 + n + 1; b.put(ws, e, c0, 'Total', bold=True)
    for k in (1, 2, 3, 4, 6, 8): b.put(ws, e, c0 + k, f'=SUM({A(r0 + 1, c0 + k)}:{A(e - 1, c0 + k)})', f if k == 8 else N0, True)
    b.key(ws, e, c0 + 8); b.key(ws, e, c0 + 6)
    if v:
        s = b.sheet('Camps'); m = 3 * v; b.head(s, 1, 1, ['Health camp', 'Date', 'Patients', 'Kits per patient', 'Kits used', 'Kit cost', 'Cost']); d = date(2025, 4, 6)
        for i in range(m):
            r = 2 + i; b.put(s, r, 1, f'Camp {i + 1}'); b.put(s, r, 2, d + timedelta(days=13 * i), DATE); b.put(s, r, 3, R.randrange(30, 220)); b.put(s, r, 4, 1 if i else 2, note=None if i else 'Launch camp: double kits'); b.put(s, r, 5, f'=C{r}*D{r}', N0); b.put(s, r, 6, 38.5, f); b.put(s, r, 7, f'=E{r}*F{r}', f)
        b.put(s, m + 3, 1, 'Total', bold=True); [b.put(s, m + 3, c, f'=SUM({A(2, c)}:{A(m + 1, c)})', f if c == 7 else N0, True) for c in (3, 5, 7)]; b.key(s, m + 3, 7)


def vehicle_log(b):
    v, R = b.v, b.rng
    n = [10, 20, 40, 25][v]; ws = b.sheet('Fuel log'); f = INR2 if v != 2 else USD; r0, c0 = [(3, 1), (4, 2), (3, 1), (8, 1)][v]
    b.title(ws, 1, c0, 'Vehicle fuel and mileage log'); b.head(ws, r0, c0, ['Date', 'Odometer', 'Km run', 'Litres', 'Price per litre', 'Cost', 'Km per litre', 'Cost so far']); d, od = date(2025, 1, 4), R.randrange(12000, 60000)
    for i in range(n + 1):
        r = r0 + 1 + i; C = lambda k: A(r, c0 + k); b.put(ws, r, c0, d, DATE); b.put(ws, r, c0 + 1, od, N0); d += timedelta(days=R.randrange(5, 15)); od += R.randrange(280, 620)
        if i == 0: b.put(ws, r, c0 + 2, 'start'); b.put(ws, r, c0 + 7, 0, f); continue
        b.put(ws, r, c0 + 2, f'={C(1)}-{A(r - 1, c0 + 1)}', N0); b.put(ws, r, c0 + 3, round(R.uniform(18, 38), 2), N2); b.put(ws, r, c0 + 4, round(R.uniform(94, 104), 2), N2)
        b.put(ws, r, c0 + 5, f'=ROUND({C(3)}*{C(4)},2)', f); b.put(ws, r, c0 + 6, f'={C(2)}/{C(3)}', N2); b.put(ws, r, c0 + 7, f'={A(r - 1, c0 + 7)}+{C(5)}', f)
    e = r0 + n + 3; q = (5, 6) if v == 3 else (e, e + 1); b.put(ws, e, c0, 'Total', bold=True)
    for k in (2, 3, 5): b.put(ws, e, c0 + k, f'=SUM({A(r0 + 2, c0 + k)}:{A(r0 + n + 1, c0 + k)})', f if k == 5 else N2, True)
    b.put(ws, e, c0 + 6, f'={A(e, c0 + 2)}/{A(e, c0 + 3)}', N2); b.key(ws, e, c0 + 6); b.put(ws, e + 2, c0, 'Tyres replaced (one-off)'); b.put(ws, e + 2, c0 + 5, 18400, f); b.put(ws, e + 3, c0, 'Insurance'); b.put(ws, e + 3, c0 + 5, 9120, f)
    b.put(ws, e + 4, c0, 'Running cost', bold=True); b.put(ws, e + 4, c0 + 5, f'={A(e, c0 + 5)}+{A(e + 2, c0 + 5)}+{A(e + 3, c0 + 5)}', f, True); b.key(ws, e + 4, c0 + 5)
    if v == 3: b.put(ws, 5, c0, 'Running cost per km', bold=True); b.put(ws, 5, c0 + 2, f'={A(e + 4, c0 + 5)}/{A(e, c0 + 2)}', N2); b.key(ws, 5, c0 + 2)


FAMILIES = [household_budget, ngo_grants, payroll, sales_region, invoice, loan, inventory, gradebook, timesheet, cash_flow, cap_table, quotation, utility_split, clinic_stock, vehicle_log]

# ---------------------------------------------------------------- formula text helpers

TOK = re.compile(r'"(?:[^"]|"")*"|((?:\'[^\']+\'|[A-Za-z_][\w.]*)!)?(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?(?![\w(])')


def tokens(f):
    out = []
    for m in TOK.finditer(f):
        if m.group(3): out.append(m)
    return out


def r1c1(f, r, c):
    def part(ab, v, base, k): return f'{k}{v}' if ab else f'{k}[{v - base}]'
    def sub(m):
        if not m.group(3): return m.group(0)
        s = (m.group(1) or '') + part(m.group(4), int(m.group(5)), r, 'R') + part(m.group(2), cn(m.group(3)), c, 'C')
        return s + (':' + part(m.group(8), int(m.group(9)), r, 'R') + part(m.group(6), cn(m.group(7)), c, 'C') if m.group(7) else '')
    return TOK.sub(sub, f)


def splice(f, m, new): return f[:m.start()] + new + f[m.end():]


class Sites:
    """Where in a clean workbook could each fault be injected?"""

    def __init__(self, wb, vals, grands):
        self.f, self.num, self.val, self.grands, self.sheets = {}, {}, {}, grands, wb.sheetnames
        for ws in wb:
            for row in ws.iter_rows():
                for x in row:
                    k = (ws.title, x.row, x.column)
                    if isinstance(x.value, str) and x.value.startswith('='): self.f[k] = x.value
                    elif isinstance(x.value, (int, float)) and not isinstance(x.value, bool): self.num[k] = x.value
                    w = vals[ws.title].cell(x.row, x.column).value
                    if w is not None: self.val[k] = w
        self.runs = []                                                     # maximal runs of copied formulas
        rel = {k: r1c1(f, k[1], k[2]) for k, f in self.f.items()}
        for dr, dc in ((1, 0), (0, 1)):
            for k in rel:
                if rel.get((k[0], k[1] - dr, k[2] - dc)) == rel[k]: continue
                run = [k]
                while rel.get((k[0], run[-1][1] + dr, run[-1][2] + dc)) == rel[k]: run.append((k[0], run[-1][1] + dr, run[-1][2] + dc))
                if len(run) >= 3: self.runs.append((dr, run))
        self.sums = [(k, m) for k, f in self.f.items() for m in [re.fullmatch(r'=(SUM|AVERAGE|SUBTOTAL)\((9,)?([A-Z]+)(\d+):([A-Z]+)(\d+)\)', f)] if m]
        self.summed = set()
        for k, f in self.f.items():
            for m in re.finditer(r'(?:SUM|SUBTOTAL)\((?:9,)?\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)', f):
                self.summed |= {(k[0], r, c) for r in range(int(m[2]), int(m[4]) + 1) for c in range(cn(m[1]), cn(m[3]) + 1)}

    def isnum(self, k): return isinstance(self.val.get(k), (int, float)) and not isinstance(self.val.get(k), bool)

    def pick_run(self, R, ok):
        runs = [(d, r) for d, r in self.runs if any(ok(k) for k in r)]
        if not runs: return None
        _, run = R.choice(runs); return R.choice([k for k in run if ok(k)])

    def range_edge(self, R, late):
        c = []
        for k, m in self.sums:
            c1, r1, c2, r2 = cn(m[3]), int(m[4]), cn(m[5]), int(m[6]); vert = c1 == c2; n = (r2 - r1 if vert else c2 - c1) + 1
            if n < 4 or (not vert and r1 != r2): continue
            for cut in (1, 2) if n > 6 else (1,):
                if late: a, z = ((r1 + cut, c1), (r2, c2)) if vert else ((r1, c1 + cut), (r2, c2)); lost = (k[0], r1, c1)
                else: a, z = ((r1, c1), (r2 - cut, c2)) if vert else ((r1, c1), (r2, c2 - cut)); lost = (k[0], r2, c2)
                if self.isnum(lost) and self.val[lost]: c.append((k, f'={m[1]}({m[2] or ""}{A(*a)}:{A(*z)})'))
        if not c: return None
        k = R.choice(sorted({x[0] for x in c})); return {k: R.choice([w for q, w in c if q == k])}, []

    def range_short(self, R): return self.range_edge(R, False)
    def range_late(self, R): return self.range_edge(R, True)

    def typed_over(self, R):
        tot = [k for k, m in self.sums if self.isnum(k) and self.val[k]]
        ok = lambda k: self.isnum(k) and abs(self.val[k]) > 1e-4
        k = R.choice(tot) if tot and R.random() < .25 else self.pick_run(R, ok)
        if not k: return None
        x = self.val[k]; y = x * (1 + R.choice([-1, 1]) * R.uniform(.01, .12)); a = abs(x)
        y = round(y) if a >= 200 else round(y, 2) if a >= 5 else round(y, 3)
        return ({k: y}, []) if y != x and y else None

    def moved(self, R, blank):
        opts = {}
        for _, run in self.runs:
            for k in run:
                f = self.f[k]
                for m in tokens(f):
                    if m[7] or m[4]: continue                               # single, row-relative references only
                    s = (m[1] or '')[:-1].strip("'") or k[0]; r, c = int(m[5]), cn(m[3])
                    if not self.isnum((s, r, c)): continue
                    for dr, dc in ((1, 0), (-1, 0), (0, 1), (0, -1)) if not blank else ((1, 0), (2, 0), (-1, 0), (-2, 0), (0, 1), (0, 2), (0, -1), (3, 0), (0, 3)):
                        if m[2] and dc or r + dr < 1 or c + dc < 1: continue
                        t = (s, r + dr, c + dc)
                        if t == k or (blank and t in self.val) or (blank and t in self.f): continue
                        if not blank and (not self.isnum(t) or self.val[t] == self.val[(s, r, c)]): continue
                        opts.setdefault(k, []).append(splice(f, m, (m[1] or '') + m[2] + L(c + dc) + str(r + dr)))
        k = self.pick_run(R, lambda q: q in opts)
        return ({k: R.choice(opts[k])}, []) if k else None

    def ref_shift(self, R): return self.moved(R, False)
    def blank_ref(self, R): return self.moved(R, True)

    def lost_anchor(self, R):
        c = []
        for dr, run in self.runs:
            if dr and len(run) >= 4:
                for i, m in enumerate(tokens(self.f[run[0]])):
                    if m[4] and not m[7]: c.append((run, i))
        if not c: return None
        run, i = R.choice(c); out = {}
        for j, k in enumerate(run):
            f = self.f[k]; m = tokens(f)[i]; out[k] = splice(f, m, (m[1] or '') + m[3] + str(int(m[5]) + j))
        return out, [run[0]]                                                # first cell: right value, missing anchor

    def text_number(self, R):
        c = sorted(k for k, x in self.num.items() if k in self.summed and x)
        if not c: return None
        k = R.choice(c); x = self.num[k]; s = repr(x); big = isinstance(x, int) and abs(x) >= 1000
        return {k: R.choice([s, s, s + ' '] + ([f'{x:,}'] if big else []))}, []

    def double_count(self, R):
        if not self.grands: return None
        s, a, w = R.choice(self.grands); m = re.fullmatch(r'([A-Z]+)(\d+)', a); return {(s, int(m[2]), cn(m[1])): w}, []

    def wrong_operator(self, R):
        swap = {'*': '/+', '/': '*', '+': '-', '-': '+'}
        def spots(k):
            f = self.f[k]; hide = re.sub(r"\"[^\"]*\"|'[^']*'", lambda m: 'x' * len(m[0]), f)
            return [i for i, ch in enumerate(hide) if ch in swap and i > 1 and hide[i - 1] not in '(,=<>*/+-']
        k = self.pick_run(R, lambda q: spots(q) and self.isnum(q))
        if not k: return None
        i = R.choice(spots(k)); f = self.f[k]; return {k: f[:i] + R.choice(swap[f[i]]) + f[i + 1:]}, []


FAULTS = ['range_short', 'range_late', 'typed_over', 'ref_shift', 'lost_anchor', 'text_number', 'double_count', 'wrong_operator', 'blank_ref']


# ---------------------------------------------------------------- LibreOffice

def recalc(src, dst):
    files = sorted(glob.glob(f'{src}/*.xlsx')); os.makedirs(dst, exist_ok=True)
    with tempfile.TemporaryDirectory() as prof:
        for i in range(0, len(files), 60):
            subprocess.run(['soffice', f'-env:UserInstallation=file://{prof}', '--headless', '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', dst] + files[i:i + 60], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=900)
    missing = [f for f in files if not os.path.exists(f'{dst}/{os.path.basename(f)}')]
    if missing: sys.exit(f'LibreOffice did not convert {len(missing)} files, first: {missing[0]}')


def values(path):
    wb = load_workbook(path, data_only=True)
    return {(ws.title, x.row, x.column): x.value for ws in wb for row in ws.iter_rows() for x in row if x.value is not None}


def iserr(x): return isinstance(x, str) and re.match(r'#[A-Z/0!?]+$|Err:', x) is not None
def differ(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)): return abs(a - b) > 1e-6 * max(1e-3, abs(a), abs(b))
    return a != b
def cid(k): return f'{k[0]}!{A(k[1], k[2])}'
def body(x): return x[1:] if isinstance(x, str) and x.startswith('=') else x if isinstance(x, str) else repr(x)
def plain(x): return x.isoformat() if hasattr(x, 'isoformat') else x


def main():
    p = argparse.ArgumentParser(); p.add_argument('--seed', type=int, default=7); p.add_argument('--per-type', type=int, default=45); p.add_argument('--tries', type=int, default=3)
    p.add_argument('--out', default=os.path.join(os.path.dirname(os.path.abspath(__file__)), 'out', 'synthetic')); o = p.parse_args()
    shutil.rmtree(o.out, ignore_errors=True); os.makedirs(o.out); tmp = tempfile.mkdtemp(prefix='offbyrow-'); raw, cal = f'{tmp}/raw', f'{tmp}/cal'; os.makedirs(raw)
    bases = {}
    for fam in FAMILIES:
        for v in range(4):
            b = Book(v, random.Random(f'{o.seed}/{fam.__name__}/{v}')); fam(b); name = f'{fam.__name__}_{v}'; b.wb.save(f'{raw}/{name}.xlsx'); bases[name] = b
    recalc(raw, cal); cases = []; clean = {}
    for name, b in bases.items():
        val = clean[name] = values(f'{cal}/{name}.xlsx'); bad = [cid(k) for k, x in val.items() if iserr(x)]
        if bad: sys.exit(f'{name} is not clean: {bad[:5]}')
        shutil.copy(f'{cal}/{name}.xlsx', f'{o.out}/clean__{name}.xlsx'); fam, v = name.rsplit('_', 1)
        cases.append(dict(id=f'clean__{name}', file=f'clean__{name}.xlsx', kind='clean', family=fam, variant=int(v), key_outputs={k: _at(val, k) for k in b.keys}))
    # Several attempts per base and fault, all recalculated; the first that really changes a number is kept.
    raw2, cal2 = f'{tmp}/raw2', f'{tmp}/cal2'; os.makedirs(raw2); tries = {}
    for name, b in bases.items():
        site = Sites(load_workbook(f'{raw}/{name}.xlsx'), load_workbook(f'{cal}/{name}.xlsx', data_only=True), b.grands); seen = set()
        for ft in FAULTS:
            for t in range(o.tries):
                got = getattr(site, ft)(random.Random(f'{o.seed}/{name}/{ft}/{t}'))
                if not got or (ft, str(got)) in seen: continue
                seen.add((ft, str(got))); edits, extra = got; wb = load_workbook(f'{raw}/{name}.xlsx')
                for k, x in edits.items():
                    c = wb[k[0]].cell(k[1], k[2]); c.value = x
                    if ft == 'text_number': c.data_type = 's'; c.alignment = Alignment(horizontal='right')
                wb.save(f'{raw2}/{ft}__{name}__{t}.xlsx'); tries.setdefault((ft, name), []).append((t, edits, extra, site))
    recalc(raw2, cal2); stats = {}
    for ft in FAULTS:
        order = [n for n in bases if (ft, n) in tries]; random.Random(f'{o.seed}/{ft}').shuffle(order); kept = 0
        # A second pass, over other cells of the same bases, only for faults that few bases can host.
        for name, again in [(n, '') for n in order] + [(n, '__2') for n in order]:
            if kept == o.per_type: break
            for t, edits, extra, site in list(tries[(ft, name)]):
                tries[(ft, name)].remove((t, edits, extra, site))
                path = f'{cal2}/{ft}__{name}__{t}.xlsx'; val, good = values(path), clean[name]
                changed = {k for k in set(val) | set(good) if differ(val.get(k), good.get(k)) and k not in (edits if ft == 'text_number' else ())}
                errs = any(iserr(val.get(k)) for k in changed)
                if errs and ft != 'lost_anchor': continue                    # loud errors would make the test too easy
                faulty = [k for k in edits if k not in extra and (ft != 'lost_anchor' or k in changed)]
                if not (changed if ft == 'text_number' else [k for k in faulty if k in changed]): continue
                cid_ = f'{ft}__{name}{again}'; shutil.copy(path, f'{o.out}/{cid_}.xlsx'); fam, v = name.rsplit('_', 1); keys = bases[name].keys
                cases.append(dict(id=cid_, file=f'{cid_}.xlsx', kind='faulty', fault=ft, family=fam, variant=int(v), base=f'clean__{name}.xlsx', faulty=[cid(k) for k in faulty], accept=[cid(k) for k in extra],
                                  correct={cid(k): body(site.f.get(k, site.num.get(k))) for k in edits}, injected={cid(k): body(x) for k, x in edits.items()},
                                  key_outputs={k: _at(good, k) for k in keys}, key_outputs_faulty={k: _at(val, k) for k in keys}, moves_key=any(differ(_at(val, k), _at(good, k)) for k in keys), visible_error=errs, cells_changed=len(changed)))
                kept += 1; break
        stats[ft] = kept
    json.dump(dict(seed=o.seed, cases=cases), open(f'{o.out}/truth.json', 'w'), indent=1, ensure_ascii=False); shutil.rmtree(tmp)
    print(f'{len(bases)} clean, {sum(stats.values())} faulty -> {o.out}\n{stats}')


def _at(val, k):
    s, a = k.rsplit('!', 1); m = re.fullmatch(r'([A-Z]+)(\d+)', a); return plain(val.get((s, int(m[2]), cn(m[1]))))


if __name__ == '__main__': main()
