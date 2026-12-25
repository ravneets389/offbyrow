"""Apply suggested fixes with openpyxl, recalculate in LibreOffice, compare every formula cell with the clean workbook.
Called by `node bench/run.js --oracle` with a JSON list on stdin: {id, file, base, fix: [{cell, f}], keys: {cell: value}}."""
import importlib.util, json, os, re, sys, tempfile
sys.dont_write_bytecode = True
from openpyxl import load_workbook

spec = importlib.util.spec_from_file_location('synth', os.path.join(os.path.dirname(os.path.abspath(__file__)), 'make_synthetic.py'))
synth = importlib.util.module_from_spec(spec); spec.loader.exec_module(synth)
jobs, out = json.load(sys.stdin), {}
with tempfile.TemporaryDirectory() as tmp:
    os.makedirs(f'{tmp}/a')
    for i, j in enumerate(jobs):
        wb = load_workbook(j['file'])
        for e in j['fix']:
            s, a = e['cell'].rsplit('!', 1); f = str(e['f']); num = re.fullmatch(r'-?\d+(\.\d+)?([eE][+-]?\d+)?', f)
            c = wb[s][a.replace('$', '')]; c.value = float(f) if num else '=' + f
            if c.number_format == '@': c.number_format = 'General'
        wb.save(f'{tmp}/a/{i}.xlsx')
    synth.recalc(f'{tmp}/a', f'{tmp}/b')
    for i, j in enumerate(jobs):
        got, want = synth.values(f'{tmp}/b/{i}.xlsx'), synth.values(j['base'])
        formulas = {(ws.title, x.row, x.column) for ws in load_workbook(j['base']) for row in ws.iter_rows() for x in row if x.data_type == 'f'}
        out[j['id']] = dict(repaired=not any(synth.differ(got.get(k), want.get(k)) for k in formulas),
                            key=not any(synth.differ(synth._at(got, k), v) for k, v in j['keys'].items()))
print('RESULT ' + json.dumps(out))
