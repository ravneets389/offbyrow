"""Are the cells labelled faulty really wrong? Compares each EUSES mutant with its original, cell by cell, and prints every Enron label.
Called by `node bench/real.js --verify`."""
import json, sys
from collections import Counter
from openpyxl import load_workbook

manifest, raw = json.load(open(sys.argv[1])), sys.argv[2]


def grid(path, data=False):
    return {f'{ws.title}!{x.coordinate}': x.value for ws in load_workbook(path, data_only=data).worksheets for row in ws.iter_rows() for x in row if x.value is not None}


def near(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)): return abs(a - b) <= 1e-9 * max(1, abs(a), abs(b))
    return str(a) == str(b)


tally, shown = Counter(), 0
for c in manifest['cases']:
    if c['corpus'] == 'euses':
        if not c.get('original'): tally['no original'] += 1; continue
        try: a, b = grid(c['original']), grid(c['file'])
        except Exception as e: tally[f'openpyxl cannot open: {type(e).__name__}'] += 1; continue
        diff = {k for k in set(a) | set(b) if not near(a.get(k), b.get(k))}; f = set(c['faulty'])
        what = 'only the labelled cell differs' if diff == f else 'labelled cell differs, and others' if f <= diff else 'labelled cell identical to original'
        tally[what] += 1; va, vb = grid(c['original'], True), grid(c['file'], True)
        if f <= diff: tally['  saved value differs too' if any(not near(va.get(k), vb.get(k)) for k in f) else '  but its saved value is the same'] += 1
        if shown < 12 or not f <= diff:
            shown += 1; k = sorted(f)[0]; print(f"{c['type']:4} {k:28} {str(a.get(k))[:60]!r} -> {str(b.get(k))[:60]!r}  values {va.get(k)} -> {vb.get(k)}  ({len(diff)} differ)")
    elif c['corpus'] == 'enron':
        b, v = grid(c['file']), grid(c['file'], True); k = c['faulty'][0]
        print(f"enron {c['id']} [{c['type']}] {k} (+{len(c['faulty']) - 1}) {str(b.get(k))[:70]!r} = {v.get(k)}")
print('\nEUSES labels:', *[f'{n:4}  {w}' for w, n in tally.items()], sep='\n')
