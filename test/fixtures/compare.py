"""Differential test of src/xlsx.js against openpyxl.
Usage: python3 -I compare.py DIR|FILE...      Prints every category of difference with counts and examples."""
import sys, os, json, subprocess, collections, warnings, datetime
import openpyxl
from openpyxl.utils.datetime import to_excel
from openpyxl.worksheet.formula import ArrayFormula, DataTableFormula
warnings.simplefilter("ignore")
here = os.path.dirname(os.path.abspath(__file__))
files = []
for a in sys.argv[1:]:
    if os.path.isdir(a):
        for d, _, fs in os.walk(a):
            files += [os.path.join(d, f) for f in fs if f.lower().endswith((".xlsx", ".xlsm")) and not f.startswith("~$")]
    else:
        files.append(a)
files.sort()
diff, ex, ok = collections.Counter(), collections.defaultdict(list), collections.Counter()
def note(kind, *what):
    diff[kind] += 1
    if len(ex[kind]) < 4: ex[kind].append(" | ".join(repr(w)[:160] for w in what))
def norm(v, epoch):
    if isinstance(v, (datetime.datetime, datetime.date, datetime.time, datetime.timedelta)):
        return ("date", to_excel(v, epoch))
    return v
squash = lambda f: "".join(f.split()).upper().replace("_XLFN.", "")
for k in range(0, len(files), 20):
    res = subprocess.run(["node", os.path.join(here, "dump.mjs"), *files[k:k + 20]], capture_output=True, text=True)
    if res.returncode: print(res.stderr); sys.exit(1)
    for line in res.stdout.split("\n"):
        if not line: continue
        o = json.loads(line); path = o["path"]; short = os.path.basename(path)
        try:
            wf = openpyxl.load_workbook(path); wv = openpyxl.load_workbook(path, data_only=True); perr = None
        except Exception as e: perr = repr(e)
        if "error" in o or perr:
            note("FILE both fail" if "error" in o and perr else "FILE only we fail" if "error" in o else "FILE only openpyxl fails", short, o.get("error"), perr, o.get("stack")); continue
        ok["files"] += 1; ok["ms"] += o["ms"]; ok["warnings"] += len(o["warnings"])
        for w in o["warnings"]: note("(our warning)", short, w)
        epoch = wf.epoch
        ws_names = [w.title for w in wf.worksheets]
        if ws_names != [s["name"] for s in o["sheets"]]: note("sheet list", short, ws_names, [s["name"] for s in o["sheets"]])
        theirs = sorted((n.lower(), d.value) for n, d in wf.defined_names.items()) + sorted((n.lower(), d.value) for w in wf.worksheets for n, d in w.defined_names.items())
        ours = sorted((n["name"].lower(), n["ref"]) for n in o["names"])
        if sorted(theirs) != ours: note("names", short, [x for x in theirs if x not in ours][:3], [x for x in ours if x not in theirs][:3])
        ok["names"] += len(ours)
        for s in o["sheets"]:
            a, b = wf[s["name"]], wv[s["name"]]
            if s["hidden"] != (a.sheet_state != "visible"): note("hidden flag", short, s["name"])
            if sorted(s["merges"]) != sorted(str(m) for m in a.merged_cells.ranges): note("merges", short, s["name"])
            mine = {c[0]: c for c in s["cells"]}
            seen = set()
            for row in a._cells.values():
                addr, raw, cached = row.coordinate, row.value, b[row.coordinate].value
                arr, f = None, None
                if isinstance(raw, ArrayFormula): arr, f = raw.ref, raw.text
                elif isinstance(raw, DataTableFormula): f = None; ok["data tables"] += 1
                elif row.data_type == "f": f = raw
                if f is not None and f.startswith("="): f = f[1:]
                v = norm(cached, epoch)
                if raw is None and v is None: continue
                seen.add(addr)
                m = mine.get(addr)
                at = f"{short}!{s['name']}!{addr}"
                if m is None:
                    note("cell missing in ours", at, raw, v); continue
                ok["cells"] += 1
                _, mv, mf, fmt, marr = m
                # formula
                if (f or None) == mf: ok["formula same"] += mf is not None
                elif f and mf and squash(f) == squash(mf): note("formula: only spacing/case differ", at, f, mf)
                else: note("formula", at, f, mf)
                if arr != marr: note("array range", at, arr, marr)
                # format
                theirfmt = None if row.number_format.lower() == "general" else row.number_format
                if theirfmt != fmt: note("format", at, theirfmt, fmt)
                # value
                if isinstance(mv, dict): mv = mv["error"]
                if isinstance(v, tuple):
                    if isinstance(mv, (int, float)) and abs(mv - v[1]) < 1e-8 * max(1, abs(mv)): ok["value same (date)"] += 1
                    else: note("value: date", at, v[1], mv)
                elif type(v) is bool or type(mv) is bool:
                    if v is mv: ok["value same"] += 1
                    else: note("value: bool", at, v, mv)
                elif v == mv: ok["value same"] += 1
                else: note(f"value: {type(v).__name__} vs {type(mv).__name__}", at, v, mv)
            for addr in mine.keys() - seen: note("cell only in ours", f"{short}!{s['name']}!{addr}", mine[addr])
print(dict(ok))
for k, n in diff.most_common():
    print(f"\n{n:7}  {k}")
    for e in ex[k]: print("         ", e)
