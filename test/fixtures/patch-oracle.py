"""Usage: python3 -I patch-oracle.py OUTDIR   Applies OUTDIR/edits.json with openpyxl as well, recalculates both versions in LibreOffice
and compares every formula cell. openpyxl writes no cached values, so its version is always calculated from scratch."""
import sys, os, json, subprocess, collections, warnings, glob
import openpyxl
warnings.simplefilter("ignore")
d = sys.argv[1]; log = json.load(open(f"{d}/edits.json"))
for k in ("theirs", "ours_lo", "theirs_lo"): os.makedirs(f"{d}/{k}", exist_ok=True)
for e in list(log):
    try: wb = openpyxl.load_workbook(e["path"])
    except Exception as x: print("openpyxl cannot open", os.path.basename(e["path"])); log.remove(e); continue
    for x in e["edits"]:
        s, a = x["cell"].rsplit("!", 1)
        try: wb[s][a] = "=" + x["f"]
        except AttributeError: pass  # openpyxl cannot write under a merge
    wb.save(f"{d}/theirs/{e['n']}.xlsx")
def convert(src, out, name):
    dst = f"{d}/{out}/{name}.xlsx"
    if os.path.exists(dst): os.remove(dst)
    try: subprocess.run(["soffice", "-env:UserInstallation=file:///tmp/lo_reader", "--headless", "--convert-to", "xlsx", "--outdir", f"{d}/{out}", src], capture_output=True, timeout=60)
    except subprocess.TimeoutExpired: return "HANG"
    return "ok" if os.path.exists(dst) else "FAIL"
for e in log:
    r = {k: convert(f"{d}/{k}/{e['n']}.xlsx", f"{k}_lo", e["n"]) for k in ("ours", "theirs")}
    if set(r.values()) != {"ok"}: print("LibreOffice:", e["path"], r)
c, ex = collections.Counter(), []
for e in log:
    try: a, b = (openpyxl.load_workbook(f"{d}/{k}_lo/{e['n']}.xlsx", data_only=True) for k in ("ours", "theirs"))
    except FileNotFoundError as x: c["not converted"] += 1; print(x); continue
    src = openpyxl.load_workbook(f"{d}/theirs/{e['n']}.xlsx"); old = openpyxl.load_workbook(e["path"], data_only=True)
    c["files"] += 1
    ed = {x["cell"]: x["f"] for x in e["edits"]}
    for ws in src.worksheets:
        for row in ws.iter_rows():
            for q in row:
                if q.data_type != "f": continue
                x, y = a[ws.title][q.coordinate].value, b[ws.title][q.coordinate].value
                same = x == y or (isinstance(x, (int, float)) and isinstance(y, (int, float)) and abs(x - y) <= 1e-9 * max(1, abs(x), abs(y)))
                c["formula cells same" if same else "DIFFERENT"] += 1
                if y != old[ws.title][q.coordinate].value and f"{ws.title}!{q.coordinate}" not in ed: c["(downstream cells whose value moved)"] += same
                if f"{ws.title}!{q.coordinate}" in ed:
                    c["edited ok" if x == "a&b" + ed[f"{ws.title}!{q.coordinate}"].split("&")[2].split(",")[0] else "EDITED WRONG"] += 1
                if not same and len(ex) < 12: ex.append((os.path.basename(e["path"]), ws.title, q.coordinate, q.value, x, y))
print(dict(c)); [print("  ", *map(repr, x)) for x in ex]
