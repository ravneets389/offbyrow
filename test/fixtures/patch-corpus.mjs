// node patch-corpus.mjs OUTDIR file.xlsx...  Patches up to 6 cells per file (shared masters first, a child, a typed number, text,
// two absent cells), checks the result, and writes OUTDIR/ours/N.xlsx + OUTDIR/edits.json for patch-oracle.py.
import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { unzipSync, strFromU8 } from '../../src/vendor/fflate.js';
import { readWorkbook, patchWorkbook } from '../../src/xlsx.js';
import { a1, parseA1 } from '../../src/formula.js';
const [dir, ...files] = process.argv.slice(2);
mkdirSync(`${dir}/ours`, { recursive: true });
const log = []; let entries = 0, skipped = 0;
const same = (a, b) => a.length === b.length && a.every((x, i) => x === b[i]);
files.forEach((path, n) => {
  const bytes = new Uint8Array(readFileSync(path));
  let wb; try { wb = readWorkbook(bytes); } catch (e) { console.log('skip', path, e.message); skipped++; return; }
  const zip = unzipSync(bytes), edits = [];
  for (const s of wb.sheets) {
    if (edits.length > 40) break;
    const xml = strFromU8(zip[s.path]);
    const masters = [...xml.matchAll(/<c r="([A-Z]+\d+)"[^>]*><f t="shared" ref="[^"]*"/g)].map((m) => m[1]);
    const kids = [...xml.matchAll(/<c r="([A-Z]+\d+)"[^>]*><f t="shared" si="\d+"\/>/g)].map((m) => m[1]);
    const arrs = [...s.cells.values()].filter((c) => c.arr);
    const inArr = (r, c) => arrs.some((x) => { const [p, q = p] = x.arr.split(':').map(parseA1); return r >= p.r && r <= q.r && c >= p.c && c <= q.c; });
    const pick = (f) => [...s.cells.entries()].find(([k, c]) => f(c) && !inArr(c.r, c.c))?.[0];
    const free = [a1(s.maxRow + 3, 2), a1(1, s.maxCol + 2)];
    const list = [...masters.slice(0, 3), kids[5], pick((c) => !c.f && typeof c.v === 'number'), pick((c) => !c.f && typeof c.v === 'string'), ...free];
    for (const a of new Set(list.filter(Boolean))) edits.push({ cell: `${s.name}!${a}`, f: `IF(1<2,"a&b"&${1000 + edits.length},"<")` });
  }
  const val = (e) => 'a&b' + /&(\d+)/.exec(e.f)[1];
  const outs = [new Map(edits.map((e) => [e.cell, val(e)])), null].map((values) => {
  const out = patchWorkbook(bytes, edits, values ? { values } : {}), after = unzipSync(out), wb2 = readWorkbook(out);
  const k1 = Object.keys(zip), k2 = Object.keys(after), touched = new Set(values ? edits.map((e) => wb.sheets.find((s) => s.name === e.cell.slice(0, e.cell.lastIndexOf('!'))).path) : wb.sheets.map((s) => s.path));
  if (k1.join() !== k2.join()) throw new Error('entry order changed ' + path);
  for (const k of k1) if (!same(zip[k], after[k])) { if (!touched.has(k) && k !== 'xl/workbook.xml') throw new Error(`${path}: ${k} changed`); } else entries++;
  const want = new Map(edits.map((e) => [e.cell, e]));
  wb.sheets.forEach((s, i) => {
    const t = wb2.sheets[i];
    for (const k of new Set([...s.cells.keys(), ...t.cells.keys()])) {
      const a = s.cells.get(k), b = t.cells.get(k), w = want.get(`${s.name}!${k}`);
      if (!values && a?.f) a.v = null; // every saved result is cleared
      if (!values && a && !a.f && !b && w === undefined && [...s.cells.values()].some((q) => q.arr?.includes(':'))) continue; // array body
      if (w) { if (b?.f !== w.f || b.v !== (values ? val(w) : null)) throw new Error(`${path} ${k} not set`); if (a && a.fmt !== b.fmt) throw new Error(`${path} ${k} lost its format`); }
      else if (JSON.stringify(a) !== JSON.stringify(b)) throw new Error(`${path} ${s.name}!${k}: ${JSON.stringify(a)} -> ${JSON.stringify(b)}`);
    }
  });
  return out; });
  writeFileSync(`${dir}/ours/${n}.xlsx`, outs[1]); log.push({ n, path, edits });
});
writeFileSync(`${dir}/edits.json`, JSON.stringify(log));
console.log(`${log.length} files patched, ${log.reduce((a, b) => a + b.edits.length, 0)} edits, ${entries} untouched entries identical, ${skipped} unreadable`);
