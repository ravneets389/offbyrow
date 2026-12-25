// node dump.mjs file.xlsx... -> one JSON line per file, for comparing with compare.py
import { readFileSync } from 'node:fs';
import { readWorkbook } from '../../src/xlsx.js';
for (const path of process.argv.slice(2)) {
  const t = performance.now();
  let out;
  try {
    const wb = readWorkbook(new Uint8Array(readFileSync(path)));
    out = { path, ms: performance.now() - t, date1904: wb.date1904, warnings: wb.warnings, names: wb.names,
      sheets: wb.sheets.map((s) => ({ name: s.name, hidden: s.hidden, merges: s.merges, cells: [...s.cells].map(([k, c]) => [k, c.v, c.f, c.fmt, c.arr ?? null]) })) };
  } catch (e) { out = { path, error: `${e.name}: ${e.message}`, stack: e.name === 'WorkbookError' && !e.cause ? undefined : String(e.cause?.stack ?? e.stack) }; }
  console.log(JSON.stringify(out));
}
