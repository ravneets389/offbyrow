# Offbyrow: build contract

**Product.** Drop in an .xlsx. We find likely mistakes, *recalculate the workbook with each one fixed*, and rank them by how far
the workbook's final figures move. Existing linters stop at "this cell looks odd"; the measured impact is the whole point.
Runs entirely locally (Node >= 20 and any modern browser). Plain ES modules + JSDoc, no build step, no TypeScript, no bundler.
Only runtime dependency: `fflate`. `src/` must not import Node built-ins (the browser loads these same files).

**Honesty rules (non-negotiable).**
1. Never show an impact we cannot trust. If our recalculation of the *untouched* workbook does not reproduce the values Excel saved
   for the cells involved, impact is `null` with a reason, never a guess.
2. Precision beats recall. A false alarm costs more trust than a miss. When a pattern is ambiguous, lower the confidence or stay silent.
3. Never crash on a weird workbook: unknown things become `unsupported`, not exceptions.

## Types
```
Workbook { sheets: Sheet[], tables?: {name, sheet: index, ref, headerRows, totalsRows, columns}[], names: {name, ref, sheet:number|null}[], date1904: bool, warnings: string[] }
Sheet    { name, path, hidden: bool, cells: Map<"B7", Cell>, maxRow, maxCol, merges: string[],
           hiddenRows: Set<number>, filtered: bool, filters, opaque }   // the last four are optional
Cell     { r, c, v, f, fmt, arr }     r, c are 1-based
   v    number | string | boolean | null | { error: "#REF!" }      value saved in the file (dates stay serial numbers)
   f    formula WITHOUT "=", shared formulas already expanded, or null
   fmt  number-format string (e.g. "0.00%", "yyyy-mm-dd") or null
   arr  "B2:B9" on the anchor of an array formula, otherwise undefined
CellId   "Sheet name!B7"  (raw sheet name, no quoting; split on the LAST "!")
```

## Modules
`src/formula.js` (DONE, owned by lead). parse, print, toR1C1, translate, mapAst, walk, refs, a1, parseA1, colName, colNum.
AST kinds: num str bool err ref range cols rows name struct ext unsup call bin un pct paren union rangeop arr. Read the file.

`src/xlsx.js` (Reader)
- `readWorkbook(bytes: Uint8Array) -> Workbook`; throws `WorkbookError` with a human-readable message (.xls, encrypted, not a zip...).
- `patchWorkbook(bytes, edits: {cell: CellId, f: string}[], { values?: Map<CellId, value|undefined> }) -> Uint8Array`: `values` are recalculated
  results to store; undefined clears a saved value. A surgical XML edit. Only touched cells change; styles, charts,
  macros and every other part survive byte-for-byte. Stale cached values must not survive (force full recalculation on load).

`src/engine.js` (Calculator)
- `new Engine(workbook)`; `.baseline()` -> `{ values: Map<CellId, value>, trusted: Set<CellId>, untrusted: Map<CellId, reason> }`.
  A formula cell is trusted when our value matches the saved one (relative 1e-9, or absolute 1e-9 near 0; strings exact; same error) AND
  nothing it depends on is untrusted, unsupported, circular or volatile (NOW, TODAY, RAND, RANDBETWEEN, OFFSET/INDIRECT if unsupported).
- `.whatIf(edits: {cell: CellId, f?: string, v?: value}[]) -> Map<CellId, value>`: only the cells whose value CHANGED, new values.
  Must not mutate state; must recompute incrementally (dirty dependents only), so 200 what-ifs on 20k formulas stays within seconds.
- `.precedents(cellId)`, `.dependents(cellId)` direct formula neighbours (Set<CellId>); `.dependentsDeep(cellId)`;
  `.opaque()` -> Set of formula cells whose inputs cannot be fully known, and everything that reads them. `whatIf()` results carry `.untrusted`.

`src/detect.js` (Detective) - `detect(workbook, engine) -> Finding[]`
```
Finding { rule, cell: CellId, related: CellId[], title, detail, confidence: 0..1,
          fix: { cell: CellId, f: string }[] | null,  // formula(s) that would repair it, no "="
          note?: string }
```
Rules: `range-gap` (total misses rows/cols of its own block), `odd-one-out` (formula breaks the pattern of its neighbours),
`typed-over` (number typed over a formula), `text-number` (number stored as text inside a summed range), `double-count` (total includes a
subtotal of the same rows), `error-value` (root-cause errors only, not everything downstream), `drifted-ref` (copied formula lost a $ and
walked off its rate/lookup cell), `blank-ref` (formula points at an empty cell while its peers do not).

`src/impact.js` (lead) picks the final figures and measures each finding's fix. `src/index.js`, `bin/`, `web/` (lead).

`bench/` (Bench) - independent ground truth. The Bench author must NOT read src/detect.js, and the Detective must NOT read bench/.

## House rules
Own only your files. Do not edit another owner's file: report the problem instead. Tests use `node:test` in `test/<module>.test.js`.
LibreOffice (`soffice --headless`) and openpyxl are available as independent oracles. Real spreadsheets: /home/claude/corpus/mfp/datasets
(GPL research data: use for measuring, never copy into this repo). Unzip into a new directory under /home/claude/corpus. Do not git commit.
Final report: under 250 words, what works, measured numbers, what is weak or unfinished. Do not overstate.
