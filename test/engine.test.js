import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { Engine, matches } from '../src/engine.js';
import { parseA1, a1, parseStruct } from '../src/formula.js';
import { readWorkbook } from '../src/xlsx.js';

/** {Sheet1: {A1: 1, B1: '=A1*2', C1: {f: 'B1+1', v: 3}}}. */
function book(sheets, { names = [], date1904 = false } = {}) {
  return {
    sheets: Object.entries(sheets).map(([name, cells]) => ({
      name, hidden: false, merges: [],
      cells: new Map(Object.entries(cells).map(([a, x]) => {
        const c = x !== null && typeof x === 'object' && !x.error ? x : typeof x === 'string' && x[0] === '=' ? { f: x.slice(1) } : { v: x };
        return [a, { ...parseA1(a), v: c.v ?? null, f: c.f ?? null, fmt: null, arr: c.arr }];
      })),
    })),
    names, date1904, warnings: [],
  };
}
/** The same workbook with saved values that agree with the calculation, as if it had just been saved. */
function saved(sheets, opts) {
  const wb = book(sheets, opts), v = new Engine(wb).baseline().values;
  for (const s of wb.sheets) for (const [a, c] of s.cells) if (c.f !== null) c.v = v.get(`${s.name}!${a}`);
  return wb;
}
const calc = (f, cells = {}, opts) => new Engine(book({ S: { ...cells, Z99: `=${f}` } }, opts)).baseline().values.get('S!Z99');
const E = (code) => ({ error: code });

// ---------------------------------------------------------------- against LibreOffice
// Regenerate with: python3 test/fixtures/engine_oracle.py
const isE = (v) => v !== null && typeof v === 'object';
// Where we knowingly disagree with LibreOffice, and why. Anything not covered here fails the test.
const DIFFERENCES = [
  ['LibreOffice imports booleans as the numbers 1 and 0', (f) => /TRUE|FALSE|D!A7|D!A1:A10|D!A6:A8|D!A1:A9|D!A1:B10|D!A:A/.test(f)],
  ['Excel has a specific error where LibreOffice exports another code', (f, o, l) => isE(o) && isE(l)],
  ['LibreOffice 24.2 has no XLOOKUP or XMATCH', (f, o, l) => /^X(LOOKUP|MATCH)/.test(f) && l?.error === '#NAME?'],
  ['Excel converts numeric text given directly to SUM, MAX, AVERAGE; and refuses it as a condition', (f) => /^(SUM|MAX|AVERAGE|IF|NOT)\((".*?"|D!A9)[,)]/.test(f)],
  ['Excel: 0^0 and roots of negatives are #NUM!, underflow is 0', (f) => ['0^0', 'POWER(0,0)', '(-8)^(1/3)', '10^-400', 'ATAN2(0,0)'].includes(f)],
  ['a call without arguments that Excel would not accept', (f) => f === 'SUM()' || f === 'AND()'],
  ['MROUND with different signs is #NUM! in Excel', (f, o) => /^MROUND/.test(f) && o?.error === '#NUM!'],
  ['LibreOffice nudges INT and QUOTIENT up when binary noise puts them just below an integer', (f, o, l) => /^(INT|QUOTIENT)\(/.test(f) && l - o === 1],
  ['1900 leap year bug, serial 0, and negative dates: LibreOffice counts from 1899-12-30', (f) => /^(EDATE|EOMONTH|WORKDAY|WEEKDAY|WEEKNUM|ISOWEEKNUM|YEAR|MONTH|DAY|HOUR|MINUTE|SECOND)\((-1|1|59|60|61|D!A8)[,)]/.test(f) || /^TEXT\((D!F5|1\.999|-1),/.test(f) || /^DATE\((1900|24),/.test(f)],
  ['WEEKNUM of 31 December stays in the old year in Excel', (f) => /^WEEKNUM\(45657/.test(f)],
  ['US 30/360 end-of-February rule in YEARFRAC', (f) => /^YEARFRAC\((44255|43890|45351),\d+,0\)/.test(f)],
  ['the empty string in D!C7 is text to Excel and blank to LibreOffice', (f) => /D!C1:(C|D)10/.test(f)],
  ['"*" matches only text in Excel', (f) => /"\*"/.test(f)],
  ['text "7" meets the criterion 7, and never the lookup value 7', (f) => /D!A1:A10,7|^(MATCH|VLOOKUP)\("5"/.test(f)],
  ['a blank lookup value counts as 0', (f) => /^MATCH\(D!A8/.test(f)],
  ['LibreOffice counts cells in columns that do not exist', (f) => /D!Z1:Z9/.test(f)],
  ['an empty search text is found at once in Excel', (f) => /^(FIND|SEARCH)\(""/.test(f)],
  ['LibreOffice does not accept a negative height', (f) => f === 'SUM(OFFSET(D!B5,0,0,-3))'],
  ['small text differences: exponent digits, "$" sign, lone decimal point, CHAR/CODE at the edges, trailing minus', (f) => /^1E2[01]&|^DOLLAR\(-|"#\.##"|^CHAR\((0|128)\)|^CODE\((D!A8|"")\)|"5-"|^DATEVALUE\("[\d:]+( PM)?"\)/.test(f)],
  ['the fifteenth digit, or the second within the minute, rounds the other way', (f) => /^-393\.718655\/7&|^MINUTE\(0\.5208333333\)/.test(f)],
  ['ill-conditioned: 360 periods at 8% each cancels sixteen digits', (f) => /^(IPMT|PPMT)\(0\.08,360,360/.test(f)],
];

test('agrees with LibreOffice on every oracle case, apart from listed differences', (t) => {
  const { data, cases } = JSON.parse(readFileSync(new URL('./fixtures/engine_oracle.json', import.meta.url)));
  assert.ok(cases.length >= 1500);
  const M = Object.fromEntries(cases.map(([a, f, arr]) => [a, { f, arr: arr ? a : undefined }]));
  const D = Object.fromEntries(Object.entries(data).filter(([, v]) => v !== null));
  const { values } = new Engine(book({ M, D })).baseline();
  const used = new Map(), open = []; let same = 0;
  for (const [a, f, , lo] of cases) {
    const ours = values.get(`M!${a}`);
    if (matches(ours, lo) || (isE(lo) && ours?.error === lo.error)) { same++; continue; }
    const d = DIFFERENCES.find(([, is]) => is(f, ours, lo));
    if (d) used.set(d[0], (used.get(d[0]) ?? 0) + 1); else open.push(`${f}: ours ${JSON.stringify(ours)}, LibreOffice ${JSON.stringify(lo)}`);
  }
  t.diagnostic(`${same} of ${cases.length} identical`);
  for (const [why, n] of used) t.diagnostic(`${n} x ${why}`);
  assert.deepEqual(open, []);
  assert.ok(same / cases.length > 0.86);
});

// ---------------------------------------------------------------- semantics decided by Excel's documented behaviour
test('coercion', () => {
  const c = { A1: '5', A2: true, A3: 'abc', A4: 2 };
  for (const [f, v] of [
    ['"5"+1', 6], ['"abc"+1', E('#VALUE!')], ['SUM(A1:A4)', 2], ['SUM("5",TRUE,A4)', 8], ['A1+A2+A4', 8], ['"$1,234.50"*2', 2469], ['B9&"x"', 'x'], ['B9+1', 1], ['B9=""', true], ['B9=0', true],
    ['TRUE&1', 'TRUE1'], ['1<"a"', true], ['"a"<TRUE', true], ['"ABC"=A3', true], ['50%*4', 2], ['1/3&""', '0.333333333333333'], ['-2^2', 4], ['2^3^2', 64], ['SUM(1/0,1)', E('#DIV/0!')], ['IF(B9,1,2)', 2], ['AND(A2,A4)', true],
  ]) assert.deepEqual(calc(f, c), v, f);
});
test('rounding and near-zero results', () => {
  for (const [f, v] of [
    ['ROUND(2.675,2)', 2.68], ['ROUND(1.005,2)', 1.01], ['ROUND(-2.5,0)', -3], ['ROUND(1234.5,-2)', 1200], ['0.5-0.4-0.1', 0], ['0.1+0.2=0.3', true],
  ]) assert.deepEqual(calc(f), v, f);
  assert.notEqual(calc('1*(0.5-0.4-0.1)'), 0); // only the last operation of a formula is snapped to zero
  assert.notEqual(calc('(0.5-0.4-0.1)'), 0);
});
test('dates in both date systems', () => {
  for (const [f, v] of [['DATE(1900,2,29)', 60], ['DATE(1900,3,1)', 61], ['DAY(60)', 29], ['DATE(2024,2,29)', 45351], ['TEXT(60,"yyyy-mm-dd")', '1900-02-29'], ['WEEKDAY(45351)', 5]]) assert.deepEqual(calc(f), v, f);
  assert.equal(calc('DATE(2024,2,29)', {}, { date1904: true }), 45351 - 1462);
  assert.equal(calc('YEAR(0)', {}, { date1904: true }), 1904);
  assert.equal(calc('WEEKDAY(DATE(2024,2,29))', {}, { date1904: true }), 5);
});
test('XLOOKUP and XMATCH (not covered by the oracle)', () => {
  const c = { A1: 1, A2: 3, A3: 5, A4: 3, B1: 'a', B2: 'b', B3: 'c', B4: 'd', C1: 10, C2: 20, C3: 30, C4: 40 };
  for (const [f, v] of [
    ['XLOOKUP(3,A1:A4,B1:B4)', 'b'], ['XLOOKUP(3,A1:A4,B1:B4,,0,-1)', 'd'], ['XLOOKUP(4,A1:A4,B1:B4)', E('#N/A')], ['XLOOKUP(4,A1:A4,B1:B4,"none")', 'none'], ['XLOOKUP(4,A1:A4,B1:B4,,-1)', 'b'],
    ['XLOOKUP(4,A1:A4,B1:B4,,1)', 'c'], ['XLOOKUP("C",B1:B4,C1:C4)', 30], ['XLOOKUP("?",B1:B4,C1:C4,"no",2)', 10], ['SUM(XLOOKUP(1,A1:A4,A1:C4))', 11], ['XMATCH(5,A1:A4)', 3],
  ]) assert.deepEqual(calc(f, c), v, f);
});
test('names: sheet-local first, relative, constants, intersections', () => {
  const wb = book({ S: { A1: 7, A2: 8, B2: '=left*2', C1: '=Rate', D1: '=Total', E2: '=Col', F2: '=Nope', B9: 1 }, T: { A1: 9, C1: '=Rate', D1: '=S!Rate' } }, {
    names: [{ name: 'Rate', ref: 'S!$A$1', sheet: 0 }, { name: 'rate', ref: '0.5', sheet: null }, { name: 'left', ref: 'S!XFD1', sheet: null }, { name: 'Total', ref: 'SUM(S!$A$1:$A$2)', sheet: null }, { name: 'Col', ref: 'S!$A$1:$A$9', sheet: null }],
  });
  const v = new Engine(wb).baseline().values, got = (id) => v.get(id);
  assert.deepEqual(['S!B2', 'S!C1', 'S!D1', 'S!E2', 'S!F2', 'T!C1', 'T!D1'].map(got), [16, 7, 15, 8, E('#NAME?'), 0.5, 7]);
});
test('array formulas fill their range; plain formulas intersect', () => {
  const v = new Engine(book({ S: { A1: 1, A2: 2, A3: 3, B1: { f: 'A1:A3*2', arr: 'B1:B4' }, B2: 0, C1: { f: 'SUM(A1:A3*A1:A3)', arr: 'C1' }, C2: '=A1:A3*10', C5: '=A1:A3' } })).baseline().values;
  assert.deepEqual(['B1', 'B2', 'B3', 'B4', 'C1', 'C2', 'C5'].map((a) => v.get(`S!${a}`)), [2, 4, 6, E('#N/A'), 14, 20, E('#VALUE!')]);
});

// ---------------------------------------------------------------- trust
test('trusts only what reproduces the file and stands on trusted ground', () => {
  const e = new Engine(book({ S: {
    A1: 2, A2: { f: 'A1*2', v: 4 }, A3: { f: 'A2+1', v: 6 }, A4: { f: 'A3*2', v: 10 }, B1: { f: 'FOO(1)', v: 9 }, B2: { f: 'B1+1', v: 10 }, B3: { f: 'TODAY()', v: 45000 }, B4: { f: 'B3+1', v: 45001 },
    C1: { f: 'C2', v: 1 }, C2: { f: 'C1', v: 1 }, C3: { f: 'C2+1', v: 2 }, D1: { f: '[1]X!A1', v: 5 }, D2: { f: 'Table1[Qty]', v: 5 }, D3: { f: 'A1+', v: 5 }, E1: { f: 'IF(A1>1,"","x")' }, E2: '=A1',
  } }));
  const { trusted, untrusted, values } = e.baseline(), why = (a) => untrusted.get(`S!${a}`);
  assert.deepEqual([...trusted], ['S!A2', 'S!E1']);
  assert.match(why('A3'), /we calculate 5 but the file says 6/);
  assert.equal(why('A4'), 'depends on S!A3: we calculate 5 but the file says 6');
  assert.match(why('B2'), /^depends on S!B1: function FOO is not supported/);
  assert.match(why('B4'), /TODAY/);
  assert.match(why('C1'), /circular/); assert.match(why('C3'), /^depends on S!C2: circular/);
  assert.match(why('D1'), /another workbook/); assert.match(why('D2'), /table reference/); assert.match(why('D3'), /could not be read/); assert.match(why('E2'), /no saved result/);
  assert.equal(values.get('S!B1'), 9); // kept as saved
});
test('weird workbooks never throw', () => {
  const odd = { A1: { f: '((((' }, A2: { f: 'NoSheet!A1' }, A3: { f: 'SUM(1,2' }, A4: { f: '#REF!+1' }, A5: { f: 'VLOOKUP(1)' }, A6: { f: 'SUM(A1:XFD1048576)' }, A7: { f: 'INDIRECT("[x]y!z")' }, A8: { f: 'MMULT(A1:A2,A1:A2)' }, A9: { f: Array(5000).fill('1').join('+') }, B1: { f: 'constructor(1)' }, B2: { f: '-'.repeat(20000) + '1' }, B3: { v: { error: '#ODD!' } }, B4: { f: 'B3' } };
  const e = new Engine(book({ S: odd }));
  const { values } = e.baseline();
  assert.equal(values.get('S!A9'), 5000);
  assert.deepEqual(values.get('S!B4'), E('#ODD!'));
  for (const a of Object.keys(odd)) { e.precedents(`S!${a}`); e.dependentsDeep(`S!${a}`); e.whatIf([{ cell: `S!${a}`, v: 1 }]); }
  assert.throws(() => e.whatIf([{ cell: 'Nope!A1', v: 1 }]), RangeError);
});

// ---------------------------------------------------------------- graph
test('precedents and dependents', () => {
  const e = new Engine(saved({ S: { A1: 1, A2: 2, B1: '=SUM(A1:A9)', C1: '=B1+A1', D1: '=ROW(A1)' }, "It's!x": { A1: '=S!C1' } }));
  assert.deepEqual([...e.precedents('S!B1')], ['S!A1', 'S!A2']);
  assert.deepEqual([...e.precedents('S!A1')], []);
  assert.deepEqual([...e.dependents('S!A1')].sort(), ['S!B1', 'S!C1']);
  assert.deepEqual([...e.dependents('S!A7')], ['S!B1']);
  assert.deepEqual([...e.dependentsDeep('S!A2')].sort(), ["It's!x!A1", 'S!B1', 'S!C1']);
});

// ---------------------------------------------------------------- what if
test('whatIf returns only what changes, and leaves the baseline alone', () => {
  const e = new Engine(saved({ S: { A1: 1, A2: 2, A3: 3, A4: '=SUM(A1:A2)', B1: '=A4*2', B2: '=MAX(A4,100)', B3: '=B2+1' } }));
  const before = [...e.baseline().values];
  const r = e.whatIf([{ cell: 'S!A4', f: 'SUM(A1:A3)' }]);
  assert.deepEqual([...r], [['S!A4', 6], ['S!B1', 12]]); // B2 recomputes to the same value, so B3 is never visited
  assert.equal(r.untrusted.size, 0);
  assert.deepEqual([...e.whatIf([{ cell: 'S!A9', v: 5 }])], [['S!A9', 5]]);
  assert.deepEqual([...e.whatIf([{ cell: 'S!A1', v: null }])], [['S!A1', null], ['S!A4', 2], ['S!B1', 4]]);
  assert.deepEqual([...e.baseline().values], before);
});
test('whatIf: new cycles, broken cycles, later cells, unknown functions', () => {
  const e = new Engine(saved({ S: { A1: 1, A2: '=A1+1', A3: '=A2+1', A4: '=A3+1', C1: '=A1*10', D1: { f: 'D2', v: 5 }, D2: { f: 'D1', v: 5 } } }));
  const r = e.whatIf([{ cell: 'S!A2', f: 'A4' }]);
  for (const a of ['A2', 'A3', 'A4']) assert.deepEqual(r.get(`S!${a}`), E('#CIRC!'));
  assert.equal(r.size, 3);
  assert.deepEqual([...e.whatIf([{ cell: 'S!A2', f: 'C1+1' }])], [['S!A2', 11], ['S!A3', 12], ['S!A4', 13]]);
  assert.deepEqual([...e.whatIf([{ cell: 'S!A1', f: 'A1' }])].map(([, v]) => v), [E('#CIRC!'), E('#CIRC!'), E('#CIRC!'), E('#CIRC!'), E('#CIRC!')]);
  assert.equal(e.whatIf([{ cell: 'S!D1', v: 1 }]).get('S!D2'), 1);
  const u = e.whatIf([{ cell: 'S!A3', f: 'FOO(1)' }]);
  assert.deepEqual(u.get('S!A3'), E('#UNSUPPORTED!')); assert.match(u.untrusted.get('S!A4'), /FOO/);
});
test('whatIf equals recalculating the edited workbook from scratch', () => {
  let seed = 11;
  const R = (n) => { seed = (seed + 0x6D2B79F5) | 0; let t = Math.imul(seed ^ (seed >>> 15), 1 | seed); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return Math.floor((((t ^ (t >>> 14)) >>> 0) / 4294967296) * n); };
  const P = (l) => l[R(l.length)], at = () => a1(1 + R(12), 1 + R(6));
  const rng = () => { const r = 1 + R(12), c = 1 + R(6); return `${a1(r, c)}:${a1(Math.min(12, r + R(5)), Math.min(6, c + R(2)))}`; };
  const F = () => P([() => `${at()}+${at()}`, () => `SUM(${rng()})`, () => `SUM(${rng()})-${at()}`, () => `IF(${at()}>3,${at()},SUM(${rng()}))`, () => `SUBTOTAL(9,${rng()})`, () => `OFFSET(A1,${at()},1)`, () => `SUM(OFFSET(A1,0,MOD(${at()},5),3,1))`,
    () => `COUNTIF(${rng()},">3")`, () => `INDEX(${rng()},1,1)`, () => `INDIRECT("B"&(1+MOD(${at()},9)))`, () => `IFERROR(${at()}/${at()},7)`, () => 'SUM(A:A)', () => `VLOOKUP(${at()},A1:C12,2,FALSE)`, () => `${at()}*2`])();
  let compared = 0;
  for (let t = 0; t < 250; t++) {
    const cells = {}, k = P([1, 3, 5]);
    for (let r = 1; r <= 12; r++) for (let c = 1; c <= 6; c++) { const d = R(12); if (d < k) cells[a1(r, c)] = { f: F() }; else if (d < 11) cells[a1(r, c)] = { v: P([R(9), R(9), R(9), 'x', true, -2]) }; }
    const e = new Engine(saved({ S: cells })), base = e.baseline(), before = JSON.stringify([...base.values]);
    for (let q = 0; q < 4; q++) {
      const edits = {}; for (let i = 0, m = 1 + R(3); i < m; i++) edits[at()] = R(3) ? { f: F() } : { v: P([R(9), null, '5']) };
      const got = e.whatIf(Object.entries(edits).map(([a, x]) => ({ cell: `S!${a}`, ...x }))), want = new Engine(book({ S: { ...cells, ...edits } })).baseline();
      for (const [id, w] of want.values) {
        if (/circular/.test(`${want.untrusted.get(id)}${base.untrusted.get(id)}`) || got.untrusted.has(id)) continue; // no single right answer, and we say so
        const g = got.has(id) ? got.get(id) : base.values.get(id) ?? null; compared++;
        assert.ok(g === w || (typeof g === 'number' && Math.abs(g - w) < 1e-9) || JSON.stringify(g) === JSON.stringify(w), `${id}: ${JSON.stringify({ g, w, edits, cells })}`);
      }
    }
    assert.equal(JSON.stringify([...base.values]), before);
  }
  assert.ok(compared > 20000);
});

// ---------------------------------------------------------------- tables, hidden rows, opaque cells
test('table references and hidden rows agree with LibreOffice, straight from the file', () => {
  const at = (f) => readFileSync(new URL(`./fixtures/${f}`, import.meta.url));
  const wb = readWorkbook(new Uint8Array(at('engine_tables.xlsx'))), want = JSON.parse(at('engine_tables.json')), e = new Engine(wb), { values, untrusted } = e.baseline();
  assert.deepEqual(wb.tables[0], { name: 'Sales', sheet: 0, ref: 'B3:F9', headerRows: 1, totalsRows: 1, columns: ['Item', 'Qty', 'Unit price', "It's [x] #1", 'Amount'] });
  assert.deepEqual(wb.sheets.map((s) => [s.filtered, [...s.hiddenRows]]), [[false, []], [false, []], [false, [3, 6]], [true, [2, 4, 5, 7, 8]], [true, [2, 3, 4, 5]]]);
  for (const [id, [f, v]] of Object.entries(want)) {
    const ours = values.get(id);
    if (f === '=ROWS(Sales)') { assert.equal(ours, 5); continue; } // a bare table name is its data rows in Excel, the whole block in LibreOffice
    assert.ok(matches(ours, v), `${id} ${f}: ours ${JSON.stringify(ours)}, LibreOffice ${JSON.stringify(v)}`);
    assert.match(untrusted.get(id), /no saved result/); // openpyxl saves none; nothing else is wrong with them
  }
  assert.equal(e.opaque().size, 0);
  assert.deepEqual([...e.precedents('Out!A1')], ['Sales data!C4', 'Sales data!C5', 'Sales data!C6', 'Sales data!C7', 'Sales data!C8']);
  assert.ok(e.dependents('Sales data!C5').has('Sales data!F5'));
  assert.equal(e.whatIf([{ cell: 'Sales data!C4', v: 102 }]).get('Out!A1'), 128);
});
test('table reference syntax', () => {
  const t = (parts, from = null, to = from, table = 'T') => ({ table, parts, from, to });
  for (const [f, want] of [
    ['T[Qty]', t([], 'Qty')], ['T[]', t([])], ['T[#All]', t(['all'])], ['T[@Qty]', t(['this row'], 'Qty')], ['T[@[My col]]', t(['this row'], 'My col')], ['T[@[A]:[B]]', t(['this row'], 'A', 'B')], ['T[@]', t(['this row'])],
    ['[Qty]', t([], 'Qty', 'Qty', null)], ['[@Qty]', t(['this row'], 'Qty', 'Qty', null)], ['T[ [#Headers], [#Data], [A]:[B] ]', t(['headers', 'data'], 'A', 'B')], ["T['#Items]", t([], '#Items')], ["T[It''s '[x']]", t([], "It's [x]")],
    ['T[#Nope]', null], ['T[[A],[B]]', null], ['T[[A]', null], ['T[A][B]', null],
  ]) assert.deepEqual(parseStruct(f), want, f);
  const tables = [{ name: 'T', sheet: 0, ref: 'A1:C4', headerRows: 1, totalsRows: 0, columns: ['Qty', 'Rate', 'Amt'] }];
  const wb = book({ S: { A1: 'Qty', B1: 'Rate', C1: 'Amt', A2: 2, B2: 3, C2: '=[@Qty]*[@Rate]', A3: 4, B3: 5, C3: '=T[@Qty]*T[[#This Row],[Rate]]', A4: 6, B4: 7, C4: '=SUM(T[@[Qty]:[Rate]])', E1: '=SUM(T[Amt])', E2: '=T[Qty]+0', E9: '=T[@Qty]', E3: '=SUM(T)', E4: '=T[Nope]', E5: '=SUM(T[#Totals])', E6: '=SUM(T[Qty]:T[Rate])', E7: '=SUM(INDIRECT("T[Qty]"))' } });
  wb.tables = tables;
  for (const [id, x] of new Engine(wb).baseline().values) wb.sheets[0].cells.get(id.slice(2)).v = x;
  const e = new Engine(wb), v = (a) => e.baseline().values.get(`S!${a}`);
  assert.deepEqual(['C2', 'C3', 'C4', 'E1', 'E2', 'E3', 'E6', 'E7'].map(v), [6, 20, 13, 39, 2, 66, 27, 12]);
  assert.deepEqual([...e.opaque()].sort(), ['S!E4', 'S!E5', 'S!E9']);
  assert.match(e.baseline().untrusted.get('S!E4'), /T\[Nope\] could not be resolved/);
});
test('SUBTOTAL over hidden rows: what the file cannot settle is not trusted', () => {
  const make = (extra) => {
    const S = { A1: 'k', B1: 'n', D1: { f: 'SUBTOTAL(9,B2:B6)' }, D2: { f: 'SUBTOTAL(109,B2:B6)' }, D3: { f: 'AGGREGATE(9,6,B2:B6)' }, D4: { f: 'AGGREGATE(9,5,B2:B6)' } };
    for (let r = 2; r <= 6; r++) { S[`A${r}`] = r % 2 ? 'odd' : 'even'; S[`B${r}`] = 10 ** (r - 2); }
    const wb = book({ S }); Object.assign(wb.sheets[0], extra);
    for (const [a, x] of new Engine(wb).baseline().values) { const c = wb.sheets[0].cells.get(a.slice(2)); if (c.f) c.v = x; }
    const b = new Engine(wb).baseline(); return ['D1', 'D2', 'D3', 'D4'].map((a) => (b.trusted.has(`S!${a}`) ? b.values.get(`S!${a}`) : 'untrusted'));
  };
  const filters = [{ ref: 'A1:B6', columns: [{ col: 0, values: ['even'], blank: false, custom: null, and: false, other: false }] }];
  assert.deepEqual(make({ hiddenRows: new Set([3]), filtered: false, filters: [] }), [11111, 11101, 11111, 11101]); // by hand
  assert.deepEqual(make({ hiddenRows: new Set([3, 5]), filtered: true, filters }), [10101, 10101, 'untrusted', 10101]); // by the filter
  assert.deepEqual(make({ hiddenRows: new Set([3, 4, 5]), filtered: true, filters }), ['untrusted', 10001, 'untrusted', 10001]); // row 4 passes the filter, yet is hidden
  assert.deepEqual(make({ hiddenRows: new Set([3]), filtered: true, filters: [] }), ['untrusted', 11101, 'untrusted', 11101]); // advanced filter: no criteria in the file
});
test('opaque: everything that reads what we cannot see, and everything after it', () => {
  const S = {
    A1: 1, A2: { f: '[1]X!A1', v: 5 }, A3: { f: 'A2+1', v: 6 }, B1: { f: 'MyMacro(A1)', v: 5 }, B2: { f: 'SUM(B1:B1)', v: 5 }, C1: { f: 'CELL("contents",A1)', v: 1 }, D1: { f: 'NoSuchName+1', v: 1 }, E1: { f: '((', v: 1 },
    F1: { f: 'INDIRECT("R1C1",FALSE)', v: 1 }, F2: { f: 'INDIRECT("A"&A2)', v: 1 }, G1: { f: 'Jan:Feb!A1', v: 1 }, H5: 7, H6: 8, H7: { f: 'SUM(H5:H6)', v: 15 },
    J1: { f: 'NOW()', v: 45000 }, J2: { f: 'J1+1', v: 45001 }, J3: { f: 'TDIST(A1,5,2)', v: 0.36 }, J4: { f: 'J3+1', v: 1.36 }, J5: { f: 'A1*2', v: 2 }, J6: { f: 'INDIRECT("A1")', v: 1 },
  };
  const wb = book({ S }); wb.sheets[0].opaque = [{ ref: 'H5:H6', why: 'a what-if data table is not supported' }];
  const e = new Engine(wb);
  assert.deepEqual([...e.opaque()].sort(), ['A2', 'A3', 'B1', 'B2', 'C1', 'D1', 'E1', 'F1', 'F2', 'G1', 'H5', 'H6', 'H7'].map((a) => `S!${a}`));
  assert.match(e.baseline().untrusted.get('S!H7'), /data table/);
  // TDIST reads only its arguments: not opaque, but an edit upstream puts it and its readers in doubt.
  assert.ok(e.dependentsDeep('S!A1').has('S!J4'));
  const r = e.whatIf([{ cell: 'S!A1', v: 2 }]);
  assert.match(r.untrusted.get('S!J3'), /TDIST/); assert.match(r.untrusted.get('S!J4'), /TDIST/); assert.equal(r.has('S!J4'), false);
});

// ---------------------------------------------------------------- speed (limits are the contract's; typical runs are several times faster)
test('20k formulas: baseline under 1.5 s, 200 what-ifs under 3 s', (t) => {
  const n = 2000, S = {};
  for (let r = 2; r <= n + 1; r++) Object.assign(S, {
    [`A${r}`]: `K${r % 50}`, [`B${r}`]: r * 1.5, [`C${r}`]: r % 17, [`D${r}`]: `=B${r}*C${r}`, [`E${r}`]: `=SUM(B$2:B${r})`, [`F${r}`]: `=IF(C${r}>5,D${r}*1.1,D${r}-1)`, [`G${r}`]: `=VLOOKUP(A${r},$A$2:$C$${n + 1},2,FALSE)`,
    [`H${r}`]: `=SUMIF($A$2:$A$${n + 1},A${r},$D$2:$D$${n + 1})`, [`I${r}`]: `=ROUND(D${r}/H${r},4)`, [`J${r}`]: `=F${r}+G${r}+I${r}`, [`K${r}`]: r > 2 ? `=K${r - 1}+J${r}` : `=J${r}`, [`L${r}`]: `=IFERROR(INDEX($B$2:$B$${n + 1},MATCH(C${r},$C$2:$C$${n + 1},0)),0)`, [`M${r}`]: `=SUM(D${r}:F${r})`,
  });
  const wb = saved({ S }); let base = Infinity, what = Infinity;
  for (let k = 0; k < 4 && (k === 0 || base >= 1500 || what >= 3000); k++) { // repeat only if the machine was busy with something else
    let s = performance.now();
    const e = new Engine(wb); assert.equal(e.baseline().trusted.size, 20000);
    base = Math.min(base, performance.now() - s); s = performance.now();
    for (let i = 0; i < 200; i++) e.whatIf([{ cell: `S!D${2 + i * 9}`, f: `B${2 + i * 9}*2` }]);
    what = Math.min(what, performance.now() - s);
  }
  t.diagnostic(`baseline ${base.toFixed(0)} ms, 200 what-ifs ${what.toFixed(0)} ms`);
  assert.ok(base < 1500, `${base}`); assert.ok(what < 3000, `${what}`);
});
test('5000 copies of SUM over 20000 rows, and a chain of 50000 cells', () => {
  const S = {}; for (let r = 1; r <= 20000; r++) S[`A${r}`] = r;
  for (let r = 1; r <= 5000; r++) { S[`B${r}`] = '=SUM(A1:A20000)'; S[`C${r}`] = `=SUM(A${r}:A${15000 + r})`; }
  const t = performance.now(), e = new Engine(book({ S }));
  assert.equal(e.baseline().values.get('S!B5000'), 200010000);
  assert.equal(e.whatIf([{ cell: 'S!A9000', v: 0 }]).size, 10001);
  assert.ok(performance.now() - t < 5000);
  const L = { A50000: 1 }; for (let r = 1; r < 50000; r++) L[`A${r}`] = `=A${r + 1}+1`;
  assert.equal(new Engine(book({ L })).baseline().values.get('L!A1'), 50000);
});
