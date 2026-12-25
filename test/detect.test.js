import test from 'node:test';
import assert from 'node:assert/strict';
import { detect, readNumber } from '../src/detect.js';
import { Engine } from '../src/engine.js';
import { parse, print, translate, parseA1, a1 } from '../src/formula.js';

// ---- helpers: a workbook from rows of plain values; "=..." is a formula, [value, format] sets a number format
const stub = { precedents: () => new Set(), dependents: () => new Set(), dependentsDeep: () => new Set() };
function sheet(name, rows, extra = {}) {
  const cells = new Map();
  let maxRow = 0, maxCol = 0;
  const put = (r, c, raw) => {
    let v = raw, fmt = null, f = null;
    if (Array.isArray(raw)) [v, fmt] = raw;
    if (v && typeof v === 'object' && 'f' in v) { f = v.f; v = v.v; } else if (typeof v === 'string' && v.startsWith('=')) { f = v.slice(1); v = null; }
    if (v === null && f === null) return;
    cells.set(a1(r, c), { r, c, v, f, fmt });
    maxRow = Math.max(maxRow, r); maxCol = Math.max(maxCol, c);
  };
  rows.forEach((row, i) => row?.forEach((x, j) => put(i + 1, j + 1, x ?? null)));
  for (const [k, x] of Object.entries(extra)) { const p = parseA1(k); put(p.r, p.c, x); }
  return { name, path: '', hidden: false, cells, maxRow, maxCol, merges: [] };
}
const book = (...sheets) => ({ sheets, names: [], date1904: false, warnings: [], strict: true });
const run = (...sheets) => check(detect(book(...sheets), stub), sheets);
const one = (rows, extra) => run(sheet('S', rows, extra));
const loud = (fs) => fs.filter((f) => f.confidence >= 0.5);
const RULES = ['range-gap', 'odd-one-out', 'typed-over', 'text-number', 'double-count', 'error-value', 'drifted-ref', 'blank-ref'];

/** What must hold for every finding, whatever the workbook. */
function check(findings, sheets) {
  for (const f of findings) {
    assert.ok(RULES.includes(f.rule), f.rule);
    assert.ok(f.title.length < 70, `title too long: ${f.title}`);
    assert.ok(f.confidence > 0 && f.confidence <= 1);
    assert.ok(Array.isArray(f.related) && !f.related.includes(f.cell));
    assert.ok(!/undefined|null|NaN|\[object/.test(f.title + f.detail), f.title + f.detail);
    for (const x of f.fix ?? []) {
      const i = x.cell.lastIndexOf('!'), c = sheets.find((s) => s.name === x.cell.slice(0, i)).cells.get(x.cell.slice(i + 1));
      assert.ok(c, `fix for a missing cell ${x.cell}`);
      if (c.f !== null) assert.notEqual(print(parse(x.f)), print(parse(c.f)));
    }
  }
  return findings;
}
const silent = (fs) => assert.deepEqual(loud(fs).map((f) => `${f.rule} ${f.cell} ${f.confidence} ${f.title}`), []);
const only = (fs, rule, cell) => {
  const l = loud(fs);
  assert.deepEqual(l.map((f) => `${f.rule} ${f.cell}`), [`${rule} S!${cell}`], JSON.stringify(l, null, 1));
  return l[0];
};
const fixOf = (f, cell = f.cell) => f.fix.find((x) => x.cell === cell || x.cell === `S!${cell}`)?.f;

const COSTS = [['Item', 'Jan', 'Feb', 'Mar'], ['Rent', 900, 900, 950], ['Power', 120, 130, 110], ['Phone', 40, 41, 39], ['Water', 30, 28, 33], ['Paper', 12, 9, 17], ['Travel', 200, 150, 90]];

// ---- range-gap
test('a row added just above the total is noticed', () => {
  const f = only(one([['Item', 'Cost'], ['Rent', 900], ['Power', 120], ['Phone', 40], ['Water', 30], ['Transport', 75], ['Total', '=SUM(B2:B5)']]), 'range-gap', 'B7');
  assert.equal(fixOf(f), 'SUM(B2:B6)');
  assert.match(f.title, /leaves out Transport \(row 6\)/);
});
test('one short total among good ones is more certain, and counts as one finding', () => {
  const f = only(one([...COSTS, ['Total', '=SUM(B2:B7)', '=SUM(C2:C7)', '=SUM(D2:D6)']]), 'range-gap', 'D8');
  assert.ok(f.confidence >= 0.8);
  assert.equal(fixOf(f), 'SUM(D2:D7)');
});
test('a total that starts late', () => {
  const f = only(one([...COSTS, ['Total', '=SUM(B2:B7)', '=SUM(C3:C7)', '=SUM(D2:D7)']]), 'range-gap', 'C8');
  assert.equal(fixOf(f), 'SUM(C2:C7)');
});
test('row totals that miss the newest column', () => {
  const rows = [['Shop', 'Jan', 'Feb', 'Mar', 'Apr', 'Total'], ...[1, 2, 3, 4, 5].map((k) => [`Shop ${k}`, 10 * k, 11 * k, 12 * k, 13 * k, `=SUM(B${k + 1}:E${k + 1})`])];
  rows[3][5] = '=SUM(B4:D4)';
  assert.equal(fixOf(only(one(rows), 'range-gap', 'F4')), 'SUM(B4:E4)');
});
test('AVERAGE, MAX, SUBTOTAL and SUMPRODUCT are totals too; paired ranges grow together', () => {
  for (const [f, want] of [['AVERAGE(B2:B6)', 'AVERAGE(B2:B7)'], ['MAX(B2:B6)', 'MAX(B2:B7)'], ['SUBTOTAL(9,B2:B6)', 'SUBTOTAL(9,B2:B7)'], ['ROUND(SUM(B2:B6),2)', 'ROUND(SUM(B2:B7),2)']]) {
    assert.equal(fixOf(only(one([...COSTS.map((r) => r.slice(0, 2)), ['Result', `=${f}`]]), 'range-gap', 'B8')), want);
  }
  const rows = [['Item', 'Qty', 'Each'], ['a', 1, 5], ['b', 2, 6], ['c', 3, 7], ['d', 4, 8], ['e', 5, 9], ['Total', null, '=SUMPRODUCT(B2:B5,C2:C5)']];
  assert.equal(fixOf(only(one(rows), 'range-gap', 'C7')), 'SUMPRODUCT(B2:B6,C2:C6)');
});
test('=B2+B3+B4 with a fourth row above the total', () => {
  const fs = one([['Item', 'Cost'], ['a', 1], ['b', 2], ['c', 3], ['d', 4], ['Total', '=B2+B3+B4']]);
  assert.equal(fs[0].rule, 'range-gap');
  assert.equal(fixOf(fs[0]), 'B2+B3+B4+B5');
});
test('totals that are right stay quiet', () => {
  silent(one([...COSTS, ['Total', '=SUM(B2:B7)', '=SUM(C2:C7)', '=SUM(D2:D7)']]));
  silent(one([...COSTS, null, ['Total', '=SUM(B2:B8)', '=SUM(C2:C8)', '=SUM(D2:D8)']])); // a spare row for later
  silent(one([...COSTS, null, ['Total', '=SUM(B2:B8)', '=SUM(C2:C7)', '=SUM(D2:D8)']])); // the spare row makes no difference
});
test('year headings are not data', () => {
  silent(one([['Item', 2019, 2020, 2021], ['Rent', 900, 900, 950], ['Power', 120, 130, 110], ['Phone', 40, 41, 39], ['Total', '=SUM(B2:B4)', '=SUM(C2:C4)', '=SUM(D2:D4)']]));
  silent(one([['Item', 2019], ['Rent', 900], ['Power', 120], ['Phone', 40], ['Total', '=SUM(B2:B4)']]));
});
test('rows that must not be added are left out on purpose', () => {
  silent(one([['Item', 'Jan'], ['Rent', 900], ['Power', 120], ['Phone', 40], ['Unit price', 7], ['Total', '=SUM(B2:B4)']]));
  silent(one([['Item', 'Jan'], ['Rent', 900], ['Power', 120], ['Phone', 40], ['Share', [0.4, '0%']], ['Total', '=SUM(B2:B4)']]));
});
test('subtotals, grand totals and separate tables', () => {
  silent(one([['x', 'y'], ['a', 1], ['b', 2], ['c', 3], ['Subtotal', '=SUM(B2:B4)'], ['d', 4], ['e', 5], ['f', 6], ['Subtotal', '=SUM(B6:B8)'], ['Grand total', '=B5+B9']]));
  silent(one([['x', 'y'], ['a', 1], ['b', 2], ['c', 3], ['Total', '=SUM(B2:B4)'], null, ['z', 'y'], ['d', 4], ['e', 5], ['f', 6], ['Total', '=SUM(B8:B10)']]));
  silent(one([['x', 'y'], ['a', 1], ['b', 2], ['c', 3], ['d', 4], ['First half', '=SUM(B2:B3)'], ['Second half', '=SUM(B4:B5)']]));
});
test('sales directly above costs are not a missing cost', () => {
  silent(one([['', 'Jan'], ['Sales', 5000], ['Rent', 900], ['Power', 120], ['Phone', 40], ['Total costs', '=SUM(B3:B5)'], ['Profit', '=B2-B6']]));
});
test('running and moving windows', () => {
  silent(one([['Day', 'Sold', 'To date', '3-day'], ...Array.from({ length: 12 }, (_, i) => [`d${i}`, 5 + (i % 4), `=SUM($B$2:B${i + 2})`, i < 2 ? null : `=AVERAGE(B${i}:B${i + 2})`])]));
});

test('a figure skipped in the middle of a sum', () => {
  const rows = [['Item', 'Cost'], ...[2, 3, 4, 5, 6, 7, 8].map((r) => [`i${r}`, r]), ['Total', '=SUM(B2:B4,B6:B8)']];
  assert.equal(fixOf(only(one(rows), 'range-gap', 'B9')), 'SUM(B2:B8)');
  rows[4][0] = 'Subtotal';
  silent(one(rows));
});

// ---- odd-one-out
const priced = (n, over = {}) => { const rows = [['Item', 'Qty', 'Price', 'Total']]; for (let r = 2; r <= n + 1; r++) rows.push([`item ${r}`, r, 1.5 * r, over[r] ?? `=B${r}*C${r}`]); return rows; };
test('a formula that breaks the column', () => {
  const f = only(one(priced(12, { 6: '=B6+C6' })), 'odd-one-out', 'D6');
  assert.equal(fixOf(f), 'B6*C6');
  assert.ok(f.confidence >= 0.65);
});
test('a wrong typed rate is described as such', () => {
  const rows = priced(9).map((r, i) => (i ? [...r.slice(0, 3), `=C${i + 1}*${i === 4 ? 0.81 : 0.18}`] : r));
  const f = only(one(rows), 'odd-one-out', 'D5');
  assert.match(f.detail, /0\.81.*0\.18/);
});
test('equivalent spellings are not different', () => {
  silent(one(priced(10, { 4: '=C4*B4', 5: '=$B5*C$5', 6: '=(B6*C6)', 7: '=ROUND(B7*C7,2)', 8: '=IFERROR(B8*C8,0)' })));
  silent(one([['a', 'b', 'c', 'Sum'], ...[2, 3, 4, 5, 6, 7].map((r) => [r, r, r, r === 4 ? '=A4+B4+C4' : `=SUM(A${r}:C${r})`])]));
});
test('first and last periods may differ', () => {
  silent(one([['Day', 'In', 'Balance'], ['1', 50, '=B2'], ...[3, 4, 5, 6, 7, 8].map((r) => [`${r}`, r, `=C${r - 1}+B${r}`])]));
  silent(one([['Year', 'Sales', 'Growth'], ['2019', 50, null], ...[3, 4, 5, 6, 7, 8].map((r) => [`${2016 + r}`, 40 + r, `=B${r}/B${r - 1}-1`])]));
});
test('rhythms, total rows and total columns', () => {
  const q = ['Item', 'Jan', 'Feb', 'Mar', 'Q1', 'Apr', 'May', 'Jun', 'Q2', 'Half'];
  const row = (r) => [`item ${r}`, `=X${r}*2`, `=Y${r}*2`, `=Z${r}*2`, `=SUM(B${r}:D${r})`, `=AB${r}*2`, `=AC${r}*2`, `=AD${r}*2`, `=SUM(F${r}:H${r})`, `=E${r}+I${r}`];
  const extra = {}; for (const c of ['X', 'Y', 'Z', 'AB', 'AC', 'AD']) for (let r = 2; r <= 6; r++) extra[`${c}${r}`] = r;
  silent(one([q, row(2), row(3), row(4), row(5), row(6), ['Total', ...'BCDEFGHIJ'].map((c, i) => (i ? `=SUM(${c}2:${c}6)` : c))], extra));
  // two alternating kinds of line
  silent(one([['a', 'b', 'c'], ...Array.from({ length: 12 }, (_, i) => [i + 1, 2, i % 2 ? `=A${i + 2}*B${i + 2}` : `=A${i + 2}-B${i + 2}`])]));
});
test('a row that differs in every column is that way on purpose', () => {
  const cols = 'BCDEFG';
  const rows = [['', ...cols]];
  for (let r = 2; r <= 9; r++) rows.push([`line ${r}`, ...[...cols].map((c) => (r === 5 ? `=${c}20*2` : `=${c}${r + 18}+1`))]);
  const extra = {}; for (const c of cols) for (let r = 20; r <= 27; r++) extra[`${c}${r}`] = r;
  silent(one(rows, extra));
});
test('neighbouring cells with one deviation are one finding with a fix for each', () => {
  const cols = 'BCDEFGHI', extra = {};
  const rows = [['', ...cols]];
  for (let r = 2; r <= 9; r++) rows.push([`line ${r}`, ...[...cols].map((c, k) => (r === 5 && k > 1 && k < 5 ? `=${c}${r + 18}*2` : `=${c}${r + 18}+1`))]);
  for (const c of cols) for (let r = 20; r <= 27; r++) extra[`${c}${r}`] = r;
  const f = only(one(rows, extra), 'odd-one-out', 'D5');
  assert.deepEqual(f.fix.map((x) => x.cell), ['S!D5', 'S!E5', 'S!F5']);
});
test('a list that steps through another table', () => {
  const extra = {}; for (let r = 1; r <= 60; r++) { extra[`H${r}`] = r; extra[`G${r}`] = 1; }
  const rows = [0, 1, 2, 3, 4].map((k) => [`Year ${k}`, `=AVERAGE(H${1 + 12 * k}:H${5 + 12 * k})`]);
  silent(one(rows, extra));
  rows[3][1] = '=AVERAGE(G37:H41)';
  assert.equal(fixOf(only(one(rows, extra), 'odd-one-out', 'B4')), 'AVERAGE(H37:H41)');
});

// ---- blank-ref, drifted-ref
test('a formula pointing at an empty cell while its peers do not', () => {
  const f = only(one(priced(10, { 6: '=B6*E6' })), 'blank-ref', 'D6');
  assert.equal(fixOf(f), 'B6*C6');
});
test('a copied formula that lost its $', () => {
  const rows = [['VAT', 0.18], null, ['Item', 'Net', 'Tax'], ...[4, 5, 6, 7, 8, 9].map((r) => [`i${r}`, r * 10, `=B${r}*B${r - 3}`])];
  const f = only(one(rows), 'drifted-ref', 'C5');
  assert.equal(f.fix.length, 5);
  assert.equal(fixOf(f), 'B5*B$1');
  assert.ok(f.confidence >= 0.8);
});
test('share of total without $', () => {
  const f = only(one([['Item', 'Cost', 'Share'], ...[2, 3, 4, 5, 6].map((r) => [`i${r}`, r, `=B${r}/B${r + 5}`]), ['Total', '=SUM(B2:B6)']]), 'drifted-ref', 'C3');
  assert.equal(fixOf(f, 'C4'), 'B4/B$7');
});
test('a lookup table that slides down', () => {
  const extra = {}; [['A', 5], ['B', 7], ['C', 9], ['D', 11]].forEach(([k, v], i) => { extra[`F${i + 2}`] = k; extra[`G${i + 2}`] = v; });
  const rows = [['Code', 'Price'], ...[2, 3, 4, 5, 6].map((r) => ['ABCDA'[r - 2], `=VLOOKUP(A${r},F${r}:G${r + 3},2,FALSE)`])];
  assert.equal(fixOf(only(one(rows, extra), 'drifted-ref', 'B3')), 'VLOOKUP(A3,F$2:G$5,2,FALSE)');
});
test('a loan table that opens from the assumptions block', () => {
  const rows = [['Loan', 100000], ['Rate', 0.1], ['Pay', 1000], null, ['No', 'Open', 'Interest', 'Principal', 'Close'], [1, '=B1', '=B6*$B$2/12', '=$B$3-C6', '=B6-D6']];
  for (let r = 7; r <= 30; r++) rows.push([`=A${r - 1}+1`, `=E${r - 1}`, `=B${r}*$B$2/12`, `=$B$3-C${r}`, `=B${r}-D${r}`]);
  silent(one(rows));
});
/** Breaks a run by dropping every $, detects, repairs, and compares each result with what the intact sheet gives. */
function healed(first, n, rows, extra = {}) {
  const make = (f) => { const s = sheet('S', rows, extra); for (let k = 0; k < n; k++) { const c = parseA1('H2'); s.cells.set(a1(c.r + k, c.c), { r: c.r + k, c: c.c, v: null, f: print(translate(parse(f), k, 0)), fmt: null }); } return book(s); };
  const good = new Engine(make(first)).baseline().values, bad = make(first.replace(/\$/g, '')), engine = new Engine(bad);
  const before = engine.baseline().values;
  for (const c of bad.sheets[0].cells.values()) if (c.f !== null) c.v = before.get(`S!${a1(c.r, c.c)}`);
  const all = detect(bad, engine), f = all.find((q) => q.rule === 'drifted-ref');
  check(all, bad.sheets);
  assert.ok(f, `${first}: ${JSON.stringify(all)}`);
  if (!f.fix) return f;
  const after = engine.whatIf(f.fix);
  for (let k = 0; k < n; k++) { const c = `S!H${2 + k}`; assert.deepEqual(after.has(c) ? after.get(c) : before.get(c), good.get(c), `${first} ${c} ${JSON.stringify(f.fix)}`); }
  assert.ok([...good.keys()].some((c) => /^S!H/.test(c) && JSON.stringify(before.get(c)) !== JSON.stringify(good.get(c))), 'the damage was visible');
  return f;
}
test('several ranges that lost their $ together are pinned together', () => {
  const names = ['x', 'y', 'z', 'w'], rows = [['Cat', 'Amt', 'Qty', 'Kind', null, null, 'Cat', 'Result']];
  for (let r = 2; r <= 17; r++) rows.push([names[(r * 7) % 4], 10 + 3 * r, r, r % 3 ? 'a' : 'b', null, null, r <= 5 ? names[r - 2] : null]);
  for (const f of ['SUMIF($A$2:$A$17,G2,$B$2:$B$17)', 'AVERAGEIF($A$2:$A$17,G2,$B$2:$B$17)', 'SUMIFS($B$2:$B$17,$A$2:$A$17,G2,$D$2:$D$17,"a")', 'COUNTIFS($A$2:$A$17,G2,$D$2:$D$17,"a")',
    'SUMPRODUCT(($A$2:$A$17=G2)*$B$2:$B$17*$C$2:$C$17)', 'SUMIF($A$2:$A$17,G2,$B$2:$B$17)/SUM($B$2:$B$17)']) {
    const q = healed(f, 4, rows);
    assert.ok(q.fix && q.confidence >= 0.5, f);
  }
  const prices = [['Code', 'Price', null, null, null, null, 'Code', 'Result'], ...['d', 'b', 'a', 'c'].map((k, i) => [k, 5 * i + 3, null, null, null, null, 'abcd'[i]])];
  for (const f of ['VLOOKUP(G2,$A$2:$B$5,2,FALSE)', 'INDEX($B$2:$B$5,MATCH(G2,$A$2:$A$5,0))']) assert.ok(healed(f, 4, prices).fix, f);
  const rates = [['VAT', 0.18, null, null, null, null, 'Net', 'Gross'], ...[2, 3, 4, 5, 6].map((r) => [null, null, null, null, null, null, r * 100])];
  assert.ok(healed('G2*$B$1+G2*$D$1', 5, rates, { D1: 0.05 }).fix);
});
test('when only some of the moving references are understood, no fix is offered', () => {
  const rows = [['VAT', 0.18, 7], [null, null, 9], [null, null, 8], [null, null, 5], ['Item', 'Net', 'Tax'], ...[6, 7, 8, 9].map((r) => [`i${r}`, r * 10, `=B${r}*B${r - 5}+C${r - 5}`])];
  const f = one(rows).find((q) => q.rule === 'drifted-ref');
  assert.equal(f.fix, null);
  assert.ok(f.confidence < 0.5 && f.note);
});
test('no repair pulls paired ranges out of line, whatever the rule', () => {
  // The neighbours' pattern is itself crooked; following it would skew a formula that is straight.
  const extra = {}; for (let r = 2; r <= 12; r++) { extra[`A${r}`] = 'xyz'[r % 3]; for (const c of 'BCDEFGHI') extra[`${c}${r}`] = r; }
  const rows = []; rows[13] = ['x', ...[...'BCDEFGHI'].map((c) => (c === 'E' ? '=SUMIF($A2:$A12,"x",E2:E12)' : `=SUMIF($A2:$A11,"x",${c}3:${c}12)`))];
  for (const f of one(rows, extra)) if (f.fix?.some((q) => q.cell === 'S!E14')) assert.fail(JSON.stringify(f));
});
test('columns side by side but offset by a row are fine', () => {
  const extra = {}; for (let r = 1; r <= 12; r++) extra[`F${r}`] = r / 10;
  silent(one([['q', 'v'], null, ...[3, 4, 5, 6, 7, 8, 9, 10].map((r) => [r, `=A${r}*F${r - 2}`])], extra));
});

// ---- typed-over
test('a number typed over a formula', () => {
  const f = only(one(priced(12, { 6: 54 })), 'typed-over', 'D6');
  assert.equal(fixOf(f), 'B6*C6');
});
test('a typed total between calculated ones', () => {
  assert.equal(only(one([...COSTS, ['Total', '=SUM(B2:B7)', 1258, '=SUM(D2:D7)']]), 'typed-over', 'C8').fix[0].f, 'SUM(C2:C7)');
});
test('actual months typed, forecast months calculated', () => {
  const rows = [['', ...Array.from({ length: 12 }, (_, i) => `m${i + 1}`)]];
  for (let r = 2; r <= 6; r++) rows.push([`line ${r}`, ...Array.from({ length: 12 }, (_, i) => (i < 5 ? 100 + i : `=${a1(r, i + 1)}*1.02`))]);
  silent(one(rows));
});
test('opening figures and restarted numbering are typed for a reason', () => {
  silent(one([['No', 'x'], [1, 5], ...[3, 4, 5, 6].map((r) => [`=A${r - 1}+1`, 5]), [100, 5], ...[8, 9, 10].map((r) => [`=A${r - 1}+1`, 5])]));
});

// ---- when the sheet explains itself, and when it does not
const rents = (over = {}, labels = {}) => [['Room', 'Nights', 'Rate', 'Rent'], ...[2, 3, 4, 5, 6, 7, 8, 9].map((r) => [labels[r] ?? `Room ${r}`, 10 + r, 500, over[r] ?? { f: `B${r}*C${r}`, v: (10 + r) * 500 }])];
const quiet = (fs) => { silent(fs); assert.ok(fs.length > 0, 'kept as a low-confidence finding'); };
test('a qualifier in the label explains the exception', () => {
  for (const l of ['Room 5 (vacant)', 'Room 5 - lump sum', 'Room 5 manual', 'Room 5 from March', 'Room 5*', 'Room 5 [see over]']) {
    quiet(one(rents({ 5: 6130 }, { 5: l })));
    quiet(one(rents({ 5: '=B5*C5/2' }, { 5: l })));
  }
  // no qualifier, or one that every row carries: still reported
  only(one(rents({ 5: 6130 })), 'typed-over', 'D5');
  only(one(rents({ 5: '=B5+C5' })), 'odd-one-out', 'D5');
  only(one(rents({ 5: 6130 }, Object.fromEntries([2, 3, 4, 5, 6, 7, 8, 9].map((r) => [r, `Room ${r} (east)`])))), 'typed-over', 'D5');
});
test('a remark beside the row explains it too', () => {
  const rows = rents({ 5: 6130 });
  rows[4].push('waived by the board');
  quiet(one(rows));
  rows.forEach((r, i) => { if (i) r[4] = 'paid'; });
  only(one(rows), 'typed-over', 'D5');
});
test('a row left out of a total and labelled as such', () => {
  const rows = (last) => [['Item', 'Cost'], ['Rent', 900], ['Power', 120], ['Phone', 40], ['Water', 30], [last, 75], ['Total', '=SUM(B2:B5)']];
  quiet(one(rows('Van hire (one-off)')));
  only(one(rows('Van hire')), 'range-gap', 'B7');
});
const shares = (n, k, rate) => [['Funder', 'Budget', 'Overhead'], ...Array.from({ length: n }, (_, i) => [`Funder ${'ABCDEFGHIJKL'[i]}`, 1000 * (i + 3), `=B${i + 2}*${i === k ? rate : 0.05}`])];
test('one funder with another rate among a few is weak; a slip or a long run is not', () => {
  quiet(one(shares(4, 1, 0.07)));
  quiet(one(shares(5, 2, 0.12)));
  only(one(shares(4, 1, 0.5)), 'odd-one-out', 'C3');
  only(one(shares(10, 4, 0.07)), 'odd-one-out', 'C6');
});
/** Region blocks of four rows (heading, two shops, total) and a summary that links to each total. */
const regions = (names, rowsHit) => {
  const extra = {};
  names.forEach((n, i) => { const r = 20 + 5 * i; Object.assign(extra, { [`A${r}`]: n, [`A${r + 1}`]: 'Shop 1', [`A${r + 2}`]: 'Shop 2', [`A${r + 3}`]: 'Total', [`B${r + 1}`]: 10 + i, [`B${r + 2}`]: 20 + i, [`B${r + 3}`]: `=SUM(B${r + 1}:B${r + 2})` }); });
  return [[['Region', 'Sales'], ...names.map((n, i) => [n, `=B${rowsHit[i]}`])], extra];
};
test('equal steps: the label of the cell that is read decides', () => {
  silent(one(...regions(['North', 'East', 'South', 'West'], [23, 28, 33, 38])));
  const f = only(one(...regions(['North', 'East', 'South', 'West', 'Coast'], [23, 28, 28, 38, 43])), 'odd-one-out', 'B4');
  assert.equal(fixOf(f), 'B33');
  // four regions only, but South shows East's total while the others show their own
  only(one(...regions(['North', 'East', 'South', 'West'], [23, 28, 28, 38])), 'odd-one-out', 'B4');
  // an uneven step that lands on the right heading
  const [rows, extra] = regions(['North', 'East', 'South', 'West', 'Coast'], [23, 28, 33, 39, 43]);
  Object.assign(extra, { A37: 'Shop 2', A38: 'Shop 3', B38: 7, A39: 'Total', B39: '=SUM(B36:B38)' });
  silent(one(rows, extra));
  // three peers and no labels to go by
  const bare = {}; for (let r = 20; r <= 60; r++) bare[`H${r}`] = r;
  silent(one([['=H20'], ['=H25'], ['=H31'], ['=H35']], bare));
});
test('a new level that later cells build on is a decision, not a slip', () => {
  const run12 = (over) => [['Month', 'Rent'], ['m1', 1000], ...Array.from({ length: 11 }, (_, i) => [`m${i + 2}`, i === 5 ? over : `=B${i + 2}`])];
  silent(one(run12(1200)));
  silent(one([['Month', 'Rent'], ['m1', 1000], ...Array.from({ length: 11 }, (_, i) => [`m${i + 2}`, i === 5 ? 1200 : `=B${i + 2}*1.01`])]));
  // across a forecast row, too: the next month grows from the typed one
  silent(one([['', 'Apr', 'May', 'Jun'], ...[2, 3, 4, 5, 6].map((r) => [`l${r}`, 100 + r, r === 4 ? 137 : `=B${r}*1.05`, `=C${r}*1.05`])]));
  // the same typed number where nothing builds on it
  only(one(rents({ 6: 8240 })), 'typed-over', 'D6');
});

test('row totals name the right column and respect what is in it', () => {
  const rows = (head, extra) => [['Name', 'Basic', 'HRA', 'DA', head, 'Gross'], ...[2, 3, 4].map((r) => [`E${r}`, 10000 + r, 4000 + r, 1500 + r, extra + r, `=SUM(B${r}:D${r})`])];
  silent(one(rows('Tax rate', 12)));
  silent(one(rows('Attendance %', 80)));
  silent(one(rows('Days worked', 20)));
  const f = only(one(rows('Bonus', 2000)), 'range-gap', 'F2');
  assert.match(f.title, /leaves out Bonus \(column E\)/);
  assert.equal(f.fix.length, 3);
});
const bills = (last, v, total = 'Total', fmt) => [['Item', 'Amount'], ['Hall', 9000], ['Food', 4500], ['Tickets', 3000], ['Snacks', 900], [last, fmt ? [v, fmt] : v], [total, '=SUM(B2:B5)']];
test('another kind of quantity under the costs', () => {
  for (const [l, v] of [['Students', 45], ['Headcount', 1200], ['No. of guests', 800], ['Hours', 700], ['Tax rate', 800], ['Rooms', 6]]) silent(one(bills(l, v)));
  silent(one(bills('Pass share', 0.6, 'Total', '0%')));
  silent(one(bills('Open since', 45000, 'Total', 'dd/mm/yyyy')));
  silent(one([['Item', 'Amount'], ['Hall', [9000, '"₹"#,##0']], ['Food', [4500, '"₹"#,##0']], ['Snacks', [900, '"₹"#,##0']], ['Hotel', [1200, '"$"#,##0']], ['Total', '=SUM(B2:B4)']]));
  only(one(bills('Staff', 2500)), 'range-gap', 'B7'); // a cost line of the usual size
  only(one(bills('Taxi', 700)), 'range-gap', 'B7');
});
test('a total whose own name narrows it', () => {
  for (const t of ['Claimable', 'Eligible expenses', 'Total taxable', 'Billable', 'Total excluding travel', 'Net of deposits', 'Domestic', 'Total to date', 'Paid so far']) quiet(one(bills('Taxi', 700, t)));
  for (const t of ['Total', 'Total payable', 'Grand total']) only(one(bills('Taxi', 700, t)), 'range-gap', 'B7');
});
test('a type, unit or currency beside the row explains the difference', () => {
  const table = (head, common, own, odd, tail = '') => [['Date', head, 'Qty', 'Rate', 'Amount'], ...[2, 3, 4, 5, 6, 7, 8, 9].map((r) => [`d${r}`, r === 6 ? own : common, 10 + r, 7, r === 6 ? odd : { f: `C${r}*D${r}${tail}`, v: (10 + r) * 7 }])];
  for (const [h, a, b, odd] of [['Type', 'In', 'Out', '=C6-D6'], ['Unit', 'each', 'dozen', '=C6*D6/12'], ['Currency', 'USD', 'INR', '=C6'], ['Pay', 'hourly', 'manager', 118]]) {
    quiet(one(table(h, a, b, odd)));
    if (!String(odd).includes('/12')) assert.equal(loud(one(table(h, a, a, odd))).length, 1, h); // same category: no excuse
  }
  // another row of that category follows the pattern, so the category is no excuse either
  const rows = table('Type', 'In', 'Out', '=C6-D6');
  rows[3][1] = 'Out';
  only(one(rows), 'odd-one-out', 'E6');
  // a row of another type left out of the sum
  silent(one([['Item', 'Type', 'Cost'], ['a', 'Capex', 10], ['b', 'Capex', 12], ['c', 'Capex', 9], ['d', 'Capex', 14], ['e', 'Personal', 11], ['Total', null, '=SUM(C2:C5)']]));
});
test('one customer with a discount is a decision; in a long list it is worth a look', () => {
  const list = (n) => [['Customer', 'Bill', 'Payable'], ...Array.from({ length: n }, (_, i) => [`c${'abcdefghijklmnop'[i]}`, 100 * (i + 3), i === 2 ? '=B4*0.9' : `=B${i + 2}`])];
  quiet(one(list(6)));
  only(one(list(14)), 'odd-one-out', 'C4');
  const part = list(9); part[3][2] = '=B4*15/30';
  quiet(one(part));
});
test('an agreed round sum on a line unlike the others; a typed zero', () => {
  const wages = (rate, typed) => [['Name', 'Days', 'Rate', 'Wages'], ...[2, 3, 4, 5, 6, 7].map((r) => [`n${r}`, 20 + r, r === 5 ? rate : 480 + r, r === 5 ? typed : { f: `B${r}*C${r}`, v: (20 + r) * (480 + r) }])];
  quiet(one(wages(1230, 30000)));
  quiet(one(wages(490, 0)));
  quiet(one(rents({ 5: 7000 })));
  only(one(wages(490, 12310)), 'typed-over', 'D5');
});
test('an amount between 1900 and 2100 is a year only where a heading belongs', () => {
  for (const v of [1950, 2000, 2024]) {
    only(one(bills('Taxi', v)), 'range-gap', 'B7');
    const f = only(one([['Item', 'Cost'], ['Rent', v], ['Power', 1200], ['Phone', 400], ['Water', 900], ['Gas', 700], ['Total', '=SUM(B3:B6)'], ['Average', '=AVERAGE(B2:B6)']]), 'range-gap', 'B7');
    assert.equal(fixOf(f), 'SUM(B2:B6)');
  }
  silent(one([['Budget by year'], ['Item', 2023, 2024, 2025], ['Rent', 900, 900, 950], ['Power', 120, 130, 110], ['Phone', 40, 41, 39], ['Total', '=SUM(B3:B5)', '=SUM(C3:C5)', '=SUM(D3:D5)']]));
  silent(one([['Year', 'a', 'b', 'Sum'], ...[2019, 2020, 2021, 2022].map((y, i) => [y, 5 + i, 6, `=SUM(B${i + 2}:C${i + 2})`])]));
});
test('times and dates never become names', () => {
  const t = 'h:mm', rows = [['Day', 'In', 'Out', 'Break', 'Hours'], ...[2, 3, 4, 5, 6].map((r) => [`d${r}`, [0, t], [0.5, t], [0.04, t], [{ f: r === 4 ? `C${r}-B${r}` : `C${r}-B${r}-D${r}`, v: 0.4 }, t]].map((c) => (Array.isArray(c) && c[0]?.f ? c[0] : c)))];
  rows.push(['Total', null, null, null, '=SUM(E2:E5)']);
  const fs = run(sheet('S', rows), sheet('T', [[null, [0, '[h]:mm']], ['a', [0.3, '[h]:mm']], ['b', [0.4, '[h]:mm']], ['c', [0.2, '[h]:mm']], ['d', [0.2, '[h]:mm']], [null, '=SUM(B2:B4)']]));
  assert.ok(fs.length > 0);
  for (const f of fs) assert.doesNotMatch(f.title + f.detail, /1899|1900/);
});
test('a hidden row left out of a total', () => {
  const s = sheet('S', bills('Taxi', 700));
  s.hiddenRows = new Set([6]);
  quiet(run(s));
});

test('a ratio whose two totals cover the same lines', () => {
  const rows = (den) => [['Date', 'Km', 'Litres', 'Driven', 'Km/L'], ['d2', 100, 30, null, null], ...[3, 4, 5, 6, 7, 8].map((r) => [`d${r}`, 100 * r, 28 + r, `=B${r}-B${r - 1}`, `=D${r}/C${r}`]), ['Total', null, '=SUM(C2:C8)', '=SUM(D3:D8)', `=D9/SUM(${den})`]];
  silent(one(rows('C3:C8')));
  only(one(rows('C3:C7')), 'range-gap', 'E9'); // now the two parts do not match
});
const meter = (f, v, note) => [['Flat', 'Before', 'Now', 'Units'], ...[2, 3, 4, 5, 6, 7, 8].map((r) => [198 + r, 900 * r, 900 * r + 100 + r, { f: `C${r}-B${r}`, v: 100 + r }]).map((r, i) => (i === 3 ? [202, 9950, 122, { f, v }] : r)), ['Total', null, null, '=SUM(D2:D8)'], null, [note]];
test('the pattern plus a typed term, and a repair of the wrong sign', () => {
  quiet(one(meter('C5+10000-B5', 172, null)));
  const f = one(meter('ABS(C5)+B5', 10072, null)).find((q) => q.cell === 'S!D5'); // the pattern would give -9828
  assert.ok(f.confidence < 0.5);
  assert.equal(f.fix, null);
  assert.match(f.note, /opposite sign/);
  // the reverse: the odd one is the negative one, and the repair makes it like the rest
  const rows = meter('B5-C5', -103, null); rows[4][1] = 4500; rows[4][2] = 4603;
  assert.equal(fixOf(only(one(rows), 'odd-one-out', 'D5')), 'C5-B5');
  rows[10][0] = '202 meter was fitted upside down';
  quiet(one(rows)); // a note under the table is about this very row
});
test('a dash between names is no excuse; a bracket is none when other totals take the row in', () => {
  only(one(rents({ 5: '=B5+C5' }, { 5: 'Sponsor - Hill Garage' })), 'odd-one-out', 'D5');
  const rows = [['Shop', 'Cash', 'Card'], ...['Andheri', 'Thane', 'Vashi', 'Pune'].map((n, i) => [n, 100 + i, 200 + i]), ['Nashik (opened 12/9)', 43, 60], ['Total', '=SUM(B2:B6)', '=SUM(C2:C5)']];
  only(one(rows), 'range-gap', 'C7');
  rows[6][1] = null;
  quiet(one(rows));
});
test('the first line of a list is a member when it is made like the others', () => {
  const day = (r) => [45000 + r, 'dd/mm/yyyy'];
  const trip = [['Date', 'What', 'Cost'], [day(1), 'Train', 1400], [day(1), 'Hotel', 1280], [day(2), 'Taxi', 234], [day(2), 'Dinner', 418], ['', 'Sum', '=SUM(C3:C5)']];
  only(one(trip), 'range-gap', 'C6');
  trip[1][1] = 'Opening balance';
  silent(one(trip));
  silent(one(trip.map((r) => r.slice(1)).map((r, i) => (i === 1 ? ['Ventes', 1400] : r)))); // a lone label and figure on top may be the income
  silent(one([['Item', 'Qty', 'Each', 'Cost'], ['Design', 5, 90, '=B2*C2'], ['Print', 3, 40, '=B3*C3'], ['Photos', null, null, 450], ['Fonts', 1, 129, '=B5*C5'], ['Total', null, null, '=SUM(D2:D5)']]));
  only(one([['Item', 'Qty', 'Each', 'Cost'], ['Design', 5, 90, '=B2*C2'], ['Print', 3, 40, '=B3*C3'], ['Photos', null, null, 450], ['Fonts', 1, 129, '=B5*C5'], null, ['Total', null, null, '=SUM(D2:D4)']]), 'range-gap', 'D7');
});

// ---- short runs, first and last cells
test('typed-over in runs of four or five, and in the first or last row', () => {
  for (const n of [4, 5]) for (let k = 2; k <= n + 1; k++) {
    const rows = [['Item', 'Qty', 'Price', 'Total']];
    for (let r = 2; r <= n + 1; r++) rows.push([`item ${r}`, r, 15, r === k ? r * 15 + 4 : { f: `B${r}*C${r}`, v: r * 15 }]);
    only(one(rows), 'typed-over', `D${k}`);
  }
  // far from what the row would give, in the last row: not enough to go on
  silent(one([['Item', 'Qty', 'Price', 'Total'], ...[2, 3, 4, 5].map((r) => [`item ${r}`, r, 15, `=B${r}*C${r}`]), ['Delivery', 1, 15, 400]]));
  silent(one([['x', 'x/L'], [0, 0], ...[3, 4, 5, 6, 7].map((r) => [r, `=A${r}/$A$7`])])); // starts from zero
});
test('a lost $ in short runs, with other settings under the rate', () => {
  const rows = (abs) => [['VAT', [0.18, '0%']], ['Fee', 25], ['Days', 30], null, ['Item', 'Net', 'Tax'], ...[6, 7, 8, 9].map((r) => [`i${r}`, r * 10, `=B${r}*${abs ? 'B$1' : `B${r - 5}`}`])];
  assert.equal(fixOf(only(one(rows(false)), 'drifted-ref', 'C7')), 'B7*B$1');
  silent(one(rows(true)));
});
test('a slip in the last row of a column', () => {
  only(one(priced(6, { 7: '=B7+C7' })), 'odd-one-out', 'D7');
  silent(one([...priced(6), ['Total', null, null, '=SUM(D2:D7)']]));
});
test('totals to date typed without $ are not short totals', () => {
  silent(one([['a', 'b'], ...Array.from({ length: 9 }, (_, i) => [i + 5, `=SUM(A2:A${i + 2})`])]));
});

// ---- text-number
test('a number stored as text inside a total', () => {
  const f = only(one([['Item', 'Cost'], ['a', 10], ['b', '1,250.50'], ['c', 30], ['d', 40], ['Total', '=SUM(B2:B5)']]), 'text-number', 'B3');
  assert.equal(f.fix[0].f, '1250.5');
  assert.ok(f.note);
});
test('text in a table column or a named range that a total reads', () => {
  const rows = [['Item', 'Qty'], ['a', 3], ['b', 4], ['c', '6'], ['d', 7], ['e', 8]];
  const withSum = (f) => { const b = book(sheet('S', rows, { E1: f })); b.tables = [{ name: 'Tb', sheet: 0, ref: 'A1:B6', headerRows: 1, totalsRows: 0, columns: ['Item', 'Qty'] }]; b.names = [{ name: 'Amounts', ref: 'S!$B$2:$B$6', sheet: null }]; return check(detect(b, stub), b.sheets); };
  for (const f of ['=SUM(Tb[Qty])', '=SUM(Tb[[#Data],[Qty]])', '=SUM(tb[qty])', '=SUM(Amounts)', '=SUM(Tb[[Item]:[Qty]])']) assert.equal(only(withSum(f), 'text-number', 'B4').fix[0].f, '6', f);
  silent(withSum('=SUM(Tb[Other])'));
  silent(withSum('=COUNTA(Tb[Item])'));
});
test('codes, phone numbers, headings and dashes are text on purpose', () => {
  silent(one([['Name', 'Phone'], ['a', '09876543210'], ['b', '09876543211'], ['c', '09876543212']]));
  silent(one([['Item', '2024'], ['a', 10], ['b', '-'], ['c', 30], ['d', 'n/a'], ['Total', '=SUM(B1:B5)']]));
  silent(one([['Code', 'Kg'], ['00123', 10], ['00124', 20], ['00125', 30], ['Total', '=SUM(B2:B4)'], ['Of 00123', '=SUMIF(A2:A4,"00123",B2:B4)']]));
});
test('text made by a formula: the fix returns the number, or there is none', () => {
  const rows = (lit, v) => [['a', 'b'], ...[2, 3, 4, 5, 6, 7].map((r) => [r, r > 5 ? { f: `IF(A${r}>9,A${r},"${lit}")`, v: lit } : { f: `IF(A${r}>1,A${r},"${lit}")`, v }]), ['Total', '=SUM(B2:B7)']];
  const f = one(rows('5', 3)).find((q) => q.rule === 'text-number');
  assert.equal(fixOf(f, 'B6'), 'IF(A6>9,A6,5)');
  assert.equal(f.fix.length, 2);
  assert.equal(loud(one(rows('0,00', 3))).length, 0); // leaving out a zero changes nothing
});
test('one mark before three digits: the workbook decides, or nobody does', () => {
  const col = (texts, nums, fmt) => [['Item', 'Cost'], ...[...texts, ...nums.map((n) => (fmt ? [n, fmt] : n))].map((v, i) => [`i${i}`, v]), ['Total', `=SUM(B2:B${1 + texts.length + nums.length})`]];
  const first = (rows) => { const f = one(rows).find((q) => q.rule === 'text-number'); return [f.confidence >= 0.5, f.fix?.[0].f ?? null]; };
  assert.deepEqual(first(col(['1.234'], [1500, 900, 2100])), [true, '1234']); // by size
  assert.deepEqual(first(col(['1.234'], [1.5, 0.9, 2.1])), [true, '1.234']);
  assert.deepEqual(first(col(['12,345'], [15000, 9000, 21000])), [true, '12345']);
  assert.deepEqual(first(col(['Rs. 9,900'], [15000, 9000, 21000])), [true, '9900']);
  assert.deepEqual(first(col(['₹ 9,900'], [15000, 9000, 21000])), [true, '9900']);
  assert.deepEqual(first(col(['9,900 INR'], [15000, 9000, 21000])), [true, '9900']);
  assert.deepEqual(first(col(['5000/-'], [15000, 9000, 21000])), [true, '5000']);
  assert.deepEqual(first(col(['1.234', '2.345,50', '3.100,25'], [40, 700, 60, 90])), [true, '1234']); // by the other texts
  const rows = col(['1.234'], [2, 900, 40]), f = one(rows).find((q) => q.rule === 'text-number');
  assert.ok(f.confidence < 0.5);
  assert.equal(f.fix, null);
  assert.match(f.detail, /1234 or 1\.234/);
});
test('readNumber', () => {
  for (const [t, v] of [['12', 12], [' 1,234.5 ', 1234.5], ['Rs. 9,900.00', 9900], ['₹ 1,09,900', 109900], ['5000/-', 5000], ['Rs 5,00,000/-', 500000], ['99,900.5 INR', 99900.5], ['-€ 12,50', -12.5], ['0,125', 0.125], ['1.234.567', 1234567], ["1'234.50", 1234.5], ['(300)', -300], ['£45', 45], ['₹1,23,456', 123456], ['12%', 0.12], ['5-', -5], ['1\u00a0200', 1200], ['1.234,56', 1234.56], ['-3', -3]]) assert.equal(readNumber(t), v, t);
  for (const t of ['', 'abc', '12 kg', '1-2', '10/12/2024', '3rd', '1.2.3', '-', '1,2', '1.234', '12,345', 'Rs. 9,900', 'Rs.']) assert.equal(readNumber(t), null, t);
});

// ---- double-count
test('a grand total that swallows subtotals', () => {
  const f = only(one([['x', 'y'], ['a', 1], ['b', 2], ['c', 3], ['Subtotal', '=SUM(B2:B4)'], ['d', 4], ['e', 5], ['f', 6], ['Grand total', '=SUM(B2:B8)']]), 'double-count', 'B9');
  assert.equal(fixOf(f), 'SUM(B2:B4,B6:B8)');
});
const works = (last, sum, more = []) => [['Work', 'Cost'], ['Digging', 5], ['Concrete', 7], ['Blocks', 6], ['Carried to summary', '=SUM(B2:B4)'], ['ROOF'], ['Timber', 9], ['Tiles', 8], ['Gutter', 3], [last, `=SUM(${sum})`], ...more];
test('a section total that reaches into the section above is cut back to its own', () => {
  const f = only(one(works('Carried to summary', 'B2:B9')), 'double-count', 'B10');
  assert.equal(fixOf(f), 'SUM(B7:B9)');
  // no shared name, but the summary lists both side by side
  const g = only(one(works('Roof works', 'B2:B9', [null, ['Ground', '=B5'], ['Roof', '=B10']])), 'double-count', 'B10');
  assert.equal(fixOf(g), 'SUM(B7:B9)');
  assert.equal(fixOf(only(one(works('Grand total', 'B2:B9')), 'double-count', 'B10')), 'SUM(B2:B4,B7:B9)'.replace('B7', 'B6'));
  // nothing tells which was meant
  const h = one(works('Sum', 'B2:B9')).find((q) => q.rule === 'double-count');
  assert.equal(h.fix, null);
  assert.match(h.note, /SUM\(B7:B9\).*SUM\(B2:B4,B6:B9\)/);
});
test('SUBTOTAL skips SUBTOTAL; halving and taking out are deliberate', () => {
  silent(one([['x', 'y'], ['a', 1], ['b', 2], ['Subtotal', '=SUBTOTAL(9,B2:B3)'], ['d', 4], ['e', 5], ['Subtotal', '=SUBTOTAL(9,B5:B6)'], ['Grand total', '=SUBTOTAL(9,B2:B7)']]));
  silent(one([['x', 'y'], ['a', 1], ['b', 2], ['Subtotal', '=SUM(B2:B3)'], ['d', 4], ['e', 5], ['Subtotal', '=SUM(B5:B6)'], ['Grand total', '=SUM(B2:B7)/2']]));
  silent(one([['x', 'y'], ['a', 1], ['b', 2], ['c', 2], ['Subtotal', '=SUM(B2:B4)'], ['d', 4], ['e', 5], ['Grand total', '=SUM(B2:B7)-B5']]));
});

// ---- error-value
test('only the root of an error is reported', () => {
  const err = (f, e) => ({ f, v: { error: e } });
  const fs = one([['Item', 'Sales', 'Units', 'Each'], ['a', 10, 2, '=B2/C2'], ['b', 20, 0, err('B3/C3', '#DIV/0!')], ['c', 30, 3, '=B4/C4'], ['Total', null, null, err('SUM(D2:D4)', '#DIV/0!')]]);
  const f = only(fs, 'error-value', 'D3');
  assert.equal(f.fix, null);
  silent(one([['x', { f: 'NA()', v: { error: '#N/A' } }]]));
});
test('a deleted reference is repaired from its neighbours', () => {
  const f = only(one(priced(8, { 5: { f: 'B5*#REF!', v: { error: '#REF!' } } })), 'error-value', 'D5');
  assert.equal(fixOf(f), 'B5*C5');
});

// ---- robustness and speed
test('odd content never throws', () => {
  silent(run(sheet('Empty', []), sheet("It's 1", [['=SUM(', '=Missing!A1', '=[1]X!A1', '=Table1[Total]', true, { f: null, v: { error: '#N/A' } }]])));
  const wb = book(sheet('S', [[1]])); delete wb.names;
  assert.deepEqual(detect(wb, null), []);
});
test('sheet names are kept raw in cell ids', () => {
  const fs = run(sheet("Bob's costs!", [['Item', 'Cost'], ['a', 9], ['b', 9], ['c', 9], ['d', 9], ['Total', '=SUM(B2:B4)']]));
  assert.equal(fs[0].cell, "Bob's costs!!B6");
});
test('50,000 formulas in under 3 seconds', () => {
  const rows = [['q', 'p', 'total', 'running', 'share', 'sum to date']];
  for (let r = 2; r <= 12501; r++) rows.push([r % 7, 2, `=A${r}*B${r}`, r === 2 ? '=C2' : `=D${r - 1}+C${r}`, `=C${r}/C$12502`, `=SUM(C$2:C${r})`]);
  rows.push(['Total', null, '=SUM(C2:C12501)', null, null, null]);
  const s = sheet('S', rows), t = performance.now();
  silent(run(s));
  const ms = performance.now() - t;
  assert.ok(ms < 3000, `${ms} ms`);
});
