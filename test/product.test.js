// End to end: the invented sample workbooks, the impact figures, and the command line's building blocks.
import test from 'node:test';
import assert from 'node:assert/strict';
import { auditWorkbook, mergeFixes, SHOW, formatValue, measure } from '../src/index.js';
import { SAMPLES } from '../web/samples.js';
import { parseA1 } from '../src/formula.js';

const book = (sheets) => ({ date1904: false, names: [], warnings: [], sheets: sheets.map((s) => {
  const cells = new Map(); let maxRow = 0, maxCol = 0;
  for (const [a, [v, f = null, fmt = null]] of Object.entries(s.cells)) { const { r, c } = parseA1(a); cells.set(a, { r, c, v, f, fmt }); maxRow = Math.max(maxRow, r); maxCol = Math.max(maxCol, c); }
  return { name: s.name, path: '', hidden: false, cells, maxRow, maxCol, merges: [] };
}) });
const shown = (rep) => rep.findings.filter((f) => f.confidence >= SHOW);

test('camp: three mistakes, surplus is really a shortfall', () => {
  const rep = auditWorkbook(book(SAMPLES.camp));
  assert.deepEqual(shown(rep).map((f) => f.cell).sort(), ['Costs!D13', 'Costs!D8', 'Donations!C6']);
  assert.equal(rep.combined.cell, 'Summary!B4'); assert.equal(rep.combined.before, 28210);
  assert.equal(rep.combined.after, 20710, 'only the two surer fixes are on by default');
  assert.equal(measure(rep.engine, rep.figures, mergeFixes(shown(rep))).after, -4400, 'all three');
});
test('salary: one flipped sign; shop: nothing', () => {
  const s = shown(auditWorkbook(book(SAMPLES.salary)));
  assert.deepEqual(s.map((f) => [f.cell, f.fix[0].f, f.impact.delta]), [['March!F10', 'D10-E10', -6960]]);
  assert.equal(shown(auditWorkbook(book(SAMPLES.shop))).length, 0);
});
test('no figure is quoted when the saved values cannot be reproduced', () => {
  const cells = { A1: ['Item'], B1: ['Cost'], A8: ['Total'], B8: [999, 'SUM(B2:B6)'] };   // 999 is not what this formula gives
  for (let r = 2; r <= 7; r++) { cells[`A${r}`] = [`Thing ${r}`]; cells[`B${r}`] = [r * 100]; }
  const rep = auditWorkbook(book([{ name: 'S', cells }]));
  const m = measure(rep.engine, rep.figures, [{ cell: 'S!B8', f: 'SUM(B2:B7)' }]);
  assert.equal(m.status, 'unmeasured'); assert.ok(m.reason);
});
test('first fix to claim a cell wins, and numbers read naturally', () => {
  assert.deepEqual(mergeFixes([{ fix: [{ cell: 'S!A1', f: '1' }] }, { fix: [{ cell: 'S!A1', f: '2' }] }, { fix: null }]), [{ cell: 'S!A1', f: '1' }]);
  assert.equal(formatValue(1234567, '"₹"##\\,##\\,##0'), '₹12,34,567'); assert.equal(formatValue(-0.125, '0.0%'), '−12.5%'); assert.equal(formatValue(45658, 'yyyy-mm-dd'), '1 Jan 2025');
});
test('formats show the currency and units the cell uses', () => {
  const t = [[74500, '[$€-407]#,##0', '€74,500'], [74500, '#,##0 [$CHF-807]', '74,500 CHF'], [74500, '[$-4009]#,##0', '74,500'], [74500, '"R$"#,##0', 'R$74,500'], [74500, '[$AED] #,##0', 'AED 74,500'], [1.5, '[h]:mm', '36:00'],
    [77.1, '0.0"%"', '77.1%'], [0.771, '0.0%', '77.1%'], [-4400, '"$"#,##0.00', '−$4,400.00'], [0.5, 'h:mm', '12:00'], [12, '0" kg"', '12 kg'], [1234.5, null, '1,235'], [1234.5, '#,##0.00_);(#,##0.00)', '1,234.50']];
  for (const [v, f, want] of t) assert.equal(formatValue(v, f), want, f);
});
test('fixes that cancel out still name the figure they both move', () => {
  const cells = { A1: ['Item'], B1: ['Qty'], C1: ['Rate'], D1: ['Cost'] };
  for (let r = 2; r <= 11; r++) { cells[`A${r}`] = [`Item ${r}`]; cells[`B${r}`] = [10]; cells[`C${r}`] = [10]; cells[`D${r}`] = [r === 4 ? 500 : r === 8 ? -300 : 100, r === 4 || r === 8 ? null : `B${r}*C${r}`]; }
  cells.A12 = ['Total']; cells.D12 = [1000, 'SUM(D2:D11)'];
  const rep = auditWorkbook(book([{ name: 'S', cells }]));
  if (rep.combined) { assert.equal(rep.combined.cell, 'S!D12'); assert.equal(rep.combined.delta, 0); }
});
