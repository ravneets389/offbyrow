import test from 'node:test';
import assert from 'node:assert/strict';
import { parse, print, toR1C1, translate, refs, colName, colNum } from '../src/formula.js';

test('round-trips formulas', () => {
  for (const f of ['SUM(A1:A10)', "'My Sheet'!$B$2*2", 'IF(A1<>"",A1/B1,0)', 'A1+B1*C1', '(A1+B1)*C1', '-A1^2', 'A1-(B1-C1)', '10%*A1', 'SUM(A:A,3:4)',
    'IF(A1,,2)', '"He said ""hi"""', '{1,2;3,-4}', '#REF!+1', 'LOG10(A1)', 'Table1[[#This Row],[Qty]]*2', '[1]Sheet1!A1+2', 'SUM((A1:A2,C1))', 'TaxRate*B2', "'O''Brien'!A1", 'A1&" "&B1', 'A1:INDEX(A:A,5)', 'NOW()'])
    assert.equal(print(parse(f)), f);
});
test('precedence matches Excel', () => {
  const v = (n) => n.k === 'num' ? n.v : n.k === 'un' ? -v(n.x) : n.k === 'pct' ? v(n.x) / 100 : n.k === 'paren' ? v(n.x) : { '+': (a, b) => a + b, '-': (a, b) => a - b, '*': (a, b) => a * b, '/': (a, b) => a / b, '^': (a, b) => a ** b }[n.op](v(n.l), v(n.r));
  assert.equal(v(parse('-2^2')), 4); assert.equal(v(parse('2^3^2')), 64); assert.equal(v(parse('10-4-3')), 3); assert.equal(v(parse('2+3*4')), 14); assert.equal(v(parse('50%*4')), 2);
});
test('copied formulas have the same relative form', () => {
  assert.equal(toR1C1(parse('B2*$C$1'), 2, 4), toR1C1(parse('B9*$C$1'), 9, 4));
  assert.notEqual(toR1C1(parse('B2*C1'), 2, 4), toR1C1(parse('B9*C1'), 9, 4));
  assert.equal(print(translate(parse('SUM(B2:B$9)*$A$1'), 1, 1)), 'SUM(C3:C$9)*$A$1');
  assert.equal(print(translate(parse('A1'), -1, 0)), '#REF!');
});
test('refs, columns and names', () => {
  assert.deepEqual(refs(parse('SUM(B9:A1)+Data!C3')).map((x) => [x.sheet, x.r1, x.c1, x.r2, x.c2]), [[null, 1, 1, 9, 2], ['Data', 3, 3, 3, 3]]);
  for (const n of [1, 26, 27, 702, 703, 16384]) assert.equal(colNum(colName(n)), n);
  assert.equal(parse('ABC').k, 'name'); assert.equal(parse('XFE1').k, 'name'); assert.throws(() => parse('SUM(A1')); assert.throws(() => parse('A1 B'.replace(' B', ' )')));
});
