// The guides promise specific numbers. Check them against the live examples, and check the built pages.
import test from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { readFileSync, existsSync } from 'node:fs';
import { auditWorkbook } from '../src/index.js';
import { parseA1 } from '../src/formula.js';
import { SAMPLES } from '../web/samples.js';
import { GUIDES } from '../site/guides.mjs';

const book = (sheets) => ({ date1904: false, names: [], warnings: [], sheets: sheets.map((s) => {
  const cells = new Map(); let maxRow = 0, maxCol = 0;
  for (const [a, [v, f, fmt]] of Object.entries(s.cells)) { const { r, c } = parseA1(a); cells.set(a, { r, c, v: f && /^#[A-Z]/.test(v) ? { error: v } : v, f, fmt }); maxRow = Math.max(maxRow, r); maxCol = Math.max(maxCol, c); }
  return { name: s.name, path: '', hidden: false, cells, maxRow, maxCol, merges: [] };
}) });
const WANT = { lastrow: ['range-gap', 64100, 76100], astext: ['text-number', 7225, 8600], copied: ['drifted-ref', { error: '#VALUE!' }, 3636], subtotal: ['double-count', 324000, 162000] };

for (const g of GUIDES) test(`guide: ${g.slug}`, () => {
  const rep = auditWorkbook(book(SAMPLES[g.sample])), [rule, before, after] = WANT[g.sample];
  assert.deepEqual(rep.findings.filter((f) => f.confidence >= 0.7).map((f) => f.rule), [rule]);
  assert.deepEqual([rep.combined.before, rep.combined.after], [before, after]);
  assert.ok(g.title.length <= 65 && g.description.length <= 165, `title ${g.title.length}, description ${g.description.length}`);
});
test('site builds with working links and no way to send a file out', () => {
  execFileSync(process.execPath, ['site/build.mjs', '--url', 'http://you.github.io/offbyrow/'], { cwd: new URL('..', import.meta.url) });
  for (const p of ['', ...GUIDES.map((g) => g.slug + '/')]) {
    const base = new URL(`../dist/${p}`, import.meta.url), html = readFileSync(new URL('index.html', base), 'utf8');
    assert.match(html, /connect-src 'none'/); assert.equal(html.split('https://github.com/ravneets389"').length - 1, 2, `${p}: author link at top and bottom`); assert.ok(html.includes(`rel="canonical" href="https://you.github.io/offbyrow/${p}"`)); assert.ok(!html.includes('<!--'), 'unfilled placeholder');
    for (const [, u] of html.matchAll(/(?:href|src)="(\.[^"]*)"/g)) { const t = new URL(u, base); assert.ok(existsSync(u.endsWith('/') ? new URL('index.html', t) : t), `${p}: ${u}`); }
  }
});
