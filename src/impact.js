// The point of the project: how far does the bottom line move when a mistake is fixed?
import { a1 } from './formula.js';

export function splitId(id) { const i = id.lastIndexOf('!'); return { sheet: id.slice(0, i), addr: id.slice(i + 1) }; }
const TOTALISH = /\b(grand|total|net|balance|profit|surplus|deficit|payable|due|cost|revenue|income|closing|overall|final|result|amount|npv|irr|average|score|kul|sum)\b|कुल|ਕੁੱਲ/i;
const isText = (c) => c && c.f === null && typeof c.v === 'string' && /\p{L}/u.test(c.v);

/** Words that describe a cell: the nearest text to its left, else the nearest text above it. */
export function labelOf(workbook, id) {
  const { sheet, addr } = splitId(id);
  const s = workbook.sheets.find((x) => x.name === sheet), cell = s?.cells.get(addr);
  const m = /^([A-Z]+)(\d+)$/.exec(addr);
  if (!s || !m) return { row: null, col: null, text: addr };
  const r = +m[2], c = cell?.c ?? [...m[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  let row = null, col = null;
  for (let k = c - 1; k >= 1 && k >= c - 40 && !row; k--) { const x = s.cells.get(a1(r, k)); if (isText(x)) row = clean(x.v); }
  for (let k = r - 1; k >= 1 && k >= r - 400 && !col; k--) { const x = s.cells.get(a1(k, c)); if (isText(x)) col = clean(x.v); }
  const plain = /^(amount|total|value|figure|price|cost|sum)?s?$/i.test(col ?? '');
  return { row, col, text: row && col && !plain ? `${row}, ${col}` : row ?? col ?? addr };
}
const clean = (t) => { const s = t.replace(/\s+/g, ' ').trim().replace(/[:：]$/, ''); return s.length > 48 ? s.slice(0, 47) + '…' : s; };

/** Final figures: numeric formulas that nothing else reads, most bottom-line-looking first. */
export function finalFigures(workbook, engine) {
  const { values, trusted } = engine.baseline();
  const out = [];
  for (const s of workbook.sheets) for (const [addr, cell] of s.cells) {
    if (cell.f === null) continue;
    const id = `${s.name}!${addr}`;
    const v = values.get(id);
    if (typeof v !== 'number' && !(v && typeof v === 'object')) continue;
    if (engine.dependents(id).size) continue;
    out.push({ cell: id, value: v, fmt: cell.fmt, trusted: trusted.has(id), hidden: s.hidden, r: cell.r, c: cell.c });
  }
  // Reach (how much of the workbook feeds it) says more than position does; labels break ties.
  const reach = new Map();
  const scored = out.length > 3000 ? out.slice(-3000) : out;
  for (const o of scored) {
    const seen = new Set([o.cell]), stack = [o.cell];
    while (stack.length && seen.size < 2000) for (const p of engine.precedents(stack.pop())) if (!seen.has(p)) { seen.add(p); stack.push(p); }
    reach.set(o.cell, seen.size - 1);
  }
  const most = Math.max(1, ...reach.values());
  for (const o of scored) {
    const l = labelOf(workbook, o.cell);
    o.label = l.text;
    const words = `${l.row ?? ''} ${l.col ?? ''}`;
    o.reach = reach.get(o.cell);
    o.score = Math.log1p(o.reach) / Math.log1p(most) + (TOTALISH.test(words) ? 0.35 : 0) + (/grand|overall|\bnet\b|final|closing|left over|remaining|surplus|shortfall|balance|profit/i.test(words) ? 0.2 : 0)
      - (o.fmt?.includes('%') ? 0.15 : 0) - (/\b(check|diff(erence)?|variance|error|previous|last (year|month)|prior)\b/i.test(words) ? 0.6 : 0) - (o.hidden ? 0.5 : 0);
  }
  return scored.sort((a, b) => b.score - a.score || (a.cell < b.cell ? -1 : 1));
}

const isErr = (v) => v !== null && typeof v === 'object';
const toEdits = (fix) => fix.map(({ cell, f }) => ({ cell, f }));

/**
 * What changes if these fixes are applied. `figures` comes from finalFigures().
 * `prefer` names the figure to report on, even if the fixes happen to cancel out there.
 */
export function measure(engine, figures, fix, prefer = null) {
  const { values, trusted, untrusted } = engine.baseline();
  if (!fix?.length) return { status: 'unmeasured', reason: 'There is no automatic fix to test.' };
  let changed;
  try { changed = engine.whatIf(toEdits(fix)); } catch (e) { return { status: 'unmeasured', reason: `Could not recalculate: ${e.message}` }; }
  const shaky = changed.untrusted ?? new Map();   // reliable before the fix, not after it
  const hit = figures.filter((o) => changed.has(o.cell));
  const base = { changedCells: changed.size, figuresMoved: hit.length };
  const no = (reason) => ({ status: 'unmeasured', reason, ...base });
  if (!changed.size) {
    if (fix.some((x) => isErr(values.get(x.cell)))) return no('This cell already shows an error, which hides the effect. Fix the error first.');
    const blocked = fix.find((x) => untrusted.has(x.cell) || shaky.has(x.cell));
    if (blocked) return no(untrusted.get(blocked.cell) ?? shaky.get(blocked.cell));
    return { status: 'measured', latent: true, cell: null, before: null, after: null, delta: 0, pct: 0, ...base };
  }
  // A fix that breaks a figure is not a fix we can vouch for.
  if (hit.some((o) => trusted.has(o.cell) && !isErr(values.get(o.cell)) && isErr(changed.get(o.cell)))) return no('The suggested fix would cause an error elsewhere.');
  // Only quote a figure we reproduced exactly before touching anything.
  const sound = (o) => trusted.has(o.cell) && !shaky.has(o.cell) && !isErr(changed.get(o.cell));
  let pick = (prefer && figures.find((o) => o.cell === prefer && sound(o))) ?? hit.find(sound);
  if (!pick && !hit.length) {
    // Nothing final reads this cell, so the cell itself is the result. Typed values count as reproduced.
    const own = fix.find((x) => changed.has(x.cell) && !untrusted.has(x.cell) && !shaky.has(x.cell) && !isErr(changed.get(x.cell)));
    if (own) pick = { cell: own.cell, label: null, fmt: null };
  }
  if (!pick) return no(hit.map((o) => untrusted.get(o.cell) ?? shaky.get(o.cell)).find(Boolean) ?? 'The cells involved could not be recalculated reliably.');
  const before = values.get(pick.cell), after = changed.has(pick.cell) ? changed.get(pick.cell) : before;
  const num = typeof before === 'number' && typeof after === 'number';
  return {
    status: 'measured', latent: false, cell: pick.cell, label: pick.label, fmt: pick.fmt, before, after,
    delta: num ? after - before : null,
    pct: num ? (before === 0 ? null : (after - before) / Math.abs(before)) : null,
    ...base,
  };
}

/** One headline for several fixes: the most important figure that any of them moves. */
export function headline(engine, figures, findings, fix) {
  const touched = new Set(findings.map((f) => f.impact?.cell).filter(Boolean));
  const best = figures.find((o) => touched.has(o.cell));
  return measure(engine, figures, fix, best?.cell ?? null);
}

/** Ranking: how sure we are, times how much it matters. */
export function severity(finding) {
  const i = finding.impact;
  let weight = 0.15;
  if (i.status === 'measured' && !i.latent) {
    if (i.delta === null || i.pct === null) weight = 1;
    else weight = 0.2 + 0.8 * Math.min(1, Math.log1p(Math.abs(i.pct) * 100) / Math.log(101));
  } else if (i.status === 'unmeasured') weight = 0.3;
  return finding.confidence * weight;
}
