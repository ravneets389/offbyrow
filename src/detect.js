// Finds likely mistakes in a workbook by looking for cells that break the habits of the cells around them.
//
// The idea: people build tables by copying a formula along a row or down a column, so neighbouring formulas are "the same" once
// written relative to their own cell (toR1C1). A cell that differs is only interesting when NEITHER its row NOR its column explains it.
// Everything here is a heuristic. Confidence is meant literally: 0.8 = right about four times in five.
import { parse, print, toR1C1, translate, mapAst, walk, refs, a1, parseA1 } from './formula.js';

const W = 16385; // key = row * W + column
const key = (r, c) => r * W + c;
const MIN_CONFIDENCE = 0.3;

const AGG = new Set(['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA', 'SUBTOTAL', 'SUMPRODUCT', 'SUMIF', 'SUMIFS', 'COUNTIF', 'COUNTIFS', 'AVERAGEIF', 'AVERAGEIFS', 'MEDIAN', 'STDEV', 'STDEV.S', 'STDEV.P', 'STDEVP', 'VAR', 'PRODUCT', 'SUMSQ', 'AVERAGEA']);
const MULTI = new Set(['SUMPRODUCT', 'SUMIF', 'SUMIFS', 'COUNTIF', 'COUNTIFS', 'AVERAGEIF', 'AVERAGEIFS']); // ranges must stay the same size
const ADDS = new Set(['SUM', 'SUBTOTAL', 'SUMPRODUCT', 'SUMIF', 'SUMIFS']);
const SUMMARY = new Set([...AGG, 'LARGE', 'SMALL', 'PERCENTILE', 'QUARTILE', 'MODE', 'AGGREGATE']);
const LOOKUP = new Set(['VLOOKUP', 'HLOOKUP', 'LOOKUP', 'MATCH', 'INDEX', 'XLOOKUP', 'XMATCH', 'RANK', 'RANK.EQ', 'RANK.AVG', 'PERCENTRANK', 'SUMIF', 'SUMIFS', 'COUNTIF', 'COUNTIFS', 'AVERAGEIF', 'AVERAGEIFS']);
const DO_WORD = {
  SUM: ['adds up', 'total'], AVERAGE: ['averages', 'average'], MIN: ['takes the lowest of', 'minimum'], MAX: ['takes the highest of', 'maximum'],
  COUNT: ['counts', 'count'], COUNTA: ['counts', 'count'], COUNTIF: ['counts', 'count'], COUNTIFS: ['counts', 'count'], MEDIAN: ['takes the median of', 'median'],
};

const NOT_ADDITIVE = /\b(average|avg|mean|median|percent(age)?|pct|rates?|ratio|prices?|cost per|per|margin|yields?|years?|yr|dates?|codes?|id|ids|index|growth|yoy|factor|min|max|minimum|maximum|std|stdev|deviation|variance|version|phone|tel|fax|zip|postcode|pin|account|acct|ref|reference|number|no|nr|durchschnitt|mittelwert|satz|jahr|preis|anteil)\b|%/i;
const TOTALISH = /\b(sub-?\s?totals?|grand|totals?|sum|summe|gesamt|zwischensumme|gross|net|balance|overall|cumulative|ytd)\b|कुल|ਕੁੱਲ/i;
const SEPARATE = /\b(opening|closing|cash in hand|in hand|at bank|deposits?|refundable|advances?|loans?|reserves?|entitled|entitlement|allowed|brought|carried|b\/f|c\/f|previous|prior|last|budget|target|plan|forecast|actual|variance|diff(erence)?|memo|notes?|of which|less|limit|check|control|revenues?|sales|turnover|income|umsatz|population|starting|initial|beginning)\b|\b(saldo|solde|vortrag|übertrag|anfangsbestand|einnahmen|erlöse|ventes|recettes|chiffre d'affaires|receitas?|vendas|ingresos|ventas|ricavi|entrate|incasso)\b|繰越|前月|前期|売上|収入|予算|期初|余额|余額|收入|销售|銷售|पिछला|शेष|बिक्री|आय/i;

/** @returns {import('../docs/CONTRACT.md').Finding[]} */
export function detect(workbook, engine) {
  const book = buildBook(workbook, engine);
  const found = [];
  for (const S of book.sheets) {
    for (const rule of [patterns, strides, totals, doubleCounts, drifts, textNumbers, errors]) {
      try { rule(book, S, found); } catch (e) { if (book.strict) throw e; /* one odd sheet must not hide the rest */ }
    }
  }
  return merge(book, found);
}

// ---------------------------------------------------------------------------------------------------------------- model

function buildBook(workbook, engine) {
  const book = { sheets: [], byName: new Map(), names: workbook.names ?? [], tables: workbook.tables ?? [], strict: !!workbook.strict, engine };
  let needValues = false;
  for (const s of workbook.sheets) {
    const S = { name: s.name, hidden: s.hidden, hiddenRows: s.hiddenRows, hiddenCols: s.hiddenCols, g: new Map(), book, formulas: [], textRows: new Map(), textCols: new Map(), rowsAt: new Map(), colsAt: new Map() };
    const arrays = [];
    for (const [addr, cell] of s.cells) {
      const p = cell.r ? cell : parseA1(addr);
      if (!p) continue;
      const x = { r: p.r, c: p.c, f: cell.f ?? null, v: cell.v ?? null, fmt: cell.fmt ?? null, ast: null, rc: null, t: '', S };
      if (cell.arr) arrays.push(cell.arr);
      if (x.f !== null) {
        x.t = 'f';
        try { x.ast = parse(x.f); x.rc = toR1C1(x.ast, x.r, x.c); } catch { x.ast = null; x.rc = `raw ${x.r},${x.c}`; }
        if (cell.arr) x.rc = `{${x.rc}}`;
        S.formulas.push(x);
        if (x.v === null) needValues = true;
      } else if (typeof x.v === 'number') x.t = 'n';
      else if (typeof x.v === 'string') { if (x.v.trim() === '') continue; x.t = 's'; }
      else if (typeof x.v === 'boolean') x.t = 'b';
      else if (x.v && x.v.error) x.t = 'e';
      else continue;
      S.g.set(key(x.r, x.c), x);
    }
    // Every cell of a multi-cell array formula is computed, though only the anchor carries the text.
    for (const ref of arrays) {
      const [a, b] = ref.split(':').map(parseA1);
      if (!a || !b || (b.r - a.r + 1) * (b.c - a.c + 1) > 50000) continue;
      for (let r = a.r; r <= b.r; r++) for (let c = a.c; c <= b.c; c++) { const x = S.g.get(key(r, c)); if (x && x.t !== 'f') { x.t = 'f'; x.rc = `{array ${ref}}`; x.member = true; } }
    }
    for (const x of S.g.values()) {
      push(S.rowsAt, x.c, x); push(S.colsAt, x.r, x);
      if (x.t === 's' && /\p{L}/u.test(x.v)) { push(S.textRows, x.c, x.r); push(S.textCols, x.r, x.c); }
    }
    for (const l of S.rowsAt.values()) l.sort((p, q) => p.r - q.r);
    for (const l of S.colsAt.values()) l.sort((p, q) => p.c - q.c);
    for (const l of S.textRows.values()) l.sort((p, q) => p - q);
    for (const l of S.textCols.values()) l.sort((p, q) => p - q);
    S.formulas.sort((p, q) => p.r - q.r || p.c - q.c);
    book.sheets.push(S);
    book.byName.set(s.name.toLowerCase(), S);
  }
  // Files written by other programs may carry no saved results; use our own then.
  if (needValues && engine?.baseline) {
    try {
      const { values } = engine.baseline();
      for (const S of book.sheets) for (const x of S.formulas) if (x.v === null) x.v = values.get(id(x)) ?? null;
    } catch { /* patterns still work without values */ }
  }
  indexUses(book);
  return book;
}

/** Table references (Sales[Qty]) and range names, as the boxes they stand for. */
function namedRefs(book, x) {
  const out = [];
  if (!book.tables.length && !book.names.length) return out;
  walk(x.ast, (n, parent) => {
    if (n.k === 'struct') { const b = tableBox(book, x, n.text); if (b) out.push({ ...b, node: n, parent }); }
    if (n.k !== 'name') return;
    const k = n.v.toLowerCase(), def = book.names.find((d) => d.name.toLowerCase() === k);
    if (!def) { const b = tableBox(book, x, `${n.v}[]`); if (b) out.push({ ...b, node: n, parent }); return; }
    try { const r = refs(parse(def.ref)); if (r.length === 1 && r[0].sheet && (r[0].node.k === 'ref' || r[0].node.k === 'range')) out.push({ ...r[0], node: n, parent }); } catch { /* not a plain range */ }
  });
  return out;
}
function tableBox(book, x, text) {
  const m = /^([^[\]]*)\[([^]*)\]$/.exec(text);
  if (!m) return null;
  const t = book.tables.find((q) => q.name.toLowerCase() === m[1].toLowerCase()), T = t && book.sheets[t.sheet];
  if (!T) return null; // a table's own [@Qty] stays on its row and never adds up a column
  const [a, b] = t.ref.split(':').map(parseA1), box = { sheet: T.name, r1: a.r + t.headerRows, r2: b.r - t.totalsRows, c1: a.c, c2: b.c };
  const inner = m[2].replace(/^\[#Data\]\s*,\s*/i, '').trim();
  if (inner === '' || /^#Data$/i.test(inner)) return box;
  if (/^@|#/.test(inner.replace(/'./g, ''))) return null;
  const col = (c) => { const k = t.columns.findIndex((q) => q.toLowerCase() === c.replace(/'(.)/g, '$1').toLowerCase()); return k < 0 ? null : a.c + k; };
  const span = /^\[((?:[^\]']|'.)*)\](?::\[((?:[^\]']|'.)*)\])?$/.exec(inner);
  const c1 = col(span ? span[1] : inner), c2 = span?.[2] !== undefined ? col(span[2]) : c1;
  return c1 === null || c2 === null ? null : { ...box, c1: Math.min(c1, c2), c2: Math.max(c1, c2) };
}

/** Who reads what: single references by cell, and ranges fed to totals by column and by row. */
function indexUses(book) {
  for (const S of book.sheets) { S.readBy = new Map(); S.aggByCol = new Map(); S.aggByRow = new Map(); S.aggWide = []; }
  for (const S of book.sheets) for (const x of S.formulas) {
    if (!x.ast) continue;
    x.refs = [...refs(x.ast), ...namedRefs(book, x)];
    for (const q of x.refs) {
      const T = q.sheet ? book.byName.get(q.sheet.toLowerCase()) : S;
      if (!T) continue;
      if (q.node.k === 'ref') { push(T.readBy, key(q.r1, q.c1), x); continue; }
      const e = { r1: q.r1, r2: q.r2, c1: q.c1, c2: q.c2, x };
      if (q.c2 === q.c1) push(T.aggByCol, q.c1, e);
      else if (q.r2 === q.r1) push(T.aggByRow, q.r1, e);
      else T.aggWide.push(e);
    }
  }
}

function push(m, k, v) { const l = m.get(k); if (l) l.push(v); else m.set(k, [v]); }
const id = (x) => `${x.S.name}!${a1(x.r, x.c)}`;
const at = (S, r, c) => S.g.get(key(r, c));
const isErr = (v) => v !== null && typeof v === 'object';
const numeric = (x) => !!x && (x.t === 'n' || (x.t === 'f' && (typeof x.v === 'number' || x.v === null)));
const isTime = (x) => !!x?.fmt && !/[#]/.test(bareFmt(x.fmt)) && (/[hs]/i.test(bareFmt(x.fmt)) || /\[(h+|m+|s+)\]/i.test(x.fmt)) && !/[yd]/i.test(bareFmt(x.fmt));
const isDate = (x) => !!x?.fmt && /[ymd]/i.test(bareFmt(x.fmt)) && !/[#0]/.test(bareFmt(x.fmt)) && !isTime(x);
/** What sort of figure is this, as far as its format tells? */
const kindOf = (x) => (isPct(x) ? 'percent' : isDate(x) ? 'date' : isTime(x) ? 'time' : 'number');
const CURRENCY_SIGN = /[₹$€£¥₦₨₱₩৳฿]|R\$|\b(?:Rs|INR|USD|EUR|GBP|CHF|AED|CAD|AUD|BRL|THB)\b/;
const moneyOf = (x) => { const m = x?.fmt && CURRENCY_SIGN.exec(x.fmt.replace(/\[\$([^\]-]*)[^\]]*\]/g, '$1').replace(/["\\]/g, '')); return m ? m[0] : null; };
const isPct = (x) => !!x?.fmt && x.fmt.includes('%');
const bareFmt = (f) => f.replace(/"[^"]*"|\\.|\[[^\]]*\]|general/gi, '');
const clamp = (x) => Math.round(Math.max(0, Math.min(0.93, x)) * 100) / 100;

// Rows and columns are symmetrical. An axis walks along "i" on a fixed "line"; V walks down a column, H walks along a row.
const V = { name: 'V', at: (S, i, l) => at(S, i, l), i: (x) => x.r, l: (x) => x.c, cells: (S) => S.rowsAt, word: 'row', line: 'column', agg: 'aggByCol', lo: 'r1', hi: 'r2', llo: 'c1', lhi: 'c2', pos: 'r', abs: 'absR', name1: (i) => `row ${i}` };
const H = { name: 'H', at: (S, i, l) => at(S, l, i), i: (x) => x.c, l: (x) => x.r, cells: (S) => S.colsAt, word: 'column', line: 'row', agg: 'aggByRow', lo: 'c1', hi: 'c2', llo: 'r1', lhi: 'r2', pos: 'c', abs: 'absC', name1: (i) => `column ${a1(1, i).slice(0, -1)}` };
V.other = H; H.other = V;

// --------------------------------------------------------------------------------------------------------------- labels

const clean = (t, n = 26) => { const s = String(t).replace(/\s+/g, ' ').trim().replace(/[:：=\s]+$/, ''); return s.length > n ? `${s.slice(0, n - 1).trim()}…` : s; };
function below(list, v) { // last element < v
  if (!list) return null;
  let lo = 0, hi = list.length;
  while (lo < hi) { const m = (lo + hi) >> 1; if (list[m] < v) lo = m + 1; else hi = m; }
  return lo ? list[lo - 1] : null;
}
function rowLabel(S, r, c) {
  const k = below(S.textCols.get(r), c);
  if (k === null || c - k > 40) return null;
  // "Eggs | dozen | 5 | 60": the name says more than the unit, so step over texts from a column that keeps repeating itself.
  for (let j = k; j >= 1 && k - j < 8; j--) {
    const y = S.g.get(key(r, j));
    if (!y) break;
    if (y.t === 's' && /\p{L}/u.test(y.v) && !repeats(S, j, r)) return y.v;
  }
  return S.g.get(key(r, k)).v;
}
/** Is this a column of categories (In, Out, In, In) rather than names? */
function repeats(S, c, r) {
  const block = r >> 5, k = key(block, c);
  S.repeating ??= new Map();
  if (!S.repeating.has(k)) {
    const seen = new Set();
    let n = 0;
    for (let i = Math.max(1, block * 32 - 8); i < block * 32 + 40; i++) { const y = at(S, i, c); if (y && y.t === 's') { n++; seen.add(norm(y.v)); } }
    S.repeating.set(k, n >= 4 && seen.size <= n * 0.7);
  }
  return S.repeating.get(k);
}
function colLabel(S, r, c) {
  const x = topOfBlock(S, r, c);
  if (x) return x;
  const k = below(S.textRows.get(c), r);
  return k !== null && r - k <= 2000 ? S.g.get(key(k, c)).v : null;
}
/** A year or a date can be a column heading too. */
function topOfBlock(S, r, c) {
  const k = below(S.textRows.get(c), r) ?? 0;
  for (let i = k + 1; i < Math.min(r, k + 4); i++) {
    const x = at(S, i, c);
    if (x) return (isYear(x) || isDate(x)) && headerLike(S, x, V) ? showHeader(x) : null;
  }
  return null;
}
const showHeader = (x) => {
  if (!isDate(x)) return String(x.v);
  const d = new Date(Date.UTC(1899, 11, 30) + Math.round(x.v) * 864e5);
  return d.toLocaleDateString('en-GB', { month: 'short', year: 'numeric', timeZone: 'UTC' });
};
const isYear = (x) => !!x && typeof x.v === 'number' && Number.isInteger(x.v) && x.v >= 1900 && x.v <= 2100;

/**
 * Is this number a heading (2019 | 2020 | 2021, or 1 | 2 | 3, or a date) rather than data? Its value alone never decides: a cost of
 * 2,000 is not a year. It must stand at the head of its line, and the cells beside it or the lack of any other heading must agree.
 */
function headerLike(S, x, axis) {
  if (!x) return false;
  if (x.t === 's' || x.t === 'b') return true;
  if (typeof x.v !== 'number' || x.v < 1) return false;
  const i = axis.i(x), l = axis.l(x), prev = axis.at(S, i - 1, l);
  if (numeric(prev)) return false;
  const p = axis.at(S, i, l - 1), q = axis.at(S, i, l + 1);
  if (isDate(x)) return !isDate(axis.at(S, i + 1, l));
  if (isYear(x)) {
    const own = axis === V ? rowLabel(S, x.r, x.c) : below(S.textRows.get(x.c), x.r) !== null ? S.g.get(key(below(S.textRows.get(x.c), x.r), x.c)).v : null;
    if (own && /\b(years?|yr|fy|jahr|season|financial)\b/i.test(own)) return true;
    if ([p, q].some((y) => isYear(y) && Math.abs(y.v - x.v) === 1)) return true;
    return !textBefore(S, x, axis) && !isYear(axis.at(S, i + 1, l)) && !numeric(p) && !numeric(q); // the only heading this line has
  }
  // Counting up across the other direction: 1, 2, 3...
  if (textBefore(S, x, axis)) return false;
  const steps = [numeric(p) && x.v - p.v, numeric(q) && q.v - x.v].filter((d) => typeof d === 'number');
  return steps.length > 0 && steps.every((d) => d === 1) && Number.isInteger(x.v) && x.v <= 60;
}
/** Is there a heading in words further up this column (or left in this row)? */
const textBefore = (S, x, axis) => below((axis === V ? S.textRows.get(x.c) : S.textCols.get(x.r)), axis.i(x)) !== null;

/** Name the thing in a cell: its row label, falling back on its column heading. */
function where(x) {
  const row = rowLabel(x.S, x.r, x.c), col = colLabel(x.S, x.r, x.c);
  return { row: row && clean(row), col: col && clean(col), addr: a1(x.r, x.c) };
}
function called(x, n = 40) {
  const w = where(x);
  const s = w.row && w.col && w.row !== w.col && w.row.length + w.col.length + 2 <= n ? `${w.row}, ${w.col}` : w.row ?? w.col;
  return s ? `${clean(s, n)} (${w.addr})` : w.addr;
}
const title70 = (s) => (s.length < 70 ? s : `${s.slice(0, 68).trim()}…`);
const list = (cells, n = 4) => {
  const s = cells.slice(0, n).map((x) => a1(x.r, x.c));
  return cells.length > n ? `${s.join(', ')} and ${cells.length - n} more` : s.length > 1 ? `${s.slice(0, -1).join(', ')} and ${s.at(-1)}` : s[0];
};
const short = (f, n = 60) => `=${f.length > n ? `${f.slice(0, n - 1)}…` : f}`;

/** Below what is shown by default: worth keeping, not worth interrupting anyone for. */
const QUIET = 0.45;
const QUALIFIER = /\b(excused|damaged|vacant|empty|lump|waived?|adjust\w*|manual\w*|one-?off|special|agreed|fixed|pro[ -]?rata|discount\w*|estimated?|est|from|until|since|joined|left|mid|part|partial|half|override|correct(ed|ion)|exempt|free|provisional|actual|excl\w*|except|without|only|manager|director|owner|salaried|contract\w*|staff rate|loyal\w*|concession\w*|subsid\w*|cancel\w*|refund\w*)\b/i;
const ASIDE = /[([{*†‡§^]|(?:\s[-–—]|[,;:])\s(?=[\p{Ll}\d])/u; // "Hall - see note", but not "Sponsor - Hill Garage"

/** Does this label carry a qualifier that most of its peers' labels lack: "Room 4 (vacant)", "Asha - joined 15 May"? */
function qualified(own, peers) {
  if (!own) return false;
  const known = peers.filter(Boolean), rare = (re) => re.test(own) && known.filter((p) => re.test(p)).length < Math.max(1, known.length / 3);
  return rare(ASIDE) || rare(QUALIFIER);
}
/** The sheet itself explains the exception: in the label of the row (or column), or in a remark beside it that its peers do not have. */
function explained(x, peers, axis) {
  const S = x.S, some = peers.filter((p) => p !== x).slice(0, 24);
  if (qualified(rowOrCol(S, x, axis), some.map((p) => rowOrCol(S, p, axis)))) return true;
  if (some.length < 3) return false;
  if (otherCategory(x, peers, axis) || noteAbout(x, some, axis)) return true;
  for (let d = -6; d <= 6; d++) {
    const l = axis.l(x) + d, t = d && axis.at(S, axis.i(x), l);
    if (t && t.t === 's' && /\p{L}{3}/u.test(t.v) && !some.some((p) => { const y = axis.at(S, axis.i(p), l); return y && (y.t === 's' || y.t === 'f'); })) return true;
  }
  return false;
}

/**
 * Type, status, unit or currency beside the figures: "Out" among "In", "dozen" among "kg", "INR" among "USD". When the odd row carries
 * another category than its peers, and no peer with that category follows the pattern, the difference is explained.
 */
function otherCategory(x, peers, axis) {
  const some = peers.filter((p) => p !== x).slice(0, 60);
  if (some.length < 3) return false;
  const line = axis === V ? x.S.colsAt.get(x.r) : x.S.rowsAt.get(x.c);
  let looked = 0;
  for (const y of line ?? []) {
    const l = axis.l(y), text = wordOf(y);
    if (y === x || Math.abs(l - axis.l(x)) > 30 || !text) continue;
    if (++looked > 12) break;
    const mine = norm(text), count = new Map();
    let n = 0;
    for (const p of some) { const w = wordOf(axis.at(x.S, axis.i(p), l)); if (w) { const v = norm(w); count.set(v, (count.get(v) ?? 0) + 1); n++; } }
    if (n < some.length * 0.7 || count.has(mine)) continue;
    const top = Math.max(...count.values());
    if (top >= 2 && (top >= n * 0.5 || count.size <= n * 0.6)) return true;
  }
  return false;
}
/** A sentence elsewhere on the sheet that is about this row and not about most others: "201 meter rolled over at 9999". */
function noteAbout(x, peers, axis) {
  const S = x.S;
  S.notes ??= [...S.g.values()].filter((y) => y.t === 's' && y.v.length >= 12 && /\p{L}\S*\s+\S/u.test(y.v)).slice(0, 500);
  if (!S.notes.length) return false;
  const nameOf = (y) => { const line = axis === V ? S.colsAt.get(y.r) : S.rowsAt.get(y.c), f = line?.[0]; return f && f !== y && f.v !== null && typeof f.v !== 'object' ? String(f.v).trim().toLowerCase() : ''; };
  const about = (y) => {
    const n = nameOf(y);
    if (n.length < 2) return false;
    return S.notes.some((t) => {
      const v = t.v.toLowerCase();
      if (axis.i(t) === axis.i(y) || v.length < n.length + 8) return false;
      const k = v.indexOf(n);
      return k >= 0 && !/[\p{L}\p{N}]/u.test(v[k - 1] ?? ' ') && !/[\p{L}\p{N}]/u.test(v[k + n.length] ?? ' ');
    });
  };
  return about(x) && peers.filter(about).length < Math.max(1, peers.length / 3);
}
const wordOf = (y) => (y && typeof y.v === 'string' && /\p{L}/u.test(y.v) ? y.v : null);

const norm = (t) => String(t).toLowerCase().replace(/\b(sub-?)?total\b|\bsum\b/g, ' ').replace(/[^\p{L}\p{N}]+/gu, ' ').trim();
/** Which of these names does the referenced cell belong to? Its own label first, then the headings above it. */
function nameAt(T, r, c, names) {
  const hit = (t) => { const n = ` ${norm(t)} `; return names.find((m) => n.includes(` ${m} `)) ?? null; };
  const k = below(T.textCols.get(r), c);
  for (const col of k !== null ? [k, c] : [c]) {
    for (let i = r; i >= Math.max(1, r - 60); i--) {
      const y = T.g.get(key(i, col));
      if (y && y.t === 's') { const m = hit(y.v); if (m) return m; }
    }
  }
  return hit(T.name);
}
/** Compares the label of each formula's row with the label of the cell it reads. 1: x reads its own namesake; -1: its peers do, x does not. */
function namesake(book, x, peers, axis, node = null) {
  const which = node ? Math.max(0, x.refs.findIndex((q) => q.node === node)) : 0;
  const link = (y) => { const q = y.refs?.[which]; const T = q && sheetOf(book, y.S, q.sheet); return q && T ? { q, T } : null; };
  const home = peers.map(link).filter(Boolean);
  if (!home.length || home.every((k, i) => k.T === peers[i].S && k.q[axis.lo] <= axis.i(peers[i]) && k.q[axis.hi] >= axis.i(peers[i]))) return 0; // reading along its own row says nothing
  const label = (y) => norm(rowOrCol(y.S, y, axis) ?? '');
  const all = [x, ...peers.filter((p) => p !== x).slice(0, 12)], names = all.map(label);
  if (names.some((n) => n.length < 2) || new Set(names).size !== names.length) return 0;
  const longest = [...names].sort((a, b) => b.length - a.length);
  const right = all.map((y, i) => { const k = link(y); return !!k && nameAt(k.T, k.q.r2, k.q.c1, longest) === names[i]; });
  const ok = right.slice(1).filter(Boolean).length;
  if (ok < 2 || ok < (all.length - 1) * 0.7) return 0;
  return right[0] ? 1 : -1;
}
/** The usual formula times or plus a typed number: one customer's discount, one month's extra. */
function extraLiteral(ast, want) {
  while (ast.k === 'paren') ast = ast.x;
  if (ast.k === 'call' && ast.fn === 'ROUND') return extraLiteral(ast.args[0], want);
  if (ast.k !== 'bin' || !'+-*/'.includes(ast.op)) return false;
  const typed = /\[(-?[\d.e+-]+)·#/.exec(canon(ast)); // =C5+10000-B5 is =C5-B5 and a typed number, wherever it stands
  if (typed && canon({ k: 'bin', op: '-', l: ast, r: { k: 'num', v: Number(typed[1]) } }) === want) return true;
  const plain = (n) => { let ok = true; walk(n, (m) => { if (!['num', 'pct', 'paren', 'bin', 'un'].includes(m.k)) ok = false; }); return ok; };
  return [[ast.l, ast.r], [ast.r, ast.l]].some(([a, b]) => plain(b) && !plain(a) && (canon(a) === want || extraLiteral(a, want))) || (ast.op === '*' && canon(dropFactors(ast, plain)) === want);
}
function dropFactors(ast, plain) {
  const parts = [], go = (n) => { if (n.k === 'paren') go(n.x); else if (n.k === 'bin' && n.op === '*') { go(n.l); go(n.r); } else parts.push(n); };
  go(ast);
  const kept = parts.filter((n) => !plain(n));
  return kept.length ? kept.reduce((l, r) => ({ k: 'bin', op: '*', l, r })) : ast;
}
/** Would this repair make a cell negative though it and all its peers are positive (or the reverse)? Then it is no repair. */
function flipsSign(book, x, want, peers) {
  const v = evaluate(book, x.S, want), signs = peers.map((p) => (typeof p.v === 'number' ? Math.sign(p.v) : 0)).filter(Boolean);
  if (v === null || typeof x.v !== 'number' || !x.v || signs.length < 3 || signs.some((q) => q !== signs[0])) return false;
  return Math.sign(x.v) === signs[0] && Math.sign(v) === -signs[0];
}
const NO_FIX = 'The usual repair would give a value of the opposite sign to every other cell here, so none is offered.';
/** 5% for 50%, 0.81 for 0.18, 0.5895 for 0.5995: a slip of the finger, not another rate. */
function digitSlip(a, b) {
  if (!a || !b) return false;
  const ratio = Math.abs(a / b);
  if ([10, 100, 1000].some((k) => Math.abs(ratio / k - 1) < 1e-9 || Math.abs(ratio * k - 1) < 1e-9)) return true;
  const A = String(Math.abs(a)).replace(/^0?\.0*/, '').replace('.', ''), B = String(Math.abs(b)).replace(/^0?\.0*/, '').replace('.', '');
  if (A.length !== B.length) return false;
  if (A.length >= 2 && [...A].sort().join('') === [...B].sort().join('')) return true;
  return A.length >= 4 && [...A].filter((ch, i) => ch !== B[i]).length === 1;
}

// ---------------------------------------------------------------------------------------------------- comparing formulas

const strip = (ast) => mapAst(ast, (n) => {
  if (n.k === 'ref') return { ...n, absR: false, absC: false };
  if (n.k === 'range') return { ...n, a: { ...n.a, absR: false, absC: false }, b: { ...n.b, absR: false, absC: false } };
  if (n.k === 'cols' || n.k === 'rows') return { ...n, abs1: false, abs2: false };
  return n;
});
const TERMS = 400;

/** A form in which =B2+C2, =C2+B2 and =SUM(B2:C2) are all equal, and $ signs do not matter. */
function canon(n) {
  if (n === null) return '';
  switch (n.k) {
    case 'paren': return canon(n.x);
    case 'pct': return canon({ k: 'bin', op: '/', l: n.x, r: { k: 'num', v: 100 } });
    case 'ref': return `${n.sheet ? `${n.sheet.toLowerCase()}!` : ''}${n.r},${n.c}`;
    case 'range': if (n.a.r === n.b.r && n.a.c === n.b.c) return canon(n.a); return `${canon(n.a)}:${canon({ ...n.b, sheet: null })}`;
    case 'un': case 'bin': {
      if (n.k === 'un' || n.op === '+' || n.op === '-') return sumForm(n);
      if (n.op === '*') { const out = []; const f = (m) => { if (m.k === 'paren') f(m.x); else if (m.k === 'bin' && m.op === '*') { f(m.l); f(m.r); } else out.push(canon(m)); }; f(n); return `(${out.sort().join('*')})`; }
      return `(${canon(n.l)}${n.op}${canon(n.r)})`;
    }
    case 'call': return n.fn === 'SUM' ? sumForm(n) : `${n.fn}(${n.args.map(canon).join(',')})`;
    case 'cols': case 'rows': case 'name': return print(strip(n)).toLowerCase();
    default: return print(n);
  }
}
function sumForm(n) {
  const terms = new Map();
  const add = (k, s) => terms.set(k, (terms.get(k) ?? 0) + s);
  const go = (m, s) => {
    if (m === null) return;
    if (m.k === 'paren') return go(m.x, s);
    if (m.k === 'un') return go(m.x, m.op === '-' ? -s : s);
    if (m.k === 'bin' && (m.op === '+' || m.op === '-')) { go(m.l, s); return go(m.r, m.op === '-' ? -s : s); }
    if (m.k === 'num') return add('#', s * m.v);
    if (m.k === 'call' && m.fn === 'SUM') { for (const a of m.args) go(a, s); return; }
    if (m.k === 'union') { for (const a of m.items) go(a, s); return; }
    if (m.k === 'range' && (m.b.r - m.a.r + 1) * (m.b.c - m.a.c + 1) <= TERMS) {
      for (let r = m.a.r; r <= m.b.r; r++) for (let c = m.a.c; c <= m.b.c; c++) add(canon({ k: 'ref', sheet: m.sheet, r, c }), s);
      return;
    }
    add(canon(m), s);
  };
  go(n, 1);
  const out = [...terms].filter(([, s]) => s !== 0).sort((p, q) => (p[0] < q[0] ? -1 : 1));
  if (out.length === 1 && out[0][1] === 1 && out[0][0] !== '#') return out[0][0];
  return `[${out.map(([k, s]) => `${s}·${k}`).join(' ')}]`;
}
const WRAP = new Set(['IFERROR', 'IFNA', 'IF', 'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'INT', 'N', 'ABS']);
/** x is p with a harmless wrapper (rounding, error guard) around it. */
function wraps(ast, want) {
  if (ast === null) return false;
  if (canon(ast) === want) return true;
  if (ast.k === 'paren') return wraps(ast.x, want);
  return ast.k === 'call' && WRAP.has(ast.fn) && ast.args.some((a) => a && wraps(a, want));
}

/** Same shape, different details? Lists the details; null when the shapes differ. Both trees are in absolute terms. */
function compare(x, p) {
  const out = { refs: [], nums: 0, ops: 0, other: 0, num: null };
  const go = (a, b) => {
    if (a === null || b === null) return a === b;
    while (a.k === 'paren') a = a.x;
    while (b.k === 'paren') b = b.x;
    if (a.k !== b.k) return false;
    switch (a.k) {
      case 'ref': if (a.r !== b.r || a.c !== b.c || (a.sheet ?? '') !== (b.sheet ?? '')) out.refs.push({ x: a, p: b }); return true;
      case 'range': if (print(strip(a)) !== print(strip(b))) out.refs.push({ x: a, p: b }); return true;
      case 'num': if (a.v !== b.v) { out.nums++; out.num = [a.v, b.v]; } return true;
      case 'str': case 'bool': case 'name': case 'err': if (a.v !== b.v) out.other++; return true;
      case 'bin': if (a.op !== b.op) out.ops++; return go(a.l, b.l) && go(a.r, b.r);
      case 'un': return a.op === b.op && go(a.x, b.x);
      case 'pct': return go(a.x, b.x);
      case 'call': if (a.fn !== b.fn || a.args.length !== b.args.length) return false; return a.args.every((q, i) => go(q, b.args[i]));
      default: return print(strip(a)) === print(strip(b));
    }
  };
  return go(x, p) ? out : null;
}

const summaryOf = (x) => { let hit = false; if (x.ast) walk(x.ast, (n) => { if (n.k === 'call' && SUMMARY.has(n.fn)) hit = true; }); return hit; };

/** Does x add up / summarise at least two cells lying on its own line, close by? Then it is a (sub)total, not a member of the run. */
function summarisesLine(x, axis) {
  if (!x.refs) return false;
  let singles = 0;
  for (const q of x.refs) {
    if (q.sheet && q.sheet.toLowerCase() !== x.S.name.toLowerCase()) continue;
    if (q[axis.llo] > axis.l(x) || q[axis.lhi] < axis.l(x)) continue;
    if (q[axis.hi] > q[axis.lo]) return true;
    if (++singles >= 2) return true;
  }
  return false;
}

// ----------------------------------------------------------------------------- odd-one-out, typed-over, blank-ref, #REF!

/** Contiguous stretches of numbers and formulas along each line, run-length encoded by pattern. */
function* stretches(S, axis) {
  for (const cells of axis.cells(S).values()) {
    let seg = [];
    const flush = () => { const s = seg; seg = []; return s; };
    for (const x of cells) {
      const ok = x.t === 'f' || x.t === 'n' || x.t === 'e';
      if (seg.length && (!ok || axis.i(x) !== axis.i(seg.at(-1)) + 1)) { const s = flush(); if (s.length > 2) yield s; }
      if (ok) seg.push(x);
    }
    if (seg.length > 2) yield seg;
  }
}
const token = (x) => (x.t === 'f' ? x.rc : '#');

function patterns(book, S, found) {
  const cand = new Map(); // key -> best candidate per cell
  for (const axis of [V, H]) for (const seg of stretches(S, axis)) {
    const runs = [];
    for (const x of seg) { const t = token(x); if (runs.length && runs.at(-1).t === t) runs.at(-1).cells.push(x); else runs.push({ t, cells: [x] }); }
    if (runs.length < 2) continue;
    const groups = new Map();
    for (const u of runs) { const g = groups.get(u.t) ?? { groups: 0, cells: 0 }; g.groups++; g.cells += u.cells.length; groups.set(u.t, g); }
    for (let k = 0; k < runs.length; k++) {
      const u = runs[k], a = runs[k - 1], b = runs[k + 1];
      let p = null, edge = false, evidence = 0;
      if (a && b && a.t === b.t && a.t !== '#') { p = a; evidence = a.cells.length + b.cells.length; }
      else if (a && !b && a.t !== '#') { p = a; edge = true; evidence = a.cells.length; }
      else if (b && !a && b.t !== '#') { p = b; edge = true; evidence = b.cells.length; }
      if (!p || !p.cells[0].ast || evidence < 2) continue;
      if (u.cells.length > 3 || u.cells.length > evidence / 2) continue;
      const total = groups.get(p.t).cells, repeats = groups.get(u.t).groups;
      if (u.t !== '#' && repeats > 1) continue; // it recurs: a deliberate rhythm (quarter totals, section rows)
      for (const x of u.cells) {
        const c = { x, axis, edge, start: edge && !a, evidence: Math.max(evidence, edge ? 0 : total), near: evidence, run: p, peers: a && b && a.t === b.t ? [...a.cells, ...b.cells] : p.cells, group: u.cells, breaks: repeats, segLen: seg.length };
        const old = cand.get(key(x.r, x.c));
        if (!old) cand.set(key(x.r, x.c), c);
        else if (old.edge && !c.edge) { c.second = old; cand.set(key(x.r, x.c), c); } else if (!old.second) old.second = c;
      }
    }
  }
  // Rows (or columns) in which most cells deviate are special on purpose: an adjustment row, a column of actuals.
  const busy = { V: new Map(), H: new Map() };
  for (const c of cand.values()) for (const d of [c, c.second]) if (d) { const l = d.axis.i(c.x); busy[d.axis.name].set(l, (busy[d.axis.name].get(l) ?? 0) + 1); }

  const out = [];
  for (const c of cand.values()) {
    const f = c.x.t === 'f' ? oddFormula(book, S, c, busy, cand) : typedOver(book, S, c, busy);
    if (f) out.push(f);
  }
  found.push(...joinPatches(out));
}

/** How far the same pattern as x extends in the crossing direction, and how much of the wanted pattern sits there. */
function crossing(S, x, axis, wantRc) {
  const o = axis.other, i0 = o.i(x), l = o.l(x), t = token(x);
  let same = 1, want = 0;
  for (const d of [-1, 1]) {
    let i = i0 + d, y;
    for (; (y = o.at(S, i, l)) && token(y) === t && (y.t === 'f' || y.t === 'n') && same < 200; i += d) same++;
    for (let n = 0; (y = o.at(S, i, l)) && token(y) === wantRc && n < 50; i += d, n++) want++;
  }
  return { same, want };
}

const expected = (c) => { const q = c.run.cells[0]; return translate(q.ast, c.x.r - q.r, c.x.c - q.c); };

/** Two or three neighbours that all broke the same pattern, in a wider table whose other columns kept theirs. */
function smallPatch(S, x, axis, cand) {
  const o = axis.other, t = token(x), want = cand.get(key(x.r, x.c)).run.t;
  let kept = 0;
  for (const d of [-1, 1]) for (let i = o.i(x) + d, n = 0, y; n < 40 && (y = o.at(S, i, o.l(x))) && y.t === 'f'; i += d, n++) {
    const k = cand.get(key(y.r, y.c));
    if (token(y) === t) { if (!k || k.axis !== axis || k.run.t !== want) return false; } else if (!k) kept++;
  }
  return kept >= 2;
}

function oddFormula(book, S, c, busy, cand) {
  const { x, axis, edge } = c;
  if (!x.ast || x.member || x.rc[0] === '{') return null;
  const want = expected(c);
  if (want.k === 'err') return null;
  const canonWant = canon(want);
  const broken = hasRefError(x.ast);
  if (canon(x.ast) === canonWant || wraps(x.ast, canonWant) || wraps(want, canon(x.ast))) return null;
  if (!broken && typeof x.v === 'string' && x.v.trim() && !readings(x.v).length && c.run.cells.some((q) => typeof q.v === 'number')) return null; // a label that happens to be a formula
  const pSum = summarisesLine(c.run.cells[0], axis);
  if (!broken && summarisesLine(x, axis) && !pSum) return null; // subtotal or total of the run
  const cross = crossing(S, x, axis, c.run.t);
  const diff = compare(x.ast, want);
  if (!broken) {
    // Its own row/column explains it, unless the cells beside it left their own columns' pattern in the same way.
    if (cross.same >= 2 && cross.want < cross.same * 2 && (c.near < 6 || !smallPatch(S, x, axis, cand))) return null;
    if (cross.same > 3) return null;
  }
  const selfRef = refersToLine(c.run.cells[0], axis);
  if (edge && !broken) {
    // First and last periods often differ honestly. Only a formula of exactly the same shape that points elsewhere is suspicious.
    if (!diff || diff.refs.length + diff.ops + diff.nums !== 1 || diff.other || selfRef || c.evidence < 4) return null;
    if (diff.refs[0]?.x.k === 'range') return null; // left to range-gap, which knows about tables
    if (diff.refs.length) {
    const { x: rx, p: rp } = diff.refs[0], P = sheetOf(book, S, rp.sheet);
    if (!numeric(P && at(P, rp.r, rp.c))) return null; // following the pattern would read a heading or a blank: it has to differ here
    if (c.start && Math.abs(rx.r - rp.r) + Math.abs(rx.c - rp.c) > 2) return null; // an opening figure taken from elsewhere
    }
  }
  if (!edge && c.near < 3 && !(diff && diff.refs.length <= 1)) return null;

  // Ranges that differ only by blank cells (a spare row before the total) give the same answer.
  if (diff && !broken && !diff.nums && !diff.ops && !diff.other && diff.refs.length && diff.refs.every((q) => q.x.k === 'range' && q.p.k === 'range' && sameContents(book, S, q.x, q.p))) return null;

  const n = c.evidence;
  let conf = edge ? 0.4 : 0.5;
  conf += n >= 10 ? 0.15 : n >= 6 ? 0.1 : n >= 4 ? 0.05 : n >= 3 ? 0 : -0.1;
  if (cross.want >= 2 || (c.second && !c.second.edge && c.second.run.t === c.run.t)) conf += 0.15;
  else if (c.second && !c.second.edge) conf += 0.05;
  if (diff) {
    const k = diff.refs.length + diff.nums + diff.ops + diff.other;
    conf += k === 1 ? 0.1 : k === 2 ? 0.03 : -0.08;
  } else conf -= 0.03;
  if (x.refs.length === 0 && c.run.cells[0].refs.length) conf += 0.08; // =4500+200: typed arithmetic where the others calculate
  if (!c.run.cells[0].refs.length) conf -= 0.25; // the others are typed arithmetic too, so inputs may simply differ
  if (c.near < 4) {
    const far = diff?.refs.some((q) => q.x.k === 'ref' && q.p.k === 'ref' && Math.abs(q.x.r - q.p.r) + Math.abs(q.x.c - q.p.c) > 3);
    conf -= far ? 0.16 : 0.08;
  }
  if (n >= 20 && diff && diff.refs.length + diff.nums + diff.ops + diff.other === 1) conf += 0.05;
  if (c.start && diff?.ops) conf -= 0.08;
  if (cross.same > 1) conf -= 0.1;
  const specials = busy[axis.name].get(axis.i(x)) ?? 0;
  if (specials >= 3 && cross.want < 2) conf -= specials >= 5 ? 0.3 : 0.18;
  if (c.run.cells.some((q) => isErr(q.v)) && !isErr(x.v)) conf -= 0.1;
  const lab = `${rowLabel(S, x.r, x.c) ?? ''} ${colLabel(S, x.r, x.c) ?? ''}`;
  if (!broken && TOTALISH.test(rowOrCol(S, x, axis) ?? '') && !TOTALISH.test(rowOrCol(S, c.run.cells[0], axis) ?? '')) conf -= 0.2;
  if (/\b(adjust|override|manual|estimate|one-?off|correction)/i.test(lab)) conf -= 0.15;

  let rule = 'odd-one-out';
  let why = null;
  if (diff && diff.refs.length === 1 && !diff.nums && !diff.ops) {
    const { x: rx, p: rp } = diff.refs[0];
    if (rx.k === 'ref' && rp.k === 'ref') {
      const T = sheetOf(book, S, rx.sheet), P = sheetOf(book, S, rp.sheet);
      const tx = T && at(T, rx.r, rx.c), tp = P && at(P, rp.r, rp.c);
      if (T && !tx && tp) { rule = 'blank-ref'; why = rx; conf += 0.1; }
      if (T && tp && (rp.absR || rp.absC) && !(rx.absR && rx.absC) && (!tx || tx.t === 's' || headerLike(T, tx, V)) && (rx.c === rp.c || rx.r === rp.r)) { rule = 'drifted-ref'; why = rx; conf += 0.05; }
      if (tx && tx.t === 's' && numeric(tp)) conf += 0.08;
      if (T && P && !tp) conf -= 0.2; // the "right" cell would be the blank one
    }
  }
  // One other rate among a few is common: funders, tenants and tax bands differ. A long run or an obvious slip is needed.
  if (extraLiteral(x.ast, canonWant) && n < 12) conf = Math.min(conf, QUIET);
  if (diff && diff.nums && !diff.refs.length && !diff.ops && !diff.other && n < 8 && !(diff.nums === 1 && digitSlip(...diff.num))) conf = Math.min(conf, QUIET);
  if (diff && diff.refs.length && !diff.nums && !diff.ops) {
    const v = namesake(book, x, c.peers, axis, diff.refs[0].x);
    if (v > 0) conf = Math.min(conf, QUIET); else if (v < 0) conf += 0.12;
  }
  if (rule !== 'blank-ref' && explained(x, c.peers, axis)) conf = Math.min(conf, QUIET);
  const flips = flipsSign(book, x, want, c.peers);
  if (flips) conf = Math.min(conf, QUIET);
  if (broken) { rule = 'error-value'; conf = Math.max(conf, 0.85); }
  const fix = print(want);
  const near = c.run.cells.slice(0, 1).concat(c.run.cells.at(-1));
  const nb = c.group[0] === x || axis.i(x) > axis.i(near[1]) ? c.run.cells.at(-1) : c.run.cells[0];
  const peers = `${n} other ${n === 1 ? 'cell' : 'cells'} in ${axis === V ? `column ${a1(1, x.c).slice(0, -1)}` : `row ${x.r}`}`;
  const name = called(x, 30);
  const show = (n) => print(n.sheet ? n : strip(n));
  const k1 = diff && diff.refs.length + diff.nums + diff.ops + diff.other === 1;
  const eg = `${a1(nb.r, nb.c)} is ${short(nb.f, 45)}`;
  let title, detail;
  if (rule === 'error-value') {
    title = `${name} uses a deleted cell`;
    detail = `The formula ${short(x.f)} contains #REF!, which means something it used was deleted. The cells beside it suggest it should be ${short(fix)}.`;
  } else if (rule === 'blank-ref') {
    title = `${name} uses an empty cell`;
    detail = `It reads ${short(x.f)}, but ${show(why)} is empty. ${cap(peers)} follow a pattern that would make this ${short(fix)}.`;
  } else if (rule === 'drifted-ref') {
    title = `${name} uses the wrong rate cell`;
    detail = `It uses ${show(why)}, while ${peers} all use ${show(diff.refs[0].p)}. It looks like the reference slipped when the formula was copied.`;
  } else {
    title = `${name} breaks the pattern around it`;
    if (k1 && diff.refs.length) detail = `It uses ${show(diff.refs[0].x)}, where the pattern of ${peers} would use ${show(diff.refs[0].p)} (${eg}). It looks like a slip.`;
    else if (k1 && diff.nums) detail = `It uses the number ${diff.num[0]}, where ${peers} use ${diff.num[1]} (${eg}). It looks like a typing slip.`;
    else detail = `It reads ${short(x.f)}. ${cap(peers)} follow one pattern (for example ${eg}), which would make this ${short(fix)}.`;
  }
  return { rule, x, group: c.group, wantRc: c.run.t, shift: k1 && diff.refs.length && diff.refs[0].x.k === 'ref' && !diff.refs[0].x.sheet ? `${axis.name}${axis.i(x)}|${diff.refs[0].x.r - diff.refs[0].p.r},${diff.refs[0].x.c - diff.refs[0].p.c}` : null, conf, title, detail, fixes: flips ? null : [{ x, f: fix }], note: flips ? NO_FIX : undefined, related: [nb] };
}
function sameContents(book, S, a, b) {
  const T = sheetOf(book, S, a.sheet), P = sheetOf(book, S, b.sheet);
  if (!T || T !== P) return false;
  const A = box(a), B = box(b);
  let n = 0;
  const only = (p, q) => { // does p hold anything outside q?
    for (let r = p.r1; r <= p.r2; r++) for (let c = p.c1; c <= p.c2; c++) {
      if (r >= q.r1 && r <= q.r2 && c >= q.c1 && c <= q.c2) { c = q.c2; continue; }
      if (++n > 2000) return true;
      const y = at(T, r, c);
      if (y && (y.t !== 's' || readings(y.v).length)) return true;
    }
    return false;
  };
  return !only(A, B) && !only(B, A);
}
const cap = (s) => s[0].toUpperCase() + s.slice(1);
const rowOrCol = (S, x, axis) => (axis === V ? rowLabel(S, x.r, x.c) : colLabel(S, x.r, x.c));
const sheetOf = (book, S, name) => (name ? book.byName.get(name.toLowerCase()) ?? null : S);
const hasRefError = (ast) => { let hit = false; walk(ast, (n) => { if (n.k === 'err' && n.v === '#REF!') hit = true; }); return hit; };
/** Recurrences such as =C3+B4 or =A3+1 read their own line. */
function refersToLine(x, axis) {
  const pinned = (n) => (n.k === 'ref' ? n[axis.abs] : n.k === 'range' ? n.a[axis.abs] && n.b[axis.abs] : n.k === 'name' || n.k === 'struct'); // $K$4 is a setting, not the line above
  return !!x.refs?.some((q) => !pinned(q.node) && (!q.sheet || q.sheet.toLowerCase() === x.S.name.toLowerCase()) && q[axis.llo] <= axis.l(x) && q[axis.lhi] >= axis.l(x));
}

function typedOver(book, S, c, busy) {
  const { x, axis, edge } = c;
  if (x.t !== 'n') return null;
  const q = c.run.cells[0];
  const want = expected(c);
  if (want.k === 'err' || q.member || q.rc[0] === '{') return null;
  if (isDate(x) !== isDate(q) || headerLike(S, x, axis)) return null;
  const self = refersToLine(q, axis), sums = summaryOf(q) || !!addition(book, q);
  if (self && !summaryOf(q) && q.refs.length === 1) return null; // =A3+1 numbering that restarts
  const cross = crossing(S, x, axis, c.run.t);
  if (c.group.length > 2) return null;
  if (cross.same > 1 && cross.want < 2) {
    // A constant beside it only matters if that one, too, sits where a formula belongs.
    const specials = busy[axis.name].get(axis.i(x)) ?? 0;
    if (specials >= 3) return null;
  }
  // The inputs this formula would read must exist, otherwise typing the number was the only option.
  const wr = refs(want).filter((w) => !w.sheet || sheetOf(book, S, w.sheet));
  const live = wr.filter((w) => numbersIn(sheetOf(book, S, w.sheet), w, 3) > 0);
  if (wr.length && live.length < Math.ceil(wr.length / 2)) return null;
  if (wr.some((w) => w.node.k === 'ref' && !at(sheetOf(book, S, w.sheet), w.r1, w.c1)) && live.length < wr.length) { if (edge) return null; }

  const n = c.evidence;
  let conf, same = null;
  const wouldBe = evaluate(book, S, want);
  let close = false, wild = false;
  if (wouldBe !== null) {
    const gap = Math.abs(wouldBe - x.v);
    same = gap <= Math.max(1e-9, Math.abs(wouldBe) * 0.0005);
    close = !same && x.v !== 0 && gap <= Math.abs(wouldBe) * 0.3;
    wild = !same && x.v !== 0 && (gap > Math.abs(wouldBe) * 20 || Math.abs(x.v) * 20 < Math.abs(wouldBe));
  }
  if (edge) {
    // An opening figure or the last actual month is normally typed. A typed total under a column of numbers is not, nor is one
    // product in a table where every line has its quantity and price, provided the number is about what the formula would give.
    if (self || wr.length === 0) return null;
    const beside = wr.every((w) => w.node.k === 'ref' && (w.node[axis.abs] || w[axis.lo] === axis.i(x))) && live.length === wr.length;
    if (sums && !c.start && !wr.some((w) => numbersIn(sheetOf(book, S, w.sheet), w, 3) < 2)) conf = 0.42 + (n >= 20 ? 0.18 : n >= 3 ? 0.08 : 0) + (same ? 0.2 : close ? 0.12 : 0);
    else if (beside && wr.length >= 2 && n >= 3 && (same || close)) conf = 0.46 + (n >= 10 ? 0.12 : n >= 6 ? 0.09 : 0.06) + (same ? 0.08 : 0.04);
    else return null;
  } else {
    conf = 0.55 + (n >= 20 ? 0.18 : n >= 10 ? 0.12 : n >= 6 ? 0.08 : n >= 4 ? 0.04 : n >= 3 ? 0 : -0.08);
    if (sums) conf += 0.1;
    if (same || close) conf += 0.08;
    if (wild) conf -= 0.1;
    if (self) conf -= 0.1;
  }
  if (cross.want >= 2 || (c.second && !c.second.edge)) conf += 0.12;
  if (c.group.length > 1) conf -= 0.12;
  if (c.breaks > 1) conf -= c.breaks > 3 ? 0.35 : 0.08 * (c.breaks - 1);
  if (x.v === 0) conf -= 0.12;
  const specials = busy[axis.name].get(axis.i(x)) ?? 0;
  if (specials >= 2 && cross.want < 2) conf -= specials >= 3 ? 0.25 : 0.08;
  const lab = `${rowLabel(S, x.r, x.c) ?? ''} ${colLabel(S, x.r, x.c) ?? ''}`;
  if (/\b(adjust|override|manual|actual|estimate|one-?off|correction|budget|input)/i.test(lab)) conf -= 0.12;

  // The next cells build on this number (a new rent, a recount): a deliberate new level, unless it is just the old result pasted in.
  const builds = (S.readBy.get(key(x.r, x.c)) ?? []).some((y) => y.S === S && y.rc === c.run.t);
  if (((self && !summaryOf(q)) || builds) && !same) conf = Math.min(conf, QUIET);
  if (x.v === 0) conf = Math.min(conf, QUIET); // exempt, unpaid, not started: a typed zero is usually meant
  // An agreed sum: rounder than the formula would give, on a line whose inputs are unlike the others'.
  if (wouldBe !== null && !same && roundness(x.v) > roundness(wouldBe)) {
    conf -= 0.08;
    if ((roundness(x.v) >= 2 && n < 10) || unlikeInputs(book, x, want, c.peers)) conf = Math.min(conf, QUIET);
  }
  if (explained(x, c.peers, axis)) conf = Math.min(conf, QUIET);
  const fix = print(want);
  const nb = c.run.cells.at(-1);
  const line = axis === V ? `column ${a1(1, x.c).slice(0, -1)}` : `row ${x.r}`;
  return {
    rule: 'typed-over', x, group: c.group, wantRc: c.run.t, conf, related: [nb],
    title: `${called(x, 28)} is a typed number, not a formula`,
    detail: `${a1(x.r, x.c)} holds the plain number ${+x.v.toPrecision(12)}, while ${n} other cells in ${line} are calculated (${a1(nb.r, nb.c)} is ${short(nb.f, 45)}). It looks like a formula was typed over, so it will not update when the figures change.`,
    fixes: [{ x, f: fix }],
  };
}

/** Trailing zeros beyond the first digit, as a share of the digits: 30000 is rounder than 31200. */
const roundness = (v) => { const t = String(Math.abs(Math.round(v))); return Number.isInteger(v) && v !== 0 ? /0*$/.exec(t)[0].length : -1; };
/** Is one of the figures this line works from far outside what the other lines have in the same place? */
function unlikeInputs(book, x, want, peers) {
  for (const q of refs(want)) {
    if (q.node.k !== 'ref' || (q.node.absR && q.node.absC)) continue;
    const T = sheetOf(book, x.S, q.sheet), v = T && at(T, q.r1, q.c1)?.v;
    if (typeof v !== 'number' || !v) continue;
    const others = [];
    for (const p of peers.slice(0, 40)) { const y = at(T, q.node.absR ? q.r1 : q.r1 + p.r - x.r, q.node.absC ? q.c1 : q.c1 + p.c - x.c); if (y && typeof y.v === 'number' && y.v) others.push(Math.abs(y.v)); }
    if (others.length >= 3 && (Math.abs(v) >= Math.max(...others) * 1.8 || Math.abs(v) * 1.8 <= Math.min(...others))) return true;
  }
  return false;
}

function numbersIn(S, w, cap) {
  if (!S) return 0;
  if (w.r1 === w.r2 && w.c1 === w.c2) return numeric(at(S, w.r1, w.c1)) ? cap : 0;
  let n = 0;
  for (let r = w.r1; r <= Math.min(w.r2, w.r1 + 400); r++) for (let c = w.c1; c <= Math.min(w.c2, w.c1 + 50); c++) if (numeric(at(S, r, c)) && ++n >= cap) return n;
  return n;
}
/** Value of a simple arithmetic formula from the saved numbers, else null. Only used to judge how plausible a typed number is. */
function evaluate(book, S, ast) {
  let budget = 5000;
  const NO = {};
  const list = (m) => {
    const T = sheetOf(book, S, m.sheet), out = [];
    if (!T || (budget -= (m.b.r - m.a.r + 1) * (m.b.c - m.a.c + 1)) < 0) throw NO;
    for (let r = m.a.r; r <= m.b.r; r++) for (let c = m.a.c; c <= m.b.c; c++) { const y = at(T, r, c); if (y && isErr(y.v)) throw NO; if (y && typeof y.v === 'number') out.push(y.v); else if (y && y.t === 'f' && y.v === null) throw NO; }
    return out;
  };
  const go = (m) => {
    if (m === null) throw NO;
    switch (m.k) {
      case 'num': return m.v;
      case 'paren': return go(m.x);
      case 'pct': return go(m.x) / 100;
      case 'un': return m.op === '-' ? -go(m.x) : go(m.x);
      case 'ref': { const l = list({ sheet: m.sheet, a: m, b: m }); return l.length ? l[0] : 0; }
      case 'bin': {
        const a = go(m.l), b = go(m.r);
        if (m.op === '+') return a + b;
        if (m.op === '-') return a - b;
        if (m.op === '*') return a * b;
        if (m.op === '/' && b) return a / b;
        throw NO;
      }
      case 'call': {
        if (m.fn === 'ROUND' && m.args.length === 2) { const k = 10 ** go(m.args[1]); return Math.round(go(m.args[0]) * k) / k; }
        const v = m.args.flatMap((a) => (a && a.k === 'range' ? list(a) : [go(a)]));
        if (m.fn === 'SUM') return v.reduce((p, q) => p + q, 0);
        if (m.fn === 'AVERAGE' && v.length) return v.reduce((p, q) => p + q, 0) / v.length;
        if (m.fn === 'MAX' && v.length) return v.reduce((p, q) => Math.max(p, q));
        if (m.fn === 'MIN' && v.length) return v.reduce((p, q) => Math.min(p, q));
      }
    }
    throw NO;
  };
  try { const v = go(ast); return Number.isFinite(v) ? v : null; } catch (e) { if (e !== NO) throw e; return null; }
}

/** Neighbouring cells with the same deviation are one mistake. */
function joinPatches(items) {
  const by = new Map(items.map((f) => [key(f.x.r, f.x.c), f]));
  const out = [];
  for (const f of items) {
    if (f.used) continue;
    f.used = true;
    const all = [f], queue = [f];
    while (queue.length) {
      const g = queue.pop();
      for (const [dr, dc] of [[0, 1], [1, 0], [0, -1], [-1, 0]]) {
        const h = by.get(key(g.x.r + dr, g.x.c + dc));
        if (h && !h.used && h.rule === f.rule && (token(h.x) === token(f.x)) && h.wantRc === f.wantRc) { h.used = true; all.push(h); queue.push(h); }
      }
    }
    if (all.length > 1) {
      all.sort((p, q) => p.x.r - q.x.r || p.x.c - q.x.c);
      const lead = all[0];
      lead.fixes = all.every((g) => g.fixes) ? all.flatMap((g) => g.fixes) : null;
      lead.extra = all.slice(1).map((g) => g.x);
      lead.conf = Math.max(...all.map((g) => g.conf));
      lead.detail += ` The same goes for ${list(lead.extra)}.`;
      out.push(lead);
    } else out.push(f);
  }
  // Different columns that slipped by the same distance in the same row are one mistake too.
  const slips = new Map(), kept = [];
  for (const f of out) {
    const k = f.shift && `${f.rule}|${f.shift}`, host = k && slips.get(k);
    if (!host || Math.abs(f.x.r - host.x.r) + Math.abs(f.x.c - host.x.c) > 12) { if (k) slips.set(k, f); kept.push(f); continue; }
    const more = [f.x, ...(f.extra ?? [])];
    host.extra = [...(host.extra ?? []), ...more];
    host.fixes = host.fixes && f.fixes ? [...host.fixes, ...f.fixes] : null;
    host.conf = Math.max(host.conf, f.conf);
    host.detail = `${host.detail.replace(/ The same goes for [^.]*\.$/, '')} The same goes for ${list(host.extra)}.`;
  }
  return kept;
}

/**
 * Summary lists often step through another table: =SUM(B2:B6), =SUM(B14:B18), =SUM(B26:B30)... No two cells are copies,
 * but every reference moves by a constant step. A cell that leaves the step is an odd one out.
 */
function strides(book, S, found) {
  for (const axis of [V, H]) for (const seg of stretches(S, axis)) {
    let group = [];
    const done = () => { if (group.length >= 4) stride(book, S, axis, group, found); group = []; };
    let prev = null;
    for (const x of seg) {
      const sh = x.ast && x.t === 'f' && x.rc[0] !== '{' && x.refs.length && x.refs.length <= 6 ? shape(x) : null;
      if (sh !== prev || !sh) done();
      if (sh) group.push(x);
      prev = sh;
    }
    done();
  }
}
function shape(x) {
  return print(mapAst(x.ast, (n) => {
    if (n.k === 'ref') return { ...n, r: 1, c: 1, absR: false, absC: false };
    if (n.k === 'range') return { ...n, a: { ...n.a, r: 1, c: 1, absR: false, absC: false }, b: { ...n.b, r: 1, c: 1, absR: false, absC: false } };
    return n;
  }));
}
const places = (x) => x.refs.flatMap((q) => [q.r1, q.c1, q.r2, q.c2]);
function mode(l) { const m = new Map(); let best = null; for (const v of l) { const n = (m.get(v) ?? 0) + 1; m.set(v, n); if (!best || n > best[1]) best = [v, n]; } return best; }
function stride(book, S, axis, group, found) {
  const n = group.length, P = group.map(places), base = [], step = [];
  if (P.some((p) => p.length !== P[0].length)) return;
  for (let k = 0; k < P[0].length; k++) {
    step[k] = mode(P.slice(1).map((p, i) => p[k] - P[i][k]))[0];
    base[k] = mode(P.map((p, i) => p[k] - i * step[k]))[0];
  }
  const own = (k) => (k % 2 === 0) === (axis === V) ? 1 : 0; // step of an ordinary copy
  if (step.every((d, k) => d === own(k) || d === 0)) return; // the copy detector handles these
  const off = [];
  group.forEach((x, i) => { const bad = P[i].map((v, k) => v !== base[k] + i * step[k]); if (bad.some(Boolean)) off.push({ x, i, bad: bad.filter(Boolean).length }); });
  if (off.length !== 1 || n - 1 < 3) return;
  const { x, i, bad } = off[0];
  // Its neighbours across agree with it: explained.
  const o = axis.other;
  for (const d of [-1, 1]) { const y = o.at(S, o.i(x) + d, o.l(x)); if (y && y.t === 'f' && y.rc === x.rc) return; }
  let k = 0;
  const fixed = [];
  for (const q of x.refs) { const v = [0, 1, 2, 3].map((j) => base[k + j] + i * step[k + j]); k += 4; if (v[0] < 1 || v[1] < 1 || v[2] < v[0] || v[3] < v[1]) return; fixed.push([q.node, v]); }
  let ast = x.ast;
  for (const [node, v] of fixed) {
    if (node.k === 'ref') ast = replaceNode(ast, node, { ...node, r: v[0], c: v[1] });
    else if (node.k === 'range') ast = replaceNode(ast, node, { ...node, a: { ...node.a, r: v[0], c: v[1] }, b: { ...node.b, r: v[2], c: v[3] } });
    else return;
  }
  let conf = 0.5 + (n >= 8 ? 0.2 : n >= 5 ? 0.12 : 0) - (bad > 2 ? 0.1 : 0);
  if (i > 0 && i < n - 1) conf += 0.05;
  const peers = group.filter((y) => y !== x), v = namesake(book, x, peers, axis);
  if (v < 0) conf += 0.15; else if (v > 0 || peers.length < 4) conf = Math.min(conf, QUIET); // three equal steps prove little
  if (explained(x, peers, axis)) conf = Math.min(conf, QUIET);
  const nb = group[i ? i - 1 : 1];
  found.push({
    rule: 'odd-one-out', x, conf, related: [nb], fixes: [{ x, f: print(ast) }],
    title: `${called(x, 30)} breaks the pattern around it`,
    detail: `It reads ${short(x.f, 45)}. The ${n - 1} cells beside it move through the data in equal steps (${a1(nb.r, nb.c)} is ${short(nb.f, 45)}), which would make this ${short(print(ast), 45)}.`,
  });
}

// ------------------------------------------------------------------------------------------------------------ range-gap

/** Ranges read by totals. One entry per (cell, function call), with all ranges of the call that share an extent. */
function* totalCalls(book, S) {
  for (const x of S.formulas) {
    if (!x.ast || x.rc[0] === '{') continue;
    const calls = [];
    walk(x.ast, (n, parent) => { if (n.k === 'call' && AGG.has(n.fn)) calls.push([n, parent]); });
    for (const [n, parent] of calls) {
      const args = n.args.filter((a) => a && a.k === 'range');
      if (!args.length) { continue; }
      yield { x, call: n, parent, args };
    }
    const chain = plusChain(x.ast);
    if (chain) yield { x, call: x.ast, parent: null, args: [chain], chain: true };
  }
}
/** =B2+B3+B4+B5: three or more touching cells added one by one. Returned as if it were a range. */
function plusChain(ast) {
  const out = [];
  const go = (n) => { if (n.k === 'paren') return go(n.x); if (n.k === 'bin' && n.op === '+') return go(n.l) && go(n.r); if (n.k === 'ref') { out.push(n); return true; } return false; };
  if (ast.k !== 'bin' || !go(ast) || out.length < 3) return null;
  const s = out[0].sheet;
  if (out.some((n) => n.sheet !== s)) return null;
  const col = out.every((n) => n.c === out[0].c), row = out.every((n) => n.r === out[0].r);
  if (!col && !row) return null;
  out.sort((p, q) => p.r - q.r || p.c - q.c);
  for (let i = 1; i < out.length; i++) if (out[i].r - out[i - 1].r + out[i].c - out[i - 1].c !== 1) return null;
  return { k: 'range', sheet: s, a: out[0], b: out.at(-1) };
}

const box = (n) => ({ r1: n.a.r, r2: n.b.r, c1: n.a.c, c2: n.b.c });

function totals(book, S, found) {
  const items = [];
  const extents = { V: new Map(), H: new Map() }; // totals side by side: crossing line -> [{lo, hi, x}]
  const calls = [...totalCalls(book, S)];
  for (const t of calls) for (const axis of [V, H]) {
    const b = box(t.args[0]);
    if (b[axis.hi] > b[axis.lo]) push(extents[axis.name], `${axis.i(t.x)}|${t.args[0].sheet ?? ''}`, { lo: b[axis.lo], hi: b[axis.hi], llo: b[axis.llo], x: t.x });
  }
  for (const t of calls) for (const axis of [V, H]) for (const side of [-1, 1]) {
    const f = gap(book, S, t, axis, side, extents);
    if (f) items.push(f);
  }
  for (const t of calls) for (const axis of [V, H]) { const f = hole(book, S, t, axis); if (f) found.push(f); }
  // Totals side by side with the same omission are one mistake (usually one row added at the edge).
  const groups = new Map();
  for (const f of items) push(groups, `${f.axis.name}|${f.side}|${f.axis.i(f.x)}|${f.edge}|${f.miss.length}|${f.fam}`, f);
  for (const g of groups.values()) {
    const lead = g.reduce((p, q) => (q.conf > p.conf ? q : p));
    if (g.length > 1) {
      lead.extra = g.filter((f) => f !== lead && f.x !== lead.x).map((f) => f.x);
      lead.fixes = dedupe(g.flatMap((f) => f.fixes));
      if (lead.extra.length) lead.detail += ` The same goes for ${list(lead.extra)}.`;
    }
    found.push(lead);
  }
}
/** =SUM(B2:B4,B6:B8): one figure in the middle skipped, though nothing marks it as different. */
function hole(book, S, t, axis) {
  const { x, call, args } = t;
  if (call.fn !== 'SUM' || args.length !== 2 || call.args.length !== 2) return null;
  const [p, q] = args.map((n) => ({ n, ...box(n) })).sort((a, b) => a[axis.lo] - b[axis.lo]);
  const l = p[axis.llo];
  if ((p.n.sheet ?? null) !== (q.n.sheet ?? null) || p[axis.lhi] !== l || q[axis.llo] !== l || q[axis.lhi] !== l || q[axis.lo] - p[axis.hi] !== 2) return null;
  const T = sheetOf(book, S, p.n.sheet), i = p[axis.hi] + 1, m = T && axis.at(T, i, l);
  if (!numeric(m) || m.v === 0 || stops(book, m, x, T, axis, p) || (axis === V ? T.aggByCol.get(l) : T.aggByRow.get(l) ?? [])?.some((e) => e.x !== x && e[axis.lo] <= i && e[axis.hi] >= i && e[axis.lo] > p[axis.lo])) return null;
  const a = axis.at(T, i - 1, l), b = axis.at(T, i + 1, l), name = (k) => (axis === V ? rowLabel(T, k, l) : colLabel(T, l, k)), lab = name(i);
  if (!numeric(a) || !numeric(b) || a.t !== m.t || b.t !== m.t || kindOf(m) !== kindOf(a) || !lab || NOT_ADDITIVE.test(lab) || TOTALISH.test(lab) || SEPARATE.test(lab)) return null;
  for (const d of [-1, 1]) { const y = axis.at(S, axis.i(x), axis.l(x) + d); if (y && y.rc === x.rc) return null; }
  if ((T.readBy.get(key(m.r, m.c)) ?? []).length) return null; // used on its own somewhere else
  if (qualified(lab, [name(i - 1), name(i + 1)]) || narrows(x, axis) || COUNTED.test(lab)) return null;
  const others = []; for (let k = p[axis.lo]; k <= q[axis.hi]; k++) if (k !== i) { const y = axis.at(T, k, l); if (y) others.push(y); }
  if (otherCategory(m, others, axis)) return null;
  const all = { ...p.n, b: q.n.b }, w = where(x);
  return {
    rule: 'range-gap', x, conf: 0.5, related: [m], fixes: [{ x, f: print(replaceNode(x.ast, call, { ...call, args: [all] })) }],
    title: `Total in ${w.addr} skips ${clean(lab, 30)} (${axis.name1(i)})`,
    detail: `${w.addr} adds up ${print(strip(p.n))} and ${print(strip(q.n))}, but not ${a1(m.r, m.c)} between them (${clean(lab)}). It looks like it may have been left out by accident.`,
  };
}

const dedupe = (fixes) => { const m = new Map(); for (const f of fixes) if (!m.has(f.x)) m.set(f.x, f); return [...m.values()]; };

function gap(book, S, t, axis, side, extents) {
  const { x, call, args } = t;
  // The range that borders the gap: with several, the outermost one on that side.
  let R = args[0];
  if (MULTI.has(call.fn)) { if (args.some((a) => box(a)[axis.lo] !== box(R)[axis.lo] || box(a)[axis.hi] !== box(R)[axis.hi])) return null; if (call.fn.startsWith('SUM') || call.fn.startsWith('AVERAGE')) R = call.fn.endsWith('IF') ? args.at(-1) : args[0]; }
  else for (const a of args) { if ((a.sheet ?? null) !== (R.sheet ?? null) || box(a)[axis.llo] !== box(R)[axis.llo]) return null; if (side > 0 ? box(a)[axis.hi] > box(R)[axis.hi] : box(a)[axis.lo] < box(R)[axis.lo]) R = a; }
  const b = box(R), lo = b[axis.lo], hi = b[axis.hi], l1 = b[axis.llo], l2 = b[axis.lhi];
  const len = hi - lo + 1, width = l2 - l1 + 1;
  if (len < 2 || width > 60) return null;
  const A = R.a[axis.abs], B = R.b[axis.abs];
  if (A !== B) return null; // $B$2:B9 grows on purpose
  const T = sheetOf(book, S, R.sheet);
  if (!T) return null;
  const same = T === S, xi = axis.i(x), xl = axis.l(x);
  if (same && xl >= l1 && xl <= l2 && xi >= lo && xi <= hi) return null; // circular
  // The same formula repeated along the range's own direction is a moving window.
  for (const d of [-1, 1]) { const y = axis.at(S, xi + d, xl); if (y && y.rc === x.rc && !(A && B)) return null; }

  // So is a growing one, even when typed without $: SUM(A1:A5) above SUM(A1:A6).
  if (same) for (const d of [-1, 1]) {
    const y = axis.at(S, xi + d, xl);
    if (y?.refs?.some((q) => q.node.k === 'range' && q[axis.llo] === l1 && (side > 0 ? q[axis.lo] === lo && (q[axis.hi] - hi) * d > 0 : q[axis.hi] === hi && (q[axis.lo] - lo) * d > 0))) return null;
  }

  const inline = same && xl >= l1 && xl <= l2;
  const line = (i) => { // the row (or column) i of the block: numbers there?
    let n = 0, seen = [];
    for (let l = l1; l <= l2; l++) { const y = axis.at(T, i, l); if (numeric(y)) { n++; seen.push(y); } }
    return n * 2 > width ? seen : null;
  };
  const start = side > 0 ? hi + 1 : lo - 1;
  const toward = same && (side > 0 ? xi > hi : xi < lo); // is the total on this side of its range?
  const miss = [];
  let reachesTotal = false;
  const limit = Math.max(4, Math.min(len, 12));
  for (let i = start; i >= 1 && miss.length <= limit; i += side) {
    if (inline && i === xi) { reachesTotal = true; break; }
    const cells = line(i);
    if (!cells) { if (same && xi === i) reachesTotal = true; break; }
    if (cells.some((y) => stops(book, y, x, T, axis, b))) break;
    if (headerLike(T, cells[0], axis) && !headerLike(T, axis.at(T, side > 0 ? hi : lo, l1), axis)) break;
    miss.push(cells);
    if (same && xi === i && !inline) reachesTotal = true;
  }
  if (!miss.length || miss.length > limit) return null;
  if (!reachesTotal && miss.length > Math.max(1, len / 4)) return null;
  const flat = miss.flat();
  const first = miss[0][0];
  let inside = axis.at(T, side > 0 ? hi : lo, l1), spare = 0;
  while (!inside && spare < 3) inside = axis.at(T, (side > 0 ? hi : lo) - ++spare * side, l1); // the range may end on a spare blank line
  if (!inside || !(numeric(inside) || inside.t === 's')) return null;
  if (inside.f !== null && stops(book, inside, x, T, axis, b)) return null;

  // Someone else accounts for the missing cells: the block is split on purpose.
  const verdict = coveredElsewhere(T, first, x, b, axis);
  if (verdict === 'split') return null;
  for (const y of flat) if (x.refs.some((q) => q.node.k === 'ref' && q.r1 === y.r && q.c1 === y.c)) return null;
  for (const y of flat) for (const u of T.readBy.get(key(y.r, y.c)) ?? []) if (u.refs.some((q) => q.node.k === 'ref' && q.r1 === x.r && q.c1 === x.c)) return null; // e.g. profit = sales - total costs

  const adds = ADDS.has(call.fn) || t.chain;
  const lab = (i) => (axis === V ? rowLabel(T, i, l1) : colLabel(T, l1, i)) ?? null; // each line of the block by its own name
  const missIdx = miss.map((_, k) => start + k * side);
  const missLabels = missIdx.map(lab);
  const own = []; for (let i = lo; i <= Math.min(hi, lo + 40); i++) own.push(lab(i));
  const ownOdd = own.filter((s) => s && NOT_ADDITIVE.test(s)).length > own.length / 2;
  if (missLabels.some((s) => s && TOTALISH.test(s)) && !own.some((s) => s && TOTALISH.test(s))) return null;
  if (adds && !ownOdd && missLabels.some((s) => s && NOT_ADDITIVE.test(s))) return null;
  if (kindOf(first) !== kindOf(inside)) return null;

  // =F10/SUM(C3:C9) where F10 is itself SUM(F3:F9): the two parts of the ratio cover the same lines on purpose.
  if (same && x.refs.some((q) => q.node.k === 'ref' && !q.sheet && at(S, q.r1, q.c1)?.refs?.some((o) => o.node.k === 'range' && o[axis.lo] === lo && o[axis.hi] === hi && o[axis.llo] !== l1))) return null;

  // What do the totals beside it do?
  let cover = 0, agree = 0, nearby = 0;
  for (const d of [0, -1, 1, -2, 2]) for (const e of extents[axis.name].get(`${xi + d}|${R.sheet ?? ''}`) ?? []) {
    if (e.x === x || axis.l(e.x) === xl) continue;
    if (e.llo === l1 && e.lo === lo && e.hi === hi) continue; // another figure about the very same range
    const far = side > 0 ? Math.abs(e.lo - lo) : Math.abs(e.hi - hi); // a sibling covers the same block, so its other end agrees
    if (e.lo <= start && e.hi >= start && far <= 1) { if (d === 0) cover++; else nearby++; } else if (d === 0 && e.lo === lo && e.hi === hi) agree++;
  }

  if (!cover && !agree) cover = nearby; // totals a line or two away are second best
  let conf;
  if (!same) conf = 0.4;
  else if (toward && reachesTotal) conf = inline ? 0.7 : 0.58;
  else if (toward) conf = 0.58; // a blank line, then the total
  else conf = same && inline ? 0.45 : 0.42;
  if (cover > agree) conf += toward ? 0.2 : 0.3;
  else if (cover) conf += 0.08;
  else if (agree >= 3) conf -= agree >= 6 ? 0.28 : 0.2;
  else if (agree) conf -= 0.12;
  if (verdict === 'wider') conf += 0.1;
  if (len === 2) conf -= 0.12; else if (len >= 8) conf += 0.04;
  if (miss.length > 1) conf -= Math.min(0.2, 0.05 * (miss.length - 1));
  if (miss.length >= len) conf -= 0.15;
  if (spare) conf -= 0.05;
  let copies = 0; // lines of the range that hold the very formula of the missing one
  if (first.t === 'f') for (let i = lo; i <= Math.min(hi, lo + 200); i++) if (axis.at(T, i, l1)?.rc === first.rc) copies++;
  const alike = copies ? true : inside.t === first.t && first.t !== 'f';
  if (alike) conf += 0.04; else conf -= first.t === 'f' && inside.t === 'n' ? 0.2 : 0.1;
  if (!toward && miss.length === 1 && reachesHead(T, axis, start, l1, side) && (copies >= len / 2 || likeRows(T, axis, start, lo, hi, l1))) conf += 0.1; // the first entry of the list, made just like the rest
  if (miss.length === 1 && len >= 10 && alike && !agree) conf += first.t === 'f' ? 0.2 : 0.1; // nearly all of a long, uniform list
  if (flat.every((y) => y.v === 0)) conf -= 0.15;
  if (!t.chain && x.refs.length > args.length) conf -= x.refs.some((q) => q.node.k === 'ref' && q[axis.llo] === l1) ? 0.25 : 0.08; // part of a larger, hand-built sum
  const labelled = own.filter(Boolean).length > own.length / 2;
  if (labelled && missLabels.some((s) => !s)) conf -= 0.15;
  if (missLabels.some((s) => s && SEPARATE.test(s))) conf -= 0.25;
  if (t.chain) conf -= 0.05;
  if (!toward && !cover && looksLikeDifferentKind(flat, T, axis, lo, hi, l1)) conf -= 0.12;

  // "Van hire (one-off)", "Total excluding travel": left out on purpose, and the sheet says so. Not if the totals beside it take it in.
  if (cover <= agree && missLabels.some((s) => qualified(s, own))) conf = Math.min(conf, QUIET);
  if (narrows(x, axis)) conf = Math.min(conf, QUIET);
  if (cover <= agree) {
    // Heads next to money, hours next to pieces: another kind of quantity does not belong in the sum.
    const counted = missLabels.some((s) => s && COUNTED.test(s)) && own.filter((s) => s && COUNTED.test(s)).length <= own.length / 3;
    const scale = first.t !== 'f' && looksLikeDifferentKind(flat, T, axis, lo, hi, l1, 8);
    const people = missLabels.some((s) => s && PEOPLE.test(s)) && !own.some((s) => s && PEOPLE.test(s));
    if (counted || (people && scale)) conf = Math.min(conf, QUIET);
    const a = moneyOf(first), c0 = moneyOf(inside);
    if (a !== c0) { if (a && c0) conf = Math.min(conf, QUIET); else conf -= first.fmt && !/^general$/i.test(first.fmt) ? 0.15 : 0.03; }
    // The same formula is the same kind of figure, whatever its size.
    if (!copies && looksLikeDifferentKind(flat, T, axis, lo, hi, l1, 50)) conf = Math.min(conf, QUIET); else if (!copies && toward && looksLikeDifferentKind(flat, T, axis, lo, hi, l1, 20)) conf -= 0.12;
    const members = []; for (let i = lo; i <= hi && members.length < 60; i++) { const y = axis.at(T, i, l1); if (y) members.push(y); }
    if (otherCategory(first, members, axis)) conf = Math.min(conf, QUIET);
  }
  if (hiddenLine(T, axis, missIdx) && cover <= agree) conf = Math.min(conf, QUIET); // put out of sight on purpose, perhaps out of the sum too

  // Build the repaired formula: every range of the call with this extent grows together.
  const end = missIdx.at(-1);
  const grow = (n) => { const q = { ...n, a: { ...n.a }, b: { ...n.b } }; if (side > 0) q.b[axis.pos] = end; else q.a[axis.pos] = end; return q; };
  let fixed;
  if (t.chain) {
    let ast = x.ast;
    for (const i of missIdx) ast = { k: 'bin', op: '+', l: ast, r: { ...R.a, r: axis === V ? i : l1, c: axis === V ? l1 : i } };
    fixed = print(ast);
  } else {
    const nc = { ...call, args: call.args.map((a) => (a && a.k === 'range' && (a === R || (MULTI.has(call.fn) && box(a)[axis.lo] === lo && box(a)[axis.hi] === hi)) ? grow(a) : a)) };
    fixed = print(replaceNode(x.ast, call, nc));
  }
  const [verb, noun] = t.chain ? DO_WORD.SUM : DO_WORD[call.fn] ?? DO_WORD.SUM;
  const range = print(strip(R));
  const mName = missLabels[0] ? clean(missLabels[0], 22) : null;
  const place = missIdx.length === 1 ? axis.name1(missIdx[0]) : `${axis.word}s ${missIdx.map((i) => axis.name1(i).split(' ')[1]).sort((p, q) => (p.length - q.length) || (p < q ? -1 : 1)).filter((_, k, l) => k === 0 || k === l.length - 1).join(' to ')}`;
  const w = where(x);
  const sub = [axis === V ? w.col : w.row, axis === V ? w.row : w.col].find((l) => l && !/^(grand |sub-?)?total$|^sum$|^summe$/i.test(l));
  const head = sub ? `${cap(noun)} for ${clean(sub, 22)}` : `${cap(noun)} in ${w.addr}`;
  return {
    rule: 'range-gap', x, axis, side, edge: start, miss, conf, fam: x.rc,
    title: mName ? `${head} leaves out ${mName} (${place})` : `${head} leaves out ${place}`,
    detail: `${w.addr} ${verb} ${range}, but the figures continue into ${place}${mName ? ` (${mName}${missIdx.length > 1 ? ' and others' : ''})` : ''}.${cover > agree ? ` ${cover === 1 ? 'A total' : `${cover} totals`} beside it ${cover === 1 ? 'does' : 'do'} include ${missIdx.length > 1 ? 'them' : 'it'}.` : ''} It looks like the range was not stretched when ${missIdx.length > 1 ? `${axis.word}s were` : `a ${axis.word} was`} added.`,
    fixes: [{ x, f: fixed }], related: flat.slice(0, 12),
  };
}

function replaceNode(ast, from, to) {
  if (ast === from) return to;
  if (ast === null) return null;
  switch (ast.k) {
    case 'call': return { ...ast, args: ast.args.map((a) => replaceNode(a, from, to)) };
    case 'bin': case 'rangeop': return { ...ast, l: replaceNode(ast.l, from, to), r: replaceNode(ast.r, from, to) };
    case 'un': case 'pct': case 'paren': return { ...ast, x: replaceNode(ast.x, from, to) };
    case 'union': return { ...ast, items: ast.items.map((a) => replaceNode(a, from, to)) };
    default: return ast;
  }
}

/** Not data of the block: it summarises the block, or is computed from the total. */
function stops(book, y, x, T, axis, b) {
  if (y.t !== 'f') return false;
  if (y === x || y.member) return true;
  if (!y.refs) return false;
  for (const q of y.refs) {
    const Q = sheetOf(book, y.S, q.sheet);
    if (Q === x.S && q.r1 <= x.r && q.r2 >= x.r && q.c1 <= x.c && q.c2 >= x.c) return true; // uses the total itself
    if (Q !== T) continue;
    const onLine = q[axis.llo] <= axis.l(y) && q[axis.lhi] >= axis.l(y);
    if (onLine) return true; // reads other cells of its own line: a subtotal, a difference, a running figure
  }
  return false;
}

function coveredElsewhere(T, m, x, b, axis) {
  let wider = false, n = 0;
  const lists = [T[axis.agg].get(axis === V ? m.c : m.r) ?? [], T.aggWide];
  for (const l of lists) for (const e of l) {
    if (++n > 3000) return wider ? 'wider' : null;
    if (e.x === x || m.r < e.r1 || m.r > e.r2 || m.c < e.c1 || m.c > e.c2) continue;
    const overlap = Math.min(e[axis.hi], b[axis.hi]) - Math.max(e[axis.lo], b[axis.lo]) + 1;
    const len = b[axis.hi] - b[axis.lo] + 1;
    if (e[axis.lhi] < b[axis.llo] || e[axis.llo] > b[axis.lhi]) continue;
    if (overlap <= 0) { if (e[axis.hi] > e[axis.lo]) return 'split'; } else if (overlap >= len) { if (m[axis.pos] > b[axis.hi] ? Math.abs(e[axis.lo] - b[axis.lo]) <= 1 : Math.abs(e[axis.hi] - b[axis.hi]) <= 1) wider = true; } else if (overlap < len / 2) return 'split';
  }
  return wider ? 'wider' : null;
}

/** Is the missing line the first one under (or beside) its heading? */
const reachesHead = (T, axis, i, l, side) => side < 0 && axis.at(T, i - 1, l)?.t === 's';
/** Does this line carry the same kinds of entries (a date, a name...) as the lines of the range? A lone label with a figure proves nothing. */
function likeRows(T, axis, i, lo, hi, l) {
  const sig = (k) => { let t = ''; for (let d = 6; d >= 1; d--) { const y = axis.at(T, k, l - d); t += !y ? '.' : y.t === 's' ? 's' : isDate(y) ? 'd' : numeric(y) ? 'n' : 'x'; } return t; };
  const mine = sig(i);
  if (!/[dn]/.test(mine) || mine.replace(/\./g, '').length < 2) return false;
  let same = 0, n = 0;
  for (let k = lo; k <= Math.min(hi, lo + 60); k++) { if (!axis.at(T, k, l)) continue; n++; if (sig(k) === mine) same++; }
  return n >= 3 && same >= n * 0.7;
}
/** Labels of things that are counted, not paid for. */
const COUNTED = /\b(head\s?count|attendance|no\.? of|number of|nos|qty|quantity|days|hours|hrs|minutes|km|kms|miles|kg|litres?|liters?|marks out of|out of|rank|grade|age|weight|distance|area|sq\.? ?(ft|m|feet|metres?|yards?)|sqft|acres?|hectares?|population|capacity|count|anzahl|menge|tage|stunden)\b|#\s/i;
/** Could be a headcount or a cost line ("Staff"), so the size of the figure has to agree. */
const PEOPLE = /\b(students?|members?|people|persons?|staff|employees|workers|visitors|patients|participants|guests|households|families|children|pupils|customers|clients|donors|volunteers|beneficiar\w+|users|seats|rooms|units|pieces|pcs|orders|tickets sold)\b/i;
const NARROW = /\b(excl\w*|without|before|except|only|ohne|net of|ex|domestic|local|foreign|export|international|overseas|core|committed|confirmed|approved|selected|to date|so far|ytd|year to date|until now|bisher|first (half|quarter)|h[12]|chargeable|\w{3,}(?<!pay|receiv|vari|t)able|eligible|deductible|admissible)\b/i;
/** "Claimable", "Total excluding travel", "Total to date": the total's own name says that it leaves something out. */
function narrows(x, axis) {
  const s = axis === V ? rowLabel(x.S, x.r, x.c) ?? colLabel(x.S, x.r, x.c) : colLabel(x.S, x.r, x.c) ?? rowLabel(x.S, x.r, x.c);
  return !!s && NARROW.test(s);
}
/** sheet.hiddenRows may be a set or a list of row numbers. */
function hiddenLine(T, axis, idx) {
  const h = axis === V ? T.hiddenRows : T.hiddenCols;
  return !!h && idx.some((i) => (h.has ? h.has(i) : Array.isArray(h) && h.includes(i)));
}

function looksLikeDifferentKind(cells, T, axis, lo, hi, l, few = 20) {
  const inside = []; for (let i = lo; i <= hi && inside.length < 50; i++) { const y = axis.at(T, i, l); if (y && typeof y.v === 'number' && y.v) inside.push(Math.abs(y.v)); }
  if (inside.length < 2) return false;
  const top = Math.max(...inside), low = Math.min(...inside);
  return cells.some((y) => typeof y.v === 'number' && y.v && (Math.abs(y.v) > top * 20 || Math.abs(y.v) < low / few));
}

// --------------------------------------------------------------------------------------------------------- double-count

/** The cells a plain addition covers, as boxes; null when the formula is not a plain addition of at least two cells. */
function addition(book, x) {
  if (x.add !== undefined) return x.add;
  x.add = null;
  if (!x.ast) return null;
  const boxes = []; let ok = true, minus = false, nested = false;
  const go = (n, s) => {
    if (n === null) return;
    if (n.k === 'paren') return go(n.x, s);
    if (n.k === 'bin' && (n.op === '+' || n.op === '-')) { go(n.l, s); return go(n.r, n.op === '-' ? -s : s); }
    if (n.k === 'call' && (n.fn === 'SUM' || n.fn === 'SUBTOTAL')) {
      if (n.fn === 'SUBTOTAL') { const k = n.args[0]?.v; if (k !== 9 && k !== 109) { ok = false; return; } nested = true; }
      return n.args.slice(n.fn === 'SUBTOTAL' ? 1 : 0).forEach((a) => go(a, s));
    }
    if (n.k === 'call' && WRAP.has(n.fn) && n.fn.startsWith('ROUND')) return go(n.args[0], s);
    if (n.k === 'ref' || n.k === 'range') {
      if (s < 0) minus = true;
      const b = n.k === 'ref' ? { r1: n.r, r2: n.r, c1: n.c, c2: n.c } : box(n);
      boxes.push({ ...b, S: sheetOf(book, x.S, n.sheet), s });
      return;
    }
    ok = false;
  };
  go(x.ast, 1);
  const size = boxes.reduce((n, b) => n + (b.r2 - b.r1 + 1) * (b.c2 - b.c1 + 1), 0);
  if (ok && size >= 2) x.add = { boxes, minus, nested, size };
  return x.add;
}

function doubleCounts(book, S, found) {
  for (const x of S.formulas) {
    if (!x.ast) continue;
    const calls = [];
    walk(x.ast, (n, parent) => { if (n.k === 'call' && ['SUM', 'AVERAGE', 'SUBTOTAL'].includes(n.fn)) calls.push([n, parent]); });
    for (const [call, parent] of calls) for (const R of call.args) {
      if (!R || R.k !== 'range') continue;
      const T = sheetOf(book, S, R.sheet), b = box(R);
      if (!T || (b.r2 > b.r1 && b.c2 > b.c1)) continue; // blocks in two directions are rarely plain lists
      if (parent?.k === 'bin' && parent.op === '/' && parent.r.k === 'num' && parent.r.v === 2) continue; // SUM(everything)/2 is a known trick
      const axis = b.c1 === b.c2 ? V : H, l = b[axis.llo];
      const lineCells = axis.cells(T).get(l) ?? [];
      const inside = slice(lineCells, axis, b[axis.lo], b[axis.hi], 4000);
      if (!inside || inside.length < 3) continue;
      const subs = [];
      for (const y of inside) {
        if (y.t !== 'f' || y === x) continue;
        const add = addition(book, y);
        if (!add) continue;
        // How many of the cells it adds are also in this total?
        let hit = 0, plus = 0;
        for (const q of add.boxes) if (q.S === T && q[axis.llo] <= l && q[axis.lhi] >= l) { const k = Math.max(0, Math.min(q[axis.hi], b[axis.hi]) - Math.max(q[axis.lo], b[axis.lo]) + 1); hit += k; if (q.s > 0) plus += k; }
        if (hit >= 2 && plus >= 1) subs.push({ y, add, whole: hit >= add.size });
        if (subs.length > 60) break;
      }
      if (!subs.length || subs.length > 60 || subs.length > inside.length / 2) continue;
      if (call.fn === 'SUBTOTAL' && subs.every((s) => s.add.nested)) continue; // SUBTOTAL skips other SUBTOTALs
      const use = call.fn === 'SUBTOTAL' ? subs.filter((s) => !s.add.nested) : subs;
      const isUsed = (y) => x.refs.some((q) => q.node.k === 'ref' && q.r1 === y.r && q.c1 === y.c);
      if (use.some((s) => isUsed(s.y))) continue; // already taken out again
      // Balances that feed the next line (this month = last month + in - out) are not subtotals.
      if (use.some((s) => s.add.boxes.some((q) => use.some((o) => o !== s && q.r1 === o.y.r && q.r2 === o.y.r && q.c1 === o.y.c && q.c2 === o.y.c)) && s.add.size <= 3)) continue;
      let conf = 0.82;
      if (use.some((s) => s.add.minus)) conf -= 0.25;
      if (use.some((s) => !s.whole)) conf -= 0.15;
      if (use.some((s) => !TOTALISH.test(rowOrCol(T, s.y, axis) ?? ''))) conf -= 0.1;
      if (call.fn === 'AVERAGE') conf -= 0.15;
      if (use.every((s) => !s.y.v)) conf -= 0.15;
      // Two different repairs: this total was meant for its own section only, or for everything with the subtotals taken out.
      const lastSub = Math.max(...use.map((s) => axis.i(s.y))), own = inside.filter((y) => axis.i(y) > lastSub && numeric(y));
      const parts = splitAround(R, axis, use.map((s) => axis.i(s.y)));
      if (!parts.length) continue;
      const all = print(replaceNode(x.ast, call, { ...call, args: call.args.flatMap((a) => (a === R ? parts : [a])) }));
      const section = own.length ? print(replaceNode(x.ast, call, { ...call, args: call.args.map((a) => (a === R ? { ...R, a: { ...R.a, [axis.pos]: axis.i(own[0]) } } : a)) })) : null;
      const which = own.length ? sectionOrAll(x, use.map((s) => s.y), axis, T, own.length) : 'all';
      const s0 = use[0].y, name = rowOrCol(T, s0, axis);
      const w = where(x), sub = axis === V ? w.col ?? w.row : w.row ?? w.col;
      const noun = call.fn === 'AVERAGE' ? 'Average' : 'Total';
      const also = use.length > 1 ? 'Those cells already add up' : 'That cell already adds up';
      found.push({
        rule: 'double-count', x, conf, related: use.map((s) => s.y), fam: x.rc,
        title: `${sub ? `${noun} for ${clean(sub, 20)}` : `${noun} in ${w.addr}`} counts ${name ? clean(name, 18) : 'a subtotal'} twice (${a1(s0.r, s0.c)})`,
        detail: `${w.addr} covers ${print(strip(R))}, which includes ${list(use.map((s) => s.y))}. ${also} some of the same figures, so they look counted twice.${which === 'section' ? ' It looks like this total should cover only its own section, as the other section totals do.' : ''}`,
        fixes: which ? [{ x, f: which === 'section' ? section : all }] : null,
        note: which ? undefined : `There are two ways to repair this, so none is applied: ${short(section)} if this is the total of its own section, or ${short(all)} if it is meant to cover everything above it.`,
      });
      break;
    }
  }
  joinFamilies(found, 'double-count', S);
}
/** Is x one more section total like the ones it swallowed, or the total over all sections? null when the sheet does not tell. */
function sectionOrAll(x, subs, axis, T, own) {
  const raw = (y) => (rowOrCol(y.S, y, axis) ?? '').replace(/\s+/g, ' ').trim().toLowerCase();
  const mine = raw(x), theirs = subs.map(raw), stem = (t) => (/\s/.test(t) ? t.replace(/\s\S+$/, '') : null);
  const links = (y) => (y.S.readBy.get(key(y.r, y.c)) ?? []).filter((u) => u !== x);
  let section = x.S === T && axis.l(x) === axis.l(subs[0]) && !!mine && theirs.some((t) => t === mine || (stem(t) && stem(t) === stem(mine) && TOTALISH.test(stem(t))));
  // Someone adds both up, or lists them one under the other: they are on the same level.
  for (const y of subs) for (const u of links(y)) for (const v of links(x)) {
    if (u === v ? addition(x.S.book, u) : u.ast.k === 'ref' && v.ast.k === 'ref' && u.S === v.S && Math.abs(u.r - v.r) + Math.abs(u.c - v.c) <= 2) section = true;
  }
  const all = /\b(grand|overall|all|gesamt\w*|whole|everything)\b/i.test(mine) || (/\bsub/.test(theirs[0]) && !/\bsub/.test(mine) && TOTALISH.test(mine)) || (own === 1 && !section);
  return section === all ? null : section ? 'section' : 'all';
}
function slice(cells, axis, lo, hi, cap) {
  let a = 0, z = cells.length;
  while (a < z) { const m = (a + z) >> 1; if (axis.i(cells[m]) < lo) a = m + 1; else z = m; }
  const out = [];
  for (; a < cells.length && axis.i(cells[a]) <= hi; a++) { if (out.length >= cap) return null; out.push(cells[a]); }
  return out;
}
function splitAround(R, axis, skip) {
  const cut = new Set(skip), out = [], b = box(R);
  let from = null;
  for (let i = b[axis.lo]; i <= b[axis.hi] + 1; i++) {
    const keep = i <= b[axis.hi] && !cut.has(i);
    if (keep && from === null) from = i;
    if (!keep && from !== null) {
      const q = { ...R, a: { ...R.a, [axis.pos]: from }, b: { ...R.b, [axis.pos]: i - 1 } };
      out.push(from === i - 1 ? { ...q.a } : q);
      from = null;
    }
  }
  return out;
}
/** The same finding in cells holding the same copied formula is one finding. */
function joinFamilies(found, rule, S) {
  const by = new Map(), drop = new Set();
  for (const f of found) if (f.rule === rule && f.x.S === S && !f.joined) push(by, f.fam, f);
  for (const g of by.values()) {
    if (g.length < 2) continue;
    const [lead, ...rest] = g;
    lead.extra = rest.map((f) => f.x);
    lead.fixes = g.every((f) => f.fixes) ? g.flatMap((f) => f.fixes) : null;
    lead.conf = Math.max(...g.map((f) => f.conf));
    lead.detail += ` The same goes for ${list(lead.extra)}.`;
    lead.joined = true;
    for (const f of rest) drop.add(f);
  }
  if (drop.size) { const keep = found.filter((f) => !drop.has(f)); found.length = 0; for (const f of keep) found.push(f); }
}

// ---------------------------------------------------------------------------------------------------------- drifted-ref

function drifts(book, S, found) {
  for (const axis of [V, H]) for (const seg of stretches(S, axis)) {
    for (let i = 0; i < seg.length;) {
      let j = i + 1;
      while (j < seg.length && seg[i].t === 'f' && seg[j].rc === seg[i].rc) j++;
      if (j - i >= 3 && seg[i].ast && seg[i].rc[0] !== '{') { const f = drift(book, S, axis, seg.slice(i, j)); if (f) found.push(f); }
      i = j;
    }
  }
  // Side by side runs with the same slip are one mistake.
  joinFamilies(found, 'drifted-ref', S);
}

function drift(book, S, axis, run) {
  const x0 = run[0], n = run.length;
  const live = (q, k) => { const T = sheetOf(book, S, q.sheet); return T && numeric(axis.at(T, q[axis.lo] + k, q[axis.llo])); };
  const moving = x0.refs.filter((q) => (q.node.k === 'ref' ? !q.node[axis.abs] : q.node.k === 'range' && !q.node.a[axis.abs] && !q.node.b[axis.abs]));
  const hits = [], products = new Set();
  walk(x0.ast, (n) => { if (n.k === 'call' && n.fn === 'SUMPRODUCT') walk(n, (m) => products.add(m)); });
  for (const q of moving) {
    const T = sheetOf(book, S, q.sheet);
    if (!T) continue;
    if (q.node.k === 'ref') {
      if (T === S && q[axis.lo] === axis.i(x0)) continue; // same row: an ordinary data column
      if (T === S && q[axis.llo] === axis.l(x0) && Math.abs(q[axis.lo] - axis.i(x0)) < 2) continue; // the line just above in its own column: a running figure
      const t0 = axis.at(T, q[axis.lo], q[axis.llo]);
      if (!numeric(t0) || headerLike(T, t0, axis)) continue;
      const others = moving.filter((o) => o !== q && o.node.k === 'ref');
      const checked = Math.min(n, 60);
      const bad = [];
      let alive = 0;
      for (let k = 1; k < checked; k++) {
        const y = axis.at(T, q[axis.lo] + k, q[axis.llo]);
        bad[k] = !y || y.t === 's' || (isPct(t0) && typeof y.v === 'number' && !isPct(y)); // off a percentage, on to something else
        if (others.length ? others.some((o) => live(o, k)) : false) alive++;
      }
      if (alive < (checked - 1) * 0.6) continue;
      const badN = bad.filter(Boolean).length;
      const prev = axis.at(T, q[axis.lo] - 1, q[axis.llo]);
      const ends = bad.findIndex(Boolean);
      // Does the same formula pin other settings from that corner of the sheet?
      const pinned = x0.refs.some((o) => o.node.k === 'ref' && o.node[axis.abs] && (o.sheet ?? null) === (q.sheet ?? null) && Math.abs(o[axis.lo] - q[axis.lo]) <= 3);
      let stack = 0; // settings directly above it
      while (stack < 9 && numeric(axis.at(T, q[axis.lo] - 1 - stack, q[axis.llo]))) stack++;
      const lone = bad[1] && !numeric(prev);
      let conf;
      if (lone && badN >= Math.max(2, (checked - 1) * 0.5)) conf = 0.88;
      else if (lone && bad[2] && t0.t === 'n') conf = 0.84;
      else if (bad[1] && bad[2] && badN >= (checked - 1) * 0.5) conf = t0.t === 'f' && summaryOf(t0) ? 0.88 : 0.72; // the last line of a block, typically its total
      else if (lone && (badN >= 2 || t0.t === 'n')) conf = 0.75;
      else if (T === S && ends > 0 && ends + stack <= Math.min(8, checked * (pinned ? 0.7 : 0.4)) && bad[ends + 1]) conf = 0.62; // a short list of settings, then nothing
      else if (T === S && t0.t === 'n' && checked >= 4 && ends > 0 && ends + stack <= 6 && bad.slice(ends).every(Boolean) && rowLabel(T, t0.r, t0.c)) conf = badN >= 2 ? 0.6 : 0.52; // walks through the labelled settings and out at the bottom
      else continue;
      if (T !== S) conf -= 0.05;
      if (pinned) conf += 0.1;
      hits.push({ q, t0, conf, bad });
      continue;
    }
    // A lookup table or a grand-total range that slides down with each copy.
    const h = q[axis.hi] - q[axis.lo] + 1;
    const fn = products.has(q.node) ? 'SUMPRODUCT' : q.parent?.k === 'call' ? q.parent.fn : null;
    if (h < 2 || !fn) continue;
    const lookup = LOOKUP.has(fn) || fn === 'SUMPRODUCT', sum = fn === 'SUM' || fn === 'MAX' || fn === 'COUNT' || fn === 'AVERAGE';
    if (!lookup && !(sum && x0.ast.k === 'bin')) continue;
    if (isKey(q)) continue;
    if ((fn === 'INDEX' || fn === 'MATCH') && h < 3) continue;
    if (!lookup && h < 3) continue;
    const l = q[axis.llo], cell = (i) => axis.at(T, i, l);
    const before = cell(q[axis.lo] - 1), after = cell(q[axis.hi] + 1), first = cell(q[axis.lo]), last = cell(q[axis.hi]);
    if (!first || !last) continue;
    const data = (y) => !!y && (numeric(y) || y.t === 's') && !(y.t === 'f' && addition(book, y));
    if (data(after) && after.t === last.t) continue;
    if (data(before) && !headerLike(T, before, axis) && before.t === first.t) continue;
    // By the end the range must really have lost rows it needs.
    hits.push({ q, t0: null, conf: lookup ? 0.72 : 0.7, bad: null });
  }
  if (!hits.length) return null;

  // Everything that lost its $ in the same copy has to be pinned again together: criteria and sum range, INDEX and MATCH, two rates.
  const pin = new Set(hits.map((h) => h.q)), size = (q) => q[axis.hi] - q[axis.lo];
  for (const { q } of hits) if (q.node.k === 'range') for (const o of moving) {
    if (o.node.k !== 'range' || isKey(o)) continue;
    if (o.parent === q.parent || size(o) === size(q)) pin.add(o);
  }
  // Something else that moves, off its own row and near the pinned cells, may or may not belong: then nobody can say what the repair is.
  const lead = hits[0], loose = x0.refs.some((o) => {
    if (pin.has(o) || isKey(o) || (o.node.k !== 'ref' && o.node.k !== 'range')) return false;
    if (o.node.k === 'range') { const a = o.node.a[axis.abs], b = o.node.b[axis.abs]; return a && b ? false : a !== b || size(o) > 0; }
    if (o.node[axis.abs]) return false;
    const T = sheetOf(book, S, o.sheet);
    if (T === S && (o[axis.lo] === axis.i(x0) || (o[axis.llo] === axis.l(x0) && Math.abs(o[axis.lo] - axis.i(x0)) < 2))) return false;
    return T === sheetOf(book, S, lead.q.sheet) && Math.abs(o[axis.lo] - lead.q[axis.lo]) <= 3;
  });
  return driftFinding(book, axis, run, lead, [...pin].map((q) => x0.refs.indexOf(q)), loose);
}
/** The value being looked up, as opposed to the table it is looked up in. */
const isKey = (q) => q.parent?.k === 'call' && LOOKUP.has(q.parent.fn) && q.parent.fn !== 'INDEX' && !/IFS?$/.test(q.parent.fn) && q.parent.args[0] === q.node;

function driftFinding(book, axis, run, { q, t0, conf, bad }, pins, loose) {
  const x0 = run[0];
  // The cells of a run are copies, so the n-th reference of one is the n-th reference of all.
  const anchor = (x) => {
    let ast = x.ast;
    for (const k of pins) {
      const n = x.refs[k].node, home0 = x0.refs[k];
      const hold = (m, at0) => ({ ...m, [axis.pos]: at0, [axis.abs]: true });
      ast = replaceNode(ast, n, n.k === 'ref' ? hold(n, home0[axis.lo]) : { ...n, a: hold(n.a, home0[axis.lo]), b: hold(n.b, home0[axis.hi]) });
    }
    return print(ast);
  };
  const fixes = run.slice(1).map((x) => ({ x, f: anchor(x) })).filter((f) => f.f !== print(f.x.ast));
  if (!fixes.length) return null;
  const x = run[1], w = where(x);
  const home = print(strip(q.node));
  const T = sheetOf(book, x0.S, q.sheet);
  const what = t0 ? clean((rowLabel(T, t0.r, t0.c) ?? colLabel(T, t0.r, t0.c)) || home, 22) : null;
  const heading = clean((axis === V ? w.col ?? w.row : w.row ?? w.col) || w.addr, 20);
  const step = refs(x.ast).find((o) => o.node.k === q.node.k && o[axis.lo] === q[axis.lo] + 1 && o[axis.llo] === q[axis.llo]);
  const second = step ? print(strip(step.node)) : null;
  const k = bad ? bad.findIndex(Boolean) : -1;
  return {
    rule: 'drifted-ref', x, conf: loose ? Math.min(conf, QUIET) : conf, fam: x0.rc, base: x0, fixes: loose ? null : fixes, extra: run.slice(2), related: [x0],
    note: loose ? 'Another reference in this formula moves as well and it is not clear whether it should, so no fix is offered.' : undefined,
    title: t0 ? `${heading} stops using ${what === heading ? home : what} (${w.addr})` : `${heading}: the lookup range slides away (${w.addr})`,
    detail: t0
      ? `${a1(x0.r, x0.c)} uses ${home}${what && what !== home ? ` (${what})` : ''}, but the next cell uses ${second}${k === 1 ? ', which holds no number' : ''}, and so on down the line. It looks like the reference should stay fixed on ${home} when copied.`
      : `${a1(x0.r, x0.c)} reads the whole of ${home}, but each copy moves one ${axis.word} further (${a1(x.r, x.c)} reads ${second}), so later cells miss part of the list. It looks like the range should stay fixed.`,
  };
}

// ---------------------------------------------------------------------------------------------------------- text-number

const MONEY_WORD = '(?:Rs\\.?|R\\$|INR|USD|EUR|GBP|CHF|AED|CAD|AUD|BRL|THB|NGN|KES|PKR|BDT|LKR|NPR|ZAR|[₹$€£¥₦₨₱₩৳฿])';
const MONEY_BEFORE = new RegExp(`^${MONEY_WORD}\\s*`, 'i'), MONEY_AFTER = new RegExp(`\\s*(?:${MONEY_WORD}|/[-=]|only)$`, 'i');
/**
 * Every number this text could stand for. Usually one ("1,234.50", " 12 ", "(300)", "Rs. 9,900", "5000/-", "12%"), none when it is
 * not a number, and two for "1.234" or "12,345", where a point or comma before three digits is a decimal sign in one country and a
 * thousands sign in the next. Each reading is { v, comma } with comma telling whether the decimal sign would be a comma.
 */
function readings(text) {
  let s = text.replace(/[\u00a0\u2007\u202f\u200b\ufeff]/g, ' ').trim().replace(/^'/, '');
  if (!/\d/.test(s) || s.length > 28) return [];
  let sign = 1, scale = 1;
  const minus = () => { if (/^[-−+]/.test(s)) { if (s[0] !== '+') sign *= -1; s = s.slice(1).trim(); } };
  if (/^\(.*\)$/.test(s)) { sign = -1; s = s.slice(1, -1).trim(); }
  minus();
  s = s.replace(MONEY_BEFORE, '');
  for (let k = 0; k < 2; k++) s = s.replace(MONEY_AFTER, '');
  s = s.trim();
  if (/^\(.*\)$/.test(s)) { sign = -1; s = s.slice(1, -1).trim(); }
  if (/^\d.*-$/.test(s)) { sign = -1; s = s.slice(0, -1).trim(); }
  minus();
  if (s.endsWith('%')) { scale = 0.01; s = s.slice(0, -1).trim(); }
  const one = (t, comma = null) => { const v = Number(t); return Number.isFinite(v) ? [{ v: sign * (scale === 1 ? v : v / 100), comma }] : []; };
  let m;
  if ((m = /^([1-9]\d{0,2})([.,])(\d{3})$/.exec(s))) {
    const dec = one(`${m[1]}.${m[3]}`, m[2] === ',')[0], tho = one(m[1] + m[3], m[2] === '.')[0];
    return [tho, dec];
  }
  if (/^\d+$/.test(s)) return one(s);
  if (/^\d*\.\d+$/.test(s)) return one(s, false);
  if (/^\d+,\d{2}$/.test(s) || /^0,\d+$/.test(s)) return one(s.replace(',', '.'), true);
  if (/^\d{1,3}(,\d{2,3})*,\d{3}(\.\d+)?$/.test(s)) return one(s.replace(/,/g, ''), false);
  if (/^\d{1,3}( \d{3})+(\.\d+)?$/.test(s)) return one(s.replace(/ /g, ''));
  if (/^\d{1,3}( \d{3})+,\d+$/.test(s)) return one(s.replace(/ /g, '').replace(',', '.'), true);
  if (/^\d{1,3}(['’]\d{3})+(\.\d+)?$/.test(s)) return one(s.replace(/['’]/g, ''));
  if (/^\d{1,3}(\.\d{3})+,\d+$/.test(s) || /^\d{1,3}(\.\d{3}){2,}$/.test(s)) return one(s.replace(/\./g, '').replace(',', '.'), true);
  return [];
}
/** The number a text stands for; null when it is not a number or could be two. */
export function readNumber(text) {
  const r = readings(text);
  return r.length === 1 ? r[0].v : null;
}

/** Picks between two readings from what the workbook shows; null when it does not settle the matter. */
function settle(book, x, pair, near) {
  const votes = [];
  // Other texts here that can only be read one way.
  if (!book.decimal) {
    book.decimal = { comma: 0, point: 0 };
    let n = 0;
    for (const S of book.sheets) for (const y of S.g.values()) {
      if (y.t !== 's' || !/\d[.,]\d/.test(y.v) || ++n > 20000) continue;
      const r = readings(y.v);
      if (r.length === 1 && r[0].comma !== null) book.decimal[r[0].comma ? 'comma' : 'point']++;
    }
  }
  const { comma, point } = book.decimal;
  if (comma !== point && Math.min(comma, point) * 4 <= Math.max(comma, point)) votes.push(pair.find((p) => p.comma === comma > point));
  // The size of the plain numbers around it.
  const sizes = near.map((y) => Math.abs(y.v)).filter(Boolean).sort((a, b) => a - b);
  if (sizes.length >= 2) {
    const fits = pair.filter((p) => Math.abs(p.v) >= sizes[0] / 6 && Math.abs(p.v) <= sizes.at(-1) * 6);
    if (fits.length === 1) votes.push(fits[0]);
  }
  // Neighbours always shown with three decimals, or in whole thousands.
  const fmts = near.map((y) => y.fmt).filter((f) => f && !/^general$/i.test(f));
  if (fmts.length >= 2) {
    if (fmts.every((f) => /0\.000(?!0)/.test(f))) votes.push(pair[1]);
    else if (near.every((y) => Number.isInteger(y.v)) && fmts.every((f) => /#,##0(?!\.)/.test(f))) votes.push(pair[0]);
  }
  return votes.length && votes.every((v) => v === votes[0]) ? votes[0] : null;
}

const READS_NUMBERS = new Set(['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'SUBTOTAL', 'SUMPRODUCT', 'SUMIF', 'SUMIFS', 'AVERAGEIF', 'AVERAGEIFS', 'MEDIAN', 'STDEV', 'PRODUCT']);

function textNumbers(book, S, found) {
  // Text cells that read as numbers, wherever a total looks at them.
  const by = new Map();
  for (const x of S.g.values()) {
    const formula = x.t === 'f' && x.ast && typeof x.v === 'string';
    if (x.t !== 's' && !formula) continue;
    const options = readings(String(x.v));
    if (!options.length) continue;
    let hit = null;
    for (const e of candidatesFor(S, x)) {
      if (e.r1 === e.r2 && e.c1 === e.c2) continue;
      const q = e.x.refs.find((o) => o.r1 === e.r1 && o.r2 === e.r2 && o.c1 === e.c1 && o.c2 === e.c2);
      if (q?.parent?.k === 'call' && READS_NUMBERS.has(q.parent.fn)) {
        const at0 = q.parent.args.indexOf(q.node);
        if ((q.parent.fn.endsWith('IF') && at0 === 0 && q.parent.args.length > 2) || (q.parent.fn.endsWith('IFS') && at0 > 0)) continue; // a criteria column may well be text
        hit = e; break;
      }
    }
    if (!hit) continue;
    const axis = hit.r2 > hit.r1 ? V : H;
    // Compare with the rest of that stretch of the range.
    let nums = 0, texts = 0;
    const near = [];
    const lo = Math.max(hit[axis.lo], axis.i(x) - 60), hi = Math.min(hit[axis.hi], axis.i(x) + 60);
    for (let i = lo; i <= hi; i++) { const y = axis.at(S, i, axis.l(x)); if (!y || y === x) continue; if (numeric(y)) { nums++; if (typeof y.v === 'number') near.push(y); } else if (typeof y.v === 'string' && !readings(y.v).length) texts++; }
    if (nums < 2 || texts > nums) continue;
    const top = axis.i(x) === hit[axis.lo];
    const raw = String(x.v).trim();
    const pick = options.length === 1 ? options[0] : settle(book, x, options, near), v = (pick ?? options[0]).v;
    let conf = nums >= 5 ? 0.88 : 0.8;
    if (top && isYear({ v }) && (!textBefore(S, x, axis) || [-1, 1].some((d) => { const y = axis.at(S, axis.i(x), axis.l(x) + d); return y && isYear({ v: Number(y.v) }) && Math.abs(Number(y.v) - v) === 1; }))) continue; // a heading caught by the range
    if (texts > 1) conf -= Math.min(0.3, 0.06 * texts);
    if (/^0\d/.test(raw) || /^\d{7,}$/.test(raw)) conf -= 0.35; // codes, phone numbers
    if (v === 0) conf = Math.min(conf, QUIET); // skipping a zero changes no total
    if (NOT_ADDITIVE.test(colLabel(S, x.r, x.c) ?? '') && /\b(code|id|phone|tel|zip|pin|no|number)\b/i.test(colLabel(S, x.r, x.c))) conf -= 0.4;
    if (formula) conf -= 0.1;
    if (!pick) conf = Math.min(conf, QUIET);
    push(by, `${axis === V || formula ? `c${x.c}` : `r${x.r}`}${formula ? 'f' : ''}${pick ? '' : '?'}`, { x, v, conf, hit, raw, formula, both: pick ? null : options.map((o) => o.v) });
  }
  for (const g of by.values()) {
    g.sort((p, q) => p.x.r - q.x.r || p.x.c - q.x.c);
    const { x, v, conf, hit, raw, formula, both } = g[0];
    const extra = g.slice(1);
    found.push({
      rule: 'text-number', x, conf, extra: extra.map((e) => e.x), related: [hit.x],
      title: `${called(x, 24)} is stored as text, so totals skip it`,
      detail: `${a1(x.r, x.c)} looks like the number ${both ? both.join(' or ') : v}, but it is stored as text ("${clean(raw, 20)}"). ${hit.x.S === S ? '' : `${hit.x.S.name} `}${a1(hit.x.r, hit.x.c)} reads this range and silently leaves it out.${extra.length ? ` The same goes for ${list(extra.map((e) => e.x))}.` : ''}`,
      fixes: both ? null : g.map((e) => ({ x: e.x, f: e.formula ? unquoted(e) : num(e.v) })).filter((q) => q.f),
      note: both ? `This text can be read as ${both[0]} or as ${both[1]}, depending on whether the mark is a thousands or a decimal sign, so no fix is offered.` : formula ? 'The fix makes the formula return a number instead of text.' : 'The fix replaces the text with the plain number; there was no formula here to repair.',
    });
  }
}
/** Makes a formula return the number itself: IF(A2>5,A2,"0") -> IF(A2>5,A2,0), or VALUE() round text that VALUE() can read. */
function unquoted({ x, raw, v }) {
  let hit = false;
  const ast = mapAst(x.ast, (n) => { if (n.k === 'str' && n.v.trim() === raw) { hit = true; return { k: 'num', v }; } return n; });
  if (hit) return print(ast);
  return /^-?\d+(\.\d+)?$/.test(raw) ? `VALUE(${x.f})` : null;
}
const num = (v) => { const s = String(+v.toPrecision(15)); return /e/i.test(s) ? v.toFixed(12).replace(/\.?0+$/, '') : s; };
function* candidatesFor(S, x) {
  let n = 0;
  for (const l of [S.aggByCol.get(x.c) ?? [], S.aggByRow.get(x.r) ?? [], S.aggWide]) for (const e of l) {
    if (++n > 2000) return;
    if (e.r1 <= x.r && e.r2 >= x.r && e.c1 <= x.c && e.c2 >= x.c) yield e;
  }
}

// ---------------------------------------------------------------------------------------------------------- error-value

const EXPLAIN = {
  '#REF!': 'something the formula used was deleted', '#DIV/0!': 'it divides by zero or by an empty cell', '#VALUE!': 'it does arithmetic on text',
  '#NAME?': 'it uses a function or name Excel does not know (a typing slip, or a missing macro)', '#N/A': 'a lookup did not find what it was looking for', '#NUM!': 'the result is not a valid number', '#NULL!': 'two ranges that do not meet are combined',
};

function errors(book, S, found) {
  const by = new Map(), kinds = {};
  for (const x of S.formulas) {
    const lit = x.ast && hasRefError(x.ast);
    if (!isErr(x.v) && !lit) continue;
    if (x.ast && /\bNA\(\)/i.test(x.f) && x.v?.error === '#N/A') continue; // asked for
    if (!lit && fedByError(book, x)) continue;
    const kind = lit ? '#REF!' : x.v.error;
    let k = `${kind}|${x.ast ? x.rc : id(x)}`;
    if (!by.has(k)) { kinds[kind] = (kinds[kind] ?? 0) + 1; if (kinds[kind] > 20) k = `${kind}|more`; } // nobody reads two hundred of these
    push(by, k, { x, kind, lit });
  }
  for (const g of by.values()) {
    const { x, kind, lit } = g[0];
    let conf = lit ? 0.85 : { '#DIV/0!': 0.55, '#N/A': 0.55, '#VALUE!': 0.72, '#NAME?': 0.6, '#REF!': 0.8, '#NUM!': 0.6 }[kind] ?? 0.6;
    let zero = '';
    if (kind === '#DIV/0!' && x.refs) {
      const d = divisor(x.ast);
      if (d) {
        const T = sheetOf(book, S, d.sheet), y = T && at(T, d.r, d.c);
        zero = ` The divisor ${a1(d.r, d.c)} is ${y ? 'zero' : 'empty'}.`;
        const any = x.refs.some((q) => q.node !== d && q.node.k === 'ref' && numeric(at(sheetOf(book, S, q.sheet) ?? S, q.r1, q.c1)) && at(sheetOf(book, S, q.sheet) ?? S, q.r1, q.c1).v !== 0);
        if (!any) conf -= 0.2; // an unused line of a template
      }
    }
    if (kind === '#N/A' && x.ast) walk(x.ast, (n) => {
      const k = n.k === 'call' && LOOKUP.has(n.fn) && n.args[0];
      if (k && k.k === 'ref' && !zero) { const T = sheetOf(book, S, k.sheet); if (T && !at(T, k.r, k.c)) { zero = ` The cell it looks up, ${a1(k.r, k.c)}, is empty.`; conf = 0.35; } } // waiting for input
    });
    if (kind === '#NAME?' && /_xll\./i.test(x.f)) conf = 0.4; // a missing add-in is not the author's mistake
    if (lit && !isErr(x.v)) conf -= 0.1;
    const rest = g.slice(1).map((e) => e.x);
    found.push({
      rule: 'error-value', x, conf, extra: rest, related: [], fixes: null,
      title: `${called(x, 36)} shows ${kind}${rest.length ? ` (and ${rest.length} more)` : ''}`,
      detail: `${short(x.f)} gives ${kind}: ${/_xll\./i.test(x.f) ? 'it relies on an Excel add-in that was not available' : EXPLAIN[kind] ?? 'the formula cannot be calculated'}.${zero} Everything that uses this cell is affected too.${rest.length ? ` The same goes for ${list(rest)}.` : ''}`,
    });
  }
}
function divisor(ast) { let d = null; walk(ast, (n) => { if (!d && n.k === 'bin' && n.op === '/') { let r = n.r; while (r.k === 'paren') r = r.x; if (r.k === 'ref') d = r; } }); return d; }
function fedByError(book, x) {
  if (!x.refs) return false;
  for (const q of x.refs) {
    const T = sheetOf(book, x.S, q.sheet);
    if (!T) continue;
    if (q.node.k === 'ref') { if (isErr(at(T, q.r1, q.c1)?.v ?? null)) return true; continue; }
    if (!T.errs) {
      T.errs = new Map();
      for (const y of T.g.values()) if (isErr(y.v)) push(T.errs, y.c, y.r);
      for (const l of T.errs.values()) l.sort((a, b) => a - b);
    }
    for (const [col, rows] of T.errs) if (col >= q.c1 && col <= q.c2 && (below(rows, q.r2 + 1) ?? 0) >= q.r1) return true;
  }
  for (const n of namesIn(x.ast)) {
    const def = book.names.find((d) => d.name.toLowerCase() === n);
    if (!def) continue;
    try { for (const q of refs(parse(def.ref))) { const T = sheetOf(book, x.S, q.sheet); if (T && isErr(at(T, q.r1, q.c1)?.v ?? null)) return true; } } catch { /* odd name */ }
  }
  return false;
}
const namesIn = (ast) => { const out = []; walk(ast, (n) => { if (n.k === 'name') out.push(n.v.toLowerCase()); }); return out; };

// ---------------------------------------------------------------------------------------------------------------- merge

const SPECIFIC = { 'drifted-ref': 7, 'range-gap': 6, 'double-count': 5, 'blank-ref': 4, 'text-number': 3, 'typed-over': 3, 'error-value': 2, 'odd-one-out': 1 };

function merge(book, found) {
  const byCell = new Map();
  const keep = [];
  const good = found.filter((f) => f.conf >= MIN_CONFIDENCE - 0.05);
  // Specific explanations first; a vaguer finding about a cell already explained only adds weight.
  good.sort((a, b) => rank(b) - rank(a) || b.conf - a.conf);
  for (const f of good) {
    const cells = [f.x, ...(f.extra ?? [])];
    const fresh = cells.filter((x) => !byCell.has(x));
    if (fresh.length < cells.length) {
      const host = byCell.get(cells.find((x) => byCell.has(x)));
      if (f.rule === 'odd-one-out' && host.rule !== 'odd-one-out') host.conf += 0.05;
      if (f.rule === 'error-value' && host.rule !== 'error-value') host.conf += 0.08;
      if (host.rule === 'error-value' && !host.fixes && f.fixes) { host.fixes = f.fixes; host.detail = f.rule === 'error-value' ? f.detail : host.detail; }
      if (fresh.length < cells.length / 2 || byCell.has(f.x)) continue;
    }
    for (const x of cells) if (!byCell.has(x)) byCell.set(x, f);
    keep.push(f);
  }
  siblingsAcrossSheets(book, keep);
  return safeOnly(book, keep.map(finish).filter(Boolean)).filter((f) => f.confidence >= MIN_CONFIDENCE).sort((a, b) => b.confidence - a.confidence);
}
const rank = (f) => SPECIFIC[f.rule] + (f.rule === 'error-value' && f.fixes ? 6 : 0) - (f.conf < 0.5 ? 0.5 : 0);

/** Twelve monthly sheets from one template: compare the same address on each. */
function siblingsAcrossSheets(book, items) {
  if (book.sheets.length < 3) return;
  for (const f of items) {
    if (f.x.t !== 'f' || !f.fixes || f.rule === 'error-value') continue;
    let same = 0, fixed = 0, wantRc = null;
    const mine = f.fixes.find((q) => q.x === f.x);
    if (!mine) continue;
    try { wantRc = toR1C1(parse(mine.f), f.x.r, f.x.c); } catch { continue; }
    for (const S of book.sheets) { if (S === f.x.S) continue; const y = at(S, f.x.r, f.x.c); if (y?.rc === f.x.rc) same++; else if (y?.rc === wantRc) fixed++; }
    if (fixed >= 2 && fixed > same) f.conf += 0.12;
    else if (same >= 2 && f.rule !== 'blank-ref') f.conf -= 0.08; // though an empty target is wrong however often it was copied
  }
}

/** Ranges that only make sense side by side: criteria and sum range, the factors of SUMPRODUCT, INDEX with its MATCH. */
function pairedRanges(ast) {
  const out = [], isRange = (n) => n && (n.k === 'range' || n.k === 'ref');
  walk(ast, (n) => {
    if (n.k !== 'call') return;
    if (n.fn === 'SUMPRODUCT') { const g = []; n.args.forEach((a) => a && walk(a, (m) => { if (m.k === 'range') g.push(m); })); out.push(['', g]); }
    else if (/^(SUM|AVERAGE)IF$/.test(n.fn)) out.push(['', [n.args[0], n.args[2]].filter(isRange)]);
    else if (/IFS$/.test(n.fn)) out.push(['', n.args.filter((a, i) => isRange(a) && a.k === 'range' && (n.fn === 'COUNTIFS' ? i % 2 === 0 : i === 0 || i % 2 === 1))]);
    else if (n.fn === 'LOOKUP' || n.fn === 'XLOOKUP') out.push(['', [n.args[1], n.args[2]].filter(isRange)]);
    else if (n.fn === 'INDEX' && n.args[0]?.k === 'range') [1, 2].forEach((k) => { const m = n.args[k]; if (m?.k === 'call' && m.fn === 'MATCH' && m.args[1]?.k === 'range') out.push([k === 1 && !(n.args.length === 2 && n.args[0].a.r === n.args[0].b.r) ? 'r' : 'c', [n.args[0], m.args[1]]]); });
  });
  return out.filter(([, g]) => g.length > 1);
}
/** How the ranges of each group sit against the first one; all zero when they are aligned. */
function stagger(ast) {
  return pairedRanges(ast).map(([way, g]) => {
    const b = g.map((n) => (n.k === 'ref' ? { r1: n.r, r2: n.r, c1: n.c, c2: n.c } : box(n))), f = b[0];
    const rows = way ? way === 'r' : f.r2 - f.r1 >= f.c2 - f.c1;
    return b.slice(1).map((q) => (rows ? `${q.r1 - f.r1},${q.r2 - f.r2}` : `${q.c1 - f.c1},${q.c2 - f.c2}`)).join(' ');
  }).join('|');
}
/** Does the repair push ranges out of line that were in line (or differently out of line) in the formula it starts from? */
function skews(fixed, from) {
  const after = stagger(fixed);
  return /[1-9]/.test(after) && after !== (from ? stagger(from) : '');
}
/** Last check with the real calculator: a repair must not turn a working cell into an error. */
function safeOnly(book, findings) {
  if (!book.engine?.whatIf) return findings;
  let left = 200;
  for (const f of findings) {
    if (!f.fix || f.confidence < 0.5 || left-- <= 0) continue;
    try {
      const { values } = book.engine.baseline(), after = book.engine.whatIf(f.fix);
      if (f.fix.some((q) => !isErr(values.get(q.cell) ?? null) && isErr(after.get(q.cell) ?? null))) { f.fix = null; f.confidence = QUIET; f.note = 'No fix is offered: the obvious repair would give an error.'; }
    } catch { /* no calculator, no check */ }
  }
  return findings;
}

function finish(f) {
  let fix = null, skewed = false;
  if (f.fixes) {
    fix = [];
    for (const { x, f: text } of f.fixes) {
      try { parse(text); } catch { continue; }
      if (text === x.f || (x.ast && text === print(x.ast)) || hasRefText(text)) continue;
      if (x.ast && skews(parse(text), (f.base ?? x).ast)) { skewed = true; break; }
      fix.push({ cell: id(x), f: text });
    }
    if (skewed) { fix = null; f.conf = Math.min(f.conf, QUIET); f.note = 'No fix is offered: the ranges in this formula belong together and a simple repair would pull them apart.'; }
    else if (!fix.length) { if (f.rule !== 'error-value') return null; fix = null; }
  }
  const cell = id(f.x);
  const related = [...new Set([...(f.extra ?? []), ...(f.related ?? [])].map(id))].filter((c) => c !== cell);
  const out = { rule: f.rule, cell, related, title: title70(f.title), detail: f.detail, confidence: clamp(f.conf), fix };
  if (f.note) out.note = f.note;
  return out;
}
const hasRefText = (t) => /#REF!/.test(t);
