// Excel values, coercions and worksheet functions. No dependencies; runs in Node and in browsers.
// Values: number | string | boolean | null (blank) | {error}. While evaluating, also Ref, Refs (union) and Arr.

import { colName } from './formula.js';

// ---------------------------------------------------------------- values
const errs = new Map();
/** Interned error value, so errors can be compared with ===. */
export function err(code) { let e = errs.get(code); if (!e) errs.set(code, (e = Object.freeze({ error: code }))); return e; }
export const DIV0 = err('#DIV/0!'), VALUE = err('#VALUE!'), REF = err('#REF!'), NAME = err('#NAME?'), NUM = err('#NUM!'), NA = err('#N/A'), NULL = err('#NULL!');
export const MAX_ROW = 1048576, MAX_COL = 16384;

export class Ref { constructor(s, r1, c1, r2, c2) { this.s = s; this.r1 = r1; this.c1 = c1; this.r2 = r2; this.c2 = c2; this.key = undefined; } }
export class Refs { constructor(items) { this.items = items; } }
export class Arr {
  constructor(rows, cols, data) { this.rows = rows; this.cols = cols; this.data = data; }
  get(r, c) { return this.data[r * this.cols + c]; }
}
export const isErr = (v) => typeof v === 'object' && v !== null && v.error !== undefined;
const num = (x) => (Number.isFinite(x) ? (x === 0 ? 0 : x) : NUM);

/** One cell. x.V[s] is an array of columns, each an array of values by row. */
export function cellValue(x, s, r, c) {
  const col = x.V[s][c];
  if (col === undefined) return null;
  const v = col[r];
  return v === undefined ? null : v;
}
/** Last row worth visiting in a reference: everything below is blank. */
export function usedEnd(x, a) {
  let end = 0;
  const V = x.V[a.s];
  for (let c = a.c1; c <= a.c2 && c < V.length; c++) if (V[c] !== undefined && V[c].length - 1 > end) end = V[c].length - 1;
  return Math.min(a.r2, Math.max(end, a.r1 - 1));
}
const usedCol = (x, a) => Math.min(a.c2, Math.max(x.V[a.s].length - 1, a.c1 - 1));

export function toArr(x, v) {
  if (v instanceof Arr) return v;
  if (v instanceof Refs) { if (v.items.length === 1) v = v.items[0]; else throw VALUE; }
  if (!(v instanceof Ref)) return new Arr(1, 1, [v === undefined ? null : v]);
  let { r1, c1, r2, c2 } = v;
  if (r2 === MAX_ROW) r2 = Math.max(r1, Math.min(r2, x.maxRow));
  if (c2 === MAX_COL) c2 = Math.max(c1, Math.min(c2, x.maxCol));
  const rows = r2 - r1 + 1, cols = c2 - c1 + 1, data = new Array(rows * cols);
  if (rows * cols > 2e7) throw NUM;
  for (let c = 0; c < cols; c++) {
    const col = x.V[v.s][c1 + c];
    for (let r = 0; r < rows; r++) { const t = col === undefined ? undefined : col[r1 + r]; data[r * cols + c] = t === undefined ? null : t; }
  }
  return new Arr(rows, cols, data);
}
const height = (v) => (v instanceof Ref ? v.r2 - v.r1 + 1 : v instanceof Arr ? v.rows : 1);
const width = (v) => (v instanceof Ref ? v.c2 - v.c1 + 1 : v instanceof Arr ? v.cols : 1);
const at = (x, v, r, c) => (v instanceof Ref ? cellValue(x, v.s, v.r1 + r, v.c1 + c) : v instanceof Arr ? v.get(r, c) : v);
const single = (v) => { if (v instanceof Refs) { if (v.items.length === 1) return v.items[0]; throw VALUE; } return v; };

/** Visit non-blank cells (and every array element) of a raw argument. */
function each(x, v, fn) {
  if (v instanceof Refs) { for (const i of v.items) each(x, i, fn); return; }
  if (v instanceof Arr) { for (const d of v.data) fn(d); return; }
  if (!(v instanceof Ref)) { fn(v); return; }
  const V = x.V[v.s], c2 = usedCol(x, v), end = usedEnd(x, v);
  if (v.c1 === v.c2) { const col = V[v.c1]; if (col) for (let r = v.r1; r <= end; r++) { const t = col[r]; if (t !== undefined && t !== null) fn(t, r, v.c1, v.s); } return; }
  for (let r = v.r1; r <= end; r++) for (let c = v.c1; c <= c2; c++) { const col = V[c], t = col === undefined ? undefined : col[r]; if (t !== undefined && t !== null) fn(t, r, c, v.s); }
}

// ---------------------------------------------------------------- dates
const DAY = 86400000;
export function serial(y, m, d, d1904) {
  if (!d1904 && y === 1900 && m === 2 && d === 29) return 60;
  const t = new Date(0); t.setUTCFullYear(y, m - 1, d); t.setUTCHours(0, 0, 0, 0);
  const n = Math.round(t.getTime() / DAY);
  if (d1904) return n + 24107;
  return n + 25569 - (n < -25508 ? 1 : 0); // 1900-03-01 is serial 61; Excel believes in 1900-02-29
}
export function ymd(n, d1904) {
  n = Math.floor(n);
  if (!d1904) {
    if (n === 60) return { y: 1900, m: 2, d: 29, w: 3 };
    if (n === 0) return { y: 1900, m: 1, d: 0, w: 6 };
  }
  const t = new Date((d1904 ? n - 24107 : n - 25569 + (n < 60 ? 1 : 0)) * DAY);
  return { y: t.getUTCFullYear(), m: t.getUTCMonth() + 1, d: t.getUTCDate(), w: d1904 ? t.getUTCDay() : (((n - 1) % 7) + 7) % 7 };
}
const MON = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const monOf = (s) => { const i = MON.indexOf(s.slice(0, 3).toLowerCase()); return i >= 0 && MONTHS[i].toLowerCase().startsWith(s.toLowerCase()) ? i + 1 : s.toLowerCase() === 'sept' ? 9 : 0; };
const dim = (y, m, x) => (y === 1900 && m === 2 && x && !x.d1904 ? 29 : new Date(Date.UTC(y, m, 0)).getUTCDate());
const badDate = (n) => !(n >= 0 && n < 2958466);

function parseTime(s) {
  const m = /^(\d{1,4}):(\d{1,2})(?::(\d{1,2}(?:\.\d+)?))?\s*([ap]m?)?$/i.exec(s) ?? (/^\d{1,2}\s*[ap]m?$/i.test(s) ? [s, parseInt(s, 10), 0, 0, /[ap]m?$/i.exec(s)[0]] : null);
  if (!m) return null;
  let h = +m[1]; const mi = +m[2], sec = +(m[3] ?? 0);
  if (mi > 59 || sec >= 60) return null;
  if (m[4]) { if (h > 12 || h < 1) return null; h = (h % 12) + (/^p/i.test(m[4]) ? 12 : 0); }
  return (h * 3600 + mi * 60 + sec) / 86400;
}
function parseDate(s, x) {
  let m, y, mo, d;
  if ((m = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/.exec(s))) { y = +m[1]; mo = +m[2]; d = +m[3]; }
  else if ((m = /^(\d{1,2})[-/](\d{1,2})[-/](\d{4}|\d{2})$/.exec(s))) { mo = +m[1]; d = +m[2]; y = m[3]; }
  else if ((m = /^(\d{1,2})[-/ ]([a-z]{3,9})\.?[-/ ,]+(\d{4}|\d{2})$/i.exec(s))) { d = +m[1]; mo = monOf(m[2]); y = m[3]; }
  else if ((m = /^([a-z]{3,9})\.? (\d{1,2}),? +(\d{4})$/i.exec(s))) { mo = monOf(m[1]); d = +m[2]; y = m[3]; }
  else if ((m = /^([a-z]{3,9})[-/ ](\d{4}|\d{2})$/i.exec(s))) { mo = monOf(m[1]); d = 1; y = m[2]; if (y.length === 2 && +y <= 31) return null; } // "Mar 5" depends on today
  else return null;
  if (typeof y === 'string') y = y.length === 2 ? +y + (+y < 30 ? 2000 : 1900) : +y;
  if (mo < 1 || mo > 12 || d < 1 || y < (x?.d1904 ? 1904 : 1900) || y > 9999 || (d > dim(y, mo) && !(y === 1900 && mo === 2 && d === 29))) return null;
  return y === 1900 && mo === 2 && d === 29 ? 60 : serial(y, mo, d, x?.d1904);
}
export function parseDateTime(s, x) {
  s = s.trim();
  const t = parseTime(s);
  if (t !== null) return t;
  const d = parseDate(s, x);
  if (d !== null) return d;
  const m = /^(.+?)[ T]+(\d{1,2}:.+|\d{1,2} ?[ap]m?)$/i.exec(s);
  if (!m) return null;
  const a = parseDate(m[1].trim(), x), b = parseTime(m[2]);
  return a === null || b === null ? null : a + b;
}
/** What Excel makes of text where it wants a number; null when it is not one. US conventions. */
export function parseNumber(s, x) {
  const t = s.trim();
  if (t === '') return null;
  const ch = t.charCodeAt(0);
  if (ch > 57 && !/^[a-z$€£¥₹]/i.test(t)) return null;
  if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(t)) { const n = Number(t); return Number.isFinite(n) ? n : null; }
  const m = /^(\()?([+-]?)\s*[$€£¥₹]?\s*([+-]?)((?:\d{1,3}(?:,\d{3})+|\d+)?(?:\.\d*)?(?:e[+-]?\d+)?)\s*(%?)\s*(\))?$/i.exec(t);
  if (m && /\d/.test(m[4]) && !/^e/i.test(m[4]) && !!m[1] === !!m[6] && !(m[2] && m[3])) {
    const n = Number(m[4].replace(/,/g, '')) / (m[5] ? 100 : 1);
    return m[1] || m[2] === '-' || m[3] === '-' ? -n : n;
  }
  const f = /^([+-]?)(\d+) (\d{1,5})\/(\d{1,5})$/.exec(t);
  if (f && +f[4]) return (f[1] === '-' ? -1 : 1) * (+f[2] + f[3] / f[4]);
  return parseDateTime(t, x);
}

// ---------------------------------------------------------------- coercion
/** Number to text the way "&" does it: General format, at most 15 significant digits. */
export function numText(n) {
  if (Number.isInteger(n) && Math.abs(n) < 1e15) return String(n);
  let [m, e] = Math.abs(n).toExponential(14).split('e');
  e = +e;
  const digits = m.replace('.', '').replace(/0+$/, '') || '0', sign = n < 0 ? '-' : '';
  if (e >= 20 || (e < -4 && digits.length - e > 20)) return `${sign}${digits[0]}${digits.length > 1 ? '.' + digits.slice(1) : ''}E${e < 0 ? '-' : '+'}${String(Math.abs(e)).padStart(2, '0')}`;
  if (e < 0) return `${sign}0.${'0'.repeat(-e - 1)}${digits}`;
  return sign + (digits.length <= e + 1 ? digits.padEnd(e + 1, '0') : `${digits.slice(0, e + 1)}.${digits.slice(e + 1)}`);
}
export function toNum(v, x) {
  if (typeof v === 'number') return v;
  if (v === null || v === undefined) return 0;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (typeof v === 'string') { const n = parseNumber(v, x); return n === null ? VALUE : n; }
  return isErr(v) ? v : VALUE;
}
export function toStr(v) {
  if (typeof v === 'string') return v;
  if (v === null || v === undefined) return '';
  if (typeof v === 'number') return numText(v);
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return isErr(v) ? v : VALUE;
}
export function toBool(v) {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (v === null || v === undefined) return false;
  if (typeof v === 'string') { const u = v.trim().toUpperCase(); return u === 'TRUE' ? true : u === 'FALSE' ? false : VALUE; }
  return isErr(v) ? v : VALUE;
}

const collator = new Intl.Collator('en', { sensitivity: 'accent' });
const rankOf = (v) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
const same15 = (a, b) => a === b || (Math.abs(a - b) <= 1e-14 * Math.abs(a) && a.toPrecision(15) === b.toPrecision(15));
export function cmpText(a, b) {
  if (a === b) return 0;
  const p = a.toLowerCase(), q = b.toLowerCase();
  if (p === q) return 0;
  if (/^[a-z0-9]*$/.test(p) && /^[a-z0-9]*$/.test(q)) return p < q ? -1 : 1;
  return collator.compare(p, q) || (p < q ? -1 : 1);
}
/** Order of two non-error values: number < text < boolean. Blank takes the other side's type. */
export function compare(a, b) {
  if (typeof a === 'number' && typeof b === 'number') return a === b || same15(a, b) ? 0 : a < b ? -1 : 1;
  if (a === null) { if (b === null) return 0; a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0; }
  if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  const p = rankOf(a), q = rankOf(b);
  if (p !== q) return p < q ? -1 : 1;
  if (p === 0) return same15(a, b) ? 0 : a < b ? -1 : 1;
  if (p === 1) return cmpText(a, b);
  return a === b ? 0 : a ? 1 : -1;
}

export function power(a, b) {
  if (a === 0 && b === 0) return NUM;
  if (a === 0 && b < 0) return DIV0;
  return num(a ** b);
}
const p15 = (v) => (Number.isInteger(v) || Math.abs(v) >= 1e15 ? v : Number(v.toPrecision(15)));
const scale = (v, d) => p15(d >= 0 ? v * 10 ** d : v / 10 ** -d);
const unscale = (v, d) => (d >= 0 ? (d > 22 ? Number(`${v}e-${d}`) : v / 10 ** d) : v * 10 ** -d);
function rounder(f) {
  return (v, d) => {
    d = Math.trunc(d);
    if (d > 300 || v === 0) return v;
    if (d < -300) return 0;
    const a = Math.abs(v), t = scale(a, d);
    if (t >= 1e15) return v;
    return num(Math.sign(v) * unscale(f(t), d));
  };
}
export const round = rounder((t) => Math.floor(t + 0.5)), roundUp = rounder(Math.ceil), roundDown = rounder(Math.floor);

// ---------------------------------------------------------------- memos over ranges
// Ranges a formula reads are final when it reads them, so their aggregates can be shared within a pass.
// A what-if (x.base set) may use the baseline's memo only for columns it has not touched.
function memoOf(x, a) {
  if (!x.base) return x.memo;
  const V = x.V[a.s], B = x.base.V[a.s];
  if (V === B) return x.base.memo;
  for (let c = a.c1; c <= a.c2 && (c < V.length || c < B.length); c++) if (V[c] !== B[c]) return x.memo;
  return x.base.memo;
}
class Stats {
  constructor() { this.end = 0; this.sum = 0; this.n = 0; this.min = Infinity; this.max = -Infinity; this.err = null; this.all = 0; }
  add(v) {
    if (typeof v === 'number') { this.sum += v; this.n++; if (v < this.min) this.min = v; if (v > this.max) this.max = v; this.all++; }
    else if (v !== null && v !== undefined) { this.all++; if (this.err === null && typeof v === 'object') this.err = v; }
  }
  /** add() for a stretch of one column, in local variables: this is the hottest loop there is. */
  scan(col, from, end) {
    let { sum, n, min, max, err, all } = this;
    for (let r = from; r <= end; r++) {
      const v = col[r];
      if (typeof v === 'number') { sum += v; n++; if (v < min) min = v; if (v > max) max = v; } else if (v !== null && v !== undefined) { all++; if (err === null && typeof v === 'object') err = v; }
    }
    this.all = all + n - this.n; this.sum = sum; this.n = n; this.min = min; this.max = max; this.err = err;
  }
}
/** Sum, count, min, max and first error of the numbers in a reference. Running totals extend the previous result. */
function refStats(x, a) {
  const end = usedEnd(x, a), one = a.c1 === a.c2;
  if ((end - a.r1 + 1) * (a.c2 - a.c1 + 1) <= 24) { const s = new Stats(); each(x, a, (v) => s.add(v)); return s; }
  const m = memoOf(x, a), key = (a.key ??= one ? `S${a.s},${a.c1},${a.r1}` : `S${a.s},${a.c1},${a.r1},${a.c2},${a.r2}`);
  let s = m.get(key);
  if (s && s.end === end) return s;
  if (one) {
    const col = x.V[a.s][a.c1];
    if (s && s.end > end) s = null; // the callers only read a Stats at once, so a longer range can extend it in place
    const from = s ? s.end + 1 : a.r1, had = m.has(key);
    s ??= new Stats();
    if (col) s.scan(col, from, end);
    s.end = end;
    if (!had || from > a.r1) m.set(key, s);
    return s;
  }
  s = new Stats(); each(x, a, (v) => s.add(v)); s.end = end; m.set(key, s);
  return s;
}
/** value -> rows, for one-column references looked at more than once. Null means "scan instead". */
function colIndex(x, a, crit) {
  if (a.c1 !== a.c2) return null;
  const end = usedEnd(x, a);
  if (end - a.r1 < 32) return null;
  const m = memoOf(x, a), key = `${crit ? 'C' : 'L'}${a.s},${a.c1},${a.r1},${a.r2}`, seen = m.get(key);
  if (seen === undefined) { m.set(key, 1); return null; }
  if (seen !== 1) return seen;
  const ix = new Map(), col = x.V[a.s][a.c1] ?? [];
  for (let r = a.r1; r <= end; r++) {
    const v = col[r];
    if (v === undefined || v === null) continue;
    const k = crit ? critKey(v, x) : typeof v === 'string' ? v.toLowerCase() : v;
    const l = ix.get(k);
    if (l) l.push(r); else ix.set(k, [r]);
  }
  m.set(key, ix);
  return ix;
}

// ---------------------------------------------------------------- criteria
const critKey = (v, x) => {
  if (typeof v === 'string') { const n = parseNumber(v, x); return n === null ? v.toLowerCase() : p15(n); }
  return typeof v === 'number' ? p15(v) : v;
};
export function wildcard(p, whole = true) {
  let s = '';
  for (let i = 0; i < p.length; i++) {
    const ch = p[i];
    if (ch === '~' && '*?~'.includes(p[i + 1] ?? ' ')) s += '\\' + p[++i];
    else s += ch === '*' ? '[\\s\\S]*' : ch === '?' ? '[\\s\\S]' : ch.replace(/[\\^$.|+()[\]{}/-]/g, '\\$&');
  }
  return new RegExp(whole ? `^${s}$` : s, 'iu');
}
const wild = (s) => /[*?~]/.test(s);
/** Compile a COUNTIF-style criterion. `key` is set when an index lookup can answer it. */
export function criterion(c, x) {
  if (c === null || c === undefined) c = 0;
  if (typeof c === 'number') { const k = p15(c); return { key: k, test: (v) => (typeof v === 'number' ? v === c || p15(v) === k : typeof v === 'string' && critKey(v, x) === k) }; }
  if (typeof c === 'object') return { key: c, test: (v) => v === c };
  if (typeof c === 'boolean') return { key: c, test: (v) => v === c };
  const m = /^(<=|>=|<>|=|<|>)?([\s\S]*)$/.exec(c), op = m[1] ?? '', t = m[2];
  if (t === '') {
    if (op === '') return { blank: true, test: (v) => v === null || v === '' };
    if (op === '=') return { blank: true, test: (v) => v === null };
    if (op === '<>') return { test: (v) => v !== null };
    return { test: () => false };
  }
  const n = parseNumber(t, x), u = t.toUpperCase();
  const b = u === 'TRUE' ? true : u === 'FALSE' ? false : null, e = /^#(REF!|DIV\/0!|N\/A|NAME\?|NULL!|NUM!|VALUE!)$/.test(u) ? err(u) : null;
  if (op === '' || op === '=' || op === '<>') {
    let r;
    if (n !== null) r = criterion(n, x);
    else if (b !== null) r = criterion(b, x);
    else if (e) r = criterion(e, x);
    else if (wild(t)) { const re = wildcard(t); r = { test: (v) => typeof v === 'string' && re.test(v) }; }
    else { const l = t.toLowerCase(); r = { key: l, test: (v) => typeof v === 'string' && (v === t || v.toLowerCase() === l) }; }
    return op === '<>' ? { blank: true, test: (v) => !r.test(v) } : r;
  }
  const want = n ?? b ?? t, k = rankOf(want);
  const ok = op === '<' ? (d) => d < 0 : op === '>' ? (d) => d > 0 : op === '<=' ? (d) => d <= 0 : (d) => d >= 0;
  return { test: (v) => v !== null && typeof v !== 'object' && rankOf(v) === k && ok(compare(v, want)) };
}
/** Visit positions (r, c offsets) where every (range, criterion) pair matches. Returns blank matches beyond the used area. */
function matching(x, pairs, extra, fn) {
  const a0 = pairs[0][0], cols = width(a0), crits = pairs.map(([, c]) => criterion(c, x));
  let end = 0, best = null;
  for (const [a] of pairs) if (a instanceof Ref) end = Math.max(end, usedEnd(x, a) - a.r1 + 1); else throw VALUE;
  if (extra instanceof Ref) end = Math.max(end, usedEnd(x, extra) - extra.r1 + 1);
  if (cols === 1) pairs.forEach(([a], i) => {
    if (crits[i].key === undefined) return;
    const ix = colIndex(x, a, true);
    if (!ix) return;
    const rows = ix.get(crits[i].key) ?? [];
    if (!best || rows.length < best.rows.length) best = { rows, i };
  });
  if (best) {
    const off = pairs[best.i][0].r1;
    outer: for (const row of best.rows) {
      const r = row - off;
      for (let i = 0; i < pairs.length; i++) if (i !== best.i && !crits[i].test(cellValue(x, pairs[i][0].s, pairs[i][0].r1 + r, pairs[i][0].c1))) continue outer;
      fn(r, 0);
    }
    return 0;
  }
  end = Math.min(end, height(a0));
  const V = pairs.map(([a]) => x.V[a.s]);
  for (let c = 0; c < cols; c++) {
    if (cols > 64 && !crits.some((k) => k.blank) && pairs.some(([a], i) => V[i][a.c1 + c] === undefined)) continue;
    outer2: for (let r = 0; r < end; r++) {
      for (let i = 0; i < pairs.length; i++) {
        const a = pairs[i][0], col = V[i][a.c1 + c], v = col === undefined ? undefined : col[a.r1 + r];
        if (!crits[i].test(v === undefined ? null : v)) continue outer2;
      }
      fn(r, c);
    }
  }
  return crits.every((k) => k.test(null)) ? (height(a0) - end) * cols : 0;
}
const pairsOf = (args) => {
  const p = [];
  if (args.length % 2) throw VALUE;
  for (let i = 0; i < args.length; i += 2) p.push([single(args[i]), args[i + 1]]);
  for (const [a] of p) if (!(a instanceof Ref) || height(a) !== height(p[0][0]) || width(a) !== width(p[0][0])) throw VALUE;
  return p;
};
/** Numbers of `sum` where the criteria hold. */
function pickIf(x, pairs, sum) {
  const out = [], c0 = single(sum);
  if (!(c0 instanceof Ref)) throw VALUE;
  matching(x, pairs, c0, (r, c) => {
    const v = cellValue(x, c0.s, c0.r1 + r, c0.c1 + c);
    if (typeof v === 'number') out.push(v); else if (isErr(v)) throw v;
  });
  return out;
}
const like = (a, shape) => { a = single(a); shape = single(shape); return a instanceof Ref && shape instanceof Ref ? new Ref(a.s, a.r1, a.c1, Math.min(MAX_ROW, a.r1 + height(shape) - 1), Math.min(MAX_COL, a.c1 + width(shape) - 1)) : a; };

// ---------------------------------------------------------------- number lists
/** Numbers the way SUM sees them: text and booleans in ranges and arrays are skipped, direct arguments are coerced. */
function numbers(x, args, all = false) {
  const out = [];
  for (const a of args) {
    if (a instanceof Ref || a instanceof Refs || a instanceof Arr) {
      each(x, a, (v) => {
        if (typeof v === 'number') out.push(v);
        else if (isErr(v)) throw v;
        else if (all && v !== null) out.push(v === true ? 1 : 0);
      });
    } else { const n = toNum(a, x); if (isErr(n)) throw n; out.push(n); }
  }
  return out;
}
function stats(x, args) {
  if (args.length === 1 && args[0] instanceof Ref) return refStats(x, args[0]);
  const s = new Stats();
  for (const a of args) {
    if (a instanceof Ref) {
      const t = refStats(x, a);
      s.sum += t.sum; s.n += t.n; s.all += t.all; if (t.min < s.min) s.min = t.min; if (t.max > s.max) s.max = t.max; s.err ??= t.err;
    } else if (a instanceof Refs || a instanceof Arr) each(x, a, (v) => s.add(v));
    else { const n = toNum(a, x); if (isErr(n)) s.err ??= n; else s.add(n); }
  }
  return s;
}
const sum = (l) => { let s = 0; for (const v of l) s += v; return s; };
const mean = (l) => sum(l) / l.length;
const devsq = (l) => { const m = mean(l); let s = 0; for (const v of l) s += (v - m) ** 2; return s; };
const variance = (l, k) => (l.length - k <= 0 ? DIV0 : num(devsq(l) / (l.length - k)));
const sqrtOf = (v) => (isErr(v) ? v : Math.sqrt(v));
const asc = (l) => l.slice().sort((a, b) => a - b);
function mode(l) {
  const n = new Map(); let best = null, top = 1;
  for (const v of l) n.set(v, (n.get(v) ?? 0) + 1);
  for (const [v, k] of n) if (k > top) { best = v; top = k; }
  return best === null ? NA : best;
}
const median = (l) => { if (!l.length) return NUM; const s = asc(l), h = s.length >> 1; return s.length % 2 ? s[h] : (s[h - 1] + s[h]) / 2; };
function percentile(l, p, exc) {
  const s = asc(l), n = s.length;
  if (!n || p < 0 || p > 1 || (exc && (p * (n + 1) < 1 || p * (n + 1) > n))) return NUM;
  const k = exc ? p * (n + 1) - 1 : p * (n - 1), f = Math.floor(k + 1e-12);
  return f + 1 < n ? s[f] + (k - f) * (s[f + 1] - s[f]) : s[n - 1];
}
const kth = (l, k, big) => { k = big ? Math.ceil(k) : Math.floor(k); if (!l.length || k < 1 || k > l.length) return NUM; const s = asc(l); return big ? s[s.length - k] : s[k - 1]; };
function rank(x, v, ref, order, avg) {
  const l = numbers(x, [ref]); let better = 0, eq = 0;
  for (const n of l) if (n === v || same15(n, v)) eq++; else if (order ? n < v : n > v) better++;
  return eq ? better + 1 + (avg ? (eq - 1) / 2 : 0) : NA;
}
/** Two series, pairwise numbers only. */
function xy(x, a, b) {
  const p = toArr(x, single(a)), q = toArr(x, single(b)), X = [], Y = [];
  if (p.data.length !== q.data.length) throw NA;
  for (let i = 0; i < p.data.length; i++) {
    const u = p.data[i], v = q.data[i];
    if (isErr(u)) throw u; if (isErr(v)) throw v;
    if (typeof u === 'number' && typeof v === 'number') { X.push(u); Y.push(v); }
  }
  if (!X.length) throw DIV0;
  const mx = mean(X), my = mean(Y); let sxy = 0, sxx = 0, syy = 0;
  for (let i = 0; i < X.length; i++) { sxy += (X[i] - mx) * (Y[i] - my); sxx += (X[i] - mx) ** 2; syy += (Y[i] - my) ** 2; }
  return { n: X.length, mx, my, sxy, sxx, syy };
}
const div = (a, b) => (b === 0 ? DIV0 : num(a / b));

// ---------------------------------------------------------------- subtotals
const AGG = [null,
  (l) => (l.length ? mean(l) : DIV0), (l) => l.length, null, (l) => (l.length ? l.reduce((a, b) => (a > b ? a : b)) : 0),
  (l) => (l.length ? l.reduce((a, b) => (a < b ? a : b)) : 0), (l) => (l.length ? num(l.reduce((a, b) => a * b, 1)) : 0),
  (l) => sqrtOf(variance(l, 1)), (l) => sqrtOf(variance(l, 0)), (l) => num(sum(l)), (l) => variance(l, 1), (l) => variance(l, 0),
  median, mode, (l, k) => kth(l, k, true), (l, k) => kth(l, k), percentile, (l, k) => percentile(l, Math.trunc(k) / 4),
  (l, k) => percentile(l, k, true), (l, k) => percentile(l, Math.trunc(k) / 4, true)];
// Rows hidden by a filter never count in SUBTOTAL; rows hidden by hand count for 1-11 and not for 101-111. `hide` is 'all', 'filter' or 'none'.
function subtotal(x, fn, args, skipErr, nested, k, hide) {
  const l = []; let all = 0;
  for (const a of args) each(x, a, (v, r, c, s) => {
    if (nested && r !== undefined && x.isSubtotal(s, r, c)) return;
    const h = r === undefined ? null : x.hidden(s, r);
    if (h) {
      if (hide === 'all') return;
      if (h === 'unclear' || (h === 'filter' && hide === 'none')) x.doubt(`row ${r} is hidden, and the file does not show whether ${hide === 'none' ? 'AGGREGATE' : 'SUBTOTAL'} should count it`);
      if (h !== 'manual') return;
    }
    if (isErr(v)) { if (skipErr) return; if (fn === 3) { all++; return; } if (fn === 2) return; throw v; }
    if (v === null) return;
    all++;
    if (typeof v === 'number') l.push(v);
  });
  return fn === 3 ? all : AGG[fn](l, k);
}

// ---------------------------------------------------------------- lookup
const lineOf = (v) => { v = single(v); const h = height(v), w = width(v); if (h > 1 && w > 1) throw NA; return { v, n: h > 1 ? h : w, tall: h > 1 }; };
const lineAt = (x, l, i) => (l.tall ? at(x, l.v, i, 0) : at(x, l.v, 0, i));
const usedLen = (x, l) => (l.v instanceof Ref ? Math.min(l.n, l.tall ? usedEnd(x, l.v) - l.v.r1 + 1 : usedCol(x, l.v) - l.v.c1 + 1) : l.n);
/** Position of an exact match, or -1. Numbers must be identical; text ignores case and may use wildcards. */
function findExact(x, l, key, wildOk = true, last = false) {
  if (key === null) key = 0;
  if (isErr(key)) throw key;
  const n = usedLen(x, l);
  if (typeof key === 'string' && wildOk && wild(key)) {
    const re = wildcard(key);
    for (let j = 0; j < n; j++) { const i = last ? n - 1 - j : j, v = lineAt(x, l, i); if (typeof v === 'string' && re.test(v)) return i; }
    return -1;
  }
  const k = typeof key === 'string' ? key.toLowerCase() : key;
  if (l.tall && l.v instanceof Ref) {
    const ix = colIndex(x, l.v, false);
    if (ix) { const rows = ix.get(k); return rows ? rows[last ? rows.length - 1 : 0] - l.v.r1 : -1; }
  }
  for (let j = 0; j < n; j++) {
    const i = last ? n - 1 - j : j, v = lineAt(x, l, i);
    if (v === k || (typeof v === 'string' && typeof k === 'string' && v.length === k.length && v.toLowerCase() === k)) return i;
  }
  return -1;
}
/** Binary search as Excel does it: last item <= key (or >= key when descending), other types skipped. */
function findSorted(x, l, key, desc = false) {
  if (key === null) key = 0;
  if (isErr(key)) throw key;
  const kind = rankOf(key); let lo = 0, hi = usedLen(x, l) - 1, best = -1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1; let m = mid, v;
    while (m <= hi) { v = lineAt(x, l, m); if (v !== null && !isErr(v) && rankOf(v) === kind) break; m++; }
    if (m > hi) { hi = mid - 1; continue; }
    const d = compare(v, key);
    if (desc ? d >= 0 : d <= 0) { best = m; if (desc && d === 0) return firstEqual(x, l, m, key); lo = m + 1; } else hi = mid - 1;
  }
  return best;
}
const firstEqual = (x, l, i, key) => { while (i > 0) { const v = lineAt(x, l, i - 1); if (v === null || isErr(v) || rankOf(v) !== rankOf(key) || compare(v, key) !== 0) break; i--; } return i; };
function xfind(x, l, key, mode = 0, search = 1) {
  if (Math.abs(search) === 2 && mode === 0) search = 1;
  const i = findExact(x, l, key, mode === 2, search < 0);
  if (i >= 0 || mode === 0 || mode === 2) return i;
  if (key === null) key = 0;
  let best = -1, bv = null; const n = usedLen(x, l);
  for (let j = 0; j < n; j++) {
    const t = search < 0 ? n - 1 - j : j, v = lineAt(x, l, t);
    if (v === null || isErr(v) || rankOf(v) !== rankOf(key)) continue;
    const d = compare(v, key);
    if ((mode < 0 ? d < 0 : d > 0) && (best < 0 || (mode < 0 ? compare(v, bv) > 0 : compare(v, bv) < 0))) { best = t; bv = v; }
  }
  return best;
}
const slice = (x, v, r, c, h, w) => {
  if (v instanceof Ref) return new Ref(v.s, v.r1 + r, v.c1 + c, v.r1 + r + h - 1, v.c1 + c + w - 1);
  if (h === 1 && w === 1) return at(x, v, r, c);
  const d = [];
  for (let i = 0; i < h; i++) for (let j = 0; j < w; j++) d.push(at(x, v, r + i, c + j));
  return new Arr(h, w, d);
};
function xlookup(x, key, look, ret, missing, mode, search) {
  const l = lineOf(look), i = xfind(x, l, key, mode, search); ret = single(ret);
  if (l.tall ? height(ret) !== l.n : width(ret) !== l.n) throw VALUE;
  if (i < 0) return missing === undefined ? NA : missing;
  return l.tall ? slice(x, ret, i, 0, 1, width(ret)) : slice(x, ret, 0, i, height(ret), 1);
}
function tableLookup(x, key, table, k, approx, tall) {
  table = single(table);
  if (!(table instanceof Ref || table instanceof Arr)) return isErr(table) ? table : NA;
  k = Math.trunc(k);
  if (k < 1) return VALUE;
  if (k > (tall ? width(table) : height(table))) return REF;
  const v = table instanceof Ref ? (tall ? new Ref(table.s, table.r1, table.c1, table.r2, table.c1) : new Ref(table.s, table.r1, table.c1, table.r1, table.c2)) : slice(x, table, 0, 0, tall ? table.rows : 1, tall ? 1 : table.cols);
  const l = { v, n: tall ? height(table) : width(table), tall }, i = approx ? findSorted(x, l, key) : findExact(x, l, key);
  if (i < 0) return NA;
  return tall ? at(x, table, i, k - 1) : at(x, table, k - 1, i);
}

// ---------------------------------------------------------------- text
const trimText = (s) => s.replace(/ +/g, ' ').replace(/^ | $/g, '');
const proper = (s) => s.toLowerCase().replace(/\p{L}+/gu, (w) => w[0].toUpperCase() + w.slice(1));
function substitute(s, a, b, n) {
  if (a === '') return s;
  if (n === undefined) return s.split(a).join(b);
  n = Math.trunc(n); if (n < 1) return VALUE;
  let i = -a.length;
  while (n-- > 0) { i = s.indexOf(a, i + a.length); if (i < 0) return s; }
  return s.slice(0, i) + b + s.slice(i + a.length);
}
const CP1252 = '€\x81‚ƒ„…†‡ˆ‰Š‹Œ\x8dŽ\x8f\x90‘’“”•–—˜™š›œ\x9džŸ';
const join = (x, sep, skip, args) => {
  const seps = sep instanceof Ref || sep instanceof Arr ? toArr(x, sep).data.map(toStr) : [toStr(sep)], out = [];
  for (const s of seps) if (isErr(s)) return s;
  for (const a of args) for (const v of toArr(x, a).data) { const s = toStr(v); if (isErr(s)) return s; if (s !== '' || !skip) out.push(s); }
  let r = ''; out.forEach((s, i) => { r += (i ? seps[(i - 1) % seps.length] : '') + s; });
  return r.length > 32767 ? VALUE : r;
};

/** Digits of |v| with d decimals, rounded the way Excel displays them. */
const fixed = (v, d) => { const r = round(Math.abs(v), d); return r < 1e21 ? r.toFixed(Math.min(d, 100)) : BigInt(r).toString() + (d ? '.' + '0'.repeat(d) : ''); };
const group = (s) => s.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
/** TEXT(value, format) for the formats people use. Returns null when the format is beyond us. */
export function formatText(v, fmt, x) {
  if (isErr(v)) return v;
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  const secs = []; let cur = [], sec = { t: cur, cond: null };
  secs.push(sec);
  const m = fmt.match(/"[^"]*"?|\\[\s\S]|_[\s\S]|\*[\s\S]|\[[^\]]*\]|General|AM\/PM|A\/P|E[+-]|\.0+(?=[^0#?]|$)|y+|m+|d+|h+|s+|[\s\S]/gi) ?? [];
  for (const t of m) {
    if (t === ';') { sec = { t: (cur = []), cond: null }; secs.push(sec); continue; }
    if (t[0] === '"') { cur.push({ q: t.replace(/^"|"$/g, '') }); continue; }
    if (t[0] === '\\') { cur.push({ q: t[1] ?? '' }); continue; }
    if (t[0] === '_' && t.length > 1) { cur.push({ q: ' ' }); continue; }
    if (t[0] === '*' && t.length > 1) continue;
    if (t[0] === '[' && t.length > 1) {
      const c = /^\[(<=|>=|<>|=|<|>)(-?[\d.]+)\]$/.exec(t), money = /^\[\$([^\]-]*)(?:-[^\]]*)?\]$/.exec(t);
      if (c) sec.cond = [c[1], +c[2]]; else if (money) { if (money[1]) cur.push({ q: money[1] }); }
      else if (/^\[(h+|m+|s+)\]$/i.test(t)) cur.push({ el: t[1].toLowerCase(), n: t.length - 2 });
      continue;
    }
    if (/^\.0+$/.test(t)) { cur.push({ t: '.' }); for (let i = 1; i < t.length; i++) cur.push({ t: '0' }); continue; }
    cur.push({ t });
  }
  const isText = (s) => s.t.some((k) => k.t === '@');
  if (typeof v === 'string') {
    const s = secs.length > 3 ? secs[3] : isText(secs[secs.length - 1]) ? secs[secs.length - 1] : null;
    return s ? s.t.map((k) => (k.q !== undefined ? k.q : k.t === '@' ? v : k.t)).join('') : v;
  }
  const n = v ?? 0;
  let s, neg = n < 0;
  const ok = ([op, k]) => (op === '<' ? n < k : op === '>' ? n > k : op === '=' ? n === k : op === '<=' ? n <= k : op === '>=' ? n >= k : n !== k);
  if (secs.some((q) => q.cond)) { s = secs.find((q, i) => i < 3 && (q.cond ? ok(q.cond) : true)); if (!s) return null; if (s.cond && /^</.test(s.cond[0]) && s.cond[1] <= 0) neg = false; }
  else if (n < 0 && secs.length > 1 && !(isText(secs[1]) && secs.length === 2)) { s = secs[1]; neg = false; }
  else if (n === 0 && secs.length > 2) s = secs[2];
  else s = secs[0];
  const T = s.t;
  if (T.some((k) => k.t === '@')) return T.map((k) => (k.q !== undefined ? k.q : k.t === '@' ? numText(n) : k.t)).join('');
  if (T.some((k) => /^general$/i.test(k.t ?? ''))) return (neg ? '-' : '') + T.map((k) => (k.q !== undefined ? k.q : /^general$/i.test(k.t) ? numText(Math.abs(n)) : k.t)).join('');
  if (T.some((k) => k.el || /^[ymdhs]+$/i.test(k.t ?? '')) ) return formatDate(n, T, x);
  if (!T.some((k) => /^[0#?]$/.test(k.t ?? ''))) return (neg && T.length ? '-' : '') + T.map((k) => (k.q !== undefined ? k.q : k.t)).join('');
  return formatNumber(Math.abs(n), T, neg);
}
function formatNumber(a, T, neg) {
  const dig = (k) => k !== undefined && /^[0#?]$/.test(k.t ?? '');
  const first = T.findIndex(dig); let last = T.length - 1; while (!dig(T[last])) last--;
  let pct = 0; for (const k of T) if (k.t === '%') pct++;
  a *= 100 ** pct;
  const slash = T.findIndex((k, i) => k.t === '/' && i > first && i < last);
  const ei = T.findIndex((k) => /^E[+-]$/i.test(k.t ?? ''));
  const lit = (k) => (k.q !== undefined ? k.q : k.t);
  if (slash >= 0 && ei < 0) {
    let p = slash - 1; while (p >= first && dig(T[p])) p--;
    const whole = T.slice(first, p + 1).some(dig); let q = slash + 1, w = 0, den = '';
    while (q < T.length && /^[0-9#?]$/.test(T[q].t ?? '')) { den += T[q].t; w++; q++; }
    let ip = whole ? Math.floor(a) : 0, f = a - ip, bn = 0, bd = 1;
    if (/^[1-9]\d*$/.test(den)) { bd = +den; bn = Math.round(f * bd); }
    else for (let d = 1, e = Infinity; d < 10 ** w; d++) { const nn = Math.round(f * d), dd = Math.abs(f - nn / d); if (dd < e - 1e-12) { e = dd; bn = nn; bd = d; } }
    if (whole && bn === bd) { ip++; bn = 0; }
    const pw = slash - 1 - p, zero = whole && bn === 0;
    const frac = zero ? ' '.repeat(pw + 1 + w) : `${String(bn).padStart(pw)}/${String(bd).padEnd(w)}`;
    return (neg && (ip || bn) ? '-' : '') + T.slice(0, first).map(lit).join('') + (whole ? `${ip || zero ? ip : ''} ` : '') + frac + T.slice(q).map(lit).join('');
  }
  const endM = ei >= 0 ? ei : last + 1, dot = T.findIndex((k, i) => k.t === '.' && i < endM);
  const intEnd = dot >= 0 ? dot : endM, ints = [], decs = [];
  for (let i = first; i < intEnd; i++) if (dig(T[i])) ints.push(i);
  if (dot >= 0) for (let i = dot; i < endM; i++) if (dig(T[i])) decs.push(i);
  let commas = false, tail = 0;
  for (let i = first; i < T.length; i++) if (T[i].t === ',') { if (i > last || (dot >= 0 && ints.length && i === dot - 1)) tail++; else if (i < intEnd) commas = true; }
  a /= 1000 ** tail;
  let exp = 0;
  if (ei >= 0 && a) {
    exp = Math.floor(Math.log10(a)); const step = Math.max(1, ints.length); exp = Math.floor(exp / step) * step;
    if (Number(fixed(a / 10 ** exp, decs.length)) >= 10 ** step) exp += step;
    a /= 10 ** exp;
  }
  const f = fixed(a, decs.length); let [I, D = ''] = f.split('.');
  if (/^[0.]*$/.test(f) && !exp) neg = false;
  const minI = ints.filter((i) => T[i].t !== '#').length;
  I = I === '0' && !(ints.length && T[ints[ints.length - 1]].t === '0') ? '' : I;
  const pad = ints.length && T[ints[0]].t === '?' ? ' ' : '0';
  const raw = I; I = I.padStart(minI, pad);
  if (commas) I = pad === ' ' ? group(raw).padStart(minI + Math.floor((minI - 1) / 3), ' ') : group(I);
  let keep = decs.length; while (keep && T[decs[keep - 1]].t === '#' && D[keep - 1] === '0') keep--;
  let dtxt = ''; decs.forEach((i, j) => { if (j < keep) dtxt += T[i].t === '?' && /^0*$/.test(D.slice(j)) ? ' ' : D[j]; });
  let out = '', done = false;
  // Literals inside the integer part (e.g. 000-00-0000) sit between digit slots.
  const inner = ints.length && T.slice(first, ints[ints.length - 1]).some((k) => !dig(k) && k.t !== ',');
  if (inner && !commas) {
    let slots = I.length; const left = ints.length; let used = 0;
    for (let i = 0; i < intEnd; i++) {
      if (!dig(T[i])) { if (T[i].t !== ',' && T[i].t !== '.') out += lit(T[i]); continue; }
      const rem = left - used; used++;
      const take = used === 1 ? Math.max(0, I.length - (left - 1)) : slots >= rem ? 1 : 0;
      if (take) { const st = I.length - slots; out += I.slice(st, st + take); slots -= take; }
    }
    done = true;
  }
  if (!done) { out = T.slice(0, first === dot + 1 && dot >= 0 ? dot : first).map((k) => (k.t === ',' ? '' : lit(k))).join('') + I; const e = ints.length ? ints[ints.length - 1] : first; for (let i = e + 1; i < intEnd; i++) if (T[i].t !== ',') out += lit(T[i]); }
  if (dot >= 0) { out += '.' + dtxt; const e = decs.length ? decs[decs.length - 1] : dot; for (let i = e + 1; i < endM; i++) if (T[i].t !== ',') out += lit(T[i]); }
  let i = endM;
  if (ei >= 0) { let w = 0; i = ei + 1; while (i < T.length && dig(T[i])) { w++; i++; } out += `E${exp < 0 ? '-' : T[ei].t[1] === '+' ? '+' : ''}${String(Math.abs(exp)).padStart(w, '0')}`; }
  for (; i < T.length; i++) if (T[i].t !== ',') out += lit(T[i]);
  return (neg ? '-' : '') + out;
}
function formatDate(n, T, x) {
  if (n < 0 || n >= 2958466) return VALUE;
  const lower = T.map((k) => (k.q === undefined && k.t ? k.t.toLowerCase() : null)), ampm = T.some((k) => /^(am\/pm|a\/p)$/i.test(k.t ?? ''));
  let frac = 0; T.forEach((k, i) => { if (k.t === '.' && T[i + 1]?.t === '0') { let j = i + 1; while (T[j]?.t === '0') { j++; frac++; } } });
  const unit = 10 ** frac, total = Math.round(p15(n * 86400) * unit) / unit;
  const day = Math.floor(total / 86400 + 1e-12), sod = total - day * 86400, showSec = lower.some((k) => k?.[0] === 's') || T.some((k) => k.el === 's');
  const base = showSec ? sod : Math.floor(p15(n - Math.floor(n)) * 86400 + 1e-6), D = ymd(showSec ? day : n, x?.d1904);
  const h = Math.floor(base / 3600), mi = Math.floor((base % 3600) / 60), sec = base - h * 3600 - mi * 60;
  const p2 = (v, k) => String(v).padStart(k > 1 ? 2 : 1, '0'); let out = '';
  for (let i = 0; i < T.length; i++) {
    const k = T[i], t = lower[i];
    if (k.el) { const v = k.el === 'h' ? total / 3600 : k.el === 'm' ? total / 60 : total; out += String(Math.floor(v + 1e-9)).padStart(k.n, '0'); continue; }
    if (t === null) { out += k.q ?? ''; continue; }
    if (t[0] === 'y') out += t.length > 2 ? String(D.y).padStart(4, '0') : String(D.y % 100).padStart(2, '0');
    else if (t[0] === 'd') out += t.length > 3 ? DAYS[D.w] : t.length === 3 ? DAYS[D.w].slice(0, 3) : p2(D.d, t.length);
    else if (t[0] === 'h') out += p2(ampm ? h % 12 || 12 : h, t.length);
    else if (t[0] === 's') out += p2(Math.floor(sec + 1e-9), t.length);
    else if (/^m+$/.test(t)) {
      let a = i - 1, b = i + 1; while (a >= 0 && !(T[a].el || /^[ymdhs]/.test(lower[a] ?? ''))) a--; while (b < T.length && !(T[b].el || /^[ymdhs]/.test(lower[b] ?? ''))) b++;
      const isMin = t.length < 3 && ((a >= 0 && (T[a].el === 'h' || lower[a]?.[0] === 'h')) || (b < T.length && (T[b].el === 's' || lower[b]?.[0] === 's')));
      out += isMin ? p2(mi, t.length) : t.length === 5 ? MONTHS[D.m - 1][0] : t.length > 3 ? MONTHS[D.m - 1] : t.length === 3 ? MONTHS[D.m - 1].slice(0, 3) : p2(D.m, t.length);
    } else if (t === 'am/pm') out += h < 12 ? 'AM' : 'PM';
    else if (t === 'a/p') out += h < 12 ? 'A' : 'P';
    else if (t === '.' && frac) { out += '.' + String(Math.round((sec - Math.floor(sec + 1e-9)) * unit)).padStart(frac, '0'); i += frac; } else out += k.t;
  }
  return out;
}

// ---------------------------------------------------------------- finance
const pow1 = (r, n) => (1 + r) ** n;
const fv = (r, n, pmt, pv = 0, t = 0) => (r === 0 ? -(pv + pmt * n) : -(pv * pow1(r, n) + (pmt * (1 + r * (t ? 1 : 0)) * (pow1(r, n) - 1)) / r));
const pv = (r, n, pmt, f = 0, t = 0) => (r === 0 ? -(f + pmt * n) : -(f + (pmt * (1 + r * (t ? 1 : 0)) * (pow1(r, n) - 1)) / r) / pow1(r, n));
const pmt = (r, n, p, f = 0, t = 0) => (n === 0 ? NaN : r === 0 ? -(p + f) / n : -((p * pow1(r, n) + f) * r) / ((1 + r * (t ? 1 : 0)) * (pow1(r, n) - 1)));
function ipmt(r, k, n, p, f = 0, t = 0) {
  if (k < 1 || k > n) return NaN;
  const a = pmt(r, n, p, f, t);
  if (t && k === 1) return 0;
  const i = fv(r, t ? k - 2 : k - 1, a, p, t);
  return (t ? i - a : i) * r;
}
/** Root of f near `guess`: Newton with a bracketing fallback. */
function solve(f, guess) {
  let r = guess;
  for (let i = 0; i < 60; i++) {
    const y = f(r), h = 1e-6 * Math.max(1, Math.abs(r)), d = (f(r + h) - f(r - h)) / (2 * h), n = r - y / d;
    if (!Number.isFinite(n) || n <= -1) break;
    if (Math.abs(n - r) < 1e-13 * Math.max(1, Math.abs(n))) return n;
    r = n;
  }
  const g = [-0.99, -0.9, -0.7, -0.5, -0.3, -0.2, -0.1, -0.05, -0.01, 0.001, 0.01, 0.03, 0.05, 0.1, 0.2, 0.3, 0.5, 0.8, 1, 2, 5, 10, 100].sort((a, b) => Math.abs(a - guess) - Math.abs(b - guess));
  const s = g.slice().sort((a, b) => a - b); let best = null;
  for (let i = 1; i < s.length; i++) { const a = f(s[i - 1]), b = f(s[i]); if (Number.isFinite(a) && Number.isFinite(b) && a * b <= 0 && (!best || Math.abs(s[i] - guess) < Math.abs(best[1] - guess))) best = [s[i - 1], s[i]]; }
  if (!best) return NUM;
  let [a, b] = best; const fa = Math.sign(f(a));
  for (let i = 0; i < 200; i++) { const m = (a + b) / 2; if (Math.sign(f(m)) === fa) a = m; else b = m; }
  return (a + b) / 2;
}
const npv = (r, l) => { let s = 0; l.forEach((v, i) => { s += v / (1 + r) ** (i + 1); }); return s; };
function db(cost, salvage, life, period, month = 12) {
  if (cost < 0 || salvage < 0 || life <= 0 || period <= 0 || period > life + 1 || month < 1 || month > 12) return NUM;
  if (cost === 0) return 0;
  month = Math.trunc(month);
  const rate = round(1 - (salvage / cost) ** (1 / life), 3); let acc = 0, d = 0;
  for (let p = 1; p <= Math.trunc(period); p++) { d = p === 1 ? (cost * rate * month) / 12 : p === Math.trunc(life) + 1 ? ((cost - acc) * rate * (12 - month)) / 12 : (cost - acc) * rate; acc += d; }
  return d;
}
function ddb(cost, salvage, life, period, factor = 2) {
  if (cost < 0 || salvage < 0 || life <= 0 || period <= 0 || period > life || factor <= 0) return NUM;
  let acc = 0, d = 0; const step = Math.trunc(period);
  for (let p = 1; p <= step; p++) { d = Math.max(0, Math.min((cost - acc) * Math.min(1, factor / life), cost - salvage - acc)); acc += d; }
  return d;
}

// ---------------------------------------------------------------- dates, workdays
const dnum = (n) => (badDate(n) ? NUM : Math.floor(n));
function shiftMonths(x, n, k, end) {
  if (badDate(n)) return NUM;
  const D = ymd(n, x.d1904), t = D.y * 12 + D.m - 1 + Math.trunc(k), y = Math.floor(t / 12), m = (t % 12) + 1;
  const r = serial(y, m, end ? dim(y, m, x) : Math.min(D.d, dim(y, m, x)), x.d1904);
  return badDate(r) ? NUM : r;
}
const holidays = (x, h) => new Set(h === undefined ? [] : toArr(x, single(h)).data.filter((v) => v !== null && v !== '').map((v) => { const n = toNum(v, x); if (isErr(n)) throw n; return Math.floor(n); }));
const WEEKENDS = { 1: [0, 6], 2: [0, 1], 3: [1, 2], 4: [2, 3], 5: [3, 4], 6: [4, 5], 7: [5, 6], 11: [0], 12: [1], 13: [2], 14: [3], 15: [4], 16: [5], 17: [6] };
function weekend(w) {
  if (w === undefined || w === null) return WEEKENDS[1];
  if (typeof w === 'string' && /^[01]{7}$/.test(w)) return [...w].flatMap((c, i) => (c === '1' ? [(i + 1) % 7] : []));
  const r = WEEKENDS[toNum(w)]; if (!r) throw typeof w === 'string' ? VALUE : NUM; return r;
}
function networkdays(x, a, b, w, h) {
  a = dnum(a); b = dnum(b); if (isErr(a) || isErr(b)) return NUM;
  const off = weekend(w), hol = holidays(x, h), sg = a <= b ? 1 : -1; if (sg < 0) [a, b] = [b, a];
  const works = (d) => !off.includes(ymd(d, x.d1904).w); let n = 0;
  const weeks = Math.floor((b - a + 1) / 7); n = weeks * (7 - off.length);
  for (let d = a + weeks * 7; d <= b; d++) if (works(d)) n++;
  for (const d of hol) if (d >= a && d <= b && works(d)) n--;
  return sg * n;
}
function workday(x, a, k, w, h) {
  a = dnum(a); if (isErr(a)) return a;
  const off = weekend(w), hol = holidays(x, h); let n = Math.trunc(k); const step = n < 0 ? -1 : 1; n = Math.abs(n);
  if (off.length === 7) return VALUE;
  while (n > 0) { a += step; if (badDate(a)) return NUM; if (!off.includes(ymd(a, x.d1904).w) && !hol.has(a)) n--; }
  return a;
}
function datedif(x, a, b, u) {
  if (badDate(a) || badDate(b) || Math.floor(a) > Math.floor(b)) return NUM;
  const p = ymd(a, x.d1904), q = ymd(b, x.d1904), months = (q.y - p.y) * 12 + q.m - p.m - (q.d < p.d ? 1 : 0);
  switch (u.toUpperCase()) {
    case 'D': return Math.floor(b) - Math.floor(a);
    case 'M': return months;
    case 'Y': return Math.floor(months / 12);
    case 'YM': return months % 12;
    case 'MD': { if (q.d >= p.d) return q.d - p.d; const pm = q.m === 1 ? 12 : q.m - 1; return dim(q.m === 1 ? q.y - 1 : q.y, pm) - p.d + q.d; }
    case 'YD': { let y = q.y; if (q.m < p.m || (q.m === p.m && q.d < p.d)) y--; return Math.floor(b) - serial(y, p.m, p.d, x.d1904); }
  }
  return NUM;
}
function days360(x, a, b, euro) {
  const p = ymd(a, x.d1904), q = ymd(b, x.d1904); let d1 = p.d, d2 = q.d;
  if (euro) { d1 = Math.min(d1, 30); d2 = Math.min(d2, 30); } else {
    if (p.m === 2 && d1 === dim(p.y, 2)) d1 = 30;
    if (d1 === 31) d1 = 30;
    if (d2 === 31) { if (d1 < 30) return (q.y - p.y) * 360 + (q.m + 1 - p.m) * 30 + 1 - d1; d2 = 30; }
  }
  return (q.y - p.y) * 360 + (q.m - p.m) * 30 + d2 - d1;
}
const leap = (y) => (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
function yearfrac(x, a, b, basis = 0) {
  a = Math.floor(a); b = Math.floor(b); basis = Math.trunc(basis);
  if (badDate(a) || badDate(b) || basis < 0 || basis > 4) return NUM;
  if (a > b) [a, b] = [b, a];
  if (a === b) return 0;
  const p = ymd(a, x.d1904), q = ymd(b, x.d1904);
  if (basis === 2) return (b - a) / 360; if (basis === 3) return (b - a) / 365;
  if (basis === 4) return days360(x, a, b, true) / 360;
  if (basis === 0) {
    let d1 = p.d, d2 = q.d; const e1 = p.m === 2 && d1 === dim(p.y, 2), e2 = q.m === 2 && d2 === dim(q.y, 2);
    if (e1 && e2) d2 = 30; if (e1) d1 = 30; if (d2 === 31 && d1 >= 30) d2 = 30; if (d1 === 31) d1 = 30;
    return ((q.y - p.y) * 360 + (q.m - p.m) * 30 + d2 - d1) / 360;
  }
  const within = q.y === p.y || (q.y === p.y + 1 && (q.m < p.m || (q.m === p.m && q.d <= p.d)));
  if (within) {
    const feb = q.y === p.y ? leap(p.y) : (leap(p.y) && (p.m < 3)) || (leap(q.y) && (q.m > 2 || (q.m === 2 && q.d === 29)));
    return (b - a) / (feb ? 366 : 365);
  }
  let days = 0; for (let y = p.y; y <= q.y; y++) days += leap(y) ? 366 : 365;
  return (b - a) / (days / (q.y - p.y + 1));
}
const WEEK_START = { 1: 0, 2: 1, 11: 1, 12: 2, 13: 3, 14: 4, 15: 5, 16: 6, 17: 0 };
function weekday(x, n, t = 1) {
  t = Math.trunc(t); if (badDate(n)) return NUM;
  const w = ymd(n, x.d1904).w; if (t === 3) return (w + 6) % 7;
  return WEEK_START[t] === undefined ? NUM : ((w - WEEK_START[t] + 7) % 7) + 1;
}
function isoWeek(x, n) { const w = (ymd(n, x.d1904).w + 6) % 7, th = Math.floor(n) - w + 3; return Math.floor((th - serial(ymd(th, x.d1904).y, 1, 1, x.d1904)) / 7) + 1; }
function weeknum(x, n, t = 1) {
  t = Math.trunc(t); if (badDate(n)) return NUM; if (t === 21) return isoWeek(x, n);
  if (WEEK_START[t] === undefined) return NUM;
  const j = serial(ymd(n, x.d1904).y, 1, 1, x.d1904), off = (ymd(j, x.d1904).w - WEEK_START[t] + 7) % 7;
  return Math.floor((Math.floor(n) - j + off) / 7) + 1;
}
const clock = (n) => { if (n < 0) return null; const s = Math.round(p15((n - Math.floor(n)) * 86400)) % 86400; return s; };

// ---------------------------------------------------------------- normal distribution
function erf(z) { // series / continued fraction, good to ~1e-15
  const a = Math.abs(z); let r;
  if (a < 2.5) { let t = a, s = a; for (let n = 1; n < 200; n++) { t *= (-a * a) / n; const d = t / (2 * n + 1); s += d; if (Math.abs(d) < 1e-17 * Math.abs(s)) break; } r = (2 / Math.sqrt(Math.PI)) * s; } else r = 1 - erfc(a);
  return z < 0 ? -r : r;
}
function erfc(a) { if (a < 2.5) return 1 - erf(a); let f = 0; for (let k = 120; k > 0; k--) f = k / 2 / (a + f); return Math.exp(-a * a) / Math.sqrt(Math.PI) / (a + f); }
const ncdf = (z) => (z < 0 ? 0.5 * erfc(-z / Math.SQRT2) : 1 - 0.5 * erfc(z / Math.SQRT2));
const npdf = (z) => Math.exp((-z * z) / 2) / Math.sqrt(2 * Math.PI);
function ninv(p) {
  if (!(p > 0 && p < 1)) return NUM;
  if (p === 0.5) return 0;
  const q = Math.min(p, 1 - p), t = Math.sqrt(-2 * Math.log(q));
  let z = -(t - (2.515517 + 0.802853 * t + 0.010328 * t * t) / (1 + 1.432788 * t + 0.189269 * t * t + 0.001308 * t ** 3));
  for (let i = 0; i < 8; i++) { const e = (ncdf(z) - q) / npdf(z), d = e / (1 + (z * e) / 2); z -= d; if (Math.abs(d) < 1e-15 * Math.abs(z)) break; }
  return p < 0.5 ? z : -z;
}

// ---------------------------------------------------------------- numeric helpers
function multiple(v, s, up) { // CEILING / FLOOR
  if (s === 0) return up ? 0 : v === 0 ? 0 : DIV0;
  if (v === 0) return 0;
  if (v > 0 && s < 0) return NUM;
  const q = p15(v / s);
  return num((up ? Math.ceil(q) : Math.floor(q)) * s);
}
const fact = (n) => { n = Math.trunc(n); if (n < 0 || n > 170) return NUM; let r = 1; for (let i = 2; i <= n; i++) r *= i; return r; };
const combin = (n, k) => { n = Math.trunc(n); k = Math.trunc(k); if (n < 0 || k < 0 || k > n) return NUM; k = Math.min(k, n - k); let r = 1; for (let i = 1; i <= k; i++) r = (r * (n - k + i)) / i; return num(Math.round(r) < 2 ** 53 ? Math.round(r) : r); };
const gcd = (a, b) => { while (b) [a, b] = [b, a % b]; return a; };
const mod = (a, b) => {
  if (b === 0) return DIV0;
  const q = a / b; if (Math.abs(q) >= 1.125899906842624e15) return NUM;
  const r = a - b * Math.floor(q), t = same15(q, Math.round(q)) && !Number.isInteger(q) ? 0 : r;
  return num(t);
};
const trig = (f) => ['n', (x, v) => num(f(v))];
const need = (l) => (l.length ? l : null);
const cum = (x, rate, n, p, a, b, t, principal) => {
  a = Math.ceil(a); b = Math.floor(b);
  if (rate <= 0 || n <= 0 || p <= 0 || a < 1 || b < a || b > n) return NUM; let s = 0;
  for (let k = a; k <= b; k++) { const i = ipmt(rate, k, n, p, 0, t); s += principal ? pmt(rate, n, p, 0, t) - i : i; }
  return num(s);
};

// ---------------------------------------------------------------- the table
// name: [argument kinds, implementation(x, ...args), minimum args, maximum args]
// Kinds: n number, s text, b boolean, v any scalar (errors propagate), e any scalar (errors passed in),
//        r raw reference/array/scalar, a raw but evaluated as an array expression. The last letters after "*" repeat.
// Scalar kinds are applied element by element when given an array. Omitted trailing arguments arrive as undefined.
// Implementations may return or throw an error value.
export const FUNCS = {
  SUM: ['*r', (x, ...a) => { const s = stats(x, a); return s.err ?? num(s.sum); }, 1],
  AVERAGE: ['*r', (x, ...a) => { const s = stats(x, a); return s.err ?? div(s.sum, s.n); }, 1],
  MIN: ['*r', (x, ...a) => { const s = stats(x, a); return s.err ?? (s.n ? s.min : 0); }, 1],
  MAX: ['*r', (x, ...a) => { const s = stats(x, a); return s.err ?? (s.n ? s.max : 0); }, 1],
  COUNT: ['*r', (x, ...a) => { let n = 0; for (const v of a) { if (v instanceof Ref) n += refStats(x, v).n; else if (v instanceof Arr || v instanceof Refs) each(x, v, (t) => { if (typeof t === 'number') n++; }); else if (!isErr(toNum(v, x))) n++; } return n; }, 1],
  COUNTA: ['*r', (x, ...a) => { let n = 0; for (const v of a) { if (v instanceof Ref) n += refStats(x, v).all; else if (v instanceof Refs || v instanceof Arr) each(x, v, () => { n++; }); else n++; } return n; }, 1],
  COUNTBLANK: ['r', (x, a) => { a = single(a); if (!(a instanceof Ref)) return VALUE; let n = height(a) * width(a); each(x, a, (v) => { if (v !== '') n--; }); return n; }, 1],
  AVERAGEA: ['*r', (x, ...a) => { const l = numbers(x, a, true); return div(sum(l), l.length); }, 1],
  MINA: ['*r', (x, ...a) => { const l = numbers(x, a, true); return l.length ? l.reduce((p, q) => (p < q ? p : q)) : 0; }, 1],
  MAXA: ['*r', (x, ...a) => { const l = numbers(x, a, true); return l.length ? l.reduce((p, q) => (p > q ? p : q)) : 0; }, 1],
  PRODUCT: ['*r', (x, ...a) => { const l = numbers(x, a); return l.length ? num(l.reduce((p, q) => p * q, 1)) : 0; }, 1],
  SUMSQ: ['*r', (x, ...a) => num(numbers(x, a).reduce((p, q) => p + q * q, 0)), 1],
  SUMPRODUCT: ['*a', (x, ...a) => {
    const l = a.map((v) => toArr(x, v)), f = l[0];
    for (const v of l) if (v.rows !== f.rows || v.cols !== f.cols) return VALUE;
    let s = 0;
    for (let i = 0; i < f.data.length; i++) { let p = 1; for (const v of l) { const t = v.data[i]; if (typeof t === 'number') p *= t; else if (isErr(t)) return t; else p = 0; } s += p; }
    return num(s);
  }, 1],
  SUMX2MY2: ['aa', (x, a, b) => pairSum(x, a, b, (p, q) => p * p - q * q), 2],
  SUMX2PY2: ['aa', (x, a, b) => pairSum(x, a, b, (p, q) => p * p + q * q), 2],
  SUMXMY2: ['aa', (x, a, b) => pairSum(x, a, b, (p, q) => (p - q) ** 2), 2],
  SUMIF: ['rvr', (x, a, c, s) => num(sum(pickIf(x, [[single(a), c]], s === undefined ? a : like(s, a)))), 2, 3, 1],
  AVERAGEIF: ['rvr', (x, a, c, s) => { const l = pickIf(x, [[single(a), c]], s === undefined ? a : like(s, a)); return div(sum(l), l.length); }, 2, 3, 1],
  COUNTIF: ['rv', (x, a, c) => { let n = 0; const rest = matching(x, [[single(a), c]], null, () => { n++; }); return n + rest; }, 2, 2, 1],
  SUMIFS: ['r*rv', (x, s, ...p) => num(sum(pickIf(x, sized(p, s), s))), 3, 255, 1],
  AVERAGEIFS: ['r*rv', (x, s, ...p) => { const l = pickIf(x, sized(p, s), s); return div(sum(l), l.length); }, 3, 255, 1],
  MINIFS: ['r*rv', (x, s, ...p) => { const l = pickIf(x, sized(p, s), s); return l.length ? l.reduce((a, b) => (a < b ? a : b)) : 0; }, 3, 255, 1],
  MAXIFS: ['r*rv', (x, s, ...p) => { const l = pickIf(x, sized(p, s), s); return l.length ? l.reduce((a, b) => (a > b ? a : b)) : 0; }, 3, 255, 1],
  COUNTIFS: ['*rv', (x, ...p) => { let n = 0; const rest = matching(x, pairsOf(p), null, () => { n++; }); return n + rest; }, 2, 254, 1],
  SUBTOTAL: ['n*r', (x, f, ...a) => { f = Math.trunc(f); const all = f > 100; if (all) f -= 100; return f < 1 || f > 11 ? VALUE : subtotal(x, f, a, false, true, undefined, all ? 'all' : 'filter'); }, 2],
  AGGREGATE: ['nn*a', (x, f, o, ...a) => {
    f = Math.trunc(f); o = Math.trunc(o);
    if (f < 1 || f > 19 || o < 0 || o > 7) return VALUE;
    let k; if (f > 13) { if (a.length !== 2) return VALUE; k = toNum(scalarOf(x, a.pop()), x); if (isErr(k)) return k; }
    return subtotal(x, f, a, o === 2 || o === 3 || o === 6 || o === 7, o < 4, k, o % 2 ? 'all' : 'none');
  }, 3],
  MEDIAN: ['*r', (x, ...a) => median(numbers(x, a)), 1],
  MODE: ['*a', (x, ...a) => mode(numbers(x, a)), 1],
  STDEV: ['*r', (x, ...a) => sqrtOf(variance(numbers(x, a), 1)), 1],
  STDEVP: ['*r', (x, ...a) => sqrtOf(variance(numbers(x, a), 0)), 1],
  STDEVA: ['*r', (x, ...a) => sqrtOf(variance(numbers(x, a, true), 1)), 1],
  STDEVPA: ['*r', (x, ...a) => sqrtOf(variance(numbers(x, a, true), 0)), 1],
  VAR: ['*r', (x, ...a) => variance(numbers(x, a), 1), 1],
  VARP: ['*r', (x, ...a) => variance(numbers(x, a), 0), 1],
  VARA: ['*r', (x, ...a) => variance(numbers(x, a, true), 1), 1],
  VARPA: ['*r', (x, ...a) => variance(numbers(x, a, true), 0), 1],
  DEVSQ: ['*r', (x, ...a) => { const l = need(numbers(x, a)); return l ? devsq(l) : NUM; }, 1],
  AVEDEV: ['*r', (x, ...a) => { const l = need(numbers(x, a)); if (!l) return NUM; const m = mean(l); return sum(l.map((v) => Math.abs(v - m))) / l.length; }, 1],
  GEOMEAN: ['*r', (x, ...a) => { const l = need(numbers(x, a)); return !l || l.some((v) => v <= 0) ? NUM : Math.exp(sum(l.map(Math.log)) / l.length); }, 1],
  HARMEAN: ['*r', (x, ...a) => { const l = need(numbers(x, a)); return !l || l.some((v) => v <= 0) ? NUM : l.length / sum(l.map((v) => 1 / v)); }, 1],
  LARGE: ['rn', (x, a, k) => kth(numbers(x, [a]), k, true), 2],
  SMALL: ['rn', (x, a, k) => kth(numbers(x, [a]), k), 2],
  RANK: ['nrn', (x, v, a, o) => rank(x, v, a, o), 2],
  'RANK.AVG': ['nrn', (x, v, a, o) => rank(x, v, a, o, true), 2],
  PERCENTILE: ['rn', (x, a, p) => percentile(numbers(x, [a]), p), 2],
  'PERCENTILE.EXC': ['rn', (x, a, p) => percentile(numbers(x, [a]), p, true), 2],
  QUARTILE: ['rn', (x, a, q) => (Math.trunc(q) < 0 || Math.trunc(q) > 4 ? NUM : percentile(numbers(x, [a]), Math.trunc(q) / 4)), 2],
  'QUARTILE.EXC': ['rn', (x, a, q) => percentile(numbers(x, [a]), Math.trunc(q) / 4, true), 2],
  FREQUENCY: ['aa', (x, a, b) => { const l = numbers(x, [a]), raw = numbers(x, [b]), s = asc(raw), n = new Array(raw.length + 1).fill(0); for (const v of l) { let i = s.findIndex((k) => v <= k); i = i < 0 ? raw.length : raw.indexOf(s[i]); n[i]++; } return new Arr(n.length, 1, n); }, 2],
  CORREL: ['aa', (x, a, b) => { const s = xy(x, a, b); return div(s.sxy, Math.sqrt(s.sxx * s.syy)); }, 2],
  RSQ: ['aa', (x, a, b) => { const s = xy(x, a, b); return div(s.sxy ** 2, s.sxx * s.syy); }, 2],
  SLOPE: ['aa', (x, y, a) => { const s = xy(x, a, y); return div(s.sxy, s.sxx); }, 2],
  INTERCEPT: ['aa', (x, y, a) => { const s = xy(x, a, y); return s.sxx === 0 ? DIV0 : s.my - (s.sxy / s.sxx) * s.mx; }, 2],
  FORECAST: ['naa', (x, v, y, a) => { const s = xy(x, a, y); return s.sxx === 0 ? DIV0 : s.my + (s.sxy / s.sxx) * (v - s.mx); }, 3],
  COVAR: ['aa', (x, a, b) => { const s = xy(x, a, b); return s.sxy / s.n; }, 2],
  'COVARIANCE.S': ['aa', (x, a, b) => { const s = xy(x, a, b); return div(s.sxy, s.n - 1); }, 2],
  SKEW: ['*r', (x, ...a) => { const l = numbers(x, a), n = l.length, v = variance(l, 1); if (n < 3 || isErr(v) || v === 0) return DIV0; const m = mean(l), d = Math.sqrt(v); return (n / ((n - 1) * (n - 2))) * sum(l.map((t) => ((t - m) / d) ** 3)); }, 1],
  BINOMDIST: ['nnnb', (x, k, n, p, c) => {
    k = Math.trunc(k); n = Math.trunc(n); if (k < 0 || k > n || p < 0 || p > 1) return NUM;
    const f = (i) => { const q = combin(n, i); return isErr(q) ? NaN : q * p ** i * (1 - p) ** (n - i); };
    if (!c) return num(f(k)); let s = 0; for (let i = 0; i <= k; i++) s += f(i); return num(s);
  }, 4],
  NORMSDIST: ['n', (x, z) => ncdf(z), 1], NORMSINV: ['n', (x, p) => ninv(p), 1],
  'NORM.S.DIST': ['nb', (x, z, c) => (c ? ncdf(z) : npdf(z)), 2],
  NORMDIST: ['nnnb', (x, v, m, s, c) => (s <= 0 ? NUM : c ? ncdf((v - m) / s) : npdf((v - m) / s) / s), 4],
  NORMINV: ['nnn', (x, p, m, s) => { if (s <= 0) return NUM; const z = ninv(p); return isErr(z) ? z : m + s * z; }, 3],

  ABS: ['n', (x, v) => Math.abs(v)], SIGN: ['n', (x, v) => Math.sign(v)], SQRT: ['n', (x, v) => (v < 0 ? NUM : Math.sqrt(v))],
  ROUND: ['nn', (x, v, d) => round(v, d), 2], ROUNDUP: ['nn', (x, v, d) => roundUp(v, d), 2], ROUNDDOWN: ['nn', (x, v, d) => roundDown(v, d), 2],
  TRUNC: ['nn', (x, v, d = 0) => (d === 0 ? Math.trunc(v) : roundDown(v, d)), 1], INT: ['n', (x, v) => Math.floor(v)],
  MROUND: ['nn', (x, v, m) => { if (m === 0 || v === 0) return 0; if (v * m < 0) return NUM; const q = p15(v / m); return num(Math.floor(q + 0.5) * m); }, 2],
  MOD: ['nn', (x, a, b) => mod(a, b), 2], QUOTIENT: ['nn', (x, a, b) => (b === 0 ? DIV0 : Math.trunc(a / b)), 2],
  POWER: ['nn', (x, a, b) => power(a, b), 2], EXP: ['n', (x, v) => num(Math.exp(v))],
  LN: ['n', (x, v) => (v <= 0 ? NUM : Math.log(v))], LOG10: ['n', (x, v) => (v <= 0 ? NUM : Math.log10(v))],
  LOG: ['nn', (x, v, b = 10) => (v <= 0 || b <= 0 ? NUM : b === 1 ? DIV0 : b === 10 ? Math.log10(v) : b === 2 ? Math.log2(v) : Math.log(v) / Math.log(b)), 1],
  CEILING: ['nn', (x, v, s) => multiple(v, s, true), 2], FLOOR: ['nn', (x, v, s) => multiple(v, s, false), 2],
  'CEILING.MATH': ['nnn', (x, v, s = 1, m = 0) => { s = Math.abs(s); if (!s || !v) return 0; const q = p15(v / s); return num((v < 0 && m ? Math.floor(q) : Math.ceil(q)) * s); }, 1],
  'FLOOR.MATH': ['nnn', (x, v, s = 1, m = 0) => { s = Math.abs(s); if (!s || !v) return 0; const q = p15(v / s); return num((v < 0 && m ? Math.ceil(q) : Math.floor(q)) * s); }, 1],
  EVEN: ['n', (x, v) => Math.sign(v) * Math.ceil(Math.abs(v) / 2) * 2], ODD: ['n', (x, v) => { if (v === 0) return 1; let a = Math.ceil(Math.abs(v)); if (a % 2 === 0) a++; return Math.sign(v) * a; }],
  FACT: ['n', (x, n) => fact(n)], COMBIN: ['nn', (x, n, k) => combin(n, k), 2],
  PERMUT: ['nn', (x, n, k) => { n = Math.trunc(n); k = Math.trunc(k); if (n <= 0 || k < 0 || k > n) return NUM; let r = 1; for (let i = 0; i < k; i++) r *= n - i; return num(r); }, 2],
  GCD: ['*r', (x, ...a) => { const l = numbers(x, a).map(Math.trunc); return l.some((v) => v < 0) ? NUM : l.reduce(gcd, 0); }, 1],
  LCM: ['*r', (x, ...a) => { const l = numbers(x, a).map(Math.trunc); return l.some((v) => v < 0) ? NUM : l.some((v) => v === 0) ? 0 : l.reduce((p, q) => (p / gcd(p, q)) * q, 1); }, 1],
  PI: ['', () => Math.PI, 0], DEGREES: trig((v) => (v * 180) / Math.PI), RADIANS: trig((v) => (v * Math.PI) / 180),
  SIN: trig(Math.sin), COS: trig(Math.cos), TAN: trig(Math.tan), ASIN: trig(Math.asin), ACOS: trig(Math.acos), ATAN: trig(Math.atan),
  SINH: trig(Math.sinh), COSH: trig(Math.cosh), TANH: trig(Math.tanh), ASINH: trig(Math.asinh), ACOSH: trig(Math.acosh), ATANH: trig(Math.atanh),
  ATAN2: ['nn', (x, a, b) => (a === 0 && b === 0 ? DIV0 : Math.atan2(b, a)), 2],

  AND: ['*r', (x, ...a) => logic(x, a, (l) => l.every(Boolean)), 1], OR: ['*r', (x, ...a) => logic(x, a, (l) => l.some(Boolean)), 1],
  XOR: ['*r', (x, ...a) => logic(x, a, (l) => l.filter(Boolean).length % 2 === 1), 1], NOT: ['b', (x, b) => !b],
  TRUE: ['', () => true, 0], FALSE: ['', () => false, 0], NA: ['', () => NA, 0],
  ISBLANK: ['e', (x, v) => v === null], ISNUMBER: ['e', (x, v) => typeof v === 'number'], ISTEXT: ['e', (x, v) => typeof v === 'string'],
  ISNONTEXT: ['e', (x, v) => typeof v !== 'string'], ISLOGICAL: ['e', (x, v) => typeof v === 'boolean'],
  ISERROR: ['e', (x, v) => isErr(v)], ISERR: ['e', (x, v) => isErr(v) && v !== NA], ISNA: ['e', (x, v) => v === NA],
  ISREF: ['r', (x, v) => v instanceof Ref || v instanceof Refs],
  ISEVEN: ['n', (x, v) => Math.trunc(Math.abs(v)) % 2 === 0], ISODD: ['n', (x, v) => Math.trunc(Math.abs(v)) % 2 === 1],
  N: ['v', (x, v) => (typeof v === 'number' ? v : v === true ? 1 : 0)], T: ['v', (x, v) => (typeof v === 'string' ? v : '')],
  TYPE: ['e', (x, v) => (v instanceof Arr ? 64 : isErr(v) ? 16 : typeof v === 'string' ? 2 : typeof v === 'boolean' ? 4 : 1)],
  'ERROR.TYPE': ['e', (x, v) => { const i = isErr(v) ? ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A'].indexOf(v.error) : -1; return i < 0 ? NA : i + 1; }],

  VLOOKUP: ['vrnb', (x, k, t, c, a = true) => tableLookup(x, k, t, c, a, true), 3, 4, 1],
  HLOOKUP: ['vrnb', (x, k, t, c, a = true) => tableLookup(x, k, t, c, a, false), 3, 4, 1],
  MATCH: ['vrn', (x, k, l, t = 1) => { const L = lineOf(l), i = t === 0 ? findExact(x, L, k) : findSorted(x, L, k, t < 0); return i < 0 ? NA : i + 1; }, 2],
  LOOKUP: ['vaa', (x, k, l, r) => {
    l = single(l);
    if (r === undefined) { const wide = width(l) > height(l), w = width(l), h = height(l); return at2(x, l, k, wide, w, h); }
    const L = lineOf(l), R = lineOf(r), i = findSorted(x, L, k);
    return i < 0 ? NA : i < R.n ? lineAt(x, R, i) : r instanceof Ref ? cellValue(x, r.s, r.r1 + (R.tall ? i : 0), r.c1 + (R.tall ? 0 : i)) : REF;
  }, 2],
  INDEX: ['annn', (x, v, r, c, area) => {
    if (v instanceof Refs) { v = v.items[Math.trunc(area ?? 1) - 1]; if (!v) return REF; } else if (area !== undefined && Math.trunc(area) !== 1) return REF;
    if (isErr(v)) return v;
    const h = height(v), w = width(v); r = Math.trunc(r ?? 0); c = c === undefined ? undefined : Math.trunc(c);
    if (c === undefined) { if (h === 1 && w > 1) { c = r; r = 1; } else c = w === 1 ? 1 : 0; }
    if (r < 0 || c < 0) return VALUE;
    if (r > h || c > w) return REF;
    return slice(x, v, r ? r - 1 : 0, c ? c - 1 : 0, r ? 1 : h, c ? 1 : w);
  }, 2],
  XLOOKUP: ['varenn', (x, k, l, r, m, mode, s) => xlookup(x, k, l, r, m, mode, s), 3, 6, 1],
  XMATCH: ['vrnn', (x, k, l, mode, s) => { const i = xfind(x, lineOf(l), k, mode, s); return i < 0 ? NA : i + 1; }, 2],
  ROW: ['r', (x, a) => (a === undefined ? x.r : axis(a, true)), 0, 1], COLUMN: ['r', (x, a) => (a === undefined ? x.c : axis(a, false)), 0, 1],
  ROWS: ['r', (x, a) => (isErr(a) ? a : height(single(a)))], COLUMNS: ['r', (x, a) => (isErr(a) ? a : width(single(a)))], AREAS: ['r', (x, a) => (a instanceof Refs ? a.items.length : a instanceof Ref ? 1 : VALUE)],
  OFFSET: ['rnnnn', (x, a, r, c, h, w) => {
    a = single(a); if (!(a instanceof Ref)) return isErr(a) ? a : VALUE;
    r = Math.trunc(r); c = Math.trunc(c); h = h === undefined ? height(a) : Math.trunc(h); w = w === undefined ? width(a) : Math.trunc(w);
    if (!h || !w) return REF;
    let r1 = a.r1 + r, c1 = a.c1 + c, r2 = r1 + h - Math.sign(h), c2 = c1 + w - Math.sign(w);
    if (r1 > r2) [r1, r2] = [r2, r1]; if (c1 > c2) [c1, c2] = [c2, c1];
    if (r1 < 1 || c1 < 1 || r2 > MAX_ROW || c2 > MAX_COL) return REF;
    return x.dynamic(new Ref(a.s, r1, c1, r2, c2));
  }, 3],
  INDIRECT: ['sb', (x, t, a1 = true) => { if (!a1) return x.unsure('INDIRECT with R1C1 text'); const r = x.resolve(t); return r instanceof Ref ? x.dynamic(r) : r; }, 1],
  ADDRESS: ['nnnbs', (x, r, c, abs = 1, a1 = true, sh) => {
    r = Math.trunc(r); c = Math.trunc(c); abs = Math.trunc(abs);
    if (r < 1 || c < 1 || r > MAX_ROW || c > MAX_COL || abs < 1 || abs > 4) return VALUE;
    const rr = abs < 3, cc = abs % 2 === 1;
    const t = a1 ? `${cc ? '$' : ''}${colName(c)}${rr ? '$' : ''}${r}` : `R${rr ? r : `[${r}]`}C${cc ? c : `[${c}]`}`;
    return sh === undefined ? t : `${sh === '' || /^[\p{L}_][\p{L}\p{N}_.]*$/u.test(sh) ? sh : `'${sh.replace(/'/g, "''")}'`}!${t}`;
  }, 2],
  TRANSPOSE: ['a', (x, a) => { const v = toArr(x, a), d = []; for (let c = 0; c < v.cols; c++) for (let r = 0; r < v.rows; r++) d.push(v.get(r, c)); return new Arr(v.cols, v.rows, d); }],
  MMULT: ['aa', (x, a, b) => {
    const p = toArr(x, a), q = toArr(x, b), d = []; if (p.cols !== q.rows || [...p.data, ...q.data].some((v) => typeof v !== 'number')) return VALUE;
    for (let i = 0; i < p.rows; i++) for (let j = 0; j < q.cols; j++) { let s = 0; for (let k = 0; k < p.cols; k++) s += p.get(i, k) * q.get(k, j); d.push(s); }
    return new Arr(p.rows, q.cols, d);
  }, 2],
  HYPERLINK: ['vv', (x, a, b) => (b === undefined ? a : b), 1],

  LEFT: ['sn', (x, s, n = 1) => (n < 0 ? VALUE : s.slice(0, Math.trunc(n))), 1], RIGHT: ['sn', (x, s, n = 1) => (n < 0 ? VALUE : (n = Math.trunc(n)) ? s.slice(-n) : ''), 1],
  MID: ['snn', (x, s, i, n) => { i = Math.trunc(i); n = Math.trunc(n); return i < 1 || n < 0 ? VALUE : s.slice(i - 1, i - 1 + n); }, 3],
  LEN: ['s', (x, s) => s.length], TRIM: ['s', (x, s) => trimText(s)], CLEAN: ['s', (x, s) => s.replace(/[\x00-\x1f]/g, '')],
  UPPER: ['s', (x, s) => s.toUpperCase()], LOWER: ['s', (x, s) => s.toLowerCase()], PROPER: ['s', (x, s) => proper(s)],
  CONCATENATE: ['*s', (x, ...a) => a.join(''), 1], CONCAT: ['*r', (x, ...a) => join(x, '', false, a), 1],
  TEXTJOIN: ['rb*r', (x, d, skip, ...a) => join(x, single(d), skip, a), 3],
  SUBSTITUTE: ['sssn', (x, s, a, b, n) => substitute(s, a, b, n), 3],
  REPLACE: ['snns', (x, s, i, n, t) => { i = Math.trunc(i); n = Math.trunc(n); return i < 1 || n < 0 ? VALUE : s.slice(0, i - 1) + t + s.slice(i - 1 + n); }, 4],
  FIND: ['ssn', (x, a, s, i = 1) => { i = Math.trunc(i); if (i < 1 || i > s.length + 1) return VALUE; const k = s.indexOf(a, i - 1); return k < 0 ? VALUE : k + 1; }, 2],
  SEARCH: ['ssn', (x, a, s, i = 1) => { i = Math.trunc(i); if (i < 1 || i > s.length + 1) return VALUE; const k = wild(a) ? s.slice(i - 1).search(wildcard(a, false)) : s.toLowerCase().indexOf(a.toLowerCase(), i - 1) - (i - 1); return k < 0 ? VALUE : k + i; }, 2],
  REPT: ['sn', (x, s, n) => { n = Math.trunc(n); return n < 0 || n * s.length > 32767 ? VALUE : s.repeat(n); }, 2],
  EXACT: ['ss', (x, a, b) => a === b, 2], VALUE: ['v', (x, v) => (typeof v === 'boolean' ? VALUE : toNum(v, x))],
  TEXT: ['vs', (x, v, f) => {
    if (typeof v === 'string') { const n = parseNumber(v, x); if (n !== null) v = n; }
    const r = f === '' ? '' : formatText(v, f, x);
    return r === null ? x.unsure(`TEXT format "${f}"`) : r;
  }, 2],
  FIXED: ['nnb', (x, v, d = 2, plain = false) => { d = Math.trunc(d); const r = round(v, d), t = fixed(r, Math.max(0, d)); const [i, f] = t.split('.'); return (r < 0 ? '-' : '') + (plain ? i : group(i)) + (f ? '.' + f : ''); }, 1],
  DOLLAR: ['nn', (x, v, d = 2) => { const r = round(v, Math.trunc(d)), [i, f] = fixed(r, Math.max(0, Math.trunc(d))).split('.'), t = `$${group(i)}${f ? '.' + f : ''}`; return r < 0 ? `(${t})` : t; }, 1],
  CHAR: ['n', (x, n) => { n = Math.trunc(n); return n < 1 || n > 255 ? VALUE : n >= 128 && n < 160 ? CP1252[n - 128] : String.fromCharCode(n); }],
  CODE: ['s', (x, s) => { if (!s) return VALUE; const i = CP1252.indexOf(s[0]); return i >= 0 ? i + 128 : s.charCodeAt(0) < 256 ? s.charCodeAt(0) : 63; }],
  UNICHAR: ['n', (x, n) => { n = Math.trunc(n); return n < 1 || n > 0x10ffff || (n >= 0xd800 && n < 0xe000) ? VALUE : String.fromCodePoint(n); }], UNICODE: ['s', (x, s) => (s ? s.codePointAt(0) : VALUE)],

  DATE: ['nnn', (x, y, m, d) => {
    y = Math.trunc(y); m = Math.trunc(m); d = Math.trunc(d);
    if (y < 0 || y > 9999) return NUM;
    if (x.d1904) { if (y < 1904) y += 1900; } else if (y < 1900) y += 1900;
    const t = y * 12 + m - 1, r = serial(Math.floor(t / 12), (((t % 12) + 12) % 12) + 1, 1, x.d1904) + d - 1;
    return badDate(r) ? NUM : r;
  }, 3],
  YEAR: ['n', (x, n) => (badDate(n) ? NUM : ymd(n, x.d1904).y)], MONTH: ['n', (x, n) => (badDate(n) ? NUM : ymd(n, x.d1904).m)], DAY: ['n', (x, n) => (badDate(n) ? NUM : ymd(n, x.d1904).d)],
  WEEKDAY: ['nn', (x, n, t) => weekday(x, n, t), 1], WEEKNUM: ['nn', (x, n, t) => weeknum(x, n, t), 1], ISOWEEKNUM: ['n', (x, n) => (badDate(n) ? NUM : isoWeek(x, n))],
  EOMONTH: ['nn', (x, n, k) => shiftMonths(x, n, k, true), 2], EDATE: ['nn', (x, n, k) => shiftMonths(x, n, k, false), 2],
  DATEDIF: ['nns', (x, a, b, u) => datedif(x, a, b, u), 3], DAYS: ['nn', (x, a, b) => (badDate(a) || badDate(b) ? NUM : Math.floor(a) - Math.floor(b)), 2],
  DAYS360: ['nnb', (x, a, b, e) => (badDate(a) || badDate(b) ? NUM : days360(x, a, b, e)), 2], YEARFRAC: ['nnn', (x, a, b, k) => yearfrac(x, a, b, k), 2],
  NETWORKDAYS: ['nnr', (x, a, b, h) => networkdays(x, a, b, undefined, h), 2], 'NETWORKDAYS.INTL': ['nnvr', (x, a, b, w, h) => networkdays(x, a, b, w, h), 2],
  WORKDAY: ['nnr', (x, a, n, h) => workday(x, a, n, undefined, h), 2], 'WORKDAY.INTL': ['nnvr', (x, a, n, w, h) => workday(x, a, n, w, h), 2],
  DATEVALUE: ['s', (x, s) => { const n = parseDateTime(s, x); return n === null ? VALUE : Math.floor(n); }], TIMEVALUE: ['s', (x, s) => { const n = parseDateTime(s, x); return n === null ? VALUE : n - Math.floor(n); }],
  TIME: ['nnn', (x, h, m, s) => { const t = Math.trunc(h) * 3600 + Math.trunc(m) * 60 + Math.trunc(s); return t < 0 ? NUM : (t % 86400) / 86400; }, 3],
  HOUR: ['n', (x, n) => { const s = clock(n); return s === null ? NUM : Math.floor(s / 3600); }], MINUTE: ['n', (x, n) => { const s = clock(n); return s === null ? NUM : Math.floor((s % 3600) / 60); }],
  SECOND: ['n', (x, n) => { const s = clock(n); return s === null ? NUM : s % 60; }],
  NOW: ['', (x) => x.now, 0], TODAY: ['', (x) => Math.floor(x.now), 0], RAND: ['', () => Math.random(), 0],
  RANDBETWEEN: ['nn', (x, a, b) => { a = Math.ceil(a); b = Math.floor(b); return a > b ? NUM : a + Math.floor(Math.random() * (b - a + 1)); }, 2],

  PMT: ['nnnnn', (x, r, n, p, f, t) => num(pmt(r, n, p, f, t)), 3], FV: ['nnnnn', (x, r, n, p, v, t) => num(fv(r, n, p, v, t)), 3], PV: ['nnnnn', (x, r, n, p, f, t) => num(pv(r, n, p, f, t)), 3],
  IPMT: ['nnnnnn', (x, r, k, n, p, f, t) => num(ipmt(r, k, n, p, f, t)), 4], PPMT: ['nnnnnn', (x, r, k, n, p, f, t) => num(pmt(r, n, p, f, t) - ipmt(r, k, n, p, f, t)), 4],
  NPER: ['nnnnn', (x, r, p, v, f = 0, t = 0) => { if (r === 0) return p === 0 ? NUM : num(-(v + f) / p); const k = p * (1 + r * (t ? 1 : 0)), q = (k - f * r) / (k + v * r); return q <= 0 ? NUM : num(Math.log(q) / Math.log(1 + r)); }, 3],
  RATE: ['nnnnnn', (x, n, p, v, f = 0, t = 0, g = 0.1) => { if (n <= 0) return NUM; const r = solve((q) => (Math.abs(q) < 1e-11 ? v + p * n + f : v * pow1(q, n) + (p * (1 + q * (t ? 1 : 0)) * (pow1(q, n) - 1)) / q + f), g); return isErr(r) ? r : num(Math.abs(r) < 1e-14 ? 0 : r); }, 3],
  NPV: ['n*r', (x, r, ...a) => (r === -1 ? DIV0 : num(npv(r, numbers(x, a)))), 2],
  IRR: ['rn', (x, a, g = 0.1) => { const l = numbers(x, [a]); return l.some((v) => v > 0) && l.some((v) => v < 0) ? solve((r) => npv(r, l), g) : NUM; }, 1],
  MIRR: ['rnn', (x, a, f, r) => { const l = numbers(x, [a]), n = l.length, p = l.map((v) => Math.max(v, 0)), q = l.map((v) => Math.min(v, 0)); if (!p.some(Boolean) || !q.some(Boolean)) return DIV0; return num(((-npv(r, p) * (1 + r) ** n) / (npv(f, q) * (1 + f))) ** (1 / (n - 1)) - 1); }, 3],
  XNPV: ['nrr', (x, r, v, d) => { const p = numbers(x, [v]), q = numbers(x, [d]); return p.length !== q.length || r <= -1 ? NUM : num(xnpv(r, p, q)); }, 3],
  XIRR: ['rrn', (x, v, d, g = 0.1) => { const p = numbers(x, [v]), q = numbers(x, [d]); return p.length !== q.length || !p.some((k) => k > 0) || !p.some((k) => k < 0) ? NUM : solve((r) => xnpv(r, p, q), g); }, 2],
  SLN: ['nnn', (x, c, s, l) => (l === 0 ? DIV0 : (c - s) / l), 3], SYD: ['nnnn', (x, c, s, l, p) => (l <= 0 || p < 1 || p > l ? NUM : ((c - s) * (l - p + 1) * 2) / (l * (l + 1))), 4],
  DB: ['nnnnn', (x, c, s, l, p, m) => db(c, s, l, p, m), 4], DDB: ['nnnnn', (x, c, s, l, p, f) => ddb(c, s, l, p, f), 4],
  EFFECT: ['nn', (x, r, n) => { n = Math.trunc(n); return r <= 0 || n < 1 ? NUM : (1 + r / n) ** n - 1; }, 2], NOMINAL: ['nn', (x, r, n) => { n = Math.trunc(n); return r <= 0 || n < 1 ? NUM : ((1 + r) ** (1 / n) - 1) * n; }, 2],
  CUMIPMT: ['nnnnnn', (x, r, n, p, a, b, t) => cum(x, r, n, p, a, b, t, false), 6], CUMPRINC: ['nnnnnn', (x, r, n, p, a, b, t) => cum(x, r, n, p, a, b, t, true), 6],
};
for (const [a, b] of Object.entries({
  'STDEV.S': 'STDEV', 'STDEV.P': 'STDEVP', 'VAR.S': 'VAR', 'VAR.P': 'VARP', 'MODE.SNGL': 'MODE', 'RANK.EQ': 'RANK', 'PERCENTILE.INC': 'PERCENTILE', 'QUARTILE.INC': 'QUARTILE',
  'FORECAST.LINEAR': 'FORECAST', PEARSON: 'CORREL', 'COVARIANCE.P': 'COVAR', 'NORM.DIST': 'NORMDIST', 'NORM.INV': 'NORMINV', 'NORM.S.INV': 'NORMSINV', 'BINOM.DIST': 'BINOMDIST',
})) FUNCS[a] = FUNCS[b];

/** Handled inside the evaluator because they must not evaluate every argument. */
export const LAZY = new Set(['IF', 'IFS', 'IFERROR', 'IFNA', 'SWITCH', 'CHOOSE']);
export const VOLATILE = new Set(['NOW', 'TODAY', 'RAND', 'RANDBETWEEN']);

function pairSum(x, a, b, f) {
  const p = toArr(x, a), q = toArr(x, b); let s = 0;
  if (p.data.length !== q.data.length) return NA;
  for (let i = 0; i < p.data.length; i++) { const u = p.data[i], v = q.data[i]; if (isErr(u)) return u; if (isErr(v)) return v; if (typeof u === 'number' && typeof v === 'number') s += f(u, v); }
  return num(s);
}
function sized(p, s) { p = pairsOf(p); s = single(s); if (!(s instanceof Ref) || height(s) !== height(p[0][0]) || width(s) !== width(p[0][0])) throw VALUE; return p; }
function scalarOf(x, v) { return toArr(x, v).data[0]; }
function logic(x, args, f) {
  const l = [];
  for (const a of args) {
    if (a instanceof Ref || a instanceof Refs || a instanceof Arr) each(x, a, (v) => { if (isErr(v)) throw v; if (typeof v === 'number' || typeof v === 'boolean') l.push(!!v); });
    else { const b = toBool(a); if (isErr(b)) throw b; l.push(b); }
  }
  return l.length ? f(l) : VALUE;
}
function at2(x, l, k, wide, w, h) {
  const v = l instanceof Ref ? (wide ? new Ref(l.s, l.r1, l.c1, l.r1, l.c2) : new Ref(l.s, l.r1, l.c1, l.r2, l.c1)) : l instanceof Arr ? slice(x, l, 0, 0, wide ? 1 : h, wide ? w : 1) : l;
  const i = findSorted(x, { v, n: wide ? w : h, tall: !wide }, k);
  return i < 0 ? NA : wide ? at(x, l, h - 1, i) : at(x, l, i, w - 1);
}
function axis(a, row) {
  a = single(a); if (!(a instanceof Ref)) return isErr(a) ? a : VALUE;
  const lo = row ? a.r1 : a.c1, n = row ? height(a) : width(a);
  if (n === 1) return lo;
  const m = Math.min(n, 100000), d = Array.from({ length: m }, (_, i) => lo + i);
  return row ? new Arr(m, 1, d) : new Arr(1, m, d);
}
function xnpv(r, v, d) { let s = 0; for (let i = 0; i < v.length; i++) s += v[i] / (1 + r) ** ((Math.floor(d[i]) - Math.floor(d[0])) / 365); return s; }
