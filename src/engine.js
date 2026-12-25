// The calculator: evaluates a workbook in dependency order, says which results reproduce the file,
// and answers "what if these cells were different" without touching the baseline.
import { parse, parseStruct, mapAst, a1, parseA1, colName } from './formula.js';
import {
  FUNCS, LAZY, VOLATILE, Ref, Refs, Arr, MAX_ROW, MAX_COL, err, isErr, toNum, toStr, toBool, toArr, compare, power, cellValue,
  parseNumber, formatText, criterion, serial, DIV0, VALUE, REF, NAME, NUM, NA, NULL,
} from './functions.js';

const CIRC = err('#CIRC!'), UNSUPPORTED = err('#UNSUPPORTED!');
const PASS_ERRORS = new Set(['COUNT', 'COUNTA', 'ISREF', 'TYPE', 'AGGREGATE']);
const REF_ONLY = new Set(['ROW', 'COLUMN', 'ROWS', 'COLUMNS', 'AREAS', 'ISREF', 'OFFSET']); // first argument is located, not read
const MAX_DYNAMIC_PASSES = 8;
// Excel functions we do not calculate, but which read nothing beyond their arguments. Any other unknown function might read anything.
const PURE = new Set(`ACCRINT ACCRINTM ACOT ACOTH AMORDEGRC AMORLINC ARABIC ASC BASE BESSELI BESSELJ BESSELK BESSELY BETADIST BETA.DIST BETAINV BETA.INV BIN2DEC BIN2HEX BIN2OCT
BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR CEILING.PRECISE CHIDIST CHIINV CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHITEST CHOOSECOLS CHOOSEROWS
COMBINA COMPLEX CONFIDENCE CONFIDENCE.NORM CONFIDENCE.T CONVERT COT COTH COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CRITBINOM CSC CSCH DAVERAGE DCOUNT DCOUNTA DEC2BIN DEC2HEX
DEC2OCT DECIMAL DELTA DGET DISC DMAX DMIN DOLLARDE DOLLARFR DPRODUCT DROP DSTDEV DSTDEVP DSUM DURATION DVAR DVARP ERF ERF.PRECISE ERFC ERFC.PRECISE EXPAND EXPONDIST EXPON.DIST FACTDOUBLE FDIST F.DIST
F.DIST.RT FILTER FINV F.INV F.INV.RT FISHER FISHERINV FTEST F.TEST FVSCHEDULE GAMMA GAMMADIST GAMMA.DIST GAMMAINV GAMMA.INV GAMMALN GAMMALN.PRECISE GAUSS GESTEP GROWTH HEX2BIN HEX2DEC
HEX2OCT HSTACK HYPGEOMDIST HYPGEOM.DIST INTRATE ISO.CEILING ISPMT KURT LINEST LOGEST LOGINV LOGNORMDIST LOGNORM.DIST LOGNORM.INV MDETERM MDURATION MINVERSE MODE.MULT MULTINOMIAL MUNIT NEGBINOMDIST
NEGBINOM.DIST NUMBERVALUE OCT2BIN OCT2DEC OCT2HEX ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD PDURATION PERCENTRANK PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI POISSON POISSON.DIST PRICE PRICEDISC
PRICEMAT PROB RECEIVED ROMAN RRI SEC SECH SEQUENCE SERIESSUM SKEW.P SORT SORTBY SQRTPI STANDARDIZE STEYX TAKE TBILLEQ TBILLPRICE TBILLYIELD TDIST T.DIST T.DIST.2T T.DIST.RT TEXTAFTER TEXTBEFORE
TEXTSPLIT TINV T.INV T.INV.2T TOCOL TOROW TREND TRIMMEAN TTEST T.TEST UNIQUE VDB VSTACK WEIBULL WEIBULL.DIST WRAPCOLS WRAPROWS YIELD YIELDDISC YIELDMAT ZTEST Z.TEST`.split(/\s+/));

// ---------------------------------------------------------------- compiling a formula to closures
const intersect = (x, v) => {
  if (v.r1 === v.r2 && v.c1 === v.c2) return cellValue(x, v.s, v.r1, v.c1);
  if (v.c1 === v.c2 && x.r >= v.r1 && x.r <= v.r2) return cellValue(x, v.s, x.r, v.c1);
  if (v.r1 === v.r2 && x.c >= v.c1 && x.c <= v.c2) return cellValue(x, v.s, v.r1, x.c);
  return VALUE;
};
/** Reference to value. In array expressions a multi-cell reference becomes an array, elsewhere Excel intersects it with the current row or column. */
function deref(x, v, am) {
  if (v instanceof Refs) { if (v.items.length > 1) return VALUE; v = v.items[0]; }
  if (!(v instanceof Ref)) return v;
  if (v.r1 === v.r2 && v.c1 === v.c2) return cellValue(x, v.s, v.r1, v.c1);
  if (!am) return intersect(x, v);
  try { return toArr(x, v); } catch (e) { if (isErr(e)) return e; throw e; }
}
const pick = (v, r, c) => {
  if (!(v instanceof Arr)) return v;
  if (v.rows === 1) r = 0;
  if (v.cols === 1) c = 0;
  return r < v.rows && c < v.cols ? v.get(r, c) : NA;
};
function lift(vals, f) {
  let rows = 1, cols = 1;
  for (const v of vals) if (v instanceof Arr) { if (v.rows > rows) rows = v.rows; if (v.cols > cols) cols = v.cols; }
  const d = new Array(rows * cols);
  for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) d[r * cols + c] = f(r, c);
  return new Arr(rows, cols, d);
}
const fin = (v) => (Number.isFinite(v) ? (v === 0 ? 0 : v) : NUM);
const near = (a, b) => Math.abs(a - b) <= 1e-14 * Math.abs(a) && a.toPrecision(15) === b.toPrecision(15);
const numeric = (f) => (a, b, x) => {
  if (typeof a !== 'number') { a = toNum(a, x); if (typeof a !== 'number') return a; }
  if (typeof b !== 'number') { b = toNum(b, x); if (typeof b !== 'number') return b; }
  return f(a, b);
};
const compared = (f) => (a, b) => (isErr(a) ? a : isErr(b) ? b : f(compare(a, b)));
const OPS = {
  '+': numeric((a, b) => fin(a + b)), '-': numeric((a, b) => fin(a - b)), '*': numeric((a, b) => fin(a * b)),
  '/': numeric((a, b) => (b === 0 ? DIV0 : fin(a / b))), '^': numeric(power),
  '&': (a, b) => { a = toStr(a); if (typeof a !== 'string') return a; b = toStr(b); return typeof b !== 'string' ? b : a.length + b.length > 32767 ? VALUE : a + b; },
  '=': compared((d) => d === 0), '<>': compared((d) => d !== 0), '<': compared((d) => d < 0), '>': compared((d) => d > 0), '<=': compared((d) => d <= 0), '>=': compared((d) => d >= 0),
};
// Excel turns a nearly-zero result into zero only when the addition or subtraction is the last thing the formula does.
const LAST = {
  '+': numeric((a, b) => (a !== -b && near(a, -b) ? 0 : fin(a + b))),
  '-': numeric((a, b) => (a !== b && near(a, b) ? 0 : fin(a - b))),
};
const COERCE = { n: toNum, s: toStr, b: toBool, v: (v) => v, e: (v) => v };

const kindsOf = new Map();
/** Argument kinds for n arguments, or null when the count is wrong. */
function kinds(fn, n) {
  const key = `${fn}/${n}`; let k = kindsOf.get(key);
  if (k !== undefined) return k;
  const [spec, , min = 1, max = spec.includes('*') ? 255 : spec.length] = FUNCS[fn], star = spec.indexOf('*');
  if (n < min || n > max) k = null;
  else if (star < 0) k = spec.slice(0, n);
  else { const rep = spec.slice(star + 1); k = spec.slice(0, star); while (k.length < n) k += rep; k = k.slice(0, n); }
  kindsOf.set(key, k);
  return k;
}

class Compiler {
  constructor(engine, s, r, c) { this.e = engine; this.s = s; this.r = r; this.c = c; this.deps = []; this.why = null; this.volatile = null; this.sub = false; this.dyn = false; this.opaque = false; this.noDeps = 0; this.depth = 0; }
  /** We cannot calculate this. opaque: nor can we tell which cells it reads. */
  bad(why, opaque = true) { this.why ??= why; this.opaque ||= opaque; return () => NAME; }
  ref(sheet, r1, c1, r2, c2) {
    const s = sheet === null || sheet === undefined ? this.s : this.e.sheetIndex(sheet);
    if (s === undefined) { this.opaque = true; return () => REF; }
    return this.at(new Ref(s, r1, c1, r2, c2));
  }
  at(ref) { if (!this.noDeps) this.deps.push(ref); return ref; }
  /** The rectangle of a table reference, or undefined when we do not understand it. */
  struct(n) {
    const p = parseStruct(n.text), t = p && this.e.tableFor(p.table, this.s, this.r, this.c); if (!t) return undefined;
    let c1 = t.c1, c2 = t.c2;
    if (p.from !== null) {
      const a = t.columns.get(p.from.toLowerCase()), b = t.columns.get(p.to.toLowerCase()); if (a === undefined || b === undefined) return undefined;
      c1 = t.c1 + Math.min(a, b); c2 = t.c1 + Math.max(a, b);
    }
    const parts = new Set(p.parts.length ? p.parts : ['data']), body1 = t.r1 + t.headerRows, body2 = t.r2 - t.totalsRows; let r1 = Infinity, r2 = 0;
    const add = (a, b) => { r1 = Math.min(r1, a); r2 = Math.max(r2, b); return a <= b; };
    if (parts.has('this row')) { if (parts.size > 1 || t.s !== this.s || this.r < body1 || this.r > body2) return undefined; add(this.r, this.r); }
    if (parts.has('headers') && !add(t.r1, body1 - 1)) return undefined;
    if (parts.has('totals') && !add(body2 + 1, t.r2)) return undefined;
    if (parts.has('data') && !add(body1, body2)) return undefined;
    if (parts.has('all')) add(t.r1, t.r2);
    if (parts.has('headers') && parts.has('totals') && !parts.has('data') && !parts.has('all')) return undefined;
    return new Ref(t.s, r1, c1, r2, c2);
  }
  /** Reference nodes give a Ref (or a closure for a bad sheet); anything else undefined. */
  plain(n) {
    switch (n?.k) {
      case 'ref': return this.ref(n.sheet, n.r, n.c, n.r, n.c);
      case 'range': return this.ref(n.sheet, n.a.r, n.a.c, n.b.r, n.b.c);
      case 'cols': return this.ref(n.sheet, 1, n.c1, MAX_ROW, n.c2);
      case 'rows': return this.ref(n.sheet, n.r1, 1, n.r2, MAX_COL);
      case 'struct': { const ref = this.struct(n); return ref && this.at(ref); }
    }
    return undefined;
  }
  isPlain(n) {
    while (n?.k === 'paren') n = n.x;
    if (n?.k === 'name') { const d = this.e.lookupName(n.v, n.sheet, this.s); return !!d && !!d.ast && d.ast.k !== 'name' && this.isPlain(d.ast); }
    return ['ref', 'range', 'cols', 'rows'].includes(n?.k) || (n?.k === 'struct' && this.struct(n) !== undefined);
  }
  /** The rectangle a node always refers to, wherever that is known without calculating: {s, r1, c1, r2, c2}, null if empty, else undefined. */
  fixed(n) {
    while (n?.k === 'paren') n = n.x;
    if (n?.k === 'name') { const d = this.e.lookupName(n.v, n.sheet, this.s); if (!d?.ast || !this.isPlain(n)) return undefined; n = this.localize(d); while (n.k === 'paren') n = n.x; }
    if (n?.k === 'rangeop' && n.op === ' ') {
      const a = this.fixed(n.l), b = this.fixed(n.r); if (!a || !b) return a === null || b === null ? null : undefined;
      const o = { s: a.s, r1: Math.max(a.r1, b.r1), c1: Math.max(a.c1, b.c1), r2: Math.min(a.r2, b.r2), c2: Math.min(a.c2, b.c2) };
      return a.s !== b.s || o.r1 > o.r2 || o.c1 > o.c2 ? null : o;
    }
    this.noDeps++; const p = this.plain(n); this.noDeps--;
    return p instanceof Ref ? p : undefined;
  }
  /** Closure giving a value, an array, or a reference. am: evaluate as an array expression. */
  raw(n, am, last = false) {
    const p = this.plain(n);
    if (p !== undefined) return p instanceof Ref ? () => p : p;
    switch (n.k) {
      case 'num': case 'str': case 'bool': { const v = n.v; return () => v; }
      case 'err': { const v = err(n.v); return () => v; }
      case 'paren': return this.raw(n.x, am);
      case 'arr': {
        const w = Math.max(...n.rows.map((r) => r.length)), d = n.rows.flatMap((r) => Array.from({ length: w }, (_, i) => (!r[i] ? NA : r[i].k === 'err' ? err(r[i].v) : r[i].v)));
        const v = new Arr(n.rows.length, w, d); return () => v;
      }
      case 'bin': return this.bin(n, am, last);
      case 'un': {
        const f = this.val(n.x, am);
        if (n.op === '+') return f;
        const g = (v, x) => { v = toNum(v, x); return typeof v === 'number' ? (v === 0 ? 0 : -v) : v; };
        return (x) => { const v = f(x); return v instanceof Arr ? lift([v], (r, c) => g(v.get(r, c), x)) : g(v, x); };
      }
      case 'pct': {
        const f = this.val(n.x, am), g = (v, x) => { v = toNum(v, x); return typeof v === 'number' ? v / 100 : v; };
        return (x) => { const v = f(x); return v instanceof Arr ? lift([v], (r, c) => g(v.get(r, c), x)) : g(v, x); };
      }
      case 'union': {
        const fs = n.items.map((i) => this.raw(i, am));
        return (x) => { const out = []; for (const f of fs) { const v = f(x); if (v instanceof Ref) out.push(v); else if (v instanceof Refs) out.push(...v.items); else return isErr(v) ? v : VALUE; } return new Refs(out); };
      }
      case 'rangeop': {
        if (n.op === ' ') { const o = this.fixed(n); if (o === null) return () => NULL; if (o) { const ref = new Ref(o.s, o.r1, o.c1, o.r2, o.c2); if (!this.noDeps) this.deps.push(ref); return () => ref; } }
        const l = this.raw(n.l, am), r = this.raw(n.r, am);
        if (n.op === ' ') return (x) => {
          const a = l(x), b = r(x); if (isErr(a)) return a; if (isErr(b)) return b;
          if (!(a instanceof Ref && b instanceof Ref)) return VALUE;
          const r1 = Math.max(a.r1, b.r1), r2 = Math.min(a.r2, b.r2), c1 = Math.max(a.c1, b.c1), c2 = Math.min(a.c2, b.c2);
          return a.s !== b.s || r1 > r2 || c1 > c2 ? NULL : new Ref(a.s, r1, c1, r2, c2);
        };
        if (this.isPlain(n.l) && this.isPlain(n.r)) { // Sales[Qty]:Sales[Rate]
          const a = this.fixed(n.l), b = this.fixed(n.r);
          if (a && b && a.s === b.s) { const ref = this.at(new Ref(a.s, Math.min(a.r1, b.r1), Math.min(a.c1, b.c1), Math.max(a.r2, b.r2), Math.max(a.c2, b.c2))); return () => ref; }
        }
        this.dyn = true;
        return (x) => {
          const a = l(x), b = r(x); if (isErr(a)) return a; if (isErr(b)) return b;
          if (!(a instanceof Ref && b instanceof Ref) || a.s !== b.s) return VALUE;
          return x.dynamic(new Ref(a.s, Math.min(a.r1, b.r1), Math.min(a.c1, b.c1), Math.max(a.r2, b.r2), Math.max(a.c2, b.c2)));
        };
      }
      case 'name': return this.name(n, am, last);
      case 'call': return this.call(n, am);
      case 'struct': return this.bad(`the table reference ${n.text} could not be resolved`);
      case 'ext': return this.bad(`it reads another workbook (${n.text})`);
      case 'unsup': return this.bad(`${n.why} is not supported (${n.text})`);
    }
    return this.bad(`unknown syntax (${n.k})`);
  }
  /** Closure giving a scalar or an array, never a reference. */
  val(n, am) {
    if (n === null) return () => null;
    if (n.k === 'ref') {
      const p = this.plain(n); if (!(p instanceof Ref)) return p;
      const { s, r1: r, c1: c } = p;
      return (x) => { const col = x.V[s][c]; if (col === undefined) return null; const v = col[r]; return v === undefined ? null : v; };
    }
    if (!am && ['range', 'cols', 'rows', 'name', 'paren', 'struct', 'rangeop'].includes(n.k)) {
      // Implicit intersection is decided by position alone, so depend on the one cell it picks and not on the whole range.
      const o = this.fixed(n);
      if (o) {
        const r = o.r1 === o.r2 ? o.r1 : o.c1 === o.c2 && this.r >= o.r1 && this.r <= o.r2 ? this.r : 0, c = o.c1 === o.c2 ? o.c1 : o.r1 === o.r2 && this.c >= o.c1 && this.c <= o.c2 ? this.c : 0;
        if (!r || !c) return () => VALUE;
        if (!this.noDeps) this.deps.push(new Ref(o.s, r, c, r, c));
        return (x) => cellValue(x, o.s, r, c);
      }
    }
    const f = this.raw(n, am);
    if (['num', 'str', 'bool', 'err', 'arr', 'bin', 'un', 'pct'].includes(n.k)) return f;
    return (x) => { const v = f(x); return typeof v === 'object' && v !== null ? deref(x, v, am) : v; };
  }
  bin(n, am, last) {
    // Left-deep chains such as A1+A2+... are walked in a loop, so long sums cannot exhaust the stack.
    const chain = []; let base = n;
    while (base.k === 'bin') { chain.push(base); base = base.l; }
    let f = this.val(base, am);
    for (let i = chain.length - 1; i >= 0; i--) {
      const { op, r } = chain[i], l = f, g = this.val(r, am), o = (last && i === 0 && LAST[op]) || OPS[op];
      f = (x) => {
        const a = l(x), b = g(x);
        if (a instanceof Arr || b instanceof Arr) return lift([a, b], (p, q) => o(pick(a, p, q), pick(b, p, q), x));
        return o(a, b, x);
      };
    }
    return f;
  }
  name(n, am, last) {
    const d = this.e.lookupName(n.v, n.sheet, this.s);
    if (!d) { this.opaque = true; return () => NAME; }
    if (!d.ast) return this.bad(`the name ${n.v} could not be read`);
    if (this.depth > 20) return this.bad(`the name ${n.v} refers to itself`);
    const ast = this.localize(d);
    this.depth++;
    try { return this.raw(ast, am || !this.isPlain(ast), last); } finally { this.depth--; }
  }
  /** Relative references inside a name are stored as seen from A1 and wrap at the edges of the grid. */
  localize(d) {
    const mv = (k) => ({ ...k, r: k.absR ? k.r : ((k.r + this.r - 2) % MAX_ROW) + 1, c: k.absC ? k.c : ((k.c + this.c - 2) % MAX_COL) + 1 });
    return d.relative ? mapAst(d.ast, (k) => {
      if (k.k === 'ref') return mv(k);
      if (k.k !== 'range') return k;
      const a = mv(k.a), b = mv(k.b);
      return { ...k, a: { ...a, r: Math.min(a.r, b.r), c: Math.min(a.c, b.c) }, b: { ...b, r: Math.max(a.r, b.r), c: Math.max(a.c, b.c) } };
    }) : d.ast;
  }
  call(n, am) {
    const { fn, args } = n;
    if (LAZY.has(fn)) return this.lazy(fn, args, am);
    const def = Object.hasOwn(FUNCS, fn) ? FUNCS[fn] : null;
    if (!def) {
      const f = this.bad(`function ${fn} is not supported`, !PURE.has(fn));
      for (const a of args) if (a !== null) this.raw(a, am); // so that we know what it reads
      return f;
    }
    const ks = kinds(fn, args.length);
    if (ks === null) { for (const a of args) if (a !== null) this.raw(a, am); return this.bad(`${fn} has the wrong number of arguments`); }
    if (VOLATILE.has(fn)) this.volatile ??= fn;
    if (fn === 'SUBTOTAL' || fn === 'AGGREGATE') this.sub = true;
    if (fn === 'OFFSET' || fn === 'INDIRECT') this.dyn = true;
    const m = args.length, fs = new Array(m), impl = def[1], pass = PASS_ERRORS.has(fn);
    for (let i = 0; i < m; i++) {
      const k = ks[i], a = args[i];
      if (k === 'r' || k === 'a') {
        const skip = i === 0 && REF_ONLY.has(fn) && a !== null && this.isPlain(a);
        if (skip) this.noDeps++;
        fs[i] = a === null ? () => null : this.raw(a, am || k === 'a');
        if (skip) this.noDeps--;
      } else fs[i] = this.val(a, am);
    }
    const run = (x, v) => { try { return impl(x, ...v); } catch (e) { if (isErr(e)) return e; throw e; } };
    return (x) => {
      const v = new Array(m); let up = false;
      for (let i = 0; i < m; i++) {
        const k = ks[i]; let t = fs[i](x);
        if (k === 'r' || k === 'a') { if (!pass && isErr(t)) return t; v[i] = t; continue; }
        if (t instanceof Arr) { if (t.data.length === 1) t = t.data[0]; else { up = true; v[i] = t; continue; } }
        if (k !== 'e') { t = COERCE[k](t, x); if (typeof t === 'object' && t !== null) return t; }
        v[i] = t;
      }
      if (!up) return run(x, v);
      const wide = v.map((t, i) => (ks[i] === 'r' || ks[i] === 'a' ? null : t));
      return lift(wide, (r, c) => {
        const w = v.slice();
        for (let i = 0; i < m; i++) {
          if (!(wide[i] instanceof Arr)) continue;
          let t = pick(wide[i], r, c);
          if (ks[i] !== 'e') { t = COERCE[ks[i]](t, x); if (typeof t === 'object' && t !== null) return t; }
          w[i] = t;
        }
        const t = deref(x, run(x, w), false);
        return t instanceof Arr ? t.data[0] : t;
      });
    };
  }
  lazy(fn, args, am) {
    const m = args.length, V = (i) => this.val(args[i], am), R = (i) => (args[i] === null ? () => null : this.raw(args[i], am));
    const bad = () => this.bad(`${fn} has the wrong number of arguments`);
    // When a condition is an array every branch is needed; `choose` then picks one per element.
    const spread = (x, conds, branches, choose) => {
      const cs = conds.map((f) => f(x)), bs = branches.map((f) => { const v = f(x); try { return v instanceof Ref ? toArr(x, v) : v instanceof Refs ? VALUE : v; } catch (e) { if (isErr(e)) return e; throw e; } });
      return lift([...cs, ...bs], (r, c) => choose((i) => pick(cs[i], r, c), (i) => (i < bs.length ? pick(bs[i], r, c) : NA)));
    };
    if (fn === 'IF') {
      if (m < 2 || m > 3) return bad();
      const c = V(0), a = R(1), b = m > 2 ? R(2) : () => false;
      return (x) => {
        const t = c(x);
        if (t instanceof Arr) return spread(x, [() => t], [a, b], (C, B) => { const k = toBool(C(0)); return isErr(k) ? k : B(k ? 0 : 1); });
        const k = toBool(t);
        return k === true ? a(x) : k === false ? b(x) : k;
      };
    }
    if (fn === 'IFERROR' || fn === 'IFNA') {
      if (m !== 2) return bad();
      const f = V(0), g = R(1), hit = fn === 'IFNA' ? (v) => v === NA : isErr;
      return (x) => { const v = f(x); return v instanceof Arr ? spread(x, [() => v], [g], (C, B) => (hit(C(0)) ? B(0) : C(0))) : hit(v) ? g(x) : v; };
    }
    if (fn === 'IFS') {
      if (m < 2 || m % 2) return bad();
      const cs = [], bs = []; for (let i = 0; i < m; i += 2) { cs.push(V(i)); bs.push(R(i + 1)); }
      return (x) => {
        for (let i = 0; i < cs.length; i++) {
          const t = cs[i](x);
          if (t instanceof Arr) return spread(x, cs, bs, (C, B) => { for (let j = 0; j < cs.length; j++) { const k = toBool(C(j)); if (isErr(k)) return k; if (k) return B(j); } return NA; });
          const k = toBool(t); if (isErr(k)) return k; if (k) return bs[i](x);
        }
        return NA;
      };
    }
    if (fn === 'CHOOSE') {
      if (m < 2) return bad();
      const c = V(0), bs = args.slice(1).map((_, i) => R(i + 1));
      const ix = (v, x) => { v = toNum(v, x); if (isErr(v)) return v; v = Math.trunc(v); return v < 1 || v > bs.length ? VALUE : v - 1; };
      return (x) => {
        const t = c(x);
        if (t instanceof Arr) return spread(x, [() => t], bs, (C, B) => { const i = ix(C(0), x); return isErr(i) ? i : B(i); });
        const i = ix(t, x); return isErr(i) ? i : bs[i](x);
      };
    }
    // SWITCH
    if (m < 3) return bad();
    const f = V(0), ks = [], bs = []; let i = 1;
    for (; i + 1 < m; i += 2) { ks.push(V(i)); bs.push(R(i + 1)); }
    const other = i < m ? R(i) : null;
    return (x) => {
      const v = f(x); if (isErr(v)) return v;
      if (v instanceof Arr) return spread(x, [() => v, ...ks], other ? [...bs, other] : bs, (C, B) => { const t = C(0); if (isErr(t)) return t; for (let j = 0; j < ks.length; j++) if (eqSwitch(t, C(j + 1))) return B(j); return other ? B(bs.length) : NA; });
      for (let j = 0; j < ks.length; j++) { const k = ks[j](x); if (isErr(k)) return k; if (eqSwitch(v, k)) return bs[j](x); }
      return other ? other(x) : NA;
    };
  }
}
const eqSwitch = (a, b) => !isErr(b) && compare(a, b) === 0;

// ---------------------------------------------------------------- small structures
/** Set of row numbers with fast "next member at or after". */
class Bits {
  constructor(n) { this.w = new Uint32Array((n >> 5) + 1); this.t = new Uint32Array((n >> 10) + 1); }
  copy() { const b = Object.create(Bits.prototype); b.w = this.w.slice(); b.t = this.t.slice(); return b; }
  has(i) { return (this.w[i >> 5] >>> (i & 31)) & 1; }
  set(i) {
    if (i >> 5 >= this.w.length) { const w = new Uint32Array(((i >> 5) + 1) * 2), t = new Uint32Array((w.length >> 5) + 1); w.set(this.w); t.set(this.t); this.w = w; this.t = t; }
    this.w[i >> 5] |= 1 << (i & 31); this.t[i >> 10] |= 1 << ((i >> 5) & 31);
  }
  clear(i) { const k = i >> 5; if (k < this.w.length) { this.w[k] &= ~(1 << (i & 31)); if (!this.w[k]) this.t[k >> 5] &= ~(1 << (k & 31)); } }
  next(lo, hi) {
    let k = lo >> 5; const w = this.w, t = this.t;
    if (k >= w.length) return -1;
    let m = w[k] & (-1 << (lo & 31));
    if (!m) {
      k++; let j = k >> 5; if (j >= t.length) return -1;
      let q = k & 31 ? t[j] & (-1 << (k & 31)) : t[j];
      while (!q) { if (++j >= t.length || j << 10 > hi) return -1; q = t[j]; }
      k = (j << 5) + 31 - Math.clz32(q & -q); m = w[k];
    }
    const i = (k << 5) + 31 - Math.clz32(m & -m);
    return i <= hi ? i : -1;
  }
}
/** Row intervals of ranges; finds those covering a row. `max` can be copied so that a search may drop what it has already found. */
class Intervals {
  constructor(items) {
    this.items = items.sort((a, b) => a.r1 - b.r1); this.n = items.length;
    let z = 1; while (z < this.n) z *= 2; this.z = z; this.max = new Int32Array(2 * z).fill(-1);
    items.forEach((it, i) => { this.max[z + i] = it.r2; });
    for (let i = z - 1; i > 0; i--) this.max[i] = Math.max(this.max[2 * i], this.max[2 * i + 1]);
  }
  find(r, c, max, drop, fn, k = 1, lo = 0, size = this.z) {
    if (lo >= this.n || max[k] < r || this.items[lo].r1 > r) return;
    if (k >= this.z) { const it = this.items[lo]; if (c >= it.c1 && c <= it.c2) { if (drop) max[k] = -1; fn(it); } return; }
    const h = size >> 1;
    this.find(r, c, max, drop, fn, 2 * k, lo, h); this.find(r, c, max, drop, fn, 2 * k + 1, lo + h, h);
    if (drop) max[k] = Math.max(max[2 * k], max[2 * k + 1]);
  }
}
class Heap {
  constructor() { this.a = []; }
  push(k, v) { const a = this.a; let i = a.length; a.push(null); while (i > 0) { const p = (i - 1) >> 1; if (a[p].k <= k) break; a[i] = a[p]; i = p; } a[i] = { k, v }; }
  pop() {
    const a = this.a, top = a[0], e = a.pop(); if (!a.length) return top.v;
    let i = 0; for (;;) { let j = 2 * i + 1; if (j >= a.length) break; if (j + 1 < a.length && a[j + 1].k < a[j].k) j++; if (a[j].k >= e.k) break; a[i] = a[j]; i = j; }
    a[i] = e; return top.v;
  }
  get size() { return this.a.length; }
}

/** Every dependency of a node, including the ones OFFSET, INDIRECT and A1:INDEX() turned out to need. */
const depsOf = (n) => (n.dynDeps ? n.deps.concat(n.dynDeps) : n.deps);
const cellsOf = (n, fn) => { if (!n.arr) fn(n.r, n.c); else for (let r = n.arr.r1; r <= n.arr.r2; r++) for (let c = n.arr.c1; c <= n.arr.c2; c++) fn(r, c); };

/**
 * Strongly connected components in dependency order (Tarjan, no recursion). `pending(s)[c]` holds the rows of
 * nodes not finished yet, so a range whose cells are all done costs next to nothing however long it is.
 */
function components(list, N, pending, emit) {
  const info = new Map(), stack = [], frames = []; let count = 0;
  const enter = (n) => { const i = { i: ++count, low: count, self: false }; info.set(n, i); stack.push(n); frames.push({ n, i, deps: depsOf(n), d: 0, c: 0, r: 0 }); };
  for (const root of list) {
    if (info.has(root)) continue;
    enter(root);
    while (frames.length) {
      const f = frames[frames.length - 1]; let next = null;
      scan: while (f.d < f.deps.length) {
        const a = f.deps[f.d], P = pending[a.s];
        if (P) {
          if (f.c === 0) { f.c = a.c1; f.r = a.r1; }
          for (const end = Math.min(a.c2, P.length - 1); f.c <= end; f.c++, f.r = a.r1) {
            const b = P[f.c]; if (b === undefined) continue;
            for (let r = b.next(f.r, a.r2); r >= 0; r = r + 1 <= a.r2 ? b.next(r + 1, a.r2) : -1) {
              const m = N[a.s][f.c][r], t = info.get(m);
              if (t === undefined) { f.r = r; next = m; break scan; }
              if (m === f.n) f.i.self = true;
              if (t.i < f.i.low) f.i.low = t.i;
            }
          }
        }
        f.d++; f.c = 0;
      }
      if (next) { enter(next); continue; }
      frames.pop();
      if (frames.length) { const p = frames[frames.length - 1].i; if (f.i.low < p.low) p.low = f.i.low; }
      if (f.i.low === f.i.i) {
        const out = []; let m;
        do { m = stack.pop(); out.push(m); cellsOf(m, (r, c) => { if (N[m.s][c][r] === m) pending[m.s][c].clear(r); }); } while (m !== f.n);
        emit(out.reverse(), out.length > 1 || f.i.self);
      }
    }
  }
}

const sameValue = (a, b) => a === b || (typeof a === 'number' && typeof b === 'number' && Math.abs(a - b) <= 1e-14 * Math.abs(a));
/** Does our value reproduce what Excel saved? */
export function matches(ours, saved) {
  if (typeof ours === 'number' && typeof saved === 'number') { const d = Math.abs(ours - saved); return d <= 1e-9 || d <= 1e-9 * Math.max(Math.abs(ours), Math.abs(saved)); }
  if (ours === '' && saved === null) return true;
  return ours === saved;
}
const show = (v) => (v === null ? 'nothing' : typeof v === 'string' ? `"${v.length > 30 ? v.slice(0, 30) + '…' : v}"` : typeof v === 'object' ? v.error : String(v));
const normal = (v) => (v === undefined ? null : v !== null && typeof v === 'object' ? err(v.error) : v);

// ---------------------------------------------------------------- the engine
export class Engine {
  constructor(workbook) {
    this.wb = workbook;
    this.sheets = workbook.sheets;
    this.byName = new Map(); this.byLower = new Map();
    this.sheets.forEach((s, i) => { this.byName.set(s.name, i); if (!this.byLower.has(s.name.toLowerCase())) this.byLower.set(s.name.toLowerCase(), i); });
    this.names = new Map();
    for (const n of workbook.names ?? []) {
      let d;
      this.names.set(`${n.sheet ?? ''}|${n.name.toLowerCase()}`, { get value() { return (d ??= readName(n.ref)); } });
    }
    this.tables = [];
    for (const t of workbook.tables ?? []) {
      const [p, q = p] = t.ref.split(':').map(parseA1), s = typeof t.sheet === 'number' ? t.sheet : this.sheetIndex(t.sheet);
      if (!p || !q || s === undefined || !this.sheets[s]) continue;
      const columns = new Map(); t.columns.forEach((n, i) => { if (!columns.has(n.toLowerCase())) columns.set(n.toLowerCase(), i); });
      this.tables.push({ key: t.name.toLowerCase(), s, r1: p.r, c1: p.c, r2: q.r, c2: q.c, headerRows: t.headerRows, totalsRows: t.totalsRows, columns });
    }
    this.hiddenKinds = new Map();
    this.maxRow = 1; this.maxCol = 1; this.nodes = [];
    this.V = []; this.N = []; this.prefix = [];
    this.sheets.forEach((s, i) => this.load(s, i));
    this.now = nowSerial(workbook.date1904);
    this.base = null; this.graph = null;
  }

  sheetIndex(name) { return this.byName.get(name) ?? this.byLower.get(name.toLowerCase()); }
  lookupName(name, sheet, here) {
    const k = name.toLowerCase(), s = sheet === null || sheet === undefined ? here : this.sheetIndex(sheet);
    const d = (this.names.get(`${s}|${k}`) ?? this.names.get(`|${k}`))?.value; if (d) return d;
    return this.tables.some((t) => t.key === k) ? { ast: { k: 'struct', text: `${name}[]` }, relative: false } : null;
  }
  /** The table with this name, or without a name the one that holds the cell. */
  tableFor(name, s, r, c) {
    if (name !== null) { const k = name.toLowerCase(); return this.tables.find((t) => t.key === k); }
    return this.tables.find((t) => t.s === s && r >= t.r1 && r <= t.r2 && c >= t.c1 && c <= t.c2);
  }
  /** Why a row is hidden: '' (it is not), 'filter', 'manual' or 'unclear'. */
  hiddenKind(s, r) {
    const sheet = this.sheets[s]; if (!sheet.hiddenRows?.has(r)) return '';
    if (!sheet.filtered) return 'manual';
    const key = s * 2097152 + r; let kind = this.hiddenKinds.get(key);
    if (kind === undefined) {
      const f = (sheet.filters ?? []).find((q) => { const [a, b] = q.ref.replace(/\$/g, '').split(':').map(parseA1); return a && b && r > a.r && r <= b.r; });
      // A hidden row that meets every criterion was not hidden by them. Outside the filtered block it is not clear either:
      // Excel is known to treat rows hidden by hand differently while a filter is on.
      kind = f && !f.columns.every((q) => meets(sheet, f, q, r, this.wb.date1904)) ? 'filter' : 'unclear';
      this.hiddenKinds.set(key, kind);
    }
    return kind;
  }
  id(s, r, c) { return ((this.prefix[s] ??= [])[c] ??= `${this.sheets[s].name}!${colName(c)}`) + r; }
  /** @returns {{s:number, r:number, c:number}} */
  locate(id) {
    const i = id.lastIndexOf('!'), s = this.sheetIndex(id.slice(0, i)), p = parseA1(id.slice(i + 1));
    if (i < 0 || s === undefined || !p) throw new RangeError(`No such cell: ${id}`);
    return { s, r: p.r, c: p.c };
  }

  load(sheet, s) {
    const ends = [], counts = [];
    for (const cell of sheet.cells.values()) { const { r, c } = cell; if (!(ends[c] >= r)) ends[c] = r; counts[c] = (counts[c] ?? 0) + 1; }
    const V = [], N = [], arrays = [];
    ends.forEach((end, c) => { V[c] = end < counts[c] * 8 + 20000 ? new Array(end + 1).fill(null) : []; });
    for (const cell of sheet.cells.values()) {
      const { r, c } = cell;
      if (r > this.maxRow) this.maxRow = r; if (c > this.maxCol) this.maxCol = c;
      V[c][r] = normal(cell.v);
      if (cell.f === null || cell.f === undefined) continue;
      const n = this.compile(s, r, c, cell.f, cell.arr);
      n.saved = V[c][r]; this.nodes.push(n); (N[c] ??= [])[r] = n;
      if (n.arr) arrays.push(n);
    }
    // Results of something we have no formula for, such as a what-if data table.
    for (const { ref, why } of sheet.opaque ?? []) {
      const [p, q = p] = ref.split(':').map(parseA1); if (!p || !q || (q.r - p.r + 1) * (q.c - p.c + 1) > 1e6) continue;
      const n = this.node(s, p.r, p.c); n.arr = { r1: p.r, c1: p.c, r2: q.r, c2: q.c }; n.why = why; n.opaque = true; n.fn = () => NAME;
      this.nodes.push(n); arrays.push(n);
    }
    for (const n of arrays) cellsOf(n, (r, c) => { V[c] ??= []; const cur = (N[c] ??= [])[r]; if (!cur) N[c][r] = n; });
    this.V.push(V); this.N.push(N);
  }

  node(s, r, c) { return { s, r, c, arr: null, fn: null, deps: [], dynDeps: null, why: null, opaque: false, sub: false, dyn: false, rank: -1, scc: null, circ: false, own: null, flag: null }; }
  compile(s, r, c, f, arr) {
    const n = this.node(s, r, c);
    const m = arr ? /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i.exec(arr) : null;
    if (m) { const p = parseA1(m[1] + m[2]), q = m[3] ? parseA1(m[3] + m[4]) : p; if (p && q && (q.r - p.r + 1) * (q.c - p.c + 1) <= 1e6) n.arr = { r1: p.r, c1: p.c, r2: q.r, c2: q.c }; }
    const k = new Compiler(this, s, r, c);
    try { const ast = parse(f); n.fn = n.arr || ast.k === 'bin' ? k.raw(ast, !!n.arr, true) : k.val(ast, false); } catch (e) { n.fn = () => NAME; k.opaque = true; k.why ??= e instanceof RangeError ? 'the formula is nested too deeply' : `the formula could not be read (${e.message.slice(0, 80)})`; }
    n.deps = k.deps; n.why = k.why ?? (k.volatile ? `${k.volatile} changes every time the file is opened` : null);
    n.volatile = !k.why && !!k.volatile; n.sub = k.sub; n.dyn = k.dyn; n.opaque = k.opaque;
    return n;
  }

  /** What functions see while they run. */
  context(V, N, base) {
    const x = {
      V, N, base, memo: new Map(), s: 0, r: 0, c: 0, d1904: !!this.wb.date1904, now: this.now, maxRow: this.maxRow, maxCol: this.maxCol, dyn: null, flag: null,
      hidden: (s, r) => (this.sheets[s].hiddenRows ? this.hiddenKind(s, r) : ''),
      doubt: (why) => { x.flag = why; },
      isSubtotal: (s, r, c) => N[s][c]?.[r]?.sub === true,
      dynamic: (ref) => { (x.dyn ??= []).push(ref); return ref; },
      unsure: (why) => { x.flag = `${why} is not supported`; return VALUE; },
      resolve: (text) => {
        let n; try { n = parse(text.trim()); } catch { return REF; }
        const k = new Compiler(this, x.s, x.r, x.c); let v;
        if (!k.isPlain(n)) { if (n.k === 'ext' || n.k === 'struct' || n.k === 'unsup') return x.unsure(`INDIRECT to ${text}`); return REF; }
        try { v = k.raw(n, true)(x); } catch { return REF; }
        return v instanceof Ref ? v : REF;
      },
    };
    return x;
  }
  /** Run one formula: a value, or an Arr for array formulas. */
  run(x, n) {
    x.s = n.s; x.r = n.r; x.c = n.c; x.dyn = null; x.flag = null;
    let v;
    try { v = deref(x, n.fn(x), !!n.arr); } catch (e) { if (isErr(e)) v = e; else { v = VALUE; x.flag = 'the formula failed to calculate'; } }
    if (n.arr) return v instanceof Arr ? v : new Arr(1, 1, [v]);
    if (v instanceof Arr) v = v.data[0];
    return v === null || v === undefined ? 0 : v;
  }
  outputs(n, v, fn) {
    if (!n.arr) { fn(n.r, n.c, v); return; }
    cellsOf(n, (r, c) => { const t = pick(v, r - n.arr.r1, c - n.arr.c1); fn(r, c, t === null || t === undefined ? 0 : t); });
  }

  baseline() {
    if (this.base) return this.base.result;
    const { V, N } = this, T = this.sheets.map(() => []), reasons = new Map(), roots = new Map();
    const x = this.context(V, N, null);
    const pendingBits = () => N.map((cols) => cols.map((rows) => { const b = new Bits(rows.length); rows.forEach((_, r) => b.set(r)); return b; }));
    let retried = false;
    for (let pass = 1; ; pass++) {
      let rank = 0, unsettled = false; x.memo = new Map();
      const pending = pendingBits();
      for (const n of this.nodes) { n.circ = false; n.scc = null; n.late = false; }
      components(this.nodes, N, pending, (group, cyclic) => {
        for (const n of group) {
          n.rank = rank++;
          if (cyclic) { n.circ = true; n.scc = group; this.freeze(n); continue; }
          if (n.why) { this.freeze(n); continue; }
          const v = this.run(x, n);
          n.flag = x.flag;
          this.outputs(n, v, (r, c, t) => { if (N[n.s][c][r] === n) V[n.s][c][r] = t; });
          if (n.dyn) {
            n.dynDeps = x.dyn;
            if (x.dyn?.some((a) => { for (let c = a.c1; c < pending[a.s].length && c <= a.c2; c++) if (pending[a.s][c]?.next(a.r1, a.r2) >= 0) return true; return false; }) || (x.dyn && x.dyn.some((a) => covers(a, n)))) { unsettled = true; n.late = true; }
          }
        }
      });
      if (pass >= MAX_DYNAMIC_PASSES) break;
      if (unsettled) continue;
      // Early passes can send OFFSET/INDIRECT somewhere silly and tie a knot that is not there: untie it once and look again.
      const knots = retried ? [] : this.nodes.filter((n) => n.circ && n.dynDeps);
      if (!knots.length) break;
      retried = true; for (const n of knots) n.dynDeps = null;
    }
    // Trust, in the same order: a formula's own problem first, then anything it inherits.
    const saved = (n, r, c) => (n.arr ? normal(this.sheets[n.s].cells.get(a1(r, c))?.v) : n.saved), trusted = new Set();
    for (const n of this.nodes.slice().sort((a, b) => a.rank - b.rank)) {
      let own = n.why ?? (n.circ ? 'circular reference' : n.flag) ?? (n.late ? 'its OFFSET/INDIRECT target never settled' : null);
      if (!own) cellsOf(n, (r, c) => {
        if (own || N[n.s][c][r] !== n) return;
        const was = saved(n, r, c), now = V[n.s][c][r];
        if (!matches(now, was)) own = was === null ? 'the file holds no saved result for it' : `we calculate ${show(now)} but the file says ${show(was)}`;
      });
      n.own = own;
      // Blame the cause, not the symptom: a mismatch below an unreliable cell is reported as that cell's problem.
      const from = this.taintedDep(T, n);
      if (from && !(n.circ || n.why || n.flag || n.late)) own = null;
      cellsOf(n, (r, c) => {
        if (N[n.s][c][r] !== n) return;
        const id = this.id(n.s, r, c);
        if (!own && !from) { trusted.add(id); return; }
        if (own) { reasons.set(id, own); roots.set(id, { id, why: own }); } else { const q = roots.get(from); roots.set(id, q); reasons.set(id, `depends on ${q.id}: ${q.why}`); }
        (T[n.s][c] ??= new Bits(V[n.s][c].length)).set(r);
      });
    }
    const values = new Map();
    this.sheets.forEach((s, i) => {
      for (const { r, c } of s.cells.values()) values.set(this.id(i, r, c), V[i][c][r]);
      for (const n of this.nodes) if (n.s === i && n.arr) cellsOf(n, (r, c) => { const id = this.id(i, r, c); if (!values.has(id)) values.set(id, V[i][c][r] ?? null); });
    });
    this.base = { V, N, T, memo: x.memo, roots, result: { values, trusted, untrusted: reasons } };
    return this.base.result;
  }
  /** Cells we cannot calculate keep the value the file has for them. */
  freeze(n) { cellsOf(n, (r, c) => { if (this.N[n.s][c][r] === n) this.V[n.s][c][r] = n.arr ? normal(this.sheets[n.s].cells.get(a1(r, c))?.v) : n.saved; }); }
  /** An untrusted cell this node reads, or null. */
  taintedDep(T, n) {
    for (const a of depsOf(n)) {
      const cols = T[a.s];
      for (let c = a.c1; c <= a.c2 && c < cols.length; c++) { const b = cols[c]; if (b === undefined) continue; const r = b.next(a.r1, a.r2); if (r >= 0) return this.id(a.s, r, c); }
    }
    return null;
  }

  /**
   * Cells holding a result that depends on something we cannot see (another workbook, a macro function, a formula or reference we cannot
   * read, a data table), and every formula downstream of one. After any edit their saved values may be stale without our knowing.
   */
  opaque() {
    if (this.dark) return this.dark;
    this.buildGraph();
    const out = new Set(), seen = new Map(), done = new Set(), todo = [];
    const add = (n) => { if (done.has(n)) return; done.add(n); cellsOf(n, (r, c) => { if (this.N[n.s][c][r] === n) { out.add(this.id(n.s, r, c)); todo.push([n.s, r, c]); } }); };
    // A moving reference whose own inputs or result are in doubt may really point elsewhere.
    for (const n of this.nodes) if (n.opaque || (n.dyn && (n.own || this.base.T[n.s][n.c]?.has(n.r)))) add(n);
    while (todo.length) this.readers(...todo.pop(), add, seen);
    return (this.dark = out);
  }

  // -------------------------------------------------------------- who reads what
  buildGraph() {
    if (this.graph) return this.graph;
    this.baseline();
    const one = this.sheets.map(() => new Map()), ranges = new Map(), cols = this.sheets.map(() => []), wide = this.sheets.map(() => []);
    for (const n of this.nodes) for (const a of depsOf(n)) {
      if (a.r1 === a.r2 && a.c1 === a.c2) { const k = a.r1 * 16385 + a.c1, l = one[a.s].get(k); if (!l) one[a.s].set(k, [n]); else if (l[l.length - 1] !== n) l.push(n); continue; }
      const k = `${a.s},${a.r1},${a.c1},${a.r2},${a.c2}`; let g = ranges.get(k);
      if (!g) {
        ranges.set(k, (g = { r1: a.r1, r2: a.r2, c1: a.c1, c2: a.c2, users: [] }));
        if (a.c2 - a.c1 < 16) for (let c = a.c1; c <= a.c2; c++) (cols[a.s][c] ??= []).push(g); else wide[a.s].push(g);
      }
      if (g.users[g.users.length - 1] !== n) g.users.push(n);
    }
    this.graph = { one, cols: cols.map((l) => l.map((g) => new Intervals(g))), wide: wide.map((g) => (g.length ? new Intervals(g) : null)) };
    return this.graph;
  }
  /** Calls fn for each formula reading a cell. With `seen` (a Map) a range is reported once for the whole walk, not once per cell. */
  readers(s, r, c, fn, seen = null) {
    const g = this.graph, l = g.one[s].get(r * 16385 + c);
    if (l) for (const n of l) fn(n);
    const near = g.cols[s][c], wide = g.wide[s];
    if (near) this.covering(near, r, c, fn, seen);
    if (wide) this.covering(wide, r, c, fn, seen);
  }
  covering(t, r, c, fn, seen) {
    let max = t.max;
    if (seen) { max = seen.get(t); if (!max) { if (t.max[1] < r) return; seen.set(t, (max = t.max.slice())); } }
    if (max[1] >= r) t.find(r, c, max, !!seen, (it) => { for (const n of it.users) fn(n); });
  }
  nodeAt(id) { const { s, r, c } = this.locate(id); return this.N[s][c]?.[r]; }

  /** Populated cells (constants and formulas) that a formula reads. Empty for cells without a formula. */
  precedents(id) {
    this.baseline();
    const n = this.nodeAt(id), out = new Set(); if (!n) return out;
    for (const a of depsOf(n)) for (let c = a.c1; c <= a.c2 && c < this.V[a.s].length; c++) {
      const col = this.V[a.s][c], f = this.N[a.s][c]; if (col === undefined) continue;
      const pre = `${this.sheets[a.s].name}!${colName(c)}`;
      for (let r = a.r1, end = Math.min(a.r2, col.length - 1); r <= end; r++) if ((col[r] !== null && col[r] !== undefined) || f?.[r]) out.add(pre + r);
    }
    return out;
  }
  /** Formula cells that read this cell directly. */
  dependents(id) {
    this.buildGraph();
    const { s, r, c } = this.locate(id), out = new Set();
    this.readers(s, r, c, (n) => cellsOf(n, (p, q) => out.add(this.id(n.s, p, q))));
    return out;
  }
  /** Every formula cell reached from this one. */
  dependentsDeep(id) {
    this.buildGraph();
    const seen = new Map(), done = new Set(), out = new Set(), todo = [this.locate(id)];
    while (todo.length) {
      const { s, r, c } = todo.pop();
      this.readers(s, r, c, (n) => { if (done.has(n)) return; done.add(n); cellsOf(n, (p, q) => { out.add(this.id(n.s, p, q)); todo.push({ s: n.s, r: p, c: q }); }); }, seen);
    }
    return out;
  }

  // -------------------------------------------------------------- what if
  /**
   * New values of every cell that changes when these cells are edited. The baseline is never modified.
   * The returned Map also carries `.untrusted`: Map<CellId, reason> for recalculated cells whose new value should not be relied on.
   */
  whatIf(edits) {
    this.buildGraph();
    const specs = new Map();
    for (const e of edits) {
      const { s, r, c } = this.locate(e.cell), old = this.N[s][c]?.[r], anchor = old && old.r === r && old.c === c ? old : null;
      const isF = e.f !== undefined && e.f !== null; let node = null;
      if (isF) { node = this.compile(s, r, c, e.f, anchor?.arr ? `${a1(anchor.arr.r1, anchor.arr.c1)}:${a1(anchor.arr.r2, anchor.arr.c2)}` : undefined); node.fresh = true; }
      specs.set(`${s},${r},${c}`, { s, r, c, node, value: isF ? null : normal(e.v) });
    }
    for (let pass = 1; ; pass++) {
      const { out, moved } = this.overlay(specs);
      if (!moved.length) return out;
      if (pass >= MAX_DYNAMIC_PASSES) { for (const { node } of moved) out.untrusted.set(this.id(node.s, node.r, node.c), 'its OFFSET/INDIRECT target never settled'); return out; }
      for (const { node, dyn } of moved) specs.set(`${node.s},${node.r},${node.c}`, { s: node.s, r: node.r, c: node.c, node: { ...node, dynDeps: dyn, tried: true }, value: null });
    }
  }

  overlay(specs) {
    const B = this.base, V = B.V.slice(), N = B.N.slice(), T = B.T.slice(), x = this.context(V, N, B);
    // Copy on write, one column at a time: unedited columns are shared with the baseline.
    const own = (now, was, s, c, make) => { if (now[s] === was[s]) now[s] = was[s].slice(); if (now[s][c] === was[s][c]) now[s][c] = make(was[s][c]); return now[s][c]; };
    const colV = (s, c) => own(V, B.V, s, c, (o) => (o ? o.slice() : [])), colN = (s, c) => own(N, B.N, s, c, (o) => (o ? o.slice() : []));
    const colT = (s, c) => own(T, B.T, s, c, (o) => (o ? o.copy() : new Bits(64)));
    const dead = new Set(), fresh = [], fixed = [], sccs = new Set(), ranks = new Map(), rankOf = (n) => ranks.get(n) ?? n.rank;
    const out = new Map(); out.untrusted = new Map();

    for (const e of specs.values()) {
      const old = N[e.s][e.c]?.[e.r];
      if (old && old.r === e.r && old.c === e.c) {
        dead.add(old); if (old.scc) sccs.add(old.scc);
        if (e.node) e.node.rank = old.rank;
        if (old.arr) cellsOf(old, (r, c) => { if (N[old.s][c]?.[r] === old) { colN(old.s, c)[r] = undefined; if (!e.node && !specs.has(`${old.s},${r},${c}`)) fixed.push({ s: old.s, r, c, value: null }); } });
      }
      if (e.node) { cellsOf(e.node, (r, c) => { if ((r === e.r && c === e.c) || !specs.has(`${e.s},${r},${c}`)) colN(e.s, c)[r] = e.node; }); fresh.push(e.node); } else { if (N[e.s][e.c]?.[e.r]) colN(e.s, e.c)[e.r] = undefined; fixed.push(e); }
      if (e.r > x.maxRow) x.maxRow = e.r; if (e.c > x.maxCol) x.maxCol = e.c;
    }
    /** Formulas reading a cell in the edited graph. */
    const readers = (s, r, c, fn, seen) => {
      this.readers(s, r, c, (n) => { if (!dead.has(n)) fn(n); }, seen);
      for (const n of fresh) for (const a of depsOf(n)) if (a.s === s && r >= a.r1 && r <= a.r2 && c >= a.c1 && c <= a.c2) { fn(n); break; }
    };

    // Edits may read cells that used to be calculated later. Reorder just the stretch that this affects.
    let bound = -Infinity; const seeds = new Set(), circ = new Set(), healed = new Set();
    for (const n of fresh) {
      let hi = -Infinity; const me = rankOf(n);
      for (const a of depsOf(n)) for (let c = a.c1; c <= a.c2 && c < N[a.s].length; c++) {
        const col = N[a.s][c]; if (col === undefined) continue;
        for (let r = a.r1, end = Math.min(a.r2, col.length - 1); r <= end; r++) { const p = col[r]; if (p !== undefined && p.rank > hi) hi = p.rank; }
      }
      if (hi >= me) { seeds.add(n); if (hi > bound) bound = hi; }
    }
    for (const g of sccs) for (const n of g) { if (!dead.has(n)) seeds.add(n); if (n.rank > bound) bound = n.rank; }
    if (seeds.size) {
      const region = new Set(seeds), todo = [...seeds], seen = new Map();
      while (todo.length) { const n = todo.pop(); cellsOf(n, (r, c) => { if (N[n.s][c]?.[r] === n) readers(n.s, r, c, (m) => { if (!region.has(m) && m.rank <= bound) { region.add(m); todo.push(m); } }, seen); }); }
      const pending = N.map(() => []), list = [...region].sort((a, b) => a.rank - b.rank); let i = 0;
      for (const n of list) cellsOf(n, (r, c) => { if (N[n.s][c]?.[r] === n) (pending[n.s][c] ??= new Bits(N[n.s][c].length)).set(r); });
      components(list, N, pending, (group, cyclic) => { for (const n of group) { ranks.set(n, bound + ++i / (list.length + 1)); if (cyclic) { if (!n.circ) circ.add(n); } else if (n.circ) healed.add(n); } });
    }

    const heap = new Heap(), queued = new Set(), seen = new Map(), changedV = [], moved = [], stale = [];
    const queue = (n) => { if (!queued.has(n)) { queued.add(n); heap.push(rankOf(n), n); } };
    const spread = (s, r, c) => readers(s, r, c, queue, seen);
    const taint = (s, r, c, why) => { // returns whether the cell's standing changed
      const had = !!T[s][c]?.has(r); if (why) out.untrusted.set(this.id(s, r, c), why);
      if (had === !!why) return false;
      if (why) colT(s, c).set(r); else colT(s, c).clear(r); return true;
    };
    for (const { s, r, c, value } of fixed) {
      const was = cellValue(x, s, r, c), diff = !(was === value || (typeof was === typeof value && sameValue(was, value)));
      if (diff) { colV(s, c)[r] = value; out.set(this.id(s, r, c), value); changedV.push({ s, r, c }); }
      if (taint(s, r, c, null) || diff) spread(s, r, c);
    }
    // SUBTOTAL skips cells that hold a SUBTOTAL, so its readers care about that even when the value stays the same.
    for (const e of specs.values()) if ((e.node?.sub ?? false) !== (B.N[e.s][e.c]?.[e.r]?.sub ?? false)) spread(e.s, e.r, e.c);
    fresh.forEach(queue); circ.forEach(queue); healed.forEach(queue);
    while (heap.size) {
      const n = heap.pop(); let v, why = null;
      x.dyn = null;
      if (circ.has(n)) { v = CIRC; why = 'circular reference'; }
      else if ((n.circ && !healed.has(n)) || (n.why && !n.fresh)) { // value unknown: it stays as saved, and stays untrusted
        cellsOf(n, (r, c) => { const id = this.id(n.s, r, c); out.untrusted.set(id, B.result.untrusted.get(id) ?? n.why ?? 'circular reference'); stale.push([n.s, r, c, id]); });
        continue;
      } else if (n.why && !n.volatile) { v = UNSUPPORTED; why = n.why; }
      else {
        v = this.run(x, n);
        why = n.why ?? x.flag ?? (n.circ ? 'it was part of a circular reference' : n.own);
        if (n.dyn && !sameRefs(x.dyn, n.dynDeps)) moved.push({ node: n, dyn: x.dyn });
      }
      if (n.arr && !(v instanceof Arr)) v = new Arr(1, 1, [v]);
      if (!why) { const from = this.taintedDep(T, n) ?? (n.dyn && x.dyn ? this.taintedDep(T, { deps: x.dyn }) : null); if (from) { const q = B.roots.get(from), now = out.untrusted.get(from); why = now?.startsWith('depends on ') ? now : now ? `depends on ${from}: ${now}` : `depends on ${q?.id ?? from}: ${q?.why ?? 'not reliable'}`; } }
      this.outputs(n, v, (r, c, t) => {
        if (N[n.s][c]?.[r] !== n) return;
        const diff = !sameValue(t, cellValue(x, n.s, r, c));
        if (diff) { colV(n.s, c)[r] = t; out.set(this.id(n.s, r, c), t); changedV.push({ s: n.s, r, c }); }
        if (taint(n.s, r, c, why) || diff) spread(n.s, r, c);
      });
    }
    // Whatever reads a value we could not refresh is in doubt too, even where nothing else about it changed.
    for (const past = new Set(), ranges = new Map(); stale.length;) {
      const [s, r, c, from] = stale.pop();
      readers(s, r, c, (n) => { if (past.has(n)) return; past.add(n); cellsOf(n, (p, q) => { const id = this.id(n.s, p, q); if (!out.untrusted.has(id)) out.untrusted.set(id, `depends on ${from}: ${out.untrusted.get(from).replace(/^depends on .*?: /, '')}`); stale.push([n.s, p, q, from]); }); }, ranges);
    }
    // A moved OFFSET/INDIRECT target matters if something inside it changed too, or is calculated no earlier than its reader (perhaps a cycle).
    const later = (a, n) => { for (let c = a.c1; c <= a.c2 && c < N[a.s].length; c++) { const col = N[a.s][c]; if (col) for (let r = a.r1; r <= a.r2 && r < col.length; r++) if (col[r] && rankOf(col[r]) >= rankOf(n)) return true; } return false; };
    const redo = moved.filter(({ node, dyn }) => dyn?.some((a) => changedV.some((k) => k.s === a.s && k.r >= a.r1 && k.r <= a.r2 && k.c >= a.c1 && k.c <= a.c2) || later(a, node)));
    // A cycle that runs through where OFFSET/INDIRECT used to point may not be real: look again without assuming the old target.
    for (const n of circ) if (n.dynDeps && !n.tried) redo.push({ node: n, dyn: null });
    return { out, moved: redo };
  }
}

/** Whether a row passes one column's filter criteria, going by the saved values. When we cannot tell we say no: then the filter hid it. */
function meets(sheet, f, q, r, date1904) {
  const col = parseA1(f.ref.replace(/\$/g, '').split(':')[0]).c + q.col, cell = sheet.cells.get(a1(r, col)), v = normal(cell?.v), x = { d1904: !!date1904 };
  if (q.other) return false;
  if (q.values) {
    if (v === null || v === '') return q.blank;
    const seen = [toStr(v), formatText(v, cell.fmt ?? 'General', x)].filter((t) => typeof t === 'string').map((t) => t.trim().toLowerCase());
    return q.values.some((t) => seen.includes(t.trim().toLowerCase()));
  }
  const op = { equal: '=', notEqual: '<>', greaterThan: '>', greaterThanOrEqual: '>=', lessThan: '<', lessThanOrEqual: '<=' };
  const tests = (q.custom ?? []).map((k) => op[k.op] !== undefined && criterion(op[k.op] + k.val, x).test(v));
  return tests.length > 0 && (q.and ? tests.every(Boolean) : tests.some(Boolean));
}
const covers = (a, n) => a.s === n.s && n.r >= a.r1 && n.r <= a.r2 && n.c >= a.c1 && n.c <= a.c2;
const sameRefs = (a, b) => (a?.length ?? 0) === (b?.length ?? 0) && (a ?? []).every((p, i) => p.s === b[i].s && p.r1 === b[i].r1 && p.c1 === b[i].c1 && p.r2 === b[i].r2 && p.c2 === b[i].c2);
function readName(ref) {
  try {
    const ast = parse(ref); let relative = false;
    mapAst(ast, (n) => { if ((n.k === 'ref' && !(n.absR && n.absC)) || (n.k === 'range' && !(n.a.absR && n.a.absC && n.b.absR && n.b.absC))) relative = true; return n; });
    return { ast, relative };
  } catch { return { ast: null, relative: false }; }
}
function nowSerial(d1904) { const t = new Date(); return serial(t.getFullYear(), t.getMonth() + 1, t.getDate(), d1904) + (t.getHours() * 3600 + t.getMinutes() * 60 + t.getSeconds()) / 86400; }
export { parseNumber };
