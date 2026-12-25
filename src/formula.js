// Formula parsing and printing. No dependencies; runs in Node and in browsers.
// AST node kinds are documented in docs/CONTRACT.md.

export class FormulaSyntaxError extends Error {}

export function colName(c) {
  let s = '';
  while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = (c - 1 - m) / 26; }
  return s;
}
export function colNum(s) {
  let n = 0;
  for (const ch of s.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64;
  return n;
}
export const a1 = (r, c) => colName(c) + r;
export function parseA1(addr) {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(addr);
  return m ? { r: +m[2], c: colNum(m[1]) } : null;
}

const MAX_ROW = 1048576, MAX_COL = 16384;
const ERR = /^#(?:REF!|DIV\/0!|N\/A|NAME\?|NULL!|NUM!|VALUE!|SPILL!|CALC!|GETTING_DATA)/i;
const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_.\\(])/;
const COLS = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![A-Za-z0-9_.(])/;
const ROWS = /^(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![A-Za-z0-9_.(])/;
const NUM = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/;
const IDENT = /^[\p{L}_\\][\p{L}\p{M}\p{N}_.\\?]*/u;
const SHEET = /^(?:'((?:[^']|'')+)'|((?:\[[^\]]+\])?[\p{L}\p{M}\p{N}_.]+(?::[\p{L}\p{M}\p{N}_.]+)?))!/u;

/** Parse a formula (without the leading "=") to an AST. Throws FormulaSyntaxError. */
export function parse(src) {
  let i = 0;
  const s = src.startsWith('=') ? src.slice(1) : src;
  const fail = (m) => { throw new FormulaSyntaxError(`${m} at ${i} in "${s}"`); };
  const ws = () => { const j = i; while (i < s.length && /\s/.test(s[i])) i++; return i > j; };
  const rest = () => s.slice(i);

  const BIN = { '=': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '<>': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 };
  function peekOp() {
    const two = s.substr(i, 2);
    if (two === '<=' || two === '>=' || two === '<>') return two;
    return BIN[s[i]] ? s[i] : null;
  }
  function expr(min) {
    let l = unary();
    for (;;) {
      ws();
      const op = peekOp();
      if (!op || BIN[op] < min) return l;
      i += op.length;
      l = { k: 'bin', op, l, r: expr(BIN[op] + 1) };
    }
  }
  function unary() {
    ws();
    const ch = s[i];
    if (ch === '-' || ch === '+') { i++; return postfix({ k: 'un', op: ch, x: unary() }); }
    if (ch === '@') { i++; return unary(); }
    return postfix(rangeOps());
  }
  function postfix(x) {
    for (;;) {
      ws();
      if (s[i] === '%') { i++; x = { k: 'pct', x }; } else return x;
    }
  }
  function rangeOps() {
    let l = primary();
    for (;;) {
      const j = i, spaced = ws();
      if (s[i] === ':') { i++; ws(); l = { k: 'rangeop', op: ':', l, r: primary() }; continue; }
      if (s[i] === '#' && !ERR.test(rest())) { i++; l = { k: 'unsup', text: s.slice(0, i), why: 'spill reference' }; continue; }
      // Intersection: a space between two reference-like operands.
      if (spaced && isRef(l) && /^['$\p{L}_(\[]/u.test(s[i] || '')) { l = { k: 'rangeop', op: ' ', l, r: primary() }; continue; }
      i = j; return l;
    }
  }
  const isRef = (n) => ['ref', 'range', 'cols', 'rows', 'name', 'struct', 'rangeop'].includes(n.k);

  function primary() {
    ws();
    if (i >= s.length) fail('Unexpected end');
    const ch = s[i];
    if (ch === '(') {
      i++;
      const items = [expr(1)];
      ws();
      while (s[i] === ',') { i++; items.push(expr(1)); ws(); }
      if (s[i] !== ')') fail('Expected )');
      i++;
      return items.length > 1 ? { k: 'union', items } : { k: 'paren', x: items[0] };
    }
    if (ch === '"') {
      let v = ''; i++;
      for (;;) {
        if (i >= s.length) fail('Unterminated string');
        if (s[i] === '"') { if (s[i + 1] === '"') { v += '"'; i += 2; continue; } i++; break; }
        v += s[i++];
      }
      return { k: 'str', v };
    }
    if (ch === '{') return arrayConst();
    if (ch === '#') { const m = ERR.exec(rest()); if (!m) fail('Bad error literal'); i += m[0].length; return { k: 'err', v: m[0].toUpperCase() }; }

    const sm = SHEET.exec(rest());
    if (sm) {
      i += sm[0].length;
      const raw = sm[1] !== undefined ? sm[1].replace(/''/g, "'") : sm[2];
      if (/\[[^\]]+\]/.test(raw)) { const t = tail(); return { k: 'ext', text: sm[0] + t }; }
      if (raw.includes(':')) { const t = tail(); return { k: 'unsup', text: sm[0] + t, why: '3D reference' }; }
      const e = ERR.exec(rest());
      if (e) { i += e[0].length; return { k: 'err', v: '#REF!', sheet: raw }; }
      const n = refAt(raw);
      if (n) return n;
      const id = IDENT.exec(rest());
      if (id) { i += id[0].length; return { k: 'name', v: id[0], sheet: raw }; }
      fail('Bad sheet reference');
    }
    const n = refAt(null);
    if (n) return n;
    const num = NUM.exec(rest());
    if (num) { i += num[0].length; return { k: 'num', v: Number(num[0]) }; }
    if (ch === '[') { return { k: 'struct', text: brackets() }; }
    const id = IDENT.exec(rest());
    if (!id) fail(`Unexpected "${ch}"`);
    i += id[0].length;
    if (s[i] === '(') return call(id[0]);
    if (s[i] === '[') return { k: 'struct', text: id[0] + brackets() };
    const up = id[0].toUpperCase();
    if (up === 'TRUE' || up === 'FALSE') return { k: 'bool', v: up === 'TRUE' };
    return { k: 'name', v: id[0], sheet: null };
  }
  function tail() { const m = /^(?:\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|#REF!|[\p{L}_\\][\p{L}\p{M}\p{N}_.\\]*)/u.exec(rest()); if (!m) fail('Bad reference'); i += m[0].length; return m[0]; }
  function brackets() {
    const j = i; let d = 0;
    do { if (s[i] === "'") i++; else if (s[i] === '[') d++; else if (s[i] === ']') d--; i++; } while (d > 0 && i < s.length);
    if (d) fail('Unbalanced [');
    return s.slice(j, i);
  }
  function call(name) {
    i++;
    const args = [];
    const fn = name.toUpperCase().replace(/^(?:_XLFN\.|_XLWS\.|_XLUDF\.)+/, '');
    ws();
    if (s[i] === ')') { i++; return { k: 'call', fn, args }; }
    for (;;) {
      ws();
      if (s[i] === ',' || s[i] === ')') args.push(null); else args.push(expr(1));
      ws();
      if (s[i] === ',') { i++; continue; }
      if (s[i] === ')') { i++; return { k: 'call', fn, args }; }
      fail('Expected , or )');
    }
  }
  function refAt(sheet) {
    let m = COLS.exec(rest());
    if (m && colNum(m[2]) <= MAX_COL && colNum(m[4]) <= MAX_COL) {
      i += m[0].length;
      let a = { c: colNum(m[2]), abs: !!m[1] }, b = { c: colNum(m[4]), abs: !!m[3] };
      if (a.c > b.c) [a, b] = [b, a];
      return { k: 'cols', sheet, c1: a.c, c2: b.c, abs1: a.abs, abs2: b.abs };
    }
    m = ROWS.exec(rest());
    if (m) {
      i += m[0].length;
      let a = { r: +m[2], abs: !!m[1] }, b = { r: +m[4], abs: !!m[3] };
      if (a.r > b.r) [a, b] = [b, a];
      return { k: 'rows', sheet, r1: a.r, r2: b.r, abs1: a.abs, abs2: b.abs };
    }
    const a = cellAt(sheet);
    if (!a) return null;
    const j = i;
    if (s[i] === ':') {
      i++;
      const sm = SHEET.exec(rest());
      if (sm && (sm[1] ?? sm[2]) === sheet) i += sm[0].length;
      const b = cellAt(sheet);
      if (b) return normRange(sheet, a, b);
      i = j;
    }
    return a;
  }
  function cellAt(sheet) {
    const m = CELL.exec(rest());
    if (!m) return null;
    const c = colNum(m[2]), r = +m[4];
    if (c > MAX_COL || r > MAX_ROW || r < 1) return null;
    i += m[0].length;
    return { k: 'ref', sheet, r, c, absR: !!m[3], absC: !!m[1] };
  }
  function arrayConst() {
    i++;
    const rows = [[]];
    for (;;) {
      ws();
      let neg = false;
      if (s[i] === '-' || s[i] === '+') { neg = s[i] === '-'; i++; }
      const p = primary();
      if (!['num', 'str', 'bool', 'err'].includes(p.k)) fail('Bad array constant');
      rows[rows.length - 1].push(neg ? { k: 'num', v: -p.v } : p);
      ws();
      if (s[i] === ',') { i++; continue; }
      if (s[i] === ';') { i++; rows.push([]); continue; }
      if (s[i] === '}') { i++; return { k: 'arr', rows }; }
      fail('Bad array constant');
    }
  }
  const ast = expr(1);
  ws();
  if (i < s.length) fail(`Unexpected "${s[i]}"`);
  return ast;
}

function normRange(sheet, a, b) {
  const lo = (x, y, f, g) => (x[f] <= y[f] ? { v: x[f], abs: x[g] } : { v: y[f], abs: y[g] });
  const hi = (x, y, f, g) => (x[f] <= y[f] ? { v: y[f], abs: y[g] } : { v: x[f], abs: x[g] });
  const r1 = lo(a, b, 'r', 'absR'), r2 = hi(a, b, 'r', 'absR'), c1 = lo(a, b, 'c', 'absC'), c2 = hi(a, b, 'c', 'absC');
  return {
    k: 'range', sheet,
    a: { k: 'ref', sheet, r: r1.v, c: c1.v, absR: r1.abs, absC: c1.abs },
    b: { k: 'ref', sheet, r: r2.v, c: c2.v, absR: r2.abs, absC: c2.abs },
  };
}

/**
 * Take a table reference apart: Sales[Qty], Sales[[#Totals],[Qty]:[Rate]], [@Qty], [Qty]...
 * Returns { table: string | null, parts: ('all'|'data'|'headers'|'totals'|'this row')[], from: string | null, to: string | null }, or null.
 */
export function parseStruct(text) {
  const open = text.indexOf('['), table = text.slice(0, open).trim() || null, s = text.slice(open).trim();
  let i = 1;
  const out = { table, parts: [], from: null, to: null };
  const ws = () => { while (/\s/.test(s[i] ?? '')) i++; };
  /** Raw text up to an unescaped "]" (and past it); an apostrophe escapes the next character. */
  const chunk = () => { let v = ''; const special = s[i] === '#'; while (i < s.length && s[i] !== ']') { if (s[i] === '[') return null; if (s[i] === "'") i++; v += s[i++] ?? ''; } if (s[i++] !== ']') return null; return { v, special }; };
  const part = (v) => { const k = v.trim().slice(1).toLowerCase(); return ['all', 'data', 'headers', 'totals', 'this row'].includes(k) ? !!out.parts.push(k) : false; };
  /** [Col] or [Col]:[Col] */
  const columns = () => {
    if (s[i] !== '[' || out.from !== null) return false; i++;
    const a = chunk(); if (!a) return false;
    if (a.special) return part(a.v);
    out.from = out.to = a.v; ws();
    if (s[i] === ':') { i++; ws(); if (s[i++] !== '[') return false; const b = chunk(); if (!b || b.special) return false; out.to = b.v; }
    return true;
  };
  const done = () => { ws(); return i === s.length ? out : null; };
  if (open < 0 || s[0] !== '[') return null;
  ws();
  if (s[i] === '@') {
    i++; out.parts.push('this row'); ws();
    if (s[i] === '[') { if (!columns()) return null; ws(); return s[i++] === ']' ? done() : null; }
    const c = chunk(); if (!c || c.special) return null;
    if (c.v.trim()) out.from = out.to = c.v.trim();
    return done();
  }
  if (s[i] !== '[') {
    const c = chunk(); if (!c) return null;
    if (c.special) return part(c.v) ? done() : null;
    if (c.v) out.from = out.to = c.v;
    return done();
  }
  for (;;) {
    if (!columns()) return null; ws();
    if (s[i] === ',') { i++; ws(); continue; }
    return s[i++] === ']' ? done() : null;
  }
}

const quoteSheet = (n) => (/^[\p{L}_][\p{L}\p{M}\p{N}_]*$/u.test(n) && !/^[A-Za-z]{1,3}\d+$/.test(n) && !/^r\d*c\d*$/i.test(n) ? n : `'${n.replace(/'/g, "''")}'`);
const pre = (n) => (n.sheet ? quoteSheet(n.sheet) + '!' : '');
const PREC = { '=': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '<>': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5 };

function printer(cell, colsOf, rowsOf) {
  const p = (n) => {
    if (n === null) return '';
    switch (n.k) {
      case 'num': return String(n.v);
      case 'str': return `"${n.v.replace(/"/g, '""')}"`;
      case 'bool': return n.v ? 'TRUE' : 'FALSE';
      case 'err': return n.v;
      case 'ref': return pre(n) + cell(n);
      case 'range': return `${pre(n)}${cell(n.a)}:${cell(n.b)}`;
      case 'cols': return pre(n) + colsOf(n);
      case 'rows': return pre(n) + rowsOf(n);
      case 'name': return pre(n) + n.v;
      case 'struct': case 'ext': case 'unsup': return n.text;
      case 'call': return `${n.fn}(${n.args.map(p).join(',')})`;
      case 'bin': {
        const l = n.l.k === 'bin' && PREC[n.l.op] < PREC[n.op] ? `(${p(n.l)})` : p(n.l);
        const r = n.r.k === 'bin' && PREC[n.r.op] <= PREC[n.op] ? `(${p(n.r)})` : p(n.r);
        return l + n.op + r;
      }
      case 'un': return n.op + p(n.x);
      case 'pct': return p(n.x) + '%';
      case 'paren': return `(${p(n.x)})`;
      case 'union': return `(${n.items.map(p).join(',')})`;
      case 'rangeop': return p(n.l) + n.op + p(n.r);
      case 'arr': return `{${n.rows.map((r) => r.map(p).join(',')).join(';')}}`;
    }
    throw new Error(`Unknown node ${n.k}`);
  };
  return p;
}

/** Print an AST as an A1-style formula, without the leading "=". */
export const print = printer(
  (n) => `${n.absC ? '$' : ''}${colName(n.c)}${n.absR ? '$' : ''}${n.r}`,
  (n) => `${n.abs1 ? '$' : ''}${colName(n.c1)}:${n.abs2 ? '$' : ''}${colName(n.c2)}`,
  (n) => `${n.abs1 ? '$' : ''}${n.r1}:${n.abs2 ? '$' : ''}${n.r2}`,
);

/** Print relative to the cell (r, c). Two cells hold "the same formula copied" iff these strings match. */
export function toR1C1(ast, r, c) {
  const part = (L, v, abs, base) => (abs ? `${L}${v}` : v === base ? L : `${L}[${v - base}]`);
  return printer(
    (n) => part('R', n.r, n.absR, r) + part('C', n.c, n.absC, c),
    (n) => `${part('C', n.c1, n.abs1, c)}:${part('C', n.c2, n.abs2, c)}`,
    (n) => `${part('R', n.r1, n.abs1, r)}:${part('R', n.r2, n.abs2, r)}`,
  )(ast);
}

/** Copy of the AST with fn applied to every node, children first. fn returns a node. */
export function mapAst(n, fn) {
  if (n === null) return null;
  const m = (x) => mapAst(x, fn);
  let o = n;
  switch (n.k) {
    case 'range': o = { ...n, a: { ...n.a }, b: { ...n.b } }; break;
    case 'call': o = { ...n, args: n.args.map(m) }; break;
    case 'bin': case 'rangeop': o = { ...n, l: m(n.l), r: m(n.r) }; break;
    case 'un': case 'pct': case 'paren': o = { ...n, x: m(n.x) }; break;
    case 'union': o = { ...n, items: n.items.map(m) }; break;
    default: o = { ...n };
  }
  return fn(o);
}

/** What Excel does on copy/paste by (dr, dc): relative references move, absolute ones stay. */
export function translate(ast, dr, dc) {
  let bad = false;
  const mv = (n) => {
    const r = n.absR ? n.r : n.r + dr, c = n.absC ? n.c : n.c + dc;
    if (r < 1 || c < 1 || r > MAX_ROW || c > MAX_COL) bad = true;
    return { ...n, r, c };
  };
  const out = mapAst(ast, (n) => {
    if (n.k === 'ref') return mv(n);
    if (n.k === 'range') return normRange(n.sheet, mv(n.a), mv(n.b));
    if (n.k === 'cols') return { ...n, c1: n.abs1 ? n.c1 : n.c1 + dc, c2: n.abs2 ? n.c2 : n.c2 + dc };
    if (n.k === 'rows') return { ...n, r1: n.abs1 ? n.r1 : n.r1 + dr, r2: n.abs2 ? n.r2 : n.r2 + dr };
    return n;
  });
  return bad ? { k: 'err', v: '#REF!' } : out;
}

/** Depth-first visit of every node. fn(node, parent). */
export function walk(n, fn, parent = null) {
  if (n === null) return;
  fn(n, parent);
  if (n.k === 'call') n.args.forEach((x) => walk(x, fn, n));
  else if (n.k === 'bin' || n.k === 'rangeop') { walk(n.l, fn, n); walk(n.r, fn, n); }
  else if (n.k === 'un' || n.k === 'pct' || n.k === 'paren') walk(n.x, fn, n);
  else if (n.k === 'union') n.items.forEach((x) => walk(x, fn, n));
}

/** Every rectangular reference: [{sheet, r1, c1, r2, c2, node, parent}]. Whole columns/rows run to the grid edge. */
export function refs(ast) {
  const out = [];
  walk(ast, (n, parent) => {
    const add = (r1, c1, r2, c2) => out.push({ sheet: n.sheet ?? null, r1, c1, r2, c2, node: n, parent });
    if (n.k === 'ref') add(n.r, n.c, n.r, n.c);
    else if (n.k === 'range') add(n.a.r, n.a.c, n.b.r, n.b.c);
    else if (n.k === 'cols') add(1, n.c1, MAX_ROW, n.c2);
    else if (n.k === 'rows') add(n.r1, 1, n.r2, MAX_COL);
  });
  return out;
}
