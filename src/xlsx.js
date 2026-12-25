// Reading and surgically editing .xlsx files. Only dependency: fflate. Runs in Node and in browsers.
// Types are documented in docs/CONTRACT.md.
import { unzipSync, zipSync, deflateSync, strFromU8, strToU8 } from './vendor/fflate.js';
import { parse, print, translate, walk, a1, parseA1, colName, colNum, FormulaSyntaxError } from './formula.js';

/** A problem with the file or the edit that can be shown to a person as is. */
export class WorkbookError extends Error { name = 'WorkbookError'; }

const MAX_UNZIPPED = 300 * 1024 * 1024;
const MAX_ROW = 1048576, MAX_COL = 16384;

// ---------------------------------------------------------------- zip package

const startsWith = (b, sig) => sig.every((x, i) => b[i] === x);
const find = (b, text, limit = b.length) => {
  const w = [...text].map((c) => c.charCodeAt(0));
  outer: for (let i = 0, end = Math.min(b.length, limit) - w.length; i <= end; i++) {
    for (let j = 0; j < w.length; j++) if (b[i + j] !== w[j]) continue outer;
    return i;
  }
  return -1;
};
const utf16 = (s) => [...s].join('\0');

function rejectNonZip(b) {
  if (!b.length) throw new WorkbookError('This file is empty.');
  if (startsWith(b, [0xd0, 0xcf, 0x11, 0xe0])) {
    if (find(b, utf16('EncryptedPackage')) >= 0 || find(b, utf16('EncryptionInfo')) >= 0)
      throw new WorkbookError('This workbook is password-protected (encrypted). Open it in Excel, remove the password under File > Info > Protect Workbook, save it and try again.');
    if (find(b, utf16('Workbook')) >= 0 || find(b, utf16('Book')) >= 0)
      throw new WorkbookError('This is an old Excel 97-2003 workbook (.xls). Open it in Excel or LibreOffice, save it as .xlsx and try again.');
    throw new WorkbookError('This is an old-style Office file (.xls, .doc or similar) or an encrypted one, not an .xlsx workbook. Save it as an unprotected .xlsx and try again.');
  }
  if (b[0] === 0x09 && [0x00, 0x02, 0x04, 0x08].includes(b[1]) && b[3] === 0)
    throw new WorkbookError('This is a very old Excel workbook (.xls). Open it in Excel or LibreOffice, save it as .xlsx and try again.');
  if (startsWith(b, [0x50, 0x4b])) return;
  if (startsWith(b, [0x25, 0x50, 0x44, 0x46])) throw new WorkbookError('This is a PDF, not an .xlsx workbook.');
  const wide = (b[0] === 0xff && b[1] === 0xfe) || (b[0] === 0xfe && b[1] === 0xff);
  const head = b.subarray(0, 4096);
  if (!wide && head.some((x) => x < 9 || (x > 13 && x < 32))) throw new WorkbookError('This is not an .xlsx workbook (the file type is not recognised).');
  const text = new TextDecoder(wide ? (b[0] === 0xff ? 'utf-16le' : 'utf-16be') : 'utf-8').decode(head).trimStart();
  if (/^<(\?xml|!doctype|html|table|meta)/i.test(text))
    throw new WorkbookError('This is a web page or XML file with a spreadsheet name, not a real .xlsx workbook. Open it in Excel, save it as .xlsx and try again.');
  throw new WorkbookError('This looks like a text file (.csv or similar), not an .xlsx workbook. Text files hold no formulas to check; open the original workbook instead.');
}

/** Lazy access to the parts of the package. Only the parts asked for are inflated. */
function openPackage(input) {
  // A plain view, because slice() on a Node Buffer shares memory instead of copying: patching would write into the caller's bytes.
  const bytes = ArrayBuffer.isView(input) ? new Uint8Array(input.buffer, input.byteOffset, input.byteLength) : new Uint8Array(input);
  rejectNonZip(bytes);
  const entries = new Map(); // lower-case name -> { name, size }: part names are case-insensitive
  try {
    unzipSync(bytes, { filter: (f) => { entries.set(f.name.replace(/\\/g, '/').toLowerCase(), { name: f.name, size: f.originalSize }); return false; } });
  } catch { throw new WorkbookError('This file is damaged or incomplete: it starts like an .xlsx but cannot be unzipped. Try downloading or saving it again.'); }
  let used = 0;
  const has = (path) => entries.has(path.toLowerCase());
  const part = (path) => {
    const e = entries.get(path.toLowerCase());
    if (!e) return null;
    used += e.size;
    if (used > MAX_UNZIPPED) throw new WorkbookError(`This workbook expands to more than ${MAX_UNZIPPED / 1048576} MB, so it was not opened (it is too large, or a zip bomb).`);
    let raw;
    try { raw = unzipSync(bytes, { filter: (f) => f.name === e.name })[e.name]; } catch { /* reported below */ }
    if (!raw) throw new WorkbookError(`This workbook is damaged: "${e.name}" cannot be unzipped.`);
    return decodeXml(raw);
  };
  if (has('content.xml') && has('mimetype'))
    throw new WorkbookError('This is an OpenDocument file (.ods), not an .xlsx workbook. Open it in LibreOffice or Excel, save it as .xlsx and try again.');
  return { bytes, entries, has, part, realName: (path) => entries.get(path.toLowerCase())?.name };
}

function decodeXml(raw) {
  let enc = 'utf-8';
  if (raw[0] === 0xff && raw[1] === 0xfe) enc = 'utf-16le';
  else if (raw[0] === 0xfe && raw[1] === 0xff) enc = 'utf-16be';
  else {
    const m = /^[^>]*?encoding\s*=\s*["']([\w.:-]+)["']/.exec(strFromU8(raw.subarray(0, 200), true));
    if (m && !/^utf-?(8|16)/i.test(m[1])) enc = m[1];
  }
  try { return new TextDecoder(enc).decode(raw); } catch { return new TextDecoder().decode(raw); }
}

// ---------------------------------------------------------------- XML scanner

const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const unescapeXml = (s) => {
  if (s.includes('\r')) s = s.replace(/\r\n?/g, '\n');
  if (!s.includes('&')) return s;
  return s.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(\w+));/gi, (all, hex, dec, name) => {
    if (name) return ENT[name] ?? all;
    const n = hex ? parseInt(hex, 16) : +dec;
    return n <= 0x10ffff ? String.fromCodePoint(n) : all;
  });
};
/** Excel writes characters XML cannot carry as _xHHHH_. */
const unescapeX = (s) => (s.includes('_x') ? s.replace(/_x([0-9a-f]{4})_/gi, (_, h) => String.fromCharCode(parseInt(h, 16))) : s);
const escapeXml = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\r/g, '&#13;');
const escapeX = (s) => s.replace(/_(?=x[0-9a-f]{4}_)/gi, '_x005F_').replace(/[\0-\x08\x0b-\x1f\ufffe\uffff]/g, (c) => `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`);
const escapeAttr = (s) => escapeXml(s).replace(/"/g, '&quot;');

function attrs(s) {
  const out = {};
  const re = /([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  for (let m; (m = re.exec(s));) out[m[1]] = unescapeXml(m[2] ?? m[3]);
  return out;
}
const byLocal = (o, local) => { for (const k in o) if (k === local || k.endsWith(':' + local)) return o[k]; return undefined; };
const isTrue = (v) => v === '1' || v === 'true' || v === 'on';

const OPEN = 1, CLOSE = 2, TEXT = 3;

/** Pull scanner. After next(): type, name (no prefix), raw (with prefix), attr (raw text), self, start, end. */
class Scanner {
  constructor(s) { this.s = s; this.i = 0; this.type = 0; this.name = ''; this.raw = ''; this.attr = ''; this.self = false; this.start = 0; this.end = 0; this.cdata = false; }
  next() {
    const s = this.s;
    for (;;) {
      const i = this.i;
      if (i >= s.length) return (this.type = 0);
      this.start = i;
      if (s.charCodeAt(i) !== 60) {
        let j = s.indexOf('<', i);
        if (j < 0) j = s.length;
        this.i = this.end = j; this.cdata = false;
        return (this.type = TEXT);
      }
      const c = s.charCodeAt(i + 1);
      if (c === 33) { // <!
        if (s.startsWith('<!--', i)) { this.i = this.until('-->', i + 4); continue; }
        if (s.startsWith('<![CDATA[', i)) { this.i = this.end = this.until(']]>', i + 9); this.cdata = true; return (this.type = TEXT); }
        this.i = this.until('>', i); continue;
      }
      if (c === 63) { this.i = this.until('?>', i); continue; }
      // Find the closing ">" outside attribute quotes.
      let j = i + 1, q = 0, sp = 0, colon = 0;
      for (;; j++) {
        const ch = s.charCodeAt(j);
        if (ch !== ch) throw new WorkbookError('This workbook is damaged: a part of it ends in the middle.'); // NaN: past the end
        if (q) { if (ch === q) q = 0; } else if (ch === 62) break;
        else if (ch === 34 || ch === 39) q = ch;
        else if (!sp) { if (ch <= 32) sp = j; else if (ch === 58) colon = j; }
      }
      this.i = this.end = j + 1;
      if (c === 47) {
        this.raw = s.slice(i + 2, sp || j); this.name = colon ? s.slice(colon + 1, sp || j) : this.raw;
        return (this.type = CLOSE);
      }
      this.self = s.charCodeAt(j - 1) === 47;
      const e = this.self ? j - 1 : j;
      this.raw = s.slice(i + 1, sp || e); this.name = colon ? s.slice(colon + 1, sp || e) : this.raw;
      this.attr = sp ? s.slice(sp, e) : '';
      return (this.type = OPEN);
    }
  }
  until(mark, from) {
    const j = this.s.indexOf(mark, from);
    if (j < 0) throw new WorkbookError('This workbook is damaged: a part of it ends in the middle.');
    return j + mark.length;
  }
  need() { if (!this.next()) throw new WorkbookError('This workbook is damaged: a part of it ends in the middle.'); return this.type; }
  /** Text of the element just opened; nested tags are ignored. */
  text() {
    if (this.self) return '';
    let out = '', depth = 1;
    for (;;) {
      const t = this.need();
      if (t === TEXT) out += this.cdata ? this.s.slice(this.start + 9, this.end - 3) : unescapeXml(this.s.slice(this.start, this.end));
      else if (t === CLOSE) { if (--depth === 0) return out; } else if (!this.self) depth++;
    }
  }
  /** Skip to the end of the element just opened. */
  skip() {
    if (this.self) return;
    for (let depth = 1; depth;) { const t = this.need(); if (t === CLOSE) depth--; else if (t === OPEN && !this.self) depth++; }
  }
  /** Text of a string item (<si>, <is>): plain or rich runs, without phonetic hints. */
  rich() {
    if (this.self) return '';
    let out = '';
    for (let depth = 1; depth;) {
      const t = this.need();
      if (t === CLOSE) depth--;
      else if (t === OPEN) {
        if (this.name === 't') out += this.text();
        else if (this.name === 'rPh') this.skip();
        else if (!this.self) depth++;
      }
    }
    return unescapeX(out);
  }
}

// ---------------------------------------------------------------- workbook structure

function resolve(base, target) {
  let t = target.replace(/\\/g, '/');
  try { t = decodeURIComponent(t); } catch { /* keep as written */ }
  const parts = t.startsWith('/') ? [] : base.split('/').slice(0, -1);
  for (const p of t.split('/')) { if (p === '..') parts.pop(); else if (p && p !== '.') parts.push(p); }
  return parts.join('/');
}
function readRels(pkg, path) {
  const cut = path.lastIndexOf('/') + 1;
  const xml = pkg.part(`${path.slice(0, cut)}_rels/${path.slice(cut)}.rels`);
  const out = [];
  if (!xml) return out;
  const x = new Scanner(xml);
  while (x.next()) {
    if (x.type !== OPEN || x.name !== 'Relationship') continue;
    const a = attrs(x.attr);
    if (a.Target && a.TargetMode !== 'External') out.push({ id: a.Id, type: (a.Type || '').split('/').pop(), path: resolve(path, a.Target) });
  }
  return out;
}

/** workbook.xml and the parts it points to. Sheet paths are resolved, chart sheets dropped. */
function readStructure(pkg) {
  const path = readRels(pkg, '').find((r) => r.type === 'officeDocument')?.path ?? 'xl/workbook.xml';
  if (/\.bin$/i.test(path)) throw new WorkbookError('This is a binary Excel workbook (.xlsb). Open it in Excel, save it as .xlsx and try again.');
  const xml = pkg.part(path);
  if (!xml) throw new WorkbookError('This is a zip file, but there is no Excel workbook inside it.');
  const rels = readRels(pkg, path);
  const byId = new Map(rels.map((r) => [r.id, r]));
  const sheets = [], names = [], warnings = [], position = new Map();
  let date1904 = false, listed = 0, root = '';
  const x = new Scanner(xml);
  while (x.next()) {
    if (x.type !== OPEN) continue;
    root ||= x.name;
    if (x.name === 'workbookPr') date1904 = isTrue(attrs(x.attr).date1904);
    else if (x.name === 'sheet') {
      const a = attrs(x.attr), i = listed++, name = unescapeX(a.name ?? `Sheet${i + 1}`);
      const rel = byId.get(Object.entries(a).find(([k]) => k.endsWith(':id'))?.[1]);
      if (rel?.type === 'chartsheet' || rel?.type === 'dialogsheet') continue;
      if (rel && rel.type !== 'worksheet') { warnings.push(`Sheet "${name}" was skipped: it is a ${rel.type}, not a normal worksheet.`); continue; }
      if (!rel || !pkg.has(rel.path)) { warnings.push(`Sheet "${name}" was skipped: its contents are missing from the file.`); continue; }
      position.set(i, sheets.length);
      sheets.push({ name, path: pkg.realName(rel.path), hidden: a.state === 'hidden' || a.state === 'veryHidden' });
    } else if (x.name === 'definedName') {
      const a = attrs(x.attr), ref = x.text().trim().replace(/^=/, '');
      if (a.name && !/^_xlnm\./i.test(a.name)) names.push({ name: a.name, ref, local: a.localSheetId });
    }
  }
  if (root !== 'workbook') throw new WorkbookError('This Office file is not an Excel workbook.');
  if (!sheets.length) throw new WorkbookError('This workbook has no worksheets that can be read.');
  return {
    path: pkg.realName(path), xml, sheets, date1904, warnings, rels,
    names: names.filter((n) => n.local === undefined || position.has(+n.local))
      .map((n) => ({ name: n.name, ref: n.ref, sheet: n.local === undefined ? null : position.get(+n.local) })),
  };
}

function readSharedStrings(xml) {
  const out = [];
  if (!xml) return out;
  const x = new Scanner(xml);
  while (x.next()) if (x.type === OPEN && x.name === 'si') out.push(x.rich());
  return out;
}

const BUILTIN = {
  1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 5: '"$"#,##0_);("$"#,##0)', 6: '"$"#,##0_);[Red]("$"#,##0)', 7: '"$"#,##0.00_);("$"#,##0.00)',
  8: '"$"#,##0.00_);[Red]("$"#,##0.00)', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??', 14: 'mm-dd-yy', 15: 'd-mmm-yy', 16: 'd-mmm',
  17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'm/d/yy h:mm', 37: '#,##0_);(#,##0)', 38: '#,##0_);[Red](#,##0)',
  39: '#,##0.00_);(#,##0.00)', 40: '#,##0.00_);[Red](#,##0.00)', 41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
  42: '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)', 43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
  44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)', 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mmss.0', 48: '##0.0E+0', 49: '@',
};
// Ids whose text depends on the East Asian locale of the machine: all dates, except 32-35 (times).
for (const i of [27, 28, 29, 30, 31, 36, 50, 51, 52, 53, 54, 55, 56, 57, 58]) BUILTIN[i] = 'yyyy-mm-dd';
for (const i of [32, 33, 34, 35]) BUILTIN[i] = 'h:mm:ss';

/** Number format string for each cellXfs index (null = General). */
function readFormats(xml) {
  const custom = {}, out = [];
  if (!xml) return out;
  const x = new Scanner(xml);
  let inXfs = false;
  while (x.next()) {
    if (x.type === CLOSE) { if (x.name === 'cellXfs') break; continue; }
    if (x.type !== OPEN) continue;
    if (x.name === 'dxfs') x.skip();
    else if (x.name === 'numFmt') { const a = attrs(x.attr); custom[a.numFmtId] = unescapeX(a.formatCode ?? ''); }
    else if (x.name === 'cellXfs') inXfs = !x.self;
    else if (x.name === 'xf' && inXfs) {
      const id = attrs(x.attr).numFmtId ?? '0', f = custom[id] ?? BUILTIN[id] ?? null;
      out.push(!f || /^general$/i.test(f) ? null : f);
    }
  }
  return out;
}

// ---------------------------------------------------------------- sheet XML

/** "B7" -> [7, 2], or null. */
function cellPos(ref) {
  let c = 0, r = 0, i = 0;
  for (; i < ref.length; i++) { const ch = ref.charCodeAt(i) & ~32; if (ch < 65 || ch > 90) break; c = c * 26 + ch - 64; }
  const digits = i;
  for (; i < ref.length; i++) { const ch = ref.charCodeAt(i); if (ch < 48 || ch > 57) return null; r = r * 10 + ch - 48; }
  return c && digits < ref.length && r && r <= MAX_ROW && c <= MAX_COL ? [r, c] : null;
}
function area(ref) {
  const [a, b] = (ref || '').replace(/\$/g, '').split(':').map(cellPos);
  if (!a || b === null) return null;
  const e = b ?? a;
  return { r1: Math.min(a[0], e[0]), c1: Math.min(a[1], e[1]), r2: Math.max(a[0], e[0]), c2: Math.max(a[1], e[1]) };
}
const inside = (z, r, c) => r >= z.r1 && r <= z.r2 && c >= z.c1 && c <= z.c2;

/**
 * One pass over a worksheet. on.cell(cell) for each <c>, on.row(row) after each <row>, on.data(info) after <sheetData>,
 * on.other(scanner) for elements outside <sheetData>. Offsets point into xml, which is what patching needs.
 */
function scanSheet(xml, on) {
  const x = new Scanner(xml);
  while (x.next()) {
    if (x.type !== OPEN) continue;
    if (x.name !== 'sheetData') { on.other?.(x); continue; }
    const data = { start: x.start, openEnd: x.end, self: x.self, raw: x.raw, closeStart: x.start, end: x.end };
    if (!x.self) {
      let r = 0;
      while (!(x.need() === CLOSE && x.name === 'sheetData')) {
        if (x.type !== OPEN) continue;
        if (x.name !== 'row') { x.skip(); continue; }
        const row = { start: x.start, openEnd: x.end, self: x.self, raw: x.raw, attr: x.attr, r: 0, closeStart: x.start, end: x.end };
        const given = +attrs(x.attr).r;
        r = row.r = given >= 1 && given <= MAX_ROW ? given : r + 1;
        if (!x.self) {
          let c = 0;
          while (!(x.need() === CLOSE && x.name === 'row')) {
            if (x.type !== OPEN) continue;
            if (x.name !== 'c') { x.skip(); continue; }
            const cell = scanCell(x, r, c + 1);
            c = cell.c;
            on.cell(cell, row);
          }
          row.closeStart = x.start; row.end = x.end;
        }
        on.row?.(row);
      }
      data.closeStart = x.start; data.end = x.end;
    }
    on.data?.(data);
  }
}

function scanCell(x, r, c) {
  const a = attrs(x.attr);
  const pos = a.r ? cellPos(a.r) : null;
  const cell = { r: pos ? pos[0] : r, c: pos ? pos[1] : c, start: x.start, end: x.end, raw: x.raw, attr: x.attr, a, v: null, is: null, f: null };
  if (x.self) return cell;
  while (!(x.need() === CLOSE && x.name === 'c')) {
    if (x.type !== OPEN) continue;
    if (x.name === 'v') cell.v = x.text();
    else if (x.name === 'f') {
      const f = { a: x.attr ? attrs(x.attr) : {}, start: x.start, end: 0, raw: x.raw, text: '' };
      f.text = x.text().replace(/^\s*=/, '');
      f.end = x.end; // x.text() leaves the scanner on </f>
      cell.f = f;
    } else if (x.name === 'is') cell.is = x.rich();
    else x.skip();
  }
  cell.end = x.end;
  return cell;
}

function cellValue(cell, strings, date1904) {
  const { v, is, a: { t } } = cell;
  if (t === 'inlineStr') return is ?? (v === null ? null : unescapeX(v));
  if (v === null) return is;
  if (t === 's') return v.trim() === '' ? null : strings[+v] ?? null;
  if (t === 'str') return unescapeX(v);
  const s = v.trim();
  if (s === '') return null;
  if (t === 'b') return s === '1' || s.toLowerCase() === 'true';
  if (t === 'e') return { error: s };
  if (t === 'd') return dateSerial(s, date1904) ?? s;
  const n = Number(s);
  return Number.isFinite(n) ? n : s;
}
function dateSerial(s, date1904) {
  const m = /^(?:(\d{4})-(\d\d)-(\d\d))?T?(?:(\d\d):(\d\d)(?::(\d\d(?:\.\d+)?))?)?Z?$/.exec(s);
  if (!m) return null;
  const time = ((+m[4] || 0) * 3600 + (+m[5] || 0) * 60 + (+m[6] || 0)) / 86400;
  if (!m[1]) return time;
  const day = Date.UTC(+m[1], +m[2] - 1, +m[3]) / 86400000 + 25569;
  // Excel's 1900 system counts a 29 Feb 1900 that never was.
  return time + (date1904 ? day - 1462 : day < 61 ? day - 1 : day);
}

// ---------------------------------------------------------------- shared formulas

/** list: cells with t="shared", in file order. Returns Map child -> master (null when the file has none for it). */
function linkShared(list) {
  const masters = new Map(), out = new Map();
  for (const cell of list) {
    const si = cell.f.a.si;
    if (!cell.f.text || (!cell.f.a.ref && masters.has(si))) continue; // a child that repeats its own text is not a master
    if (!masters.has(si)) masters.set(si, []);
    masters.get(si).push({ cell, area: area(cell.f.a.ref) });
  }
  for (const cell of list) {
    const all = masters.get(cell.f.a.si) ?? [];
    if (all.some((m) => m.cell === cell)) continue;
    // Some writers reuse an index: take the nearest earlier master whose range holds the cell.
    let best = null;
    for (const m of all) {
      const holds = m.area && inside(m.area, cell.r, cell.c);
      if (!best || (holds && (!best.holds || m.cell.start < cell.start))) best = { cell: m.cell, holds };
    }
    out.set(cell, best?.cell ?? null);
  }
  return out;
}

/** Returns a function (r, c) -> formula text for copies of `text` that sits in cell (r0, c0). */
function shifter(text, r0, c0) {
  let ast = null;
  try {
    ast = parse(text);
    // parse() keeps these as opaque text, so translate() could not move them.
    walk(ast, (n) => { if (n.k === 'ext' || n.k === 'unsup') ast = null; });
  } catch (e) { if (!(e instanceof FormulaSyntaxError)) throw e; }
  // print() drops the _xlfn. prefix that the file format needs; put back the ones the original has.
  const prefixed = new Map([...text.matchAll(/(?<![\p{L}\p{N}_.])(?:_xl(?:fn|ws|udf)\.)+([\p{L}\p{N}_.]+)(?=\()/giu)].map((m) => [m[1].toUpperCase(), m[0]]));
  return ast ? (r, c) => addPrefixes(print(translate(ast, r - r0, c - c0)), prefixed) : (r, c) => shiftText(text, r - r0, c - c0);
}

const TOKEN = /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[[^\]]*\]|(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![\p{L}\p{N}_.\\(!])|(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\p{L}\p{N}_.\\(!$])|(\$?)(\d{1,7}):(\$?)(\d{1,7})(?![\p{L}\p{N}_.\\(!])|[\p{L}\p{N}_.\\$]+/gu;
/** Move relative references without understanding the rest of the formula. */
function shiftText(text, dr, dc) {
  const row = (abs, n) => { const r = abs ? +n : +n + dr; return r >= 1 && r <= MAX_ROW ? abs + r : null; };
  const col = (abs, n) => { const c = abs ? colNum(n) : colNum(n) + dc; return c >= 1 && c <= MAX_COL ? abs + colName(c) : null; };
  const join = (x, sep, y) => (x === null || y === null ? '#REF!' : x + sep + y);
  return text.replace(TOKEN, (all, ca, c, ra, r, ca1, c1, ca2, c2, ra1, r1, ra2, r2) => {
    if (c) return colNum(c) > MAX_COL ? all : join(col(ca, c), '', row(ra, r));
    if (c1) return join(col(ca1, c1), ':', col(ca2, c2));
    if (r1) return join(row(ra1, r1), ':', row(ra2, r2));
    return all;
  });
}

// Functions newer than the file format: the file must spell them with a prefix or Excel shows #NAME?.
const XLFN = new Map(`ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT
BITXOR BYCOL BYROW CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM
CONFIDENCE.T COT COTH COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ENCODEURL ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT
F.TEST FIELDVALUE FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT
GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS HSTACK HYPGEOM.DIST IFNA IFS IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOMITTED ISOWEEKNUM
LAMBDA LET LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE
PDURATION PERCENTILE.EXC PERCENTILE.INC PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI POISSON.DIST QUARTILE.EXC QUARTILE.INC QUERYSTRING RANDARRAY RANK.AVG
RANK.EQ REDUCE RRI SCAN SEC SECH SEQUENCE SHEET SHEETS SKEW.P SORTBY STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER
TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR
Z.TEST`.split(/\s+/).map((n) => [n, `_xlfn.${n}`])).set('FILTER', '_xlfn._xlws.FILTER').set('SORT', '_xlfn._xlws.SORT');
const addPrefixes = (f, known = XLFN) => (known.size
  ? f.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|[\p{L}_][\p{L}\p{N}_.]*(?=\()/gu, (w) => known.get(w.toUpperCase()) ?? w) : f);

// ---------------------------------------------------------------- reading

function guarded(fn) {
  try { return fn(); } catch (e) {
    if (e instanceof WorkbookError) throw e;
    throw new WorkbookError(`This workbook could not be read (${e.message}).`, { cause: e });
  }
}

/** @param {Uint8Array} bytes @returns the Workbook described in docs/CONTRACT.md */
export function readWorkbook(bytes) {
  return guarded(() => {
    const pkg = openPackage(bytes);
    const book = readStructure(pkg);
    const partOf = (type) => { const r = book.rels.find((x) => x.type === type); return r ? pkg.part(r.path) : null; };
    const strings = readSharedStrings(partOf('sharedStrings'));
    const formats = readFormats(partOf('styles'));
    const { warnings } = book;
    const tables = [];
    const sheets = book.sheets.map((s, i) => {
      const sheet = readSheet(pkg.part(s.path), s, strings, formats, book.date1904, warnings), ids = sheet.tableIds;
      delete sheet.tableIds;
      if (ids.length) for (const rel of readRels(pkg, s.path)) {
        if (rel.type !== 'table' || !ids.includes(rel.id)) continue;
        const t = readTable(pkg.part(rel.path), i);
        if (!t) { warnings.push(`Sheet "${s.name}": a table could not be read, so formulas that use it are not checked.`); continue; }
        tables.push(t.table);
        if (t.filter?.columns.length) { sheet.filters.push(t.filter); sheet.filtered = true; }
      }
      return sheet;
    });
    return { sheets, names: book.names, tables, date1904: book.date1904, warnings };
  });
}

/** The <autoFilter> just opened: { ref, columns } with one entry per column that has criteria. */
function readFilter(x) {
  const out = { ref: attrs(x.attr).ref ?? '', columns: [] };
  if (x.self) return out;
  let col = null;
  for (;;) {
    if (x.need() === CLOSE) { if (x.name === 'autoFilter') return out; if (x.name === 'filterColumn') col = null; continue; }
    if (x.type !== OPEN) continue;
    const a = attrs(x.attr);
    if (x.name === 'filterColumn') { col = x.self ? null : { col: +a.colId || 0, active: false, values: null, blank: false, custom: null, and: false, other: false }; continue; }
    if (!col || x.name === 'extLst') { x.skip(); continue; }
    if (!col.active) { col.active = true; out.columns.push(col); }
    if (x.name === 'filters') { col.values ??= []; col.blank = isTrue(a.blank); }
    else if (x.name === 'filter') col.values?.push(unescapeX(a.val ?? ''));
    else if (x.name === 'customFilters') { col.custom ??= []; col.and = isTrue(a.and); }
    else if (x.name === 'customFilter') col.custom?.push({ op: a.operator ?? 'equal', val: unescapeX(a.val ?? '') });
    else col.other = true; // by date group, colour, icon, top 10, "this month"...
  }
}

/** A table part -> { table, filter }, or null when it makes no sense. */
function readTable(xml, sheet) {
  if (!xml) return null;
  const x = new Scanner(xml); let table = null, filter = null;
  while (x.next()) {
    if (x.type !== OPEN) continue;
    if (x.name === 'table') {
      const a = attrs(x.attr), count = (v, d) => (v === undefined ? d : Math.max(0, Math.trunc(+v) || 0));
      table = { name: unescapeX(a.displayName ?? a.name ?? ''), sheet, ref: (a.ref ?? '').replace(/\$/g, ''), headerRows: count(a.headerRowCount, 1), totalsRows: count(a.totalsRowCount, 0), columns: [] };
    } else if (x.name === 'autoFilter') filter = readFilter(x);
    else if (x.name === 'tableColumn') table?.columns.push(unescapeX(attrs(x.attr).name ?? ''));
  }
  const z = table?.name ? area(table.ref) : null;
  return z && z.c2 - z.c1 + 1 === table.columns.length ? { table, filter } : null;
}

function readSheet(xml, info, strings, formats, date1904, warnings) {
  const cells = new Map(), merges = [], shared = [], hiddenRows = new Set(), filters = [], tableIds = [], opaque = [];
  let filtered = false;
  let maxRow = 0, maxCol = 0, tables = 0;
  scanSheet(xml, {
    cell(x) {
      const { f, r, c } = x;
      const v = cellValue(x, strings, date1904);
      if (v === null && !f) return; // styled but empty
      const out = { r, c, v, f: null, fmt: formats[x.a.s ?? 0] ?? null };
      if (f) {
        const t = f.a.t;
        if (t === 'dataTable') { tables++; opaque.push({ ref: f.a.ref || a1(r, c), why: 'a what-if data table is not supported' }); }
        else {
          out.f = f.text || null;
          if (t === 'array') out.arr = f.a.ref || a1(r, c);
          else if (t === 'shared') { x.out = out; shared.push(x); }
        }
        if (v === null && !out.f && t !== 'shared') return;
      }
      cells.set(a1(r, c), out);
      if (r > maxRow) maxRow = r;
      if (c > maxCol) maxCol = c;
    },
    row(row) { if (row.attr.includes('hidden') && isTrue(attrs(row.attr).hidden)) hiddenRows.add(row.r); },
    other(x) {
      if (x.name === 'mergeCell') { const { ref } = attrs(x.attr); if (ref) merges.push(ref); }
      else if (x.name === 'sheetPr') filtered ||= isTrue(attrs(x.attr).filterMode);
      else if (x.name === 'customSheetViews') x.skip(); // other people's saved filters
      else if (x.name === 'autoFilter') { const f = readFilter(x); if (f.columns.length) { filters.push(f); filtered = true; } }
      else if (x.name === 'tablePart') tableIds.push(byLocal(attrs(x.attr), 'id'));
    },
  });
  let orphans = 0;
  const copies = new Map();
  for (const [child, master] of linkShared(shared)) {
    if (child.out.f) continue;
    if (!master) { orphans++; opaque.push({ ref: a1(child.r, child.c), why: 'its formula is missing from the file' }); continue; }
    if (!copies.has(master)) copies.set(master, shifter(master.f.text, master.r, master.c));
    child.out.f = copies.get(master)(child.r, child.c);
  }
  if (tables) warnings.push(`Sheet "${info.name}": ${tables} what-if data table${tables > 1 ? 's were' : ' was'} read as plain values.`);
  if (orphans) warnings.push(`Sheet "${info.name}": ${orphans} cell${orphans > 1 ? 's point' : ' points'} to a shared formula that is missing from the file and ${orphans > 1 ? 'were' : 'was'} read as plain values.`);
  return { name: info.name, path: info.path, hidden: info.hidden, cells, maxRow, maxCol, merges, hiddenRows, filtered, filters, opaque, tableIds };
}

// ---------------------------------------------------------------- patching

/**
 * Set formulas without rewriting anything else in the file. No stale result survives: pass the recalculated `values`, or every saved
 * formula result is cleared. Excel is told to recalculate on load either way, but most other programs show what is saved.
 * @param {Uint8Array} bytes
 * @param {{cell: string, f: string}[]} edits cell is "Sheet name!B7", f has no "="; a bare number such as "11500" becomes a plain number
 * @param {{values?: Map<string, number|string|boolean|null|undefined|{error: string}>}} [options] values: new results of the cells whose
 *   result changed. undefined = unknown, clear the saved one. Cells that are missing from it are taken to be unchanged.
 * @returns {Uint8Array}
 */
export function patchWorkbook(bytes, edits, { values } = {}) {
  return guarded(() => {
    const pkg = openPackage(bytes);
    if (!edits.length) return pkg.bytes.slice();
    const book = readStructure(pkg);
    const jobs = new Map(book.sheets.map((s) => [s, { name: s.name, targets: new Map(), values: values ? new Map() : null }]));
    for (const { cell, f } of edits) {
      const cut = cell.lastIndexOf('!'), name = cell.slice(0, cut), pos = parseA1(cell.slice(cut + 1));
      if (cut < 1 || !pos || pos.r < 1 || pos.r > MAX_ROW || pos.c > MAX_COL) throw new WorkbookError(`"${cell}" is not a cell address like "Sheet1!B7".`);
      const sheet = book.sheets.find((s) => s.name === name) ?? book.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase());
      if (!sheet) throw new WorkbookError(`There is no worksheet named "${name}" in this workbook.`);
      jobs.get(sheet).targets.set(a1(pos.r, pos.c), { ...pos, id: cell, ...checkFormula(cell, f) });
    }
    if (values) {
      const byName = new Map(book.sheets.map((s) => [s.name, jobs.get(s).values]));
      for (const [id, v] of values) { const cut = id.lastIndexOf('!'); byName.get(id.slice(0, cut))?.set(id.slice(cut + 1), v); }
    }
    const partPath = (type) => book.rels.find((x) => x.type === type)?.path;
    let strings;
    const savedValue = (x) => {
      if (x.a.t === 's') strings ??= readSharedStrings(pkg.part(partPath('sharedStrings') ?? ''));
      return cellValue(x, strings, book.date1904);
    };
    const changed = new Map();
    let formulasLost = false;
    for (const [sheet, job] of jobs) {
      if (values && !job.targets.size && !job.values.size) continue;
      const xml = pkg.part(sheet.path), out = patchSheet(xml, job, savedValue);
      formulasLost ||= out.formulasLost;
      if (out.xml !== xml) changed.set(sheet.path, encode(out.xml));
    }
    changed.set(book.path, encode(forceRecalc(book.xml)));
    // Excel calls a file corrupt when calcChain.xml lists a cell without a formula. Otherwise the part can stay: it is only a hint.
    const chain = partPath('calcChain');
    if (formulasLost && chain && pkg.has(chain)) {
      changed.set(pkg.realName(chain), null);
      const cut = book.path.lastIndexOf('/') + 1;
      dropElement(pkg, changed, `${book.path.slice(0, cut)}_rels/${book.path.slice(cut)}.rels`, (n, a) => n === 'Relationship' && /\/calcChain$/.test(a.Type));
      dropElement(pkg, changed, '[Content_Types].xml', (n, a) => n === 'Override' && a.PartName?.toLowerCase() === `/${chain.toLowerCase()}`);
    }
    return replaceEntries(pkg.bytes, changed);
  });
}

function dropElement(pkg, changed, path, match) {
  const xml = pkg.part(path), cuts = [];
  if (!xml) return;
  const x = new Scanner(xml);
  while (x.next()) if (x.type === OPEN && match(x.name, attrs(x.attr))) { const from = x.start; x.skip(); cuts.push({ from, to: x.end, text: '' }); }
  if (cuts.length) changed.set(pkg.realName(path), encode(splice(xml, cuts)));
}

const encode = (xml) => strToU8(xml.replace(/^(<\?xml[^>]*?encoding\s*=\s*)(["'])[^"']*\2/, '$1$2UTF-8$2'));

/** -> { f } or, for a bare number, { number }. */
function checkFormula(cell, f) {
  const text = String(f ?? '').replace(/^\s*=/, '');
  if (/^\s*[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?\s*$/i.test(text) && Number.isFinite(+text)) return { number: +text };
  // A formula Excel cannot parse makes it declare the whole file corrupt.
  try { parse(text); } catch (e) { throw new WorkbookError(`The new formula for ${cell} is not valid: ${e.message}`); }
  if (/[\0-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/.test(text)) throw new WorkbookError(`The new formula for ${cell} contains a character that cannot be stored.`);
  return { f: addPrefixes(text) };
}

/** The saved result of a formula: its t attribute and <v> element. */
function resultXml(ns, v) {
  if (typeof v === 'number' && Number.isFinite(v)) return { t: '', v: `<${ns}v>${v}</${ns}v>` };
  if (typeof v === 'boolean') return { t: ' t="b"', v: `<${ns}v>${+v}</${ns}v>` };
  if (typeof v === 'string') return { t: ' t="str"', v: textXml(`${ns}v`, escapeX(v)) };
  if (v?.error) return { t: ' t="e"', v: `<${ns}v>${escapeXml(v.error)}</${ns}v>` };
  return { t: '', v: '' };
}

/** job: { name, targets: Map<"B7", {r, c, id, f | number}>, values: Map<"B7", value> | null } */
function patchSheet(xml, { targets, values }, savedValue) {
  const cuts = []; // { from, to, text }, applied at the end
  const shared = [], found = new Map(), regions = [], cols = [], formulas = [];
  const rowsWanted = new Map(); // row -> targets in it, ascending column
  for (const t of targets.values()) { if (!rowsWanted.has(t.r)) rowsWanted.set(t.r, []); rowsWanted.get(t.r).push(t); }
  for (const list of rowsWanted.values()) list.sort((a, b) => a.c - b.c);
  const rowOrder = [...rowsWanted.keys()].sort((a, b) => a - b);

  const before = new Map(); // target -> offset of the first cell to its right, in its row
  const rowOf = new Map(), nextRow = new Map(); // row number -> row; missing row -> offset of the row below
  let data = null, dimension = null;

  scanSheet(xml, {
    cell(x) {
      if (x.f?.a.t === 'shared') shared.push(x);
      else if (x.f && (x.f.a.t === 'array' || x.f.a.t === 'dataTable')) { const z = area(x.f.a.ref); if (z) regions.push({ z, x }); }
      // Cells filled by an array formula or data table hold results too, but have no <f> of their own.
      if (x.f?.text || x.f?.a.t || (x.v !== null && regions.some(({ z }) => inside(z, x.r, x.c)))) formulas.push(x);
      const list = rowsWanted.get(x.r);
      if (!list) return;
      for (const t of list) { if (t.c === x.c) found.set(t, x); else if (x.c > t.c && !before.has(t)) before.set(t, x.start); }
    },
    row(row) {
      if (rowsWanted.has(row.r)) rowOf.set(row.r, row);
      for (const r of rowOrder) { if (r >= row.r) break; if (!rowOf.has(r) && !nextRow.has(r)) nextRow.set(r, row.start); }
    },
    data(d) { data ??= d; },
    other(x) {
      if (x.name === 'dimension') dimension = { start: x.start, end: x.end, ref: attrs(x.attr).ref };
      else if (x.name === 'col') cols.push(attrs(x.attr));
    },
  });
  if (!data) {
    if (!targets.size) return { xml, formulasLost: false };
    throw new WorkbookError('This worksheet has no cell data to edit.');
  }

  for (const t of targets.values()) {
    const hit = regions.find(({ z }) => inside(z, t.r, t.c));
    if (!hit) continue;
    if (hit.x.f.a.t === 'dataTable') throw new WorkbookError(`${t.id} is part of a what-if data table and cannot be edited on its own.`);
    if (hit.x.r !== t.r || hit.x.c !== t.c || (t.f === undefined && (hit.z.r2 > hit.z.r1 || hit.z.c2 > hit.z.c1)))
      throw new WorkbookError(`${t.id} is part of the array formula in ${a1(hit.x.r, hit.x.c)} and cannot be edited on its own.`);
  }

  const ns = data.raw.slice(0, data.raw.length - 'sheetData'.length);
  /** An existing cell with another formula (XML, or '' for none) and result. Address, style and other attributes stay. */
  const rewrite = (x, f, v) => {
    const isArray = x.f?.a.t === 'array' && f;
    const keep = x.attr.replace(/\s+(?:t|cm|vm)\s*=\s*(?:"[^"]*"|'[^']*')/g, (m) => (isArray && /^\s+cm/.test(m) ? m : '')).trimEnd();
    const res = resultXml(ns, v);
    const text = `<${x.raw}${x.a.r ? '' : ` r="${a1(x.r, x.c)}"`}${keep}${res.t}`;
    cuts.push({ from: x.start, to: x.end, text: f || res.v ? `${text}>${f}${res.v}</${x.raw}>` : `${text}/>` });
  };
  const contentXml = (t) => (t.f === undefined ? `<${ns}v>${t.number}</${ns}v>` : textXml(`${ns}f`, t.f) + resultXml(ns, values?.get(a1(t.r, t.c))).v);

  // Cells sharing the formula of an edited master get their own copy, so that nothing depends on the old text.
  const edited = new Set(found.values()), copies = new Map(), ownText = new Map(), links = linkShared(shared);
  for (const [child, master] of links) {
    if (!master || edited.has(child) || !edited.has(master)) continue;
    if (!copies.has(master)) copies.set(master, shifter(master.f.text, master.r, master.c));
    ownText.set(child, textXml(child.f.raw, child.f.text || copies.get(master)(child.r, child.c)));
  }
  for (const x of formulas) {
    // Without a readable formula nothing could recalculate the cell, so its saved value is all there is: leave it.
    if (edited.has(x) || (links.get(x) === null && !x.f.text)) continue;
    const at = a1(x.r, x.c), own = ownText.get(x);
    if (!values || values.has(at)) rewrite(x, own ?? (x.f ? xml.slice(x.f.start, x.f.end) : ''), values?.get(at));
    else if (own) cuts.push({ from: x.f.start, to: x.f.end, text: own });
  }

  const newCell = (t, rowAttr) => {
    const ra = rowAttr ? attrs(rowAttr) : {};
    const s = isTrue(ra.customFormat) ? ra.s : cols.find((c) => t.c >= +c.min && t.c <= +c.max)?.style;
    return `<${ns}c r="${a1(t.r, t.c)}"${s && s !== '0' ? ` s="${escapeAttr(s)}"` : ''}${t.f === undefined ? '' : resultXml(ns, values?.get(a1(t.r, t.c))).t}>${contentXml(t)}</${ns}c>`;
  };

  let rowsForData = '', formulasLost = false;
  for (const r of rowOrder) {
    const list = rowsWanted.get(r), row = rowOf.get(r);
    if (!row) {
      const text = `<${ns}row r="${r}">${list.map((t) => newCell(t)).join('')}</${ns}row>`;
      if (nextRow.has(r)) cuts.push({ from: nextRow.get(r), to: nextRow.get(r), text }); else rowsForData += text;
      continue;
    }
    let tail = '', widen = false;
    for (const t of list) {
      const x = found.get(t);
      if (x) {
        const at = a1(t.r, t.c);
        if (t.f === undefined) { rewrite(x, '', t.number); formulasLost ||= !!x.f; continue; }
        const f = textXml(`${ns}f`, t.f, x.f?.a.t === 'array' ? ` t="array" ref="${escapeAttr(x.f.a.ref || at)}"` : '');
        rewrite(x, f, !values ? undefined : values.has(at) ? values.get(at) : savedValue(x));
        continue;
      }
      widen = true;
      if (before.has(t)) cuts.push({ from: before.get(t), to: before.get(t), text: newCell(t, row.attr) }); else tail += newCell(t, row.attr);
    }
    // "spans" is only a hint, but it must not exclude a cell that is there.
    const attr = widen ? row.attr.replace(/\s+spans\s*=\s*(?:"[^"]*"|'[^']*')/, '') : row.attr;
    if (row.self) cuts.push({ from: row.start, to: row.end, text: `<${row.raw}${attr}>${tail}</${row.raw}>` });
    else {
      if (attr !== row.attr) cuts.push({ from: row.start, to: row.openEnd, text: `<${row.raw}${attr}>` });
      if (tail) cuts.push({ from: row.closeStart, to: row.closeStart, text: tail });
    }
  }
  if (rowsForData) {
    if (data.self) cuts.push({ from: data.start, to: data.end, text: `<${data.raw}>${rowsForData}</${data.raw}>` });
    else cuts.push({ from: data.closeStart, to: data.closeStart, text: rowsForData });
  }

  const dim = dimension && area(dimension.ref);
  if (dim && [...targets.values()].some((t) => !inside(dim, t.r, t.c))) {
    for (const t of targets.values()) { dim.r1 = Math.min(dim.r1, t.r); dim.r2 = Math.max(dim.r2, t.r); dim.c1 = Math.min(dim.c1, t.c); dim.c2 = Math.max(dim.c2, t.c); }
    const old = xml.slice(dimension.start, dimension.end);
    cuts.push({ from: dimension.start, to: dimension.end, text: old.replace(/(\sref\s*=\s*)(?:"[^"]*"|'[^']*')/, `$1"${a1(dim.r1, dim.c1)}:${a1(dim.r2, dim.c2)}"`) });
  }
  return { xml: splice(xml, cuts), formulasLost };
}

const textXml = (tag, text, attr = '') => `<${tag}${attr}${/^\s|\s$|[\n\t]/.test(text) ? ' xml:space="preserve"' : ''}>${escapeXml(text)}</${tag}>`;

function splice(s, cuts) {
  let out = '', at = 0;
  // Array.sort is stable, so insertions at the same place keep the order they were made in (ascending column / row).
  for (const c of cuts.sort((a, b) => a.from - b.from || a.to - b.to)) { out += s.slice(at, c.from) + c.text; at = c.to; }
  return out + s.slice(at);
}

/** Tell Excel to recalculate everything when the file is opened. */
function forceRecalc(xml) {
  const x = new Scanner(xml);
  let depth = 0, after = 0, ns = '';
  while (x.next()) {
    if (x.type === OPEN) {
      if (depth === 0) ns = x.raw.slice(0, x.raw.length - x.name.length);
      if (depth === 1 && x.name === 'calcPr') {
        const attr = x.attr.replace(/\s+fullCalcOnLoad\s*=\s*(?:"[^"]*"|'[^']*')/, '').trimEnd();
        return `${xml.slice(0, x.start)}<${x.raw}${attr} fullCalcOnLoad="1"${x.self ? '/' : ''}>${xml.slice(x.end)}`;
      }
      // calcPr comes after these in the schema.
      if (depth === 1 && ['sheets', 'functionGroups', 'externalReferences', 'definedNames'].includes(x.name)) { x.skip(); after = x.end; } else if (!x.self) depth++;
    } else if (x.type === CLOSE) depth--;
  }
  return `${xml.slice(0, after)}<${ns}calcPr fullCalcOnLoad="1"/>${xml.slice(after)}`;
}

let crcTable;
function crc32(b) {
  if (!crcTable) {
    crcTable = new Uint32Array(256);
    for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; crcTable[n] = c; }
  }
  let c = 0xffffffff;
  for (let i = 0; i < b.length; i++) c = crcTable[(c ^ b[i]) & 255] ^ (c >>> 8);
  return ~c >>> 0;
}

/** Swap the content of some zip entries (null = remove). Every other entry is copied as stored: same bytes, order and timestamps. */
function replaceEntries(bytes, changed) {
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u16 = (o) => dv.getUint16(o, true), u32 = (o) => dv.getUint32(o, true);
  let eocd = bytes.length - 22;
  while (eocd >= 0 && u32(eocd) !== 0x06054b50) eocd--;
  const count = u16(eocd + 10), cd = u32(eocd + 16), list = [];
  let plain = count !== 0xffff && cd !== 0xffffffff;
  for (let i = 0, o = cd; plain && i < count; i++) {
    if (u32(o) !== 0x02014b50) { plain = false; break; }
    const n = u16(o + 28), size = 46 + n + u16(o + 30) + u16(o + 32), at = u32(o + 42);
    if (at >= cd || u32(at) !== 0x04034b50) plain = false;
    list.push({ dir: bytes.subarray(o, o + size), n, at, name: strFromU8(bytes.subarray(o + 46, o + 46 + n), !(u16(o + 8) & 2048)) });
    o += size;
  }
  if (!plain) { // zip64 or an unusual layout: rebuild the container; contents and order stay the same
    const all = unzipSync(bytes);
    for (const [name, data] of changed) { if (data) all[name] = data; else delete all[name]; }
    return zipSync(all);
  }
  const out = [], starts = new Map();
  let at = 0;
  const push = (b) => { out.push(b); at += b.length; };
  const byOffset = [...list].sort((a, b) => a.at - b.at);
  byOffset.forEach((e, i) => {
    if (changed.get(e.name) === null) return;
    starts.set(e, at);
    const data = changed.get(e.name);
    if (!data) { push(bytes.subarray(e.at, byOffset[i + 1]?.at ?? cd)); return; }
    const packed = deflateSync(data);
    const flags = u16(e.at + 6) & 2048; // keep "name is UTF-8", drop the data-descriptor bit
    const put = (v, o) => {
      v.setUint16(o + 2, flags, true); v.setUint16(o + 4, 8, true); // o = "version needed"
      v.setUint32(o + 10, crc32(data), true); v.setUint32(o + 14, packed.length, true); v.setUint32(o + 18, data.length, true);
      v.setUint16(o + 24, 0, true); // no extra field: it could hold old zip64 sizes
    };
    const head = bytes.slice(e.at, e.at + 30 + u16(e.at + 26));
    put(new DataView(head.buffer), 4);
    push(head); push(packed);
    const dir = new Uint8Array(46 + e.n + u16FromDir(e.dir, 32));
    dir.set(e.dir.subarray(0, 46 + e.n));
    dir.set(e.dir.subarray(e.dir.length - u16FromDir(e.dir, 32)), 46 + e.n);
    put(new DataView(dir.buffer), 6);
    e.dir = dir;
  });
  const newCd = at;
  const kept = list.filter((e) => starts.has(e));
  for (const e of kept) { const dir = e.dir.slice(); new DataView(dir.buffer).setUint32(42, starts.get(e), true); push(dir); }
  const size = at - newCd, end = bytes.slice(eocd), ev = new DataView(end.buffer);
  ev.setUint16(8, kept.length, true); ev.setUint16(10, kept.length, true); ev.setUint32(12, size, true); ev.setUint32(16, newCd, true);
  push(end);
  const res = new Uint8Array(at);
  let o = 0;
  for (const b of out) { res.set(b, o); o += b.length; }
  return res;
}
const u16FromDir = (d, o) => d[o] | (d[o + 1] << 8);
