// Real labelled corpora: unpack, convert, and list cases as { corpus, id, file, faulty: CellId[], type }.
//   node bench/real.js --prepare     node bench/real.js --verify
//
// Label format (.properties, one file per workbook), worked out from the files and checked with --verify:
//   EXCEL_SHEET=..\\..\\spreadsheets\\<dir>\\<file>    path relative to the .properties file, "\\" is one separator
//   FAULTY_CELLS_<i>=<sheet>!<column letters>!<row>    sheet is 0-BASED in workbook order, row is 1-BASED (Excel's own number)
//   FAULT_TYPE_<i>=<mutation operator>                 EUSES only, empty elsewhere
//   CORRECT_OUTPUT_ / INCORRECT_OUTPUT_ / ..._EXPECTED_VALUE_   not used here
// Quirks:
//   - The sheet index counts chart sheets and hidden sheets (EENRON 03: index 1 = the only worksheet, after "Chart1").
//   - EENRON 23 is the exception: its index 2 counts visible sheets only. The authors' overview table names the sheet ("EGS EXP"), so
//     EENRON sheet names come from that table and the index is only a cross-check. See --verify.
//   - EENRON 27 and 19 etc. list every cell of a faulty block; one fault can mean hundreds of cells.
import { createHash } from 'node:crypto';
import { spawnSync } from 'node:child_process';
import { cpSync, existsSync, mkdirSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, join, normalize, relative } from 'node:path';
import { fileURLToPath } from 'node:url';
import { unzipSync, strFromU8 } from '../src/vendor/fflate.js';

const ROOT = process.env.OFFBYROW_CORPUS ?? '/home/claude/corpus';
const ZIPS = join(ROOT, 'mfp/datasets/used_for_evaluation');
const WORK = join(ROOT, 'bench');
const RAW = join(WORK, 'raw'), CONV = join(WORK, 'converted'), MANIFEST = join(WORK, 'manifest.json');
const EUSES_SAMPLE = 150;

const sh = (cmd, args, opt = {}) => {
  const r = spawnSync(cmd, args, { encoding: 'utf8', maxBuffer: 1 << 28, ...opt });
  if (r.error || r.status !== 0) throw new Error(`${cmd} failed: ${r.error?.message ?? r.stderr}`);
  return r.stdout;
};
const hash = (s) => createHash('sha1').update(s).digest('hex');
const files = (dir, re) => readdirSync(dir, { recursive: true }).filter((f) => re.test(f)).map((f) => join(dir, f)).sort();

function properties(path) {
  const kv = new Map();
  for (const line of readFileSync(path, 'latin1').split(/\r?\n/)) {
    const m = /^([A-Z_]+\d*)[ \t]*=[ \t]*(.*?)[ \t]*$/.exec(line);
    if (m) kv.set(m[1], m[2]);
  }
  const cells = [], types = new Set();
  for (const [k, v] of kv) {
    let m;
    if (k.startsWith('FAULTY_CELLS') && (m = /^(\d+)!([A-Z]+)!(\d+)$/.exec(v))) cells.push({ sheet: +m[1], addr: m[2] + m[3] });
    if (k.startsWith('FAULT_TYPE') && v) types.add(v);
  }
  return { file: normalize(join(dirname(path), kv.get('EXCEL_SHEET').replace(/\\\\/g, '/'))), cells, types: [...types] };
}

const unxml = (s) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(+n)).replace(/&amp;/g, '&');
/** Sheet names in workbook order, chart sheets included. Reads the package directly so that it does not depend on src/. */
export function sheetNames(path) {
  const xml = strFromU8(unzipSync(readFileSync(path), { filter: (f) => f.name === 'xl/workbook.xml' })['xl/workbook.xml']);
  return [...xml.matchAll(/<(?:\w+:)?sheet\s[^>]*?\bname="([^"]*)"/g)].map((m) => unxml(m[1]));
}

function enronOverview(path) {
  const py = `import sys,json,openpyxl
ws=openpyxl.load_workbook(sys.argv[1],data_only=True).worksheets[0]
print(json.dumps([[c for c in r] for r in ws.iter_rows(values_only=True) if isinstance(r[0],int) and isinstance(r[1],int)]))`;
  const out = {};
  const text = sh('python3', ['-I', '-W', 'ignore', '-c', py, path]).split('\n').find((l) => l.startsWith('[['));
  for (const r of JSON.parse(text)) {
    const e = (out[String(r[1]).padStart(2, '0')] ??= { sheets: new Set(), kinds: new Set() });
    e.sheets.add(r[3]); e.kinds.add(String(r[12] ?? r[11]).split(':')[0]);
  }
  return out;
}

function convert(jobs) {
  mkdirSync(CONV, { recursive: true });
  const stage = join(WORK, 'stage'); rmSync(stage, { recursive: true, force: true }); mkdirSync(stage, { recursive: true });
  const todo = jobs.filter((j) => !existsSync(j.to));
  for (const j of todo) { j.tmp = join(stage, `${j.name}.xls`); cpSync(j.from, j.tmp); }
  for (let i = 0; i < todo.length; i += 40) {
    const r = spawnSync('soffice', [`-env:UserInstallation=file://${join(WORK, 'lo-profile')}`, '--headless', '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', CONV, ...todo.slice(i, i + 40).map((j) => j.tmp)], { timeout: 900000, stdio: 'ignore' });
    if (r.error) console.error(`soffice: ${r.error.message}`);
  }
  rmSync(stage, { recursive: true, force: true });
}

export function prepare() {
  mkdirSync(RAW, { recursive: true });
  for (const [z, d] of [['EENRON', 'EENRON_with_configs_xlsx'], ['EUSES_mutated', 'EUSES_mutated'], ['Info1', 'Info1']]) if (!existsSync(join(RAW, d))) sh('unzip', ['-q', '-n', join(ZIPS, `${z}.zip`), '-d', RAW]);
  const cases = [], jobs = [];
  const add = (c) => {
    if (/\.xls$/i.test(c.source)) { const name = `${c.corpus}_${c.id.replace(/[^\w-]+/g, '_')}_${hash(c.source).slice(0, 6)}`; c.file = join(CONV, `${name}.xlsx`); jobs.push({ from: c.source, to: c.file, name }); } else c.file = c.source;
    if (c.original) { const name = `original_${hash(c.original).slice(0, 10)}`; const to = join(CONV, `${name}.xlsx`); jobs.push({ from: c.original, to, name }); c.original = to; }
    cases.push(c);
  };

  const enron = join(RAW, 'EENRON_with_configs_xlsx'), overview = enronOverview(join(enron, 'enron-errors.xlsx'));
  for (const f of files(join(enron, 'configuration_files'), /\.properties$/)) {
    const p = properties(f), id = f.slice(-13, -11), o = overview[id];
    add({ corpus: 'enron', id, source: p.file, cells: p.cells, type: [...o.kinds].join(' + '), sheetName: o.sheets.size === 1 ? [...o.sheets][0] : null });
  }
  for (const f of files(join(RAW, 'Info1/configuration_files'), /\.properties$/)) {
    const p = properties(f); add({ corpus: 'info1', id: relative(join(RAW, 'Info1/configuration_files'), f).replace(/\.properties$/, ''), source: p.file, cells: p.cells, type: 'student error' });
  }
  // One mutant per base workbook (lowest hash), then the 150 bases with the lowest hash: no two sampled files share a base.
  const dir = join(RAW, 'EUSES_mutated/configuration_files'), byBase = new Map();
  for (const f of files(dir, /\.properties$/)) {
    const id = relative(dir, f).replace(/\.properties$/, ''), base = id.replace(/_\d+FAULTS_FAULTVERSION\d+$/, '');
    if (!byBase.has(base) || hash(id) < hash(byBase.get(base).id)) byBase.set(base, { id, f });
  }
  for (const [base, { id, f }] of [...byBase].sort((a, b) => (hash(a[0]) < hash(b[0]) ? -1 : 1)).slice(0, EUSES_SAMPLE)) {
    const p = properties(f), [cat, name] = [dirname(base), base.slice(dirname(base).length + 1)], odir = join(RAW, 'EUSES_mutated/spreadsheets', cat, 'original');
    const orig = readdirSync(odir).find((x) => x.replace(/\.xls$/i, '') === name);
    add({ corpus: 'euses', id, source: p.file, cells: p.cells, type: p.types.join('+') || '?', original: orig ? join(odir, orig) : null });
  }
  const seen = new Set(); convert(jobs.filter((j) => !seen.has(j.to) && seen.add(j.to)));

  const out = [], skipped = [];
  for (const { cells, sheetName, source, ...c } of cases) {
    if (!existsSync(c.file)) { skipped.push({ corpus: c.corpus, id: c.id, why: 'LibreOffice could not convert it' }); continue; }
    if (c.original && !existsSync(c.original)) c.original = null;
    const names = sheetNames(c.file), indexed = new Set(cells.map((x) => names[x.sheet]));
    if (sheetName && !names.includes(sheetName)) c.note = `overview names sheet "${sheetName}", which the file does not have; index used`;
    const by = sheetName && names.includes(sheetName) ? sheetName : null;
    if (by && !indexed.has(by)) c.note = `index points at "${[...indexed]}", overview says "${by}"; overview used`;
    c.faulty = [...new Set(cells.map((x) => `${by ?? names[x.sheet]}!${x.addr}`))];
    if (cells.some((x) => !by && names[x.sheet] === undefined)) { skipped.push({ corpus: c.corpus, id: c.id, why: 'label points at a sheet that does not exist' }); continue; }
    out.push(c);
  }
  writeFileSync(MANIFEST, JSON.stringify({ cases: out, skipped }, null, 1));
  return { cases: out, skipped };
}

export function loadReal() { return existsSync(MANIFEST) ? JSON.parse(readFileSync(MANIFEST, 'utf8')) : null; }

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  if (process.argv.includes('--prepare')) {
    const { cases, skipped } = prepare(), n = {};
    for (const c of cases) n[c.corpus] = (n[c.corpus] ?? 0) + 1;
    console.log('prepared', n, 'skipped', skipped.length, skipped.slice(0, 10));
    for (const c of cases) if (c.note) console.log(`${c.corpus} ${c.id}: ${c.note}`);
  }
  if (process.argv.includes('--verify')) console.log(sh('python3', ['-I', '-W', 'ignore', join(dirname(fileURLToPath(import.meta.url)), 'verify_labels.py'), MANIFEST, RAW]).split('\n').filter((l) => !l.startsWith('[workbook-note]')).join('\n'));
}
