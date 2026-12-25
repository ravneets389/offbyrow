import { auditWorkbook, readWorkbook, repair, mergeFixes, splitId, formatValue, formatPct, SHOW, AUTO } from '../src/index.js';
import { parse, refs, a1, colName } from '../src/formula.js';
import { SAMPLES } from './samples.js';
import { GOATCOUNTER } from './config.js';

const $ = (id) => document.getElementById(id);
/** Every string from a workbook goes in as text, never markup. */
function h(tag, props = {}, ...kids) {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(props)) if (k === 'class') e.className = v; else if (k.startsWith('on')) e.addEventListener(k.slice(2), v); else if (k in e && k !== 'list') e[k] = v; else e.setAttribute(k, v);
  e.append(...kids.flat().filter((x) => x !== null && x !== undefined && x !== false));
  return e;
}
const TITLES = { camp: 'Health camp budget', salary: 'Salaries', shop: 'Shop sales', lastrow: 'Event costs', astext: 'Weekly sales', copied: 'Price list', subtotal: 'Office budget' };
const KEYS = (document.body.dataset.samples ?? 'camp salary shop').split(' ');
/** Count a visit or an action: a fixed name only. Never anything about a file, not even its name or size. */
function count(name, event) {
  if (!GOATCOUNTER || /^(localhost|127\.|\[::1)/.test(location.host) || navigator.webdriver) return;
  const q = new URLSearchParams({ p: name, e: event ? '1' : '0', rnd: String(Math.random()) });
  if (!event && document.referrer) q.set('r', document.referrer);
  new Image().src = `https://${GOATCOUNTER}.goatcounter.com/count?${q}`;
}
let st = null;      // { name, bytes, rep, shown, on:Set, sample }
let downloads;      // undefined: still asking; null: not available here
const inClaude = typeof window.claude?.use === 'function';
if (inClaude) window.claude.use('downloads').then((d) => { downloads = d; if (st) drawKey(); });

function sampleWorkbook(key) {
  return { date1904: false, names: [], warnings: [], sheets: SAMPLES[key].map((s, i) => {
    const cells = new Map(); let maxRow = 0, maxCol = 0;
    for (const [addr, [v, f, fmt]] of Object.entries(s.cells)) {
      const m = /^([A-Z]+)(\d+)$/.exec(addr), r = +m[2], c = [...m[1]].reduce((n, x) => n * 26 + x.charCodeAt(0) - 64, 0);
      cells.set(addr, { r, c, v: f && typeof v === 'string' && /^#[A-Z]/.test(v) ? { error: v } : v, f, fmt }); maxRow = Math.max(maxRow, r); maxCol = Math.max(maxCol, c);
    }
    return { name: s.name, path: `sheet${i + 1}`, hidden: false, cells, maxRow, maxCol, merges: [] };
  }) };
}
function open(name, workbook, bytes, sample) {
  const rep = auditWorkbook(workbook);
  const shown = rep.findings.filter((f) => f.confidence >= SHOW);
  st = { name, bytes, rep, shown, sample, on: new Set(shown.filter((f) => f.fix && f.confidence >= AUTO).map((f) => f.id)) };
  for (const b of ($('samples') ?? document).querySelectorAll('button[data-key]')) b.setAttribute('aria-pressed', String(b.dataset.key === sample));
  drawKey(); drawFinds();
}
const active = () => st.shown.filter((f) => st.on.has(f.id));

function headline() {
  const { rep } = st, all = rep.combined;
  if (all?.status !== 'measured' || !all.cell) return null;
  const edits = mergeFixes(active());
  if (!edits.length) return { ...all, now: all.before };
  const changed = rep.engine.whatIf(edits);
  if (changed.untrusted?.has(all.cell)) return null;
  return { ...all, now: changed.has(all.cell) ? changed.get(all.cell) : all.before };
}
function drawKey() {
  const { rep, shown, name } = st, box = $('key'), n = active().length, hd = headline();
  const kids = [];
  if (!rep.stats.formulas) kids.push(h('p', { class: 'what' }, name), h('p', { class: 'now' }, 'No formulas'), h('p', { class: 'more' }, 'This file holds only typed values, so there is nothing to recalculate.'));
  else if (!shown.length) kids.push(h('p', { class: 'what' }, name), h('p', { class: 'now' }, 'Nothing found'),
    h('p', { class: 'more' }, `${rep.stats.formulas.toLocaleString()} formula${rep.stats.formulas === 1 ? '' : 's'} checked and no likely mistakes. That is a good sign, not proof.`));
  else if (hd) {
    const same = hd.now === hd.before;
    kids.push(h('p', { class: 'what' }, `${name}: ${hd.label ?? hd.cell}`),
      h('p', { class: 'was' }, same && !n ? 'The file says' : same ? `${n} fix${n === 1 ? ' does' : 'es do'} not change this figure:` : ['The file says ', h('s', {}, formatValue(hd.before, hd.fmt)), n === 1 ? '. With 1 fix:' : `. With ${n} fixes:`]),
      h('p', { class: 'now' }, formatValue(hd.now, hd.fmt)),
      h('p', { class: 'more' }, same ? (n ? 'They cancel out here or change other cells. See the effect of each one below.' : 'Switch a fix on below to see what it changes.') : shown.length === 1 ? '1 likely mistake. Check it below, and switch the fix off if it was deliberate.' : `${shown.length} likely mistakes. Check each one below. ${shown.some((f) => f.fix && !st.on.has(f.id)) ? 'Less certain fixes stay off until you switch them on.' : 'Switch off any that is deliberate.'}`));
  } else kids.push(h('p', { class: 'what' }, name), h('p', { class: 'now' }, `${shown.length} to check`),
    h('p', { class: 'more' }, rep.combined?.latent ? 'None of them changes today\'s figures, but they will go wrong when the inputs change.' : 'The effect on your final figures could not be measured. The reason is shown with each one.'));
  if (rep.unreliable.length && shown.length) kids.push(h('p', { class: 'note' }, `${rep.unreliable.length} final figure${rep.unreliable.length === 1 ? '' : 's'} could not be recalculated here (${rep.unreliable.slice(0, 3).map((u) => u.label).join('; ')}${rep.unreliable.length > 3 ? '…' : ''}), so effects on ${rep.unreliable.length === 1 ? 'it' : 'them'} are not shown.`));
  if (st.bytes && n && !(inClaude && downloads === null)) {
    const note = h('p', { class: 'note', role: 'status' }, 'Your original is not changed.');
    kids.push(h('button', { class: 'btn main', onclick: () => save(note) }, `Save a copy with ${n} fix${n === 1 ? '' : 'es'}`), note);
  }
  box.replaceChildren(...kids);
}
async function save(note) {
  try {
    const data = repair(st.bytes, st.rep, active()), filename = st.name.replace(/\.(xls[xm])$/i, ' (checked).$1');
    if (inClaude) { if (!downloads) { note.textContent = 'Saving is still getting ready. Try again in a moment.'; return; } await downloads.save({ filename, data }); }
    else { const url = URL.createObjectURL(new Blob([data])); h('a', { href: url, download: filename }).click(); setTimeout(() => URL.revokeObjectURL(url), 5000); }
    count('copy-saved', true);
    note.textContent = 'Saved. Open the copy and check it before you rely on it.';
  } catch (e) { note.textContent = e?.code === 'declined' ? 'Not saved.' : e?.code === 'rejected_extension' ? 'This file type cannot be saved from here.' : `Could not save the copy: ${e?.message ?? 'unknown error'}`; }
}

function effect(f) {
  const i = f.impact;
  if (i.status !== 'measured') return h('p', { class: 'sub' }, `Effect not measured: ${i.reason}`);
  if (i.latent) return h('p', { class: 'sub' }, 'No effect on today\'s figures. It will go wrong when the inputs change.');
  const d = i.delta === null ? `${formatValue(i.before, i.fmt)} becomes ${formatValue(i.after, i.fmt)}` : (i.delta > 0 ? '+' : '') + formatValue(i.delta, i.fmt);
  return h('p', { class: 'move' }, d, ' ', h('small', {}, `on ${i.label ?? i.cell}${i.pct === null ? '' : ` (${formatPct(i.pct)})`}`));
}
function drawFinds() {
  const { rep, shown } = st, low = rep.findings.filter((f) => f.confidence < SHOW), box = $('finds');
  const LIMIT = 25, cards = shown.slice(0, LIMIT).map(card);
  const s = rep.stats;
  box.replaceChildren(...cards,
    shown.length > LIMIT ? h('button', { onclick: (e) => e.target.replaceWith(...shown.slice(LIMIT).map(card)) }, `Show ${shown.length - LIMIT} more`) : '',
    low.length ? h('details', { class: 'maybe' }, h('summary', {}, `${low.length} more that ${low.length === 1 ? 'is' : 'are'} probably fine`), ...low.slice(0, 40).map((f) => h('p', { class: 'sub' }, h('b', {}, `${f.title} `), `(${f.cell}). ${f.detail}`))) : '',
    h('p', { class: 'cap' }, `${s.formulas.toLocaleString()} formula${s.formulas === 1 ? '' : 's'} on ${s.sheets} sheet${s.sheets === 1 ? '' : 's'}. ${s.reproduced.toLocaleString()} recalculated to exactly the saved value.${st.sample ? ' Example data is invented.' : ''}`),
    ...rep.warnings.slice(0, 5).map((w) => h('p', { class: 'cap' }, w)));
}
function card(f) {
  const { addr, sheet } = splitId(f.cell), e = f.fix?.find((x) => x.cell === f.cell) ?? f.fix?.[0];
  const cell = st.rep.workbook.sheets.find((x) => x.name === sheet)?.cells.get(addr);
  const now = cell?.f ? `=${cell.f}` : formatValue(cell?.v ?? null, cell?.fmt);
  return h('article', { class: 'find' },
    h('div', {},
      h('header', {}, h('h3', {}, f.title), f.fix ? h('input', { type: 'checkbox', class: 'sw', role: 'switch', checked: st.on.has(f.id), 'aria-label': `Apply fix: ${f.title}`,
        onchange: (ev) => { ev.target.checked ? st.on.add(f.id) : st.on.delete(f.id); drawKey(); } }) : ''),
      effect(f), h('p', { style: 'margin-top:8px' }, f.detail), f.note ? h('p', { class: 'sub' }, f.note) : '',
      h('dl', {}, h('dt', {}, 'Cell'), h('dd', {}, `${addr} on ${sheet}`), h('dt', {}, 'Now'), h('dd', {}, now),
        e ? [h('dt', {}, 'Fix'), h('dd', {}, `=${e.f}${f.fix.length > 1 ? ` (and ${f.fix.length - 1} more cell${f.fix.length > 2 ? 's' : ''})` : ''}`)] : '',
        h('dt', {}, 'Certainty'), h('dd', {}, f.confidence >= 0.8 ? 'High' : f.confidence >= AUTO ? 'Fairly high' : 'Medium, so this fix starts switched off'))),
    excerpt(f, sheet, cell, addr));
}

/** A small piece of the sheet: what the formula reads now, what it leaves out, and the cell itself. */
function excerpt(f, sheetName, cell, addr) {
  const sheet = st.rep.workbook.sheets.find((x) => x.name === sheetName), m = /^([A-Z]+)(\d+)$/.exec(addr);
  if (!sheet || !m) return '';
  const r0 = +m[2], c0 = cell?.c ?? [...m[1]].reduce((n, x) => n * 26 + x.charCodeAt(0) - 64, 0);
  const area = (src) => { try { return refs(parse(src)).filter((x) => (x.sheet ?? sheetName) === sheetName && x.r2 - x.r1 < 5000 && x.c2 - x.c1 < 200); } catch { return []; } };
  const has = (rs, r, c) => rs.some((x) => r >= x.r1 && r <= x.r2 && c >= x.c1 && c <= x.c2);
  const own = f.fix?.find((x) => x.cell === f.cell), was = cell?.f ? area(cell.f) : [], next = own ? area(own.f) : [];
  const rows = new Set([r0]), cols = new Set([c0]);
  const near = (id) => { const x = splitId(id), k = /^([A-Z]+)(\d+)$/.exec(x.addr); if (x.sheet !== sheetName || !k) return; const c = sheet.cells.get(x.addr)?.c; if (rows.size < 12) rows.add(+k[2]); if (c && cols.size < 5) cols.add(c); };
  const gaps = [];
  for (const x of next) for (let r = x.r1; r <= Math.min(x.r2, x.r1 + 4999); r++) for (let c = x.c1; c <= x.c2; c++) if (!has(was, r, c) && was.length) gaps.push([r, c]);
  for (const [r, c] of gaps.slice(0, 4)) { rows.add(r); if (cols.size < 5) cols.add(c); }
  for (const x of [...was, ...next].slice(0, 6)) { rows.add(x.r1); rows.add(x.r2); if (x.r2 > x.r1) { rows.add(x.r1 + 1); rows.add(x.r2 - 1); } if (cols.size < 5) cols.add(x.c1); if (cols.size < 5) cols.add(x.c2); }
  (f.related ?? []).slice(0, 4).forEach(near);
  for (const d of [-1, 1, -2]) if (r0 + d > 0 && r0 + d <= sheet.maxRow && rows.size < 12) rows.add(r0 + d);
  const text = (r, c) => { const x = sheet.cells.get(a1(r, c)); return x && x.f === null && typeof x.v === 'string' && /\p{L}/u.test(x.v); };
  for (let c = c0 - 1; c > 0; c--) if (text(r0, c) || text(r0 - 1, c)) { cols.add(c); break; }
  if (cols.size < 3) for (const d of [-1, 1]) if (c0 + d > 0 && c0 + d <= sheet.maxCol) cols.add(c0 + d);
  let head = null; for (let r = Math.min(...rows) - 1; r > 0 && !head; r--) if (text(r, c0)) head = r;
  if (head) rows.add(head);
  const R = [...rows].sort((a, b) => a - b).slice(-16), C = [...cols].sort((a, b) => Math.abs(a - c0) - Math.abs(b - c0));
  // Phones fit the label and three more columns; keep the ones closest to the cell in question.
  const lab = C.find((c) => c < c0 && text(r0, c)); C.splice(0, C.length, ...new Set([c0, ...(lab ? [lab] : []), ...C]));
  C.length = Math.min(C.length, 4); C.sort((a, b) => a - b);
  const body = []; let last = null;
  for (const r of R) {
    if (last !== null && r > last + 1) body.push(h('tr', { class: 'gap' }, h('td', { colSpan: C.length + 1 }, '⋯')));
    body.push(h('tr', {}, h('th', { scope: 'row' }, String(r)), C.map((c) => {
      const x = sheet.cells.get(a1(r, c)), cls = [];
      if (x && typeof x.v === 'number') cls.push('n');
      if (r === r0 && c === c0) cls.push('bad'); else if (has(was, r, c)) cls.push(next.length && !has(next, r, c) ? 'miss' : 'in-range'); else if (has(next, r, c) && was.length) cls.push('miss');
      return h('td', { class: cls.join(' '), title: x?.f ? `=${x.f}` : '' }, x && x.v !== null ? formatValue(x.v, x.fmt) : '');
    })));
    last = r;
  }
  const left = f.rule === 'range-gap' && gaps.length ? 'Yellow is what the formula reads now. Red is what it leaves out.' : gaps.length ? 'Yellow is read both now and after the fix. Red is where the two differ.' : was.length ? 'Yellow is what the formula reads now.' : '';
  return h('div', {}, h('div', { class: 'sheet' }, h('table', {}, h('thead', {}, h('tr', {}, h('th', {}), C.map((c) => h('th', { scope: 'col' }, colName(c))))), h('tbody', {}, body))), left ? h('p', { class: 'cap' }, left) : '');
}

async function load(file) {
  if (!file) return;
  $('key').replaceChildren(h('p', { class: 'what' }, file.name), h('p', { class: 'now' }, 'Checking…')); $('finds').replaceChildren();
  await new Promise((r) => setTimeout(r, 40));
  try { const bytes = new Uint8Array(await file.arrayBuffer()); open(file.name, readWorkbook(bytes), bytes, null); count('file-checked', true); }
  catch (e) { st = null; $('key').replaceChildren(h('p', { class: 'what' }, file.name), h('p', { class: 'now', style: 'font-size:clamp(32px,8vw,56px)' }, 'Could not read this file'), h('p', { class: 'more' }, e.name === 'WorkbookError' ? e.message : 'Something in it is not supported yet. Try saving it again from Excel as .xlsx.')); console.error(e); }
}
if (KEYS.length > 1) for (const key of KEYS) $('samples').append(h('button', { 'data-key': key, onclick: () => open(TITLES[key], sampleWorkbook(key), null, key) }, TITLES[key]));
$('file').addEventListener('change', (e) => { load(e.target.files[0]); e.target.value = ''; });
addEventListener('dragover', (e) => { e.preventDefault(); document.body.classList.add('drag'); });
addEventListener('dragleave', (e) => { if (!e.relatedTarget) document.body.classList.remove('drag'); });
addEventListener('drop', (e) => { e.preventDefault(); document.body.classList.remove('drag'); load(e.dataTransfer.files[0]); });
open(TITLES[KEYS[0]], sampleWorkbook(KEYS[0]), null, KEYS[0]);
count(location.pathname, false);
