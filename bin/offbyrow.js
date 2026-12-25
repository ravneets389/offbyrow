#!/usr/bin/env node
import { readFileSync, writeFileSync, statSync, realpathSync } from 'node:fs';
import { parseArgs } from 'node:util';
import { audit, toJSON, repair, formatValue, formatPct, SHOW, AUTO } from '../src/index.js';

const HELP = `offbyrow: find spreadsheet mistakes and measure what each one does to your totals

  offbyrow <file.xlsx ...> [options]

  --all              also show low-confidence findings
  --json             machine-readable output
  --md               Markdown, for pull requests
  --fix <out.xlsx>   write a repaired copy (one input file; the original is never changed)
  --only <F1,F3>     with --fix, apply exactly these findings (default: those at least 70% certain)
  --fail-on <x>      exit 1 when a mistake moves a final figure by at least x, e.g. 1% (default: any)
  --no-fail          always exit 0 when the file could be read

  Exit codes: 0 clean, 1 mistakes found, 2 could not run`;

let o, files;
try {
  ({ values: o, positionals: files } = parseArgs({ allowPositionals: true, options: {
    all: { type: 'boolean' }, json: { type: 'boolean' }, md: { type: 'boolean' }, fix: { type: 'string' }, only: { type: 'string' },
    'fail-on': { type: 'string' }, 'no-fail': { type: 'boolean' }, help: { type: 'boolean', short: 'h' }, version: { type: 'boolean' } } }));
} catch (e) { console.error(e.message); process.exit(2); }
if (o.version) { console.log(JSON.parse(readFileSync(new URL('../package.json', import.meta.url))).version); process.exit(0); }
if (o.help || !files.length) { console.log(HELP); process.exit(o.help ? 0 : 2); }
if (o.fix && files.length > 1) { console.error('--fix takes exactly one input file.'); process.exit(2); }
if (o.fix && sameFile(files[0], o.fix)) { console.error('--fix must write to a different file.'); process.exit(2); }
function sameFile(a, b) {
  try { const x = statSync(a), y = statSync(b); return (x.ino !== 0 && x.ino === y.ino && x.dev === y.dev) || realpathSync(a) === realpathSync(b); } catch { return false; }
}
const threshold = o['fail-on'] === undefined || o['fail-on'] === 'any' ? null : Number(o['fail-on'].replace('%', '')) / 100;
if (Number.isNaN(threshold)) { console.error('--fail-on expects a percentage such as 1%.'); process.exit(2); }

const tty = process.stdout.isTTY && !process.env.NO_COLOR;
const paint = (n) => (s) => (tty ? `\x1b[${n}m${s}\x1b[0m` : s);
const bold = paint(1), dim = paint(2), red = paint(31), green = paint(32);
let failed = false, broken = false;
const json = [];

for (const file of files) {
  let bytes, rep;
  try { bytes = new Uint8Array(readFileSync(file)); rep = audit(bytes); }
  catch (e) { broken = true; console.error(`${file}: ${e.name === 'WorkbookError' || e.code ? e.message : e.stack}`); continue; }
  const list = rep.findings.filter((f) => o.all || f.confidence >= SHOW);
  const counts = (f) => f.confidence >= SHOW && (threshold === null || (f.impact.status === 'measured' && !f.impact.latent && (f.impact.pct === null || Math.abs(f.impact.pct) >= threshold)));
  if (rep.findings.some(counts)) failed = true;
  if (o.json) json.push(toJSON(rep, file)); else (o.md ? markdown : text)(file, rep, list);
  if (o.fix) {
    const ids = o.only?.split(',').map((s) => s.trim().toUpperCase()).filter(Boolean);
    const unknown = ids?.filter((id) => !rep.findings.some((f) => f.id === id && f.fix)) ?? [];
    const chosen = rep.findings.filter((f) => f.fix && (ids ? ids.includes(f.id) : f.confidence >= AUTO));
    if (unknown.length) { broken = true; console.error(`No fix available for ${unknown.join(', ')}. Nothing was written.`); }
    else if (!chosen.length) console.error(`No fix is certain enough to apply by itself, so no file was written. Choose with --only F1,F2.`);
    else try {
      writeFileSync(o.fix, repair(bytes, rep, chosen));
      console.error(`Wrote ${o.fix} with ${chosen.length} fix${chosen.length === 1 ? '' : 'es'}. Open it and check before you rely on it.`);
    } catch (e) { broken = true; console.error(`Could not write ${o.fix}: ${e.message}`); }
  }
}
if (o.json) console.log(JSON.stringify(files.length === 1 ? json[0] ?? null : json, null, 2));
process.exitCode = broken ? 2 : failed && !o['no-fail'] ? 1 : 0;

function effect(i) {
  if (i.status !== 'measured') return `effect not measured: ${i.reason}`;
  if (i.latent) return 'no effect on today\'s numbers, but it will go wrong when inputs change';
  const more = i.figuresMoved > 1 ? ` (and ${i.figuresMoved - 1} other final figure${i.figuresMoved > 2 ? 's' : ''})` : '';
  return `${i.label ? `${i.label} ` : ''}[${i.cell}]: ${formatValue(i.before, i.fmt)} → ${formatValue(i.after, i.fmt)}${i.pct === null ? '' : `, ${formatPct(i.pct)}`}${more}`;
}
function text(file, rep, list) {
  const s = rep.stats;
  console.log(`\n${bold(file)}  ${dim(`${s.sheets} sheet${s.sheets === 1 ? '' : 's'}, ${s.formulas} formula${s.formulas === 1 ? '' : 's'}, ${s.reproduced} recalculated exactly`)}`);
  if (!list.length) console.log(green('  No likely mistakes found.') + dim(' That is not proof there are none.'));
  for (const f of list) {
    console.log(`\n  ${bold(f.id)} ${red(f.title)}  ${dim(`${f.cell}, ${Math.round(f.confidence * 100)}% sure`)}`);
    console.log(`     ${f.detail}`);
    console.log(`     ${bold(effect(f.impact))}`);
    for (const e of (f.fix ?? []).slice(0, 3)) console.log(dim(`     fix ${e.cell}: =${e.f}`));
    if ((f.fix?.length ?? 0) > 3) console.log(dim(`     ...and ${f.fix.length - 3} more cells`));
  }
  const hidden = rep.findings.length - list.length;
  if (hidden > 0) console.log(dim(`\n  ${hidden} low-confidence finding${hidden === 1 ? '' : 's'} hidden. Use --all to see them.`));
  if (rep.combined?.findings.length > 1 && rep.combined.status === 'measured' && !rep.combined.latent) console.log(`\n  ${bold(`${rep.combined.findings.join(' + ')} fixed:`)} ${effect(rep.combined)}`);
  if (rep.unreliable.length) console.log(dim(`\n  ${rep.unreliable.length} final figure${rep.unreliable.length === 1 ? '' : 's'} could not be recalculated (${rep.unreliable.slice(0, 3).map((u) => u.cell).join(', ')}${rep.unreliable.length > 3 ? ', ...' : ''}), so effects there are not shown.`));
  for (const w of rep.warnings) console.log(dim(`  note: ${w}`));
}
function markdown(file, rep, list) {
  const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/[\\|`*_~[\]]/g, (c) => `&#${c.charCodeAt(0)};`).replace(/\s+/g, ' ');
  console.log(`### ${esc(file)}\n`);
  if (!list.length) return console.log('No likely mistakes found.\n');
  console.log('| | Mistake | Cell | Effect when fixed |\n|---|---|---|---|');
  for (const f of list) console.log(`| ${f.id} | ${esc(f.title)} | ${esc(f.cell)} | ${esc(effect(f.impact))} |`);
  console.log();
}
