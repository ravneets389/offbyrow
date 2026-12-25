// Scores Offbyrow and two naive baselines. Rules: bench/README.md. Options: --oracle, --only=synthetic|enron|info1|euses, --jobs=N, --synthetic=<dir>, --out=<file>
import { spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { Worker, isMainThread, parentPort } from 'node:worker_threads';
import { loadReal } from './real.js';

const HERE = dirname(fileURLToPath(import.meta.url)), SRC = join(HERE, '../src'), OUT = join(HERE, 'out');
const SYN = process.argv.find((a) => a.startsWith('--synthetic='))?.slice(12) ?? join(OUT, 'synthetic');
const SHOW = 0.5, TIMEOUT = 60000;

// ------------------------------------------------------------------ worker: one file at a time
const load = async (m) => (existsSync(join(SRC, m)) ? import(pathToFileURL(join(SRC, m))) : null);

async function tool() {
  const x = await load('xlsx.js');
  if (!x) return null;
  const missing = ['engine.js', 'detect.js'].filter((m) => !existsSync(join(SRC, m)));
  if (missing.length) return { x, missing };
  if (existsSync(join(SRC, 'index.js')) && existsSync(join(SRC, 'impact.js'))) return { x, run: (await load('index.js')).audit, mode: 'audit()' };
  const { Engine } = await load('engine.js'), { detect } = await load('detect.js');
  return { x, mode: 'readWorkbook + Engine + detect (no impact)', run: (bytes) => {
    const workbook = x.readWorkbook(bytes), engine = new Engine(workbook);
    return { workbook, engine, findings: detect(workbook, engine).sort((a, b) => b.confidence - a.confidence) };
  } };
}

function baselines(workbook, F) {
  const naive = [], agree = [], hit = (cell) => ({ rule: 'baseline', cell, related: [], confidence: 1, fix: null });
  for (const s of workbook.sheets) {
    const forms = new Map();
    for (const [addr, c] of s.cells) {
      if (c.f !== null) { let t; try { t = F.toR1C1(F.parse(c.f), c.r, c.c); } catch { t = `?${c.f}`; } forms.set(addr, t); } else if (typeof c.v === 'number') forms.set(addr, '#number');
    }
    for (const [addr, me] of [...forms].sort((a, b) => { const p = s.cells.get(a[0]), q = s.cells.get(b[0]); return p.r - q.r || p.c - q.c; })) {
      const { r, c } = s.cells.get(addr); let n = false, g = false;
      for (const [dr, dc] of [[1, 0], [0, 1]]) {
        if (r <= dr || c <= dc) continue;
        const a = forms.get(F.a1(r - dr, c - dc)), b = forms.get(F.a1(r + dr, c + dc));
        if (a === undefined || b === undefined || a === me || b === me) continue;
        n = true; if (a === b && a !== '#number') g = true;
      }
      if (n) naive.push(hit(`${s.name}!${addr}`));
      if (g) agree.push(hit(`${s.name}!${addr}`));
    }
  }
  return { naive, agree };
}

const isErr = (v) => v !== null && typeof v === 'object';
const same = (a, b) => (typeof a === 'number' && typeof b === 'number' ? Math.abs(a - b) <= 1e-6 * Math.max(1e-3, Math.abs(a), Math.abs(b))
  : isErr(a) && isErr(b) ? a.error === b.error : (a ?? '') === (b ?? ''));
const norm = (id) => { const i = id.lastIndexOf('!'); return id.slice(0, i + 1) + id.slice(i + 1).replace(/\$/g, '').toUpperCase(); };
const pinpoints = (f, T) => T.has(norm(f.cell)) || (f.fix ?? []).some((e) => T.has(norm(e.cell)));
const touches = (f, T) => pinpoints(f, T) || (f.related ?? []).some((c) => T.has(norm(c)));

function judgeFix(res, findings, c, x) {
  const T = new Set([...c.faulty, ...(c.accept ?? [])].map(norm)), f = findings.find((q) => q.confidence >= SHOW && q.fix?.length && pinpoints(q, T));
  if (!f) return null;
  const clean = x.readWorkbook(readFileSync(c.base)), after = res.engine.whatIf(f.fix.map(({ cell, f }) => ({ cell, f }))), truth = new Map(), before = new Map();
  for (const [wb, map] of [[clean, truth], [res.workbook, before]]) for (const s of wb.sheets) for (const [a, q] of s.cells) map.set(`${s.name}!${a}`, q);
  const val = (id) => (after.has(id) ? after.get(id) : before.get(id)?.v), wrong = [...truth].filter(([id, q]) => q.f !== null && !same(val(id), q.v)).map(([id]) => id);
  const i = f.impact, out = { rule: f.rule, fix: f.fix, impact: i?.status ?? 'none', reason: i?.reason, repaired: !wrong.length, wrong: wrong.slice(0, 5) };
  if (c.moves_key) out.key = Object.entries(c.key_outputs).every(([id, v]) => same(val(id), v));
  if (i?.status === 'measured' && !i.latent && i.cell) { out.claim = same(i.after, truth.get(i.cell)?.v); out.claimed = { cell: i.cell, before: i.before, after: i.after, truth: truth.get(i.cell)?.v }; }
  if (i?.latent) out.latent = true;
  return out;
}

if (!isMainThread) {
  const t = await tool(), F = await load('formula.js');
  parentPort.postMessage({ ready: true, mode: t?.mode, missing: t ? t.missing ?? [] : ['xlsx.js'] });
  parentPort.on('message', (c) => {
    const out = { tools: {} };
    let bytes = readFileSync(c.file), wb = null;
    try { wb = t.x.readWorkbook(bytes); Object.assign(out.tools, baselines(wb, F)); } catch (e) { out.readError = String(e?.message ?? e); }
    if (t.run) {
      const t0 = performance.now();
      try {
        const res = t.run(bytes), findings = res.findings;
        out.ms = performance.now() - t0; out.stats = res.stats;
        out.tools.offbyrow = findings.map((f) => ({ rule: f.rule, cell: f.cell, related: f.related ?? [], confidence: f.confidence, fix: f.fix?.map((e) => ({ cell: e.cell, f: e.f })) ?? null, impact: f.impact?.status }));
        if (c.base) try { out.judged = judgeFix(res, findings, c, t.x); } catch (e) { out.judged = { crashed: String(e?.stack ?? e).slice(0, 400) }; }
      } catch (e) { out.error = String(e?.stack ?? e).slice(0, 400); }
    }
    parentPort.postMessage(out);
  });
}

// ------------------------------------------------------------------ main thread
const wilson = (k, n) => {
  if (!n) return null;
  const z = 1.959964, p = k / n, d = 1 + z * z / n, m = (p + z * z / (2 * n)) / d, h = z * Math.sqrt(p * (1 - p) / n + z * z / (4 * n * n)) / d;
  return [Math.max(0, m - h), Math.min(1, m + h)];
};
const rate = (k, n) => ({ k, n, p: n ? k / n : null, ci: wilson(k, n) });
const pc = (x) => `${(100 * x).toFixed(0)}`;
const show = (r) => (r.n ? `${pc(r.p)}% [${pc(r.ci[0])}-${pc(r.ci[1])}]` : '-');
const table = (rows) => { const w = rows[0].map((_, i) => Math.max(...rows.map((r) => String(r[i]).length))); return rows.map((r) => r.map((x, i) => (i ? String(x).padStart(w[i]) : String(x).padEnd(w[i]))).join('  ')).join('\n'); };

async function runAll(cases, jobs) {
  const results = new Array(cases.length); let next = 0, info = null;
  const spawn = () => new Promise((ok, no) => { const w = new Worker(fileURLToPath(import.meta.url), { resourceLimits: { maxOldGenerationSizeMb: 3000 } }); w.once('message', (m) => { info = m; ok(w); }); w.once('error', no); });
  async function lane() {
    let w = await spawn();
    if (info.missing.includes('xlsx.js')) { await w.terminate(); return; }
    while (next < cases.length) {
      const i = next++;
      results[i] = await new Promise((ok) => {
        const done = (r) => { clearTimeout(timer); w.removeAllListeners('message'); w.removeAllListeners('error'); w.removeAllListeners('exit'); ok(r); };
        const timer = setTimeout(() => done({ tools: {}, error: `timeout after ${TIMEOUT / 1000} s`, dead: true }), TIMEOUT);
        w.once('message', done); w.once('error', (e) => done({ tools: {}, error: `worker died: ${e.message}`, dead: true })); w.once('exit', () => done({ tools: {}, error: 'worker exited', dead: true }));
        w.postMessage(cases[i]);
      });
      if (results[i].dead) { await w.terminate(); w = await spawn(); }
      if (process.stderr.isTTY) process.stderr.write(`\r${next}/${cases.length} `);
    }
    await w.terminate();
  }
  await Promise.all(Array.from({ length: jobs }, lane));
  return { results, info };
}

function score(cases, results, name) {
  const by = {}, clean = { files: 0, failed: 0, zero: 0, zeroAny: 0, alarms: 0, alarmsAny: 0, rules: {}, list: [] };
  const extra = { files: 0, shown: 0 };
  cases.forEach((c, i) => {
    const r = results[i], list = r?.tools?.[name];
    if (c.kind === 'clean') {
      if (!list) { clean.failed++; return; }
      const s = list.filter((f) => f.confidence >= SHOW);
      clean.files++; clean.alarms += s.length; clean.alarmsAny += list.length; clean.zero += !s.length; clean.zeroAny += !list.length;
      for (const f of s) clean.rules[f.rule] = (clean.rules[f.rule] ?? 0) + 1;
      if (s.length) clean.list.push({ id: c.id, cells: s.map((f) => `${f.rule} ${f.cell} ${f.confidence.toFixed(2)}`) });
      return;
    }
    const T = new Set([...c.faulty, ...(c.accept ?? [])].map(norm)), s = (list ?? []).filter((f) => f.confidence >= SHOW), any = list ?? [];
    const row = { hit: s.some((f) => touches(f, T)), pin: s.some((f) => pinpoints(f, T)), top3: s.slice(0, 3).some((f) => touches(f, T)), top3pin: s.slice(0, 3).some((f) => pinpoints(f, T)), any: any.some((f) => touches(f, T)), anyPin: any.some((f) => pinpoints(f, T)) };
    extra.files++; extra.shown += s.filter((f) => !touches(f, T)).length;
    for (const g of [`${c.corpus}`, `${c.corpus}: ${c.type}`]) {
      const b = (by[g] ??= { n: 0, hit: 0, pin: 0, top3: 0, top3pin: 0, any: 0, anyPin: 0, findings: 0, failed: 0 });
      b.n++; b.findings += s.length; b.failed += !list; for (const k in row) b[k] += row[k];
    }
  });
  const recall = Object.fromEntries(Object.entries(by).map(([g, b]) => [g, { n: b.n, failed: b.failed, findingsPerFile: b.findings / b.n, pinpoint: rate(b.pin, b.n), hit: rate(b.hit, b.n), top3: rate(b.top3, b.n), top3pinpoint: rate(b.top3pin, b.n), anyConfidence: rate(b.any, b.n), anyPinpoint: rate(b.anyPin, b.n) }]));
  return { recall, clean: { ...clean, perWorkbook: clean.alarms / clean.files, perWorkbookAny: clean.alarmsAny / clean.files, zeroShown: rate(clean.zero, clean.files), zeroAtAnyConfidence: rate(clean.zeroAny, clean.files) }, extraPerFaultyFile: extra.shown / extra.files };
}

async function main() {
  const arg = (n) => process.argv.find((a) => a.startsWith(`--${n}=`))?.split('=')[1], only = arg('only'), cases = [], notes = [];
  if (existsSync(join(SYN, 'truth.json'))) for (const c of JSON.parse(readFileSync(join(SYN, 'truth.json'), 'utf8')).cases) cases.push({ ...c, corpus: 'synthetic', type: c.fault, file: join(SYN, c.file), base: c.base && join(SYN, c.base) });
  else notes.push('No synthetic files. Run: python3 -I bench/make_synthetic.py');
  const real = loadReal();
  if (real) cases.push(...real.cases.map((c) => ({ ...c, kind: 'faulty' }))); else notes.push('No real corpora. Run: node bench/real.js --prepare');
  const use = cases.filter((c) => !only || c.corpus === only), { results, info } = await runAll(use, +(arg('jobs') ?? 2));
  if (info.missing.includes('xlsx.js')) { console.log('src/xlsx.js does not exist yet, nothing can be scored. When it, engine.js and detect.js exist, run: node bench/run.js --oracle'); return; }
  const tools = info.missing.length ? ['naive', 'agree'] : ['offbyrow', 'naive', 'agree'];
  if (info.missing.length) notes.push(`Missing ${info.missing.join(', ')}: baselines only. When they exist, run: node bench/run.js --oracle`);
  const report = { when: new Date().toISOString(), mode: info.mode ?? null, notes, tools: {} };
  for (const t of tools) report.tools[t] = score(use, results, t);

  for (const t of tools) {
    const { recall, clean, extraPerFaultyFile } = report.tools[t];
    console.log(`\n== ${t}${t === 'offbyrow' ? ` via ${info.mode}` : ''}\n`);
    console.log(table([['faults, share of files found', 'files', 'pinpoint', 'hit', 'pinpoint in top 3', 'hit in top 3', 'hit, any conf.', 'findings/file', 'failed'],
      ...Object.keys(recall).sort((a, b) => a.localeCompare(b)).map((g) => { const r = recall[g]; return [g.includes(': ') ? `  ${g.split(': ').slice(1).join(': ')}` : g, r.n, show(r.pinpoint), show(r.hit), show(r.top3pinpoint), show(r.top3), show(r.anyConfidence), r.findingsPerFile.toFixed(1), r.failed]; })]));
    if (clean.files) console.log(`\nclean workbooks: ${clean.files} (${clean.failed} failed)\n  false alarms per workbook      ${clean.perWorkbook.toFixed(2)} at >= 0.5, ${clean.perWorkbookAny.toFixed(2)} at any confidence\n  workbooks with zero findings   ${show(clean.zeroShown)} at >= 0.5, ${show(clean.zeroAtAnyConfidence)} at any confidence\n  by rule                        ${JSON.stringify(clean.rules)}`);
    console.log(`extra findings per faulty file: ${extraPerFaultyFile.toFixed(2)}`);
  }

  if (tools[0] === 'offbyrow') {
    const j = use.map((c, i) => ({ c, j: results[i].judged })).filter((x) => x.j), ok = j.filter((x) => !x.j.crashed), claim = ok.filter((x) => 'claim' in x.j), key = ok.filter((x) => 'key' in x.j);
    if (process.argv.includes('--oracle') && ok.length) {
      const input = JSON.stringify(ok.map(({ c, j: q }) => ({ id: c.id, file: c.file, base: c.base, fix: q.fix, keys: c.key_outputs })));
      const r = spawnSync('python3', ['-I', '-W', 'ignore', join(HERE, 'oracle.py')], { input, encoding: 'utf8', maxBuffer: 1 << 28 }), line = r.stdout?.split('\n').find((l) => l.startsWith('RESULT '));
      if (line) { const o = JSON.parse(line.slice(7)); for (const x of ok) x.j.oracle = o[x.c.id]; } else notes.push(`oracle failed: ${r.stderr?.slice(-500)}`);
    }
    const orc = ok.filter((x) => x.j.oracle), count = (l, f) => rate(l.filter(f).length, l.length);
    report.impact = { judged: j.length, crashed: j.length - ok.length, unmeasured: ok.filter((x) => x.j.impact === 'unmeasured').length, latent: ok.filter((x) => x.j.latent).length,
      repaired: count(ok, (x) => x.j.repaired), key: count(key, (x) => x.j.key), claim: count(claim, (x) => x.j.claim),
      oracleRepaired: orc.length ? count(orc, (x) => x.j.oracle.repaired) : null, oracleKey: orc.length ? count(orc.filter((x) => x.c.moves_key), (x) => x.j.oracle.key) : null,
      engineDisagreesWithOracle: orc.filter((x) => x.j.oracle.repaired !== x.j.repaired).map((x) => x.c.id), wrongClaims: claim.filter((x) => !x.j.claim).map((x) => ({ id: x.c.id, ...x.j.claimed })), badFixes: ok.filter((x) => !x.j.repaired).map((x) => ({ id: x.c.id, fault: x.c.fault, rule: x.j.rule, fix: x.j.fix, correct: x.c.correct })) };
    const m = report.impact, line = (t, r) => r && console.log(`  ${t.padEnd(52)} ${show(r)}  (${r.k} of ${r.n})`);
    console.log(`\n== fixes and impact, synthetic faults that were pinpointed with a fix: ${j.length}`);
    line('workbook fully repaired by the fix', m.repaired); line('  same, recalculated by LibreOffice', m.oracleRepaired); line('key output right after the fix', m.key); line('  same, recalculated by LibreOffice', m.oracleKey); line('figure shown to the user is the true value', m.claim);
    console.log(`  impact withheld: ${m.unmeasured}, latent: ${m.latent}, crashed: ${m.crashed}`);
    const ms = results.map((r) => r.ms).filter((x) => x !== undefined).sort((a, b) => a - b), q = (p) => ms[Math.min(ms.length - 1, Math.floor(p * ms.length))] | 0;
    report.time = { median: q(.5), p95: q(.95), max: q(1) }; console.log(`\ntime per file: median ${q(.5)} ms, 95th percentile ${q(.95)} ms, slowest ${q(1)} ms`);
  }
  report.failures = use.map((c, i) => ({ corpus: c.corpus, id: c.id, error: results[i].error ?? results[i].readError })).filter((x) => x.error);
  if (report.failures.length) console.log(`\nfailed files (${report.failures.length}), counted as misses:\n${report.failures.slice(0, 15).map((f) => `  ${f.corpus} ${f.id}: ${f.error.split('\n')[0]}`).join('\n')}`);
  for (const n of notes) console.log(`\nnote: ${n}`);
  report.cases = use.map((c, i) => ({ corpus: c.corpus, id: c.id, kind: c.kind, type: c.type, faulty: c.faulty?.slice(0, 20), ms: results[i].ms, stats: results[i].stats, judged: results[i].judged, findings: results[i].tools.offbyrow }));
  mkdirSync(OUT, { recursive: true }); const to = arg('out') ?? join(OUT, 'results.json'); writeFileSync(to, JSON.stringify(report, null, 1));
  console.log(`\nwritten: ${to}`);
}
if (isMainThread && process.argv[1] === fileURLToPath(import.meta.url)) await main();
