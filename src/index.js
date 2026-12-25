import { readWorkbook, patchWorkbook, WorkbookError } from './xlsx.js';
import { Engine } from './engine.js';
import { detect } from './detect.js';
import { finalFigures, measure, headline, severity, labelOf, splitId } from './impact.js';
import { formatValue, formatPct } from './format.js';

export { readWorkbook, patchWorkbook, WorkbookError, Engine, detect, finalFigures, measure, labelOf, splitId, formatValue, formatPct };

/** Findings at or above this confidence are shown by default and counted in the combined result. */
export const SHOW = 0.5;
/** Only fixes at least this certain are switched on by themselves. The rest wait for a person to decide. */
export const AUTO = 0.7;
const MAX_MEASURED = 400;

/** Merge the fixes of several findings; the first finding to claim a cell wins. */
export function mergeFixes(findings) {
  const by = new Map();
  for (const f of findings) for (const e of f.fix ?? []) if (!by.has(e.cell)) by.set(e.cell, e);
  return [...by.values()];
}

/** A repaired copy of the file. Cells downstream of a fix get their recalculated value, so every viewer shows the new totals. */
export function repair(bytes, report, findings) {
  const { engine } = report, edits = mergeFixes(findings);
  const { trusted } = engine.baseline(), after = engine.whatIf(edits), values = new Map(after);
  // Never write a number we could not have reproduced: undefined clears the saved value, and Excel recalculates it on open.
  for (const { cell } of edits) for (const id of engine.dependentsDeep(cell)) if (!trusted.has(id) || after.untrusted?.has(id)) values.set(id, undefined);
  for (const id of engine.opaque?.() ?? []) values.set(id, undefined);
  return patchWorkbook(bytes, edits, { values });
}

/**
 * Audit an .xlsx file.
 * @param {Uint8Array} bytes
 */
export function audit(bytes) {
  const workbook = readWorkbook(bytes);
  return auditWorkbook(workbook);
}

export function auditWorkbook(workbook) {
  const engine = new Engine(workbook);
  const { trusted, untrusted } = engine.baseline();
  const figures = finalFigures(workbook, engine);
  let formulas = 0, cells = 0;
  for (const s of workbook.sheets) for (const c of s.cells.values()) { cells++; if (c.f !== null) formulas++; }

  const findings = detect(workbook, engine).sort((a, b) => b.confidence - a.confidence);
  findings.forEach((f, i) => {
    f.impact = i < MAX_MEASURED ? measure(engine, figures, f.fix) : { status: 'unmeasured', reason: 'Too many findings to test each one.' };
    f.severity = severity(f);
  });
  findings.sort((a, b) => b.severity - a.severity || b.confidence - a.confidence);
  findings.forEach((f, i) => { f.id = `F${i + 1}`; });

  const shown = findings.filter((f) => f.confidence >= SHOW && f.fix), sure = shown.filter((f) => f.confidence >= AUTO);
  const all = sure.length ? sure : shown;
  return {
    workbook, engine, figures, findings,
    // One result for the fixes that are on by default (or, when none is certain enough, for all that are shown).
    combined: all.length ? { ...headline(engine, figures, shown, mergeFixes(all)), findings: all.map((f) => f.id) } : null,
    // Final figures we could not recalculate. Their numbers may be wrong too, so the user must be told.
    unreliable: figures.filter((o) => !o.trusted && !o.hidden),
    stats: { sheets: workbook.sheets.length, cells, formulas, reproduced: trusted.size, notReproduced: untrusted.size },
    warnings: workbook.warnings,
  };
}

/** The part of a report that survives JSON. */
export function toJSON(report, file) {
  const { findings, combined, stats, warnings, figures, unreliable } = report;
  return { file, stats, warnings, combined, notRecalculated: unreliable.length, finalFigures: figures.slice(0, 10).map(({ cell, label, value, trusted }) => ({ cell, label, value, trusted })), findings };
}
