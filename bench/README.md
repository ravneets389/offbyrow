# Benchmark

Independent measurement of Offbyrow. The author of this directory did not read `src/detect.js` or its tests, and the author of the
detector did not read this directory. The matching rules below were written on 2026-12-26 **before any detector result was seen**.
If they ever change, results before and after are not comparable, and the change must be listed under "Changes" at the bottom.

## Run

```
python3 -I bench/make_synthetic.py     # writes bench/out/synthetic/{*.xlsx,truth.json}; needs openpyxl and soffice; ~2 min
node bench/real.js --prepare           # unzips and converts the research corpora into /home/claude/corpus/bench
node bench/run.js                      # scores everything, prints tables, writes bench/out/results.json
node bench/run.js --oracle             # also applies every suggested fix and recalculates with LibreOffice
```

Once anyone has tuned the detector after looking at `results.json`, the default files are no longer a fair test. Use a fresh seed, which
changes the numbers, table contents and fault positions (but not the 15 layouts):

```
python3 -I bench/make_synthetic.py --seed 8 --out bench/out/seed8
node bench/run.js --only=synthetic --synthetic=bench/out/seed8 --out=bench/out/results-seed8.json --oracle
```

`OFFBYROW_CORPUS` overrides the corpus location. The corpora are GPL research data and are never copied into this repo.

## Matching rules

A *case* is one workbook with a set `F` of cells known to be faulty. A *finding* names `cell`, `related[]` and `fix[].cell`.

1. **Hit.** A finding hits a case when its `cell`, any `fix[].cell`, or any `related[]` cell is in `F`. This is the "recall" column.
2. **Pinpoint.** Stricter: only `cell` or `fix[].cell` count, not `related`. Because a finding may list many related cells, a hit
   through `related` alone can be an accident (the finding may even blame a healthy neighbour), so both numbers are always shown side by
   side and pinpoint is the one to quote when only one is quoted.
3. **One fault, several cells.** If one mistake spans several cells (a rate reference that slides down a whole column) `F` holds all of
   them and one hit is enough. For `lost_anchor` the first formula of the column also counts: its value is right, but it is where the `$`
   is missing. No other neighbours, inputs or downstream cells count, for any fault type.
4. **Rule names are not checked.** Pointing at the right cell under a different rule name still counts. The rule is recorded in the output.
5. **Recall is per file**, never per cell: a file with 300 faulty cells weighs as much as a file with one.
6. **Thresholds.** Reported at confidence >= 0.5 (what the product shows by default) and at any confidence.
7. **Top 3.** The hit must be among the first three findings, in the order the product returns them, after the 0.5 filter.
8. **Crashes and timeouts** (60 s per file) count as misses, and are listed. They count as neither clean nor alarmed in the clean set, and
   are reported beside it.
9. **False alarms** are findings on the clean synthetic workbooks. Everything there is correct by construction, so every finding is false.
   *Extra findings* on faulty synthetic files are those that hit nothing, i.e. noise shown beside the real mistake.
   The real corpora have no clean files: an unlabelled finding there may be a real unlabelled error, so it is counted
   ("findings per file") but not called a false alarm.
10. **Fix and impact accuracy** (synthetic only). Over cases with a pinpointing finding at >= 0.5 that has a fix; the first such finding
    in product order is judged.
    - *workbook repaired*: after applying the fix, every formula cell of the workbook equals the clean version (relative 1e-6).
    - *key output right*: after applying the fix, every declared key output equals its true value. Only cases where the fault moved a key
      output count, otherwise a useless fix would score.
      Both are measured with `Engine.whatIf`, and with `--oracle` by editing the file and recalculating it in LibreOffice, which shares no
      code with this project.
    - *claimed figure right*: when `impact.status` is `measured` and not latent, `impact.after` equals the value of `impact.cell` in the clean
      version of the same workbook (relative 1e-6). This is the very number shown to the user.
    - Findings with `unmeasured` impact are counted and left out of the denominator of the last figure.
11. Intervals are 95% Wilson. Synthetic faulty files share base workbooks (about 7 faults per base), so the files are not fully
    independent and the true uncertainty is wider than those intervals.

## Data

- **Synthetic**: 15 families x 4 variants = 60 clean workbooks, and copies with exactly one injected fault. A fault is kept only if
  LibreOffice shows that it changes a value. Faults that would show an error somewhere are rejected, except `lost_anchor`, where that is what
  really happens (`visible_error` in truth.json). These are our own idea of realistic mistakes, so treat them as the friendlier test.
- **enron**: 26 real workbooks with errors found in the Enron e-mail archive (Schmitz and Jannach). Several are errors of logic or
  omission that no pattern check can see. They stay in the denominator.
- **info1**: 119 student workbooks with real mistakes on one engineering exercise. Many are wrong physics or wrong typed inputs. They stay in too.
- **euses**: 150 workbooks from the EUSES corpus with one seeded mutation each (operators below), one per base workbook, picked by hash.
  AOR arithmetic operator, ROR relational operator, CRP changed constant, RFR changed reference, CRR changed range, CRS shrunk range,
  FFR changed function, FRC formula replaced by a constant (as the formula `=4`).

`node bench/real.js --verify` diffs each EUSES mutant against its original: in all 147 files that openpyxl could open, the labelled cell is
the only one that differs, and its value differs too. The label format and its quirks are documented at the top of `real.js`.

## Baselines

- `naive`: flag every cell whose R1C1 form differs from both vertical neighbours, or from both horizontal neighbours. All typed numbers
  share one form. Text and empty cells are not neighbours, so an axis is checked only when both neighbours hold a number or a formula.
  A cell is flagged only if it or one of the two neighbours is a formula (always true when the forms differ).
- `agree`: as above, and the two neighbours must also be formulas that agree with each other. Close to Excel's own "Inconsistent formula"
  green triangle.

Baseline findings are ordered by sheet, row, column, with confidence 1 and no fix.

## Changes

- 2026-12-26, before any detector result was seen: rule 10 tightened (whole-workbook check added; key outputs only where the fault moved one).
