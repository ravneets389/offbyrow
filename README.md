# Offbyrow

**Crash-test a spreadsheet.** Offbyrow finds likely mistakes in an Excel file, recalculates the workbook with each one fixed, and ranks
them by how far your final figures move.

```
$ node bin/offbyrow.js camp.xlsx

  F1 Total for Cost leaves out Ambulance on standby (row 12)  Costs!D13, 78% sure
     Left over (or short) [Summary!B4]: ₹28,210 → ₹9,210, −67%
     fix Costs!D13: =SUM(D4:D12)
  ...
  F1 + F2 fixed: Left over (or short) [Summary!B4]: ₹28,210 → ₹20,710, −27%
```

Other spreadsheet linters tell you a cell looks odd. Offbyrow tells you whether it matters.

- **Private.** Everything runs on your machine, in Node or in the browser. No upload, no account, no AI service.
- **No dependencies.** Plain ES modules, no build step. (`fflate` is vendored for unzipping.)
- **Honest numbers.** An effect is shown only if Offbyrow first reproduced the values Excel saved. Otherwise it says why not.

## Use it

Web app: `node site/build.mjs` builds the website into `dist/`. See [DEPLOY.md](DEPLOY.md) to put it online for free.

Command line (Node 20 or newer):

```
node bin/offbyrow.js budget.xlsx                       # report
node bin/offbyrow.js budget.xlsx --fix repaired.xlsx   # write a repaired copy
node bin/offbyrow.js models/*.xlsx --fail-on 1% --md   # in CI: fail when a mistake moves a final figure by 1% or more
```

As a library: `import { audit } from './src/index.js'; audit(new Uint8Array(bytes)).findings`.

## What it finds

| Rule | Example |
|---|---|
| `range-gap` | the total stops one row short |
| `typed-over` | a number typed over a formula |
| `odd-one-out` | one formula differs from its neighbours |
| `drifted-ref` | a copied formula lost its `$` and slid off the rate cell |
| `text-number` | a number stored as text, skipped by the total |
| `double-count` | a total that includes its own subtotals |
| `blank-ref` | a formula that points at an empty cell |
| `error-value` | the first cell behind a chain of `#REF!` or `#DIV/0!` |

## How well it works

Measured by a benchmark whose author did not see the detector, and the other way round (`bench/`, seed 203). The planted workbooks were freshly
generated for this run, in 15 layouts whose false alarms had guided earlier fixes. The Enron and student files had been browsed while tuning, but never
their answers. EUSES had not been used at all. Share of files where the faulty cell itself was named, at default settings:

| Test set | Files | Found | Findings per file |
|---|---|---|---|
| Realistic workbooks, one planted mistake each | 403 | 84% (80-88) | 0.9 |
| EUSES research corpus, one planted mistake each | 150 | 56% (48-64) | 1.0 |
| Real errors in Enron's own spreadsheets | 26 | 27% (14-46) | 1.5 |
| Student engineering exercises with real errors | 119 | 2% (0-6) | 0.2 |

- **False alarms:** 92% of 60 correct workbooks produced none (0.08 per workbook). A plain "differs from its neighbours" check in the style of
  Excel's own gave 52% and 2.1.
- **Effects:** in the 336 planted cases with a fix, the repaired workbook was fully right every time, confirmed by LibreOffice, and so was every
  figure shown.
- The planted mistakes are ours, so the real corpora are the harder and more telling test. Most errors there are wrong logic or wrong inputs, which
  no pattern check can see. On EUSES, the plain neighbour check finds about as many mistakes (57%), with four times the noise.

Brackets are 95% intervals. The corpora come from
[Metric-based Fault Prediction for Spreadsheets](https://spreadsheet-research.github.io/Metric-based-Fault-Prediction-for-Spreadsheets/) (GPL) and are not
included here.

**A second opinion.** A separate reviewer wrote 50 correct workbooks and planted 40 slips before running the tool once. 2 of the 50 raised a false
alarm, 29 of the 40 slips were found, and 26 of those 29 fixes gave the right total. The three wrong repairs (a `SUMIF` that had lost its `$` twice, and
an overlapping subtotal) were then fixed and are covered by tests. That set has now been used for tuning, so it no longer counts as unseen.

By default `--fix` and the web app apply only fixes at least 70% certain. The rest wait for you to choose them.

## What it cannot do

- Know what you meant. Wrong inputs, wrong logic, and a whole column that is wrong in the same way all look consistent.
- Read `.xls`, `.ods`, `.csv` or password-protected files. Save as `.xlsx` first.
- Recalculate macros, links to other files, or dynamic arrays. Findings still appear, without a measured effect.
- Replace your own check. Open the repaired copy and look before you rely on it. It has been tested with LibreOffice, not yet with Microsoft Excel itself.

## How it works

`src/xlsx.js` reads the file and patches it surgically. `src/formula.js` parses formulas. `src/engine.js` recalculates, and answers "what if this cell
held that formula?" incrementally. `src/detect.js` finds outliers. `src/impact.js` picks the final figures and measures each fix. See
[docs/CONTRACT.md](docs/CONTRACT.md) and [bench/README.md](bench/README.md).

## Contributing

The most useful contribution is a false alarm or a missed mistake, reduced to a small invented workbook. Never attach a real file with private data.

MIT licence.
