// Each guide answers one question people type into a search box. Numbers in the text match the live example on the page.
export const GUIDES = [
  {
    slug: 'excel-total-missing-last-row', sample: 'lastrow', link: 'Excel total is missing the last row',
    title: 'Excel total not including the last row? Here is the fix', h1: 'Excel total is missing the last row',
    description: 'Your SUM stops one row short because its range did not grow when you added a row. How to fix it, how to stop it coming back, and a free checker.',
    lead: 'Your total adds a fixed range, such as B2:B6. When you add a new row under it, that range does not always grow, so the new amount is left out. Excel often shows no warning.',
    steps: ['Click the total and look at the formula, for example <code>=SUM(B2:B6)</code>.', 'Compare it with your list. If the last item is in row 7, the formula is one row short.', 'Change the end of the range: <code>=SUM(B2:B7)</code>, then press Enter.'],
    body: `<h2>Why it happens</h2>
<p>If you insert a row in the middle of the list, Excel stretches the range. If you add one at the very end, just above the total, the new row sits outside the range. Excel sometimes stretches it for you as you type and sometimes does not, which is why the mistake is easy to miss.</p>
<h2>Stop it coming back</h2>
<ul><li><b>Turn the list into a table.</b> Click any cell in it, press Ctrl+T, and total the column by name: <code>=SUM(Table1[Cost])</code>. New rows in the table are always included.</li>
<li><b>Or keep one empty row above the total</b> and include it in the range. Always insert new rows above the empty one.</li></ul>
<h2>Check the start of the range too</h2>
<p>The same thing happens at the top. A total that starts at B3 when the first amount is in B2 is just as wrong and just as quiet.</p>`,
  },
  {
    slug: 'excel-numbers-stored-as-text-not-adding-up', sample: 'astext', link: 'Numbers stored as text are not adding up',
    title: 'Excel numbers stored as text not adding up: how to fix', h1: 'Excel is not adding numbers stored as text',
    description: 'SUM skips numbers that are stored as text, with no error. How to spot them, turn them into real numbers, and check a whole file for free.',
    lead: 'A cell can look like a number and still be text. SUM skips text without an error, so your total comes out too low. It is common in data copied from a website, a PDF or a bank export.',
    steps: ['Look for numbers lined up on the left of the cell, or with a small green triangle in the corner.', 'Select those cells, click the warning sign beside them, and choose <b>Convert to Number</b>.', 'No warning sign? Select the column, then choose <b>Data &gt; Text to Columns &gt; Finish</b>.'],
    body: `<h2>Find out for certain</h2>
<p>Type <code>=ISNUMBER(B4)</code> in an empty cell. FALSE means the value in B4 is text. For a whole column, compare <code>=COUNT(B2:B7)</code>, which counts only numbers, with <code>=COUNTA(B2:B7)</code>, which counts everything. If they differ, something is not a number.</p>
<h2>If converting does nothing</h2>
<p>There may be a hidden space, often from a web page. This removes ordinary and web spaces and turns the result into a number:</p>
<p><code>=VALUE(TRIM(SUBSTITUTE(B4,UNICHAR(160),"")))</code></p>
<h2>Watch the commas and dots</h2>
<p>Text such as 1.234 means one thousand two hundred thirty-four in Germany, and just over one in India or the US. Check a few values by hand before you convert a file from another country.</p>`,
  },
  {
    slug: 'excel-formula-changes-when-copied-down', sample: 'copied', link: 'A formula changes when you copy it down',
    title: 'Excel formula changes when copied down: lock the cell with $', h1: 'Excel formula changes when you copy it down',
    description: 'Copying a formula moves every cell it points to. Lock the one that should stay, such as a tax rate, with a dollar sign. Steps, example and a free checker.',
    lead: 'When you copy a formula down one row, Excel moves every cell in it down one row too. That is right for the price, and wrong for a tax rate that sits in a single cell. A dollar sign keeps that cell in place.',
    steps: ['Click the first formula, for example <code>=B4*B1</code>, where B1 holds the tax rate.', 'Put the cursor on <code>B1</code> and press F4. On a Mac, press Command+T. It becomes <code>$B$1</code>.', 'Press Enter, then copy the corrected formula <code>=B4*$B$1</code> down again.'],
    body: `<h2>What it looks like when it goes wrong</h2>
<p>In the example above, the first row is right. The second row reads an empty cell, so the tax is 0. The third reads a heading, so it shows #VALUE!. The fourth reads another price, so it shows a huge number. Only one of those three looks like an error.</p>
<h2>What the dollar signs mean</h2>
<ul><li><code>B1</code> moves in both directions when copied.</li><li><code>$B$1</code> never moves.</li><li><code>B$1</code> keeps the row and lets the column move.</li><li><code>$B1</code> keeps the column and lets the row move.</li></ul>
<h2>Or give the cell a name</h2>
<p>Click B1, type <code>TaxRate</code> in the box to the left of the formula bar, and press Enter. Then write <code>=B4*TaxRate</code>. A name stays put when you copy it, and the formula is easier to read.</p>`,
  },
  {
    slug: 'excel-subtotal-counted-twice', sample: 'subtotal', link: 'A grand total counts subtotals twice',
    title: 'Excel grand total counting subtotals twice? How to fix it', h1: 'Excel grand total counts subtotals twice',
    description: 'If a SUM covers your items and their subtotals, everything is added twice and the total doubles. The fix with SUBTOTAL, an example and a free checker.',
    lead: 'If your grand total adds the whole column, it adds each item and then adds the subtotals of those same items. The result can be exactly double what it should be.',
    steps: ['Change each subtotal from <code>=SUM(B2:B4)</code> to <code>=SUBTOTAL(9,B2:B4)</code>.', 'Change the grand total to <code>=SUBTOTAL(9,B2:B8)</code>, covering the whole column.', 'That is all. SUBTOTAL skips other SUBTOTAL cells, so nothing is counted twice.'],
    body: `<h2>If you would rather keep SUM</h2>
<p>Add only the subtotals: <code>=B5+B8</code>. It works, but you must remember to add each new section by hand.</p>
<h2>One thing to know about SUBTOTAL</h2>
<p>It ignores rows hidden by a filter. If you filter the list, the total changes to match what is showing. That is often useful, and surprising if you did not expect it.</p>
<h2>A quick way to check</h2>
<p>Select only the item cells, without any subtotals, by holding Ctrl as you click. On a Mac, hold Command. The bar at the bottom of Excel shows their sum. If the grand total is about twice that, subtotals are being counted again.</p>`,
  },
];
