import test from 'node:test';
import assert from 'node:assert/strict';
import { zipSync, unzipSync, strToU8, strFromU8 } from '../src/vendor/fflate.js';
import { spawnSync } from 'node:child_process';
import { mkdtempSync, writeFileSync, existsSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { readWorkbook, patchWorkbook, WorkbookError } from '../src/xlsx.js';

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const rels = (list) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
const ct = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

/** Build a small .xlsx. sheets: { name: sheet body XML }. */
function book(sheets, { strings, styles, workbook, extra = {}, afterSheets = '', state = {} } = {}) {
  const names = Object.keys(sheets), parts = {};
  const wbRels = names.map((_, i) => [`rId${i + 1}`, 'worksheet', `worksheets/sheet${i + 1}.xml`]);
  if (strings) wbRels.push(['rIdS', 'sharedStrings', '/xl/sharedStrings.xml']);
  if (styles) wbRels.push(['rIdT', 'styles', 'styles.xml']);
  if (extra['xl/calcChain.xml']) wbRels.push(['rIdC', 'calcChain', 'calcChain.xml']);
  parts['[Content_Types].xml'] = `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${ct}.sheet.main+xml"/>${names.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${ct}.worksheet+xml"/>`).join('')}${strings ? `<Override PartName="/xl/sharedStrings.xml" ContentType="${ct}.sharedStrings+xml"/>` : ''}${styles ? `<Override PartName="/xl/styles.xml" ContentType="${ct}.styles+xml"/>` : ''}${extra['xl/calcChain.xml'] ? `<Override PartName="/xl/calcChain.xml" ContentType="${ct}.calcChain+xml"/>` : ''}</Types>`;
  parts['_rels/.rels'] = rels([['rId1', 'officeDocument', 'xl/workbook.xml']]);
  parts['xl/workbook.xml'] = workbook ?? `<?xml version="1.0"?><workbook ${NS}><sheets>${names.map((n, i) => `<sheet name="${n}" sheetId="${i + 1}"${state[n] ? ` state="${state[n]}"` : ''} r:id="rId${i + 1}"/>`).join('')}</sheets>${afterSheets}</workbook>`;
  parts['xl/_rels/workbook.xml.rels'] = rels(wbRels);
  if (strings) parts['xl/sharedStrings.xml'] = `<sst ${NS}>${strings}</sst>`;
  if (styles) parts['xl/styles.xml'] = `<styleSheet ${NS}>${styles}</styleSheet>`;
  names.forEach((n, i) => { parts[`xl/worksheets/sheet${i + 1}.xml`] = sheets[n].startsWith('<?') ? sheets[n] : `<worksheet ${NS}>${sheets[n]}</worksheet>`; });
  Object.assign(parts, extra);
  return zipSync(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, typeof v === 'string' ? strToU8(v) : v])));
}
const data = (rows) => `<sheetData>${rows}</sheetData>`;
const cell = (wb, a, s = 0) => wb.sheets[s].cells.get(a);
const sheetXml = (bytes, i = 1) => strFromU8(unzipSync(bytes)[`xl/worksheets/sheet${i}.xml`]);
const fails = (bytes, re) => assert.throws(() => readWorkbook(bytes), (e) => e instanceof WorkbookError && re.test(e.message) || assert.fail(`${e.name}: ${e.message}`));

test('values of every type, strings, entities and escapes', () => {
  const wb = readWorkbook(book({ S: data(`<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1" t="inlineStr"><is><r><t>in</t></r><r><t xml:space="preserve"> line</t></r></is></c></row>
    <row r="2"><c r="A2"><v>1.5E3</v></c><c r="B2" t="b"><v>1</v></c><c r="C2" t="e"><f>1/0</f><v>#DIV/0!</v></c><c r="D2" t="str"><f>"a"&amp;"b"</f><v>ab</v></c><c r="E2" s="0"/><c r="F2" t="d"><v>2024-01-02T12:00:00</v></c><c r="G2" t="str"><f>""</f><v></v></c></row>`) },
  { strings: '<si><t>A &amp; B &#x20AC;&#65;<!-- x --></t></si><si><r><t>ri</t></r><r><rPr><b/></rPr><t>ch</t></r><rPh sb="0" eb="1"><t>NO</t></rPh><phoneticPr fontId="1"/></si><si><t>x_x000D_y_x005F_x0041_<![CDATA[<z>]]></t></si>' }));
  const v = (a) => cell(wb, a).v;
  assert.equal(v('A1'), 'A & B \u20ACA'); assert.equal(v('B1'), 'rich'); assert.equal(v('C1'), 'x\ry_x0041_<z>'); assert.equal(v('D1'), 'in line');
  assert.equal(v('A2'), 1500); assert.equal(v('B2'), true); assert.deepEqual(v('C2'), { error: '#DIV/0!' }); assert.equal(v('D2'), 'ab');
  assert.equal(cell(wb, 'D2').f, '"a"&"b"'); assert.equal(cell(wb, 'E2'), undefined); assert.equal(v('F2'), 45293.5); assert.equal(v('G2'), '');
  assert.equal(wb.sheets[0].maxRow, 2); assert.equal(wb.sheets[0].maxCol, 7);
});

test('prefixed strict XML, missing addresses, absolute targets, hidden and chart sheets, names, formats, merges', () => {
  const strict = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
  const b = zipSync(Object.fromEntries(Object.entries({
    '_rels/.rels': `<Relationships><Relationship Id="a" Type="${strict}/officeDocument" Target="/xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `<x:workbook xmlns:x="http://purl.oclc.org/ooxml/spreadsheetml/main" xmlns:q="${strict}"><x:workbookPr date1904="1"/><x:sheets><x:sheet name="Chart" sheetId="1" q:id="c"/><x:sheet name="A &amp; B" sheetId="2" q:id="s"/><x:sheet name="Hid" sheetId="3" state="veryHidden" q:id="h"/></x:sheets>
      <x:definedNames><x:definedName name="Rate">'A &amp; B'!$B$1</x:definedName><x:definedName name="Loc" localSheetId="2">Hid!$A$1</x:definedName><x:definedName name="_xlnm.Print_Area" localSheetId="1">'A &amp; B'!$A$1</x:definedName><x:definedName name="OnChart" localSheetId="0">1</x:definedName></x:definedNames></x:workbook>`,
    'xl/_rels/workbook.xml.rels': `<Relationships><Relationship Id="c" Type="${strict}/chartsheet" Target="chartsheets/sheet1.xml"/><Relationship Id="s" Type="${strict}/worksheet" Target="/xl/worksheets/my%20sheet.xml"/><Relationship Id="h" Type="${strict}/worksheet" Target="../xl/worksheets/h.xml"/><Relationship Id="t" Type="${strict}/styles" Target="styles.xml"/></Relationships>`,
    'xl/styles.xml': '<x:styleSheet xmlns:x="u"><x:numFmts><x:numFmt numFmtId="164" formatCode="0.0&quot; kg&quot;"/></x:numFmts><x:cellStyleXfs><x:xf numFmtId="9"/></x:cellStyleXfs><x:cellXfs><x:xf numFmtId="0"/><x:xf numFmtId="10"/><x:xf numFmtId="164"/></x:cellXfs></x:styleSheet>',
    'xl/worksheets/my sheet.xml': '<x:worksheet xmlns:x="u"><x:sheetData><x:row><x:c><x:v>1</x:v></x:c><x:c s="1"><x:v>2</x:v></x:c></x:row><x:row r="4"/><x:row><x:c r="C5" s="2"><x:v>3</x:v></x:c><x:c><x:f>C5*2</x:f><x:v>6</x:v></x:c></x:row></x:sheetData><x:mergeCells><x:mergeCell ref="A8:B9"/></x:mergeCells></x:worksheet>',
    'xl/worksheets/h.xml': '<x:worksheet xmlns:x="u"><x:sheetData/></x:worksheet>',
  }).map(([k, v]) => [k, strToU8(v)])));
  const wb = readWorkbook(b), s = wb.sheets[0];
  assert.deepEqual(wb.sheets.map((x) => [x.name, x.hidden, x.path]), [['A & B', false, 'xl/worksheets/my sheet.xml'], ['Hid', true, 'xl/worksheets/h.xml']]);
  assert.equal(wb.date1904, true);
  assert.deepEqual(wb.names, [{ name: 'Rate', ref: "'A & B'!$B$1", sheet: null }, { name: 'Loc', ref: 'Hid!$A$1', sheet: 1 }]);
  assert.deepEqual([...s.cells.keys()], ['A1', 'B1', 'C5', 'D5']);
  assert.deepEqual([cell(wb, 'A1').fmt, cell(wb, 'B1').fmt, cell(wb, 'C5').fmt], [null, '0.00%', '0.0" kg"']);
  assert.equal(cell(wb, 'D5').f, 'C5*2'); assert.deepEqual(s.merges, ['A8:B9']);
  const out = readWorkbook(patchWorkbook(b, [{ cell: 'A & B!D5', f: 'C5*3' }, { cell: 'A & B!B2', f: '1+1' }, { cell: 'Hid!C3', f: '2' }]));
  assert.equal(cell(out, 'D5').f, 'C5*3'); assert.equal(cell(out, 'B2').f, '1+1'); assert.equal(cell(out, 'C3', 1).v, 2); assert.equal(out.sheets[0].cells.size, 5);
});

test('shared, array and data-table formulas', () => {
  const wb = readWorkbook(book({ S: data(`<row r="1"><c r="B1"><f t="shared" si="1"/><v>1</v></c><c r="C1"><f t="shared" ref="B1:C3" si="1">A1 * $A$1+_xlfn.IFNA(Z1,0)</f><v>2</v></c></row>
    <row r="2"><c r="B2"><f t="shared" si="1"/><v>1</v></c><c r="C2"><f t="shared" si="1"/><v>1</v></c><c r="D2"><f t="shared" si="9"/><v>7</v></c></row>
    <row r="3"><c r="A3"><f t="array" ref="A3:A4">B1:B2*2</f><v>2</v></c><c r="E3"><f t="shared" ref="E3:E4" si="2">[1]Data!B3+LOG10($C$1)+Jan:Feb!D3</f><v>0</v></c></row>
    <row r="4"><c r="A4"><v>2</v></c><c r="E4"><f t="shared" si="2"/><v>0</v></c><c r="F4"><f t="dataTable" ref="F4:F5" dt2D="0" r1="A1"/><v>5</v></c></row>`) }));
  assert.equal(cell(wb, 'C1').f, 'A1 * $A$1+_xlfn.IFNA(Z1,0)'); // master verbatim
  assert.equal(cell(wb, 'C2').f, 'A2*$A$1+_xlfn.IFNA(Z2,0)');
  assert.equal(cell(wb, 'B1').f, '#REF!'); // one column left of A
  assert.equal(cell(wb, 'E4').f, '[1]Data!B4+LOG10($C$1)+Jan:Feb!D4'); // external and 3D references move too
  assert.equal(cell(wb, 'A3').arr, 'A3:A4'); assert.equal(cell(wb, 'A4').f, null); assert.equal('arr' in cell(wb, 'C1'), false);
  assert.deepEqual([cell(wb, 'F4').f, cell(wb, 'F4').v], [null, 5]); assert.deepEqual([cell(wb, 'D2').f, cell(wb, 'D2').v], [null, 7]);
  assert.equal(wb.warnings.length, 2);
});

test('hidden rows, filters, tables, and results without a formula', () => {
  const table = '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T_1" displayName="T_1" ref="A1:B4" totalsRowCount="1"><autoFilter ref="A1:B3"><filterColumn colId="1"><customFilters and="1"><customFilter operator="lessThan" val="9"/><customFilter operator="notEqual" val=" "/></customFilters></filterColumn></autoFilter><tableColumns count="2"><tableColumn id="1" name="a_x000a_b"/><tableColumn id="2" name="Q &amp; A"><calculatedColumnFormula>1</calculatedColumnFormula></tableColumn></tableColumns></table>';
  const wb = readWorkbook(book({
    S: `<sheetPr filterMode="1"/>${data('<row r="2" hidden="1"><c r="A2"><v>1</v></c></row><row r="3" hidden="true"/><row r="4" hidden="0"><c r="A4"><v>1</v></c></row>')}<autoFilter ref="A1:C9"><filterColumn colId="2"><filters blank="1"><filter val="x&amp;y"/></filters></filterColumn><filterColumn colId="0" hiddenButton="1"/></autoFilter>`,
    T: `${data('<row r="1"><c r="A1"><v>1</v></c><c r="F4"><f t="dataTable" ref="F4:F5" r1="A1"/><v>5</v></c><c r="G4"><f t="shared" si="9"/><v>7</v></c></row>')}<customSheetViews><customSheetView guid="x"><autoFilter ref="A1:C9"><filterColumn colId="0"><filters><filter val="q"/></filters></filterColumn></autoFilter></customSheetView></customSheetViews><tableParts count="2"><tablePart r:id="rId7"/><tablePart r:id="rId8"/></tableParts>`,
    U: data(''),
  }, { extra: { 'xl/worksheets/_rels/sheet2.xml.rels': rels([['rId7', 'table', '../tables/table1.xml'], ['rId8', 'table', '../tables/missing.xml']]), 'xl/tables/table1.xml': table } }));
  const [S, T, U] = wb.sheets;
  assert.deepEqual([[...S.hiddenRows], S.filtered, S.filters], [[2, 3], true, [{ ref: 'A1:C9', columns: [{ col: 2, active: true, values: ['x&y'], blank: true, custom: null, and: false, other: false }] }]]);
  assert.deepEqual(wb.tables, [{ name: 'T_1', sheet: 1, ref: 'A1:B4', headerRows: 1, totalsRows: 1, columns: ['a\nb', 'Q & A'] }]);
  assert.equal(T.filters.length, 1); assert.deepEqual(T.filters[0].columns[0].custom, [{ op: 'lessThan', val: '9' }, { op: 'notEqual', val: ' ' }]); assert.equal(T.filtered, true);
  assert.deepEqual(T.opaque.map((o) => o.ref), ['F4:F5', 'G4']);
  assert.deepEqual([U.filtered, U.hiddenRows.size, U.filters, U.opaque], [false, 0, [], []]);
  assert.equal(wb.warnings.filter((w) => /table could not be read/.test(w)).length, 1);
});

test('clear messages for files that are not .xlsx', () => {
  const wide = (s) => [...s].flatMap((c) => [c.charCodeAt(0), 0]);
  const ole = (name) => new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, ...new Array(600).fill(0), ...wide(name)]);
  fails(ole('Workbook'), /\.xls\)/); fails(ole('EncryptedPackage'), /password/); fails(new Uint8Array(), /empty/);
  fails(strToU8('a,b\n1,2\n'), /\.csv/); fails(strToU8('<html><table>'), /web page/); fails(new Uint8Array([1, 2, 3, 200, 0, 9]), /not recognised/);
  fails(zipSync({ mimetype: strToU8('application/vnd.oasis.opendocument.spreadsheet'), 'content.xml': strToU8('<a/>') }), /\.ods/);
  fails(zipSync({ 'a.txt': strToU8('hi') }), /no Excel workbook/); fails(book({ S: data('') }).slice(0, 700), /damaged/);
  fails(book({ S: '<sheetData><row r="1"><c r="A1"><v>1</v>' }, {}).slice(), /./);
  fails(book({ S: `<?xml version="1.0"?><worksheet><sheetData><row r="1"><c r="A1"><v>1</v>` }), /damaged/);
  const bomb = book({ S: data('') }), dv = new DataView(bomb.buffer, bomb.byteOffset);
  for (let i = 0; i < bomb.length - 46; i++) if (dv.getUint32(i, true) === 0x02014b50) dv.setUint32(i + 24, 0x7fffffff, true);
  fails(bomb, /300 MB/);
});

const CHAIN = {
  strings: '<si><t>txt</t></si>',
  styles: '<fonts count="1"><font/></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="2" applyNumberFormat="1"/></cellXfs>',
  afterSheets: '<definedNames><definedName name="N">First!$A$1</definedName></definedNames><extLst><ext uri="x"/></extLst>',
};
// C is a shared-formula column; D4 -> Second!A1 -> Second!B1 is a chain over two sheets.
const chainBook = (opt = {}) => book({
  First: `<dimension ref="A1:D4"/>${data(`<row r="1" spans="1:4"><c r="A1" s="1"><v>10</v></c><c r="C1"><f t="shared" ref="C1:C3" si="0">A1*2</f><v>20</v></c><c r="D1" t="s"><v>0</v></c></row>
    <row r="2" spans="1:4"><c r="A2"><v>20</v></c><c r="C2"><f t="shared" si="0"/><v>40</v></c></row><row r="3"><c r="A3"><v>30</v></c><c r="C3"><f t="shared" si="0"/><v>60</v></c></row>
    <row r="4"><c r="C4"><f>SUM(C1:C3)</f><v>120</v></c><c r="D4"><f>C4</f><v>120</v></c></row>`)}<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>`,
  Second: data('<row r="1"><c r="A1"><f>First!D4+1</f><v>121</v></c><c r="B1" t="str"><f>"T"&amp;A1</f><v>T121</v></c></row>'),
}, { ...CHAIN, ...opt });

test('patching a shared master, a child, typed cells and absent cells', () => {
  const src = chainBook(), out = patchWorkbook(src, [
    { cell: 'First!C1', f: '=A1*3' }, { cell: 'First!A1', f: 'IF(1<2,"a&b",N)' }, { cell: 'First!D1', f: 'IFNA(1,2)' },
    { cell: 'First!B1', f: '1+1' }, { cell: 'First!F1', f: '1+2' }, { cell: 'First!B3', f: '1+3' }, { cell: 'First!E9', f: '1+4' }, { cell: 'First!A7', f: '1+5' }]);
  const wb = readWorkbook(out), xml = sheetXml(out);
  assert.deepEqual(['A1', 'B1', 'C1', 'D1', 'F1', 'C2', 'B3', 'C3', 'A7', 'E9'].map((a) => cell(wb, a).f),
    ['IF(1<2,"a&b",N)', '1+1', 'A1*3', '_xlfn.IFNA(1,2)', '1+2', 'A2*2', '1+3', 'A3*2', '1+5', '1+4']);
  assert.equal(cell(wb, 'A1').fmt, '0.00'); assert.match(xml, /<c r="A1" s="1"><f>IF\(1&lt;2,"a&amp;b",N\)<\/f><\/c>/);
  assert.doesNotMatch(xml, /shared/); assert.match(xml, /<dimension ref="A1:F9"\/>/);
  const order = [...xml.matchAll(/<c r="([A-Z]+)(\d+)"/g)].map((m) => +m[2] * 100 + m[1].charCodeAt(0));
  assert.deepEqual(order, [...order].sort((a, b) => a - b));
  const before = unzipSync(src), after = unzipSync(out);
  assert.deepEqual(Object.keys(after), Object.keys(before));
  for (const k of Object.keys(before)) if (!/sheet\d|workbook\.xml$/.test(k)) assert.deepEqual(after[k], before[k], k);
  assert.match(strFromU8(after['xl/workbook.xml']), /<\/definedNames><calcPr fullCalcOnLoad="1"\/><extLst>/);
  const child = readWorkbook(patchWorkbook(src, [{ cell: 'First!C2', f: 'A2*9' }]));
  assert.deepEqual(['C1', 'C2', 'C3'].map((a) => cell(child, a).f), ['A1*2', 'A2*9', 'A3*2']);
});

test('saved results: cleared without values, rewritten with values', () => {
  const src = chainBook(), edits = [{ cell: 'First!C1', f: 'A1*3' }];
  const none = readWorkbook(patchWorkbook(src, edits));
  for (const s of none.sheets) for (const c of s.cells.values()) if (c.f) assert.equal(c.v, null);
  assert.equal(cell(none, 'A1').v, 10);
  const values = new Map([['First!C1', 30], ['First!C4', { error: '#N/A' }], ['First!D4', undefined], ['Second!A1', true], ['Second!B1', ' <_x0041_>\r'], ['First!A1', 99], ['First!Z99', 1], ['Gone!A1', 1]]);
  const out = patchWorkbook(src, edits, { values }), wb = readWorkbook(out);
  assert.equal(cell(wb, 'C1').v, 30); assert.deepEqual(cell(wb, 'C4').v, { error: '#N/A' }); assert.deepEqual([cell(wb, 'D4').v, cell(wb, 'D4').f], [null, 'C4']);
  assert.equal(cell(wb, 'A1', 1).v, true); assert.equal(cell(wb, 'B1', 1).v, ' <_x0041_>\r'); assert.equal(cell(wb, 'A1').v, 10); assert.equal(cell(wb, 'C2').v, 40); assert.equal(cell(wb, 'Z99'), undefined);
  assert.match(sheetXml(out, 2), /<c r="A1" t="b"><f>First!D4\+1<\/f><v>1<\/v><\/c>/);
  // An edited cell missing from values is unchanged; a shared-string index must not leak into a formula result.
  const kept = patchWorkbook(src, [{ cell: 'First!D1', f: '"txt"' }, { cell: 'First!A2', f: '10+10' }], { values: new Map() });
  assert.match(sheetXml(kept), /<c r="D1" t="str"><f>"txt"<\/f><v>txt<\/v>/); assert.match(sheetXml(kept), /<c r="A2"><f>10\+10<\/f><v>20<\/v>/);
  assert.equal(sheetXml(kept, 2), sheetXml(src, 2));
});

test('cells whose formula is missing from the file keep their saved value', () => {
  const src = book({ S: data('<row r="1"><c r="A1"><f/><v>5</v></c><c r="B1"><f t="shared" si="4"/><v>6</v></c><c r="C1"><f>A1+B1</f><v>11</v></c></row>') });
  const wb = readWorkbook(patchWorkbook(src, [{ cell: 'S!D1', f: 'C1' }]));
  assert.deepEqual(['A1', 'B1', 'C1', 'D1'].map((a) => cell(wb, a).v), [5, 6, null, null]);
});

test('a bare number becomes a number cell, and calcChain goes only when a formula goes', () => {
  const src = chainBook({ extra: { 'xl/calcChain.xml': `<calcChain ${NS}><c r="C4" i="1"/><c r="D4"/></calcChain>` } });
  const a = patchWorkbook(src, [{ cell: 'First!D1', f: '11500' }]);
  assert.match(sheetXml(a), /<c r="D1"><v>11500<\/v><\/c>/); assert.ok(unzipSync(a)['xl/calcChain.xml']);
  const z = unzipSync(patchWorkbook(src, [{ cell: 'First!C4', f: '-1.5' }]));
  assert.equal(z['xl/calcChain.xml'], undefined);
  assert.doesNotMatch(strFromU8(z['[Content_Types].xml']) + strFromU8(z['xl/_rels/workbook.xml.rels']), /calcChain/);
  assert.match(strFromU8(z['xl/worksheets/sheet1.xml']), /<c r="C4"><v>-1.5<\/v><\/c>/);
});

test('a Node Buffer works and the input is never modified', () => {
  const buf = Buffer.from(chainBook()), copy = Uint8Array.from(buf);
  patchWorkbook(buf, [{ cell: 'First!C1', f: 'A1*3' }]);
  assert.deepEqual(Uint8Array.from(buf), copy);
  assert.equal(cell(readWorkbook(patchWorkbook(buf, [{ cell: 'First!C1', f: '1' }])), 'C1').v, 1);
});

test('refuses edits that would break the file', () => {
  const src = book({ S: data('<row r="1"><c r="A1"><f t="array" ref="A1:A2">B1:B2</f><v>1</v></c><c r="C1"><f t="dataTable" ref="C1:C2" r1="B1"/><v>1</v></c></row><row r="2"><c r="A2"><v>1</v></c></row>') });
  const bad = (c, f, re) => assert.throws(() => patchWorkbook(src, [{ cell: c, f }]), (e) => e instanceof WorkbookError && re.test(e.message));
  bad('S!A2', '1+1', /array formula in A1/); bad('S!A1', '5', /array formula/); bad('S!C2', '1+1', /data table/); bad('S!B1', 'SUM(', /not valid/); bad('X!A1', '1', /no worksheet/); bad('S!7', '1', /cell address/);
  const out = patchWorkbook(src, [{ cell: 'S!A1', f: 'B1:B2*2' }]), wb = readWorkbook(out);
  assert.deepEqual([cell(wb, 'A1').f, cell(wb, 'A1').arr, cell(wb, 'A2')], ['B1:B2*2', 'A1:A2', undefined]);
});

test('100k cells read in under 2 s', () => {
  let rows = '';
  for (let r = 1; r <= 5000; r++) { rows += `<row r="${r}">`; for (let c = 0; c < 20; c++) { const a = String.fromCharCode(65 + c) + r; rows += c % 2 ? `<c r="${a}" s="0"><f t="shared"${r === 1 ? ` ref="${a}:${a.slice(0, 1)}5000"` : ''} si="${c}"${r === 1 ? `>${String.fromCharCode(64 + c)}1*2</f>` : '/>'}<v>${r * 2}</v></c>` : `<c r="${a}"><v>${r}</v></c>`; } rows += '</row>'; }
  const b = book({ S: data(rows) }), t = performance.now(), wb = readWorkbook(b), ms = performance.now() - t;
  assert.equal(wb.sheets[0].cells.size, 100000); assert.equal(cell(wb, 'B5000').f, 'A5000*2'); assert.ok(ms < 2000, `${ms} ms`);
});

// ---- LibreOffice as an independent reader. Skipped where it is not installed.
const hasOffice = spawnSync('soffice', ['--version'], { timeout: 30000 }).status === 0 && spawnSync('python3', ['-c', 'import openpyxl']).status === 0;
test('LibreOffice opens patched files and shows the new results downstream', { skip: !hasOffice && 'needs soffice and openpyxl' }, () => {
  const dir = mkdtempSync(join(tmpdir(), 'offbyrow-'));
  try {
    const edits = [{ cell: 'First!C1', f: 'A1*3' }]; // the shared master: C1 20 -> 30, C2 and C3 must stay 40 and 60
    const values = new Map([['First!C1', 30], ['First!C4', 130], ['First!D4', 130], ['Second!A1', 131], ['Second!B1', 'T131']]);
    const files = { none: patchWorkbook(chainBook(), edits), given: patchWorkbook(chainBook(), edits, { values }), number: patchWorkbook(chainBook(), [{ cell: 'First!C1', f: '30' }]) };
    const py = 'import sys,json,openpyxl\nw=openpyxl.load_workbook(sys.argv[1],data_only=True)\nf,s=w["First"],w["Second"]\nprint(json.dumps([f["C1"].value,f["C2"].value,f["C3"].value,f["C4"].value,f["D4"].value,s["A1"].value,s["B1"].value]))';
    const read = (p) => JSON.parse(spawnSync('python3', ['-I', '-c', py, p], { encoding: 'utf8' }).stdout.split('\n').find((l) => /^\[[^a-z]/.test(l)));
    const want = [30, 40, 60, 130, 130, 131, 'T131'];
    for (const [name, bytes] of Object.entries(files)) {
      const p = join(dir, `${name}.xlsx`), out = join(dir, 'out');
      writeFileSync(p, bytes);
      spawnSync('soffice', [`-env:UserInstallation=file://${dir}/profile`, '--headless', '--convert-to', 'xlsx', '--outdir', out, p], { timeout: 60000 });
      assert.ok(existsSync(join(out, `${name}.xlsx`)), `LibreOffice could not convert ${name}`);
      assert.deepEqual(read(join(out, `${name}.xlsx`)), want, name);
      if (name === 'given') assert.deepEqual(read(p), want, 'saved values, no recalculation');
    }
  } finally { rmSync(dir, { recursive: true, force: true }); }
});
