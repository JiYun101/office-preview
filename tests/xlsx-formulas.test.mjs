import test from 'node:test';
import assert from 'node:assert/strict';
import { buildXlsx, makeZip } from '../scripts/generate-fixtures.mjs';
import { readZip } from '../src/containers/zip.js';
import { parseOoxml } from '../src/parsers/ooxml.js';
import { formatSpreadsheetValue } from '../src/spreadsheet-format.js';

async function workbook(rows, hiddenRows, definitions = '', date1904 = false) {
  const parts = await readZip(buildXlsx());
  const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const sheet = data => `<worksheet xmlns="${ns}"><sheetData>${data}</sheetData></worksheet>`;
  parts.set('xl/worksheets/sheet1.xml', sheet(rows));
  parts.set('xl/styles.xml', `<styleSheet xmlns="${ns}">
    <numFmts count="2"><numFmt numFmtId="164" formatCode="0.0"/><numFmt numFmtId="165" formatCode="0.0%"/></numFmts>
    <cellXfs count="3"><xf numFmtId="0"/><xf numFmtId="164"/><xf numFmtId="165"/></cellXfs>
  </styleSheet>`);
  let xml = new TextDecoder().decode(parts.get('xl/workbook.xml'));
  if (date1904) xml = xml.replace('<sheets>', '<workbookPr date1904="1"/><sheets>');
  if (hiddenRows) {
    xml = xml.replace('name="说明"', 'name="销售 数据" state="hidden"');
    parts.set('xl/worksheets/sheet2.xml', sheet(hiddenRows));
  }
  parts.set('xl/workbook.xml', xml.replace('</sheets>', '</sheets>' + definitions));
  return parseOoxml(makeZip(Object.fromEntries(parts)), 'xlsx');
}

test('XLSX fills missing and empty numeric caches before applying amount and percentage formats', async () => {
  const { sheets } = await workbook(`
    <row r="2"><c r="B2" s="1"><v>120</v></c><c r="C2" s="2"><f>B2/$B$4</f><v/></c></row>
    <row r="3"><c r="B3" s="1"><v>80</v></c><c r="C3" s="2"><f>B3/$B$4</f></c></row>
    <row r="4"><c r="B4" s="1"><f>SUM(B2:B3)</f><v></v></c><c r="C4" s="2"><f>SUM(C2:C3)</f></c></row>`);
  const { rows } = sheets[0];
  assert.equal(rows[3][1].formula, 'SUM(B2:B3)');
  assert.equal(rows[1][2].formula, 'B2/$B$4');
  assert.equal(rows[3][1].value, 200);
  const display = cell => formatSpreadsheetValue(cell.value, cell.style.format);
  assert.deepEqual(rows.slice(1).map(row => row.slice(1).map(display)), [
    ['120.0', '60.0%'], ['80.0', '40.0%'], ['200.0', '100.0%'],
  ]);
});

test('XLSX calculates conditional totals and lookups using a hidden sheet without displaying it', async () => {
  const { sheets } = await workbook(`
    <row r="1">
      <c r="A1"><f>SUMIFS('销售 数据'!B1:B3,'销售 数据'!A1:A3,"华东",'销售 数据'!B1:B3,"&gt;50")</f></c>
      <c r="B1"><f>IF(A1&gt;100,INDEX('销售 数据'!B1:B3,MATCH("华南",'销售 数据'!A1:A3,0)),0)</f></c>
    </row>`, `
    <row r="1"><c r="A1" t="inlineStr"><is><t>华东</t></is></c><c r="B1"><v>120</v></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>华南</t></is></c><c r="B2"><f>B1-40</f></c></row>
    <row r="3"><c r="A3" t="inlineStr"><is><t>华东</t></is></c><c r="B3"><v>30</v></c></row>`);
  assert.deepEqual(sheets.map(sheet => sheet.name), ['产品清单']);
  assert.deepEqual(sheets[0].rows[0].map(cell => cell.value), [120, 80]);
});

test('XLSX evaluates statistics, finance, calendar and text expressions', async () => {
  const { sheets } = await workbook(`<row r="1">
    <c r="A1"><f>STDEV(2,4,6)</f></c>
    <c r="B1"><f>ROUND(FV(10%,2,0,-100),2)</f></c>
    <c r="C1"><f>DAY(EOMONTH(DATE(2024,2,1),0))</f></c>
    <c r="D1"><f>UPPER(LEFT("preview",3))&amp;"-"&amp;C1</f></c>
  </row>`);
  assert.deepEqual(sheets[0].rows[0].map(cell => cell.value), [2, 121, 29, 'PRE-29']);
});

test('XLSX takes saved results as inputs, preserves falsy caches and never executes text as formulas', async () => {
  const { sheets } = await workbook(`<row r="1">
    <c r="A1"><f>10+20</f><v>0</v></c>
    <c r="B1" t="b"><f>1=1</f><v>0</v></c>
    <c r="C1" t="str"><f>"stale"</f><v/></c>
    <c r="D1" t="inlineStr"><is><t>=1+2</t></is></c>
    <c r="E1"><f>A1+IF(B1,100,1)+LEN(C1)</f></c>
    <c r="F1"><f>LEN(D1)</f></c>
  </row>`);
  assert.deepEqual(sheets[0].rows[0].map(cell => cell.value), [0, false, '', '=1+2', 1, 4]);
});

test('XLSX resolves shared formulas, named ranges and modern Excel function prefixes', async () => {
  const { sheets } = await workbook(`
    <row r="1"><c r="A1"><v>120</v></c><c r="B1"><f t="shared" si="0" ref="B1:B2">A1/$A$3</f><v>0.6</v></c></row>
    <row r="2"><c r="A2"><v>80</v></c><c r="B2"><f t="shared" si="0"/><v/></c></row>
    <row r="3"><c r="A3"><f>SUM(Amounts)</f></c><c r="B3"><f>_xlfn.XLOOKUP(80,Amounts,B1:B2)</f></c></row>
    <row r="4"><c r="A4"><f>_xlfn.LET(_xlpm.x,B3,_xlpm.x*100)</f></c></row>`, null,
    '<definedNames><definedName name="Amounts">产品清单!$A$1:$A$2</definedName></definedNames>');
  assert.equal(sheets[0].rows[1][1].formula, 'A2/$A$3');
  assert.deepEqual(sheets[0].rows.map(row => row.map(c => c.value)), [[120, 0.6], [80, 0.4], [200, 0.4], [40]]);
});

test('XLSX spills arrays into blank cells, preserves styles and respects occupied cells', async () => {
  const { sheets } = await workbook(`
    <row r="1"><c r="A1"><f t="array" ref="A1:C2">_xlfn.SEQUENCE(2,3)</f></c><c r="B1" s="1"/></row>
    <row r="3"><c r="A3"><f>SUM(A1:C2)</f></c></row>
    <row r="4"><c r="A4"><f>SEQUENCE(1,2)</f></c><c r="B4"><v>123</v></c></row>`);
  const rows = sheets[0].rows;
  assert.deepEqual(rows.map(row => row.map(c => c.value)), [[1, 2, 3], [4, 5, 6], [21], ['#SPILL!', 123]]);
  assert.equal(rows[0][1].style.format, '0.0');
});

test('XLSX isolates broken references, circular formulas, errors and unknown functions', async () => {
  const { sheets, warnings } = await workbook(`<row r="1">
    <c r="A1"><f>1/0</f></c><c r="B1"><f>B1+1</f></c><c r="C1"><f>UNKNOWN(1)</f></c>
    <c r="D1" t="e"><v>#N/A</v></c><c r="E1"><f>IFNA(D1,42)</f></c>
    <c r="F1"><f>'[1]External'!A1</f></c><c r="G1"><f>IFERROR(A1,17)</f></c>
    <c r="H1"><f t="shared" si="1"/></c><c r="I1"><f>SUM(H1,5)</f></c>
  </row>`);
  const [row] = sheets[0].rows;
  assert.deepEqual(row.map(c => c.value), ['#DIV/0!', '#CIRC!', '#NAME?', '#N/A', 42, '#REF!', 17, '', '#N/A']);
  assert.equal(row[7].formulaUnavailable, true);
  assert.ok(warnings.some(text => text.includes('公式返回错误')));
});

test('XLSX preserves small and large numbers and does not round a loan payment to display precision', async () => {
  const { sheets } = await workbook(`<row r="1">
    <c r="A1"><f>1E-100</f></c><c r="B1"><f>3.21E+117</f></c>
    <c r="C1"><f>PMT(0.05/12,360,500000)</f></c><c r="D1"><f>DATE(2024,2,29)</f></c>
  </row>`);
  const [small, large, payment, date] = sheets[0].rows[0].map(c => c.value);
  assert.equal(small, 1e-100);
  assert.equal(large, 3.21e117);
  assert.ok(Math.abs(payment + 2684.10811506) < 1e-8);
  assert.equal(date, 45351);
});

test('XLSX skips unsupported 1904 calendar calculations and oversized spills without losing ordinary formulas', async () => {
  const { sheets, warnings } = await workbook(`<row r="1">
    <c r="A1"><f>DATE(2024,2,29)</f></c>
    <c r="B1"><f>SUM(3,4)</f></c>
    <c r="C1"><f>SEQUENCE(1,1024)</f></c>
  </row>`, null, '', true);
  const [row] = sheets[0].rows;
  assert.equal(row.length, 3);
  assert.equal(row[0].formulaUnavailable, true);
  assert.equal(row[1].value, 7);
  assert.equal(row[2].formulaUnavailable, true);
  assert.ok(warnings.some(text => text.includes('1904')));
  assert.ok(warnings.some(text => text.includes('数组公式')));
});
