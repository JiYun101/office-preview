import test from 'node:test';
import assert from 'node:assert/strict';
import { buildXlsx, makeZip } from '../scripts/generate-fixtures.mjs';
import { readZip } from '../src/containers/zip.js';
import { parseOoxml } from '../src/parsers/ooxml.js';

const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const drawing = 'http://schemas.openxmlformats.org/drawingml/2006';
const rels = items => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`;
const chart = (plot, title = '', legend = '') => `<c:chartSpace xmlns:c="${drawing}/chart" xmlns:a="${drawing}/main">
  <c:chart>${title}<c:plotArea>${plot}</c:plotArea>${legend}</c:chart></c:chartSpace>`;

async function workbook(charts, secondSheetRows = '') {
  const parts = await readZip(buildXlsx());
  const sheet = (rows, extra = '') => `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${r}">
    <sheetViews><sheetView showGridLines="0"/></sheetViews><sheetData>${rows}</sheetData>${extra}</worksheet>`;
  parts.set('xl/worksheets/sheet1.xml', sheet(`
    <row r="1"><c r="A1" t="inlineStr"><is><t>门店</t></is></c><c r="B1" t="inlineStr"><is><t>销售额</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>团购</t></is></c></row>`, '<drawing r:id="drawing"/>'));
  parts.set('xl/workbook.xml', new TextDecoder().decode(parts.get('xl/workbook.xml')).replace('name="说明"', `name="店'铺 数据"`));
  parts.set('xl/worksheets/sheet2.xml', sheet(secondSheetRows));
  parts.set('xl/worksheets/_rels/sheet1.xml.rels', rels(
    `<Relationship Id="drawing" Type="${r}/drawing" Target="../drawings/drawing1.xml"/>`));

  const anchors = [], links = [];
  for (const [i, source] of charts.entries()) {
    const from = `<xdr:from><xdr:col>6</xdr:col><xdr:colOff>19050</xdr:colOff><xdr:row>${17 + i * 16}</xdr:row><xdr:rowOff>9525</xdr:rowOff></xdr:from>`;
    const frame = `<xdr:graphicFrame><a:graphic><a:graphicData uri="${drawing}/chart"><c:chart r:id="plot${i}"/></a:graphicData></a:graphic></xdr:graphicFrame>`;
    anchors.push(i === 0
      ? `<xdr:oneCellAnchor>${from}<xdr:ext cx="6096000" cy="4000500"/>${frame}<xdr:clientData/></xdr:oneCellAnchor>`
      : `<xdr:twoCellAnchor>${from}<xdr:to><xdr:col>13</xdr:col><xdr:colOff>28575</xdr:colOff><xdr:row>${32 + i * 16}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>${frame}<xdr:clientData/></xdr:twoCellAnchor>`);
    const target = source === null ? 'TargetMode="External" Target="https://example.invalid/chart.xml"' : `Target="../charts/plot${i}.xml"`;
    links.push(`<Relationship Id="plot${i}" Type="${r}/chart" ${target}/>`);
    if (source !== null) parts.set(`xl/charts/plot${i}.xml`, source);
  }
  parts.set('xl/drawings/drawing1.xml', `<xdr:wsDr xmlns:xdr="${drawing}/spreadsheetDrawing" xmlns:a="${drawing}/main" xmlns:c="${drawing}/chart" xmlns:r="${r}">${anchors.join('')}</xdr:wsDr>`);
  parts.set('xl/drawings/_rels/drawing1.xml.rels', rels(links.join('')));
  return parseOoxml(makeZip(Object.fromEntries(parts)), 'xlsx');
}

test('XLSX resolves uncached pie chart references after calculating a later worksheet', async () => {
  const pie = chart(`<c:pieChart><c:ser>
    <c:tx><c:strRef><c:f>产品清单!$B$1</c:f></c:strRef></c:tx>
    <c:dPt><c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="EA580C"/></a:solidFill></c:spPr></c:dPt>
    <c:cat><c:strRef><c:f>产品清单!$A$1:$A$2</c:f></c:strRef></c:cat>
    <c:val><c:numRef><c:f>'店''铺 数据'!$B$1:$B$2</c:f></c:numRef></c:val>
  </c:ser><c:dLbls><c:showPercent val="1"/></c:dLbls></c:pieChart>`,
  '<c:title><c:tx><c:rich><a:p><a:r><a:t>渠道</a:t></a:r><a:r><a:t>占比</a:t></a:r></a:p></c:rich></c:tx></c:title>',
  '<c:legend><c:legendPos val="r"/></c:legend>');
  const { sheets, warnings } = await workbook([pie], `
    <row r="1"><c r="B1"><v>62</v></c></row>
    <row r="2"><c r="B2"><f>100-B1</f></c></row>`);
  assert.equal(sheets[1].rows[1][1].value, 38);
  assert.equal(sheets[0].showGridLines, false);
  assert.equal(sheets[0].charts?.length, 1);
  const [plot] = sheets[0].charts;
  assert.equal(plot.type, 'pie');
  assert.equal(plot.title, '渠道占比');
  assert.equal(plot.legend, 'r');
  assert.deepEqual(plot.anchor.from, { col: 6, row: 17, x: 2, y: 1 });
  assert.equal(plot.anchor.width, 640);
  assert.equal(plot.anchor.height, 420);
  assert.deepEqual(plot.categories, ['门店', '团购']);
  assert.equal(plot.series[0].name, '销售额');
  assert.deepEqual(plot.series[0].values, [62, 38]);
  assert.equal(plot.series[0].showPercent, true);
  assert.equal(plot.series[0].colors[1], '#EA580C');
  assert.ok(!warnings.some(message => message.includes('图表、图片、批注绘图尚未显示')));
});

test('XLSX skips hidden data points without shifting cached labels and point colors', async () => {
  const pie = chart(`<c:pieChart><c:ser>
    <c:dPt><c:idx val="2"/><c:spPr><a:solidFill><a:srgbClr val="15803D"/></a:solidFill></c:spPr></c:dPt>
    <c:cat><c:strRef><c:f>'店''铺 数据'!A1:A3</c:f><c:strCache><c:ptCount val="3"/>
      <c:pt idx="0"><c:v>甲</c:v></c:pt><c:pt idx="1"><c:v>乙</c:v></c:pt><c:pt idx="2"><c:v>丙</c:v></c:pt>
    </c:strCache></c:strRef></c:cat>
    <c:val><c:numRef><c:f>'店''铺 数据'!B1:B3</c:f></c:numRef></c:val>
  </c:ser></c:pieChart>`);
  const { sheets } = await workbook([pie], `
    <row r="1"><c r="B1"><v>10</v></c></row>
    <row r="2" hidden="1"><c r="B2"><v>20</v></c></row>
    <row r="3"><c r="B3"><v>30</v></c></row>`);
  const [plot] = sheets[0].charts;
  assert.deepEqual(plot.categories, ['甲', '丙']);
  assert.deepEqual(plot.series[0].values, [10, 30]);
  assert.equal(plot.series[0].colors[1], '#15803D');
});

const literal = `<c:ser><c:tx><c:v>净额</c:v></c:tx>
  <c:val><c:numLit><c:ptCount val="2"/><c:pt idx="1"><c:v>-7</c:v></c:pt><c:pt idx="0"><c:v>0</c:v></c:pt></c:numLit></c:val></c:ser>`;

test('XLSX distinguishes columns and horizontal bars and keeps indexed cache gaps', async () => {
  const column = chart(`<c:barChart><c:barDir val="col"/><c:ser>
    <c:spPr><a:solidFill><a:srgbClr val="15803D"/></a:solidFill></c:spPr>
    <c:cat><c:strLit><c:ptCount val="3"/><c:pt idx="2"><c:v>丙</c:v></c:pt><c:pt idx="0"><c:v>甲</c:v></c:pt><c:pt idx="1"><c:v>乙</c:v></c:pt></c:strLit></c:cat>
    <c:val><c:numRef><c:f>历史!$B$1:$B$3</c:f><c:numCache><c:ptCount val="3"/><c:pt idx="2"><c:v>4</c:v></c:pt><c:pt idx="0"><c:v>12</c:v></c:pt></c:numCache></c:numRef></c:val>
  </c:ser></c:barChart>`);
  const bar = chart(`<c:barChart><c:barDir val="bar"/>${literal}</c:barChart>`);
  const { sheets } = await workbook([column, bar]);
  assert.equal(sheets[0].charts?.length, 2);
  const [vertical, horizontal] = sheets[0].charts;
  assert.equal(vertical.type, 'column');
  assert.deepEqual(vertical.categories, ['甲', '乙', '丙']);
  assert.deepEqual(vertical.series[0].values, [12, null, 4]);
  assert.equal(vertical.series[0].color, '#15803D');
  assert.equal(horizontal.type, 'bar');
  assert.equal(horizontal.legend, null);
  assert.deepEqual(horizontal.anchor.to, { col: 13, row: 48, x: 3, y: 0 });
  assert.deepEqual(horizontal.series[0].values, [0, -7]);
});

test('XLSX skips malformed, unsupported and external charts without losing cells or a sibling line chart', async () => {
  const { sheets, warnings } = await workbook([
    '<broken>', chart(`<c:surface3DChart>${literal}</c:surface3DChart>`), null, chart(`<c:lineChart>${literal}</c:lineChart>`),
  ]);
  assert.equal(sheets[0].rows[0][0].value, '门店');
  assert.deepEqual(sheets[0].charts?.map(plot => plot.type), ['line']);
  assert.deepEqual(sheets[0].charts[0].series[0].values, [0, -7]);
  assert.ok(warnings.some(message => message.includes('外部')));
  assert.ok(warnings.some(message => message.includes('图表')));
});

test('XLSX keeps stacked groups and matches secondary axes by ID, independent of plot order', async () => {
  const combined = chart(`<c:lineChart>${literal}<c:axId val="3"/><c:axId val="4"/></c:lineChart>
    <c:barChart><c:barDir val="col"/><c:grouping val="stacked"/>${literal}${literal}
      <c:gapWidth val="95%"/><c:axId val="1"/><c:axId val="2"/></c:barChart>
    <c:valAx><c:axId val="4"/><c:scaling><c:min val="0"/><c:max val="1"/></c:scaling>
      <c:axPos val="r"/><c:numFmt formatCode="0%"/><c:majorUnit val="0.2"/></c:valAx>
    <c:valAx><c:axId val="2"/><c:axPos val="l"/><c:numFmt formatCode="#,##0"/></c:valAx>`);
  const area = chart(`<c:areaChart><c:grouping val="percentStacked"/>${literal}${literal}</c:areaChart>`);
  const radar = chart(`<c:radarChart><c:radarStyle val="filled"/>${literal}</c:radarChart>`);
  const { sheets } = await workbook([combined, area, radar]);
  const [combo, filled, web] = sheets[0].charts;
  assert.deepEqual(combo.series.map(s => [s.type, s.axis, s.groupIndex, s.grouping]), [
    ['line', 1, 0, 'standard'], ['column', 0, 1, 'stacked'], ['column', 0, 1, 'stacked'],
  ]);
  assert.equal(combo.series[1].gapWidth, 95);
  assert.equal(combo.axes[0].format, '#,##0');
  assert.deepEqual(combo.axes[1], { min: 0, max: 1, majorUnit: 0.2, title: '', format: '0%' });
  assert.equal(filled.type, 'area');
  assert.equal(filled.grouping, 'percentStacked');
  assert.equal(web.type, 'radar');
  assert.equal(web.series[0].radarStyle, 'filled');
});

test('XLSX scatter preserves non-uniform numeric X, Y and gaps when filtering hidden rows', async () => {
  const scatter = chart(`<c:scatterChart><c:scatterStyle val="smoothMarker"/><c:ser>
    <c:xVal><c:numRef><c:f>'店''铺 数据'!A1:A4</c:f></c:numRef></c:xVal>
    <c:yVal><c:numLit><c:ptCount val="4"/><c:pt idx="0"><c:v>0</c:v></c:pt>
      <c:pt idx="1"><c:v>7</c:v></c:pt><c:pt idx="3"><c:v>13</c:v></c:pt></c:numLit></c:yVal>
    </c:ser><c:axId val="5"/><c:axId val="6"/></c:scatterChart>
    <c:valAx><c:axId val="6"/><c:axPos val="l"/><c:majorUnit val="5"/></c:valAx>
    <c:valAx><c:axId val="5"/><c:axPos val="b"/><c:majorUnit val="10"/></c:valAx>`);
  const { sheets } = await workbook([scatter], `
    <row r="1"><c r="A1"><v>-3</v></c></row><row r="2" hidden="1"><c r="A2"><v>12</v></c></row>
    <row r="3"><c r="A3"><v>27</v></c></row><row r="4"><c r="A4"><v>86.5</v></c></row>`);
  const [plot] = sheets[0].charts;
  assert.equal(plot.type, 'scatter');
  assert.equal(plot.series[0].scatterStyle, 'smoothMarker');
  assert.deepEqual(plot.series[0].xValues, [-3, 27, 86.5]);
  assert.deepEqual(plot.series[0].values, [0, null, 13]);
  assert.equal(plot.xAxis.majorUnit, 10);
  assert.equal(plot.axes[0].majorUnit, 5);
});

test('scatter charts distinguish implicit X from a missing X cache and exclude unpaired values', async () => {
  const scatter = x => chart(`<c:scatterChart><c:ser>${x}
    <c:yVal><c:numLit><c:pt idx="0"><c:v>3</c:v></c:pt><c:pt idx="1"><c:v>700</c:v></c:pt></c:numLit></c:yVal>
  </c:ser></c:scatterChart>`);
  const { sheets, warnings } = await workbook([
    scatter(''), scatter('<c:xVal><c:numRef><c:f>不存在!A1:A2</c:f></c:numRef></c:xVal>'),
    scatter('<c:xVal><c:numLit><c:pt idx="0"><c:v>5</c:v></c:pt></c:numLit></c:xVal>'),
  ]);
  assert.equal(sheets[0].charts.length, 2);
  const [implicit, partial] = sheets[0].charts;
  assert.deepEqual(implicit.series[0].xValues, [1, 2]);
  assert.deepEqual(partial.series[0].xValues, [5, null]);
  assert.deepEqual(partial.series[0].values, [3, null]);
  assert.ok(warnings.some(w => w.includes('没有可读取的数据')));
});

test('3D chart colours honour the saved point fill modifiers and series label separator', async () => {
  const series = literal.replace('<c:val>', `<c:dPt><c:idx val="1"/><c:spPr>
    <a:solidFill><a:srgbClr val="80CCFE"><a:shade val="50000"/></a:srgbClr></a:solidFill>
    </c:spPr></c:dPt><c:val>`);
  const { sheets } = await workbook([chart(`<c:bar3DChart><c:barDir val="col"/><c:varyColors val="1"/>${series}
    <c:dLbls><c:showVal val="1"/><c:showCatName val="1"/><c:separator> / </c:separator></c:dLbls></c:bar3DChart>`)]);
  const [item] = sheets[0].charts[0].series;
  assert.equal(item.varyColors, true);
  assert.equal(item.colors[1], '#40667F');
  assert.equal(item.separator, ' / ');
});

test('XLSX keeps explicit 3D camera, projection and bar and pie geometry, even at zero rotation', async () => {
  const view = '<c:view3D><c:rotX val="0"/><c:hPercent val="75%"/><c:rotY val="333"/><c:depthPercent val="120"/><c:rAngAx val="0"/><c:perspective val="60"/></c:view3D>';
  const bar = chart(`<c:bar3DChart><c:barDir val="bar"/><c:grouping val="stacked"/>${literal}
    <c:gapDepth val="80%"/><c:shape val="cylinder"/></c:bar3DChart>`, view);
  const column = chart(`<c:bar3DChart><c:barDir val="col"/><c:grouping val="standard"/>${literal}</c:bar3DChart>`);
  const pie = chart(`<c:pie3DChart>${literal.replace('<c:val>', '<c:explosion val="9"/><c:dPt><c:idx val="1"/><c:explosion val="25"/></c:dPt><c:val>')}</c:pie3DChart>`, view);
  const { sheets } = await workbook([bar, column, pie]);
  const [horizontal, vertical, slices] = sheets[0].charts;
  assert.deepEqual(horizontal.view3D, { rotX: 0, rotY: 333, hPercent: 75, depthPercent: 120, rAngAx: false, perspective: 60 });
  assert.deepEqual([horizontal.type, horizontal.grouping, horizontal.gapDepth, horizontal.shape], ['bar', 'stacked', 80, 'cylinder']);
  assert.equal(vertical.type, 'column');
  assert.equal(vertical.grouping, 'standard');
  assert.ok(vertical.view3D);
  assert.equal(slices.type, 'pie');
  assert.equal(slices.view3D.rotY, 333);
  assert.equal(slices.series[0].explosion, 9);
  assert.equal(slices.series[0].explosions[1], 25);
});
