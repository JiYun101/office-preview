import test from 'node:test';
import assert from 'node:assert/strict';
import { buildDocx, buildPptx, makeZip } from '../scripts/generate-fixtures.mjs';
import { readZip } from '../src/containers/zip.js';
import { parseOoxml } from '../src/parsers/ooxml.js';

const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const d = 'http://schemas.openxmlformats.org/drawingml/2006';
const ns = `xmlns:r="${r}" xmlns:c="${d}/chart" xmlns:a="${d}/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"`;
const rels = links => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${links}</Relationships>`;
const graphic = id => `<a:graphic><a:graphicData uri="${d}/chart"><c:chart r:id="${id}"/></a:graphicData></a:graphic>`;
const chart = `<c:chartSpace ${ns}><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>季度销售</a:t></a:r></a:p></c:rich></c:tx></c:title>
  <c:plotArea><c:barChart><c:barDir val="col"/><c:ser>
    <c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></c:spPr>
    <c:cat><c:strRef><c:f>Sheet1!A1:A2</c:f><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>春</c:v></c:pt><c:pt idx="1"><c:v>夏</c:v></c:pt></c:strCache></c:strRef></c:cat>
    <c:val><c:numRef><c:f>Sheet1!B1:B2</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>23</c:v></c:pt><c:pt idx="1"><c:v>47</c:v></c:pt></c:numCache></c:numRef></c:val>
  </c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
const chart3D = chart.replaceAll('barChart', 'bar3DChart').replace('<c:plotArea>',
  '<c:view3D><c:rotX val="20"/><c:rotY val="30"/></c:view3D><c:plotArea>');

test('DOCX places cached charts inline and at Word anchors, keeping page-area relationships separate', async () => {
  const parts = Object.fromEntries(await readZip(buildDocx()));
  const word = `${ns} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="${d}/wordprocessingDrawing"`;
  const inline = `<w:drawing><wp:inline><wp:extent cx="3810000" cy="1905000"/>${graphic('plot')}</wp:inline></w:drawing>`;
  parts['word/document.xml'] = `<w:document ${word}><w:body>
    <w:p><w:r><w:t>销售</w:t>${inline}<w:drawing><wp:anchor behindDoc="1">
      <wp:positionH relativeFrom="page"><wp:posOffset>190500</wp:posOffset></wp:positionH>
      <wp:positionV relativeFrom="margin"><wp:align>center</wp:align></wp:positionV>
      <wp:extent cx="3048000" cy="1714500"/><wp:wrapNone/>${graphic('plot')}</wp:anchor></w:drawing></w:r></w:p>
    <w:sectPr><w:headerReference w:type="default" r:id="hdr"/></w:sectPr></w:body></w:document>`;
  parts['word/_rels/document.xml.rels'] = rels(`<Relationship Id="plot" Type="${r}/chart" Target="charts/plot.xml"/>
    <Relationship Id="theme" Type="${r}/theme" Target="theme.xml"/><Relationship Id="hdr" Type="${r}/header" Target="header1.xml"/>`);
  parts['word/charts/plot.xml'] = chart;
  parts['word/theme.xml'] = `<a:theme xmlns:a="${d}/main"><a:themeElements><a:clrScheme><a:accent1><a:srgbClr val="24645B"/></a:accent1></a:clrScheme></a:themeElements></a:theme>`;
  parts['word/header1.xml'] = `<w:hdr ${word}><w:p><w:r>${inline}</w:r></w:p></w:hdr>`;
  parts['word/_rels/header1.xml.rels'] = rels(`<Relationship Id="plot" Type="${r}/chart" Target="charts/header.xml"/>`);
  parts['word/charts/header.xml'] = chart3D.replace('季度销售', '页眉图表');
  const model = await parseOoxml(makeZip(parts), 'docx');
  const [text, inlineRun, floating] = model.blocks[0].runs;
  assert.equal(text.text, '销售');
  assert.equal(inlineRun.image, undefined);
  assert.equal(inlineRun.chart.title, '季度销售');
  assert.deepEqual(inlineRun.chart.categories, ['春', '夏']);
  assert.deepEqual(inlineRun.chart.series[0].values, [23, 47]);
  assert.equal(inlineRun.chart.series[0].color, '#24645B');
  assert.deepEqual([inlineRun.chart.width, inlineRun.chart.height, inlineRun.chart.anchor], [400, 200, undefined]);
  assert.deepEqual([floating.chart.width, floating.chart.height], [320, 180]);
  assert.deepEqual(floating.chart.anchor, { x: 20, y: 0, relativeFromH: 'page', relativeFromV: 'margin',
    alignH: '', alignV: 'center', behindText: true, wrap: 'wrapNone' });
  const headerChart = model.sections[0].headers.default[0].runs[0].chart;
  assert.equal(headerChart.title, '页眉图表');
  assert.equal(headerChart.view3D.rotY, 30);
  assert.ok(!model.warnings.some(w => w.includes('尚未渲染')));
});

const frame = id => `<p:graphicFrame><p:xfrm rot="900000"><a:off x="95250" y="190500"/><a:ext cx="1905000" cy="952500"/></p:xfrm>${graphic(id)}</p:graphicFrame>`;
const slide = content => `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" ${ns}><p:cSld><p:spTree>${content}</p:spTree></p:cSld></p:sld>`;
const slideRels = rels(`<Relationship Id="plot" Type="${r}/chart" Target="../charts/chart1.xml"/>`);

test('PPTX charts retain group coordinates and rotation, skipping missing or external chart data independently', async () => {
  const parts = Object.fromEntries(await readZip(buildPptx()));
  parts['ppt/slides/slide1.xml'] = slide(`${frame('missing')}${frame('external')}
    <p:grpSp><p:grpSpPr><a:xfrm><a:off x="381000" y="95250"/><a:ext cx="3810000" cy="1905000"/>
    <a:chOff x="0" y="0"/><a:chExt cx="1905000" cy="952500"/></a:xfrm></p:grpSpPr>${frame('plot')}</p:grpSp>`);
  parts['ppt/slides/_rels/slide1.xml.rels'] = slideRels.replace('</Relationships>',
    `<Relationship Id="external" Type="${r}/chart" Target="https://example.invalid/chart.xml" TargetMode="External"/></Relationships>`);
  parts['ppt/charts/chart1.xml'] = chart3D;
  const { slides, warnings } = await parseOoxml(makeZip(parts), 'pptx');
  assert.equal(slides[0].elements.length, 1);
  const [item] = slides[0].elements;
  assert.equal(item.type, 'chart');
  assert.equal(item.chart.type, 'column');
  assert.equal(item.chart.view3D.rotX, 20);
  assert.deepEqual([item.x, item.y, item.width, item.height, item.rotation], [60, 50, 400, 200, 15]);
  assert.deepEqual(item.chart.series[0].values, [23, 47]);
  assert.ok(warnings.some(w => w.includes('外部')));
  assert.ok(warnings.some(w => w.includes('图表')));
});

test('DOCX and PPTX only use the saved fallback picture when the requested chart cannot be read', async () => {
  const alt = (graphic, fallback) => `<mc:AlternateContent><mc:Choice Requires="c">${graphic}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
  const word = Object.fromEntries(await readZip(buildDocx()));
  const doc = new TextDecoder().decode(word['word/document.xml']);
  const picture = doc.match(/<w:drawing>.*?<\/w:drawing>/s)[0];
  const inline = id => `<w:drawing><wp:inline><wp:extent cx="3810000" cy="1905000"/>${graphic(id)}</wp:inline></w:drawing>`;
  word['word/document.xml'] = doc.replace(picture, `<w:customXml xmlns:c="${d}/chart" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
    ${alt(inline('plot'), picture)}${alt(inline('missing'), picture)}</w:customXml>`);
  word['word/_rels/document.xml.rels'] = rels(`<Relationship Id="plot" Type="${r}/chart" Target="charts/plot.xml"/>
    <Relationship Id="rIdImage" Type="${r}/image" Target="media/pixel.png"/>`);
  word['word/charts/plot.xml'] = chart;
  const { blocks } = await parseOoxml(makeZip(word), 'docx');
  const runs = blocks.flatMap(block => block.runs || []).filter(run => run.image || run.chart);
  assert.deepEqual(runs.map(run => run.chart?.type || run.image.mime), ['column', 'image/png']);

  const ppt = Object.fromEntries(await readZip(buildPptx()));
  const pic = `<p:pic><p:blipFill><a:blip r:embed="img"/></p:blipFill><p:spPr><a:xfrm>
    <a:off x="0" y="0"/><a:ext cx="3810000" cy="1905000"/></a:xfrm></p:spPr></p:pic>`;
  ppt['ppt/slides/slide1.xml'] = slide(alt(frame('plot'), pic) + alt(frame('missing'), pic));
  ppt['ppt/slides/_rels/slide1.xml.rels'] = slideRels.replace('</Relationships>',
    `<Relationship Id="img" Type="${r}/image" Target="../media/pixel.png"/></Relationships>`);
  ppt['ppt/charts/chart1.xml'] = chart;
  ppt['ppt/media/pixel.png'] = word['word/media/pixel.png'];
  const { slides } = await parseOoxml(makeZip(ppt), 'pptx');
  assert.deepEqual(slides[0].elements.map(item => item.type), ['chart', 'image']);
});

test('PPTX shares the chart limit across slides', async () => {
  const parts = Object.fromEntries(await readZip(buildPptx()));
  parts['ppt/slides/slide1.xml'] = slide(frame('plot').repeat(99));
  parts['ppt/slides/slide2.xml'] = slide(frame('plot').repeat(2));
  parts['ppt/slides/_rels/slide1.xml.rels'] = parts['ppt/slides/_rels/slide2.xml.rels'] = slideRels;
  parts['ppt/charts/chart1.xml'] = chart;
  const { slides, warnings } = await parseOoxml(makeZip(parts), 'pptx');
  assert.deepEqual(slides.map(s => s.elements.length), [99, 1]);
  assert.ok(warnings.some(w => w.includes('图表')));
});
