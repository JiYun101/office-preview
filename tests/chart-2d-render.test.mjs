import test from 'node:test';
import assert from 'node:assert/strict';
import { numericScale, stackSeries } from '../src/render-chart-common.js';
import { elements, renderChart } from './chart-svg-helper.mjs';

function plot(type, series, extra = {}) {
  const categories = Array.from({ length: Math.max(...series.map(s => s.values.length)) }, (_, i) => '类别' + i);
  const root = renderChart({ type, categories, series, ...extra });
  return tag => elements(root, tag).map(node => ({ ...node.attributes, textContent: node.textContent }));
}

const close = (a, b) => assert.ok(Math.abs(a - b) < 1e-6, `${a} != ${b}`);

test('stacked columns share a slot and keep separate positive and negative totals', () => {
  const series = [[4, -2], [3, -6], [-1, null]].map(values => ({ grouping: 'stacked', values }));
  const [a, b, c, d, e] = plot('column', series)('rect');
  close(a.x, c.x);
  close(a.y, c.y + c.height);
  close(b.y + b.height, d.y);
  close(a.y + a.height, e.y);
  close(a.height * 3 / 4, c.height);
  assert.equal(series[1].values[1], -6);
});

test('percent bars are normalized per category and preserve original data labels', () => {
  const series = [[3, 20], [1, 20]].map(values => ({ grouping: 'percentStacked', showValue: true, values }));
  const elements = plot('bar', series);
  const [a, b, c, d] = elements('rect');
  close(a.width, c.width * 3);
  close(b.width, d.width);
  close(a.x + a.width, c.x);
  close(c.x + c.width, d.x + d.width);
  const labels = elements('text').map(node => node.textContent);
  assert.ok(labels.includes('100%') && labels.includes('20'));
  const mixed = stackSeries([[4, 0], [-1, 0]].map(values => ({ grouping: 'percentStacked', values })));
  assert.deepEqual(mixed.map(group => group.ends), [[0.8, 0], [-0.2, 0]]);
});

test('stacked area closes on the preceding series and a missing line value splits its path', () => {
  const [a, b] = plot('area', [[1, 2, 3], [3, 2, 1]].map(values => ({ values, grouping: 'stacked' })))('path');
  assert.ok(a.d.endsWith('Z') && b.d.endsWith('Z') && b.fill !== 'none');
  const edge = a.d.slice(1, -1).split('L').slice(0, 3);
  assert.deepEqual(b.d.slice(1, -1).split('L').slice(3), edge.reverse());
  const [line] = plot('line', [{ values: [2, 1, null, 3, 4] }])('path');
  assert.equal(line.d.match(/M/g).length, 2);
});

test('XY scatter uses numeric X distances, skips incomplete points and respects marker and curve styles', () => {
  const series = [{ values: [1, 3, 4, 5], xValues: [1, 2, 9, null] }];
  const elements = plot('scatter', series, { xAxis: { min: 0, max: 10, title: '时间' } });
  const [a, b, c] = elements('circle');
  assert.equal(elements('circle').length, 3);
  close(c.cx - b.cx, (b.cx - a.cx) * 7);
  assert.equal(elements('path').length, 0);
  const smooth = plot('scatter', [{ ...series[0], scatterStyle: 'smooth' }]);
  assert.match(smooth('path')[0].d, /C/);
  assert.equal(smooth('circle').length, 0);
});

test('radar closes the series on its spokes, with independently selected fill and markers', () => {
  const elements = plot('radar', [
    { values: [1, 3, 4, 2], radarStyle: 'filled', color: '#008000' },
    { values: [3, 4, 2, 4], radarStyle: 'marker' },
  ]);
  assert.equal(elements('line').length, 4);
  assert.equal(elements('circle').length, 4);
  assert.ok(elements('polygon').length >= 2);
  assert.equal(elements('path')[0].fill, '#008000');
  assert.ok(elements('path').every(node => node.d.endsWith('Z')));
});

test('combo chart keeps the line centered over columns and applies the secondary axis', () => {
  const elements = plot('line', [
    { values: [0.25, 0.75], type: 'line', axis: 1 },
    { values: [25, 75], type: 'column' },
    { values: [12, 36], type: 'area' },
  ], { axes: [{ min: 0, max: 100, title: '销量' }, { min: 0, max: 1, format: '0%', title: '达成率' }] });
  const bars = elements('rect');
  elements('circle').forEach(({ cx, cy }, i) => {
    close(cx, bars[i].x + bars[i].width / 2);
    close(cy, bars[i].y);
  });
  const labels = elements('text').map(node => node.textContent);
  assert.ok(labels.includes('销量') && labels.includes('达成率') && labels.includes('100%'));
  assert.notEqual(elements('path')[0].fill, 'none');
});

test('combining with an XY series keeps category positions even when the point counts differ', () => {
  const elements = plot('column', [
    { type: 'column', values: [2, 4] },
    { type: 'scatter', values: [2, 3, 4], xValues: [1, 1.5, 2] },
  ]);
  const [a, b] = elements('rect'), [first, middle, last] = elements('circle');
  close(first.cx, a.x + a.width / 2);
  close(last.cx, b.x + b.width / 2);
  close(middle.cx, (first.cx + last.cx) / 2);
  assert.ok(!elements('text').some(node => node.textContent === '类别2'));
});

test('value axes use explicit bounds and a bounded count of ticks', () => {
  const scale = numericScale(0, 30, { min: 5, max: 20, majorUnit: 5 });
  assert.deepEqual(scale.ticks, [5, 10, 15, 20]);
  close(scale.ratio(12.5), 0.5);
  assert.ok(numericScale(0, 20, { majorUnit: 1e-20 }).ticks.length < 100);
  const extreme = numericScale(-1.3e308, 1.3e308);
  close(extreme.ratio(0), 0.5);
  assert.equal(plot('column', [{ values: [1e308, 1.7e308] }])('rect').length, 2);
});
