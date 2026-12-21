import test from 'node:test';
import assert from 'node:assert/strict';
import { renderChart, elements } from './chart-svg-helper.mjs';

const points = face => face.attributes.points.split(' ').map(p => p.split(',').map(Number));
const faces = root => elements(root, 'polygon');
const colors = ['#1776BB', '#E87430'];
const close = (a, b) => assert.ok(Math.abs(a - b) < 1e-6, `${a} != ${b}`);

function bars(type, values, view = {}, grouping = 'clustered', extra = {}) {
  const series = values.map((values, i) => ({ values, name: '系列' + i, color: colors[i], showValue: true, grouping }));
  return renderChart({ type, categories: ['甲', '乙'], grouping, series, view3D: { rAngAx: true, ...view }, ...extra });
}

test('3D columns and bars show three shaded faces with positive and negative values on opposite sides', () => {
  for (const type of ['column', 'bar']) {
    const root = bars(type, [[4, -2]], {}, 'clustered', { xAxis: { title: '门店' }, axes: [{ title: '销售额' }] });
    const [positive, negative] = elements(root, 'g');
    assert.equal(new Set(faces(positive).map(f => f.attributes.fill)).size, 3);
    assert.equal(faces(negative).length, 3);
    const a = points(faces(positive)[0]), b = points(faces(negative)[0]);
    const axis = type === 'column' ? 1 : 0;
    close(a[0][axis], b[0][axis]);
    close(a[2][axis] - a[0][axis], -2 * (b[2][axis] - b[0][axis]));
    assert.equal(a[2][axis] < a[0][axis], type === 'column');
    const labels = elements(root, 'text').map(node => node.textContent);
    assert.ok(['销售额', '门店', '甲', '乙', '-2'].every(label => labels.includes(label)));
  }
});

test('saved camera, height, depth and series gaps affect 3D projection, right angles override perspective', () => {
  const geometry = (view, extra) => faces(bars('column', [[4, 2]], view, 'clustered', extra)).map(f => f.attributes.points);
  const original = geometry({});
  for (const setting of [{ rotX: 35 }, { rotY: 50 }, { depthPercent: 155 }, { hPercent: 85 }]) {
    assert.notDeepEqual(geometry(setting), original);
  }
  assert.notDeepEqual(geometry({}, { gapDepth: 60 }), original);
  assert.deepEqual(geometry({ perspective: 100 }), original);
  assert.notDeepEqual(geometry({ rAngAx: false, perspective: 100 }), geometry({ rAngAx: false, perspective: 0 }));
  const layers = rotY => elements(bars('column', [[4], [6]], { rAngAx: false, rotY }, 'standard'), 'title').map(n => n.textContent);
  assert.match(layers(0)[0], /系列1/);
  assert.match(layers(180)[0], /系列0/);
});

test('3D percent stacks share a base and retain original values', () => {
  const root = bars('bar', [[3], [1]], {}, 'percentStacked');
  const [a, b] = elements(root, 'g').map(group => points(faces(group)[0]));
  close(a[2][0], b[0][0]);
  close(a[2][0] - a[0][0], (b[2][0] - b[0][0]) * 3);
  assert.ok(elements(root, 'text').some(n => n.textContent === '100%'));
  assert.ok(elements(root, 'title').some(n => n.textContent.includes('系列0  3')));
});

test('at a reverse angle the numeric labels follow the outer left edge of the plot', () => {
  const root = bars('column', [[75, 60], [45, 70]], { rAngAx: false, rotY: 330, rotX: 22, perspective: 45 });
  const leftmost = Math.min(...faces(root).flatMap(face => points(face).map(([x]) => x)));
  const ticks = elements(root, 'text').filter(t => t.attributes['text-anchor'] === 'end');
  assert.ok(ticks.length > 2 && ticks.every(t => t.attributes.x < leftmost));
});

test('3D pie keeps saved tilt, thickness, rotation, wedge separation and percent labels', () => {
  const pie = (view3D, extras) => renderChart({
    type: 'pie', view3D, categories: ['甲', '乙'], legend: 'b',
    series: [{ values: [1, 3], showPercent: true, colors, ...extras }],
  }, 360, 480);
  const root = pie({}), paths = chart => elements(chart, 'path').map(path => path.attributes.d);
  assert.equal(paths(root).length, 2);
  assert.ok(elements(root, 'text').some(n => n.textContent === '75%'));
  assert.notDeepEqual(paths(root), paths(pie({ rotX: 58 })));
  assert.notDeepEqual(paths(root), paths(pie({ rotY: 110 })));
  assert.notDeepEqual(paths(root), paths(pie({}, { explosions: [0, 35] })));
  const thickness = chart => {
    const wall = points(faces(chart)[0]);
    return wall.at(-1)[1] - wall[0][1];
  };
  close(thickness(pie({ hPercent: 150 })), thickness(root) * 1.5);
  assert.equal(faces(pie({ rotX: 90 })).length, 0);
  const whole = pie({ rotY: 350 }, { values: [8, 0] });
  assert.equal(paths(whole).length, 1);
  assert.ok(faces(whole).length > 0);
  assert.ok(elements(whole, 'text').some(n => n.textContent === '100%'));
});
