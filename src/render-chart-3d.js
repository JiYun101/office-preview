import { caption, format, pointFill, seriesColor, stackSeries, svg, valueScale } from './render-chart-common.js';

const rad = Math.PI / 180;
const clamp = (n, min, max) => Math.max(min, Math.min(max, n));
const labelStyle = { fill: '#fff', 'font-weight': 600, stroke: '#0006', 'stroke-width': 2, 'paint-order': 'stroke' };

function shade(color, light) {
  if (!light) return color;
  return color.replace(/[0-9a-f]{2}/gi, hex => {
    const n = parseInt(hex, 16);
    const v = n + (light > 0 ? 255 - n : n) * light;
    return Math.round(v).toString(16).padStart(2, '0');
  });
}

// Chart coordinates increase to the right, upwards and away from the viewer.
// In right-angle mode the front plane stays rectangular. Otherwise rotate the
// scene around its centre and project using Office's half-degree field of view.
function camera(view, height, depth, pie = false) {
  const pitch = clamp(view.rotX ?? (pie ? 30 : 15), pie ? 0 : -90, 90) * rad;
  const yaw = pie ? 0 : (view.rotY ?? 20) * rad;
  const sx = Math.sin(pitch), cx = Math.cos(pitch), sy = Math.sin(yaw), cy = Math.cos(yaw);
  const fov = clamp(view.perspective ?? (pie ? 0 : 30), 0, 240) * rad / 2;
  const perspective = view.rAngAx ? 0 : 2 * Math.sin(fov / 2) / Math.hypot(1, height, depth);
  const project = (x, y, z) => {
    if (view.rAngAx && !pie) return [x + sy * z, -y - sx * z];
    const d = z * cy - x * sy;
    const scale = 1 / (1 + perspective * (d * cx - y * sx));
    return [(x * cy + z * sy) * scale, -(y * cx + d * sx) * scale];
  };
  return { project, sx, sy, near: !view.rAngAx && cy < 0 ? 1 : 0 };
}

function fit(area, points, autoHeight = false) {
  let x0 = Infinity, x1 = -Infinity, y0 = Infinity, y1 = -Infinity;
  for (const [x, y] of points) {
    x0 = Math.min(x0, x); x1 = Math.max(x1, x);
    y0 = Math.min(y0, y); y1 = Math.max(y1, y);
  }
  let kx = area.width / (x1 - x0 || 1), ky = area.height / (y1 - y0 || 1);
  if (!autoHeight) kx = ky = Math.min(kx, ky);
  return ([x, y]) => [area.x + area.width / 2 + (x - (x0 + x1) / 2) * kx,
    area.y + area.height / 2 + (y - (y0 + y1) / 2) * ky];
}

function face(parent, points, color, winding) {
  // Skip the far faces, including the ones hidden after a 180° rotation.
  let area = 0;
  for (let i = 0; i < points.length; i++) {
    const [x, y] = points[i], [u, v] = points[(i + 1) % points.length];
    area += x * v - u * y;
  }
  if (area * winding < -1e-6) svg(parent, 'polygon', { points: points.join(' '), fill: color,
    stroke: color, 'stroke-width': 0.8, 'stroke-linejoin': 'round' });
}

function drawSolid(group, point, bar, horizontal, width, depth) {
  const { c, z, start, end, color, shape } = bar;
  const round = shape === 'cylinder' || shape === 'cone' || shape === 'coneToMax';
  const tapered = shape?.startsWith('cone') || shape?.startsWith('pyramid');
  const corners = round ? Array.from({ length: 20 }, (_, i) => [Math.sin(i * Math.PI / 10), -Math.cos(i * Math.PI / 10)])
    : [[-1, -1], [1, -1], [1, 1], [-1, 1]];
  const ring = (value, radius) => corners.map(([x, y]) => point(c + x * width * radius / 2, value, z + y * depth * radius / 2));
  const base = ring(start, 1), cap = ring(end, tapered ? 0 : 1);
  const winding = Math.sign(end - start) * (horizontal ? -1 : 1);
  for (let i = 0; i < base.length; i++) {
    const next = (i + 1) % base.length;
    const light = round ? -0.12 - 0.24 * Math.sin((i + 0.5) * Math.PI / 10) :
      (horizontal ? [0, 0.23, -0.1, -0.3] : [0, -0.27, -0.1, -0.17])[i];
    face(group, [base[i], base[next], cap[next], cap[i]], shade(color, light), winding);
  }
  const light = horizontal ? -0.27 : 0.23;
  face(group, base, shade(color, light), -winding);
  if (!tapered) face(group, cap, shade(color, light), winding);
}

function drawBars(root, area, chart, text, length) {
  const { series, categories, view3D } = chart;
  const horizontal = chart.type === 'bar', grouping = chart.grouping || series[0].grouping || 'clustered';
  const across = grouping === 'clustered' ? series.length : 1;
  const layers = grouping === 'standard' ? series.length : 1;
  const width = 1 / categories.length / (across + clamp(chart.gapWidth ?? 150, 0, 500) / 100);
  const gap = 1 + clamp(chart.gapDepth ?? 150, 0, 500) / 100;
  const stacks = stackSeries(series).map((stack, i) => ({ ...stack, series: series[i] }));
  const axis = chart.axes?.[0] || { title: chart.axisTitle, format: chart.axisFormat };
  const scale = valueScale(stacks, axis, clamp(Math.floor((horizontal ? area.width / 2 : area.height) / 40), 2, 6));
  const ticks = scale.labels;
  const leftTitle = horizontal ? chart.xAxis?.title : axis.title;
  const bottomTitle = horizontal ? axis.title : chart.xAxis?.title;
  const labelWidth = Math.min(area.width * 0.25, (horizontal ? categories : ticks).reduce((n, s) => Math.max(n, length(s)), 0));
  const left = labelWidth + 10 + (leftTitle ? 18 : 0);
  const plot = { x: area.x + left, y: area.y + 8, width: area.width - left - (horizontal ? 20 : 4),
    height: area.height - 32 - (bottomTitle ? 18 : 0) };
  const height = view3D.hPercent == null ? plot.height / plot.width : clamp(view3D.hPercent, 5, 500) / 100;
  const depth = clamp(view3D.depthPercent ?? 100, 20, 2000) / 100 *
    (layers > 1 ? 1 : Math.min(1, width * 2.5) * (horizontal ? height : 1));
  const { project, sx, sy, near } = camera(view3D, height, depth);
  const raw = (x, y, z) => project(x - 0.5, (y - 0.5) * height, (z - 0.5) * depth);
  const corners = [];
  for (const x of [0, 1]) for (const y of [0, 1]) for (const z of [0, 1]) corners.push(raw(x, y, z));
  const place = fit(plot, corners, view3D.hPercent == null);
  const point = (c, v, z) => place(horizontal ? raw(v, c, z) : raw(c, v, z));
  const first = Number((horizontal ? sx : sy) < 0), far = 1 - near;
  const lines = (points, stroke) => svg(root, 'polyline', { points: points.join(' '), fill: 'none', stroke });
  // The near edge can project inside the plot (e.g. at 330°). Anchor the
  // labels to the outer silhouette so the first column cannot cover them.
  const outside = (side, v) => {
    let best;
    for (const edge of [0, 1]) for (const z of [near, far]) {
      const p = place(side ? raw(edge, v, z) : raw(v, edge, z));
      if (!best || (side ? p[0] < best[0] : p[1] > best[1])) best = p;
    }
    return best;
  };
  const label = (name, v, side, room) => {
    const [x, y] = outside(side, v);
    if (side) text(name, x - 7, y, labelWidth + 1, 'end');
    else text(name, x, y + 13, room);
  };
  const span = side => {
    const axis = side ? 1 : 0;
    return Math.abs(outside(side, 1)[axis] - outside(side, 0)[axis]);
  };
  const slot = Math.max(1, span(horizontal)) / categories.length;
  const stride = Math.max(1, Math.ceil((horizontal ? 16 : 24) / slot));
  const tickRoom = Math.max(1, span(!horizontal)) / Math.max(1, ticks.length - 1);
  const tickStride = Math.max(1, Math.ceil((horizontal ? 28 : 13) / tickRoom));
  scale.ticks.forEach((tick, i) => {
    const v = scale.ratio(tick), p = point(first, v, near);
    lines([p, point(first, v, far), point(1 - first, v, far)], tick ? '#d9dce1' : '#a2a8af');
    if (!(i % tickStride)) label(ticks[i], v, !horizontal, tickRoom * tickStride - 3);
  });
  lines([point(0, 0, near), point(1, 0, near), point(1, 0, far), point(0, 0, far), point(0, 0, near)], '#b3b9c0');
  categories.forEach((name, i) => {
    if (!(i % stride)) label(name, (i + 0.5) / categories.length, horizontal, slot * stride - 3);
  });
  if (bottomTitle) text(bottomTitle, plot.x + plot.width / 2, area.y + area.height - 7, plot.width);
  if (leftTitle) text(leftTitle, 0, 0, plot.height, 'middle', { transform: `translate(${area.x + 6},${plot.y + plot.height / 2}) rotate(-90)` });

  const bars = [];
  series.forEach((s, j) => s.values.forEach((value, i) => {
    if (!Number.isFinite(value)) return;
    const start = clamp(scale.ratio(stacks[j].starts[i]), 0, 1), end = clamp(scale.ratio(stacks[j].ends[i]), 0, 1);
    if (start === end) return;
    const c = (i + 0.5) / categories.length + (across > 1 ? (j - (across - 1) / 2) * width : 0);
    const z = (layers > 1 ? j + 0.5 : 0.5) / layers;
    bars.push({ c, z, start, end, value, category: categories[i], s, shape: s.shape || chart.shape,
      color: pointFill(s, i, seriesColor(s, j)) });
  }));
  // Distinct depth rows never interleave. Within each row paint distant
  // categories first, then the segments of each stack facing the viewer.
  bars.sort((a, b) => (b.z - a.z) * (near ? -1 : 1) || (a.c - b.c) * (horizontal ? sx : sy) ||
    (a.start + a.end - b.start - b.end) * (horizontal ? sy : sx));
  for (const bar of bars) {
    const { s, category, value, c, start, end, z } = bar;
    const group = svg(root, 'g', {});
    svg(group, 'title', {}, `${category}  ${s.name || ''}  ${format(value, s.labelFormat)}`);
    drawSolid(group, point, bar, horizontal, width, 1 / layers / gap);
    const name = caption(s, category, value);
    const room = horizontal ? plot.width * Math.abs(end - start) : plot.width * width;
    if (name && room >= 14) {
      const [x, y] = point(c, (start + end) / 2, z);
      text(name, x, y, room, 'middle', labelStyle);
    }
  }
}

function drawPie(root, area, chart, text, pointColor) {
  const s = chart.series[0], view = chart.view3D;
  const total = s.values.reduce((sum, v) => sum + Math.abs(v), 0);
  if (!total) return;
  const height = clamp(view.hPercent ?? 100, 5, 500) / 100 * 0.13;
  const explosion = i => clamp(s.explosions?.[i] ?? s.explosion ?? 0, 0, 400) / 200;
  const spread = s.values.reduce((max, v, i) => v ? Math.max(max, explosion(i)) : max, 0);
  const { project } = camera(view, height, 1 + 2 * spread, true);
  let angle = ((view.rotY ?? 0) + (chart.firstAngle || 0)) * rad;
  const slices = [], points = [];
  s.values.forEach((value, i) => {
    if (!value) return;
    const share = Math.abs(value) / total, end = angle + 2 * Math.PI * share, mid = (angle + end) / 2;
    const shift = explosion(i);
    const dx = Math.sin(mid) * shift, dz = Math.cos(mid) * shift;
    const point = (a, r, h) => project(dx + r * Math.sin(a), h, dz + r * Math.cos(a));
    // Project the same rim at both heights so exploded wedges and perspective
    // keep their radial edges aligned, including a single full-circle wedge.
    const n = Math.max(2, Math.ceil(share * 180));
    const rim = h => Array.from({ length: n + 1 }, (_, j) => point(angle + (end - angle) * j / n, 0.5, h));
    const top = rim(height / 2), bottom = rim(-height / 2);
    const center = point(mid, 0, height / 2), foot = point(mid, 0, -height / 2);
    points.push(...top, ...bottom, center, foot);
    slices.push({ i, value, share, top, bottom, center, foot, label: point(mid, 0.34, height / 2), z: dz + 0.3 * Math.cos(mid) });
    angle = end;
  });
  const place = fit(area, points);
  slices.sort((a, b) => b.z - a.z);
  for (const slice of slices) {
    const { i, value, share } = slice, fill = pointColor(i), name = chart.categories[i];
    const top = slice.top.map(place), bottom = slice.bottom.map(place), center = place(slice.center), foot = place(slice.foot);
    const group = svg(root, 'g', {});
    svg(group, 'title', {}, `${s.name || ''}  ${name}  ${format(value)}  (${format(share, '0.##%')})`);
    if (spread && share < 1) {
      face(group, [center, top[0], bottom[0], foot], shade(fill, -0.36), 1);
      face(group, [top.at(-1), center, foot, bottom.at(-1)], shade(fill, -0.36), 1);
    }
    // Join each visible arc into one side wall to avoid antialiasing seams.
    for (let j = 0; j < top.length - 1;) {
      if (top[j + 1][0] >= top[j][0]) { j++; continue; }
      const start = j;
      while (j + 1 < top.length && top[j + 1][0] < top[j][0]) j++;
      face(group, [...top.slice(start, j + 1), ...bottom.slice(start, j + 1).reverse()], shade(fill, -0.27), 1);
    }
    svg(group, 'path', { d: `M${top.join('L')}${share < 1 ? 'L' + center : ''}Z`, fill, stroke: '#fff', 'stroke-width': 0.7 });
  }
  for (const { i, value, share, label } of slices) {
    const name = caption(s, chart.categories[i], value, share);
    if (name && share * area.width >= 12) text(name, ...place(label), area.width / 3, 'middle', labelStyle);
  }
}

export function drawChart3D(root, area, chart, text, length, pointColor) {
  if (chart.type === 'pie') drawPie(root, area, chart, text, pointColor);
  else drawBars(root, area, chart, text, length);
}
