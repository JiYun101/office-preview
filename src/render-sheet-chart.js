import { caption, format, palette, seriesColor, svg } from './render-chart-common.js';
import { drawAxes, drawRadar } from './render-chart-2d.js';
import { drawChart3D } from './render-chart-3d.js';

// Use local drawing coordinates so each host can position and scale the entire SVG.
export function renderSheetChart(chart, width, height) {
  const scale = Math.max(1, 300 / width, 190 / height);
  const w = width * scale, h = height * scale;
  const root = svg(null, 'svg', { class: 'op-sheet-chart', width, height, viewBox: `0 0 ${w} ${h}`,
    role: 'img', 'aria-label': chart.title || '图表', 'font-size': 12, fill: '#404040' });
  Object.assign(root.style, { background: '#fff', border: '1px solid #c8c8c8', overflow: 'hidden' });
  const measure = document.createElement('canvas').getContext('2d');
  measure.font = '12px "Segoe UI","PingFang SC","Microsoft YaHei",sans-serif';
  const length = value => measure.measureText(value).width;
  function text(value, x, y, available, anchor = 'middle', style = {}) {
    const limit = available * 12 / (style['font-size'] || 12);
    let display = String(value);
    if (length(display) > limit) {
      let left = 0, right = display.length;
      while (left < right) {
        const middle = Math.ceil((left + right) / 2);
        if (length(display.slice(0, middle) + '…') <= limit) left = middle; else right = middle - 1;
      }
      display = display.slice(0, left) + '…';
    }
    const label = svg(root, 'text', { x, y, 'text-anchor': anchor, 'dominant-baseline': 'central', ...style }, display);
    if (display !== String(value)) svg(label, 'title', {}, value);
  }
  const area = { x: 12, y: 12, width: w - 24, height: h - 24 };
  if (chart.title) {
    text(chart.title, w / 2, 21, area.width, 'middle', { 'font-size': 17, 'font-weight': 600 });
    area.y += 28; area.height -= 28;
  }
  const pie = chart.type === 'pie' || chart.type === 'doughnut';
  const first = chart.series[0];
  const pointColor = i => first.colors?.[i] || first.color || chart.accents?.[i % palette.length] || palette[i % palette.length];
  if (chart.legend) {
    const labels = pie ? chart.categories : chart.series.map((s, i) => s.name || `系列 ${i + 1}`);
    const horizontal = chart.legend === 'b' || chart.legend === 't';
    const count = Math.min(labels.length, Math.max(1, Math.floor(horizontal ? area.width / 65 : area.height / 17)));
    const visible = labels.slice(0, count);
    if (count < labels.length) visible[count - 1] = '…';
    const itemWidth = Math.min(horizontal ? area.width / count : area.width * 0.32, Math.max(...visible.map(length)) + 26);
    let x = area.x, y = area.y;
    if (horizontal) {
      x += (area.width - itemWidth * count) / 2;
      area.height -= 24;
      if (chart.legend === 'b') y += area.height + 14;
      else { y += 8; area.y += 24; }
    } else {
      y += (area.height - (count - 1) * 18) / 2;
      area.width -= itemWidth;
      if (chart.legend === 'l') area.x += itemWidth; else x += area.width;
    }
    visible.forEach((label, i) => {
      const color = pie ? pointColor(i) : seriesColor(chart.series[i], i);
      const series = chart.series[i];
      if (!pie && (series.type === 'line' || series.type === 'scatter')) {
        if (series.scatterStyle !== 'marker') svg(root, 'line', { x1: x - 2, x2: x + 11, y1: y, y2: y, stroke: color, 'stroke-width': 2 });
        if (series.marker !== 'none' && (series.type === 'line' || /marker/i.test(series.scatterStyle))) {
          svg(root, 'circle', { cx: x + 4.5, cy: y, r: 3, fill: color });
        }
      } else svg(root, 'rect', { x, y: y - 4.5, width: 9, height: 9, fill: color });
      text(label, x + 14, y, itemWidth - 16, 'start');
      if (horizontal) x += itemWidth; else y += 18;
    });
  }
  if (chart.view3D) drawChart3D(root, area, chart, text, length, pointColor);
  else if (pie) drawPie(root, area, chart, text, pointColor);
  else if (chart.type === 'radar') drawRadar(root, area, chart, text, length);
  else drawAxes(root, area, chart, text, length);
  return root;
}

function drawPie(root, area, chart, text, pointColor) {
  const [series] = chart.series;
  const sum = series.values.reduce((total, value) => total + Math.abs(value), 0);
  if (!sum) return;
  const cx = area.x + area.width / 2, cy = area.y + area.height / 2;
  const radius = Math.min(area.width, area.height) / 2 - 4;
  const hole = chart.type === 'doughnut' ? radius * Math.max(0.1, Math.min(0.9, (chart.holeSize ?? 50) / 100)) : 0;
  const point = (angle, r) => [cx + r * Math.sin(angle), cy - r * Math.cos(angle)];
  let angle = (chart.firstAngle || 0) * Math.PI / 180;
  const labels = [];
  series.values.forEach((value, i) => {
    if (!value) return;
    const share = Math.abs(value) / sum, end = angle + share * Math.PI * 2, mid = (angle + end) / 2;
    // Two arcs also handle a single category occupying the full circle.
    const arc = (r, sweep, target) => `A${r},${r} 0 0 ${sweep} ${point(mid, r)} A${r},${r} 0 0 ${sweep} ${point(target, r)}`;
    const inner = hole ? `L${point(end, hole)} ${arc(hole, 0, angle)}` : `L${cx},${cy}`;
    const path = svg(root, 'path', { d: `M${point(angle, radius)} ${arc(radius, 1, end)} ${inner}Z`, fill: pointColor(i), stroke: '#fff', 'stroke-width': 0.8 });
    const category = chart.categories[i];
    svg(path, 'title', {}, `${series.name}  ${category}  ${format(value)}  (${format(share, '0.##%')})`);
    const label = caption(series, category, value, share);
    if (label && share * radius * 2 * Math.PI >= 18) {
      const [x, y] = point(mid, hole ? (hole + radius) / 2 : radius * 0.7);
      labels.push({ label, x, y });
    }
    angle = end;
  });
  for (const { label, x, y } of labels) text(label, x, y, radius * 0.65, 'middle',
    { fill: '#fff', 'font-weight': 600, stroke: '#0006', 'stroke-width': 2.2, 'paint-order': 'stroke' });
}
