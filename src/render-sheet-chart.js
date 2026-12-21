import { formatSpreadsheetValue } from './spreadsheet-format.js';

const palette = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'];
const number = new Intl.NumberFormat('en-US', { maximumFractionDigits: 6 });
const format = (value, code) => code && code !== 'General' ? formatSpreadsheetValue(value, code) : number.format(value);
const seriesColor = (series, index) => series.color || palette[index % palette.length];

function svg(parent, tag, attributes, content) {
  const element = document.createElementNS('http://www.w3.org/2000/svg', tag);
  for (const [key, value] of Object.entries(attributes)) element.setAttribute(key, value);
  if (content !== undefined) element.textContent = content;
  parent?.append(element);
  return element;
}

function caption(series, category, value, share) {
  const parts = [];
  if (series.showSeries) parts.push(series.name);
  if (series.showCategory) parts.push(category);
  const percent = series.showPercent && share !== undefined;
  const percentFormat = series.labelFormat?.includes('%');
  if (series.showValue) parts.push(format(value, percent && percentFormat ? undefined : series.labelFormat));
  if (percent) parts.push(format(share, percentFormat ? series.labelFormat : '0%'));
  return parts.join(' ');
}

// Chart coordinates are local to the drawing. Sheet zoom scales the entire SVG with its anchor.
export function renderSheetChart(chart, width, height) {
  const scale = Math.max(1, 300 / width, 190 / height);
  const w = width * scale, h = height * scale;
  const root = svg(null, 'svg', { class: 'op-sheet-chart', width, height, viewBox: `0 0 ${w} ${h}`,
    role: 'img', 'aria-label': chart.title || '工作表图表', 'font-size': 12, fill: '#404040' });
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
  const pointColor = i => first.colors?.[i] || first.color || palette[i % palette.length];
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
      svg(root, 'rect', { x, y: y - 4.5, width: 9, height: 9, fill: color });
      text(label, x + 14, y, itemWidth - 16, 'start');
      if (horizontal) x += itemWidth; else y += 18;
    });
  }
  if (pie) drawPie(root, area, chart, text, pointColor);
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

function drawAxes(root, area, chart, text, length) {
  const { series, categories, axisFormat, axisTitle } = chart;
  const horizontal = chart.type === 'bar', line = chart.type === 'line';
  let low = 0, high = 0;
  for (const s of series) for (const value of s.values) {
    if (value === null) continue;
    low = Math.min(low, value); high = Math.max(high, value);
  }
  const intervals = Math.max(2, Math.min(6, Math.floor((horizontal ? area.width / 2 : area.height) / 45)));
  const raw = (high - low || 1) / intervals;
  const unit = 10 ** Math.floor(Math.log10(raw));
  const step = [1, 2, 2.5, 5, 10].find(n => n * unit >= raw) * unit;
  const min = Math.floor(low / step), max = Math.ceil(high / step) || (low ? 0 : 1);
  const ticks = Array.from({ length: max - min + 1 }, (_, i) => format(Number(((min + i) * step).toPrecision(12)), axisFormat));
  const labelWidth = Math.min(area.width * 0.28, Math.max(...(horizontal ? categories : ticks).map(length))) + 10;
  const left = area.x + labelWidth + (axisTitle && !horizontal ? 20 : 0);
  const right = area.x + area.width - (horizontal ? 25 : 4);
  const top = area.y + (horizontal ? 3 : 14);
  const rotate = !horizontal && categories.some(name => length(name) > (right - left) / categories.length - 3);
  const labelHeight = rotate ? Math.min(area.height * 0.31, 88, Math.max(...categories.map(length)) * 0.75 + 15) : 24;
  const bottom = area.y + area.height - labelHeight - (axisTitle && horizontal ? 18 : 0);
  const slot = (horizontal ? bottom - top : right - left) / categories.length;
  const position = index => horizontal ? bottom - slot * (index + 0.5) : left + slot * (index + 0.5);
  const coord = value => {
    const ratio = (value / step - min) / (max - min);
    return horizontal ? left + (right - left) * ratio : bottom - (bottom - top) * ratio;
  };
  const base = coord(0);
  ticks.forEach((tick, i) => {
    const p = coord((min + i) * step);
    const ends = horizontal ? { x1: p, x2: p, y1: top, y2: bottom } : { y1: p, y2: p, x1: left, x2: right };
    svg(root, 'line', { ...ends, stroke: min + i ? '#e1e4e8' : '#a6a6a6' });
    if (horizontal) text(tick, p, bottom + 13, (right - left) / (ticks.length - 1) - 4);
    else text(tick, left - 8, p, labelWidth - 8, 'end');
  });
  if (axisTitle) {
    if (horizontal) text(axisTitle, (left + right) / 2, bottom + 33, right - left);
    else text(axisTitle, 0, 0, bottom - top, 'middle', { transform: `translate(${area.x + 6},${(top + bottom) / 2}) rotate(-90)` });
  }
  const stride = Math.max(1, Math.ceil((rotate ? 21 : 16) / slot));
  categories.forEach((name, i) => {
    if (i % stride) return;
    if (horizontal) text(name, left - 7, position(i), labelWidth - 8, 'end');
    else if (rotate) text(name, 0, 0, Math.min((labelHeight - 12) * 1.4, position(i) * 1.35), 'end',
      { transform: `translate(${position(i)},${bottom + 10}) rotate(-45)`, 'font-size': 11 });
    else text(name, position(i), bottom + 14, slot - 2);
  });
  const bar = slot / (series.length + Math.max(0, Math.min(5, (chart.gapWidth ?? 150) / 100)));
  series.forEach((s, j) => {
    let path = '', move = true;
    const color = seriesColor(s, j);
    s.values.forEach((value, i) => {
      if (value === null) { move = true; return; }
      const center = position(i) + (line ? 0 : (j - (series.length - 1) / 2) * bar);
      const p = coord(value), size = Math.abs(base - p), start = Math.min(base, p);
      const fill = s.colors?.[i] || color;
      let mark;
      if (line) {
        path += `${move ? 'M' : 'L'}${center},${p} `;
        move = false;
        mark = svg(root, 'circle', { cx: center, cy: p, r: 3, fill });
      } else {
        const box = horizontal ? { x: start, y: center - bar / 2, width: size, height: bar }
          : { x: center - bar / 2, y: start, width: bar, height: size };
        mark = svg(root, 'rect', { ...box, fill });
      }
      svg(mark, 'title', {}, `${categories[i]}  ${s.name}  ${format(value, s.labelFormat)}`);
      const label = caption(s, categories[i], value);
      if (!label) return;
      if (horizontal) text(label, p + (value < 0 ? -4 : 4), center, value < 0 ? p - left : area.x + area.width - p, value < 0 ? 'end' : 'start');
      else if (slot / series.length >= 18) text(label, center, p + (value < 0 ? 10 : -10), slot / series.length - 2, 'middle', { 'font-size': 11 });
    });
    if (line) svg(root, 'path', { d: path, stroke: color, 'stroke-width': 2, fill: 'none' });
  });
}
