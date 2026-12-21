import { caption, format, numericScale, pointFill, seriesColor, stackSeries, svg, valueScale } from './render-chart-common.js';

function scatterScale(rows, axis, width, categoryCount, edge) {
  let low = Infinity, high = -Infinity;
  for (const { series, type } of rows) {
    if (type !== 'scatter') continue;
    series.values.forEach((value, i) => {
      const x = series.xValues ? series.xValues[i] : i + 1;
      if (!Number.isFinite(x) || value == null) return;
      low = Math.min(low, x); high = Math.max(high, x);
    });
  }
  if (low === Infinity) return numericScale(0, 1, axis);
  // In a category/XY combination, integer X values fall on category centres.
  if (categoryCount && low >= 1 && high <= categoryCount && axis.min == null && axis.max == null) {
    return numericScale(low, high, { min: edge ? 1 : 0.5, max: edge ? categoryCount : categoryCount + 0.5 });
  }
  if (low === high) { low -= 1; high += 1; }
  return numericScale(low, high, axis, Math.max(2, Math.min(8, Math.floor(width / 75))));
}

// Map the stacked start/end values before sorting layers. Each stack occupies
// one category slot regardless of how many lines or areas share the plot.
function plotRows(chart) {
  const stacks = stackSeries(chart.series), slots = new Map();
  const rows = chart.series.map((series, index) => {
    const type = series.type || chart.type, axis = series.axis || 0;
    const row = { series, type, axis, color: seriesColor(series, index), ...stacks[index] };
    if (type === 'column' || type === 'bar') {
      const stacked = series.grouping === 'stacked' || series.grouping === 'percentStacked';
      const key = stacked ? `${axis}/${series.groupIndex || 0}` : index;
      if (!slots.has(key)) slots.set(key, slots.size);
      row.slot = slots.get(key);
    }
    return row;
  });
  return { rows, bars: slots.size };
}

function marker(root, symbol, x, y, fill) {
  if (symbol === 'square') return svg(root, 'rect', { x: x - 3, y: y - 3, width: 6, height: 6, fill });
  if (symbol === 'diamond' || symbol === 'triangle') {
    const points = symbol === 'diamond' ? 'l4,4 -4,4 -4,-4Z' : 'l4,7 -8,0Z';
    return svg(root, 'path', { d: `M${x},${y - 4}${points}`, fill });
  }
  if (symbol === 'x' || symbol === 'plus') {
    const lines = symbol === 'x' ? 'm-3,-3l6,6m-6,0l6,-6' : 'm0,-4v8m-4,-4h8';
    return svg(root, 'path', { d: `M${x},${y}${lines}`, fill: 'none', stroke: fill, 'stroke-width': 2 });
  }
  return svg(root, 'circle', { cx: x, cy: y, r: 3, fill });
}

function linePath(points, smooth) {
  if (!smooth || points.length < 3) return 'M' + points.join('L');
  let d = 'M' + points[0];
  for (let i = 1; i < points.length; i++) {
    const b = points[i - 1], c = points[i], a = points[i - 2] || b, e = points[i + 1] || c;
    const left = b.map((v, k) => v + (c[k] - a[k]) / 6);
    const right = c.map((v, k) => v - (e[k] - b[k]) / 6);
    d += `C${left} ${right} ${c}`;
  }
  return d;
}

export function drawAxes(root, area, chart, text, length) {
  const { xAxis = {} } = chart;
  const { rows, bars } = plotRows(chart);
  const horizontal = chart.type === 'bar';
  const categoryCount = rows.reduce((n, row) => row.type === 'scatter' ? n : Math.max(n, row.ends.length), 0);
  const onlyXY = !categoryCount, categories = chart.categories.slice(0, categoryCount);
  const intervals = Math.max(2, Math.min(6, Math.floor((horizontal ? area.width / 2 : area.height) / 45)));
  const scales = [0, 1].map(index => {
    const group = rows.filter(row => row.axis === index);
    if (index && !group.length) return null;
    const axis = chart.axes?.[index] || { title: chart.axisTitle, format: chart.axisFormat };
    return valueScale(group, axis, intervals);
  });
  const [primary, secondary] = scales;
  const widest = labels => labels.reduce((w, label) => Math.max(w, length(label)), 0);
  const labelWidth = labels => Math.min(area.width * 0.25, widest(labels)) + 10;
  const leftWidth = labelWidth(horizontal ? categories : primary.labels);
  const rightWidth = !horizontal && secondary ? labelWidth(secondary.labels) : horizontal || onlyXY ? 24 : 6;
  const left = area.x + leftWidth + ((horizontal ? xAxis : primary).title ? 19 : 0);
  const right = area.x + area.width - rightWidth - (!horizontal && secondary?.title ? 19 : 0);
  const top = area.y + (horizontal && secondary ? (secondary.title ? 42 : 22) : 13);
  const edge = !bars && categories.length > 1 && rows.some(row => row.type === 'area');
  const rotate = !horizontal && !onlyXY && categories.some(name => length(name) > (right - left) / categories.length - 3);
  const labelHeight = rotate ? Math.min(area.height * 0.31, 88, widest(categories) * 0.75 + 15) : 24;
  const bottom = area.y + area.height - labelHeight - ((horizontal ? primary : xAxis).title ? 18 : 0);
  const width = right - left, height = bottom - top;
  const slot = (horizontal ? height : width) / Math.max(1, categories.length - (edge ? 1 : 0));
  const position = i => horizontal ? bottom - slot * (i + 0.5) : left + slot * (i + (edge ? 0 : 0.5));
  // Keep extreme out-of-range points safely outside the viewport without overflowing SVG coordinates.
  const ratio = (scale, value) => Math.min(1e4, Math.max(-1e4, scale.ratio(value)));
  const coord = (scale, value) => horizontal ? left + width * ratio(scale, value) : bottom - height * ratio(scale, value);
  const xScale = rows.some(row => row.type === 'scatter') && scatterScale(rows, xAxis, width, categoryCount, edge);
  const verticalTitle = (title, x) => text(title, 0, 0, height, 'middle', { transform: `translate(${x},${(top + bottom) / 2}) rotate(-90)` });
  for (const scale of scales) {
    if (!scale) continue;
    const second = scale === secondary;
    const gap = (horizontal ? width : height) / Math.max(1, scale.ticks.length - 1);
    const stride = Math.max(1, Math.ceil((horizontal ? 42 : 15) / gap));
    scale.ticks.forEach((tick, i) => {
      const p = coord(scale, tick);
      const ends = horizontal ? { x1: p, x2: p, y1: top, y2: bottom } : { y1: p, y2: p, x1: left, x2: right };
      if (!second) svg(root, 'line', { ...ends, stroke: tick ? '#e1e4e8' : '#a6a6a6' });
      if (i % stride) return;
      if (horizontal) text(scale.labels[i], p, second ? top - 12 : bottom + 13, gap * stride - 3);
      else if (second) text(scale.labels[i], right + 7, p, rightWidth - 7, 'start');
      else text(scale.labels[i], left - 7, p, leftWidth - 7, 'end');
    });
    if (scale.title) {
      if (horizontal) text(scale.title, (left + right) / 2, second ? top - 31 : bottom + 33, width);
      else verticalTitle(scale.title, second ? area.x + area.width - 6 : area.x + 6);
    }
  }
  if (xAxis.title) {
    if (horizontal) verticalTitle(xAxis.title, area.x + 6);
    else text(xAxis.title, (left + right) / 2, area.y + area.height - 7, width);
  }
  if (onlyXY) {
    const gap = width / Math.max(1, xScale.ticks.length - 1);
    const stride = Math.max(1, Math.ceil(44 / gap));
    xScale.ticks.forEach((value, i) => {
      const x = left + width * xScale.ratio(value);
      svg(root, 'line', { x1: x, x2: x, y1: top, y2: bottom, stroke: value ? '#e1e4e8' : '#a6a6a6' });
      if (!(i % stride)) text(format(value, xAxis.format), x, bottom + 14, gap * stride - 3);
    });
  } else {
    const stride = Math.max(1, Math.ceil((rotate ? 21 : 16) / slot));
    categories.forEach((name, i) => {
      if (i % stride) return;
      if (horizontal) text(name, left - 7, position(i), leftWidth - 7, 'end');
      else if (rotate) text(name, 0, 0, Math.min((labelHeight - 12) * 1.4, position(i) * 1.35), 'end',
        { transform: `translate(${position(i)},${bottom + 10}) rotate(-45)`, 'font-size': 11 });
      else text(name, position(i), bottom + 14, slot - 2);
    });
  }
  // A local viewport clips paths at saved axis bounds without document-global clip IDs.
  const plot = svg(root, 'svg', { x: left, y: top, width, height, viewBox: `${left} ${top} ${width} ${height}`, overflow: 'hidden' });
  const order = { area: 0, column: 1, bar: 1, line: 2, scatter: 2 };
  rows.sort((a, b) => order[a.type] - order[b.type]);
  for (const { series: s, type, color, axis, starts, ends, slot: column } of rows) {
    const scale = scales[axis], scatter = type === 'scatter', filled = type === 'area';
    const bar = bars ? slot / (bars + Math.max(0, Math.min(5, (s.gapWidth ?? chart.gapWidth ?? 150) / 100))) : 0;
    const style = s.scatterStyle || 'marker';
    const smooth = s.smooth || (scatter && style.startsWith('smooth'));
    const line = type === 'line' || (scatter && style !== 'marker' && style !== 'none');
    const dots = s.marker !== 'none' && (type === 'line' || (scatter && /marker/i.test(style)));
    const path = line || filled ? svg(plot, 'path', { stroke: color, 'stroke-width': filled ? 0.7 : 2,
      'stroke-linejoin': 'round', fill: filled ? color : 'none' }) : null;
    let points = [], baseline = [], d = '';
    function finishSegment() {
      if (!points.length) return;
      d += linePath(points, smooth);
      if (filled) d += 'L' + baseline.reverse().join('L') + 'Z';
      points = []; baseline = [];
    }
    ends.forEach((end, i) => {
      const value = s.values[i], x = scatter ? (s.xValues ? s.xValues[i] : i + 1) : null;
      if (end == null || (scatter && !Number.isFinite(x))) { finishSegment(); return; }
      const category = scatter ? format(x, xAxis.format) : categories[i];
      const center = scatter ? left + width * ratio(xScale, x)
        : position(i) + (column == null ? 0 : (column - (bars - 1) / 2) * bar);
      const p = coord(scale, end), base = coord(scale, starts[i]);
      const visible = end >= scale.min && end <= scale.max && (!scatter || (x >= xScale.min && x <= xScale.max));
      const fill = pointFill(s, i, color);
      let mark;
      if (column != null) {
        const size = Math.abs(base - p), start = Math.min(base, p);
        const box = horizontal ? { x: start, y: center - bar / 2, width: size, height: bar }
          : { x: center - bar / 2, y: start, width: bar, height: size };
        mark = svg(plot, 'rect', { ...box, fill });
      } else {
        if (path) points.push([center, p]);
        if (filled) baseline.push([center, base]);
        if (dots && visible) mark = marker(root, s.marker, center, p, fill);
      }
      if (mark) svg(mark, 'title', {}, `${category}  ${s.name || ''}  ${format(value, s.labelFormat)}`);
      const label = caption(s, category, value, s.grouping === 'percentStacked' ? end - starts[i] : undefined);
      if (!label || !visible) return;
      const inside = (column != null || filled) && (s.grouping === 'stacked' || s.grouping === 'percentStacked');
      const available = scatter ? 72 : slot / (column == null ? 1 : bars);
      if (inside && Math.abs(base - p) >= 14) {
        const mid = (p + base) / 2;
        text(label, horizontal ? mid : center, horizontal ? center : mid, horizontal ? Math.abs(base - p) : available, 'middle',
          { 'font-size': 11, fill: '#fff', stroke: '#0006', 'stroke-width': 2, 'paint-order': 'stroke' });
      } else if (horizontal) text(label, p + (value < 0 ? -4 : 4), center, value < 0 ? p - left : area.x + area.width - p, value < 0 ? 'end' : 'start');
      else if (available >= 18) text(label, center, p + (value < 0 ? 10 : -10), available - 2, 'middle', { 'font-size': 11 });
    });
    finishSegment();
    if (path) path.setAttribute('d', d);
  }
}

export function drawRadar(root, area, chart, text, length) {
  const { series, categories } = chart, count = categories.length;
  const scale = valueScale(series.map(s => ({ series: s, ends: s.values })), chart.axes?.[0] || { format: chart.axisFormat }, 4);
  const cx = area.x + area.width / 2, cy = area.y + area.height / 2;
  const margin = Math.min(area.width * 0.22, categories.reduce((max, label) => Math.max(max, length(label)), 0) + 16);
  const radius = Math.min(area.width / 2 - margin, area.height / 2 - 22);
  const point = (i, r) => [cx + r * Math.sin(i * Math.PI * 2 / count), cy - r * Math.cos(i * Math.PI * 2 / count)];
  const stride = Math.max(1, Math.ceil(count * 25 / (2 * Math.PI * radius)));
  const ringStride = Math.max(1, Math.ceil((scale.ticks.length - 1) * 12 / radius));
  for (const [index, tick] of scale.ticks.entries()) {
    if (index % ringStride) continue;
    const r = scale.ratio(tick) * radius;
    if (r > 0) svg(root, 'polygon', { points: categories.map((_, i) => point(i, r)).join(' '), stroke: tick ? '#d4d8de' : '#999', fill: 'none' });
  }
  categories.forEach((category, i) => {
    const [x, y] = point(i, radius);
    svg(root, 'line', { x1: cx, y1: cy, x2: x, y2: y, stroke: '#d4d8de' });
    if (i % stride) return;
    const [tx, ty] = point(i, radius + 13);
    const centered = Math.abs(tx - cx) < 5;
    text(category, tx, ty, centered ? area.width / 2 : area.width / 2 - Math.abs(tx - cx),
      centered ? 'middle' : tx > cx ? 'start' : 'end');
  });
  series.forEach((s, j) => {
    const color = seriesColor(s, j), filled = s.radarStyle === 'filled';
    const points = s.values.map((value, i) => value == null ? null : point(i, radius * Math.max(0, Math.min(1, scale.ratio(value)))));
    const path = points.map((p, i) => p ? (points[i - 1] ? 'L' : 'M') + p : '').join('');
    svg(root, 'path', { d: path + (points.length === count && points.every(Boolean) ? 'Z' : ''),
      stroke: color, 'stroke-width': 2, fill: filled ? color : 'none', 'fill-opacity': 0.42, 'stroke-linejoin': 'round' });
    points.forEach((p, i) => {
      if (!p) return;
      const [x, y] = p, value = s.values[i];
      if (s.marker !== 'none' && (s.radarStyle === 'marker' || s.marker)) {
        const dot = marker(root, s.marker, x, y, s.colors?.[i] || color);
        svg(dot, 'title', {}, `${categories[i]}  ${s.name || ''}  ${format(value, s.labelFormat)}`);
      }
      const label = caption(s, categories[i], value);
      if (label) text(label, x, y - 10, radius, 'middle', { 'font-size': 11 });
    });
  });
  scale.ticks.forEach((tick, i) => {
    if (!(i % ringStride)) text(scale.labels[i], cx - 5, cy - scale.ratio(tick) * radius, radius, 'end', { 'font-size': 10 });
  });
}
