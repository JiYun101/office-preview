import { attr, children, elements, EMU_PER_PIXEL, first, numberAttr, onOff, relationshipId, relationships, warn, xmlPart } from './ooxml-common.js';
import { readDrawingColor } from './ooxml-paint.js';
import { coordinate, MAX_COLUMNS, MAX_ROWS } from './xlsx-grid.js';
import { formatSpreadsheetValue } from '../spreadsheet-format.js';

const setting = (node, name) => attr(first(node, name), 'val');
function option(node, name, fallback) {
  const value = setting(node, name).replace(/%$/, '');
  return value && Number.isFinite(+value) ? +value : fallback;
}

export const createChartBudget = () => ({ charts: 100, points: 50000 });

function marker(node) {
  const row = Number(first(node, 'row')?.textContent), col = Number(first(node, 'col')?.textContent);
  const x = Number(first(node, 'colOff')?.textContent || 0) / EMU_PER_PIXEL;
  const y = Number(first(node, 'rowOff')?.textContent || 0) / EMU_PER_PIXEL;
  if (!Number.isInteger(row) || row < 0 || row >= MAX_ROWS || !Number.isInteger(col) || col < 0 || col >= MAX_COLUMNS ||
      !Number.isFinite(x + y) || Math.abs(x) > 32768 || Math.abs(y) > 32768) throw new Error('图表锚点超出范围');
  return { col, row, x, y };
}

function readAnchor(node) {
  const pos = first(node, 'pos');
  const from = pos ? { col: 0, row: 0, x: numberAttr(pos, 'x') / EMU_PER_PIXEL, y: numberAttr(pos, 'y') / EMU_PER_PIXEL } : marker(first(node, 'from'));
  if (node.localName === 'twoCellAnchor') return { from, to: marker(first(node, 'to')) };
  const ext = first(node, 'ext');
  const width = numberAttr(ext, 'cx') / EMU_PER_PIXEL, height = numberAttr(ext, 'cy') / EMU_PER_PIXEL;
  if (width <= 0 || height <= 0 || width > 32768 || height > 32768 ||
      from.x > MAX_COLUMNS * 2000 || from.y > MAX_ROWS * 2000) throw new Error('图表大小超出范围');
  return { from, width, height };
}

// Only follow a single local row or column. Never evaluate chart expressions or open another workbook.
function referencedCells(formula, context, numeric, cached, hidden) {
  // A Word or PowerPoint chart can reference a worksheet in another package.
  // Its own cache is authoritative. Never resolve that name against the host document.
  if (!context.sheet) return cached;
  const match = /^=?(?:(?:'((?:[^']|'')+)'|([^'![\]]+))!)?(\$?[a-z]{1,3}\$?\d+)(?::(\$?[a-z]{1,3}\$?\d+))?$/i.exec(formula.trim());
  if (!match) return cached;
  const name = match[1]?.replaceAll("''", "'") || match[2];
  const sheet = name ? context.sources.get(name.toLowerCase()) : context.sheet;
  if (!sheet) return cached;
  const start = coordinate(match[3]), end = match[4] ? coordinate(match[4]) : start;
  const rows = end.row - start.row, cols = end.col - start.col;
  if (rows < 0 || cols < 0 || (rows && cols)) return cached;
  const count = rows + cols + 1;
  if (cached.length && (cached.length !== count || !hidden || !context.visibleOnly)) return cached;
  if (count > context.budget.points) throw new Error('图表数据过多');
  const result = [];
  for (let i = 0; i < count; i++) {
    const row = start.row + (rows ? i : 0), col = start.col + (cols ? i : 0);
    if (context.visibleOnly && (sheet.hiddenRows[row] || sheet.hiddenColumns[col])) hidden?.add(i);
    if (cached.length) continue;
    const cell = sheet.rows[row]?.[col];
    result.push(numeric ? cell?.value : formatSpreadsheetValue(cell?.value, cell?.style?.format, sheet));
  }
  return cached.length ? cached : result;
}

function data(node, context, numeric = false, hidden) {
  const source = children(node).find(child => ['strRef', 'numRef', 'strLit', 'numLit'].includes(child.localName));
  if (!source) return [];
  const cache = first(source, 'strCache') || first(source, 'numCache') || source;
  const points = children(cache, 'pt');
  const count = points.length ? option(cache, 'ptCount', 0) : 0;
  if (!Number.isInteger(count) || count < 0 || count > context.budget.points) throw new Error('图表数据过多');
  const values = Array(count).fill(null);
  const format = first(cache, 'formatCode')?.textContent;
  for (const point of points) {
    const index = numberAttr(point, 'idx', -1);
    if (!Number.isInteger(index) || index < 0 || index >= context.budget.points) throw new Error('图表数据索引无效');
    const value = first(point, 'v')?.textContent ?? '';
    values[index] = !numeric && format && value && Number.isFinite(+value)
      ? formatSpreadsheetValue(+value, format, context.sheet) : value;
  }
  const formula = first(source, 'f')?.textContent;
  return formula ? referencedCells(formula, context, numeric, values, hidden) : values;
}

function label(node, context) {
  const tx = first(node, 'tx');
  const rich = elements(first(tx, 'rich'), 't').map(t => t.textContent).join('');
  return rich || first(tx, 'v')?.textContent || data(tx, context)[0] || '';
}

function readAxis(node, context) {
  const scale = first(node, 'scaling');
  return {
    min: option(scale, 'min'), max: option(scale, 'max'), majorUnit: option(node, 'majorUnit'),
    title: label(first(node, 'title'), context), format: attr(first(node, 'numFmt'), 'formatCode'),
  };
}

function plotType(group) {
  if (['barChart', 'bar3DChart'].includes(group.localName)) return setting(group, 'barDir') === 'bar' ? 'bar' : 'column';
  return { pieChart: 'pie', pie3DChart: 'pie', doughnutChart: 'doughnut', lineChart: 'line',
    areaChart: 'area', scatterChart: 'scatter', radarChart: 'radar' }[group.localName];
}

function readView(chart) {
  const view = first(chart, 'view3D');
  return {
    rotX: option(view, 'rotX'), rotY: option(view, 'rotY'), perspective: option(view, 'perspective'),
    depthPercent: option(view, 'depthPercent'), hPercent: option(view, 'hPercent'),
    rAngAx: first(view, 'rAngAx') ? onOff(first(view, 'rAngAx')) : undefined,
  };
}

const numeric = value => value != null && String(value).trim() && Number.isFinite(+value) ? +value : null;

function readSeries(item, group, info, context, categories) {
  // Values, category names, XY pairs and per-point styling share the same source indices.
  const hidden = new Set();
  const scatter = info.type === 'scatter';
  const raw = data(first(item, scatter ? 'yVal' : 'val'), context, true, hidden);
  if (!raw.length) return null;
  const domain = first(item, scatter ? 'xVal' : 'cat');
  const names = data(domain, context, scatter, hidden);
  const indices = Array.from(raw.keys()).filter(i => !hidden.has(i));
  if (!indices.length) return null;
  // Only a genuinely omitted X series means 1, 2, ... . An unresolved reference
  // or a hole in a saved X cache must not turn into a made-up coordinate.
  const xValues = scatter ? indices.map(i => domain ? numeric(names[i]) : i + 1) : undefined;
  const values = indices.map((i, j) => scatter && xValues[j] === null ? null : numeric(raw[i]));
  if (!scatter && names.length) indices.forEach((i, j) => { categories[j] ??= names[i]; });

  const properties = first(item, 'spPr'), marker = first(item, 'marker');
  const line = first(properties, 'ln');
  const isLine = info.type === 'line' || scatter || (info.type === 'radar' && info.radarStyle !== 'filled');
  const fillColor = node => readDrawingColor(first(node, 'solidFill'), context.theme)?.color;
  const color = (isLine && fillColor(line)) || fillColor(first(marker, 'spPr')) || fillColor(properties);
  const colors = [], explosions = [];
  for (const point of children(item, 'dPt')) {
    const index = option(point, 'idx', -1);
    if (!Number.isInteger(index) || index < 0 || index >= raw.length) continue;
    colors[index] = fillColor(first(point, 'spPr'));
    if (first(point, 'explosion')) explosions[index] = option(point, 'explosion');
  }
  const filtered = list => hidden.size && list.length ? indices.map(i => list[i]) : list;
  const labels = first(item, 'dLbls'), defaults = first(group, 'dLbls');
  const labelOption = name => first(labels, name) || first(defaults, name);
  const result = {
    ...info, name: label(item, context), values, xValues, color, colors: filtered(colors),
    shape: setting(item, 'shape') || setting(group, 'shape'), explosion: option(item, 'explosion', 0),
    explosions: filtered(explosions), marker: setting(marker, 'symbol') || undefined,
    smooth: onOff(first(item, 'smooth') || first(group, 'smooth')),
    showValue: onOff(labelOption('showVal')), showPercent: onOff(labelOption('showPercent')),
    showCategory: onOff(labelOption('showCatName')), showSeries: onOff(labelOption('showSerName')),
    labelFormat: attr(labelOption('numFmt'), 'formatCode'), separator: labelOption('separator')?.textContent,
  };
  if (scatter && first(line, 'noFill')) result.scatterStyle = 'marker';
  context.budget.points -= raw.length;
  return result;
}

function readChart(doc, context) {
  const chart = first(doc.documentElement, 'chart'), plot = first(chart, 'plotArea');
  const plots = children(plot).filter(node => node.localName.endsWith('Chart'));
  const group = plots[0], types = plots.map(plotType), type = types[0];
  const is3D = group?.localName.endsWith('3DChart');
  const canCombine = plots.every((p, i) => !p.localName.endsWith('3DChart') &&
    (type === 'bar' ? types[i] === 'bar' : ['column', 'line', 'area', 'scatter'].includes(types[i])));
  if (!type || (plots.length > 1 && !canCombine) ||
      (['pie', 'doughnut'].includes(type) && children(group, 'ser').length !== 1)) {
    warn(context.warnings, '部分图表类型或组合方式尚不支持。');
    return null;
  }

  // Scatter uses two value axes. Group references, not XML element order,
  // distinguish X from Y and pair a combination chart with its secondary axis.
  const valueAxes = children(plot, 'valAx');
  const byId = new Map(valueAxes.map(axis => [setting(axis, 'axId'), axis]));
  const groups = plots.map((node, groupIndex) => {
    const kind = types[groupIndex];
    const ids = children(node, 'axId').map(id => attr(id, 'val'));
    const axes = ids.map(id => byId.get(id)).filter(Boolean);
    const scatter = kind === 'scatter';
    const x = scatter ? axes.find(a => ['b', 't'].includes(setting(a, 'axPos'))) || axes[0] || valueAxes[0] : null;
    const y = axes.find(a => a !== x) || valueAxes.find(a => a !== x);
    return { node, x, y, info: {
      type: kind, groupIndex, grouping: setting(node, 'grouping') || (['column', 'bar'].includes(kind) ? 'clustered' : 'standard'),
      gapWidth: option(node, 'gapWidth', 150),
      radarStyle: kind === 'radar' ? setting(node, 'radarStyle') || 'standard' : undefined,
      scatterStyle: scatter ? setting(node, 'scatterStyle') || 'marker' : undefined,
    } };
  });
  const yAxes = [...new Set(groups.map(g => g.y))];
  if (yAxes.length > 2) {
    warn(context.warnings, '暂不支持超过两组数值轴的组合图。');
    return null;
  }
  const secondarySide = type === 'bar' ? 't' : 'r';
  if (yAxes.length === 2 && setting(yAxes[0], 'axPos') === secondarySide) yAxes.reverse();
  const axes = yAxes.map(axis => readAxis(axis, context));
  const xAxis = readAxis(groups.find(g => g.x)?.x || first(plot, 'catAx') || first(plot, 'dateAx'), context);
  const title = label(first(chart, 'title'), context), legend = first(chart, 'legend');
  context.visibleOnly = !first(chart, 'plotVisOnly') || onOff(first(chart, 'plotVisOnly'));
  const series = [], categories = [];
  const accents = Array.from({ length: 6 }, (_, i) => context.theme?.['accent' + (i + 1)]);
  for (const { node, y, info } of groups) {
    info.axis = yAxes.indexOf(y);
    const items = children(node, 'ser').sort((a, b) => option(a, 'order', 0) - option(b, 'order', 0));
    const vary = items.length === 1 && onOff(first(node, 'varyColors')) && ['column', 'bar'].includes(info.type);
    for (const item of items) {
      const entry = readSeries(item, node, info, context, categories);
      if (!entry) {
        warn(context.warnings, '部分图表系列缺少可见数据，已跳过。');
        continue;
      }
      if (vary && !entry.color) {
        entry.varyColors = true;
        entry.colors = entry.values.map((_, i) => entry.colors[i] || accents[i % accents.length]);
      } else if (!['pie', 'doughnut'].includes(type)) entry.color ||= accents[series.length % accents.length];
      series.push(entry);
    }
  }
  if (!series.some(s => s.values.some(Number.isFinite))) {
    warn(context.warnings, '部分图表没有可读取的数据，已跳过。');
    return null;
  }
  const count = Math.max(...series.map(s => s.values.length));
  return {
    type, title, legend: legend ? setting(legend, 'legendPos') || 'r' : null, accents,
    categories: Array.from({ length: count }, (_, i) => String(categories[i] ?? i + 1)),
    series, axes, xAxis, axisTitle: axes[0].title, axisFormat: axes[0].format,
    grouping: groups[0].info.grouping, gapWidth: groups[0].info.gapWidth, gapDepth: option(group, 'gapDepth', 150),
    shape: setting(group, 'shape'), firstAngle: option(group, 'firstSliceAng', 0), holeSize: option(group, 'holeSize', 50),
    view3D: is3D ? readView(chart) : undefined,
  };
}

export function readOfficeChart(parts, rel, context) {
  const { budget, warnings } = context;
  if (budget.charts <= 0 || budget.points <= 0) {
    warn(warnings, '文档图表数量或数据点过多，已停止读取后续图表。');
    return null;
  }
  budget.charts--;
  try {
    if (!rel?.target || !rel.type.endsWith('/chart')) throw new Error('图表关系缺失');
    return readChart(xmlPart(parts, rel.target), { ...context });
  } catch {
    warn(warnings, '部分图表数据无效、缺失或超出预览范围，已跳过。');
    return null;
  }
}

export function readSheetCharts(parts, drawing, context) {
  const charts = [];
  const { warnings } = context;
  try {
    const file = relationships(parts, drawing.path, warnings).get(drawing.id);
    if (!file?.target || !file.type.endsWith('/drawing')) throw new Error('绘图关系缺失');
    const doc = xmlPart(parts, file.target), rels = relationships(parts, file.target, warnings);
    for (const node of children(doc.documentElement)) {
      const ref = elements(first(node, 'graphicFrame'), 'chart')[0];
      if (!ref) {
        warn(warnings, '工作表中部分图片或绘图对象尚未显示。');
        continue;
      }
      try {
        const anchor = readAnchor(node);
        const chart = readOfficeChart(parts, rels.get(relationshipId(ref)), context);
        if (chart) charts.push({ ...chart, anchor });
      } catch {
        warn(warnings, '部分工作表图表位置或尺寸无效，已跳过。');
      }
    }
  } catch {
    warn(context.warnings, '部分工作表绘图部件缺失或无效，未显示其中的图表。');
  }
  return charts;
}
