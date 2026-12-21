import { attr, children, drawingColor, elements, EMU_PER_PIXEL, first, numberAttr, onOff, relationshipId, relationships, warn, xmlPart } from './ooxml-common.js';
import { coordinate, MAX_COLUMNS, MAX_ROWS } from './xlsx-grid.js';
import { formatSpreadsheetValue } from '../spreadsheet-format.js';

const setting = (node, name) => attr(first(node, name), 'val');
const option = (node, name, fallback) => numberAttr(first(node, name), 'val', fallback);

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

function readChart(doc, context) {
  const chart = first(doc.documentElement, 'chart'), plot = first(chart, 'plotArea');
  const plots = children(plot).filter(node => node.localName.endsWith('Chart'));
  const group = plots[0];
  const type = { barChart: setting(group, 'barDir') === 'bar' ? 'bar' : 'column',
    pieChart: 'pie', doughnutChart: 'doughnut', lineChart: 'line' }[group?.localName];
  const items = children(group, 'ser');
  if (plots.length !== 1 || !type || ['stacked', 'percentStacked'].includes(setting(group, 'grouping')) ||
      (['pie', 'doughnut'].includes(type) && items.length !== 1)) {
    warn(context.warnings, '部分工作表图表类型或组合方式尚不支持。');
    return null;
  }
  context.visibleOnly = !first(chart, 'plotVisOnly') || onOff(first(chart, 'plotVisOnly'));
  const series = [];
  let categories = [];
  for (const item of items) {
    // Apply the same visibility mask to values, labels and point colors, even with mixed caches.
    const hidden = new Set();
    const raw = data(first(item, 'val'), context, true, hidden);
    const names = data(first(item, 'cat'), context, false, hidden);
    const indices = Array.from(raw.keys()).filter(i => !hidden.has(i));
    const values = indices.map(i => {
      const value = raw[i];
      return value != null && String(value).trim() && Number.isFinite(+value) ? +value : null;
    });
    if (!values.length) continue;
    if (!categories.length && names.length) categories = indices.map(i => names[i]);
    const properties = first(item, 'spPr');
    const color = drawingColor(first(type === 'line' ? first(properties, 'ln') : properties, 'solidFill'), context.theme);
    const colors = [];
    for (const point of children(item, 'dPt')) {
      const index = option(point, 'idx', -1);
      if (Number.isInteger(index) && index >= 0 && index < raw.length) colors[index] = drawingColor(first(first(point, 'spPr'), 'solidFill'), context.theme);
    }
    const labels = first(item, 'dLbls') || first(group, 'dLbls');
    const name = label(item, context);
    series.push({ name, values, color, colors: hidden.size ? indices.map(i => colors[i]) : colors, showValue: onOff(first(labels, 'showVal')),
      showPercent: onOff(first(labels, 'showPercent')), showCategory: onOff(first(labels, 'showCatName')),
      showSeries: onOff(first(labels, 'showSerName')), labelFormat: attr(first(labels, 'numFmt'), 'formatCode') });
    context.budget.points -= raw.length;
  }
  if (!series.some(s => s.values.some(Number.isFinite))) {
    warn(context.warnings, '部分图表没有可读取的数据，已跳过。');
    return null;
  }
  const count = Math.max(...series.map(s => s.values.length));
  categories = Array.from({ length: count }, (_, i) => String(categories[i] ?? i + 1));
  const legend = first(chart, 'legend'), axis = first(plot, 'valAx');
  return { type, title: label(first(chart, 'title'), context), legend: legend ? setting(legend, 'legendPos') || 'r' : null,
    categories, series, axisTitle: label(first(axis, 'title'), context), axisFormat: attr(first(axis, 'numFmt'), 'formatCode'),
    gapWidth: option(group, 'gapWidth', 150), firstAngle: option(group, 'firstSliceAng', 0), holeSize: option(group, 'holeSize', 50) };
}

export function readSheetCharts(parts, drawing, context) {
  const charts = [];
  const { warnings, budget } = context;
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
      if (budget.charts <= 0 || budget.points <= 0) {
        warn(warnings, '工作簿图表数量或数据点过多，已停止读取后续图表。');
        break;
      }
      budget.charts--;
      try {
        const rel = rels.get(relationshipId(ref));
        if (!rel?.target || !rel.type.endsWith('/chart')) throw new Error('图表关系缺失');
        const anchor = readAnchor(node);
        const chart = readChart(xmlPart(parts, rel.target), context);
        if (chart) charts.push({ ...chart, anchor });
      } catch {
        warn(warnings, '部分工作表图表数据无效、缺失或超出预览范围，已跳过。');
      }
    }
  } catch {
    warn(context.warnings, '部分工作表绘图部件缺失或无效，未显示其中的图表。');
  }
  return charts;
}
