import { formatSpreadsheetValue } from './spreadsheet-format.js';

export const palette = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'];
const number = new Intl.NumberFormat('en-US', { maximumFractionDigits: 6 });
export const format = (value, code) => code && code !== 'General' ? formatSpreadsheetValue(value, code) : number.format(value);
export const seriesColor = (series, index) => series.color || palette[index % palette.length];
export const pointFill = (series, index, base) => series.colors?.[index] || (series.varyColors ? palette[index % palette.length] : base);

export function svg(parent, tag, attributes, content) {
  const element = document.createElementNS('http://www.w3.org/2000/svg', tag);
  for (const [key, value] of Object.entries(attributes)) element.setAttribute(key, value);
  if (content !== undefined) element.textContent = content;
  parent?.append(element);
  return element;
}

export function caption(series, category, value, share) {
  const parts = [];
  if (series.showSeries) parts.push(series.name);
  if (series.showCategory) parts.push(category);
  const percent = series.showPercent && share !== undefined;
  const percentFormat = series.labelFormat?.includes('%');
  if (series.showValue) parts.push(format(value, percent && percentFormat ? undefined : series.labelFormat));
  if (percent) parts.push(format(share, percentFormat ? series.labelFormat : '0%'));
  return parts.filter(Boolean).join(series.separator?.replace(/[\r\n]+/g, ' ') ?? ', ');
}

// Each chart group stacks separately. Negative values extend below zero, and
// percentages use the sum of magnitudes in the same category.
export function stackSeries(series) {
  const groups = new Map();
  const groupFor = s => {
    const key = [s.groupIndex, s.axis, s.type, s.grouping].join('/');
    if (!groups.has(key)) groups.set(key, { totals: [], positive: [], negative: [] });
    return groups.get(key);
  };
  for (const s of series) {
    if (s.grouping !== 'percentStacked') continue;
    const { totals } = groupFor(s);
    s.values.forEach((value, i) => { totals[i] = (totals[i] || 0) + Math.abs(value); });
  }
  return series.map(s => {
    const starts = Array(s.values.length).fill(0);
    if (s.grouping !== 'stacked' && s.grouping !== 'percentStacked') return { starts, ends: s.values };
    const { positive, negative, totals } = groupFor(s);
    const ends = s.values.map((value, i) => {
      if (value == null) return null;
      const running = value < 0 ? negative : positive;
      starts[i] = running[i] || 0;
      running[i] = starts[i] + value / (totals[i] || 1);
      return running[i];
    });
    return { starts, ends };
  });
}

export function numericScale(low, high, axis = {}, intervals = 5) {
  const fixedMin = Number.isFinite(axis.min), fixedMax = Number.isFinite(axis.max);
  if (fixedMin) low = axis.min;
  if (fixedMax) high = axis.max;
  if (!(high > low)) {
    if (fixedMax) low = high - (Math.abs(high) || 1);
    else high = low + (Math.abs(low) || 1);
  }
  const raw = (high - low) / intervals;
  const unit = 10 ** Math.floor(Math.log10(raw));
  // Ignore unusably small explicit steps instead of allocating unbounded tick lists.
  const step = axis.majorUnit > 0 && (high - low) / axis.majorUnit <= 100 ? axis.majorUnit
    : ([1, 2, 2.5, 5, 10].find(n => n * unit >= raw) || 10) * unit;
  let min = fixedMin ? low : Math.floor(low / step + 1e-10) * step;
  let max = fixedMax ? high : min + Math.ceil((high - min) / step - 1e-10) * step;
  const count = Math.floor((max - min) / step + 1e-10) + 1;
  // Rounding a finite value near Number.MAX_VALUE up to the next tick can overflow.
  let ticks;
  if (count > 0 && count <= 102 && max > min && Number.isFinite(max - min)) {
    ticks = Array.from({ length: count }, (_, i) => Number((min + step * i).toPrecision(12)));
  } else {
    min = Math.max(-Number.MAX_VALUE, low); max = Math.min(Number.MAX_VALUE, high);
    ticks = [min, max];
  }
  const factor = Number.isFinite(max - min) ? 1 : 2;
  const ratio = value => (value / factor - min / factor) / (max / factor - min / factor);
  return { min, max, ticks, ratio };
}

export function valueScale(rows, axis, intervals) {
  let low = 0, high = 0;
  for (const row of rows) for (const value of row.ends) {
    if (value == null) continue;
    low = Math.min(low, value); high = Math.max(high, value);
  }
  const percent = rows.length && rows.every(row => row.series.grouping === 'percentStacked');
  const code = percent && (!axis.format || axis.format === 'General') ? '0%' : axis.format;
  if (percent) {
    low = low < 0 ? -1 : 0;
    high = high > 0 || !low ? 1 : 0;
  }
  const scale = numericScale(low, high, axis, intervals);
  return { ...scale, title: axis.title, labels: scale.ticks.map(value => format(value, code)) };
}
