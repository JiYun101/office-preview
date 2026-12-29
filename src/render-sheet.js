import { formatSpreadsheetValue } from './spreadsheet-format.js';
import { renderSheetChart } from './render-sheet-chart.js';
import { MAX_ROWS, MAX_COLUMNS } from './parsers/xlsx-grid.js';

function node(tag, className = '', text) {
  const element = document.createElement(tag); element.className = className;
  if (text !== undefined) element.textContent = String(text);
  return element;
}
function columnName(index) {
  let result = '';
  for (let value = index + 1; value > 0; value = Math.floor((value - 1) / 26)) result = String.fromCharCode(65 + (value - 1) % 26) + result;
  return result;
}
function indexAt(offsets, position) {
  let low = 0, high = offsets.length - 1;
  while (low < high) {
    const middle = Math.floor((low + high + 1) / 2);
    if (offsets[middle] <= position) low = middle; else high = middle - 1;
  }
  return Math.min(low, offsets.length - 2);
}

function layoutAxis(count, hidden, sizeAt) {
  const indices = [], offsets = [0], positions = [0];
  function extend(limit, pixels = Infinity) {
    for (let index = positions.length - 1; index < limit && offsets.at(-1) < pixels; index++) {
      const size = hidden?.[index] ? 0 : sizeAt(index);
      if (size > 0) {
        indices.push(index);
        offsets.push(offsets.at(-1) + size);
      }
      positions.push(indices.length);
    }
  }
  extend(count);
  return { indices, offsets, positions, extend };
}

// Only the visible rows/columns exist as cells. The spacer retains the complete
// worksheet geometry, so scrolling never changes the file's row/column sizes.
export function renderSheet(model, viewport, content, auxiliary, options = {}) {
  const { runStyle, fontStack } = options;
  if (typeof runStyle !== 'function' || typeof fontStack !== 'function') throw new TypeError('Sheet rendering requires the shared font/style helpers.');
  const ROW_HEADER = 45, COLUMN_HEADER = 31, MAX_CELL_SIZE = 2000;
  const currentScale = () => parseFloat(getComputedStyle(content).zoom) || 1;
  const sheets = model.sheets?.length ? model.sheets : [{ name: '数据', rows: [] }];
  const formatted = model.format === 'xls';
  const measure = document.createElement('canvas').getContext('2d');
  const layouts = new Map();
  let selected = 0, disposed = false, frame = 0, windowKey = '', selectedAddress = '', drag = null, fitWidth = 0;
  content.style.padding = '0';
  const spacer = node('div', 'op-sheet-spacer');
  Object.assign(spacer.style, { position: 'relative', background: '#fff' });
  content.replaceChildren(spacer); auxiliary.replaceChildren();
  let tabButtons = [];
  if (sheets.length > 1) {
    const tabs = node('div', 'op-tabs'); tabs.setAttribute('role', 'tablist'); tabs.setAttribute('aria-label', '工作表');
    tabButtons = sheets.map((sheet, index) => {
      const tab = node('button', '', sheet.name); tab.type = 'button'; tab.setAttribute('role', 'tab');
      tab.onclick = () => { cancelResize(); selected = index; selectedAddress = ''; windowKey = ''; viewport.scrollTo(0, 0); draw(); };
      tabs.append(tab); return tab;
    });
    auxiliary.append(tabs);
  }

  function layoutFor(index) {
    if (layouts.has(index)) return layouts.get(index);
    const sheet = sheets[index];
    let rowCount = sheet.rows.length, colCount = sheet.rows.reduce((max, row) => Math.max(max, row?.length || 0), 1);
    for (const merge of sheet.merges || []) { rowCount = Math.max(rowCount, merge.endRow + 1); colCount = Math.max(colCount, merge.endCol + 1); }
    for (const { anchor: { from, to } } of sheet.charts || []) {
      rowCount = Math.max(rowCount, from.row, to?.row ?? 0);
      colCount = Math.max(colCount, from.col, to?.col ?? 0);
    }
    let digit = 7;
    if (formatted && sheet.defaultFont) {
      measure.font = `${sheet.defaultFont.fontSize || 14}px ${fontStack(sheet.defaultFont.fontFamily || 'Arial')}`;
      digit = Math.max(...Array.from('0123456789', character => measure.measureText(character).width));
    }
    const columnAxis = layoutAxis(colCount, sheet.hiddenColumns, col => {
      const units = sheet.columnWidthUnits?.[col] ?? sheet.defaultColumnWidthUnits;
      const size = units !== undefined && sheet.defaultFont ? units / 256 * digit + 5 : sheet.columnWidths?.[col] ?? sheet.defaultColumnWidth ?? 105;
      return Math.max(1, Math.min(MAX_CELL_SIZE, size));
    });
    const rowAxis = layoutAxis(rowCount, sheet.hiddenRows, row => {
      let height = sheet.rowHeights?.[row] ?? sheet.defaultRowHeight ?? (formatted ? 20 : 31);
      // CSV/XLSX values can contain deliberate line breaks. Preserve those
      // without allowing content-driven table growth to corrupt scroll offsets.
      if (!formatted && sheet.rowHeights?.[row] === undefined && sheet.defaultRowHeight === undefined) {
        for (const cell of sheet.rows[row] || []) {
          if (cell?.value !== undefined) height = Math.max(height, String(cell.value).split(/\r\n|\r|\n/).length * 19.5 + 10);
        }
      }
      return Math.max(0, height);
    });
    const result = { sheet, rowAxis, columnAxis, charts: (sheet.charts || []).map(chart => ({ chart })) };
    layouts.set(index, result); return result;
  }
  function positionCharts({ charts, columnAxis, rowAxis }) {
    const leftAt = ({ col, x = 0 }) => columnAxis.offsets[columnAxis.positions[col]] + x;
    const topAt = ({ row, y = 0 }) => rowAxis.offsets[rowAxis.positions[row]] + y;
    const nodes = [];
    let right = 0, bottom = 0;
    for (const item of charts) {
      const { anchor } = item.chart, { from, to } = anchor;
      const left = leftAt(from), top = topAt(from);
      const width = to ? leftAt(to) - left : anchor.width;
      const height = to ? topAt(to) - top : anchor.height;
      if (!(width > 0 && height > 0)) continue;
      if (item.width !== width || item.height !== height) {
        item.svg = renderSheetChart(item.chart, width, height);
        item.width = width; item.height = height;
      }
      Object.assign(item.svg.style, { position: 'absolute', left: `${ROW_HEADER + left}px`, top: `${COLUMN_HEADER + top}px`, zIndex: '0' });
      nodes.push(item.svg);
      right = Math.max(right, left + width);
      bottom = Math.max(bottom, top + height);
    }
    // Fixed-size charts can extend past the last cell. Continue the grid up to
    // the XLSX preview limits without adding cells to the workbook model.
    columnAxis.extend(MAX_COLUMNS, right);
    rowAxis.extend(MAX_ROWS, bottom);
    fitWidth = ROW_HEADER + Math.max(right, columnAxis.offsets.at(-1));
    spacer.style.width = `${fitWidth}px`;
    spacer.style.height = `${COLUMN_HEADER + Math.max(bottom, rowAxis.offsets.at(-1))}px`;
    options.onFitWidthChange?.();
    return nodes;
  }
  const styleFor = (sheet, row, col) => sheet.rows[row]?.[col]?.style || sheet.rowStyles?.[row] || sheet.columnStyles?.[col] || sheet.defaultStyle || {};
  function border(element, side, value) {
    if (value?.width > 0) element.style[`border${side[0].toUpperCase()}${side.slice(1)}`] = `${value.width}px ${value.style || 'solid'} ${value.color || '#000'}`;
  }
  function pointerPosition(event, isRow) {
    return isRow ? event.clientY + viewport.scrollTop : event.clientX + viewport.scrollLeft;
  }
  function bindResize(section, offsets, startIndex) {
    const isRow = section.tagName === 'TBODY';
    const cursor = isRow ? 'row-resize' : 'col-resize';
    function dividerAt(event) {
      const th = event.target.closest('th[scope]');
      if (!th) return -1;
      const rect = th.getBoundingClientRect();
      const before = isRow ? event.clientY - rect.top : event.clientX - rect.left;
      const after = isRow ? rect.bottom - event.clientY : rect.right - event.clientX;
      if (Math.min(before, after) > (event.pointerType === 'touch' ? 10 : 5)) return -1;
      // Use the visible index so hidden rows and columns do not count.
      const index = startIndex + (isRow ? th.parentElement.sectionRowIndex : th.cellIndex - 1);
      return before < after ? index - 1 : index;
    }
    section.onpointermove = event => { section.style.cursor = dividerAt(event) >= 0 ? cursor : ''; };
    section.onpointerdown = event => {
      if (drag || event.button !== 0 || !event.isPrimary) return;
      const index = dividerAt(event);
      if (index < 0) return;
      event.preventDefault();
      spacer.setPointerCapture(event.pointerId);
      drag = {
        id: event.pointerId, isRow, offsets, index, scale: currentScale(),
        start: pointerPosition(event, isRow), size: offsets[index + 1] - offsets[index],
      };
      spacer.classList.add('op-resizing');
      if (isRow) spacer.classList.add('op-resizing-row');
      moveDivider(event);
    };
  }
  function cancelResize() {
    if (!drag) return;
    if (spacer.hasPointerCapture(drag.id)) spacer.releasePointerCapture(drag.id);
    drag = null;
    spacer.classList.remove('op-resizing', 'op-resizing-row');
    spacer.style.removeProperty('--op-divider');
  }
  // The virtual table can be replaced while scrolling. Capture on its stable
  // parent and move only the guide until the user releases the pointer.
  function moveDivider(event) {
    const { isRow, offsets, index, scale, start, size } = drag;
    const distance = (pointerPosition(event, isRow) - start) / scale;
    // A press alone must preserve even a tiny row or an unusually tall multiline cell.
    const minimum = Math.min(isRow ? 12 : 24, size);
    const maximum = Math.max(MAX_CELL_SIZE, size);
    const nextSize = Math.min(maximum, Math.max(minimum, size + distance));
    const header = isRow ? COLUMN_HEADER : ROW_HEADER;
    spacer.style.setProperty('--op-divider', `${header + offsets[index] + nextSize}px`);
    return nextSize - size;
  }
  spacer.onpointermove = event => { if (event.pointerId === drag?.id) moveDivider(event); };
  spacer.onpointercancel = spacer.onlostpointercapture = event => { if (event.pointerId === drag?.id) cancelResize(); };
  spacer.onpointerup = event => {
    if (event.pointerId !== drag?.id) return;
    const delta = moveDivider(event);
    const { offsets, index } = drag;
    cancelResize();
    if (!delta) return;
    for (let i = index + 1; i < offsets.length; i++) offsets[i] += delta;
    windowKey = '';
    draw();
  };
  function draw() {
    if (disposed) return;
    const layout = layoutFor(selected);
    const { sheet, rowAxis, columnAxis } = layout;
    // Sheet changes and row/column resizing invalidate the drawing anchors.
    const chartNodes = windowKey ? null : positionCharts(layout);
    const { indices: rowIndices, offsets: rows, positions: rowPositions } = rowAxis;
    const { indices: colIndices, offsets: columns, positions: colPositions } = columnAxis;
    const rowCount = rowIndices.length, colCount = colIndices.length;
    tabButtons.forEach((tab, index) => tab.setAttribute('aria-selected', String(index === selected)));
    const scale = currentScale();
    const top = viewport.scrollTop / scale, left = viewport.scrollLeft / scale;
    const height = (viewport.clientHeight || 400) / scale, width = (viewport.clientWidth || 800) / scale;
    const startRow = rowCount ? Math.max(0, indexAt(rows, Math.max(0, top - COLUMN_HEADER)) - 12) : 0;
    const endRow = rowCount ? Math.min(rowCount, indexAt(rows, top + height) + 14) : 0;
    const startCol = Math.max(0, indexAt(columns, Math.max(0, left - ROW_HEADER)) - 3);
    const endCol = Math.min(colCount, indexAt(columns, left + width) + 5);
    const key = [selected, startRow, endRow, startCol, endCol].join(':');
    if (key === windowKey) return;
    windowKey = key;
    const table = node('table', 'op-grid op-sheet-formatted op-sheet-window'); table.setAttribute('aria-label', `${sheet.name} 工作表`);
    if (sheet.showGridLines === false) table.classList.add('op-no-gridlines');
    table.dataset.startRow = String(rowIndices[startRow] ?? 0); table.dataset.endRow = String(rowCount ? rowIndices[endRow - 1] + 1 : 0);
    table.dataset.startCol = String(colIndices[startCol] ?? 0); table.dataset.endCol = String(colCount ? colIndices[endCol - 1] + 1 : 0);
    Object.assign(table.style, { position: 'absolute', top: `${rows[startRow]}px`, left: `${columns[startCol]}px`, width: `${ROW_HEADER + columns[endCol] - columns[startCol]}px`, tableLayout: 'fixed', borderCollapse: formatted ? 'collapse' : 'separate', borderSpacing: '0' });
    const group = node('colgroup'), rowNumberCol = node('col'); rowNumberCol.style.width = `${ROW_HEADER}px`; group.append(rowNumberCol);
    for (let col = startCol; col < endCol; col++) { const element = node('col'); element.style.width = `${columns[col + 1] - columns[col]}px`; group.append(element); }
    table.append(group);
    const thead = node('thead'), head = node('tr'); head.style.height = `${COLUMN_HEADER}px`;
    const corner = node('th'); corner.style.width = `${ROW_HEADER}px`; head.append(corner);
    for (let col = startCol; col < endCol; col++) { const th = node('th', '', columnName(colIndices[col])); th.scope = 'col'; th.style.whiteSpace = 'nowrap'; th.style.overflow = 'hidden'; head.append(th); }
    bindResize(thead, columns, startCol);
    thead.append(head); table.append(thead);
    const merged = new Map();
    for (const range of sheet.merges || []) {
      // Convert the physical range to visible coordinates before clipping to the window.
      const firstRow = rowPositions[range.startRow], afterRow = rowPositions[range.endRow + 1];
      const firstCol = colPositions[range.startCol], afterCol = colPositions[range.endCol + 1];
      const top = Math.max(startRow, firstRow), bottom = Math.min(endRow - 1, afterRow - 1);
      const left = Math.max(startCol, firstCol), right = Math.min(endCol - 1, afterCol - 1);
      const merge = { ...range, top, bottom, left, right, firstRow, afterRow, firstCol, afterCol };
      for (let row = top; row <= bottom; row++) for (let col = left; col <= right; col++) {
        if (merged.has(`${row}:${col}`)) throw new Error('工作表包含重叠的合并区域，无法正确预览。');
        merged.set(`${row}:${col}`, merge);
      }
    }
    const tbody = node('tbody');
    bindResize(tbody, rows, startRow);
    for (let row = startRow; row < endRow; row++) {
      const tr = node('tr'); tr.style.height = `${rows[row + 1] - rows[row]}px`; tr.dataset.row = String(rowIndices[row]);
      const th = node('th'), number = node('span', '', rowIndices[row] + 1); th.scope = 'row'; th.style.top = 'auto'; th.style.position = 'sticky';
      Object.assign(number.style, { position: 'absolute', inset: '0', display: 'flex', alignItems: 'center', justifyContent: 'center', lineHeight: 'normal' }); th.append(number); tr.append(th);
      for (let col = startCol; col < endCol; col++) {
        const merge = merged.get(`${row}:${col}`);
        if (merge && (row !== merge.top || col !== merge.left)) continue;
        const sourceRow = merge?.startRow ?? rowIndices[row], sourceCol = merge?.startCol ?? colIndices[col];
        const cell = sheet.rows[sourceRow]?.[sourceCol], value = cell?.value ?? '', style = cell?.style || styleFor(sheet, sourceRow, sourceCol);
        const display = formatted || typeof value === 'boolean' || (typeof value === 'number' && style.format)
          ? formatSpreadsheetValue(value, style.format, { date1904: sheet.date1904 }) : value;
        const td = node('td'); td.dataset.row = String(sourceRow); td.dataset.col = String(sourceCol);
        if (merge) { td.rowSpan = merge.bottom - merge.top + 1; td.colSpan = merge.right - merge.left + 1; }
        runStyle(td, style); td.style.textAlign = style.align || (typeof value === 'number' ? 'right' : 'left');
        if (style.verticalAlign) td.style.verticalAlign = style.verticalAlign;
        for (const side of ['top', 'right', 'bottom', 'left']) border(td, side, style.borders?.[side]);
        if (formatted) {
          const nextRow = rowIndices[merge?.afterRow ?? row + 1] ?? rowPositions.length - 1;
          const nextCol = colIndices[merge?.afterCol ?? col + 1] ?? colPositions.length - 1;
          if (!style.borders?.bottom?.width) border(td, 'bottom', styleFor(sheet, nextRow, sourceCol).borders?.top);
          if (!style.borders?.right?.width) border(td, 'right', styleFor(sheet, sourceRow, nextCol).borders?.left);
        }
        const box = node('div', 'op-cell-content'), text = node('span', 'op-cell-text', cell?.formulaUnavailable ? '未计算' : display);
        box.style.alignItems = ({ top: 'flex-start', middle: 'center', bottom: 'flex-end' }[style.verticalAlign]) || 'flex-end';
        box.style.justifyContent = ({ center: 'center', right: 'flex-end' }[td.style.textAlign]) || 'flex-start';
        text.style.whiteSpace = style.wrapText ? 'pre-wrap' : 'pre';
        if (!formatted && sheet.rowHeights?.[sourceRow] === undefined && sheet.defaultRowHeight === undefined) text.style.lineHeight = '1.5';
        if (style.wrapText) text.style.width = '100%';
        if (style.rotation && style.rotation !== 255) text.style.transform = `rotate(${-style.rotation}deg)`;
        if (style.rotation === 255) text.style.writingMode = 'vertical-rl';
        if (style.indent) box.style.paddingLeft = `${style.indent * (style.fontSize || 14) * 0.75}px`;
        if (merge) Object.assign(box.style, { left: `${columns[merge.firstCol] - columns[merge.left] + 4}px`, top: `${rows[merge.firstRow] - rows[merge.top] + 2}px`, right: 'auto', bottom: 'auto', width: `${Math.max(0, columns[merge.afterCol] - columns[merge.firstCol] - 8)}px`, height: `${Math.max(0, rows[merge.afterRow] - rows[merge.firstRow] - 4)}px` });
        box.append(text); td.append(box);
        const address = `${columnName(sourceCol)}${sourceRow + 1}`;
        td.title = cell?.formula ? `${address}: =${cell.formula}\n${value}` : `${address}: ${value}`;
        td.dataset.address = address;
        if (address === selectedAddress) td.classList.add('op-selected');
        tr.append(td);
      }
      tbody.append(tr);
    }
    table.append(tbody);
    table.onclick = event => {
      const cell = event.target.closest('td');
      if (!cell || !table.contains(cell)) return;
      table.querySelector('.op-selected')?.classList.remove('op-selected'); cell.classList.add('op-selected'); selectedAddress = cell.dataset.address;
    };
    if (!chartNodes) spacer.firstElementChild.replaceWith(table);
    else {
      spacer.replaceChildren(table, ...chartNodes);
      if (!rowCount && !chartNodes.length) { const empty = node('div', 'op-empty', '空工作表'); Object.assign(empty.style, { position: 'absolute', left: '60px', top: '40px' }); spacer.append(empty); }
    }
  }
  function schedule() {
    if (disposed || frame) return;
    frame = requestAnimationFrame(() => { frame = 0; draw(); });
  }
  viewport.addEventListener('scroll', schedule, { passive: true });
  const resize = new ResizeObserver(schedule); resize.observe(viewport);
  const zoom = new MutationObserver(schedule); zoom.observe(content, { attributes: true, attributeFilter: ['style'] });
  draw();
  return { get fitWidth() { return fitWidth; }, dispose() { disposed = true; cancelResize(); if (frame) cancelAnimationFrame(frame); viewport.removeEventListener('scroll', schedule); resize.disconnect(); zoom.disconnect(); layouts.clear(); spacer.remove(); auxiliary.replaceChildren(); } };
}
