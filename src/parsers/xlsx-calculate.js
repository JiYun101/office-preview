import init, { Model } from '../vendor/ironcalc/wasm.js';
import { warn } from './ooxml-common.js';

// This module is imported only for workbooks with missing results. In a browser
// wasm-bindgen fetches the adjacent .wasm. Node's fetch cannot read file: URLs.
if (import.meta.url.startsWith('file:')) {
  const { readFile } = await import('node:fs/promises');
  await init({ module_or_path: await readFile(new URL('../vendor/ironcalc/wasm_bg.wasm', import.meta.url)) });
} else {
  await init();
}

const NUMBER = 1, BOOLEAN = 4, ERROR = 16; // Model.getCellType uses Excel TYPE codes.

function savedInput(cell, errors) {
  const { value } = cell;
  if (typeof value !== 'string') return String(value);
  if (errors.has(cell) && value.startsWith('#')) return value;
  if (!value && cell.formula === undefined) return null;
  // Escape all text, including strings resembling formulas, dates or numbers.
  return "'" + value;
}

function readValue(model, sheet, row, column, warnings) {
  const type = model.getCellType(sheet, row, column);
  // The Wasm binding exposes a formatted string, not a raw numeric getter.
  // Read 15 significant digits from the temporary model, including date serials
  // and financial values. The preview will apply the workbook's own formats.
  if (type === NUMBER) {
    model.updateRangeStyle({ sheet, row, column, width: 1, height: 1 }, 'num_fmt', '0.00000000000000E+000');
  }
  const text = model.getFormattedCellValue(sheet, row, column);
  if (type === NUMBER && text && Number.isFinite(Number(text))) return Number(text);
  if (type === BOOLEAN) return text === 'TRUE';
  if (type === ERROR) warn(warnings, '部分公式返回错误，可能涉及不支持的函数、无效引用或循环依赖。请查看单元格中的错误值。');
  return text;
}

function writeResult(model, sheets, { sheet, row, column, cell }, warnings, limits) {
  const rows = sheets[sheet].rows;
  const structure = model.getCellArrayStructure(sheet, row, column);
  const [width, height] = structure.DynamicAnchor || [1, 1];
  if (row + height - 1 > limits.maxRows || column + width - 1 > limits.maxColumns || width * height - 1 > limits.remaining) {
    cell.formulaUnavailable = true;
    warn(warnings, '部分数组公式展开后超过工作表预览范围，未显示其结果。');
    return;
  }
  for (let r = row; r < row + height; r++) {
    const cells = rows[r - 1] ??= [];
    for (let c = column; c < column + width; c++) {
      let target = cells[c - 1];
      if (!target) {
        target = cells[c - 1] = {};
        limits.remaining--;
      } else if (target !== cell && (target.value !== '' || target.formula !== undefined)) continue;
      target.value = readValue(model, sheet, r, c, warnings);
    }
  }
}

export function calculateMissing(sheets, pending, errors, names, warnings, limits) {
  const model = new Model('Preview', 'en', Intl.DateTimeFormat().resolvedOptions().timeZone || 'UTC', 'en');
  try {
    // Build all sheets before parsing forward references. Keep this model
    // separate from the SDK model so nothing can overwrite a saved result.
    model.pauseEvaluation();
    sheets.forEach((sheet, index) => {
      if (index) model.newSheet();
      if (sheet) model.renameSheet(index, sheet.name);
    });
    for (const { name, sheet, formula } of names) {
      if (/^_xlnm\./i.test(name)) continue;
      try { model.newDefinedName(name, sheet < 0 ? undefined : sheet, formula); }
      catch { warn(warnings, '部分工作簿名称无法用于公式计算。'); }
    }
    const outputs = [];
    sheets.forEach((source, sheet) => {
      if (!source) return;
      source.hiddenRows.forEach((hidden, r) => {
        if (hidden) model.setRowsHidden(sheet, r + 1, r + 1, true);
      });
      source.rows.forEach((cells, r) => cells.forEach((cell, c) => {
        const row = r + 1, column = c + 1;
        let input;
        if (pending.has(cell)) {
          const formula = cell.formula.trim().replace(/^=/, '');
          // This engine uses the 1900 epoch. Avoid returning a plausible date
          // four years off in a 1904 workbook, while still allowing arithmetic.
          const calendar = source.date1904 && /\b(?:DATE|DATEDIF|DATEVALUE|DAY|DAYS|DAYS360|EDATE|EOMONTH|ISOWEEKNUM|MONTH|NETWORKDAYS(?:\.INTL)?|NOW|TODAY|WEEKDAY|WEEKNUM|WORKDAY(?:\.INTL)?|YEAR|YEARFRAC)\s*\(/i.test(formula);
          if (formula && !calendar) {
            input = '=' + formula;
            outputs.push({ sheet, row, column, cell });
          } else {
            // Do not let a dependent calculation mistake a missing formula for zero.
            input = '#N/A';
            cell.formulaUnavailable = true;
            warn(warnings, calendar ? '1904 日期系统下部分日期公式未计算。' : '部分公式缺少可用的表达式，无法计算。');
          }
        } else input = savedInput(cell, errors);
        if (input !== null) model.setUserInput(sheet, row, column, input);
      }));
    });
    model.evaluate();
    for (const output of outputs) {
      writeResult(model, sheets, output, warnings, limits);
      pending.delete(output.cell);
    }
    if (outputs.length) warn(warnings, '缺少缓存的公式已在本地尝试计算，结果可能与 Excel 不同。');
  } finally {
    model.free();
  }
}
