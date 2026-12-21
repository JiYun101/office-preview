export const MAX_ROWS = 50000;
export const MAX_COLUMNS = 1024;

export function coordinate(reference) {
  const match = /^\$?([A-Z]{1,3})\$?([1-9]\d*)$/i.exec(reference);
  if (!match) throw new Error(`无效的 Excel 单元格坐标：${reference}`);
  let col = 0;
  for (const character of match[1].toUpperCase()) col = col * 26 + character.charCodeAt(0) - 64;
  const row = Number(match[2]) - 1;
  col -= 1;
  if (row >= MAX_ROWS || col >= MAX_COLUMNS) throw new Error(`工作表超出当前预览范围：最多 ${MAX_ROWS} 行、${MAX_COLUMNS} 列。`);
  return { row, col };
}
