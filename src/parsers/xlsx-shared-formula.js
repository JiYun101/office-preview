// Match entire identifiers so e.g. Sales_A1, 1E10 and 数据A1 cannot be split into cell references.
const tokens = /"(?:""|[^"])*"|'(?:''|[^'])*'|["'[\]]|[\p{L}\p{N}\p{M}._$\\]+(?:\s*:\s*[\p{L}\p{N}\p{M}._$\\]+)?/gu;
const wholeAxis = /^(?:\$?[A-Za-z]{1,3}\s*:\s*\$?[A-Za-z]{1,3}|\$?[1-9]\d*\s*:\s*\$?[1-9]\d*)$/;

function shift(reference, rowDelta, colDelta, axis) {
  const match = /^(?:(\$?)([A-Za-z]{1,3}))?(?:(\$?)([1-9]\d{0,6}))?$/.exec(reference);
  if (!match) return reference;
  const [, fixedCol, letters, fixedRow, digits] = match;
  if (!axis && (!letters || !digits)) return reference;

  let col = 0, row = Number(digits);
  for (const char of (letters || '').toUpperCase()) col = col * 26 + char.charCodeAt(0) - 64;
  // Beyond Excel's grid the original token can be a defined name.
  if (col > 16384 || row > 1048576) return reference;
  if (letters && !fixedCol) col += colDelta;
  if (digits && !fixedRow) row += rowDelta;
  if ((letters && (col < 1 || col > 16384)) || (digits && (row < 1 || row > 1048576))) return '#REF!';

  let result = '';
  for (; col > 0; col = Math.floor((col - 1) / 26)) result = String.fromCharCode(65 + (col - 1) % 26) + result;
  return (letters ? fixedCol + result : '') + (digits ? fixedRow + row : '');
}

export function translateSharedFormula(formula, rowDelta, colDelta) {
  let supported = true;
  const result = formula.replace(tokens, (token, offset) => {
    // Unmatched quotes, external workbooks and structured table references need a full parser.
    if (/^["'[\]]$/.test(token) || (token.startsWith("'") && token.includes('['))) supported = false;
    if (/^["']/.test(token)) return token;
    const next = /^\s*([!(])/.exec(formula.slice(offset + token.length))?.[1];
    if (next === '!') return token;
    const axis = wholeAxis.test(token);
    const [left, colon, right] = token.split(/(\s*:\s*)/);
    if (next === '(' && !colon) return token;
    const start = shift(left, rowDelta, colDelta, axis);
    if (!colon) return start;
    return start + colon + (next === '(' ? right : shift(right, rowDelta, colDelta, axis));
  });
  return supported ? result : null;
}
