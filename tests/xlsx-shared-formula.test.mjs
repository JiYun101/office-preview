import test from 'node:test';
import assert from 'node:assert/strict';
import { translateSharedFormula as translate } from '../src/parsers/xlsx-shared-formula.js';

test('shared XLSX formulas move relative axes, including whole rows and columns', () => {
  assert.equal(translate('SUM($A1:B$4,$B$4,Z2,$B:D,2 : $8)+3', 2, 1), 'SUM($A3:C$4,$B$4,AA4,$B:E,4 : $8)+3');
  assert.equal(translate('A2+$C:$D+10:11', -1, 2), 'C1+$C:$D+9:10');
  assert.equal(translate('SUM(A1:INDEX(A:A,B1))', 1, 1), 'SUM(B2:INDEX(B:B,C2))');
});

test('shared XLSX formulas preserve sheet names, escaped strings, functions and names', () => {
  assert.equal(translate("SUM('A1''s'!B2,数据A1!A1,$B2,C3!D4,A1:B2!C4)", 1, 2),
    "SUM('A1''s'!D3,数据A1!C2,$B3,C3!F5,A1:B2!E5)");
  assert.equal(translate('IF(A1="B2""C3",LOG10(B1),1E10+_A1+销售A2+A1.abc+XFE1+A1048577)', 2, 1),
    'IF(B3="B2""C3",LOG10(C3),1E10+_A1+销售A2+A1.abc+XFE1+A1048577)');
});

test('shared XLSX formulas invalidate out-of-grid destinations and decline ambiguous references', () => {
  assert.equal(translate('A1+$A1+A$1+$A$1', -1, -1), '#REF!+#REF!+#REF!+$A$1');
  assert.equal(translate('XFD1+B1048576+$XFD$1048576', 1, 1), '#REF!+#REF!+$XFD$1048576');
  assert.equal(translate('SUM(Table1[A1])', 1, 2), null);
  assert.equal(translate("'[other.xlsx]Sheet 1'!A2", 1, 2), null);
  assert.equal(translate('A1+"B2', 1, 2), null);
});
