import assert from 'node:assert/strict';
import { test } from 'node:test';
import { formatNumber, isDateFormat, textOnFill } from '../sheets/schema.mjs';
import { evaluateFormulaExpression } from '../sheets/formula-engine.mjs';
import { NUMFMT_CODES, formatCellValue } from '../sheets/workbook-model.mjs';

const ACCOUNTING = '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)', SCALED = '[>=1000000]0.0,,"M";[>=1000]0.0,"K";0';
// What Excel shows for each value and format code.
const SHOWN = [
  [1234.5, '#,##0.00;(#,##0.00)', '1,234.50'], [-1234.5, '#,##0.00;(#,##0.00)', '(1,234.50)'], [0, '#,##0;(#,##0);"-"', '-'], [-5, '0;[Red]-0', '-5'], [-1234.5, '$#,##0', '-$1,235'],
  [1234.5, '"RM"#,##0.00', 'RM1,234.50'], [12.5, '0.0"x"', '12.5x'], [7, '#,##0 "kg"', '7 kg'], [5, '00000', '00005'], [1.5, '0.##', '1.5'], [1.005, '0.00', '1.01'], [0.5, '#.0', '.5'],
  [0.256, '0%', '26%'], [0.256, '0.00%', '25.60%'], [-0.5, '0%;(0%)', '(50%)'], [1234567, '#,##0,"k"', '1,235k'], [2500000, SCALED, '2.5M'], [2500, SCALED, '2.5K'], [25, SCALED, '25'], [12345.678, '0.00E+00', '1.23E+04'],
  [1234.5, ACCOUNTING, '$1,234.50'], [-1234.5, ACCOUNTING, '$(1,234.50)'], [0, ACCOUNTING, '$-'], [0.1 + 0.2, 'General', '0.3'],
  [46000, 'dd/mm/yyyy', '09/12/2025'], [46000, 'yyyy-mm-dd', '2025-12-09'], [46000, 'dddd, mmmm d', 'Tuesday, December 9'], [46000, 'd-mmm-yy', '9-Dec-25'], [46000.75, 'yyyy-mm-dd', '2025-12-09'],
  [46000.75, 'h:mm', '18:00'], [46000.75, 'd mmm yyyy h:mm AM/PM', '9 Dec 2025 6:00 PM'], [1.5, '[h]:mm:ss', '36:00:00'], [15 / 1440, 'mm:ss', '15:00'],
];

test('a number shows as its format code says, in a cell and in TEXT', () => {
  for (const [value, code, shown] of SHOWN) {
    assert.equal(formatNumber(value, code), shown, `${value} as ${code}`);
    assert.equal(formatCellValue(value, code), shown, `cell ${value} as ${code}`);
    assert.equal(evaluateFormulaExpression(`=TEXT(${value},"${code.replaceAll('"', '""')}")`).value, shown, `TEXT ${value} as ${code}`);
  }
});

test('a code that is not understood shows the plain number, never a wrong one', () => {
  assert.equal(formatNumber(0.5, '# ?/?'), '0.5');
  assert.equal(formatNumber(-3, 'yyyy-mm-dd'), '-3');
  assert.equal(formatCellValue('text', '0.00'), 'text');
});

test('named styles and date codes are recognised', () => {
  for (const [style, code] of Object.entries(NUMFMT_CODES)) assert.equal(isDateFormat(code), style === 'date', style);
  for (const code of ['h:mm', '[h]:mm', 'd-mmm-yy']) assert.ok(isDateFormat(code), code);
  for (const code of ['0 "days"', '[Red]0', '"RM"#,##0', '0.0\\h']) assert.ok(!isDateFormat(code), code);
});

test('text on a filled cell can always be read', () => {
  assert.equal(textOnFill('DDEBF7', '1F3864'), '1F3864');
  assert.equal(textOnFill('FFFF00', 'FFFFFF'), '000000');
  assert.equal(textOnFill('1F3864', '0000FF'), 'FFFFFF');
  assert.equal(textOnFill('FFFFFF', null), '000000');
});
