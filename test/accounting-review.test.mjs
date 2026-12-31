import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createWorkbookFacade } from '../sheets/facade.mjs';
import { createOfficeWorkbook, formatCellValue } from '../sheets/workbook-model.mjs';
import { exportSheetCsv } from '../sheets/exchange.mjs';

const book = () => createOfficeWorkbook({ workbookId: 'review', sheets: [
  { sheetId: 'lines', name: 'Evidence', cells: { A1: 25000, A2: 4000, A3: '=A1-A2', B1: 'private' } },
  { sheetId: 'secret', name: 'Hidden', hidden: true, cells: { A1: 'private' } },
] });
const scope = { workbookId: 'review', revision: 1, sheetId: 'lines', range: 'A1:A3' };

test('refuse unknown targets for read, write, selection and CSV export', () => {
  const f = createWorkbookFacade(book());
  for (const sheet of ['missing', '', null, '__proto__']) {
    for (const tool of ['sheets_read_range', 'sheets_write_range'])
      assert.throws(() => f.invokeTool(tool, { sheet, range: 'A1', value: 9 }), /Worksheet/);
    assert.throws(() => f.setSelection('A1', sheet), /Worksheet/);
  }
  assert.throws(() => exportSheetCsv(book(), 'missing'), /Worksheet/);
  assert.equal(f.invokeTool('sheets_read_range', { range: 'A1' }).values[0][0], 25000);
});

test('review exposes only fixed coordinates, values and formulas of the selected copy', () => {
  const f = createWorkbookFacade(book()), view = f.openReview(scope);
  assert.deepEqual(view.tools.map(t => t.name), ['sheets_get_workbook', 'sheets_read_range']);
  const [meta, read] = view.tools;
  assert.deepEqual(meta.execute({}), { ...scope, sheet: 'Evidence' });
  const data = read.execute(scope);
  assert.deepEqual(data.values, [[25000], [4000], [21000]]);
  assert.equal(data.formulas[2][0], '=A1-A2');
  assert.equal(data.sheetId, 'lines');
  assert.equal(data.revision, 1);
  assert.doesNotMatch(JSON.stringify(data), /private|Hidden/);
  for (const change of [{ sheetId: 'secret' }, { sheetId: 'Evidence' }, { range: 'A1:B3' }, { revision: 0 }, { workbookId: 'other' }, { value: 3 }])
    assert.throws(() => read.execute({ ...scope, ...change }), /approved/);
  for (const name of ['sheets_write_range', 'sheets_execute_command', 'sheets_lint_presentation'])
    assert.throws(() => view.invokeTool(name, scope), /Read-only/);
  assert.throws(() => f.openReview({ ...scope, sheetId: 'secret' }), /visible/);
  assert.throws(() => f.openReview({ ...scope, revision: 0 }), /revision/);
  view.revoke();
  assert.throws(() => read.execute(scope), /expired/);
});

test('a newer edit or same-revision replacement expires an earlier review', () => {
  for (const replace of [true, false]) {
    const f = createWorkbookFacade(book()), view = f.openReview(scope);
    if (replace) f.createWorkbook(book());
    else f.invokeTool('sheets_write_range', { sheet: 'lines', range: 'A1', value: 1 });
    assert.throws(() => view.tools[0].execute({}), /expired/);
    assert.throws(() => view.tools[1].execute(scope), /expired/);
  }
});

test('named accounting format respects currency precision and rejects unknown codes', () => {
  assert.equal(formatCellValue(-15000, 'accounting', 'JPY'), '(¥15,000)');
  assert.equal(formatCellValue(10, 'accounting', 'SGD'), 'S$10.00');
  assert.throws(() => formatCellValue(10.25, 'accounting', 'JPY'), /Fractional/);
  assert.throws(() => formatCellValue(10, 'accounting', 'ZZZ'), /currency/);
});
