import test from 'node:test';
import assert from 'node:assert/strict';
import { applyOfficeCommand, createOfficeWorkbook, evaluateSheetView, undoOffice } from '../sheets/workbook-model.mjs';
import { evaluateOfficeWorkbook } from '../sheets/formula-engine.mjs';
import { CELL_STYLES, stepDecimals } from '../sheets/sheet-commands.mjs';

const book = (cells, extra = {}) => createOfficeWorkbook({ sheets: [{ sheetId: 's', name: 'Main', rows: 12, columns: 8, cells, ...extra }] });
const run = (start, ...commands) => commands.reduce((state, command) => applyOfficeCommand(state, command), start);
const sheet = state => state.sheets.s, value = (state, address) => evaluateOfficeWorkbook(state).sheets.s[address];

test('rows and columns keep their size, hidden state and groups when lines are inserted and deleted', () => {
  let state = run(book({ A1: 1, A3: 3 }), { type: 'setRowHeight', row: 2, height: 60 }, { type: 'setLinesHidden', axis: 'row', range: 'A5:A6', hidden: true }, { type: 'groupLines', axis: 'col', range: 'C1:D1' }, { type: 'setPage', rowBreaks: [4], printArea: 'A1:B6' });
  state = run(state, { type: 'insertRows', index: 1, count: 1 }, { type: 'deleteColumns', index: 2, count: 1 });
  const s = sheet(state);
  assert.deepEqual([s.rowHeights, s.hiddenRows, s.columnLevels, s.page], [{ 3: 60 }, [5, 6], { 2: 1 }, { rowBreaks: [5], printArea: 'A1:B7' }]);
  assert.deepEqual(evaluateSheetView(state).hiddenRows, [5, 6]);
  assert.deepEqual(sheet(undoOffice(undoOffice(state))).hiddenRows, [4, 5]);
  assert.throws(() => run(state, { type: 'setLinesHidden', axis: 'col', range: 'A1:G1', hidden: true }), /One column must stay visible/);
  assert.throws(() => run(state, { type: 'setRowHeight', row: 0, height: 5 }), /Row height must be 16 to 400/);
});

test('a group folds and opens as one, and ungrouping shows its lines', () => {
  const grouped = run(book({ A1: 1 }), { type: 'groupLines', axis: 'row', range: 'A2:A6' }, { type: 'groupLines', axis: 'row', range: 'A3:A4' });
  assert.deepEqual(sheet(run(grouped, { type: 'foldLines', axis: 'row', line: 2, folded: true })).hiddenRows, [2, 3]);
  const folded = run(grouped, { type: 'foldLines', axis: 'row', level: 1, folded: true });
  assert.deepEqual(sheet(folded).hiddenRows, [1, 2, 3, 4, 5]);
  assert.deepEqual(sheet(run(folded, { type: 'groupLines', axis: 'row', range: 'A2:A2', ungroup: true })).hiddenRows, [2, 3, 4, 5]);
  assert.deepEqual(sheet(run(folded, { type: 'foldLines', axis: 'row', level: 1, folded: false })).hiddenRows, []);
});

test('inserting and deleting cells moves only their own columns, and formulas stay on the same data', () => {
  const start = book({ A1: 1, A2: 2, A3: 3, B2: 20, C1: '=SUM(A1:A3)', C2: '=A3', C3: '=B2', C4: '=A2' });
  const inserted = run(start, { type: 'insertCells', range: 'A2', shift: 'down' });
  assert.deepEqual(['A2', 'A3', 'A4', 'B2'].map(address => sheet(inserted).cells[address]?.value), [undefined, 2, 3, 20]);
  assert.deepEqual(['C1', 'C2', 'C3', 'C4'].map(address => sheet(inserted).cells[address].value), ['=SUM(A1:A4)', '=A4', '=B2', '=A3']);
  const deleted = run(start, { type: 'deleteCells', range: 'A2', shift: 'up' });
  assert.deepEqual(['C1', 'C2', 'C3', 'C4'].map(address => value(deleted, address).display), ['4', '3', '20', '#REF!']);
  assert.throws(() => run(book({ A1: 1 }, { merges: [{ start: 'A3', end: 'B3' }] }), { type: 'insertCells', range: 'A2', shift: 'down' }), /split a merged cell/);
});

test('borders, cell styles, decimals and copied formats change only the look', () => {
  let state = run(book({ A1: 1.234, B1: 2 }, { styles: { A1: { numfmt: 'decimal2', italic: true } } }), { type: 'setBorders', range: 'A1:B2', kind: 'outline', line: 'medium' });
  assert.deepEqual(['A1', 'B1', 'A2', 'B2'].map(address => sheet(state).styles[address].border), ['left:medium top:medium', 'right:medium top:medium', 'left:medium bottom:medium', 'right:medium bottom:medium']);
  state = run(state, { type: 'setBorders', range: 'B1', kind: 'none' });
  assert.equal(sheet(state).styles.B1, undefined);
  state = run(state, { type: 'setCellStyle', range: 'A1', name: 'good' }, { type: 'stepDecimals', range: 'A1', step: -1 }, { type: 'copyFormat', from: 'A1', range: 'C1:C2' });
  assert.deepEqual([sheet(state).styles.A1, sheet(state).styles.C2], Array(2).fill({ ...CELL_STYLES.good[1], numfmt: '#,##0.0' }));
  assert.deepEqual([['general', 1], ['0.0', -1], ['currency', 1], ['percent', -1], ['#,##0.0;(#,##0.0)', 1], ['yyyy-mm-dd', 1]].map(([code, step]) => stepDecimals(code, step)), ['0.0', '0', '$#,##0.000', '0%', '#,##0.00;(#,##0.00)', 'yyyy-mm-dd']);
});

test('clearing takes one layer and leaves the others', () => {
  const start = run(book({ A1: 1, B1: 2 }, { styles: { A1: { bold: true } }, notes: { A1: 'Why' } }), { type: 'setValidation', range: 'A1', rule: { kind: 'required' } }, { type: 'addConditionalRule', rule: { range: 'A1:B1', kind: 'greaterThan', value: 1 } });
  const seen = layer => { const s = sheet(run(start, { type: 'clearLayer', range: 'A1', layer })); return [Boolean(s.cells.A1), Boolean(s.styles.A1), Boolean(s.notes.A1), Boolean(s.validations.A1), s.conditionalRules.length]; };
  assert.deepEqual(['contents', 'formats', 'notes', 'rules', 'all'].map(seen), [[false, true, true, true, 1], [true, false, true, true, 1], [true, true, false, true, 1], [true, true, true, false, 1], [false, false, false, false, 1]]);
});

test('a protected sheet refuses changes, except in unlocked cells and for what it allows', () => {
  const start = run(book({ A1: 1, B1: 2 }), { type: 'setLocked', range: 'B1', locked: false }, { type: 'setProtection', allow: ['format'] });
  for (const command of [{ type: 'setCells', cells: { A1: 5 } }, { type: 'insertRows', index: 0 }, { type: 'sortRange', range: 'A1:B2' }, { type: 'findReplace', query: '1', replacement: '2' }, { type: 'batch', commands: [{ type: 'setCells', cells: { A1: 5 } }] }])
    assert.throws(() => run(start, command), error => error.code === 'PROTECTED', command.type);
  const open = run(start, { type: 'setCells', cells: { B1: 9 } }, { type: 'setStyle', range: 'A1', style: { bold: true } });
  assert.deepEqual([sheet(open).cells.B1.value, sheet(open).styles.A1], [9, { bold: true }]);
  assert.equal(sheet(run(open, { type: 'setProtection', on: false }, { type: 'setCells', cells: { A1: 7 } })).cells.A1.value, 7);
});

test('sorting uses several levels, and a batch is one undo step', () => {
  const start = book({ A1: 'Region', B1: 'Amount', A2: 'South', B2: 5, A3: 'North', B3: 2, A4: 'South', B4: 9, A5: 'North', B5: 8 });
  const sorted = run(start, { type: 'sortRange', range: 'A1:B5', hasHeader: true, levels: [{ column: 0 }, { column: 1, direction: 'desc' }] });
  assert.deepEqual([2, 3, 4, 5].map(row => [sheet(sorted).cells[`A${row}`].value, sheet(sorted).cells[`B${row}`].value]), [['North', 8], ['North', 2], ['South', 9], ['South', 5]]);
  const both = run(start, { type: 'batch', commands: [{ type: 'insertRows', index: 1 }, { type: 'setCells', cells: { A2: 'East' } }] });
  assert.equal(both.undoStack.length, 1);
  assert.deepEqual(sheet(undoOffice(both)).cells, sheet(start).cells);
  assert.throws(() => run(book({ A1: 2, A2: 1 }, { merges: [{ start: 'A2', end: 'B2' }] }), { type: 'sortRange', range: 'A1:B2' }), /Unmerge/);
});

test('conditional formats cover scales, icons, duplicates and averages', () => {
  const look = (rule, cells = { A1: 1, A2: 5, A3: 9, A4: 5 }) => { const view = evaluateSheetView(run(book(cells), { type: 'addConditionalRule', rule: { range: 'A1:A4', tone: 'warning', ...rule } })).cells; return ['A1', 'A2', 'A3', 'A4'].map(address => view[address].scaleFill ?? view[address].icon ?? view[address].tone); };
  assert.deepEqual(look({ kind: 'colorScale' }), ['F8696B', 'FFEB84', '63BE7B', 'FFEB84']);
  assert.deepEqual(look({ kind: 'iconSet' }), ['▼', '►', '▲', '►']);
  assert.deepEqual(look({ kind: 'duplicate' }), [null, 'warning', null, 'warning']);
  assert.deepEqual(look({ kind: 'unique' }), ['warning', null, 'warning', null]);
  assert.deepEqual(look({ kind: 'aboveAverage' }), [null, null, 'warning', null]);
  assert.deepEqual(look({ kind: 'bottomN', n: 1 }), ['warning', null, null, null]);
});

test('an older workbook opens with the usual layout, and view and page settings keep only what was changed', () => {
  const { rowHeights, hiddenRows, view, page, protection, scenarios, pivots } = sheet(book({}, { rowHeights: { 1: 9999, x: 20 }, hiddenRows: ['2', -1, 900] }));
  assert.deepEqual({ rowHeights, hiddenRows, view, page, protection, scenarios, pivots }, { rowHeights: {}, hiddenRows: [2], view: {}, page: {}, protection: null, scenarios: [], pivots: [] });
  const state = run(book({}), { type: 'setView', zoom: 130, gridlines: false }, { type: 'setView', gridlines: true }, { type: 'setPage', orientation: 'landscape', paper: 'a4' }, { type: 'setPage', orientation: null });
  assert.deepEqual([sheet(state).view, sheet(state).page], [{ zoom: 130 }, { paper: 'a4' }]);
  assert.throws(() => run(state, { type: 'setPage', paper: 'napkin' }), /Unknown page setting/);
});

test('a workbook saved before layouts existed can still be changed, shown, exported and opened', async () => {
  const { exportWorkbookXlsx, importWorkbookXlsx } = await import('../sheets/exchange.mjs'), old = structuredClone(book({ A1: 1, A2: 2 }));
  for (const key of ['rowHeights', 'hiddenRows', 'hiddenColumns', 'rowLevels', 'columnLevels', 'view', 'page', 'protection', 'scenarios', 'pivots', 'charts', 'columnWidths']) delete old.sheets.s[key];
  const before = JSON.stringify(old);
  assert.deepEqual(evaluateSheetView(old).hiddenRows, []);
  assert.equal(importWorkbookXlsx(exportWorkbookXlsx(old)).sheets.sheet_1.cells.A2.value, 2);
  const state = run(old, { type: 'setLinesHidden', axis: 'row', range: 'A2', hidden: true }, { type: 'insertRows', index: 0 }, { type: 'setView', zoom: 120 });
  assert.deepEqual([sheet(state).hiddenRows, sheet(state).view, sheet(state).scenarios], [[2], { zoom: 120 }, []]);
  assert.equal(JSON.stringify(old), before, 'the saved workbook is not changed in place');
});
