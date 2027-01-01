import test from 'node:test';
import assert from 'node:assert/strict';
import { applyOfficeCommand, createOfficeWorkbook } from '../sheets/workbook-model.mjs';
import { evaluateOfficeWorkbook } from '../sheets/formula-engine.mjs';
import * as dataTools from '../sheets/data-tools.mjs';
import * as filling from '../sheets/fill-series.mjs';

const tools = { ...dataTools, ...filling };
const book = (cells, extra = {}) => createOfficeWorkbook({ sheets: [{ sheetId: 's', name: 'Main', rows: 20, columns: 10, cells, ...extra }, { sheetId: 't', name: 'Other', rows: 10, columns: 6, cells: extra.other ?? {} }] });
const write = (state, { changes }) => applyOfficeCommand(state, { type: 'setCells', changes });
const column = (state, letter, from, to) => Array.from({ length: to - from + 1 }, (_, i) => { const found = evaluateOfficeWorkbook(state).sheets.s[`${letter}${from + i}`]; return found?.error ? found.display : found?.value ?? null; });
const filled = (cells, range, to, copy) => { const state = book(cells), plan = tools.fillRange(state.sheets.s, { range, to, copy }); return [write(state, plan), plan.range]; };
const SALES = { A1: 'Region', B1: 'Product', C1: 'Amount', A2: 'North', B2: 'Core', C2: 10, A3: 'South', B3: 'Core', C3: 5, A4: 'North', B4: 'Edge', C4: 7, A5: 'North', B5: 'Core', C5: 3 };

test('dragging the fill handle continues runs, lists and dates, and repeats anything else', () => {
  const next = (...values) => { const [state] = filled(Object.fromEntries(values.map((value, i) => [`A${i + 1}`, value])), `A1:A${values.length}`, `A1:A${values.length + 3}`); return column(state, 'A', values.length + 1, values.length + 3); };
  assert.deepEqual(next(1, 2), [3, 4, 5]);
  assert.deepEqual(next(5), [5, 5, 5]);
  assert.deepEqual(next('Mon'), ['Tue', 'Wed', 'Thu']);
  assert.deepEqual(next('Nov'), ['Dec', 'Jan', 'Feb']);
  assert.deepEqual(next('Item 09'), ['Item 10', 'Item 11', 'Item 12']);
  assert.deepEqual(next('2025-01-31', '2025-02-28'), ['2025-03-28', '2025-04-25', '2025-05-23']);
  assert.deepEqual(next('2025-01-15', '2025-02-15'), ['2025-03-15', '2025-04-15', '2025-05-15']);
  assert.deepEqual(next('a', 'b'), ['a', 'b', 'a']);
  const [formulas, range] = filled({ A1: 2, A2: 3, A3: 4, B1: '=A1*10' }, 'B1:B1', 'B1:B3');
  assert.deepEqual([column(formulas, 'B', 1, 3), range], [[20, 30, 40], 'B1:B3']);
  assert.deepEqual(column(filled({ A4: 10, A5: 12 }, 'A4:A5', 'A2:A5')[0], 'A', 2, 5), [6, 8, 10, 12], 'upwards');
  assert.deepEqual(column(filled({ A1: 1, A2: 2 }, 'A1:A2', 'A1:A4', true)[0], 'A', 1, 4), [1, 2, 1, 2], 'copy only');
});

test('a series steps by days, weekdays, months, a factor or up to a limit', () => {
  const series = (first, options) => { const state = book({ A1: first }); return column(write(state, tools.fillSeries(state.sheets.s, { range: 'A1:A5', ...options })), 'A', 2, 5); };
  assert.deepEqual(series(1, { kind: 'growth', step: 2 }), [2, 4, 8, 16]);
  assert.deepEqual(series(10, { step: -4, stop: 0 }), [6, 2, null, null]);
  assert.deepEqual(series('2025-01-31', { kind: 'month' }), ['2025-02-28', '2025-03-31', '2025-04-30', '2025-05-31']);
  assert.deepEqual(series('2025-03-14', { kind: 'weekday' }), ['2025-03-17', '2025-03-18', '2025-03-19', '2025-03-20']);
  assert.throws(() => series('x', { step: 1 }), /Start with a number/);
});

test('removing duplicates keeps the first row and moves formulas with theirs', () => {
  const state = book({ A1: 'Id', B1: 'Twice', A2: 1, B2: '=A2*2', A3: 1, B3: '=A3*2', A4: 3, B4: '=A4*2', D4: 'stays' }), plan = tools.removeDuplicates(state, { range: 'A1:B4', columns: [0] }), after = write(state, plan);
  assert.deepEqual([plan.removed, plan.kept, column(after, 'A', 1, 4), column(after, 'B', 2, 4), after.sheets.s.cells.B3.value, after.sheets.s.cells.D4.value], [1, 2, ['Id', 1, 3, null], [2, 6, null], '=A3*2', 'stays']);
});

test('text splits at a mark or at positions, and says what it would cover', () => {
  const state = book({ A1: 'North,"10,5",x', A2: '=1+1', A3: 'a,,=b', C1: 'here' }), plan = tools.textToColumns(state, { range: 'A1:A3' }), cells = write(state, plan).sheets.s.cells;
  assert.deepEqual([plan.columns, plan.covers, cells.A1.value, cells.B1.value, cells.C3], [3, 1, 'North', '10,5', { type: 'text', value: '=b' }]);
  const fixed = book({ A1: 'AB12' }); assert.deepEqual(write(fixed, tools.textToColumns(fixed, { range: 'A1', widths: [2] })).sheets.s.cells.B1, { type: 'number', value: 12 });
  assert.throws(() => tools.textToColumns(state, { range: 'A1:B2' }), /one column/);
});

test('flash fill learns names, initials and codes from one or two examples', () => {
  const learn = (people, ...examples) => { const state = book({ ...Object.fromEntries(people.map((name, i) => [`A${i + 1}`, name])), ...Object.fromEntries(examples.map((text, i) => [`B${i + 1}`, text])) }); return column(write(state, tools.flashFill(state, { address: 'B1' })), 'B', 1, people.length); };
  const people = ['Ada Lovelace', 'Grace Hopper', 'Alan Turing'];
  assert.deepEqual(learn(people, 'Ada'), ['Ada', 'Grace', 'Alan']);
  assert.deepEqual(learn(people, 'Lovelace, Ada'), ['Lovelace, Ada', 'Hopper, Grace', 'Turing, Alan']);
  assert.deepEqual(learn(people, 'AL'), ['AL', 'GH', 'AT']);
  assert.deepEqual(learn(['x-204', 'y-77'], '204'), [204, '77']);
  assert.throws(() => learn(people, 'zebra'), /No clear pattern/);
});

test('subtotals add one row per group and group the detail', () => {
  const state = applyOfficeCommand(book(SALES), { type: 'sortRange', range: 'A1:C5', hasHeader: true, levels: [{ column: 0 }] }), plan = tools.subtotalRows(state, { range: 'A1:C5', groupBy: 0, columns: [2] }), after = applyOfficeCommand(state, { type: 'batch', commands: plan.commands });
  assert.deepEqual([plan.groups, column(after, 'A', 2, 7), column(after, 'C', 2, 7), after.sheets.s.rowLevels], [2, ['North', 'North', 'North', 'North Total', 'South', 'South Total'], [10, 7, 3, 20, 5, 5], { 1: 1, 2: 1, 3: 1, 5: 1 }]);
});

test('consolidating matches labels across sheets', () => {
  const state = book({ A1: '', B1: 'Q1', A2: 'North', B2: 1, A3: 'South', B3: 2 }, { other: { A1: '', B1: 'Q1', C1: 'Q2', A2: 'South', B2: 10, C2: 4 } }), cells = write(state, tools.consolidate(state, { ranges: ['A1:B3', 'Other!A1:C2'], to: 'E1' })).sheets.s.cells;
  assert.deepEqual(['F1', 'G1', 'E3', 'F2', 'F3', 'G3', 'G2'].map(address => cells[address]?.value), ['Q1', 'Q2', 'South', 1, 12, 4, undefined]);
});

test('goal seek and what-if tables use the real calculation', () => {
  const state = book({ A1: 1000, A2: 0.1, A3: '=A1*(1+A2)^2', C1: '=A3', C2: 0.1, C3: 0.2 }), plan = tools.goalSeek(state, { formula: 'A3', target: 1440, input: 'A2' });
  assert.ok(Math.abs(plan.value - 0.2) < 1e-9);
  assert.throws(() => tools.goalSeek(book({ A1: 2, A2: '=A1*A1+1' }), { formula: 'A2', target: 0, input: 'A1' }), /No value reaches/);
  const table = write(state, tools.dataTable(book({ A1: 1000, A2: 0.1, A3: '=A1*(1+A2)', C1: '', D1: '=A3', C2: 0.1, C3: 0.5 }), { range: 'C1:D3', columnInput: 'A2' }));
  assert.deepEqual(column(table, 'D', 2, 3), [1100, 1500]);
});

test('names, finding and tracing point at the right cells', () => {
  const state = book({ ...SALES, D2: '=C2*2', D3: '=Other!A1/0', E2: '=D2' }, { other: { A1: '=Main!C2' } });
  assert.deepEqual(tools.namesFromSelection(state, { range: 'A1:C5' }).commands.map(({ name, range }) => [name, range]), [['Region', 'A2:A5'], ['Product', 'B2:B5'], ['Amount', 'C2:C5']]);
  assert.equal(tools.dataRegion(state.sheets.s, 'B3'), 'A1:E5');
  assert.deepEqual([tools.findCells(state, { kind: 'formulas' }), tools.findCells(state, { kind: 'errors' }), tools.findCells(state, { kind: 'blanks', range: 'D1:D3' })], [['D2', 'E2', 'D3'], ['D3'], ['D1']]);
  assert.deepEqual(tools.findText(state, { query: 'core', after: { sheetId: 's', address: 'B3' } }).map(item => item.address), ['B5', 'B2', 'B3']);
  assert.deepEqual([tools.traceCells(state, { address: 'D2' }), tools.traceCells(state, { address: 'C2', direction: 'dependents' })], [['Main!C2'], ['Main!D2', 'Other!A1']]);
  assert.equal(tools.workbookStatistics(state).workbook.errors, 1);
});

test('a pivot groups, totals, filters and refreshes, and never covers other cells', () => {
  const pivot = { id: 'p', sourceSheetId: 's', source: 'A1:C5', rows: [0], columns: [1], values: [{ field: 2, kind: 'sum' }], at: 'E1' };
  let state = applyOfficeCommand(book(SALES), { type: 'upsertPivot', pivot });
  const grid = () => [1, 2, 3, 4].map(row => ['E', 'F', 'G', 'H'].map(letter => state.sheets.s.cells[letter + row]?.value ?? null));
  assert.deepEqual(grid(), [['Region', 'Core', 'Edge', 'Total'], ['North', 13, 7, 20], ['South', 5, null, 5], ['Total', 18, 7, 25]]);
  state = applyOfficeCommand(applyOfficeCommand(state, { type: 'setCells', cells: { A3: 'North' } }), { type: 'refreshPivots' });
  assert.deepEqual(grid(), [['Region', 'Core', 'Edge', 'Total'], ['North', 18, 7, 25], ['Total', 18, 7, 25], [null, null, null, null]]);
  const filtered = applyOfficeCommand(state, { type: 'upsertPivot', pivot: { ...pivot, columns: [], values: [{ field: 2, kind: 'average' }, { field: 1, kind: 'count' }], filters: { 1: ['Core'] } } }).sheets.s;
  assert.deepEqual([filtered.pivots.length, filtered.cells.F1.value, filtered.cells.F2.value, filtered.cells.G2.value], [1, 'Average of Amount', 6, 3]);
  assert.throws(() => applyOfficeCommand(state, { type: 'upsertPivot', pivot: { ...pivot, id: 'q', at: 'B8', source: 'A1:C5' } }) && applyOfficeCommand(state, { type: 'upsertPivot', pivot: { ...pivot, id: 'q', at: 'A4' } }), /would cover A4/);
  assert.equal(applyOfficeCommand(state, { type: 'deletePivot', id: 'p' }).sheets.s.cells.E1, undefined);
});
