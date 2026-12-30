import test from 'node:test';
import assert from 'node:assert/strict';
import { arrangeRows, readTableView } from '../sheets/table-view.mjs';
import { applyOfficeCommand, createOfficeWorkbook, undoOffice } from '../sheets/workbook-model.mjs';
import * as base from '../sheets/dist/browser-data-view.js';

const table = { id: 't', name: 'Orders', columns: [{ id: 'id', name: 'Order' }, { id: 'region', name: 'Region' }, { id: 'amount', name: 'Amount' }],
  rows: [['A-1', 'East', '$1,200'], ['A-2', 'West', '$50.50'], ['A-3', 'East', '($200)'], ['A-4', '', ''], ['A-5', 'East', '$900']].map(cells => ({ id: cells[0], cells })) };
const ids = (view, search = '') => arrangeRows(table, view, search, base).map(row => row.id);

test('amounts sort by value, ties keep their order and blanks come last both ways', () => {
  assert.deepEqual(ids({ sort: { columnId: 'amount', direction: 'asc' } }), ['A-3', 'A-2', 'A-5', 'A-1', 'A-4']);
  assert.deepEqual(ids({ sort: { columnId: 'amount', direction: 'desc' } }), ['A-1', 'A-5', 'A-2', 'A-3', 'A-4']);
  assert.deepEqual(ids({ sort: { columnId: 'region', direction: 'asc' } }), ['A-1', 'A-3', 'A-5', 'A-2', 'A-4']);
  assert.deepEqual(table.rows.map(row => row.id), ['A-1', 'A-2', 'A-3', 'A-4', 'A-5'], 'the source rows stay as they were');
});

test('a filter, a search and a sort combine, and blanks can be filtered', () => {
  assert.deepEqual(ids({ filter: { columnId: 'region', value: 'East' }, sort: { columnId: 'amount', direction: 'desc' } }), ['A-1', 'A-5', 'A-3']);
  assert.deepEqual(ids({ filter: { columnId: 'region', value: '' } }), ['A-4']);
  assert.deepEqual(ids({ filter: { columnId: 'region', value: 'East' } }, ' $9 '), ['A-5']);
  assert.deepEqual(ids({}, 'WEST'), ['A-2']);
  assert.deepEqual(ids({}, 'row-'), [], 'internal row keys are not searchable');
  assert.deepEqual(ids({}, '   '), ids({}));
});

test('saved choices that no longer fit the table are ignored', () => {
  const view = { filter: { columnId: 'gone', value: 'x' }, sort: { columnId: 'amount', direction: 'sideways' }, boardColumn: 'region' };
  assert.deepEqual(readTableView(view, table.columns), { filter: null, sort: { columnId: 'amount', direction: 'asc' }, boardColumn: 'region' });
  for (const broken of [undefined, null, 'text', 7, { filter: 'x', sort: [], boardColumn: {} }]) {
    assert.deepEqual(readTableView(broken, table.columns), { filter: null, sort: null, boardColumn: '' });
  }
});

test('an arrangement is saved with its table and undone with the workbook', () => {
  const book = createOfficeWorkbook({ tables: { t: { id: 't', name: 'Orders', columns: table.columns, rows: [] } } });
  const view = { filter: { columnId: 'region', value: 'East' }, sort: null, boardColumn: 'region' };
  const saved = applyOfficeCommand(book, { type: 'upsertTable', table: { ...book.tables.t, view } });
  assert.deepEqual(saved.tables.t.view, view);
  assert.equal(undoOffice(saved).tables.t.view, undefined);
});
