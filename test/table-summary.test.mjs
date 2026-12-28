import test from 'node:test';
import assert from 'node:assert/strict';
import { amountColumns, readAmount, summarizeTable } from '../sheets/table-summary.mjs';
import * as base from '../sheets/dist/browser-data-view.js';

const table = { id: 't', name: 'Orders', columns: [{ id: 'id', name: 'Order' }, { id: 'region', name: 'Region' }, { id: 'stage', name: 'Stage' }, { id: 'amount', name: 'Amount' }, { id: 'mixed', name: 'Mixed' }],
  rows: [['1', 'East', 'Won', '$1,200', '$5'], ['2', 'West', 'Open', '$50.50', '5%'], ['3', 'East', 'Won', '($200)', '1'], ['4', '', 'Open', '', '2']].map(cells => ({ id: cells[0], cells })) };
const cells = result => result.rows.map(row => row.cells);

test('amounts are read only from whole numbers with one recognized unit', () => {
  assert.deepEqual(['$1,200', '(35)', '-4.5%', 'S$.5', '-$3'].map(text => readAmount(text)?.value), [1200, -35, -4.5, 0.5, -3]);
  for (const text of ['ORD-101', '2026-01-02', '1,20', '12 kg', '(5', '-(5)', '$', '%', '', 'Q1']) assert.equal(readAmount(text), null, text);
  assert.deepEqual([...amountColumns(table).keys()], ['id', 'amount']);
});

test('a cross-tab shows aligned splits, blanks, units and totals', () => {
  const result = summarizeTable(table, { groupBy: 'region', splitBy: 'stage', valueId: 'amount', measure: 'sum' }, base);
  assert.deepEqual(result.columns.map(column => column.name), ['Region', 'Won', 'Open', 'Sum']);
  assert.deepEqual(cells(result), [['East', '$1,000', '—', '$1,000'], ['West', '—', '$50.5', '$50.5'], ['(blank)', '—', '—', '—'], ['Total', '$1,000', '$50.5', '$1,050.5']]);
  assert.deepEqual(cells(summarizeTable(table, { groupBy: 'stage', splitBy: 'region', measure: 'count' }, base)), [['Won', '2', '0', '0', '2'], ['Open', '0', '1', '1', '2'], ['Total', '2', '1', '1', '4']]);
  for (const [measure, total] of [['min', '-$200'], ['max', '$1,200'], ['avg', '$350.17']]) assert.equal(cells(summarizeTable(table, { groupBy: 'stage', valueId: 'amount', measure }, base)).at(-1)[1], total);
  assert.deepEqual(cells(summarizeTable(table, { groupBy: 'amount', valueId: 'amount', measure: 'count' }, base)).at(-1), ['Total', '4']);
  assert.throws(() => summarizeTable(table, { groupBy: 'region', valueId: 'mixed', measure: 'sum' }, base), /numbers/);
});
