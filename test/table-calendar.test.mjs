import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { dateColumns, readTableCalendar } from '../sheets/table-view.mjs';

const columns = ['name', 'start', 'end', 'note'].map(id => ({ id, name: id }));
const table = (...rows) => ({ id: 't', name: 'Plan', columns, rows: rows.map((cells, index) => ({ id: `r${index}`, cells })) });
const plan = table(['Kick-off', '2027-01-04', '2027-01-06', 'soon'], ['Review', '2027-03-01', '', '2027-03-02'], ['Later', '', '', '']);

test('only columns whose filled cells are all dates can place records', () => {
  assert.deepEqual(dateColumns(plan).map(column => column.id), ['start', 'end']);
  assert.deepEqual(dateColumns(table(['a', '2027-01-04T09:00:00Z', '4 Jan 2027', '45000'])).map(column => column.id), ['start']);
  assert.deepEqual(dateColumns(table(['a', '', '', ''])), []);
  assert.equal(readTableCalendar({ calendarStart: 'start' }, table(['a', 'b', 'c', 'd'])), null);
});

test('a calendar opens where the records are', () => {
  const month = today => readTableCalendar(null, plan, today).month;
  assert.equal(month('2027-03'), '2027-03', 'the current month when it has records');
  assert.equal(month('2026-12'), '2027-01', 'the next month with records');
  assert.equal(month('2027-02'), '2027-03');
  assert.equal(month('2028-01'), '2027-03', 'the last month when every record has passed');
  assert.equal(readTableCalendar(null, table(['a', '2027-13-01', '', '']), '2027-05').month, '2027-05', 'an impossible month is never opened');
});

test('saved date columns are used only while they still hold dates', () => {
  const read = view => { const { startColumnId, endColumnId } = readTableCalendar(view, plan, '2027-01'); return [startColumnId, endColumnId]; };
  assert.deepEqual(read(undefined), ['start', null]);
  assert.deepEqual(read({ calendarStart: 'start', calendarEnd: 'end' }), ['start', 'end']);
  assert.deepEqual(read({ calendarStart: 'end', calendarEnd: 'end' }), ['end', null]);
  assert.deepEqual(read({ calendarStart: 'note', calendarEnd: 'gone' }), ['start', null]);
});

test('the installed record views carry the calendar styles once, and no second copy of the shared controls', async () => {
  const css = await readFile(new URL('../sheets/dist/browser-data-view.css', import.meta.url), 'utf8');
  for (const rule of ['.base-data-calendar{--view-accent:', '.base-calendar-month-grid{', '.base-calendar-day-agenda{']) assert.equal(css.split(rule).length, 2, rule);
  assert.equal(css.includes('.agentic-menu-section-children'), false);
});
