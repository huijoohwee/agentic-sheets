import { addressOf, requireValue } from './schema.mjs';
import { OFFICE_LIMITS, parseA1Range, parseA1Ref } from './formula-parser.mjs';
import { evaluateOfficeWorkbook } from './formula-engine.mjs';

/** The one list of ways to sum up numbers, shared by every data tool. */
export const AGGREGATES = Object.freeze({ sum: 'Sum', count: 'Count', average: 'Average', max: 'Max', min: 'Min' });
export function reduce(kind, list) { const total = list.reduce((sum, value) => sum + value, 0), value = { sum: total, count: list.length, average: total / list.length, max: Math.max(...list), min: Math.min(...list) }[kind]; requireValue(value !== undefined, 'INVALID', 'Unknown summary'); return Number(value.toPrecision(15)); }

const textOf = value => value === null || value === undefined || value === '' ? '(blank)' : value === true ? 'TRUE' : value === false ? 'FALSE' : value;
const order = (a, b) => typeof a === typeof b ? (typeof a === 'number' ? a - b : String(a).localeCompare(String(b), undefined, { numeric: true })) : typeof a === 'number' ? -1 : 1;
const cellOf = value => value === null ? null : typeof value === 'number' ? { type: 'number', value } : { type: 'text', value: String(value) };

/** Read the source of a pivot: field names from its first row and one record for each row below. */
export function pivotSource(book, { sourceSheetId, source }, evaluated = evaluateOfficeWorkbook(book)) {
  const sheet = book.sheets[sourceSheetId], r = sheet && parseA1Range(String(source ?? ''), sheet); requireValue(r && r.endRow > r.startRow, 'REFERENCE', 'Select a heading row and at least one row of data');
  const found = evaluated.sheets[sourceSheetId] ?? {}, value = (row, column) => found[addressOf(row, column)]?.value ?? null, columns = Array.from({ length: r.endCol - r.startCol + 1 }, (_, i) => r.startCol + i);
  const fields = columns.map((column, i) => String(value(r.startRow, column) ?? `Column ${i + 1}`)), records = [];
  for (let row = r.startRow + 1; row <= r.endRow; row++) { const record = columns.map(column => value(row, column)); if (record.some(item => item !== null)) records.push(record); }
  return { fields, records };
}

function check(pivot, fields) {
  const known = at => Number.isInteger(at) && at >= 0 && at < fields.length, rows = pivot.rows ?? [], columns = pivot.columns ?? [], values = pivot.values ?? [];
  requireValue(values.length > 0 && values.length <= 8 && values.every(item => known(item.field) && AGGREGATES[item.kind]), 'INVALID', 'Choose at least one value to summarize');
  requireValue(rows.length + columns.length > 0 && rows.length <= 4 && columns.length <= 2 && [...rows, ...columns].every(known) && new Set([...rows, ...columns]).size === rows.length + columns.length, 'INVALID', 'Choose a field for the rows or the columns, and use each field once');
  return { rows, columns, values, filters: pivot.filters ?? {} };
}

/** Lay a pivot out as cells: row labels on the left, column labels on top, and totals at the end of both. */
export function pivotLayout(book, pivot, evaluated) {
  const { fields, records } = pivotSource(book, pivot, evaluated), { rows, columns, values, filters } = check(pivot, fields), at = parseA1Ref(pivot.at); requireValue(at, 'REFERENCE', 'Choose where the pivot table goes');
  const kept = records.filter(record => Object.entries(filters).every(([field, allowed]) => allowed.map(String).includes(String(textOf(record[field]))))), keyOf = (record, list) => JSON.stringify(list.map(field => textOf(record[field])));
  const keys = list => [...new Set(kept.map(record => keyOf(record, list)))].map(key => JSON.parse(key)).sort((a, b) => { for (let i = 0; i < a.length; i++) { const diff = order(a[i], b[i]); if (diff) return diff; } return 0; });
  const rowKeys = rows.length ? keys(rows) : [], columnKeys = columns.length ? keys(columns) : [[]], groups = new Map();
  for (const record of kept) for (const row of rows.length ? [keyOf(record, rows), 'all'] : ['all']) for (const column of columns.length ? [keyOf(record, columns), 'all'] : ['[]']) { const key = row + '|' + column; if (!groups.has(key)) groups.set(key, []); groups.get(key).push(record); }
  const numberOf = (row, column, { field, kind }) => { const list = (groups.get(row + '|' + column) ?? []).map(record => record[field]), numbers = list.filter(item => typeof item === 'number'); if (kind === 'count') { const count = list.filter(item => item !== null).length; return count || null; } return numbers.length ? reduce(kind, numbers) : null; };
  const nameOf = ({ field, kind }) => `${AGGREGATES[kind]} of ${fields[field]}`, lead = Math.max(1, rows.length), headRows = Math.max(1, columns.length + (columns.length && values.length > 1 ? 1 : 0)), grid = [];
  const slots = [...columnKeys.flatMap(key => values.map(value => ({ key, value, id: columns.length ? JSON.stringify(key) : '[]' }))), ...(columns.length ? values.map(value => ({ key: null, value, id: 'all' })) : [])];
  for (let line = 0; line < headRows; line++) grid.push([...Array.from({ length: lead }, (_, i) => line === headRows - 1 && rows.length ? fields[rows[i]] : null), ...slots.map(({ key, value }, i) => !columns.length ? nameOf(value) : line < columns.length ? (i % values.length ? null : key ? key[line] : line ? null : 'Total') : nameOf(value))]);
  rowKeys.forEach((key, i) => { const same = rowKeys[i - 1]; let shared = Boolean(same); grid.push([...key.map((part, depth) => { shared = shared && same[depth] === part; return shared && depth < key.length - 1 ? null : part; }), ...slots.map(({ id, value }) => numberOf(JSON.stringify(key), id, value))]); });
  grid.push(['Total', ...Array(lead - 1).fill(null), ...slots.map(({ id, value }) => numberOf('all', id, value))]);
  requireValue(at.row + grid.length <= OFFICE_LIMITS.rows && at.column + grid[0].length <= OFFICE_LIMITS.columns, 'LIMIT', 'The pivot table does not fit on this worksheet from here');
  return { grid, headRows, fields, range: `${pivot.at}:${addressOf(at.row + grid.length - 1, at.column + grid[0].length - 1)}` };
}

/** Write a pivot's cells in place of its previous ones. Other cells in the way are never overwritten. */
export function placePivot(book, sheet, pivot, evaluated) {
  const { grid, headRows, range } = pivotLayout(book, pivot, evaluated), before = new Set(pivot.range ? parseA1Range(pivot.range)?.addresses ?? [] : []), next = parseA1Range(range), at = parseA1Ref(pivot.at);
  const taken = next.addresses.find(address => sheet.cells[address] && !before.has(address)); requireValue(!taken, 'CONFLICT', `The pivot table would cover ${taken}. Choose an empty place.`);
  for (const address of before) { delete sheet.cells[address]; delete sheet.styles[address]; }
  grid.forEach((line, r) => line.forEach((value, c) => { const address = addressOf(at.row + r, at.column + c), cell = cellOf(value), last = r === grid.length - 1; if (cell) sheet.cells[address] = cell; if (r < headRows || last) sheet.styles[address] = { bold: true, ...(r === headRows - 1 ? { border: 'bottom:thin' } : last ? { border: 'top:thin' } : {}) }; }));
  sheet.rows = Math.max(sheet.rows, next.endRow + 1); sheet.columns = Math.max(sheet.columns, next.endCol + 1);
  return range;
}
