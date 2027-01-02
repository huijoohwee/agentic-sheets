import { amountColumns, readAmount } from './table-summary.mjs';

const DIRECTIONS = [['asc', 'A to Z, low to high'], ['desc', 'Z to A, high to low']];
const known = (columns, id) => typeof id === 'string' && columns.some(column => column.id === id);

/** Keep only choices that still fit the table, so a renamed or removed column cannot hide records. */
export function readTableView(view, columns) {
  const { filter, sort, boardColumn } = view && typeof view === 'object' ? view : {};
  return {
    filter: known(columns, filter?.columnId) && typeof filter.value === 'string' ? { columnId: filter.columnId, value: filter.value } : null,
    sort: known(columns, sort?.columnId) ? { columnId: sort.columnId, direction: sort.direction === 'desc' ? 'desc' : 'asc' } : null,
    boardColumn: known(columns, boardColumn) ? boardColumn : '',
  };
}

const DATE = /^\d{4}-\d{2}-\d{2}(?:T\S+)?$/u, MONTH = /^\d{4}-(?:0[1-9]|1[0-2])$/u;

/** Columns whose every filled cell is a date, so a calendar or timeline can place their records. */
export const dateColumns = ({ columns, rows }) => columns.filter((_, index) => {
  const filled = rows.map(row => row.cells[index]).filter(Boolean);
  return filled.length > 0 && filled.every(text => DATE.test(text));
});

/** The calendar's columns and the month to open: this one, else the next with a record, else the last. Null without dates. */
export function readTableCalendar(view, table, thisMonth = new Date().toISOString().slice(0, 7)) {
  const dates = dateColumns(table);
  if (!dates.length) return null;
  const startColumnId = known(dates, view?.calendarStart) ? view.calendarStart : dates[0].id;
  const endColumnId = known(dates, view?.calendarEnd) && view.calendarEnd !== startColumnId ? view.calendarEnd : null;
  const at = table.columns.findIndex(({ id }) => id === startColumnId);
  const months = table.rows.map(row => row.cells[at].slice(0, 7)).filter(month => MONTH.test(month)).sort();
  return { startColumnId, endColumnId, month: months.find(month => month >= thisMonth) ?? months.at(-1) ?? thisMonth };
}

/** Pick and order the shown rows. The Base query matches and sorts; amounts such as `$1,200` sort by value. */
export function arrangeRows({ columns, rows }, { filter = null, sort = null }, search, { defineRelationalTable, queryRelationalTable }) {
  if (!rows.length || (!filter && !sort && !search.trim())) return rows;
  const define = (fields, list, read) => defineRelationalTable({ id: 'arranged', name: 'Arranged', primaryKey: 'record:key',
    columns: fields.map(([id, kind]) => ({ id: `field:${id}`, name: id, kind })),
    rows: list.map(({ row, key }) => ({ 'record:key': key, ...Object.fromEntries(fields.map(([id]) => [`field:${id}`, read(row, id)])) })) });
  const at = new Map(columns.map(({ id }, index) => [id, index])), text = (row, id) => row.cells[at.get(id)] || null;
  let kept = rows.map((row, index) => ({ row, key: `row-${index}` }));
  const keep = result => { const byKey = new Map(kept.map(entry => [entry.key, entry])); kept = result.rows.map(row => byKey.get(row['record:key'])); };
  const needle = search.trim().toLowerCase();
  // Row keys are not shown, so a search reads the cells only.
  if (needle) kept = kept.filter(({ row }) => row.cells.some(cell => cell.toLowerCase().includes(needle)));
  if (filter) keep(queryRelationalTable(define([[filter.columnId, 'text']], kept, text), { filters: [filter.value === '' ? { columnId: `field:${filter.columnId}`, operator: 'isEmpty' } : { columnId: `field:${filter.columnId}`, operator: 'eq', value: filter.value }] }));
  if (sort) {
    const amounts = amountColumns({ columns, rows }).has(sort.columnId);
    const source = define([[sort.columnId, amounts ? 'number' : 'text']], kept, (row, id) => amounts ? readAmount(text(row, id) ?? '')?.value ?? null : text(row, id));
    keep(queryRelationalTable(source, { sorts: [{ columnId: `field:${sort.columnId}`, direction: sort.direction }] }));
  }
  return kept.map(({ row }) => row);
}

/** Controls for the table shown below them. A saved choice belongs to its table; the search text does not. */
export function createTableArrangement(controls, { onSave, onSearch }) {
  const make = label => { const node = document.createElement('select'); node.className = 'agentic-form-control'; node.setAttribute('aria-label', label); controls.append(node); return node; };
  const search = document.createElement('input');
  search.type = 'search'; search.className = 'agentic-form-control'; search.placeholder = 'Search records'; search.setAttribute('aria-label', 'Search table records');
  search.addEventListener('input', () => onSearch());
  controls.append(search);
  const filterColumn = make('Table filter column'), filterValue = make('Table filter value'), sortColumn = make('Table sort column'), direction = make('Table sort order'), board = make('Table board column'), start = make('Table date start'), end = make('Table date end');
  let shownId = null;
  function fill(select, pairs, value) {
    select.replaceChildren(...pairs.map(([id, name]) => { const option = document.createElement('option'); option.value = id; option.textContent = name; return option; }));
    select.value = value;
  }
  const save = filter => onSave({ filter, sort: sortColumn.value ? { columnId: sortColumn.value, direction: direction.value } : null, boardColumn: board.value,
    ...(start.value ? { calendarStart: start.value, calendarEnd: end.value } : {}) });
  const chosenFilter = () => filterColumn.value ? { columnId: filterColumn.value, value: filterValue.value.slice(1) } : null;
  // A new filter column starts at its first value, so choosing it always shows some records.
  filterColumn.addEventListener('change', () => save(filterColumn.value ? { columnId: filterColumn.value, value: firstValue(filterColumn.value) } : null));
  for (const select of [filterValue, sortColumn, direction, board, start, end]) select.addEventListener('change', () => save(chosenFilter()));
  let firstValue = () => '';
  return {
    /** Show the table's saved choices and return the rows, board column and calendar to draw. */
    arrange(table, saved, base) {
      const view = readTableView(saved, table.columns), fields = table.columns.map(({ id, name }) => [id, name]);
      const valuesOf = id => [...new Set(table.rows.map(row => row.cells[table.columns.findIndex(column => column.id === id)]))].sort((a, b) => a.localeCompare(b, 'en', { numeric: true }));
      firstValue = id => valuesOf(id).find(Boolean) ?? '';
      if (table.id !== shownId) { shownId = table.id; search.value = ''; }
      const named = (role, none) => [['', none], ...fields.map(([id, name]) => [id, `${role}: ${name}`])];
      fill(filterColumn, named('Filter', 'Filter: none'), view.filter?.columnId ?? '');
      // Values carry a leading mark so that a blank cell is still a choice.
      const values = view.filter ? [...new Set([...valuesOf(view.filter.columnId), view.filter.value])] : [];
      fill(filterValue, values.map(value => [`=${value}`, value || '(blank)']), `=${view.filter?.value ?? ''}`);
      fill(sortColumn, named('Sort', 'Sort: none'), view.sort?.columnId ?? '');
      fill(direction, DIRECTIONS, view.sort?.direction ?? 'asc');
      fill(board, named('Board', 'Board: automatic'), view.boardColumn);
      const calendar = readTableCalendar(saved, table), dates = dateColumns(table).map(({ id, name }) => [id, name]);
      fill(start, dates.map(([id, name]) => [id, `Dates: ${name}`]), calendar?.startColumnId ?? '');
      fill(end, [['', 'Ends: same day'], ...dates.filter(([id]) => id !== calendar.startColumnId).map(([id, name]) => [id, `Ends: ${name}`])], calendar?.endColumnId ?? '');
      filterValue.hidden = !view.filter; direction.hidden = !view.sort; start.hidden = !calendar; end.hidden = dates.length < 2;
      return { rows: arrangeRows(table, view, search.value, base), boardColumn: view.boardColumn, calendar };
    },
  };
}
