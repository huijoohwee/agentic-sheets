import { attachViewHost } from './record-views.mjs';

const MEASURES = [['sum', 'Sum'], ['count', 'Count of rows'], ['avg', 'Average'], ['min', 'Minimum'], ['max', 'Maximum']];
const AMOUNT = /^(\()?(-)?((?:S|A|C|HK)?\$|[€£¥])?(-)?(\d{1,3}(?:,\d{3})+|\d+)?(\.\d+)?(%)?(\))?$/;

/** Read a shown amount such as `$1,200`, `(35)` or `4.5%`. Returns null for any other text. */
export function readAmount(text) {
  const match = AMOUNT.exec(String(text).trim());
  if (!match || (!match[5] && !match[6]) || Boolean(match[1]) !== Boolean(match[8])) return null;
  const value = Number(`${(match[5] ?? '0').replaceAll(',', '')}${match[6] ?? ''}`), negative = [match[1], match[2], match[4]].filter(Boolean).length;
  return negative > 1 ? null : { value: negative ? -value : value, prefix: match[3] ?? '', suffix: match[7] ?? '' };
}

/** Columns whose every filled cell is an amount in one unit. Mixed units have no meaningful total. */
export function amountColumns({ columns, rows }) {
  const units = new Map();
  columns.forEach(({ id }, index) => {
    const amounts = rows.map(row => row.cells[index]).filter(text => text !== '').map(readAmount);
    if (!amounts.length || amounts.includes(null)) return;
    const [{ prefix, suffix }] = amounts;
    if (amounts.every(amount => amount.prefix === prefix && amount.suffix === suffix)) units.set(id, { prefix, suffix });
  });
  return units;
}

/** Lay out a cross-tab from the shown cells of a table. The Base query does the grouping and the totals. */
export function summarizeTable(table, { groupBy, splitBy = '', valueId = '', measure = 'sum' }, { defineRelationalTable, queryRelationalTable }) {
  const units = amountColumns(table), unit = units.get(valueId), counting = measure === 'count';
  if (!counting && !unit) throw new TypeError('Choose a column of numbers to summarize');
  const source = defineRelationalTable({ id: 'summary', name: 'Summary', primaryKey: 'record:key',
    columns: table.columns.map(({ id, name }) => ({ id: `field:${id}`, name: name || id, kind: units.has(id) && id === valueId && id !== groupBy && id !== splitBy ? 'number' : 'text' })),
    rows: table.rows.map((row, index) => ({ 'record:key': String(index), ...Object.fromEntries(table.columns.map(({ id }, at) => [`field:${id}`,
      id === valueId && id !== groupBy && id !== splitBy ? readAmount(row.cells[at])?.value ?? null : row.cells[at] === '' ? null : row.cells[at]])) })) });
  const result = queryRelationalTable(source, { groupBy: `field:${groupBy}`, splitBy: splitBy ? `field:${splitBy}` : null });
  const show = (count, aggregates) => {
    if (counting) return String(count);
    const value = aggregates[`field:${valueId}`]; if (!value?.count) return '—';
    const number = Number(value[measure].toPrecision(12)), text = Math.abs(number).toLocaleString('en-US', { maximumFractionDigits: 2 });
    return `${number < 0 ? '-' : ''}${unit.prefix}${text}${unit.suffix}`;
  };
  const label = key => key === null ? '(blank)' : String(key), nameOf = id => table.columns.find(column => column.id === id)?.name || id;
  const overall = result.totals ?? grandTotal(result.groups, `field:${valueId}`);
  return {
    columns: [{ id: 'group', name: nameOf(groupBy) }, ...(result.splits ?? []).map((split, index) => ({ id: `split-${index}`, name: label(split.key), kind: 'number' })), { id: 'total', name: MEASURES.find(([id]) => id === measure)[1], kind: 'number' }],
    rows: [...result.groups.map((group, index) => ({ id: `group-${index}`, cells: [label(group.key), ...(group.splits ?? []).map(split => show(split.count, split.aggregates)), show(group.count, group.aggregates)] })),
      { id: 'total', cells: ['Total', ...(result.splits ?? []).map(split => show(split.count, split.aggregates)), show(result.rows.length, overall)] }],
  };
}
function grandTotal(groups, id) {
  const parts = groups.map(group => group.aggregates[id]).filter(part => part?.count);
  const count = parts.reduce((total, part) => total + part.count, 0), sum = parts.reduce((total, part) => total + part.sum, 0);
  return { [id]: { count, sum, avg: count ? sum / count : null, min: Math.min(...parts.map(part => part.min)), max: Math.max(...parts.map(part => part.max)) } };
}

/** Summary controls and result for the table shown above them. Choices stay while the same table is edited. */
export function createTableSummary(controls, host, { onError }) {
  const make = (label, pairs = []) => {
    const select = document.createElement('select'); select.className = 'agentic-form-control'; select.setAttribute('aria-label', label);
    select.addEventListener('change', () => draw().catch(onError)); controls.append(select); fill(select, pairs); return select;
  };
  const rowField = make('Summary rows'), columnField = make('Summary columns'), measure = make('Summary measure', MEASURES), valueField = make('Summary values');
  const message = document.createElement('p'); message.className = 'agentic-dashboard-observation'; host.before(message);
  let table = null, surface = null, view = null, loading = null;
  function fill(select, pairs, fallback = pairs[0]?.[0] ?? '') {
    const kept = select.value;
    select.replaceChildren(...pairs.map(([value, text]) => { const option = document.createElement('option'); option.value = value; option.textContent = text; return option; }));
    select.value = pairs.some(([value]) => value === kept) && kept ? kept : fallback;
  }
  async function draw() {
    valueField.hidden = measure.value === 'count';
    const empty = table && !table.rows.length, ready = table && !empty && (measure.value === 'count' || valueField.value);
    message.textContent = ready ? '' : empty ? 'No records match the search or filter.' : table ? 'This table has no column of numbers in one unit. Choose “Count of rows”.' : 'Select a table to summarize it.';
    message.hidden = Boolean(ready); host.hidden = !ready;
    if (!ready) return;
    loading ??= import('./browser-data-view.js'); const base = await loading;
    surface ??= attachViewHost(host); await surface.ready;
    if (!table) return;
    try {
      const result = summarizeTable(table, { groupBy: rowField.value, splitBy: columnField.value === rowField.value ? '' : columnField.value, valueId: valueField.value, measure: measure.value }, base);
      const state = { ...result, layout: 'table', ariaLabel: `Summary of ${table.name}` };
      if (view) view.update(state); else view = base.mountDataView(surface.content, state);
    } catch (failure) {
      host.hidden = true; message.hidden = false; message.textContent = failure.code === 'LIMIT_EXCEEDED' || failure instanceof RangeError ? 'That column has too many different values to summarize. Choose another one.' : failure.message;
    }
  }
  return { update(next) {
    const changed = next?.id !== table?.id; table = next;
    if (table) {
      if (changed) for (const select of [rowField, columnField, valueField]) select.value = '';
      const fields = table.columns.map(({ id, name }) => [id, name || id]), units = amountColumns(table), labels = fields.filter(([id]) => !units.has(id));
      const named = (role, list) => list.map(([id, name]) => [id, `${role}: ${name}`]);
      fill(rowField, named('Rows', fields), (labels[1] ?? fields[0])[0]); fill(columnField, [['', 'Columns: none'], ...named('Columns', fields)]); fill(valueField, named('Values', fields.filter(([id]) => units.has(id))));
    }
    draw().catch(onError);
  } };
}
