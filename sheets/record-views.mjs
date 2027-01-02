import { columnLabel, coordinate } from './schema.mjs';

const columns = [
  { id: 'address', name: 'Cell' }, { id: 'column', name: 'Column', kind: 'select' },
  { id: 'kind', name: 'Cell type', kind: 'select' }, { id: 'value', name: 'Calculated value' },
];
const pageSize = 24;
export function projectCells(cells, results) {
  return Object.keys(cells).map(address => ({ address, ...coordinate(address) }))
    .sort((a, b) => a.row - b.row || a.column - b.column)
    .map(({ address, column }) => {
      const result = results[address], value = String(result?.error ? result.display : result?.value ?? '');
      return { id: address, cells: [address, columnLabel(column), cells[address].type, value.replaceAll('\u0000', '␀')] };
    });
}

export function attachViewHost(host) {
  const root = host.shadowRoot ?? host.attachShadow({ mode: 'open' });
  const css = document.createElement('link');
  css.rel = 'stylesheet'; css.href = new URL('./browser-data-view.css', import.meta.url).href;
  const controls = document.createElement('div'), content = document.createElement('div'), references = document.createElement('nav');
  const ready = new Promise((resolve, reject) => {
    css.onload = resolve; css.onerror = () => reject(new Error('Workbook record styles could not load.'));
  });
  root.replaceChildren(css, controls, content, references);
  const theme = matchMedia('(prefers-color-scheme: dark)');
  const applyTheme = () => {
    host.dataset.theme = theme.matches ? 'dark' : 'light';
    if (theme.matches) host.dataset.darkVariant = 'black'; else delete host.dataset.darkVariant;
  };
  applyTheme(); theme.addEventListener('change', applyTheme);
  return { controls, content, references, ready, destroy: () => theme.removeEventListener('change', applyTheme) };
}

export async function mountCellRecords(host, activate) {
  const { createRecordRelation, mountDataView, mountRecordViewToolbar } = await import('./browser-data-view.js');
  const { controls, content, references, ready } = attachViewHost(host);
  references.setAttribute('aria-label', 'Cell references');
  await ready;
  let layout = 'table', orientation = 'rows', offset = 0, rows = [], table, toolbar;
  let relation, addresses, selected;
  function renderReferences() {
    references.replaceChildren();
    if (!addresses?.has(selected)) return;
    function add(label, related) {
      if (!related.length) return;
      const group = document.createElement('p');
      group.append(label + ' ' + selected + ' ');
      for (const address of related) {
        const button = document.createElement('button');
        button.type = 'button'; button.textContent = address;
        button.addEventListener('click', () => activate(address));
        group.append(button, ' ');
      }
      references.append(group);
    }
    add('Inputs to', relation.from(selected).map(edge => edge.target));
    add('Formulas using', relation.to(selected).map(edge => edge.source));
  }
  function render() {
    const page = rows.slice(offset, offset + pageSize);
    const tools = { label: 'Worksheet record views', layout,
      status: page.length ? (offset + 1) + '–' + (offset + page.length) + ' of ' + rows.length + ' cells' : 'No populated cells',
      actions: [{ id: 'previous', label: 'Previous cells', disabled: !offset, invoke() { offset -= pageSize; render(); } },
        { id: 'next', label: 'Next cells', disabled: offset + page.length >= rows.length, invoke() { offset += pageSize; render(); } }],
      onLayoutChange(value) { layout = value; render(); } };
    if (toolbar) toolbar.update(tools); else toolbar = mountRecordViewToolbar(controls, tools);
    if (!page.length) { table?.destroy(); table = undefined; return; }
    const view = { columns, rows: page, layout, selectedRowId: page.some(row => row.id === selected) ? selected : null, ariaLabel: 'Populated worksheet cells', onActivateRow: activate,
      ...(layout === 'kanban' ? { groupByColumnId: 'kind' } : {}),
      ...(layout === 'multiDimensional' ? { orientation, onOrientationChange(value) { orientation = value; render(); } } : {}) };
    if (table) table.update(view); else table = mountDataView(content, view);
  }
  function select(address) {
    const index = rows.findIndex(row => row.id === address);
    if (index >= 0 && selected !== address) offset = Math.floor(index / pageSize) * pageSize;
    selected = address;
    render(); renderReferences();
  }
  return { select, update(cells, results, links, address) {
    rows = projectCells(cells, results);
    addresses = new Set([...Object.keys(cells), ...links.map(edge => edge.target)]);
    relation = createRecordRelation({ sources: addresses, targets: addresses, links });
    offset = Math.min(offset, Math.max(0, Math.floor((rows.length - 1) / pageSize) * pageSize));
    select(address);
  } };
}

export async function mountRelationalTableView(host, { onSelectRow, onTable, arrange } = {}) {
  const base = await import('./browser-data-view.js'), { createRecordRelation, mountDataView, mountRecordViewToolbar } = base;
  const { controls, content, references, ready } = attachViewHost(host);
  references.setAttribute('aria-label', 'Foreign-key record relations');
  await ready;
  let layout = 'table', orientation = 'rows', current = null, allTables = {}, selectedId = null, viewInst, toolbar, month, monthOf, from, scale;
  function formatCell(row, col, lookupMap) {
    const raw = row.values ? row.values[col.id] : row[col.id];
    if (col.kind === 'relation' && raw) {
      const ids = Array.isArray(raw) ? raw : Array.isArray(raw.targetIds) ? raw.targetIds : [raw];
      return ids.map(id => lookupMap.get(String(id)) ?? String(id)).join(', ');
    }
    return raw == null ? '' : typeof raw === 'object' ? JSON.stringify(raw) : String(raw);
  }
  function render() {
    references.replaceChildren();
    if (!current || !current.columns?.length) {
      onTable?.(null);
      viewInst?.destroy(); viewInst = undefined;
      const tools = { label: 'Relational table views', layout, status: 'No relational table selected', actions: [], onLayoutChange(v) { layout = v; render(); } };
      if (toolbar) toolbar.update(tools); else toolbar = mountRecordViewToolbar(controls, tools);
      return;
    }
    const sources = new Set(), targets = new Set(), links = [], lookupMap = new Map();
    for (const tbl of Object.values(allTables)) {
      for (const r of tbl.rows ?? []) {
        const src = r.values ?? r, rid = String(r.id ?? src[tbl.primaryKey || 'id'] ?? '');
        const label = (typeof src.name === 'string' && src.name !== rid ? src.name : null) ?? Object.values(src).find(v => typeof v === 'string' && v !== rid) ?? rid;
        if (rid) { targets.add(`${tbl.id}:${rid}`); lookupMap.set(rid, `${rid} (${label})`); }
      }
    }
    const cols = current.columns.map((c, idx) => ({
      id: c.id, name: c.name || c.id,
      kind: c.kind === 'select' || c.kind === 'status' || idx === 1 ? 'select' : 'text',
    }));
    const all = (current.rows ?? []).map((r, idx) => {
      const id = String(r.id ?? r.values?.[current.primaryKey || 'id'] ?? idx + 1);
      sources.add(id);
      for (const c of current.columns) {
        if (c.kind !== 'relation') continue;
        const raw = r.values ? r.values[c.id] : r[c.id];
        const targetTbl = raw?.targetTableId || c.targetTableId || '';
        const ids = Array.isArray(raw) ? raw : Array.isArray(raw?.targetIds) ? raw.targetIds : raw ? [raw] : [];
        for (const tid of ids) { const key = targetTbl ? `${targetTbl}:${tid}` : String(tid); targets.add(key); links.push({ source: id, target: key }); }
      }
      return { id, cells: current.columns.map(c => formatCell(r, c, lookupMap).replaceAll('\u0000', '␀')) };
    });
    const table = { id: current.id, name: current.name || 'Relational table', columns: cols, rows: all };
    const { rows, boardColumn, calendar } = arrange?.(table, current.view, base) ?? { rows: all };
    // A table without dates cannot be a calendar or a timeline, and each one opens on its own month.
    const dated = layout === 'calendar' || layout === 'timeline', shown = dated && !calendar ? 'table' : layout, monthKey = `${current.id}:${calendar?.startColumnId}`;
    if (calendar && monthOf !== monthKey) { monthOf = monthKey; month = calendar.month; from = `${calendar.month}-01`; scale = 'months'; }
    const groupCol = boardColumn || (cols.find(c => c.kind === 'select')?.id ?? cols[0].id);
    onTable?.(all.length ? { ...table, rows, hasDates: Boolean(calendar) } : null);
    if (!rows.some(row => row.id === selectedId)) selectedId = rows[0]?.id ?? null;
    const relation = createRecordRelation({ sources, targets, links });
    const tools = { label: current.name || 'Relational table', layout: shown, layouts: ['table', 'multiDimensional', 'kanban', ...(calendar ? ['calendar', 'timeline'] : [])], status: `${rows.length === all.length ? all.length : `${rows.length} of ${all.length}`} record(s) · ${cols.length} fields`, actions: [], onLayoutChange(v) { layout = v; render(); } };
    if (toolbar) toolbar.update(tools); else toolbar = mountRecordViewToolbar(controls, tools);
    if (!rows.length) { viewInst?.destroy(); viewInst = undefined; return; }
    const timeZone = Intl.DateTimeFormat().resolvedOptions().timeZone;
    const spec = { columns: cols, rows, layout: shown, selectedRowId: selectedId, ariaLabel: current.name || 'Relational table',
      onActivateRow(id) { selectedId = id; onSelectRow?.(id); render(); },
      ...(shown === 'kanban' ? { groupByColumnId: groupCol } : {}),
      ...(shown === 'calendar' ? { calendar: { ...calendar, month, timeZone }, onCalendarChange(next) { month = next.month; render(); } } : {}),
      // The timeline takes the calendar's date columns. A chosen board column also groups it.
      ...(shown === 'timeline' ? { timeline: { startColumnId: calendar.startColumnId, endColumnId: calendar.endColumnId, groupColumnId: boardColumn || null, from, scale, timeZone },
        onTimelineChange(next) { from = next.from; scale = next.scale; render(); } } : {}),
      ...(shown === 'multiDimensional' ? { orientation, onOrientationChange(v) { orientation = v; render(); } } : {}) };
    if (viewInst) viewInst.update(spec); else viewInst = mountDataView(content, spec);
    if (selectedId && sources.has(selectedId)) {
      const linked = relation.from(selectedId).map(e => e.target);
      if (linked.length) {
        const p = document.createElement('p');
        p.textContent = `Foreign-key links from ${selectedId}: ${linked.join(', ')}`;
        references.append(p);
      }
    }
  }
  return {
    setLayout(next) { layout = next; render(); },
    refresh: render,
    update(tableDef, tablesById = {}) { current = tableDef; allTables = tablesById; selectedId = null; render(); },
  };
}
