import { CONTRACT, LIMITS, STARTER_GRID, SheetsError, addressOf, byteLength, fitsGrid, requireValue, validateWorkbook } from './schema.mjs';
import { OFFICE_CONTRACT, OFFICE_LIMITS, evaluateOfficeWorkbook, parseA1Range, parseA1Ref, parseOfficeCell, renameSheetInFormula } from './formula-engine.mjs';
import { mapLiveBindings, moveRange, structuralEdit } from './structural-edit.mjs';
export { OFFICE_CONTRACT, OFFICE_LIMITS, parseA1Range, parseA1Ref, parseOfficeCell };

const CURRENCY_SYMBOLS = Object.freeze({ USD: '$', EUR: '€', GBP: '£', JPY: '¥', SGD: 'S$', AUD: 'A$', CAD: 'C$', HKD: 'HK$' });
const EXCEL_EPOCH = Date.UTC(1899, 11, 30), clone = v => structuredClone(v);

function normalizeSheet(raw = {}, index = 0) {
  const sheetId = String(raw.sheetId || `sheet_${index + 1}`), defName = `Sheet${index + 1}`;
  const sheet = {
    sheetId, name: String(raw.name || defName).trim() || defName,
    rows: Math.min(OFFICE_LIMITS.rows, Math.max(1, Math.trunc(raw.rows || STARTER_GRID.rows))),
    columns: Math.min(OFFICE_LIMITS.columns, Math.max(1, Math.trunc(raw.columns || STARTER_GRID.columns))),
    tabColor: raw.tabColor ?? null, hidden: Boolean(raw.hidden),
    freezeRows: Math.max(0, Math.trunc(raw.freezeRows || 0)), freezeColumns: Math.max(0, Math.trunc(raw.freezeColumns || 0)),
    cells: {}, styles: clone(raw.styles || {}), merges: clone(raw.merges || []),
    filter: raw.filter ? clone(raw.filter) : null, sorts: clone(raw.sorts || []),
    validations: clone(raw.validations || {}), conditionalRules: clone(raw.conditionalRules || []),
    hyperlinks: clone(raw.hyperlinks || {}), notes: clone(raw.notes || {}), sparklines: clone(raw.sparklines || {}),
    columnWidths: clone(raw.columnWidths || {}), charts: clone(raw.charts || []),
  };
  for (const [addr, cellRaw] of Object.entries(raw.cells || {})) {
    const parsed = parseOfficeCell(cellRaw), coord = parseA1Ref(addr, OFFICE_LIMITS);
    if (parsed && coord) { sheet.cells[coord.address] = parsed; sheet.rows = Math.max(sheet.rows, coord.row + 1); sheet.columns = Math.max(sheet.columns, coord.column + 1); }
  }
  return sheet;
}

function validateTableRows(table) {
  requireValue(!Array.isArray(table?.rows) || table.rows.length <= OFFICE_LIMITS.tableRows, 'LIMIT', `Table row limit exceeded (${OFFICE_LIMITS.tableRows})`);
}

export function createOfficeWorkbook(options = {}) {
  const sheets = {}, sheetOrder = [], tables = clone(options.tables || {});
  Object.values(tables).forEach(validateTableRows);
  const rawList = options.sheets ? (Array.isArray(options.sheets) ? options.sheets : Object.entries(options.sheets).map(([id, s]) => ({ sheetId: id, ...s }))) : [];
  rawList.forEach((s, i) => { const ns = normalizeSheet(s, i); sheets[ns.sheetId] = ns; sheetOrder.push(ns.sheetId); });
  if (!sheetOrder.length) {
    const first = normalizeSheet({ sheetId: options.sheetId || 'sheet_1', name: options.sheetName || 'Sheet1', rows: options.rows, columns: options.columns, cells: options.cells }, 0);
    sheets[first.sheetId] = first; sheetOrder.push(first.sheetId);
  }
  const activeSheetId = sheets[options.activeSheetId] ? options.activeSheetId : sheetOrder.find(id => !sheets[id].hidden) || sheetOrder[0];
  return {
    contract: OFFICE_CONTRACT, workbookId: String(options.workbookId || 'workbook_1'),
    name: String(options.name || 'Office Workbook').trim() || 'Office Workbook',
    revision: Math.max(1, Math.trunc(options.revision || 1)), activeSheetId, sheetOrder, sheets,
    namedRanges: clone(options.namedRanges || {}), tables,
    documents: clone(options.documents || {}), presentations: clone(options.presentations || {}),
    comments: clone(options.comments || []), undoStack: [], redoStack: [],
  };
}

export function upgradeV1ToOffice(v1Book) {
  if (v1Book?.contract === OFFICE_CONTRACT) return clone(v1Book);
  const v = validateWorkbook(v1Book);
  return createOfficeWorkbook({ workbookId: v.workbookId, name: v.name, revision: v.revision, activeSheetId: v.sheetId, sheets: [{ sheetId: v.sheetId, name: v.name, rows: v.rows, columns: v.columns, cells: v.cells }] });
}

export function projectActiveSheetToV1(officeBook) {
  requireValue(officeBook?.contract === OFFICE_CONTRACT, 'VERSION', 'Expected office workbook v2');
  const active = officeBook.sheets[officeBook.activeSheetId] || officeBook.sheets[officeBook.sheetOrder[0]];
  const evalSheet = evaluateOfficeWorkbook(officeBook).sheets[active.sheetId] || {};
  let maxR = Math.min(STARTER_GRID.rows, active.rows), maxC = Math.min(STARTER_GRID.columns, active.columns), formulas = 0;
  const cells = {};
  for (const addr of Object.keys(active.cells).sort()) {
    if (Object.keys(cells).length >= LIMITS.populatedCells) break;
    const coord = parseA1Ref(addr, LIMITS);
    if (!coord || (coord.row + 1) * (coord.column + 1) > LIMITS.gridCells) continue;
    let cell = active.cells[addr];
    if (cell.type === 'formula' && (formulas >= LIMITS.formulas || byteLength(cell.value) > LIMITS.formulaBytes)) {
      const ev = evalSheet[addr];
      cell = typeof ev?.value === 'number' ? { type: 'number', value: ev.value } : typeof ev?.value === 'boolean' ? { type: 'boolean', value: ev.value } : { type: 'text', value: String(ev?.display ?? '').slice(0, 200) };
    } else if (cell.type === 'formula') formulas++;
    else if (cell.type === 'text' && byteLength(cell.value) > LIMITS.textBytes) cell = { type: 'text', value: cell.value.slice(0, 256) };
    cells[addr] = { type: cell.type, value: cell.value };
    maxR = Math.max(maxR, coord.row + 1); maxC = Math.max(maxC, coord.column + 1);
  }
  while (!fitsGrid(maxR, maxC) && maxR > 1) maxR = Math.floor(LIMITS.gridCells / maxC);
  const safeId = s => /^[A-Za-z0-9][A-Za-z0-9:_-]{0,127}$/.test(s) ? s : 'workbook_1';
  return validateWorkbook({ contract: CONTRACT, schemaVersion: 1, workbookId: safeId(officeBook.workbookId), sheetId: safeId(active.sheetId), name: (officeBook.name || 'Workbook').slice(0, 60), revision: Math.max(1, officeBook.revision), rows: maxR, columns: maxC, cells, operations: [] });
}

export const COLUMN_WIDTH = Object.freeze({ min: 48, max: 640 });
export const CHART_KINDS = Object.freeze(['column', 'line', 'area']), CHART_TONES = Object.freeze(['blue', 'green', 'amber', 'rose', 'slate']);
/** Read a chart's labels and numbers from its range. A first column with text supplies labels, and a first row with text names each series. */
export function chartSeries(book, sheetId, chart, evaluated = evaluateOfficeWorkbook(book)) {
  const sheet = book.sheets[sheetId], r = parseA1Range(chart.range, sheet), results = evaluated.sheets[sheetId] || {};
  if (!r) return { names: [], points: [] };
  const at = (row, column) => results[addressOf(row, column)], text = cell => cell && !cell.error && typeof cell.value === 'string' && cell.value.trim() !== '';
  const lines = Array.from({ length: r.endRow - r.startRow + 1 }, (_, i) => r.startRow + i), fields = Array.from({ length: r.endCol - r.startCol + 1 }, (_, i) => r.startCol + i);
  const header = lines.length > 1 && fields.slice(-1).every(c => text(at(r.startRow, c))), body = header ? lines.slice(1) : lines;
  const labelled = fields.length > 1 && body.some(row => text(at(row, r.startCol))), values = labelled ? fields.slice(1) : fields;
  const names = values.map(c => header && text(at(r.startRow, c)) ? at(r.startRow, c).value : `Column ${addressOf(0, c).slice(0, -1)}`);
  const column = values[Math.min(chart.series || 0, values.length - 1)], seen = new Set(), numfmt = row => sheet.styles[addressOf(row, column)]?.numfmt || 'general';
  const points = body.flatMap(row => {
    const value = at(row, column)?.value; if (typeof value !== 'number' || !Number.isFinite(value)) return [];
    const base = (labelled && at(row, r.startCol)?.value != null ? formatCellValue(at(row, r.startCol).value, sheet.styles[addressOf(row, r.startCol)]?.numfmt).trim() : '') || addressOf(row, column), short = base.slice(0, 200);
    let label = short; for (let count = 2; seen.has(label); count++) label = `${short} (${count})`;
    seen.add(label);
    return [{ label, tickLabel: short, value, ...(numfmt(row) === 'general' ? {} : { detail: formatCellValue(value, numfmt(row)) }) }];
  });
  return { names, points };
}

const stripHistory = book => { const { undoStack: _u, redoStack: _r, ...rest } = book; return clone(rest); };

export function applyOfficeCommand(officeBook, command) {
  requireValue(officeBook?.contract === OFFICE_CONTRACT, 'VERSION', 'Expected office workbook v2');
  const type = command?.type || command?.command || command?.operation;
  requireValue(typeof type === 'string' && type.length > 0, 'INVALID', 'Command type required');
  const p = command?.payload ? { ...command, ...command.payload } : command;
  const before = stripHistory(officeBook), next = stripHistory(officeBook);
  next.revision = officeBook.revision + 1;
  const getSheet = (id = p.sheetId) => { const s = next.sheets[id || next.activeSheetId] || Object.values(next.sheets).find(x => x.name === id); requireValue(s, 'REFERENCE', 'Worksheet not found'); return s; };
  const rangeAddrs = (s, rt) => { const r = parseA1Range(rt || p.address || 'A1', s, true); requireValue(r, 'REFERENCE', 'Invalid range'); return r; };

  switch (type) {
    case 'setWorkbookName': requireValue(typeof p.name === 'string' && p.name.trim(), 'INVALID', 'Name required'); next.name = p.name.trim(); break;
    case 'setActiveSheet': next.activeSheetId = getSheet(p.sheetId).sheetId; break;
    case 'setCells': {
      // An item may also carry a style, so a paste stays one undo step. A null style clears it.
      const s = getSheet(), list = Array.isArray(p.changes) ? p.changes : Object.entries(p.cells || {}).map(([address, cell]) => ({ address, cell }));
      for (const item of list) {
        const ref = parseA1Ref(item.address, OFFICE_LIMITS); requireValue(ref, 'REFERENCE', 'Invalid address');
        const parsed = parseOfficeCell('cell' in item ? item.cell : item.value);
        if (!parsed) delete s.cells[ref.address]; else { s.cells[ref.address] = parsed; s.rows = Math.max(s.rows, ref.row + 1); s.columns = Math.max(s.columns, ref.column + 1); }
        if (item.style && Object.keys(item.style).length) s.styles[ref.address] = clone(item.style); else if ('style' in item) delete s.styles[ref.address];
      }
      break;
    }
    case 'clearRange': { const s = getSheet(), r = rangeAddrs(s, p.range); for (const a of r.addresses) { delete s.cells[a]; delete s.styles[a]; delete s.notes[a]; delete s.hyperlinks[a]; delete s.sparklines[a]; } break; }
    case 'setStyle': {
      const s = getSheet(), r = rangeAddrs(s, p.range);
      for (const a of r.addresses) {
        const merged = { ...(s.styles[a] || {}), ...(p.style || {}) };
        for (const [k, v] of Object.entries(merged)) if (v === null || v === undefined || v === false) delete merged[k];
        if (Object.keys(merged).length) s.styles[a] = merged; else delete s.styles[a];
      }
      break;
    }
    case 'setNumberFormat': {
      const s = getSheet(), r = rangeAddrs(s, p.range), fmt = p.numfmt ?? p.format ?? 'general';
      for (const a of r.addresses) {
        if (!fmt || fmt === 'general') { if (s.styles[a]) { delete s.styles[a].numfmt; if (!Object.keys(s.styles[a]).length) delete s.styles[a]; } }
        else s.styles[a] = { ...(s.styles[a] || {}), numfmt: fmt };
      }
      break;
    }
    case 'mergeRange': {
      const s = getSheet(), r = rangeAddrs(s, p.range || `${p.start}:${p.end}`); if (r.start === r.end) break;
      s.merges = s.merges.filter(m => { const mr = parseA1Range(`${m.start}:${m.end}`, s); return !mr || mr.endRow < r.startRow || mr.startRow > r.endRow || mr.endCol < r.startCol || mr.startCol > r.endCol; });
      s.merges.push({ start: r.start, end: r.end }); break;
    }
    case 'unmergeRange': {
      const s = getSheet(), r = rangeAddrs(s, p.range || (p.start ? `${p.start}:${p.end}` : p.address));
      s.merges = s.merges.filter(m => { const mr = parseA1Range(`${m.start}:${m.end}`, s); return mr && (mr.endRow < r.startRow || mr.startRow > r.endRow || mr.endCol < r.startCol || mr.startCol > r.endCol); });
      break;
    }
    case 'setFreeze': { const s = getSheet(); s.freezeRows = Math.max(0, Math.trunc(p.freezeRows ?? p.rows ?? 0)); s.freezeColumns = Math.max(0, Math.trunc(p.freezeColumns ?? p.columns ?? 0)); break; }
    case 'insertRows': structuralEdit(next, getSheet(), 'row', p.index ?? p.row ?? 0, Math.max(1, Math.trunc(p.count ?? 1))); break;
    case 'deleteRows': structuralEdit(next, getSheet(), 'row', p.index ?? p.row ?? 0, -Math.max(1, Math.trunc(p.count ?? 1))); break;
    case 'insertColumns': structuralEdit(next, getSheet(), 'col', p.index ?? p.column ?? 0, Math.max(1, Math.trunc(p.count ?? 1))); break;
    case 'deleteColumns': structuralEdit(next, getSheet(), 'col', p.index ?? p.column ?? 0, -Math.max(1, Math.trunc(p.count ?? 1))); break;
    case 'moveRange': moveRange(next, getSheet(), p.range, p.to); break;
    case 'setColumnWidth': {
      const s = getSheet(), r = typeof p.column === 'number' ? { startCol: p.column, endCol: p.column } : rangeAddrs(s, p.range), width = Math.round(Number(p.width));
      requireValue(p.width == null || (width >= COLUMN_WIDTH.min && width <= COLUMN_WIDTH.max), 'INVALID', `Column width must be ${COLUMN_WIDTH.min} to ${COLUMN_WIDTH.max} pixels`);
      for (let c = r.startCol; c <= r.endCol; c++) if (p.width == null) delete s.columnWidths[c]; else s.columnWidths[c] = width;
      break;
    }
    case 'upsertChart': {
      const s = getSheet(), { id, kind = 'column', tone = 'blue', title = '', series = 0 } = p.chart || p, r = rangeAddrs(s, (p.chart || p).range);
      requireValue(CHART_KINDS.includes(kind) && CHART_TONES.includes(tone), 'INVALID', 'Unknown chart type or color');
      const chart = { id: String(id || `chart_${next.revision}`), kind, tone, title: String(title).slice(0, 120), range: `${r.start}:${r.end}`, series: Math.max(0, Math.trunc(series)) };
      requireValue(chartSeries(next, s.sheetId, chart).points.length, 'INVALID', 'Select at least one number to chart');
      const at = s.charts.findIndex(item => item.id === chart.id); if (at < 0) s.charts.push(chart); else s.charts[at] = chart; break;
    }
    case 'deleteChart': { const s = getSheet(); s.charts = s.charts.filter(item => item.id !== (p.chartId ?? p.id)); break; }
    case 'addSheet': {
      requireValue(next.sheetOrder.length < OFFICE_LIMITS.sheets, 'LIMIT', 'Worksheet limit reached');
      let idx = next.sheetOrder.length + 1, id = p.sheetId || `sheet_${idx}`; while (next.sheets[id]) id = `sheet_${++idx}`;
      let base = String(p.name || `Sheet${idx}`).trim() || `Sheet${idx}`, name = base, n = 2;
      while (Object.values(next.sheets).some(s => s.name.toLowerCase() === name.toLowerCase())) name = `${base} (${n++})`;
      next.sheets[id] = normalizeSheet({ ...p, sheetId: id, name }, next.sheetOrder.length); next.sheetOrder.push(id);
      if (p.activate !== false) next.activeSheetId = id; break;
    }
    case 'deleteSheet': {
      const s = getSheet(p.sheetId); requireValue(next.sheetOrder.length > 1, 'INVALID', 'Cannot delete only worksheet');
      delete next.sheets[s.sheetId]; next.sheetOrder = next.sheetOrder.filter(id => id !== s.sheetId);
      if (next.activeSheetId === s.sheetId) next.activeSheetId = next.sheetOrder.find(id => !next.sheets[id].hidden) || next.sheetOrder[0]; break;
    }
    case 'duplicateSheet': {
      const src = getSheet(p.sheetId); let idx = next.sheetOrder.length + 1, id = p.newSheetId || `sheet_${idx}`; while (next.sheets[id]) id = `sheet_${++idx}`;
      let base = String(p.name || `${src.name} Copy`).trim(), name = base, n = 2;
      while (Object.values(next.sheets).some(s => s.name.toLowerCase() === name.toLowerCase())) name = `${base} ${n++}`;
      const copy = clone(src); copy.sheetId = id; copy.name = name; copy.hidden = false; next.sheets[id] = copy;
      next.sheetOrder.splice(next.sheetOrder.indexOf(src.sheetId) + 1, 0, id); if (p.activate !== false) next.activeSheetId = id; break;
    }
    case 'renameSheet': {
      const s = getSheet(p.sheetId), nn = String(p.name || '').trim();
      requireValue(nn.length > 0 && nn.length <= 64, 'INVALID', 'Worksheet name required');
      requireValue(!Object.values(next.sheets).some(o => o.sheetId !== s.sheetId && o.name.toLowerCase() === nn.toLowerCase()), 'CONFLICT', 'Duplicate worksheet name');
      const old = s.name; s.name = nn;
      for (const sh of Object.values(next.sheets)) for (const [a, c] of Object.entries(sh.cells)) if (c.type === 'formula') sh.cells[a] = { type: 'formula', value: renameSheetInFormula(c.value, old, nn) };
      mapLiveBindings(next, (key, range) => key.toLowerCase() === old.toLowerCase() ? { sheet: nn, range } : null);
      break;
    }
    case 'reorderSheet': {
      const s = getSheet(p.sheetId), to = Math.max(0, Math.min(next.sheetOrder.length - 1, Math.trunc(p.toIndex ?? p.index ?? 0)));
      next.sheetOrder = next.sheetOrder.filter(id => id !== s.sheetId); next.sheetOrder.splice(to, 0, s.sheetId); break;
    }
    case 'setSheetHidden': {
      const s = getSheet(p.sheetId), h = Boolean(p.hidden);
      if (h && !next.sheetOrder.some(id => !next.sheets[id].hidden && id !== s.sheetId)) throw new SheetsError('INVALID', 'One worksheet must stay visible');
      s.hidden = h; if (h && next.activeSheetId === s.sheetId) next.activeSheetId = next.sheetOrder.find(id => !next.sheets[id].hidden); break;
    }
    case 'setNamedRange': {
      const name = String(p.name || '').trim(); requireValue(/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !parseA1Ref(name, OFFICE_LIMITS), 'INVALID_ID', 'Invalid defined name');
      const s = getSheet(p.sheetId || next.activeSheetId); rangeAddrs(s, p.range); next.namedRanges[name] = { sheetId: s.sheetId, range: p.range.toUpperCase() }; break;
    }
    case 'deleteNamedRange': delete next.namedRanges[p.name]; break;
    case 'setFilter': {
      const s = getSheet(), f = 'filter' in p ? p.filter : (p.range ? { range: p.range, predicates: p.predicates } : null);
      s.filter = f?.range ? { range: String(f.range).toUpperCase(), predicates: clone(f.predicates || {}) } : null; break;
    }
    case 'sortRange': {
      const s = getSheet(), evalSheet = evaluateOfficeWorkbook(next).sheets[s.sheetId] || {};
      let lastPop = s.freezeRows;
      for (const a of Object.keys(s.cells)) { const c = parseA1Ref(a, OFFICE_LIMITS); if (c) lastPop = Math.max(lastPop, c.row); }
      const r = p.range ? rangeAddrs(s, p.range) : { startRow: s.freezeRows, endRow: lastPop, startCol: 0, endCol: s.columns - 1 };
      const colIdx = typeof p.column === 'string' ? (parseA1Ref(`${p.column}1`, OFFICE_LIMITS)?.column ?? 0) : Math.trunc(p.column ?? 0);
      const dir = (p.direction === 'desc' || p.ascending === false) ? 'desc' : 'asc', rowIndices = [];
      for (let row = r.startRow + (p.hasHeader ? 1 : 0); row <= r.endRow; row++) rowIndices.push(row);
      const snap = rowIndices.map(row => {
        let blank = true; const cells = [], styles = [];
        for (let c = r.startCol; c <= r.endCol; c++) { const a = addressOf(row, c); if (s.cells[a]) blank = false; cells.push(s.cells[a] || null); styles.push(s.styles[a] || null); }
        const ka = addressOf(row, colIdx), kv = blank ? null : (evalSheet[ka]?.value ?? s.cells[ka]?.value ?? null);
        return { blank, kv, cells, styles };
      }).sort((a, b) => a.blank !== b.blank ? (a.blank ? 1 : -1) : a.kv === b.kv ? 0 : a.kv === null ? 1 : b.kv === null ? -1 : (dir === 'desc' ? -1 : 1) * (typeof a.kv === 'number' && typeof b.kv === 'number' ? a.kv - b.kv : String(a.kv).localeCompare(String(b.kv))));
      rowIndices.forEach((tr, i) => {
        for (let c = r.startCol; c <= r.endCol; c++) {
          const a = addressOf(tr, c), cell = snap[i].cells[c - r.startCol], st = snap[i].styles[c - r.startCol];
          if (cell) s.cells[a] = cell; else delete s.cells[a];
          if (st) s.styles[a] = st; else delete s.styles[a];
        }
      });
      s.sorts = [{ column: colIdx, direction: dir }]; break;
    }
    case 'setValidation': { const s = getSheet(), k = String(p.range || p.address || 'A1').toUpperCase(); if (!p.rule) delete s.validations[k]; else s.validations[k] = clone(p.rule); break; }
    case 'addConditionalRule': { const s = getSheet(), r = clone(p.rule || p); delete r.type; delete r.sheetId; r.id ||= `cond_${next.revision}_${s.conditionalRules.length + 1}`; s.conditionalRules.push(r); break; }
    case 'deleteConditionalRule': { const s = getSheet(), id = p.ruleId ?? p.id; s.conditionalRules = s.conditionalRules.filter(r => r.id !== id); break; }
    case 'setHyperlink': { const s = getSheet(), ref = parseA1Ref(p.address || 'A1', s); requireValue(ref, 'REFERENCE', 'Invalid address'); if (!p.url) delete s.hyperlinks[ref.address]; else s.hyperlinks[ref.address] = { url: String(p.url), label: String(p.label || p.url) }; break; }
    case 'setNote': { const s = getSheet(), ref = parseA1Ref(p.address || 'A1', s); requireValue(ref, 'REFERENCE', 'Invalid address'); const t = p.text ?? p.note ?? ''; if (!t) delete s.notes[ref.address]; else s.notes[ref.address] = String(t); break; }
    case 'addComment': {
      const s = next.sheets[p.sheetId || next.activeSheetId], targetId = p.targetId || `${s?.name || next.activeSheetId}!${(p.address || 'A1').toUpperCase()}`;
      next.comments.push({ id: p.id || `comment_${next.revision}_${next.comments.length + 1}`, targetId, targetKind: p.targetKind || 'cell', quote: p.quote || '', author: p.author || 'Analyst', text: String(p.text || ''), createdAt: p.createdAt || '1980-01-01T00:00:00Z', resolved: false, replies: [] });
      break;
    }
    case 'replyComment': { const c = next.comments.find(t => t.id === (p.commentId || p.threadId || p.id)); requireValue(c, 'INVALID', 'Thread not found'); c.replies.push({ id: p.replyId || `reply_${next.revision}_${c.replies.length + 1}`, author: p.author || 'Reviewer', text: String(p.text || ''), createdAt: p.createdAt || '1980-01-01T00:00:00Z' }); break; }
    case 'resolveComment': { const c = next.comments.find(t => t.id === (p.commentId || p.threadId || p.id)); requireValue(c, 'INVALID', 'Thread not found'); c.resolved = p.resolved !== undefined ? Boolean(p.resolved) : true; break; }
    case 'deleteComment': next.comments = next.comments.filter(t => t.id !== (p.commentId || p.threadId || p.id)); break;
    case 'setSparkline': { const s = getSheet(), ref = parseA1Ref(p.address || 'A1', s); requireValue(ref, 'REFERENCE', 'Invalid address'); if (!p.range) delete s.sparklines[ref.address]; else s.sparklines[ref.address] = { kind: ['line', 'bar', 'winloss'].includes(p.kind) ? p.kind : 'line', range: String(p.range).toUpperCase() }; break; }
    case 'findReplace': {
      const q = String(p.query ?? p.find ?? ''); if (!q) break;
      const esc = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), rx = new RegExp(p.wholeWord ? `\\b${esc}\\b` : esc, p.matchCase ? 'g' : 'gi'), repl = String(p.replacement ?? p.replace ?? '');
      for (const s of (p.sheetId ? [getSheet(p.sheetId)] : Object.values(next.sheets))) for (const [a, c] of Object.entries(s.cells)) {
        if ((c.type === 'text' || (p.inFormulas && c.type === 'formula')) && rx.test(c.value)) s.cells[a] = { ...c, value: c.value.replace(rx, repl) };
      }
      if (p.documentId && next.documents[p.documentId]) next.documents[p.documentId].markdown = String(next.documents[p.documentId].markdown || '').replace(rx, repl);
      break;
    }
    case 'upsertTable': { const t = clone(p.table || p); delete t.type; requireValue(t.id, 'INVALID_ID', 'Table id required'); validateTableRows(t); next.tables[t.id] = t; break; }
    case 'deleteTable': delete next.tables[p.tableId || p.id]; break;
    case 'upsertDocument': { const d = clone(p.document || p); delete d.type; requireValue(d.id, 'INVALID_ID', 'Document id required'); next.documents[d.id] = d; break; }
    case 'deleteDocument': delete next.documents[p.documentId || p.id]; break;
    case 'upsertPresentation': { const d = clone(p.presentation || p); delete d.type; requireValue(d.id, 'INVALID_ID', 'Presentation id required'); next.presentations[d.id] = d; break; }
    case 'deletePresentation': delete next.presentations[p.presentationId || p.id]; break;
    default: throw new SheetsError('INVALID', `Unsupported command: ${type}`);
  }
  next.undoStack = [...(officeBook.undoStack || []).slice(-(OFFICE_LIMITS.undoDepth - 1)), before];
  next.redoStack = [];
  return next;
}

export function undoOffice(b) {
  if (!b?.undoStack?.length) return b;
  return { ...clone(b.undoStack.at(-1)), revision: b.revision + 1, undoStack: b.undoStack.slice(0, -1), redoStack: [...(b.redoStack || []).slice(-(OFFICE_LIMITS.undoDepth - 1)), stripHistory(b)] };
}
export function redoOffice(b) {
  if (!b?.redoStack?.length) return b;
  return { ...clone(b.redoStack.at(-1)), revision: b.revision + 1, redoStack: b.redoStack.slice(0, -1), undoStack: [...(b.undoStack || []).slice(-(OFFICE_LIMITS.undoDepth - 1)), stripHistory(b)] };
}

export function formatCellValue(rawValue, numfmt = 'general', currency = 'USD') {
  if (rawValue === null || rawValue === undefined || rawValue === '') return '';
  if (typeof rawValue === 'boolean') return rawValue ? 'TRUE' : 'FALSE';
  const fmt = String(numfmt || 'general'), sym = CURRENCY_SYMBOLS[currency] || '$';
  if (fmt === 'date' || /yyyy/i.test(fmt)) {
    if (typeof rawValue === 'number' && Number.isFinite(rawValue)) { const d = new Date(Math.round(rawValue) * 86400000 + EXCEL_EPOCH); return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, '0')}-${String(d.getUTCDate()).padStart(2, '0')}`; }
    return String(rawValue);
  }
  if (typeof rawValue !== 'number' || !Number.isFinite(rawValue)) return String(rawValue);
  const grp = (n, dec) => { const [ip, fp] = Math.abs(n).toFixed(dec).split('.'); return `${ip.replace(/\B(?=(\d{3})+(?!\d))/g, ',')}${fp !== undefined ? '.' + fp : ''}`; };
  if (fmt === 'general') return Object.is(rawValue, -0) ? '0' : String(Number(rawValue.toPrecision(12)));
  if (fmt === 'currency') return `${rawValue < 0 ? '-' : ''}${sym}${grp(rawValue, Number.isInteger(rawValue) ? 0 : 2)}`;
  if (fmt === 'accounting') return rawValue === 0 ? `${sym} -` : rawValue < 0 ? `(${sym}${grp(rawValue, 2)})` : `${sym}${grp(rawValue, 2)}`;
  if (fmt === 'percent') return `${(rawValue * 100).toFixed(1)}%`;
  if (fmt === 'integer') return `${rawValue < 0 ? '-' : ''}${grp(rawValue, 0)}`;
  if (fmt === 'decimal2') return `${rawValue < 0 ? '-' : ''}${grp(rawValue, 2)}`;
  if (fmt.endsWith('%')) return `${(rawValue * 100).toFixed((fmt.split('.')[1] || '').replace(/[^0#]/g, '').length)}%`;
  const dec = (fmt.split('.')[1] || '').replace(/[^0#]/g, '').length;
  return `${rawValue < 0 ? '-' : ''}${fmt.includes('$') ? sym : ''}${fmt.includes(',') ? grp(rawValue, dec) : Math.abs(rawValue).toFixed(dec)}`;
}

function checkValidation(val, rule) {
  if (!rule) return null;
  const empty = val === null || val === undefined || val === '', kind = rule.kind || rule.type;
  if (kind === 'required') return empty ? { code: 'required', message: rule.message || 'Required' } : null;
  if (empty) return rule.allowBlank === false ? { code: 'required', message: 'Required' } : null;
  if (kind === 'oneOf' || kind === 'list') return (rule.values || rule.options || []).some(v => String(v).toLowerCase() === String(val).toLowerCase()) ? null : { code: 'oneOf', message: rule.message || 'Not in allowed list' };
  if (kind === 'numberRange' || kind === 'between') {
    if (typeof val !== 'number' || !Number.isFinite(val) || (rule.integerOnly && !Number.isInteger(val)) || (rule.min !== undefined && val < rule.min) || (rule.max !== undefined && val > rule.max)) return { code: 'numberRange', message: rule.message || 'Out of numeric range' };
  }
  if (kind === 'dateRange' && (!/^\d{4}-\d{2}-\d{2}$/.test(String(val)) || (rule.minDate && String(val) < rule.minDate) || (rule.maxDate && String(val) > rule.maxDate))) return { code: 'dateRange', message: 'Date out of range' };
  if (kind === 'textLength' && ((rule.minLength !== undefined && String(val).length < rule.minLength) || (rule.maxLength !== undefined && String(val).length > rule.maxLength))) return { code: 'textLength', message: 'Length out of range' };
  return null;
}

function matchFilterPredicate(val, pred) {
  if (!pred?.op) return true;
  const { op, value: rhs } = pred, empty = val === null || val === undefined || val === '';
  if (op === 'isEmpty' || op === 'notEmpty') return op === 'isEmpty' ? empty : !empty;
  if (op === 'contains' || op === 'notContains') { const hit = String(val ?? '').toLowerCase().includes(String(rhs ?? '').toLowerCase()); return op === 'contains' ? hit : !hit; }
  if (op === 'in') return Array.isArray(rhs) && rhs.some(x => String(x).toLowerCase() === String(val ?? '').toLowerCase());
  const nv = typeof val === 'number' ? val : Number(val), nr = Number(rhs);
  if (Number.isFinite(nv) && Number.isFinite(nr) && String(rhs).trim() !== '') return op === 'eq' ? nv === nr : op === 'neq' ? nv !== nr : op === 'gt' ? nv > nr : op === 'gte' ? nv >= nr : op === 'lt' ? nv < nr : nv <= nr;
  const sv = String(val ?? '').toLowerCase(), sr = String(rhs ?? '').toLowerCase();
  return op === 'eq' ? sv === sr : op === 'neq' ? sv !== sr : op === 'gt' ? sv > sr : op === 'gte' ? sv >= sr : op === 'lt' ? sv < sr : sv <= sr;
}

export function evaluateSheetView(officeBook, sheetId = officeBook?.activeSheetId, evalResult = null) {
  const sheet = officeBook.sheets[sheetId] || officeBook.sheets[officeBook.sheetOrder[0]];
  requireValue(sheet, 'REFERENCE', 'Worksheet not found');
  const evalSheet = (evalResult || evaluateOfficeWorkbook(officeBook)).sheets[sheet.sheetId] || {};
  const merges = [], mergedHidden = {}, condMap = new Map(), valRules = new Map(), commentCounts = new Map();
  for (const m of sheet.merges || []) {
    const r = parseA1Range(`${m.start}:${m.end}`, sheet); if (!r) continue;
    merges.push({ start: r.start, end: r.end, startRow: r.startRow, endRow: r.endRow, startCol: r.startCol, endCol: r.endCol, rowSpan: r.endRow - r.startRow + 1, colSpan: r.endCol - r.startCol + 1 });
    for (const a of r.addresses) if (a !== r.start) mergedHidden[a] = r.start;
  }
  for (const rule of sheet.conditionalRules || []) {
    const r = parseA1Range(rule.range || 'A1', sheet); if (!r) continue;
    const kind = rule.kind || rule.type || rule.operator, tone = rule.tone || 'accent', nums = r.addresses.map(a => evalSheet[a]?.value).filter(v => typeof v === 'number');
    if (kind === 'topN' && nums.length) {
      const cut = [...nums].sort((a, b) => b - a)[Math.min(nums.length - 1, Math.max(0, (rule.n || 3) - 1))];
      for (const a of r.addresses) if (typeof evalSheet[a]?.value === 'number' && evalSheet[a].value >= cut) condMap.set(a, { tone });
    } else if (kind === 'dataBar' && nums.length) {
      const min = Math.min(0, ...nums), span = (Math.max(...nums) - min) || 1;
      for (const a of r.addresses) if (typeof evalSheet[a]?.value === 'number') condMap.set(a, { ...(condMap.get(a) || {}), tone, barRatio: Math.max(0, Math.min(1, (evalSheet[a].value - min) / span)) });
    } else {
      for (const a of r.addresses) {
        const v = evalSheet[a]?.value; if (v === null || v === undefined) continue;
        const hit = kind === 'greaterThan' ? typeof v === 'number' && v > +rule.value : kind === 'lessThan' ? typeof v === 'number' && v < +rule.value : kind === 'between' ? typeof v === 'number' && v >= +rule.min && v <= +rule.max : kind === 'equals' ? String(v).toLowerCase() === String(rule.value).toLowerCase() : kind === 'containsText' ? String(v).toLowerCase().includes(String(rule.value || '').toLowerCase()) : false;
        if (hit) condMap.set(a, { ...(condMap.get(a) || {}), tone });
      }
    }
  }
  for (const [rk, rule] of Object.entries(sheet.validations || {})) { const r = parseA1Range(rk, sheet); if (r) for (const a of r.addresses) valRules.set(a, rule); }
  for (const c of officeBook.comments || []) if (!c.resolved && (c.targetId?.startsWith(`${sheet.sheetId}!`) || c.targetId?.startsWith(`${sheet.name}!`))) {
    const a = c.targetId.slice(c.targetId.indexOf('!') + 1); commentCounts.set(a, (commentCounts.get(a) || 0) + 1 + (c.replies?.length || 0));
  }
  const visibleRows = [], hiddenRows = [], fr = sheet.filter?.range ? parseA1Range(sheet.filter.range, sheet) : null;
  for (let row = 0; row < sheet.rows; row++) {
    if (!fr || row <= fr.startRow || row > fr.endRow) { visibleRows.push(row); continue; }
    const ok = Object.entries(sheet.filter.predicates || {}).every(([ck, pred]) => {
      const col = /^\d+$/.test(ck) ? +ck : (parseA1Ref(`${ck}1`, OFFICE_LIMITS)?.column ?? 0), addr = addressOf(row, col);
      return matchFilterPredicate(evalSheet[addr]?.value ?? sheet.cells[addr]?.value ?? null, pred);
    });
    if (ok) visibleRows.push(row); else hiddenRows.push(row);
  }
  const addrs = new Set([...Object.keys(sheet.cells), ...Object.keys(sheet.styles), ...Object.keys(sheet.hyperlinks), ...Object.keys(sheet.notes), ...Object.keys(sheet.sparklines), ...condMap.keys(), ...valRules.keys(), ...commentCounts.keys()]);
  const cellsOut = {};
  for (const addr of addrs) {
    const raw = sheet.cells[addr] || null, ev = evalSheet[addr] || { value: null, display: '', links: [] }, style = sheet.styles[addr] || {}, cond = condMap.get(addr) || null;
    const spSpec = sheet.sparklines[addr], spRange = spSpec ? parseA1Range(spSpec.range, sheet) : null, spVals = spRange ? spRange.addresses.map(a => evalSheet[a]?.value).filter(v => typeof v === 'number') : [];
    cellsOut[addr] = {
      address: addr, raw, value: ev.value, display: ev.error ? ev.display : formatCellValue(ev.value, style.numfmt || 'general'),
      error: ev.error || null, links: ev.links || [], style, tone: cond?.tone || null, ...(cond?.barRatio !== undefined ? { barRatio: cond.barRatio } : {}),
      validationError: valRules.has(addr) ? checkValidation(ev.value, valRules.get(addr)) : null, hyperlink: sheet.hyperlinks[addr] || null,
      note: sheet.notes[addr] || null, commentsCount: commentCounts.get(addr) || 0,
      sparkline: spSpec ? { kind: spSpec.kind, range: spSpec.range, values: spVals, min: spVals.length ? Math.min(...spVals) : 0, max: spVals.length ? Math.max(...spVals) : 0 } : null,
    };
  }
  return { sheetId: sheet.sheetId, name: sheet.name, rows: sheet.rows, columns: sheet.columns, freezeRows: sheet.freezeRows, freezeColumns: sheet.freezeColumns, visibleRows, hiddenRows, merges, mergedHidden, cells: cellsOut };
}

export function bindLiveTokens(text, officeBook, evalResult = null) {
  if (typeof text !== 'string' || !officeBook) return String(text ?? '');
  const evaluated = evalResult || evaluateOfficeWorkbook(officeBook);
  const resolveToken = raw => {
    const tok = raw.trim(), named = Object.entries(officeBook.namedRanges || {}).find(([k]) => k.toLowerCase() === tok.toLowerCase())?.[1];
    let sheet = officeBook.sheets[officeBook.activeSheetId], addr = tok;
    if (named) { sheet = officeBook.sheets[named.sheetId] || sheet; addr = named.range.split(':')[0]; }
    else if (tok.includes('!')) {
      const bang = tok.lastIndexOf('!'), sn = tok.slice(0, bang).replace(/^'|'$/g, '').replaceAll("''", "'");
      sheet = officeBook.sheets[sn] || Object.values(officeBook.sheets).find(s => s.name.toLowerCase() === sn.toLowerCase());
      addr = tok.slice(bang + 1);
    }
    const ref = sheet ? parseA1Ref(addr, sheet) : null;
    if (!sheet || !ref) return `{{${raw}}}`;
    const ev = evaluated.sheets[sheet.sheetId]?.[ref.address];
    return (!ev || ev.value === null || ev.value === undefined) ? '' : ev.error ? ev.display : formatCellValue(ev.value, sheet.styles?.[ref.address]?.numfmt || 'general');
  };
  let fence = false;
  return text.split('\n').map(line => {
    if (/^\s*(?:```|~~~)/.test(line)) { fence = !fence; return line; }
    return fence ? line : line.replace(/(`[^`]*`)|\{\{([^{}\n]+)\}\}/g, (m, code, tok) => code ? code : resolveToken(tok));
  }).join('\n');
}

export function lintPresentationDeck(deck, officeBook = null, evalResult = null) {
  const stageWidth = deck?.stageWidth || 960, stageHeight = deck?.stageHeight || 540;
  const evaluated = officeBook ? (evalResult || evaluateOfficeWorkbook(officeBook)) : null;
  const bind = s => officeBook ? bindLiveTokens(String(s ?? ''), officeBook, evaluated) : String(s ?? '');
  let rawSlides = Array.isArray(deck?.slides) && deck.slides.length ? deck.slides : null;
  if (!rawSlides) {
    rawSlides = bind(deck?.markdown || '').split(/\n^\s*-{3,}\s*$\n?/m).map(s => s.trim()).filter(Boolean).map((chunk, i) => {
      const lines = chunk.split('\n').map(l => l.trim()).filter(Boolean), hm = /^#{1,3}\s+(.+)$/.exec(lines[0] || '');
      return { id: `slide_${i + 1}`, title: hm ? hm[1] : (lines[0] || ''), body: lines.slice(1).join('\n'), layout: i === 0 ? 'title' : 'content' };
    });
  }
  const findings = [], slides = rawSlides.map((s, slideIndex) => {
    const slideId = s.id || `slide_${slideIndex + 1}`, title = bind(s.title || ''), sub = s.subtitle ? bind(s.subtitle) : '';
    const metricLine = Array.isArray(s.metrics) && s.metrics.length ? s.metrics.map(m => `${m.label}: ${bind(m.value)}`).join(' · ') : '';
    const bodyText = [sub, metricLine, bind(s.body ?? s.markdown ?? '')].filter(Boolean).join('\n');
    const elements = s.elements ? s.elements.map((el, j) => ({
      id: el.id || `${slideId}_el_${j + 1}`, kind: el.kind || 'body', x: +(el.x ?? 56), y: +(el.y ?? 132),
      width: +(el.width ?? 848), height: +(el.height ?? 320), fontSize: +(el.fontSize ?? 18), text: bind(el.text ?? ''),
    })) : [
      ...(title ? [{ id: `${slideId}_title`, kind: 'heading', x: 48, y: 40, width: 864, height: 64, fontSize: 28, text: title }] : []),
      ...(bodyText ? [{ id: `${slideId}_body`, kind: 'body', x: 48, y: 120, width: 864, height: 360, fontSize: 18, text: bodyText }] : []),
    ];
    if (!title.trim() && !elements.some(el => String(el.text || '').trim())) findings.push({ slideIndex, slideId, code: 'empty_slide', message: `Slide ${slideIndex + 1} has no visible content.` });
    for (let i = 0; i < elements.length; i++) {
      const a = elements[i], lines = String(a.text || '').split('\n').filter(Boolean);
      if (a.x < 0 || a.y < 0 || a.width <= 0 || a.height <= 0 || a.x + a.width > stageWidth || a.y + a.height > stageHeight) findings.push({ slideIndex, slideId, elementId: a.id, code: 'off_stage', message: `Element ${a.id} extends outside stage.` });
      if (a.kind === 'body' && lines.filter(l => /^\s*(?:[-*•]|\d+[.)])\s+/.test(l)).length > 7) findings.push({ slideIndex, slideId, elementId: a.id, code: 'dense_bullets', message: `Element ${a.id} exceeds 7 bullets.` });
      const cpl = Math.max(8, Math.floor(a.width / Math.max(6, a.fontSize * 0.56))), wrapped = lines.reduce((sum, l) => sum + Math.max(1, Math.ceil(l.length / cpl)), 0);
      if (wrapped * (a.fontSize * 1.35) > a.height) findings.push({ slideIndex, slideId, elementId: a.id, code: 'text_overflow', message: `Text in ${a.id} overflows box.` });
      for (let j = i + 1; j < elements.length; j++) {
        const b = elements[j];
        if (Math.min(a.x + a.width, b.x + b.width) - Math.max(a.x, b.x) > 1 && Math.min(a.y + a.height, b.y + b.height) - Math.max(a.y, b.y) > 1) findings.push({ slideIndex, slideId, elementId: a.id, code: 'element_overlap', message: `Elements ${a.id} and ${b.id} overlap.` });
      }
    }
    return { index: slideIndex, id: slideId, layout: s.layout || 'content', title, elements, speakerNotes: bind(s.speakerNotes || s.notes || '') };
  });
  return { ok: findings.length === 0, stageWidth, stageHeight, slides, findings };
}

export function createRichSampleOfficeWorkbook() {
  const cur = { numfmt: 'currency' }, boldCur = { numfmt: 'currency', bold: true }, b = { bold: true };
  return createOfficeWorkbook({
    workbookId: 'office_suite_demo', name: 'Enterprise Operating Plan FY26', activeSheetId: 'overview',
    sheets: [
      {
        sheetId: 'overview', name: 'Overview', rows: 14, columns: 7, freezeRows: 1, freezeColumns: 1, merges: [{ start: 'A1', end: 'E1' }],
        cells: {
          A1: 'FY26 Executive Operating Summary', A2: 'Metric', B2: 'FY26 Total', C2: 'Target', D2: 'Variance', E2: 'Trend',
          A3: 'Annual Revenue', B3: "='Revenue & Items'!F6", C3: 920000, D3: '=B3-C3',
          A4: 'Closed Orders', B4: "=SUMIF('Relational Orders'!F2:F6, \"Closed\", 'Relational Orders'!E2:E6)", C4: 350000, D4: '=B4-C4',
          A5: 'Net Margin %', B5: '=ROUND((B3-540000)/B3, 3)', C5: 0.38, D5: '=B5-C5',
          A6: '2-Yr NPV', B6: '=ROUND(NPV(0.08, B3*0.35, B3*0.42), 0)', C6: 580000, D6: '=B6-C6',
          A7: 'Core Cloud Lookup', B7: "=XLOOKUP(\"Core Cloud\", 'Revenue & Items'!A2:A4, 'Revenue & Items'!F2:F4, 0)", C7: 480000, D7: '=B7-C7',
          A8: 'Report Status', B8: 'Approved', C8: '=IF(D3>=0, "On Track", "Review")',
        },
        styles: { A1: b, A2: b, B2: b, C2: b, D2: b, E2: b, B3: boldCur, C3: cur, D3: cur, B4: cur, C4: cur, D4: cur, B5: { numfmt: 'percent', bold: true }, C5: { numfmt: 'percent' }, D5: { numfmt: 'percent' }, B6: cur, C6: cur, D6: cur, B7: cur, C7: cur, D7: cur },
        sparklines: { E3: { kind: 'line', range: 'B3:D3' }, E4: { kind: 'bar', range: 'B4:D4' } },
        validations: { B8: { kind: 'oneOf', values: ['Draft', 'In Review', 'Approved'] } },
        conditionalRules: [{ id: 'var_pos', kind: 'greaterThan', range: 'D3:D7', value: 0, tone: 'positive' }, { id: 'var_neg', kind: 'lessThan', range: 'D3:D7', value: 0, tone: 'critical' }],
        notes: { B3: 'Live cross-sheet sum from Revenue & Items!F6.' },
      },
      {
        sheetId: 'revenue', name: 'Revenue & Items', rows: 12, columns: 8, freezeRows: 1, freezeColumns: 1,
        cells: {
          A1: 'Product Line', B1: 'Q1', C1: 'Q2', D1: 'Q3', E1: 'Q4', F1: 'FY26 Total', G1: 'Trend',
          A2: 'Core Cloud', B2: 110000, C2: 120000, D2: 132000, E2: 148000, F2: '=SUM(B2:E2)',
          A3: 'Data Fabric', B3: 68000, C3: 74000, D3: 82000, E3: 91000, F3: '=SUM(B3:E3)',
          A4: 'Edge Security', B4: 34000, C4: 38000, D4: 41000, E4: 47000, F4: '=SUM(B4:E4)',
          A5: 'Core YTD', B5: '=YTD($B$2:$E$2, 1)', C5: '=YTD($B$2:$E$2, 2)', D5: '=YTD($B$2:$E$2, 3)', E5: '=YTD($B$2:$E$2, 4)', F5: '=AVERAGE(B2:E2)',
          A6: 'Total Revenue', B6: '=SUM(B2:B4)', C6: '=SUM(C2:C4)', D6: '=SUM(D2:D4)', E6: '=SUM(E2:E4)', F6: '=SUM(F2:F4)',
        },
        styles: { A1: b, B1: b, C1: b, D1: b, E1: b, F1: b, F2: cur, F3: cur, F4: cur, F6: boldCur },
        sparklines: { G2: { kind: 'line', range: 'B2:E2' }, G3: { kind: 'bar', range: 'B3:E3' }, G6: { kind: 'line', range: 'B6:E6' } },
        conditionalRules: [{ id: 'rev_bars', kind: 'dataBar', range: 'F2:F4', tone: 'accent' }],
      },
      {
        sheetId: 'orders', name: 'Relational Orders', rows: 12, columns: 7, freezeRows: 1, freezeColumns: 0,
        cells: {
          A1: 'Order ID', B1: 'Account', C1: 'Region', D1: 'Product', E1: 'Amount', F1: 'Stage',
          A2: 'ORD-101', B2: 'Apex Global', C2: 'Americas', D2: 'Core Cloud', E2: 145000, F2: 'Closed',
          A3: 'ORD-102', B3: 'Meridian Bio', C3: 'EMEA', D3: 'Data Fabric', E3: 92000, F3: 'Closed',
          A4: 'ORD-103', B4: 'Solstice Fin', C4: 'APAC', D4: 'Core Cloud', E4: 138000, F4: 'Closed',
          A5: 'ORD-104', B5: 'Vanguard Ops', C5: 'Americas', D5: 'Edge Security', E5: 64000, F5: 'Pipeline',
          A6: 'ORD-105', B6: 'Horizon Labs', C6: 'EMEA', D6: 'Data Fabric', E6: 78000, F6: 'Negotiation',
        },
        styles: { A1: b, E2: cur, E3: cur, E4: cur, E5: cur, E6: cur },
        validations: { 'F2:F6': { kind: 'oneOf', values: ['Pipeline', 'Negotiation', 'Closed'] }, 'E2:E6': { kind: 'numberRange', min: 1000, max: 1000000 } },
      },
      {
        sheetId: 'brief', name: 'Executive Brief', rows: 10, columns: 5,
        cells: {
          A1: 'Parameter', B1: 'Value', C1: 'Note',
          A2: 'Plan Start', B2: '=DATE(2025, 1, 1)', C2: 'FY start',
          A3: 'Mid-Year Review', B3: '=EDATE(B2, 6)', C3: '6-month gate',
          A4: 'Q1 Close', B4: '=EOMONTH(B2, 2)', C4: 'Quarter close',
          A5: 'Loan Payment', B5: '=ROUND(PMT(0.06/12, 36, 250000), 2)', C5: 'Monthly debt service',
          A6: 'Headline', B6: '=CONCAT("FY26 Revenue: ", TEXT(Annual_Revenue, "$#,##0"))', C6: 'Defined Name',
        },
        styles: { A1: b, B1: b, C1: b, B5: cur },
        hyperlinks: { C6: { label: 'Operating Policy', url: '#operating-plan' } },
      },
    ],
    namedRanges: { Annual_Revenue: { sheetId: 'overview', range: 'B3' }, Net_Margin: { sheetId: 'overview', range: 'B5' }, Closed_Orders: { sheetId: 'overview', range: 'B4' } },
    tables: {
      orders_table: {
        id: 'orders_table', name: 'Enterprise Orders', sheetId: 'orders', range: 'A1:F6', primaryKey: 'order_id',
        columns: [{ id: 'order_id', name: 'Order ID', kind: 'text' }, { id: 'stage', name: 'Stage', kind: 'select' }, { id: 'account_ref', name: 'Account', kind: 'relation', targetTableId: 'accounts_table' }, { id: 'region', name: 'Region', kind: 'select' }, { id: 'product', name: 'Product', kind: 'select' }, { id: 'amount', name: 'Amount', kind: 'currency' }],
        rows: [
          { id: 'ORD-101', order_id: 'ORD-101', stage: 'Closed', account_ref: ['ACC-01'], region: 'Americas', product: 'Core Cloud', amount: '$145,000' },
          { id: 'ORD-102', order_id: 'ORD-102', stage: 'Closed', account_ref: ['ACC-02'], region: 'EMEA', product: 'Data Fabric', amount: '$92,000' },
          { id: 'ORD-103', order_id: 'ORD-103', stage: 'Closed', account_ref: ['ACC-03'], region: 'APAC', product: 'Core Cloud', amount: '$138,000' },
          { id: 'ORD-104', order_id: 'ORD-104', stage: 'Pipeline', account_ref: ['ACC-01'], region: 'Americas', product: 'Edge Security', amount: '$64,000' },
          { id: 'ORD-105', order_id: 'ORD-105', stage: 'Negotiation', account_ref: ['ACC-02'], region: 'EMEA', product: 'Data Fabric', amount: '$78,000' },
        ],
      },
      accounts_table: {
        id: 'accounts_table', name: 'Enterprise Accounts', primaryKey: 'id',
        columns: [{ id: 'id', name: 'Account ID', kind: 'text' }, { id: 'tier', name: 'Tier', kind: 'select' }, { id: 'name', name: 'Organization', kind: 'text' }],
        rows: [
          { id: 'ACC-01', tier: 'Strategic', name: 'Apex Global' },
          { id: 'ACC-02', tier: 'Enterprise', name: 'Meridian Bio' },
          { id: 'ACC-03', tier: 'Strategic', name: 'Solstice Fin' },
        ],
      },
    },
    documents: {
      exec_memo: {
        id: 'exec_memo', title: 'FY26 Operating Board Memo',
        markdown: '# FY26 Operating Board Memo\n\n## Financial Highlights\nProjected annual revenue stands at **{{Annual_Revenue}}** with a net operating margin of **{{Net_Margin}}**.\nClosed enterprise orders reached **{{Overview!B4}}** against a target of **{{Overview!C4}}**.\n\n## Product Portfolio\n- Core Cloud run rate: **{{Revenue & Items!F2}}**\n- Data Fabric run rate: **{{Revenue & Items!F3}}**\n- Edge Security run rate: **{{Revenue & Items!F4}}**\n\n## Governance & Milestones\nPlan status is **{{Overview!B8}}** with Q1 close scheduled on **{{Executive Brief!B4}}**.',
      },
    },
    presentations: {
      board_deck: {
        id: 'board_deck', title: 'FY26 Executive Review Deck', stageWidth: 960, stageHeight: 540,
        slides: [
          { id: 'slide_1', layout: 'title', title: 'FY26 Operating Plan Overview', subtitle: 'Live Multi-Sheet Financial Synthesis', metrics: [{ label: 'Annual Revenue', value: '{{Annual_Revenue}}' }, { label: 'Net Margin', value: '{{Net_Margin}}' }, { label: 'Closed Orders', value: '{{Overview!B4}}' }], body: '- Revenue exceeds FY26 target by {{Overview!D3}}\n- Plan governance status: {{Overview!B8}}\n- 2-Year Cashflow NPV: {{Overview!B6}}', speakerNotes: 'Highlight headline revenue {{Annual_Revenue}}.' },
          { id: 'slide_2', layout: 'metrics-grid', title: 'Product Portfolio Performance', subtitle: 'Quarterly Trajectory Across Core Lines', metrics: [{ label: 'Core Cloud', value: '{{Revenue & Items!F2}}' }, { label: 'Data Fabric', value: '{{Revenue & Items!F3}}' }, { label: 'Edge Security', value: '{{Revenue & Items!F4}}' }], body: '- Core Cloud leads expansion across Americas & APAC\n- Data Fabric accelerates in EMEA enterprise accounts\n- Positive variance across all operating segments', speakerNotes: 'Review quarterly momentum across product lines.' },
          { id: 'slide_3', layout: 'content', title: 'Execution Roadmap & Governance', subtitle: 'Key Fiscal Dates & Capital Allocation', body: '- Fiscal Start: {{Executive Brief!B2}}\n- Q1 Close Gate: {{Executive Brief!B4}}\n- Mid-Year Review: {{Executive Brief!B3}}\n- Monthly Expansion Debt Service: {{Executive Brief!B5}}', speakerNotes: 'Confirm Q1 close milestones and financing schedule.' },
        ],
      },
    },
    comments: [
      { id: 'comment_1', targetId: 'Overview!B3', targetKind: 'cell', quote: '$985,000', author: 'Finance Lead', text: 'Verified Q4 enterprise expansion uplift.', createdAt: '2025-01-15T09:00:00Z', resolved: false, replies: [] },
      { id: 'comment_2', targetId: 'doc:exec_memo', targetKind: 'document', quote: 'Financial Highlights', author: 'Board Chair', text: 'Ready for Q1 audit committee distribution.', createdAt: '2025-01-16T10:00:00Z', resolved: false, replies: [] },
    ],
  });
}
