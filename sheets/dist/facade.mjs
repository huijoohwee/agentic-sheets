import { SheetsError, addressOf, requireValue } from './schema.mjs';
import { OFFICE_CONTRACT, OFFICE_LIMITS, evaluateFormulaExpression, evaluateOfficeWorkbook, extractOfficeReferences, inspectOfficeFormulaDraft, listOfficeFunctions, parseA1Range, summarizeSelectionRange } from './formula-engine.mjs';
import { applyOfficeCommand, bindLiveTokens, createOfficeWorkbook, evaluateSheetView, redoOffice, undoOffice, upgradeV1ToOffice } from './workbook-model.mjs';

const mkTool = (name, description, required, properties) => Object.freeze({ name, description, inputSchema: Object.freeze({ type: 'object', ...(required.length ? { required: Object.freeze(required) } : {}), properties: Object.freeze(properties) }) });
export const OFFICE_TOOLS = Object.freeze([
  mkTool('sheets_get_workbook', 'Return active workbook metadata and sheet names.', [], {}),
  mkTool('sheets_read_range', 'Read values, display strings, formulas, and summary stats for an A1 range.', ['range'], { sheet: { type: 'string' }, range: { type: 'string' } }),
  mkTool('sheets_write_range', 'Write scalar value, formula, or 2D matrix into an A1 range.', ['range'], { sheet: { type: 'string' }, range: { type: 'string' }, value: {}, values: { type: 'array' } }),
  mkTool('sheets_execute_command', 'Execute any undoable office workbook command.', ['type'], { type: { type: 'string' } }),
  mkTool('sheets_lint_presentation', 'Run visual layout lint across a presentation deck.', [], { presentationId: { type: 'string' } }),
]);

export const FACADE_ENUM = Object.freeze({
  NumberFormat: Object.freeze({ GENERAL: 'general', CURRENCY: 'currency', ACCOUNTING: 'accounting', PERCENT: 'percent', INTEGER: 'integer', DECIMAL2: 'decimal2', DATE: 'date' }),
  HorizontalAlign: Object.freeze({ LEFT: 'left', CENTER: 'center', RIGHT: 'right' }),
  SparklineKind: Object.freeze({ LINE: 'line', BAR: 'bar', WINLOSS: 'winloss' }),
  ValidationKind: Object.freeze({ ONE_OF: 'oneOf', NUMBER_RANGE: 'numberRange', DATE_RANGE: 'dateRange', TEXT_LENGTH: 'textLength', REQUIRED: 'required' }),
  ConditionalRuleKind: Object.freeze({ GREATER_THAN: 'greaterThan', LESS_THAN: 'lessThan', BETWEEN: 'between', EQUALS: 'equals', CONTAINS_TEXT: 'containsText', TOP_N: 'topN', DATA_BAR: 'dataBar' }),
});
export const FACADE_EVENT = Object.freeze({ BeforeCommandExecute: 'BeforeCommandExecute', CommandExecuted: 'CommandExecuted', SelectionChanged: 'SelectionChanged' });

/** Slide checks need `layoutPresentation` from presentation.mjs. It is passed in, so products without slides need not load the slide code. */
export function createWorkbookFacade(initialBook = null, { onChange, layoutPresentation = null } = {}) {
  const norm = x => !x ? createOfficeWorkbook() : x.contract === OFFICE_CONTRACT ? structuredClone(x) : x.contract === 'sheets/workbook/v1' ? upgradeV1ToOffice(x) : createOfficeWorkbook(x);
  let book = norm(initialBook), selection = { sheetId: book.activeSheetId, range: 'A1' };
  const beforeHooks = new Set(), afterHooks = new Set(), selectionHooks = new Set();
  const sub = (set, fn) => { requireValue(typeof fn === 'function', 'INVALID', 'Listener required'); set.add(fn); return Object.freeze({ dispose: () => set.delete(fn) }); };
  const notify = cmd => { onChange?.(book, cmd); for (const fn of [...afterHooks]) fn(cmd, book); };

  function executeCommand(cmd) {
    for (const fn of [...beforeHooks]) {
      if (fn(cmd, book) === false) {
        const snap = { ...book };
        Object.defineProperty(snap, 'cancelled', { value: true });
        Object.defineProperty(snap, 'executed', { value: false });
        return snap;
      }
    }
    book = applyOfficeCommand(book, cmd);
    if (!book.sheets[selection.sheetId]) selection = { sheetId: book.activeSheetId, range: 'A1' };
    notify(cmd);
    Object.defineProperty(book, 'cancelled', { value: false, configurable: true });
    Object.defineProperty(book, 'executed', { value: true, configurable: true });
    return book;
  }
  const resolveSheet = ref => {
    const key = typeof ref?.getSheetId === 'function' ? ref.getSheetId() : ref;
    if (key === undefined) return book.sheets[book.activeSheetId];
    if (typeof key !== 'string' || !key.trim()) return null;
    if (Object.hasOwn(book.sheets, key)) return book.sheets[key];
    const matches = Object.values(book.sheets).filter(s => s.name.toLowerCase() === key.toLowerCase());
    return matches.length === 1 ? matches[0] : null;
  };
  const requireSheet = ref => {
    const sheet = resolveSheet(ref);
    requireValue(sheet, 'REFERENCE', 'Worksheet not found or ambiguous');
    return sheet;
  };

  function makeRange(sheetId, a1OrRow, col, numRows = 1, numCols = 1) {
    const sh = () => { const s = book.sheets[sheetId]; requireValue(s, 'REFERENCE', 'Worksheet missing'); return s; };
    const rSpec = typeof a1OrRow === 'number'
      ? parseA1Range(`${addressOf(Math.max(0, Math.trunc(a1OrRow)), Math.max(0, Math.trunc(col ?? 0)))}:${addressOf(Math.max(0, Math.trunc(a1OrRow)) + Math.max(1, Math.trunc(numRows)) - 1, Math.max(0, Math.trunc(col ?? 0)) + Math.max(1, Math.trunc(numCols)) - 1)}`, OFFICE_LIMITS, true)
      : parseA1Range(String(a1OrRow || 'A1'), OFFICE_LIMITS, true);
    requireValue(rSpec, 'REFERENCE', 'Invalid range');
    const notation = rSpec.start === rSpec.end ? rSpec.start : `${rSpec.start}:${rSpec.end}`;
    const grid = fn => { const out = []; for (let r = rSpec.startRow; r <= rSpec.endRow; r++) { const row = []; for (let c = rSpec.startCol; c <= rSpec.endCol; c++) row.push(fn(addressOf(r, c))); out.push(row); } return out; };
    const rng = {
      getA1Notation: () => notation,
      getValue: () => evaluateOfficeWorkbook(book).sheets[sheetId]?.[rSpec.start]?.value ?? null,
      getValues: () => { const es = evaluateOfficeWorkbook(book).sheets[sheetId] || {}; return grid(a => es[a]?.value ?? null); },
      getDisplayValue: () => evaluateSheetView(book, sheetId).cells[rSpec.start]?.display ?? '',
      getDisplayValues: () => { const vw = evaluateSheetView(book, sheetId); return grid(a => vw.cells[a]?.display ?? ''); },
      getFormula: () => { const c = sh().cells[rSpec.start]; return c?.type === 'formula' ? c.value : ''; },
      getFormulas: () => { const s = sh(); return grid(a => s.cells[a]?.type === 'formula' ? s.cells[a].value : ''); },
      setValue(v) { executeCommand({ type: 'setCells', sheetId, changes: rSpec.addresses.map(address => ({ address, value: v })) }); return rng; },
      setValues(matrix) {
        requireValue(Array.isArray(matrix) && matrix.length > 0, 'INVALID', 'Matrix required');
        const changes = [];
        matrix.forEach((row, r) => { requireValue(Array.isArray(row), 'INVALID', 'Row required'); row.forEach((val, c) => changes.push({ address: addressOf(rSpec.startRow + r, rSpec.startCol + c), value: val })); });
        executeCommand({ type: 'setCells', sheetId, changes }); return rng;
      },
      setFormula(f) { const expr = String(f ?? '').startsWith('=') ? String(f) : `=${f}`; executeCommand({ type: 'setCells', sheetId, changes: rSpec.addresses.map(address => ({ address, cell: { type: 'formula', value: expr } })) }); return rng; },
      setNumberFormat(numfmt) { executeCommand({ type: 'setNumberFormat', sheetId, range: notation, numfmt }); return rng; },
      setFontWeight(w) { executeCommand({ type: 'setStyle', sheetId, range: notation, style: { bold: w === 'bold' || w === true || +w >= 600 } }); return rng; },
      setFontStyle(s) { executeCommand({ type: 'setStyle', sheetId, range: notation, style: { italic: s === 'italic' || s === true } }); return rng; },
      setHorizontalAlignment(align) { executeCommand({ type: 'setStyle', sheetId, range: notation, style: { align } }); return rng; },
      setWrap(wrap) { executeCommand({ type: 'setStyle', sheetId, range: notation, style: { wrap: Boolean(wrap) } }); return rng; },
      merge() { executeCommand({ type: 'mergeRange', sheetId, range: notation }); return rng; },
      breakApart() { executeCommand({ type: 'unmergeRange', sheetId, range: notation }); return rng; },
      setDataValidation(rule) { executeCommand({ type: 'setValidation', sheetId, range: notation, rule }); return rng; },
      setHyperLink(a, b) {
        const isL = s => /^(?:[a-z][a-z0-9+.-]*:|#|\/|\.)/i.test(String(s ?? '')), url = b === undefined ? a : (isL(a) && !isL(b) ? a : b);
        executeCommand({ type: 'setHyperlink', sheetId, address: rSpec.start, label: b === undefined ? a : (url === a ? b : a), url }); return rng;
      },
      createOrUpdateNote(text) { executeCommand({ type: 'setNote', sheetId, address: rSpec.start, text }); return rng; },
      clear() { executeCommand({ type: 'clearRange', sheetId, range: notation }); return rng; },
    };
    rng.setHyperlink = rng.setHyperLink;
    return rng;
  }

  function makeWorksheet(sheetId) {
    const sh = () => { const s = book.sheets[sheetId]; requireValue(s, 'REFERENCE', 'Worksheet missing'); return s; };
    const ws = {
      getSheetId: () => sheetId, getSheetName: () => sh().name,
      getRange: (a1, col, nr, nc) => makeRange(sheetId, a1, col, nr, nc),
      getMaxRows: () => sh().rows, getMaxColumns: () => sh().columns,
      setFreeze(r, c) { executeCommand({ type: 'setFreeze', sheetId, freezeRows: r, freezeColumns: c }); return ws; },
      getFrozenRows: () => sh().freezeRows, getFrozenColumns: () => sh().freezeColumns,
      insertRows(index = 0, count = 1) { executeCommand({ type: 'insertRows', sheetId, index, count }); return ws; },
      deleteRows(index = 0, count = 1) { executeCommand({ type: 'deleteRows', sheetId, index, count }); return ws; },
      insertColumns(index = 0, count = 1) { executeCommand({ type: 'insertColumns', sheetId, index, count }); return ws; },
      deleteColumns(index = 0, count = 1) { executeCommand({ type: 'deleteColumns', sheetId, index, count }); return ws; },
      sort(column, asc = true) { executeCommand({ type: 'sortRange', sheetId, column, ascending: asc, direction: asc === false || asc === 'desc' ? 'desc' : 'asc' }); return ws; },
      createFilter(range, predicates = {}) { executeCommand({ type: 'setFilter', sheetId, range, predicates }); return structuredClone(sh().filter); },
      addConditionalFormattingRule(rule) { executeCommand({ type: 'addConditionalRule', sheetId, rule }); return structuredClone(sh().conditionalRules.at(-1)); },
      getDataValidations: () => structuredClone(sh().validations),
      addSparkline(address, range, kind = 'line') { executeCommand({ type: 'setSparkline', sheetId, address, range, kind }); return ws; },
    };
    return ws;
  }

  const fWorkbook = {
    getId: () => book.workbookId, getName: () => book.name,
    setName(name) { executeCommand({ type: 'setWorkbookName', name }); return fWorkbook; },
    save() { const { undoStack: _u, redoStack: _r, ...clean } = book; return structuredClone({ ...clean, undoStack: [], redoStack: [] }); },
    getSheets: () => book.sheetOrder.map(makeWorksheet),
    getActiveSheet: () => makeWorksheet(book.activeSheetId),
    setActiveSheet(ref) { const s = resolveSheet(ref); requireValue(s, 'REFERENCE', 'Worksheet not found'); executeCommand({ type: 'setActiveSheet', sheetId: s.sheetId }); return makeWorksheet(book.activeSheetId); },
    insertSheet(name, options = {}) { const pre = new Set(book.sheetOrder); executeCommand({ type: 'addSheet', ...options, name }); return makeWorksheet(book.sheetOrder.find(id => !pre.has(id)) || book.activeSheetId); },
    deleteSheet(ref) { const s = resolveSheet(ref); if (!s) return false; return !executeCommand({ type: 'deleteSheet', sheetId: s.sheetId }).cancelled; },
    duplicateSheet(ref) { const s = resolveSheet(ref || book.activeSheetId); requireValue(s, 'REFERENCE', 'Worksheet not found'); const pre = new Set(book.sheetOrder); executeCommand({ type: 'duplicateSheet', sheetId: s.sheetId }); return makeWorksheet(book.sheetOrder.find(id => !pre.has(id)) || book.activeSheetId); },
    getSheetByName: name => { const s = resolveSheet(name); return s ? makeWorksheet(s.sheetId) : null; },
    insertDefinedName(name, range, sheetId) {
      let ts = sheetId, cr = String(range || 'A1');
      if (!ts && cr.includes('!')) { const b = cr.lastIndexOf('!'); ts = resolveSheet(cr.slice(0, b).replace(/^'|'$/g, ''))?.sheetId; cr = cr.slice(b + 1); }
      executeCommand({ type: 'setNamedRange', name, range: cr, sheetId: ts || book.activeSheetId }); return fWorkbook;
    },
    getDefinedNames: () => structuredClone(book.namedRanges),
    addTable(t) { const table = { id: t?.id || `table_${Object.keys(book.tables).length + 1}`, ...t }; executeCommand({ type: 'upsertTable', table }); return structuredClone(book.tables[table.id]); },
    getTableList: () => structuredClone(Object.values(book.tables)),
    getComments: () => structuredClone(book.comments),
    undo() { api.undo(); return fWorkbook; },
    redo() { api.redo(); return fWorkbook; },
  };

  const api = {
    Enum: FACADE_ENUM, Event: FACADE_EVENT, OFFICE_TOOLS,
    getActiveWorkbook: () => fWorkbook,
    createWorkbook(data) { book = norm(data); selection = { sheetId: book.activeSheetId, range: 'A1' }; notify({ type: 'createWorkbook' }); return fWorkbook; },
    undo() { book = undoOffice(book); notify({ type: 'undo' }); return book; },
    redo() { book = redoOffice(book); notify({ type: 'redo' }); return book; },
    executeCommand,
    onBeforeCommandExecute: fn => sub(beforeHooks, fn),
    onCommandExecuted: fn => sub(afterHooks, fn),
    onSelectionChange: fn => sub(selectionHooks, fn),
    setSelection(range, sheetId = book.activeSheetId) { const s = requireSheet(sheetId); selection = { sheetId: s.sheetId, range: String(range || 'A1').toUpperCase() }; for (const fn of [...selectionHooks]) fn({ ...selection }); return { ...selection }; },
    getSelection: () => ({ ...selection }),
    getFormula: () => ({ listFunctions: listOfficeFunctions, evaluate: opts => evaluateOfficeWorkbook(book, opts), evaluateExpression: evaluateFormulaExpression, inspectDraft: inspectOfficeFormulaDraft, extractReferences: extractOfficeReferences }),
    createDocument(doc = {}) { const unit = { id: doc.id || `doc_${Object.keys(book.documents).length + 1}`, title: doc.title || 'Untitled Document', markdown: doc.markdown || '' }; executeCommand({ type: 'upsertDocument', document: unit }); return structuredClone(book.documents[unit.id]); },
    getDocuments: () => Object.values(book.documents).map(d => ({ ...structuredClone(d), rendered: bindLiveTokens(d.markdown || '', book) })),
    createPresentation(deck = {}) { const unit = { id: deck.id || `deck_${Object.keys(book.presentations).length + 1}`, title: deck.title || 'Untitled Presentation', stageWidth: deck.stageWidth || 960, stageHeight: deck.stageHeight || 540, ...(deck.slides ? { slides: deck.slides, ...(deck.assets && { assets: deck.assets }) } : { markdown: deck.markdown || '# Slide 1' }) }; executeCommand({ type: 'upsertPresentation', presentation: unit }); return structuredClone(book.presentations[unit.id]); },
    getPresentations: () => Object.values(book.presentations).map(p => ({ ...structuredClone(p), lint: layoutPresentation?.(p, book) })),
    getTables: () => structuredClone(Object.values(book.tables)),
    // Expose only this returned handle to the reviewer. The editing facade stays with the host.
    openReview({ workbookId, revision, sheetId, range }) {
      const original = book;
      requireValue(workbookId === book.workbookId && revision === book.revision, 'STALE', 'Workbook or revision changed');
      requireValue(typeof sheetId === 'string' && Object.hasOwn(book.sheets, sheetId) &&
        !book.sheets[sheetId].hidden && parseA1Range(range), 'REFERENCE', 'Select a visible sheet ID and range');
      const scope = Object.freeze({ workbookId, revision, sheetId, range: makeRange(sheetId, range).getA1Notation() });
      let revoked = false;
      const names = ['sheets_get_workbook', 'sheets_read_range'];
      const invokeTool = (name, args = {}) => {
        requireValue(!revoked && book === original && book.revision === revision && book.workbookId === workbookId,
          'STALE', 'Review access expired');
        requireValue(names.includes(name) && args && typeof args === 'object' && !Array.isArray(args), 'ACCESS', 'Read-only review');
        if (name === names[0]) {
          requireValue(!Object.keys(args).length, 'ACCESS', 'Metadata takes no arguments');
          return { ...scope, sheet: book.sheets[sheetId].name };
        }
        requireValue(Object.keys(args).length === 4 && Object.entries(scope).every(([k, v]) =>
          Object.hasOwn(args, k) && args[k] === v), 'ACCESS', 'Read only the approved workbook revision, sheet ID and range');
        return { ...api.invokeTool(name, { sheet: sheetId, range: scope.range }), ...scope };
      };
      const properties = Object.fromEntries(Object.entries(scope).map(([k,v]) => [k, { type: typeof v === 'number' ? 'integer' : 'string', const: v }]));
      const tools = OFFICE_TOOLS.filter(t => names.includes(t.name)).map(t => Object.freeze({
        ...t, description: t.name === names[0] ? 'Read the approved review coordinates.' : t.description,
        inputSchema: t.name === names[0] ? t.inputSchema : { type: 'object', properties, required: Object.keys(scope), additionalProperties: false },
        execute: args => invokeTool(t.name, args),
      }));
      return Object.freeze({ tools: Object.freeze(tools), invokeTool, revoke() { revoked = true; } });
    },
    invokeTool(name, args = {}) {
      if (name === 'sheets_get_workbook') return { workbookId: book.workbookId, name: book.name, revision: book.revision, activeSheet: book.sheets[book.activeSheetId]?.name, sheets: book.sheetOrder.map(id => book.sheets[id].name), namedRanges: book.namedRanges, tables: Object.keys(book.tables), documents: Object.keys(book.documents), presentations: Object.keys(book.presentations) };
      if (name === 'sheets_read_range') { const s = requireSheet(args.sheet), r = makeRange(s.sheetId, args.range || 'A1'), values = r.getValues(); return { sheet: s.name, range: r.getA1Notation(), values, displayValues: r.getDisplayValues(), formulas: r.getFormulas(), summary: summarizeSelectionRange(values) }; }
      if (name === 'sheets_write_range') { const s = requireSheet(args.sheet), r = makeRange(s.sheetId, args.range || 'A1'); if (Array.isArray(args.values)) r.setValues(args.values); else r.setValue(args.value); return { ok: true, revision: book.revision, values: r.getValues() }; }
      if (name === 'sheets_execute_command') return executeCommand(args);
      if (name === 'sheets_lint_presentation') { const deck = args.presentationId ? book.presentations[args.presentationId] : Object.values(book.presentations)[0]; requireValue(deck, 'INVALID', 'Presentation not found'); const lint = layoutPresentation?.(deck, book); requireValue(lint, 'INVALID', 'Slide checks are not loaded. Pass layoutPresentation from agentic-sheets/presentation, or open the Slides tab first'); return lint; }
      throw new SheetsError('INVALID', `Unknown office tool: ${name}`);
    },
  };
  return api;
}
