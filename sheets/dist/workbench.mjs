import { addressOf, columnLabel, coordinate, inputOf } from './schema.mjs';
import { listFunctions } from './core.mjs';
import { OFFICE_CONTRACT, OFFICE_LIMITS, evaluateOfficeWorkbook, inspectOfficeFormulaDraft, listOfficeFunctions, parseA1Range, parseOfficeCell, summarizeSelectionRange } from './formula-engine.mjs';
import { CHART_KINDS, COLUMN_WIDTH, bindLiveTokens, chartSeries, createOfficeWorkbook, createRichSampleOfficeWorkbook, evaluateSheetView, formatCellValue, lintPresentationDeck, upgradeV1ToOffice } from './workbook-model.mjs';
import { createWorkbookFacade } from './facade.mjs';
import { openArchive, CSV_MIME, DOCX_MIME, PPTX_MIME, XLSX_MIME, exportDocumentDocx, exportPresentationPptx, exportSheetCsv, exportWorkbookXlsx, importSheetCsv, importWorkbookXlsx } from './exchange.mjs';
import { mountRelationalTableView } from './record-views.mjs';
import { createSheetCharts } from './sheet-charts.mjs';
import { createTableSummary } from './table-summary.mjs';
import { createTableArrangement } from './table-view.mjs';
import { createGridPanes } from './grid-panes.mjs';

const SVG_NS = 'http://www.w3.org/2000/svg';
const el = (tag, cls, text) => { const n = document.createElement(tag); if (cls) n.className = cls; if (text !== undefined) n.textContent = text; return n; };
const svgEl = (tag, attrs = {}) => { const n = document.createElementNS(SVG_NS, tag); for (const [k, v] of Object.entries(attrs)) n.setAttribute(k, String(v)); return n; };
const ctrlBtn = (label, onClick) => { const b = el('button', 'agentic-form-control', label); b.type = 'button'; b.addEventListener('click', onClick); return b; };
const inpEl = (placeholder, label) => { const i = el('input', 'agentic-form-control'); i.placeholder = placeholder; i.setAttribute('aria-label', label); return i; };
const selEl = (pairs, label) => { const s = el('select', 'agentic-form-control'); s.setAttribute('aria-label', label); for (const item of pairs) { const [v, l] = Array.isArray(item) ? item : [item, item]; const o = el('option', '', l); o.value = v; s.append(o); } return s; };
const cardEl = (title, ...kids) => { const c = el('section', 'agentic-dashboard-card'); if (title) c.append(el('strong', '', title)); c.append(...kids); return c; };
const downloadBlob = (bytes, filename, mime) => { const url = URL.createObjectURL(bytes instanceof Blob ? bytes : new Blob([bytes], { type: mime })); const a = document.createElement('a'); a.href = url; a.download = filename; a.click(); setTimeout(() => URL.revokeObjectURL(url), 1000); };
const fmtStat = v => v == null ? '—' : Number.isInteger(v) ? String(v) : Number(v.toFixed(2)).toString();
const slugify = s => String(s || 'office').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '') || 'office';

export function buildSparklineSvg(values, kind = 'line') {
  const nums = (values || []).map(v => typeof v === 'number' && Number.isFinite(v) ? v : 0);
  const svg = svgEl('svg', { viewBox: '0 0 96 24', role: 'img', 'aria-label': `${kind} sparkline` });
  if (!nums.length) return svg;
  const min = Math.min(...nums), max = Math.max(...nums), span = max - min || 1, w = Math.max(3, Math.floor(88 / nums.length) - 2);
  if (kind === 'line') {
    const pts = nums.map((v, i) => `${(nums.length === 1 ? 48 : 4 + (i / (nums.length - 1)) * 88).toFixed(1)},${(20 - ((v - min) / span) * 16).toFixed(1)}`);
    svg.append(svgEl('polyline', { fill: 'none', stroke: 'currentColor', 'stroke-width': 1.75, points: pts.join(' ') }));
    const [lx, ly] = pts.at(-1).split(',');
    svg.append(svgEl('circle', { cx: lx, cy: ly, r: 2.2, fill: 'currentColor' }));
  } else if (kind === 'winloss') {
    svg.append(svgEl('line', { x1: 2, y1: 12, x2: 94, y2: 12, stroke: 'currentColor', 'stroke-width': 0.75 }));
    nums.forEach((v, i) => { if (v !== 0) svg.append(svgEl('rect', { x: (4 + i * (88 / nums.length)).toFixed(1), y: v > 0 ? 3 : 13, width: w, height: 8, rx: 1, fill: 'currentColor' })); });
  } else {
    const base = Math.min(0, min), bSpan = Math.max(max, 0) - base || 1;
    nums.forEach((v, i) => { const h = Math.max(2, Math.abs(v - base) / bSpan * 18); svg.append(svgEl('rect', { x: (4 + i * (88 / nums.length)).toFixed(1), y: (21 - h).toFixed(1), width: w, height: h.toFixed(1), rx: 1, fill: 'currentColor' })); });
  }
  return svg;
}

function extractHeadings(markdown) {
  const out = []; let inFence = false;
  String(markdown || '').split('\n').forEach((line, idx) => {
    if (/^(?:```|~~~)/.test(line.trim())) inFence = !inFence;
    else if (!inFence) { const m = /^(#{1,6})\s+(.+?)\s*$/.exec(line); if (m) out.push({ level: m[1].length, text: m[2], slug: `doc-h-${idx}` }); }
  });
  return out;
}

function renderMarkdownDom(host, markdown) {
  host.replaceChildren();
  let list = null, tableRows = [], inFence = false, codeBuf = [];
  const flushList = () => { if (list) { host.append(list); list = null; } };
  const flushTable = () => {
    if (!tableRows.length) return;
    const wrap = el('div', 'agentic-table-frame'), tbl = el('table'), tbody = el('tbody'); tbl.dataset.agenticTableFit = 'container';
    tableRows.forEach((cells, rIdx) => { if (rIdx !== 1 || !cells.every(c => /^:?-{2,}:?$/.test(c))) { const tr = el('tr'); cells.forEach(c => tr.append(el(rIdx === 0 ? 'th' : 'td', rIdx === 0 ? 'agentic-table-column-header' : '', c))); tbody.append(tr); } });
    tbl.append(tbody); wrap.append(tbl); host.append(wrap); tableRows = [];
  };
  const appendInline = (parent, text) => {
    for (const part of text.split(/(\*\*[^*]+\*\*|`[^`]+`|\*[^*]+\*)/g)) {
      if (part.startsWith('**') && part.endsWith('**')) parent.append(el('strong', '', part.slice(2, -2)));
      else if (part.startsWith('`') && part.endsWith('`')) parent.append(el('code', 'agentic-icon-badge', part.slice(1, -1)));
      else if (part.startsWith('*') && part.endsWith('*')) parent.append(el('em', '', part.slice(1, -1)));
      else if (part) parent.append(part);
    }
  };
  String(markdown || '').split('\n').forEach((raw, idx) => {
    const line = raw.trimEnd(), trimmed = line.trim();
    if (/^(?:```|~~~)/.test(trimmed)) { flushList(); flushTable(); if (inFence) { const pre = el('pre', 'agentic-dashboard-card'); pre.append(el('code', '', codeBuf.join('\n'))); host.append(pre); codeBuf = []; inFence = false; } else inFence = true; return; }
    if (inFence) { codeBuf.push(raw); return; }
    if (trimmed.startsWith('|') && trimmed.endsWith('|')) { flushList(); tableRows.push(trimmed.slice(1, -1).split('|').map(s => s.trim())); return; }
    flushTable(); if (!trimmed) { flushList(); return; }
    const hm = /^(#{1,6})\s+(.+?)\s*$/.exec(line), lm = !hm && /^[-*+]\s+(.+)$/.exec(trimmed);
    if (hm) { flushList(); const h = el(`h${Math.min(6, hm[1].length)}`, 'agentic-panel-section-title'); h.id = `doc-h-${idx}`; appendInline(h, hm[2]); host.append(h); }
    else if (lm) { list ??= el('ul', 'agentic-collection'); const li = el('li', 'agentic-collection-item'); li.dataset.layout = 'list'; appendInline(li, lm[1]); list.append(li); }
    else { flushList(); const p = el('p'); p.dataset.dashboardPrimitive = 'text'; appendInline(p, line); host.append(p); }
  });
  flushList(); flushTable();
}

function renderSlideStageSvg(host, rawSlide, lintedSlide, bindFn, slideIdx, totalSlides) {
  host.replaceChildren();
  const svg = svgEl('svg', { id: 'slide-stage-svg', viewBox: '0 0 960 540', role: 'img', 'aria-label': `Slide ${slideIdx + 1} of ${totalSlides}` });
  svg.append(
    svgEl('rect', { x: 2, y: 2, width: 956, height: 536, rx: 14, fill: 'var(--agentic-panel-background)', stroke: 'var(--agentic-panel-border-color)', 'stroke-width': 2 }),
    svgEl('rect', { x: 2, y: 2, width: 956, height: 10, rx: 4, fill: 'var(--agentic-dashboard-primary)' }),
  );
  const addText = (x, y, size, fill, weight, txt) => { const t = svgEl('text', { x, y, fill, 'font-size': size, ...(weight ? { 'font-weight': weight } : {}), 'font-family': 'var(--agentic-font-sans)' }); t.textContent = txt; svg.append(t); return t; };
  const metrics = rawSlide?.metrics || [];
  if (metrics.length || rawSlide?.subtitle) {
    addText(48, 72, 30, 'var(--agentic-panel-foreground)', 700, bindFn(rawSlide.title || `Slide ${slideIdx + 1}`).slice(0, 58));
    if (rawSlide.subtitle) addText(48, 106, 18, 'var(--agentic-dashboard-primary)', 0, bindFn(rawSlide.subtitle).slice(0, 76));
    let y = rawSlide.subtitle ? 142 : 124;
    if (metrics.length) {
      const cardW = Math.floor((864 - (metrics.length - 1) * 16) / metrics.length);
      metrics.slice(0, 4).forEach((m, i) => {
        const x = 48 + i * (cardW + 16);
        svg.append(svgEl('rect', { x, y, width: cardW, height: 92, rx: 10, fill: 'var(--agentic-control-selected-background)', stroke: 'var(--agentic-panel-border-color)' }));
        addText(x + 16, y + 32, 14, 'var(--agentic-panel-foreground)', 0, String(m.label || '').slice(0, 26));
        addText(x + 16, y + 68, 25, 'var(--agentic-dashboard-primary)', 700, bindFn(m.value || '').slice(0, 22));
      });
      y += 124;
    }
    bindFn(rawSlide.body || '').split('\n').map(l => l.trim()).filter(Boolean).slice(0, 7).forEach((ln, i) => addText(56, y + i * 36, 19, 'var(--agentic-panel-foreground)', 0, ln.replace(/^[-*+]\s+/, '• ').slice(0, 74)));
  } else {
    for (const elem of lintedSlide?.elements || []) {
      if (elem.kind === 'heading') addText(elem.x, elem.y + elem.fontSize + 6, elem.fontSize, 'var(--agentic-panel-foreground)', 700, String(elem.text || '').slice(0, 62));
      else {
        svg.append(svgEl('rect', { x: elem.x, y: elem.y, width: elem.width, height: elem.height, rx: 10, fill: 'var(--agentic-control-selected-background)', stroke: 'var(--agentic-panel-border-color)' }));
        String(elem.text || '').split('\n').filter(Boolean).slice(0, 8).forEach((ln, i) => addText(elem.x + 18, elem.y + 34 + i * Math.round((elem.fontSize || 18) * 1.75), elem.fontSize || 18, 'var(--agentic-panel-foreground)', 0, ln.slice(0, Math.max(24, Math.floor(elem.width / 10)))));
      }
    }
  }
  const foot = addText(912, 516, 14, 'var(--agentic-panel-foreground)', 0, `Slide ${slideIdx + 1} / ${totalSlides}`);
  foot.setAttribute('text-anchor', 'end');
  host.append(svg);
}

export function createOfficeWorkbench({ $, getSelection, setSelection, getV1Workbook, onBeforeEnterOffice, onOfficeChanged, onError, insertIntoEditor, fill, clear }) {
  let officeBook = null, evalCache = null, syncingFacade = false, facadeSnap = null, sheetView = null, rangeMarks = new Set(), charts = null;
  let activeTableId = null, activeDocId = null, activeDeckId = null, activeSlideIdx = 0, relView = null, relViewLoading = null;
  const facade = createWorkbookFacade(createOfficeWorkbook({ name: 'Agentic Office Workbook' }), {
    onChange(nextBook) { facadeSnap = nextBook; if (!syncingFacade && officeBook) { officeBook = nextBook; evalCache = evaluateOfficeWorkbook(officeBook); onOfficeChanged(); } },
  });
  globalThis.__agenticSheetsFacade = facade;
  try {
    const mc = globalThis.navigator?.modelContext ?? globalThis.document?.modelContext, tools = facade.OFFICE_TOOLS ?? [];
    if (mc && typeof mc.registerTool === 'function') for (const t of tools) mc.registerTool({ name: t.name, description: t.description, inputSchema: t.inputSchema, execute: args => facade.invokeTool(t.name, args) });
    else if (mc && typeof mc.provideContext === 'function') mc.provideContext({ tools: tools.map(t => ({ ...t, execute: args => facade.invokeTool(t.name, args) })) });
  } catch { /* Optional WebMCP registration */ }

  function setOfficeWorkbook(next, selAddr = null, selEnd = null) {
    onBeforeEnterOffice?.();
    // Replacing a workbook is one undo step, so the previous one is never lost to a stray click.
    const nextBook = officeBook && !next.undoStack?.length ? { ...next, undoStack: [...officeBook.undoStack.slice(-63), facade.getActiveWorkbook().save()], redoStack: [] } : next;
    syncingFacade = true; try { facade.createWorkbook(nextBook); officeBook = facadeSnap || nextBook; } finally { syncingFacade = false; }
    evalCache = evaluateOfficeWorkbook(officeBook);
    activeTableId = Object.keys(officeBook.tables || {})[0] ?? null; activeDocId = Object.keys(officeBook.documents || {})[0] ?? null;
    activeDeckId = Object.keys(officeBook.presentations || {})[0] ?? null; activeSlideIdx = 0;
    onOfficeChanged();
    if (selAddr) setSelection(selAddr, selEnd || selAddr, false);
  }
  const ensureOffice = () => { if (!officeBook) { const v1 = getV1Workbook(); setOfficeWorkbook(v1 ? upgradeV1ToOffice(v1) : createOfficeWorkbook({ name: 'Office workbook' })); } return officeBook; };
  function dispatch(cmd) {
    try {
      ensureOffice(); syncingFacade = true; let res;
      try { res = facade.executeCommand(cmd); officeBook = facadeSnap || res; } finally { syncingFacade = false; }
      if (res?.cancelled) return false;
      evalCache = evaluateOfficeWorkbook(officeBook); onOfficeChanged(cmd.type); return true;
    } catch (err) { onError(err); return false; }
  }

  // 1. Functions catalog (one canonical list, with Office evaluator metadata)
  const v1Fns = listFunctions(), officeFns = listOfficeFunctions(), officeByName = new Map(officeFns.map(f => [f.name, f]));
  const v1Names = new Set(v1Fns.map(fn => fn.name));
  const catSelect = $('function-category'), fnSearch = $('function-search'), fnList = $('function-list');
  for (const cat of new Set(officeFns.map(f => f.category))) { const o = el('option', '', cat); o.value = cat; catSelect.append(o); }
  function renderFunctionCatalog() {
    const cat = catSelect.value, q = fnSearch.value.trim().toLowerCase();
    fnList.replaceChildren();
    const entries = cat === 'all' ? [...v1Fns, ...officeFns.filter(fn => !v1Names.has(fn.name))]
      : officeFns.filter(fn => fn.category === cat);
    for (const fn of entries) {
      if (q && !`${fn.name} ${fn.signature} ${fn.summary} ${fn.category}`.toLowerCase().includes(q)) continue;
      const item = document.createElement('li'); item.className = 'agentic-collection-item'; item.dataset.layout = 'list';
      const term = el('span', 'agentic-collection-term'); term.append(el('code', '', fn.signature));
      const def = el('div'), ex = el('p');
      const inputs = Object.entries(fn.example?.cells || {}).map(([a, v]) => `${a} = ${v}`).join(', ');
      ex.append(inputs ? `With ${inputs}, ` : '', el('code', '', fn.example?.formula || `=${fn.name}()`), ` returns ${fn.example?.result}.`);
      def.append(fn.summary, fn.arguments ? ' ' + fn.arguments.map(a => a.description).join(' ') : ` [${fn.category}]`, ex, ctrlBtn(`Insert ${fn.name}`, () => insertIntoEditor(`=${fn.name}(`)));
      item.append(term, def); fnList.append(item);
    }
  }
  catSelect.addEventListener('change', renderFunctionCatalog);
  fnSearch.addEventListener('input', renderFunctionCatalog);
  renderFunctionCatalog();

  // 2. Toolbar & Sheet bar actions
  $('office-demo').addEventListener('click', () => setOfficeWorkbook(createRichSampleOfficeWorkbook(), 'B3', 'D6'));
  const stepHistory = method => {
    syncingFacade = true;
    try { officeBook = facade[method](); } finally { syncingFacade = false; }
    evalCache = evaluateOfficeWorkbook(officeBook); onOfficeChanged();
  };
  document.addEventListener('keydown', e => {
    if (['INPUT', 'TEXTAREA', 'SELECT'].includes(document.activeElement?.tagName)) return;
    if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'z') { e.preventDefault(); $(e.shiftKey ? 'redo-action' : 'undo-action').click(); }
    else if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'y') { e.preventDefault(); $('redo-action').click(); }
  });
  $('sheet-select').addEventListener('change', e => {
    if (!officeBook?.sheets[e.target.value]) return;
    if (dispatch({ type: 'setActiveSheet', sheetId: e.target.value })) setSelection('A1', 'A1', false);
  });
  $('add-sheet').addEventListener('click', () => { const b = ensureOffice(); dispatch({ type: 'addSheet', name: $('sheet-name-input').value.trim() || `Sheet ${b.sheetOrder.length + 1}` }); });
  $('duplicate-sheet').addEventListener('click', () => { const b = ensureOffice(); dispatch({ type: 'duplicateSheet', sheetId: b.activeSheetId }); });
  $('rename-sheet').addEventListener('click', () => {
    const name = $('sheet-name-input').value.trim(); if (!name) return onError('Enter a worksheet name first.');
    const b = ensureOffice(); dispatch({ type: 'renameSheet', sheetId: b.activeSheetId, name });
  });
  $('toggle-freeze').addEventListener('click', () => {
    const b = ensureOffice(), sh = b.sheets[b.activeSheetId], pos = coordinate(getSelection().selected, sh);
    const has = (sh.freezeRows || 0) > 0 || (sh.freezeColumns || 0) > 0;
    dispatch({ type: 'setFreeze', sheetId: sh.sheetId, freezeRows: has ? 0 : Math.max(1, pos.row), freezeColumns: has ? 0 : pos.column });
  });
  $('defined-name-select').addEventListener('change', e => {
    const target = officeBook?.namedRanges?.[e.target.value]; if (!target) return;
    if (target.sheetId && officeBook.sheets[target.sheetId] && target.sheetId !== officeBook.activeSheetId) dispatch({ type: 'setActiveSheet', sheetId: target.sheetId });
    const r = parseA1Range(target.range, officeBook.sheets[officeBook.activeSheetId]);
    if (r) setSelection(r.start, r.end, true);
  });
  $('define-name-btn').addEventListener('click', () => {
    const raw = $('defined-name-input').value.trim();
    if (!/^[A-Za-z_][A-Za-z0-9_]{0,63}$/.test(raw)) return onError('Defined name must start with a letter or underscore.');
    const b = ensureOffice(), { selected, rangeEnd } = getSelection();
    if (dispatch({ type: 'setNamedRange', name: raw, sheetId: b.activeSheetId, range: selected === rangeEnd ? selected : `${selected}:${rangeEnd}` })) $('defined-name-input').value = '';
  });

  // 3. Multi-modal studio tabs
  const fmtRefs = {}, docRefs = {}, slideRefs = {}, tblRefs = {};
  const rangeNotation = () => { const { selected, rangeEnd } = getSelection(); const r = selected !== rangeEnd && parseA1Range(`${selected}:${rangeEnd}`); return r ? `${r.start}:${r.end}` : selected; };

  (function buildFormatStudio() {
    const head = el('header', 'agentic-panel-tab-header'), body = el('div', 'agentic-panel-tab-body');
    head.append(el('h2', 'agentic-panel-section-title', 'Format, Rules & Exchange'));
    const numSel = selEl([['general', 'General'], ['currency', 'Currency ($#,##0.00)'], ['percent', 'Percent (0.0%)'], ['integer', 'Integer (#,##0)'], ['decimal2', 'Decimal (0.00)'], ['date', 'ISO Date']], 'Number format');
    numSel.addEventListener('change', () => dispatch({ type: 'setNumberFormat', sheetId: ensureOffice().activeSheetId, range: rangeNotation(), numfmt: numSel.value }));
    const alignSel = selEl([['start', 'Align start'], ['center', 'Align center'], ['end', 'Align end']], 'Horizontal alignment');
    alignSel.addEventListener('change', () => dispatch({ type: 'setStyle', sheetId: ensureOffice().activeSheetId, range: rangeNotation(), style: { align: alignSel.value } }));
    const styleBtns = el('div', 'agentic-dashboard-actions');
    for (const [k, l] of [['bold', 'Bold'], ['italic', 'Italic'], ['underline', 'Underline'], ['strike', 'Strike'], ['wrap', 'Wrap']]) {
      styleBtns.append(ctrlBtn(l, () => { const b = ensureOffice(), sh = b.sheets[b.activeSheetId]; dispatch({ type: 'setStyle', sheetId: sh.sheetId, range: rangeNotation(), style: { [k]: !sh.styles?.[getSelection().selected]?.[k] } }); }));
    }
    styleBtns.append(
      ctrlBtn('Merge', () => dispatch({ type: 'mergeRange', sheetId: ensureOffice().activeSheetId, range: rangeNotation() })),
      ctrlBtn('Unmerge', () => dispatch({ type: 'unmergeRange', sheetId: ensureOffice().activeSheetId, range: rangeNotation() })),
      ctrlBtn('Freeze cell', () => $('toggle-freeze').click()),
    );
    const onSheet = (type, extra = {}) => dispatch({ type, sheetId: ensureOffice().activeSheetId, ...extra });
    const span = axis => { const r = parseA1Range(rangeNotation()); return axis === 'row' ? { index: r.startRow, count: r.endRow - r.startRow + 1 } : { index: r.startCol, count: r.endCol - r.startCol + 1 }; };
    const cellBtns = el('div', 'agentic-dashboard-actions'), lineBtns = el('div', 'agentic-dashboard-actions'), widthBtns = el('div', 'agentic-dashboard-actions'), widthIn = inpEl(`${COLUMN_WIDTH.min}–${COLUMN_WIDTH.max} px`, 'Column width in pixels');
    widthIn.type = 'number'; widthIn.min = COLUMN_WIDTH.min; widthIn.max = COLUMN_WIDTH.max;
    cellBtns.append(ctrlBtn('Fill down', () => fill('down')), ctrlBtn('Fill right', () => fill('right')), ctrlBtn('Continue series down', () => fill('down', true)), ctrlBtn('Clear contents', () => clear()));
    lineBtns.append(
      ctrlBtn('Insert rows above', () => onSheet('insertRows', span('row'))), ctrlBtn('Insert rows below', () => { const { index, count } = span('row'); onSheet('insertRows', { index: index + count, count }); }), ctrlBtn('Delete rows', () => onSheet('deleteRows', span('row'))),
      ctrlBtn('Insert columns left', () => onSheet('insertColumns', span('col'))), ctrlBtn('Insert columns right', () => { const { index, count } = span('col'); onSheet('insertColumns', { index: index + count, count }); }), ctrlBtn('Delete columns', () => onSheet('deleteColumns', span('col'))),
    );
    widthBtns.append(widthIn, ctrlBtn('Set width', () => { if (widthIn.value) onSheet('setColumnWidth', { range: rangeNotation(), width: Number(widthIn.value) }); }), ctrlBtn('Reset width', () => onSheet('setColumnWidth', { range: rangeNotation(), width: null })));
    const chartKind = selEl(CHART_KINDS.map(kind => [kind, `${kind[0].toUpperCase()}${kind.slice(1)} chart`]), 'New chart type'), chartTitle = inpEl('Chart title (optional)', 'Chart title');
    const chartBtn = ctrlBtn('Insert chart from selection', () => { if (onSheet('upsertChart', { chart: { kind: chartKind.value, title: chartTitle.value.trim(), range: rangeNotation() } })) { chartTitle.value = ''; $('sheet-charts').lastElementChild?.scrollIntoView({ block: 'nearest' }); } });
    const filterOp = selEl(['contains', 'eq', 'gt', 'lt', 'notEmpty'], 'Filter operator'), filterVal = inpEl('Filter value…', 'Filter value'), sortBtns = el('div', 'agentic-dashboard-actions');
    sortBtns.append(
      ctrlBtn('Sort A→Z', () => dispatch({ type: 'sortRange', sheetId: ensureOffice().activeSheetId, column: coordinate(getSelection().selected).column, direction: 'asc', hasHeader: true })),
      ctrlBtn('Sort Z→A', () => dispatch({ type: 'sortRange', sheetId: ensureOffice().activeSheetId, column: coordinate(getSelection().selected).column, direction: 'desc', hasHeader: true })),
      ctrlBtn('Apply filter', () => { const b = ensureOffice(), sh = b.sheets[b.activeSheetId], col = coordinate(getSelection().selected).column; dispatch({ type: 'setFilter', sheetId: sh.sheetId, range: `A1:${addressOf(sh.rows - 1, sh.columns - 1)}`, predicates: { [col]: { op: filterOp.value, value: filterVal.value } } }); }),
      ctrlBtn('Clear filter', () => dispatch({ type: 'setFilter', sheetId: ensureOffice().activeSheetId, range: null })),
    );
    const valKind = selEl(['oneOf', 'numberRange', 'required', 'textLength'], 'Validation type'), valParam = inpEl('Values (a,b,c) or min..max', 'Validation parameter');
    const cfOp = selEl(['greaterThan', 'lessThan', 'containsText', 'dataBar'], 'Conditional operator'), cfVal = inpEl('Threshold…', 'Conditional threshold'), cfTone = selEl(['positive', 'warning', 'critical', 'accent'], 'Conditional tone');
    const ruleBtns = el('div', 'agentic-dashboard-actions');
    ruleBtns.append(
      ctrlBtn('Set validation', () => {
        const p = valParam.value.trim(), rule = valKind.value === 'oneOf' ? { kind: 'oneOf', values: p.split(',').map(s => s.trim()).filter(Boolean) }
          : valKind.value === 'numberRange' ? { kind: 'numberRange', min: Number(p.split('..')[0] || 0), max: Number(p.split('..')[1] || 1000) }
          : valKind.value === 'textLength' ? { kind: 'textLength', maxLength: Number(p || 80) } : { kind: 'required' };
        dispatch({ type: 'setValidation', sheetId: ensureOffice().activeSheetId, range: rangeNotation(), rule });
      }),
      ctrlBtn('Add conditional rule', () => {
        const raw = cfVal.value.trim(), value = raw !== '' && !Number.isNaN(Number(raw)) ? Number(raw) : raw;
        dispatch({ type: 'addConditionalRule', sheetId: ensureOffice().activeSheetId, rule: { id: `cf-${Date.now()}`, range: rangeNotation(), kind: cfOp.value, value, tone: cfTone.value } });
      }),
    );
    fmtRefs.ruleSummary = el('p', 'agentic-dashboard-observation', 'No active sheet rules.');
    const findQ = inpEl('Find text…', 'Find in sheet'), repV = inpEl('Replace with…', 'Replace in sheet'), findOut = el('output', 'agentic-dashboard-observation', '');
    const cmtIn = inpEl('Comment on selected cell…', 'Cell comment');
    fmtRefs.cmtList = el('ul', 'agentic-collection'); fmtRefs.cmtList.dataset.layout = 'list';
    const ioBtns = el('div', 'agentic-dashboard-actions'), ioFile = el('input', 'agentic-form-control');
    ioFile.type = 'file'; ioFile.accept = `.xlsx,.csv,${CSV_MIME},${XLSX_MIME}`; ioFile.setAttribute('aria-label', 'Import XLSX or CSV');
    ioFile.addEventListener('change', async e => {
      const f = e.target.files?.[0]; if (!f) return;
      try {
        let skipped = 0; const onSkipped = count => { skipped = count; };
        if (f.name.toLowerCase().endsWith('.csv')) setOfficeWorkbook(importSheetCsv(await f.text(), { workbook: officeBook, sheetName: f.name.replace(/\.csv$/i, ''), onSkipped }), 'A1', 'A1');
        else setOfficeWorkbook(importWorkbookXlsx(await openArchive(new Uint8Array(await f.arrayBuffer())), { name: f.name.replace(/\.xlsx$/i, ''), onSkipped }), 'A1', 'A1');
        onError(skipped ? `${skipped} cells past ${OFFICE_LIMITS.rows} rows or ${OFFICE_LIMITS.columns} columns were not imported.` : null);
      } catch (err) { onError(err); }
    });
    ioBtns.append(
      ctrlBtn('Export .xlsx', () => { const b = ensureOffice(); downloadBlob(exportWorkbookXlsx(b), `${slugify(b.name)}.xlsx`, XLSX_MIME); }),
      ctrlBtn('Export .csv', () => { const b = ensureOffice(); downloadBlob(exportSheetCsv(b, b.activeSheetId), `${slugify(b.sheets[b.activeSheetId].name)}.csv`, CSV_MIME); }),
    );
    body.append(
      cardEl('Number & Cell Style', numSel, alignSel, styleBtns),
      cardEl('Edit Cells', cellBtns), cardEl('Rows & Columns', lineBtns, widthBtns), cardEl('Charts', chartKind, chartTitle, chartBtn),
      cardEl('Sort & Filter (active column)', filterOp, filterVal, sortBtns),
      cardEl('Validation & Conditional Formatting', valKind, valParam, cfOp, cfVal, cfTone, ruleBtns, fmtRefs.ruleSummary),
      cardEl('Find & Replace', findQ, repV, ctrlBtn('Replace in sheet', () => { if (findQ.value && dispatch({ type: 'findReplace', sheetId: ensureOffice().activeSheetId, query: findQ.value, replacement: repV.value })) findOut.textContent = `Updated "${findQ.value}".`; }), findOut),
      cardEl('Threaded Cell Comments', cmtIn, ctrlBtn('Post cell comment', () => { const b = ensureOffice(), sh = b.sheets[b.activeSheetId]; if (cmtIn.value.trim() && dispatch({ type: 'addComment', targetId: `${sh.sheetId}!${getSelection().selected}`, targetKind: 'cell', author: 'Local Analyst', text: cmtIn.value.trim() })) cmtIn.value = ''; }), fmtRefs.cmtList),
      cardEl('OOXML .xlsx & CSV Exchange', ioBtns, ioFile),
    );
    $('format-studio').append(head, body); fmtRefs.numSel = numSel; fmtRefs.alignSel = alignSel;
  })();

  (function buildTablesStudio() {
    const head = el('header', 'agentic-panel-tab-header'), body = el('div', 'agentic-panel-tab-body'), sel = selEl([], 'Relational table');
    sel.id = 'table-select'; sel.addEventListener('change', () => { activeTableId = sel.value; void refreshTablesStudio(); });
    const layouts = el('div', 'agentic-dashboard-actions');
    for (const [k, l] of [['table', 'Table view'], ['multiDimensional', 'Multi-dimensional'], ['kanban', 'Kanban'], ['calendar', 'Calendar']]) { const button = ctrlBtn(l, () => relView?.setLayout(k)); layouts.append(button); if (k === 'calendar') { button.hidden = true; tblRefs.calendar = button; } }
    head.append(el('h2', 'agentic-panel-section-title', 'Relational Tables'), sel, layouts);
    const tName = inpEl('Table name (e.g. Orders)', 'New table name'), tRange = inpEl('Range (e.g. A1:E6)', 'Source worksheet range'), host = el('div'); host.id = 'relational-table-host';
    const arrangeControls = el('div', 'agentic-dashboard-actions'), summaryControls = el('div', 'agentic-dashboard-actions'), summaryHost = el('div'); summaryHost.id = 'table-summary-host';
    body.append(arrangeControls, host, cardEl('Summary', summaryControls, summaryHost), cardEl('Promote Worksheet Range', tName, tRange, ctrlBtn('Promote range to table', () => {
      const b = ensureOffice(), sh = b.sheets[b.activeSheetId], r = parseA1Range(tRange.value.trim() || rangeNotation(), sh);
      if (!r || r.endRow <= r.startRow) return onError('Select at least a header row and 1 data row.');
      const sEval = evalCache?.sheets?.[sh.sheetId] || {}, cols = [], rows = [];
      for (let c = r.startCol; c <= r.endCol; c++) cols.push({ id: `col_${c - r.startCol}`, name: String(sEval[addressOf(r.startRow, c)]?.display || sh.cells[addressOf(r.startRow, c)]?.value || columnLabel(c)), kind: c === r.startCol + 1 ? 'select' : 'text' });
      for (let row = r.startRow + 1; row <= r.endRow; row++) {
        const values = {}; cols.forEach((col, i) => { const a = addressOf(row, r.startCol + i); values[col.id] = sEval[a]?.display ?? sh.cells[a]?.value ?? ''; });
        rows.push({ id: `r${row}`, values });
      }
      const id = `tbl_${Date.now()}`;
      if (dispatch({ type: 'upsertTable', table: { id, name: tName.value.trim() || `Table ${Object.keys(b.tables || {}).length + 1}`, sheetId: sh.sheetId, range: `${r.start}:${r.end}`, primaryKey: cols[0].id, columns: cols, rows } })) { activeTableId = id; void refreshTablesStudio(); }
    })));
    $('tables-studio').append(head, body); tblRefs.select = sel; tblRefs.host = host; tblRefs.range = tRange; tblRefs.summary = createTableSummary(summaryControls, summaryHost, { onError });
    tblRefs.arrangement = createTableArrangement(arrangeControls, { onSearch: () => relView?.refresh(), onSave: view => dispatch({ type: 'upsertTable', table: { ...officeBook.tables[activeTableId], view } }) });
  })();

  (function buildDocumentsStudio() {
    const head = el('header', 'agentic-panel-tab-header'), body = el('div', 'agentic-panel-tab-body'), sel = selEl([], 'Document');
    sel.id = 'doc-select'; sel.addEventListener('change', () => { activeDocId = sel.value; refreshDocumentsStudio(); });
    const actions = el('div', 'agentic-dashboard-actions');
    actions.append(
      ctrlBtn('+ Document', () => { const b = ensureOffice(), id = `doc_${Date.now()}`; if (dispatch({ type: 'upsertDocument', document: { id, title: `Memo ${Object.keys(b.documents || {}).length + 1}`, markdown: '# Executive Memo\n\nBound value: {{A1}}\n\n## Highlights\n- Live workbook calculation' } })) { activeDocId = id; refreshDocumentsStudio(); } }),
      ctrlBtn('Export .docx', () => { const b = ensureOffice(), doc = b.documents?.[activeDocId]; if (doc) downloadBlob(exportDocumentDocx(doc, b, evalCache), `${slugify(doc.title)}.docx`, DOCX_MIME); }),
    );
    head.append(el('h2', 'agentic-panel-section-title', 'Live-Bound Documents'), sel, actions);
    const outline = el('nav', 'agentic-dashboard-actions'); outline.setAttribute('aria-label', 'Document outline');
    const preview = el('article', 'agentic-dashboard-card'); preview.id = 'doc-preview';
    const editor = el('textarea', 'agentic-form-control'); editor.id = 'doc-editor'; editor.rows = 6; editor.setAttribute('aria-label', 'Document markdown');
    editor.addEventListener('change', () => { const b = ensureOffice(), doc = b.documents?.[activeDocId]; if (doc) dispatch({ type: 'upsertDocument', document: { ...doc, markdown: editor.value } }); });
    const fq = inpEl('Find in document…', 'Find in document'), fr = inpEl('Replace with…', 'Replace in document');
    const cmtIn = inpEl('Add document comment…', 'Document comment'), cmtList = el('ul', 'agentic-collection'); cmtList.dataset.layout = 'list';
    body.append(
      outline, preview, editor,
      cardEl('Document Find & Replace', fq, fr, ctrlBtn('Replace in doc', () => { const b = ensureOffice(), doc = b.documents?.[activeDocId]; if (doc && fq.value) dispatch({ type: 'findReplace', documentId: activeDocId, query: fq.value, replacement: fr.value }); })),
      cardEl('Document Comments', cmtIn, ctrlBtn('Comment on doc', () => { const b = ensureOffice(), id = activeDocId || Object.keys(b.documents || {})[0] || 'memo'; if (cmtIn.value.trim() && dispatch({ type: 'addComment', targetId: `doc:${id}`, targetKind: 'document', author: 'Reviewer', text: cmtIn.value.trim() })) cmtIn.value = ''; }), cmtList),
    );
    $('documents-studio').append(head, body);
    docRefs.select = sel; docRefs.outline = outline; docRefs.preview = preview; docRefs.editor = editor; docRefs.cmtList = cmtList;
  })();

  (function buildSlidesStudio() {
    const head = el('header', 'agentic-panel-tab-header'), body = el('div', 'agentic-panel-tab-body'), sel = selEl([], 'Presentation deck');
    sel.id = 'deck-select'; sel.addEventListener('change', () => { activeDeckId = sel.value; activeSlideIdx = 0; refreshSlidesStudio(); });
    const nav = el('div', 'agentic-dashboard-actions'), counter = el('output', 'agentic-icon-badge', 'Slide 1 / 1'); counter.id = 'slide-counter';
    nav.append(
      ctrlBtn('Previous slide', () => { activeSlideIdx = Math.max(0, activeSlideIdx - 1); refreshSlidesStudio(); }),
      counter,
      ctrlBtn('Next slide', () => { const s = officeBook?.presentations?.[activeDeckId]?.slides || []; activeSlideIdx = Math.min(Math.max(0, s.length - 1), activeSlideIdx + 1); refreshSlidesStudio(); }),
      ctrlBtn('+ Slide', () => { const b = ensureOffice(), d = b.presentations?.[activeDeckId]; if (!d) return; const n = (d.slides?.length || 0) + 1, slides = [...(d.slides || []), { id: `slide_${n}`, layout: 'content', title: `Slide ${n}`, elements: [{ id: `s${n}_title`, kind: 'heading', x: 56, y: 48, width: 848, height: 68, fontSize: 28, text: `Slide ${n}` }, { id: `s${n}_body`, kind: 'body', x: 56, y: 140, width: 848, height: 320, fontSize: 18, text: '• Bound metric: {{A1}}' }], speakerNotes: '' }]; if (dispatch({ type: 'upsertPresentation', presentation: { ...d, slides } })) { activeSlideIdx = slides.length - 1; refreshSlidesStudio(); } }),
      ctrlBtn('Export .pptx', () => { const b = ensureOffice(), d = b.presentations?.[activeDeckId]; if (d) downloadBlob(exportPresentationPptx(d, b, evalCache), `${slugify(d.title)}.pptx`, PPTX_MIME); }),
    );
    head.append(el('h2', 'agentic-panel-section-title', 'Presentation Studio'), sel, nav);
    const viewport = el('figure', 'agentic-dashboard-card'); viewport.id = 'slide-viewport'; viewport.setAttribute('aria-label', 'Slide stage');
    const lintBox = el('section', 'agentic-dashboard-card'); lintBox.id = 'slide-lint-report'; lintBox.setAttribute('aria-label', 'Slide layout lint');
    const sEdit = el('textarea', 'agentic-form-control'); sEdit.id = 'slide-editor'; sEdit.rows = 4; sEdit.setAttribute('aria-label', 'Slide body markdown');
    const sNotes = el('textarea', 'agentic-form-control'); sNotes.id = 'slide-notes'; sNotes.rows = 2; sNotes.placeholder = 'Speaker notes…'; sNotes.setAttribute('aria-label', 'Speaker notes');
    const saveSlide = () => {
      const b = ensureOffice(), d = b.presentations?.[activeDeckId], cur = d?.slides?.[activeSlideIdx]; if (!cur) return;
      const bodyIdx = (cur.elements || []).findIndex(e => e.kind !== 'heading');
      const elements = cur.elements ? cur.elements.map((e, j) => j === bodyIdx ? { ...e, text: sEdit.value } : e) : undefined;
      dispatch({ type: 'upsertPresentation', presentation: { ...d, slides: d.slides.map((s, i) => i === activeSlideIdx ? { ...s, ...(elements ? { elements } : { body: sEdit.value }), speakerNotes: sNotes.value } : s) } });
    };
    sEdit.addEventListener('change', saveSlide); sNotes.addEventListener('change', saveSlide);
    body.append(viewport, lintBox, sEdit, sNotes); $('slides-studio').append(head, body);
    slideRefs.select = sel; slideRefs.counter = counter; slideRefs.viewport = viewport; slideRefs.lint = lintBox; slideRefs.editor = sEdit; slideRefs.notes = sNotes;
  })();

  (function buildFacadeStudio() {
    const sel = selEl((facade.OFFICE_TOOLS || []).map(t => [t.name, `${t.name} — ${t.description || ''}`]), 'Facade WebMCP tool');
    const argsIn = inpEl('{}', 'Tool JSON arguments'), out = el('output', 'agentic-dashboard-observation', 'Facade ready'); argsIn.value = '{}';
    $('facade-studio').append(cardEl('Headless Facade & WebMCP Tool Runner', sel, argsIn, ctrlBtn('Run tool', () => {
      try { ensureOffice(); syncingFacade = true; let res; try { res = facade.invokeTool(sel.value, JSON.parse(argsIn.value || '{}')); officeBook = facadeSnap || officeBook; } finally { syncingFacade = false; } evalCache = evaluateOfficeWorkbook(officeBook); out.textContent = JSON.stringify(res).slice(0, 240); onOfficeChanged(); }
      catch (err) { out.textContent = `Error: ${err.message}`; }
    }), out));
  })();

  function renderCommentsList(ul, threads) {
    ul.replaceChildren();
    for (const th of threads) {
      const li = el('li', 'agentic-collection-item'); li.dataset.layout = 'list';
      li.append(el('strong', '', `${th.author || 'User'}${th.resolved ? ' (Resolved)' : ''}: `), el('span', '', th.text || ''), ' ', ctrlBtn(th.resolved ? 'Reopen' : 'Resolve', () => dispatch({ type: 'resolveComment', threadId: th.id, resolved: !th.resolved })));
      for (const r of th.replies || []) li.append(el('p', 'agentic-dashboard-observation', `↳ ${r.author}: ${r.text}`));
      ul.append(li);
    }
  }

  async function refreshTablesStudio() {
    const tables = officeBook?.tables || {}, ids = Object.keys(tables);
    tblRefs.select.replaceChildren(...ids.map(id => { const o = el('option', '', tables[id].name || id); o.value = id; return o; }));
    if (!ids.includes(activeTableId)) activeTableId = ids[0] ?? null;
    if (activeTableId) tblRefs.select.value = activeTableId;
    tblRefs.range.placeholder = `Range (${rangeNotation()})`;
    relViewLoading ??= mountRelationalTableView(tblRefs.host, { arrange: tblRefs.arrangement.arrange, onTable: table => { tblRefs.calendar.hidden = !table?.hasDates; tblRefs.summary.update(table); } });
    relView = await relViewLoading;
    relView.update(activeTableId ? tables[activeTableId] : null, tables);
  }

  function refreshDocumentsStudio() {
    const docs = officeBook?.documents || {}, ids = Object.keys(docs);
    docRefs.select.replaceChildren(...ids.map(id => { const o = el('option', '', docs[id].title || id); o.value = id; return o; }));
    if (!ids.includes(activeDocId)) activeDocId = ids[0] ?? null;
    if (activeDocId) docRefs.select.value = activeDocId;
    const doc = activeDocId ? docs[activeDocId] : null;
    if (!doc) { docRefs.outline.replaceChildren(); docRefs.preview.textContent = 'Load office suite or create a document to bind live workbook cells.'; docRefs.editor.value = ''; docRefs.cmtList.replaceChildren(); return; }
    const renderedMd = bindLiveTokens(doc.markdown || '', officeBook, evalCache);
    if (document.activeElement !== docRefs.editor) docRefs.editor.value = doc.markdown || '';
    renderMarkdownDom(docRefs.preview, renderedMd);
    docRefs.outline.replaceChildren(...extractHeadings(renderedMd).map(h => ctrlBtn(`H${h.level} ${h.text}`, () => document.getElementById(h.slug)?.scrollIntoView({ block: 'nearest' }))));
    renderCommentsList(docRefs.cmtList, (officeBook.comments || []).filter(c => c.targetId === `doc:${activeDocId}` || c.targetKind === 'document'));
  }

  function refreshSlidesStudio() {
    const decks = officeBook?.presentations || {}, ids = Object.keys(decks);
    slideRefs.select.replaceChildren(...ids.map(id => { const o = el('option', '', decks[id].title || id); o.value = id; return o; }));
    if (!ids.includes(activeDeckId)) activeDeckId = ids[0] ?? null;
    if (activeDeckId) slideRefs.select.value = activeDeckId;
    const deck = activeDeckId ? decks[activeDeckId] : null;
    if (!deck) { slideRefs.counter.textContent = 'Slide 0 / 0'; slideRefs.viewport.replaceChildren(); slideRefs.lint.textContent = 'Load office suite to preview presentation slides.'; return; }
    const lint = lintPresentationDeck(deck, officeBook, evalCache), slides = lint.slides || [];
    if (!slides.length) { slideRefs.counter.textContent = 'Slide 0 / 0'; slideRefs.viewport.replaceChildren(); return; }
    activeSlideIdx = Math.max(0, Math.min(slides.length - 1, activeSlideIdx));
    slideRefs.counter.textContent = `Slide ${activeSlideIdx + 1} / ${slides.length}`;
    const rawSlide = deck.slides?.[activeSlideIdx] || slides[activeSlideIdx];
    renderSlideStageSvg(slideRefs.viewport, rawSlide, slides[activeSlideIdx], s => bindLiveTokens(String(s || ''), officeBook, evalCache), activeSlideIdx, slides.length);
    const rawBody = rawSlide.elements?.find(e => e.kind !== 'heading')?.text ?? rawSlide.body ?? '';
    if (document.activeElement !== slideRefs.editor) slideRefs.editor.value = rawBody;
    if (document.activeElement !== slideRefs.notes) slideRefs.notes.value = rawSlide.speakerNotes ?? '';
    slideRefs.lint.replaceChildren(
      el('strong', '', lint.findings.length ? `Slide Layout Lint: ${lint.findings.length} finding(s)` : `Slide Layout Lint: Pass · 0 findings across ${slides.length} slides`),
      ...lint.findings.map(f => el('p', 'agentic-dashboard-observation', `[Slide ${(f.slideIndex ?? 0) + 1} · ${f.code}] ${f.message}`)),
    );
  }

  const panes = createGridPanes($('grid-body').closest('table'), { limits: COLUMN_WIDTH, onError, onWidth: (column, width) => dispatch({ type: 'setColumnWidth', column, width }) });
  function showCharts(sheet) {
    const list = (sheet.charts || []).map(chart => ({ key: `${sheet.sheetId}:${chart.id}`, chart, ...chartSeries(officeBook, sheet.sheetId, chart, evalCache) }));
    if (!list.length && !charts) return;
    charts ??= createSheetCharts($('sheet-charts'), {
      onError, onChange: chart => dispatch({ type: 'upsertChart', chart }), onDelete: chartId => dispatch({ type: 'deleteChart', chartId }),
      onSelectSource: range => { const r = parseA1Range(range); setSelection(r.start, r.end, true); },
    });
    charts.update(list);
  }

  function updateRangeSummary(values, label) {
    const s = summarizeSelectionRange(values);
    $('selection-summary').textContent = `Selection ${label}: Count ${s.count} · Numeric ${s.numericCount} · Sum ${fmtStat(s.sum)} · Avg ${fmtStat(s.average)} · Min ${fmtStat(s.min)} · Max ${fmtStat(s.max)}`;
  }

  function syncBarControls(hasAnyBook, sheetList, currentId, frozen) {
    for (const id of ['sheet-select', 'add-sheet', 'duplicate-sheet', 'sheet-name-input', 'rename-sheet', 'toggle-freeze', 'defined-name-select', 'defined-name-input', 'define-name-btn']) $(id).disabled = !hasAnyBook;
    $('toggle-freeze').setAttribute('aria-pressed', String(Boolean(frozen)));
    const tabsHost = $('sheet-tabs'), selHost = $('sheet-select');
    tabsHost.replaceChildren(); selHost.replaceChildren();
    for (const sh of sheetList) {
      const btn = el('button', '', sh.name); btn.type = 'button'; btn.setAttribute('aria-pressed', String(sh.sheetId === currentId));
      btn.addEventListener('click', () => { if (officeBook && sh.sheetId !== currentId && dispatch({ type: 'setActiveSheet', sheetId: sh.sheetId })) setSelection('A1', 'A1', false); });
      tabsHost.append(btn);
      const opt = el('option', '', sh.name); opt.value = sh.sheetId; selHost.append(opt);
    }
    if (currentId) selHost.value = currentId;
    if (document.activeElement !== $('sheet-name-input')) $('sheet-name-input').value = sheetList.find(s => s.sheetId === currentId)?.name || '';
    const dnSel = $('defined-name-select'); dnSel.replaceChildren(el('option', '', 'Defined names…')); dnSel.firstChild.value = '';
    for (const [name, ref] of Object.entries(officeBook?.namedRanges || {})) { const o = el('option', '', `${name} (${officeBook.sheets[ref.sheetId]?.name || ref.sheetId}!${ref.range})`); o.value = name; dnSel.append(o); }
  }

  return {
    isActive: () => Boolean(officeBook),
    getBook: () => officeBook,
    activeSheet: () => officeBook ? officeBook.sheets[officeBook.activeSheetId] : null,
    reset() { officeBook = null; evalCache = null; sheetView = null; charts?.update([]); if ($('column-head').rows.length) panes.update(null); },
    inspectDraft(source, caret, bounds) {
      const info = inspectOfficeFormulaDraft(source, caret, bounds);
      return { references: info.references.filter(r => !r.sheet), functionMeta: info.functionMeta || officeByName.get(info.functionName) || null };
    },
    open: book => setOfficeWorkbook(createOfficeWorkbook(book), 'A1', 'A1'),
    snapshot: () => facade.getActiveWorkbook().save(),
    canUndo: () => Boolean(officeBook?.undoStack?.length), canRedo: () => Boolean(officeBook?.redoStack?.length),
    undo: () => stepHistory('undo'), redo: () => stepHistory('redo'),
    applyChanges: changes => dispatch({ type: 'setCells', sheetId: officeBook.activeSheetId, changes }),
    moveRange: (range, to) => dispatch({ type: 'moveRange', sheetId: officeBook.activeSheetId, range, to }),
    gridSource() { const { sheetId, cells, styles } = officeBook.sheets[officeBook.activeSheetId]; return { sheetId, cells, styles, display: address => sheetView?.cells[address]?.display ?? '' }; },
    /** Where an address is shown: its merge's first cell, or null when a filter hides the row. */
    landing: address => !officeBook || !sheetView ? address : sheetView.hiddenRows.includes(coordinate(address).row) ? null : sheetView.mergedHidden[address] ?? address,
    exportSnapshot: () => JSON.stringify(facade.getActiveWorkbook().save(), null, 2),
    canImport: data => data?.contract === OFFICE_CONTRACT,
    importSnapshot(data, clone) {
      const next = structuredClone(data); next.undoStack = []; next.redoStack = []; next.revision = clone ? 1 : (officeBook?.revision ?? 0) + 1;
      if (clone) next.workbookId = crypto.randomUUID();
      setOfficeWorkbook(next, 'A1', 'A1');
    },
    activeRecordProjection() {
      if (!officeBook) return { cells: {}, results: {}, links: [] };
      const sh = officeBook.sheets[officeBook.activeSheetId]; evalCache ??= evaluateOfficeWorkbook(officeBook);
      const sheetRes = evalCache.sheets?.[sh.sheetId] || {}, links = [];
      for (const [addr, st] of Object.entries(sheetRes)) for (const dep of st.links || []) if (!dep.includes('!')) links.push({ source: addr, target: dep });
      return { cells: sh.cells || {}, results: sheetRes, links };
    },
    syncV1State(v1Book, results, { selected, rangeEnd }) {
      syncBarControls(Boolean(v1Book), v1Book ? [{ sheetId: v1Book.sheetId, name: v1Book.name || 'Worksheet 1' }] : [], v1Book?.sheetId ?? '', false);
      const r = v1Book && parseA1Range(`${selected}:${rangeEnd}`, { rows: Math.max(v1Book.rows + 1, 2), columns: Math.max(v1Book.columns + 1, 2) });
      updateRangeSummary(r ? r.addresses.map(a => results[a] ?? v1Book.cells[a]?.value ?? null) : [], selected === rangeEnd ? selected : `${r?.start || selected}:${r?.end || rangeEnd}`);
    },
    renderGrid(cellsMap, { selected, rangeEnd }) {
      const sh = officeBook.sheets[officeBook.activeSheetId];
      evalCache ??= evaluateOfficeWorkbook(officeBook);
      const view = sheetView = evaluateSheetView(officeBook, sh.sheetId, evalCache), sheetRes = evalCache.sheets?.[sh.sheetId] || {};
      const mergeMaster = new Map(view.merges.map(m => [m.start, m]));
      const hiddenRows = new Set(view.hiddenRows || []);
      [...$('grid-body').rows].forEach((tr, rIdx) => {
        tr.hidden = hiddenRows.has(rIdx);
        if (tr.firstElementChild) { if (sh.freezeRows > 0 && rIdx === sh.freezeRows - 1) tr.firstElementChild.dataset.frozenBlock = 'true'; else delete tr.firstElementChild.dataset.frozenBlock; }
      });
      for (const [address, td] of cellsMap) {
        const pos = coordinate(address), span = mergeMaster.get(address), cell = sh.cells?.[address], res = sheetRes[address], vCell = view.cells?.[address] || {}, st = sh.styles?.[address] || {};
        td.hidden = Boolean(view.mergedHidden?.[address]); td.colSpan = span?.colSpan ?? 1; td.rowSpan = span?.rowSpan ?? 1;
        if (!span) { td.removeAttribute('colspan'); td.removeAttribute('rowspan'); }
        const spark = vCell.sparkline, formatted = vCell.display ?? (res?.value != null ? formatCellValue(res.value, st.numfmt || 'general') : '');
        const badge = vCell.note || vCell.commentsCount ? ' ▴' : '';
        td.replaceChildren();
        if (spark) td.append(buildSparklineSvg(spark.values, spark.kind));
        else if (vCell.hyperlink?.url && /^https?:|^mailto:/i.test(vCell.hyperlink.url)) {
          const link = el('a', '', (vCell.hyperlink.label || formatted || vCell.hyperlink.url) + badge);
          link.href = vCell.hyperlink.url; link.target = '_blank'; link.rel = 'noopener noreferrer'; td.append(link);
        } else {
          td.append(formatted + badge);
          if (vCell.barRatio !== undefined) { const bar = svgEl('svg', { viewBox: '0 0 100 6', 'aria-hidden': 'true' }); bar.append(svgEl('rect', { x: 0, y: 1, width: Math.max(2, Math.round(vCell.barRatio * 100)), height: 4, rx: 2, fill: 'currentColor' })); td.append(bar); }
        }
        const invalidMsg = vCell.validationError?.message || null, align = st.align === 'left' ? 'start' : st.align === 'right' ? 'end' : st.align;
        td.dataset.kind = cell?.type ?? 'empty';
        for (const k of ['bold', 'italic', 'underline', 'strike', 'wrap']) { if (st[k]) td.dataset[k] = 'true'; else delete td.dataset[k]; }
        if (align) td.dataset.align = align; else delete td.dataset.align;
        if (res?.error) td.dataset.error = res.error; else delete td.dataset.error;
        if (invalidMsg) { td.dataset.invalid = 'true'; td.setAttribute('aria-invalid', 'true'); } else { delete td.dataset.invalid; td.removeAttribute('aria-invalid'); }
        if (vCell.tone) td.dataset.tone = vCell.tone; else delete td.dataset.tone;
        if (sh.freezeRows > 0 && pos.row === sh.freezeRows - 1) td.dataset.frozenBlock = 'true'; else delete td.dataset.frozenBlock;
        if (sh.freezeColumns > 0 && pos.column === sh.freezeColumns - 1) td.dataset.frozenInline = 'true'; else delete td.dataset.frozenInline;
        td.title = [invalidMsg && `Invalid: ${invalidMsg}`, vCell.note && `Note: ${vCell.note}`, res?.error ? `${res.error}: ${cell?.value}` : formatted].filter(Boolean).join(' · ');
        td.setAttribute('aria-label', `${address}, ${spark ? `${spark.kind} sparkline` : formatted || 'empty'}${cell?.type === 'formula' ? `, formula ${cell.value}` : ''}`);
      }
      syncBarControls(true, officeBook.sheetOrder.map(id => officeBook.sheets[id]).filter(s => s && !s.hidden), sh.sheetId, (sh.freezeRows || 0) > 0 || (sh.freezeColumns || 0) > 0);
      this.renderSelection(cellsMap, { selected, rangeEnd });
      panes.update({ rows: sh.freezeRows, columns: sh.freezeColumns, widths: sh.columnWidths });
      showCharts(sh);
      void refreshTablesStudio(); refreshDocumentsStudio(); refreshSlidesStudio();
    },
    /** Moving the selection repaints only the range, its summary and the panel fields that describe it. */
    renderSelection(cellsMap, { selected, rangeEnd }) {
      const sh = officeBook.sheets[officeBook.activeSheetId], sheetRes = evalCache?.sheets?.[sh.sheetId] || {};
      const rangeBox = parseA1Range(`${selected}:${rangeEnd}`), inRange = new Set(selected !== rangeEnd && rangeBox ? rangeBox.addresses : []);
      for (const address of rangeMarks) if (!inRange.has(address)) delete cellsMap.get(address)?.dataset.inRange;
      for (const address of inRange) { const td = cellsMap.get(address); if (td) td.dataset.inRange = 'true'; }
      rangeMarks = inRange;
      updateRangeSummary((rangeBox ? rangeBox.addresses : [selected]).map(a => sheetRes[a] ?? sh.cells?.[a]?.value ?? null), selected === rangeEnd ? selected : `${rangeBox.start}:${rangeBox.end}`);
      if (fmtRefs.numSel) fmtRefs.numSel.value = sh.styles?.[selected]?.numfmt || 'general';
      if (fmtRefs.alignSel) fmtRefs.alignSel.value = sh.styles?.[selected]?.align || 'start';
      if (fmtRefs.ruleSummary) fmtRefs.ruleSummary.textContent = `${Object.keys(sh.validations || {}).length} validation rule(s) · ${(sh.conditionalRules || []).length} conditional rule(s) on ${sh.name}`;
      if (fmtRefs.cmtList) renderCommentsList(fmtRefs.cmtList, (officeBook.comments || []).filter(c => c.targetId === `${sh.sheetId}!${selected}` || c.targetId === `${sh.name}!${selected}`));
    },
    onTabVisible(key) { if (key === 'tables') void refreshTablesStudio(); else if (key === 'documents') refreshDocumentsStudio(); else if (key === 'slides') refreshSlidesStudio(); },
    statusText: (dirty, selected) => `${officeBook.name} · ${officeBook.sheets[officeBook.activeSheetId].name} (${officeBook.sheetOrder.length} sheets) · revision ${officeBook.revision}${dirty ? ` · editor has an unsaved draft for ${selected}` : ''}`,
    cellInputValue: address => inputOf(officeBook?.sheets[officeBook.activeSheetId]?.cells?.[address]),
    cellKindText: address => { const c = officeBook?.sheets[officeBook.activeSheetId]?.cells?.[address]; return c ? `${c.type} cell` : 'Empty cell'; },
  };
}
