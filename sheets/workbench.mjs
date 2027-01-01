import { STARTER_GRID, addressOf, coordinate, inputOf, textOnFill } from './schema.mjs';
import { listFunctions } from './core.mjs';
import { OFFICE_CONTRACT, OFFICE_LIMITS, evaluateOfficeWorkbook, inspectOfficeFormulaDraft, listOfficeFunctions, parseA1Range, parseOfficeCell, summarizeSelectionRange } from './formula-engine.mjs';
import { COLUMN_WIDTH, bindLiveTokens, columnsToFit, chartSeries, createOfficeWorkbook, createRichSampleOfficeWorkbook, evaluateSheetView, formatCellValue, upgradeV1ToOffice, tableFromRange } from './workbook-model.mjs';
import { createWorkbookFacade } from './facade.mjs';
import { openArchive, CSV_MIME, DOCX_MIME, XLSX_MIME, exportDocumentDocx, exportSheetCsv, exportWorkbookXlsx, importSheetCsv, importWorkbookXlsx } from './exchange.mjs';
import { mountRelationalTableView } from './record-views.mjs';
import { createSheetCharts } from './sheet-charts.mjs';
import { createTableSummary } from './table-summary.mjs';
import { createTableArrangement } from './table-view.mjs';
import { createGridPanes } from './grid-panes.mjs';
import { showStyle } from './grid-tools.mjs';
import { bindContextMenu } from './command-menu.js';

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

export function createOfficeWorkbench({ $, getSelection, setSelection, getV1Workbook, onBeforeEnterOffice, onOfficeChanged, onError, onSheetDrawn, onSelectionDrawn, insertIntoEditor, runCommand }) {
  let officeBook = null, evalCache = null, lastError = null, refreshComments = () => {}, syncingFacade = false, facadeSnap = null, sheetView = null, rangeMarks = new Set(), charts = null;
  let activeTableId = null, activeDocId = null, activeDeckId = null, activeSlideIdx = 0, relView = null, relViewLoading = null, slideTools = null, slidesLoading = null;
  const facade = createWorkbookFacade(createOfficeWorkbook({ name: 'Agentic Office Workbook' }), {
    layoutPresentation: (deck, book) => slideTools?.layoutPresentation(deck, book),
    onChange(nextBook) { facadeSnap = nextBook; if (!syncingFacade && officeBook) { officeBook = nextBook; evalCache = evaluateOfficeWorkbook(officeBook); onOfficeChanged(); } },
  });
  globalThis.__agenticSheetsFacade = facade;
  let stopReview;
  facade.onCommandExecuted(() => stopReview?.());
  globalThis.addEventListener?.('pagehide', () => stopReview?.());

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
  /** A small v1 sheet gets the usual grid once it becomes an office worksheet. */
  const roomy = book => { for (const sheet of Object.values(book.sheets)) { sheet.rows = Math.max(sheet.rows, STARTER_GRID.rows); sheet.columns = Math.max(sheet.columns, STARTER_GRID.columns); } return book; };
  const ensureOffice = () => { if (!officeBook) { const v1 = getV1Workbook(); setOfficeWorkbook(v1 ? roomy(upgradeV1ToOffice(v1)) : createOfficeWorkbook({ name: 'Office workbook' })); } return officeBook; };
  function dispatch(cmd) {
    try {
      ensureOffice(); syncingFacade = true; let res;
      try { res = facade.executeCommand(cmd); officeBook = facadeSnap || res; } finally { syncingFacade = false; }
      if (res?.cancelled) return false;
      lastError = null; evalCache = evaluateOfficeWorkbook(officeBook); onOfficeChanged(cmd.type); return true;
    } catch (err) { lastError = err; onError(err); return false; }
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
  $('add-sheet').addEventListener('click', () => { ensureOffice(); dispatch({ type: 'addSheet' }); });

  // 3. Multi-modal studio tabs
  const docRefs = {}, slideRefs = {}, tblRefs = {};
  const rangeNotation = () => { const { selected, rangeEnd } = getSelection(); const r = selected !== rangeEnd && parseA1Range(`${selected}:${rangeEnd}`); return r ? `${r.start}:${r.end}` : selected; };

  /** Open a file from another app in place of this workbook. Undo brings the old one back. */
  const filePicker = el('input'); filePicker.type = 'file'; filePicker.hidden = true; filePicker.accept = `.xlsx,.csv,${CSV_MIME},${XLSX_MIME}`; filePicker.id = 'workbook-file'; filePicker.setAttribute('aria-label', 'Open XLSX or CSV'); $('workbook-actions').append(filePicker);
  $('open-file').addEventListener('click', () => filePicker.click());
  filePicker.addEventListener('change', async () => {
    const f = filePicker.files?.[0]; if (!f) return;
    try {
      let skipped = 0, dropped = []; const onSkipped = count => { skipped = count; }, onDropped = list => { dropped = list; };
      if (f.name.toLowerCase().endsWith('.csv')) setOfficeWorkbook(importSheetCsv(await f.text(), { workbook: officeBook, sheetName: f.name.replace(/\.csv$/i, ''), onSkipped }), 'A1', 'A1');
      else setOfficeWorkbook(importWorkbookXlsx(await openArchive(new Uint8Array(await f.arrayBuffer())), { name: f.name.replace(/\.xlsx$/i, ''), onSkipped, onDropped }), 'A1', 'A1');
      onError([skipped && `${skipped} cells past ${OFFICE_LIMITS.rows} rows or ${OFFICE_LIMITS.columns} columns were not imported.`, dropped.length && `Not kept from this file: ${dropped.join(', ')}.`].filter(Boolean).join(' ') || null);
    } catch (err) { onError(err); } finally { filePicker.value = ''; }
  });
  $('save-xlsx').addEventListener('click', () => { const b = ensureOffice(); let dropped = []; downloadBlob(exportWorkbookXlsx(b, { onDropped: list => { dropped = list; } }), `${slugify(b.name)}.xlsx`, XLSX_MIME); onError(dropped.length ? `Not in the .xlsx file: ${dropped.join(', ')}. Save the workbook itself to keep them.` : null); });
  $('save-csv').addEventListener('click', () => { const b = ensureOffice(); downloadBlob(exportSheetCsv(b, b.activeSheetId), `${slugify(b.sheets[b.activeSheetId].name)}.csv`, CSV_MIME); });

  (function buildCommentsAndSharing() {
    const list = el('ul', 'agentic-collection'), ioBtns = el('div', 'agentic-dashboard-actions'); list.dataset.layout = 'list';
    const mc = globalThis.navigator?.modelContext ?? globalThis.document?.modelContext;
    if (typeof mc?.registerTool === 'function' && typeof AbortController === 'function') {
      const label = 'Share selected values and formulas for read-only review';
      const toggle = ctrlBtn(label, () => {
        if (stopReview) { stopReview(); return; }
        const access = new AbortController();
        try {
          const b = ensureOffice(), { workbookId, revision, activeSheetId: sheetId } = b, range = rangeNotation();
          const review = facade.openReview({ workbookId, revision, sheetId, range });
          stopReview = () => {
            review.revoke();
            stopReview = undefined;
            toggle.textContent = label;
            access.abort();
          };
          for (const tool of review.tools) mc.registerTool(tool, { signal: access.signal });
          toggle.textContent = 'Stop sharing ' + b.sheets[sheetId].name + '!' + range + ' · revision ' + revision;
        } catch (err) { stopReview?.(); onError(err); }
      });
      ioBtns.append(toggle);
    }
    $('format-studio-body').prepend(cardEl('Comments on this cell', list, ctrlBtn('New comment', () => runCommand('comment'))), ...(ioBtns.childElementCount ? [cardEl('Share with a review tool', ioBtns)] : []));
    refreshComments = (sh, selected) => renderCommentsList(list, (officeBook.comments || []).filter(c => c.targetId === `${sh.sheetId}!${selected}` || c.targetId === `${sh.name}!${selected}`));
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
      const id = `tbl_${Date.now()}`;
      if (dispatch({ type: 'upsertTable', table: tableFromRange(b, sh.sheetId, `${r.start}:${r.end}`, { id, name: tName.value.trim() || `Table ${Object.keys(b.tables || {}).length + 1}` }, evalCache ?? undefined) })) { activeTableId = id; void refreshTablesStudio(); }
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
      ctrlBtn('Next slide', () => { activeSlideIdx += 1; refreshSlidesStudio(); }),
      ctrlBtn('+ Slide', () => { const b = ensureOffice(), d = b.presentations?.[activeDeckId]; if (!d) return; const n = (d.slides?.length || 0) + 1, slides = [...(d.slides || []), { id: `slide_${n}`, layout: 'content', title: `Slide ${n}`, elements: [{ id: `s${n}_title`, kind: 'heading', x: 56, y: 48, width: 848, height: 68, fontSize: 28, text: `Slide ${n}` }, { id: `s${n}_body`, kind: 'body', x: 56, y: 140, width: 848, height: 320, fontSize: 18, text: '• Bound metric: {{A1}}' }], speakerNotes: '' }]; if (dispatch({ type: 'upsertPresentation', presentation: { ...d, slides } })) { activeSlideIdx = slides.length - 1; refreshSlidesStudio(); } }),
      ctrlBtn('Export .pptx', () => { const b = ensureOffice(), d = b.presentations?.[activeDeckId]; if (d && slideTools) downloadBlob(slideTools.exportPresentationPptx(d, b, evalCache), `${slugify(d.title)}.pptx`, slideTools.PPTX_MIME); }),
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

  // Slides load with the first workbook that has a deck, so other workbooks never download them.
  function loadSlideTools() {
    slideRefs.lint.textContent = 'Loading slides…';
    return slidesLoading ??= import('./presentation.mjs').then(module => { slideTools = module; refreshSlidesStudio(); })
      .catch(() => { slidesLoading = null; slideRefs.lint.textContent = 'Slides could not load. Go online once, then open this tab again.'; });
  }

  function refreshSlidesStudio() {
    const decks = officeBook?.presentations || {}, ids = Object.keys(decks);
    slideRefs.select.replaceChildren(...ids.map(id => { const o = el('option', '', decks[id].title || id); o.value = id; return o; }));
    if (!ids.includes(activeDeckId)) activeDeckId = ids[0] ?? null;
    if (activeDeckId) slideRefs.select.value = activeDeckId;
    const deck = activeDeckId ? decks[activeDeckId] : null;
    if (!deck) { slideRefs.counter.textContent = 'Slide 0 / 0'; slideRefs.viewport.replaceChildren(); slideRefs.lint.textContent = 'Load office suite to preview presentation slides.'; return; }
    if (!slideTools) { void loadSlideTools(); return; }
    const lint = slideTools.layoutPresentation(deck, officeBook, evalCache), { slides } = lint;
    if (!slides.length) { slideRefs.counter.textContent = 'Slide 0 / 0'; slideRefs.viewport.replaceChildren(); return; }
    activeSlideIdx = Math.max(0, Math.min(slides.length - 1, activeSlideIdx));
    slideRefs.counter.textContent = `Slide ${activeSlideIdx + 1} / ${slides.length}`;
    const rawSlide = deck.slides?.[activeSlideIdx] || slides[activeSlideIdx];
    const stage = document.importNode(new DOMParser().parseFromString(slideTools.renderPresentationSlide(lint, activeSlideIdx), 'image/svg+xml').documentElement, true);
    stage.id = 'slide-stage-svg'; stage.removeAttribute('width'); stage.removeAttribute('height');
    slideRefs.viewport.replaceChildren(stage);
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
    $('selection-summary').textContent = `${label}: Count ${s.count}${s.numericCount ? ` · Sum ${fmtStat(s.sum)} · Average ${fmtStat(s.average)} · Min ${fmtStat(s.min)} · Max ${fmtStat(s.max)}` : ''}`;
  }

  let drawnTabs = '';
  function syncSheetTabs(sheets, currentId) {
    $('add-sheet').disabled = !currentId;
    for (const id of ['save-xlsx', 'save-csv']) $(id).disabled = !currentId;
    const key = JSON.stringify([currentId, sheets.map(sh => [sh.sheetId, sh.name, sh.tabColor])]); if (key === drawnTabs) return; drawnTabs = key;
    const tabs = $('sheet-tabs'), focused = tabs.contains(document.activeElement);
    tabs.replaceChildren(...sheets.map(sh => {
      const button = el('button', '', sh.name); button.type = 'button'; button.dataset.sheetId = sh.sheetId; button.setAttribute('aria-pressed', String(sh.sheetId === currentId)); button.title = `${sh.name}. Double-click to rename, or right-click for more.`;
      if (/^#[0-9a-f]{6}$/i.test(sh.tabColor ?? '')) button.style.boxShadow = `inset 0 -3px 0 ${sh.tabColor}`;
      button.addEventListener('click', () => openSheet(sh.sheetId)); button.addEventListener('dblclick', () => runCommand('sheet-rename'));
      return button;
    }));
    if (focused) tabs.querySelector('[aria-pressed="true"]')?.focus();
  }
  function openSheet(sheetId) { if (officeBook && officeBook.activeSheetId !== sheetId && dispatch({ type: 'setActiveSheet', sheetId })) setSelection('A1', 'A1', false); }
  bindContextMenu($('sheet-tabs'), event => {
    const sheetId = event.target.closest('[data-sheet-id]')?.dataset.sheetId; if (!sheetId || !officeBook) return null;
    openSheet(sheetId); const at = officeBook.sheetOrder.indexOf(sheetId);
    return { label: 'Worksheet commands', onSelect: runCommand, items: [{ id: 'sheet-rename', label: 'Rename…' }, { id: 'sheet-duplicate', label: 'Duplicate', icon: 'Copy' }, { id: 'sheet-color', label: 'Tab color…', icon: 'Palette' }, { separator: true }, { id: 'sheet-move', value: -1, label: 'Move left', disabled: at === 0 }, { id: 'sheet-move', value: 1, label: 'Move right', disabled: at === officeBook.sheetOrder.length - 1 }, { separator: true }, { id: 'sheet-hide', label: 'Hide' }, { id: 'sheet-show', label: 'Show hidden…' }, { id: 'sheet-delete', label: 'Delete…', icon: 'Trash2' }] };
  });

  return {
    isActive: () => Boolean(officeBook),
    getBook: () => officeBook,
    dispatch, ensure: ensureOffice, lastError: () => lastError, openSheet,
    fitColumns: () => Object.fromEntries(Object.entries(columnsToFit(officeBook, officeBook.activeSheetId, evalCache ?? undefined)).map(([column, size]) => [column, Math.max(COLUMN_WIDTH.min, Math.round(size * 7.5 + 12))])),
    hiddenRows: () => new Set(sheetView?.hiddenRows ?? []),
    makeTable(name, range) {
      const sh = officeBook.sheets[officeBook.activeSheetId], r = parseA1Range(range, sh), id = `tbl_${Date.now()}`, table = tableFromRange(officeBook, sh.sheetId, range, { id, name }, evalCache ?? undefined); if (!table) throw new Error('Select a heading row and at least one row of data.');
      const band = Array.from({ length: Math.floor((r.endRow - r.startRow) / 2) }, (_, i) => r.startRow + 2 + 2 * i).map(row => ({ type: 'setStyle', range: `${addressOf(row, r.startCol)}:${addressOf(row, r.endCol)}`, style: { fill: 'F2F2F2' } }));
      const made = dispatch({ type: 'batch', sheetId: sh.sheetId, commands: [{ type: 'setStyle', range: `${r.start}:${addressOf(r.startRow, r.endCol)}`, style: { bold: true, fill: 'DDEBF7', border: 'bottom:thin' } }, ...band, ...(sh.filter ? [] : [{ type: 'setFilter', range: `${r.start}:${r.end}`, predicates: {} }]), { type: 'upsertTable', table }] }); if (made) activeTableId = id; return made;
    },
    activeSheet: () => officeBook ? officeBook.sheets[officeBook.activeSheetId] : null,
    reset() { stopReview?.(); officeBook = null; evalCache = null; sheetView = null; charts?.update([]); if ($('column-head').rows.length) panes.update(null); },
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
    gridSource() { const { sheetId, cells, styles } = officeBook.sheets[officeBook.activeSheetId]; return { sheetId, cells, styles, display: address => sheetView?.cells[address]?.display ?? '', value: address => { const found = evalCache?.sheets[sheetId]?.[address]; return found?.error ? found.display : found?.value; } }; },
    /** Where an address is shown: its merge's first cell, or null in a hidden row or column. */
    landing: address => !officeBook || !sheetView ? address : sheetView.hiddenRows.includes(coordinate(address).row) || sheetView.hiddenColumns.includes(coordinate(address).column) ? null : sheetView.mergedHidden[address] ?? address,
    exportSnapshot: () => JSON.stringify(facade.getActiveWorkbook().save(), null, 2),
    canImport: data => data?.contract === OFFICE_CONTRACT,
    importSnapshot(data, clone) {
      const next = structuredClone(data); next.undoStack = []; next.redoStack = []; next.revision = clone ? 1 : (officeBook?.revision ?? 0) + 1;
      if (clone) next.workbookId = crypto.randomUUID();
      setOfficeWorkbook(createOfficeWorkbook(next), 'A1', 'A1');
    },
    activeRecordProjection() {
      if (!officeBook) return { cells: {}, results: {}, links: [] };
      const sh = officeBook.sheets[officeBook.activeSheetId]; evalCache ??= evaluateOfficeWorkbook(officeBook);
      const sheetRes = evalCache.sheets?.[sh.sheetId] || {}, links = [];
      for (const [addr, st] of Object.entries(sheetRes)) for (const dep of st.links || []) if (!dep.includes('!')) links.push({ source: addr, target: dep });
      return { cells: sh.cells || {}, results: sheetRes, links };
    },
    syncV1State(v1Book, results, { selected, rangeEnd }) {
      syncSheetTabs(v1Book ? [{ sheetId: v1Book.sheetId, name: v1Book.name || 'Worksheet 1' }] : [], v1Book?.sheetId ?? '');
      const r = v1Book && parseA1Range(`${selected}:${rangeEnd}`, { rows: Math.max(v1Book.rows + 1, 2), columns: Math.max(v1Book.columns + 1, 2) });
      updateRangeSummary(r ? r.addresses.map(a => results[a] ?? v1Book.cells[a]?.value ?? null) : [], selected === rangeEnd ? selected : `${r?.start || selected}:${r?.end || rangeEnd}`);
    },
    renderGrid(cellsMap, { selected, rangeEnd }) {
      const sh = officeBook.sheets[officeBook.activeSheetId];
      evalCache ??= evaluateOfficeWorkbook(officeBook);
      const view = sheetView = evaluateSheetView(officeBook, sh.sheetId, evalCache), sheetRes = evalCache.sheets?.[sh.sheetId] || {};
      const mergeMaster = new Map(view.merges.map(m => [m.start, m]));
      const hiddenRows = new Set(view.hiddenRows || []), hiddenColumns = new Set(view.hiddenColumns || []), visible = (from, count, hidden) => Array.from({ length: count }, (_, i) => from + i).filter(line => !hidden.has(line)).length || 1;
      [...$('grid-body').rows].forEach((tr, rIdx) => {
        tr.hidden = hiddenRows.has(rIdx);
        if (tr.firstElementChild) { if (sh.freezeRows > 0 && rIdx === sh.freezeRows - 1) tr.firstElementChild.dataset.frozenBlock = 'true'; else delete tr.firstElementChild.dataset.frozenBlock; }
      });
      for (const [address, td] of cellsMap) {
        const pos = coordinate(address), span = mergeMaster.get(address), cell = sh.cells?.[address], res = sheetRes[address], vCell = view.cells?.[address] || {}, st = sh.styles?.[address] || {};
        td.hidden = Boolean(view.mergedHidden?.[address]) || hiddenColumns.has(pos.column); td.colSpan = span ? visible(span.startCol, span.colSpan, hiddenColumns) : 1; td.rowSpan = span ? visible(span.startRow, span.rowSpan, hiddenRows) : 1;
        if (!span) { td.removeAttribute('colspan'); td.removeAttribute('rowspan'); }
        const spark = vCell.sparkline, formatted = sh.view.formulas && cell?.type === 'formula' ? cell.value : (vCell.icon ? `${vCell.icon} ` : '') + (vCell.display ?? (res?.value != null ? formatCellValue(res.value, st.numfmt || 'general') : ''));
        const badge = vCell.note || vCell.commentsCount ? ' ▴' : '';
        td.replaceChildren();
        if (spark) td.append(buildSparklineSvg(spark.values, spark.kind));
        else if (vCell.hyperlink?.url && /^https?:|^mailto:/i.test(vCell.hyperlink.url)) {
          const link = el('a', '', (vCell.hyperlink.label || formatted || vCell.hyperlink.url) + badge);
          link.href = vCell.hyperlink.url; link.target = '_blank'; link.rel = 'noopener noreferrer'; td.append(link);
        } else {
          if (st.rotate) { const turned = el('span', '', formatted + badge); turned.dataset.rotate = String([45, -45, 90, -90].reduce((best, angle) => Math.abs(angle - st.rotate) < Math.abs(best - st.rotate) ? angle : best)); td.append(turned); } else td.append(formatted + badge);
          if (vCell.barRatio !== undefined) { const bar = svgEl('svg', { viewBox: '0 0 100 6', 'aria-hidden': 'true' }); bar.append(svgEl('rect', { x: 0, y: 1, width: Math.max(2, Math.round(vCell.barRatio * 100)), height: 4, rx: 2, fill: 'currentColor' })); td.append(bar); }
        }
        const invalidMsg = vCell.validationError?.message || null, align = st.align === 'left' ? 'start' : st.align === 'right' ? 'end' : st.align;
        td.dataset.kind = cell?.type ?? 'empty';
        for (const k of ['bold', 'italic', 'underline', 'strike', 'wrap']) { if (st[k]) td.dataset[k] = 'true'; else delete td.dataset[k]; }
        // A formula that returns text reads from the start, like any other text.
        if (align) td.dataset.align = align; else if (cell?.type === 'formula' && typeof res?.value === 'string') td.dataset.align = 'start'; else delete td.dataset.align;
        // A fill from a file brings its own text colour, so it reads the same in a light or dark theme.
        const fill = vCell.scaleFill ?? (/^[0-9A-F]{6}$/i.test(st.fill ?? '') ? st.fill : null), ink = /^[0-9A-F]{6}$/i.test(st.color ?? '') ? st.color : null;
        td.style.backgroundColor = fill ? '#' + fill : ''; td.style.color = fill ? '#' + textOnFill(fill, ink) : ink ? `light-dark(#${ink}, color-mix(in oklab, #${ink} 45%, white))` : ''; showStyle(td, st);
        if (res?.error) td.dataset.error = res.error; else delete td.dataset.error;
        if (invalidMsg) { td.dataset.invalid = 'true'; td.setAttribute('aria-invalid', 'true'); } else { delete td.dataset.invalid; td.removeAttribute('aria-invalid'); }
        if (vCell.tone) td.dataset.tone = vCell.tone; else delete td.dataset.tone;
        if (sh.freezeRows > 0 && pos.row === sh.freezeRows - 1) td.dataset.frozenBlock = 'true'; else delete td.dataset.frozenBlock;
        if (sh.freezeColumns > 0 && pos.column === sh.freezeColumns - 1) td.dataset.frozenInline = 'true'; else delete td.dataset.frozenInline;
        td.title = [invalidMsg && `Invalid: ${invalidMsg}`, vCell.note && `Note: ${vCell.note}`, res?.error ? `${res.error}: ${cell?.value}` : formatted].filter(Boolean).join(' · ');
        td.setAttribute('aria-label', `${address}, ${spark ? `${spark.kind} sparkline` : formatted || 'empty'}${cell?.type === 'formula' ? `, formula ${cell.value}` : ''}`);
      }
      syncSheetTabs(officeBook.sheetOrder.map(id => officeBook.sheets[id]).filter(s => s && !s.hidden), sh.sheetId);
      onSheetDrawn?.(sh);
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
      refreshComments(sh, selected); onSelectionDrawn?.(sh, selected);
    },
    onTabVisible(key) { if (key === 'tables') void refreshTablesStudio(); else if (key === 'documents') refreshDocumentsStudio(); else if (key === 'slides') refreshSlidesStudio(); },
    statusText: (dirty, selected) => `${officeBook.name} · ${officeBook.sheets[officeBook.activeSheetId].name} (${officeBook.sheetOrder.length} sheets) · revision ${officeBook.revision}${dirty ? ` · editor has an unsaved draft for ${selected}` : ''}`,
    cellInputValue: address => inputOf(officeBook?.sheets[officeBook.activeSheetId]?.cells?.[address]),
    cellKindText: address => { const c = officeBook?.sheets[officeBook.activeSheetId]?.cells?.[address]; return c ? `${c.type} cell` : 'Empty cell'; },
  };
}
