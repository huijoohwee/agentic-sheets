// One native single-line draft field. The host owns the value and the commit decision.
export function mountInlineEditor(host, { value, label, describedBy, onInput, onCommit, onCancel }) {
  if (!label || typeof onInput !== 'function' || typeof onCommit !== 'function' || typeof onCancel !== 'function') {
    throw new TypeError('Inline editing requires a label and input, commit and cancel handlers');
  }
  if (host.hasAttribute('data-agentic-inline-editing')) throw new Error('This host already has an inline editor');
  const field = host.ownerDocument.createElement('input');
  field.type = 'text';
  field.className = 'agentic-inline-editor';
  field.value = value;
  field.autocomplete = 'off';
  field.autocapitalize = 'off';
  field.spellcheck = false;
  field.enterKeyHint = 'done';
  field.setAttribute('aria-label', label);
  if (describedBy) field.setAttribute('aria-describedby', describedBy);

  const listeners = new AbortController();
  const options = { signal: listeners.signal };
  let composing = false;
  field.addEventListener('compositionstart', () => { composing = true; }, options);
  field.addEventListener('compositionend', () => { composing = false; }, options);
  field.addEventListener('input', () => onInput(field.value), options);
  field.addEventListener('keydown', event => {
    if (composing || event.isComposing || event.keyCode === 229 || field.readOnly) return;
    if (event.key !== 'Enter' && event.key !== 'Escape') return;
    event.preventDefault();
    event.stopPropagation();
    if (event.key === 'Enter') onCommit();
    else onCancel();
  }, options);
  host.setAttribute('data-agentic-inline-editing', '');
  host.append(field);
  return {
    input: field,
    destroy() {
      if (listeners.signal.aborted) return;
      listeners.abort();
      field.remove();
      host.removeAttribute('data-agentic-inline-editing');
    },
  };
}

import { CONTRACT, LIMITS, calculate, calculateWithReferences, decodeSnapshot, encodeSnapshot, inspectFormulaDraft, listFunctions, sampleCells } from './core.mjs';
import { addressOf, columnLabel, coordinate, fitsGrid, parseInput, inputOf } from './schema.mjs';
import { listOfficeFunctions, parseA1Range, parseOfficeCell } from './formula-engine.mjs';
import { createSheetsStore } from './storage.mjs';
import { createOfficeWorkbench } from './workbench.mjs';
import { mountCommandRibbon } from './command-ribbon.js';
import { createZoomControl } from './zoom-control.js';
import { ribbonState, ribbonTabs, useFunctionCatalog, SHORTCUTS } from './ribbon.mjs';
import { createCommands } from './commands.mjs';
import { fillRange } from './fill-series.mjs';
import { createGridTools } from './grid-tools.mjs';
import { ZOOM } from './sheet-commands.mjs';
import { applyOfficeCommand, upgradeV1ToOffice } from './workbook-model.mjs';
import { bindGridEditing } from './grid-editing.mjs';
const $ = id => document.getElementById(id);
const store = createSheetsStore({ authorize: () => true }); // Local demo policy; not same-origin authentication.
let workbook = null, selected = 'A1', rangeEnd = 'A1', dirty = false, busy = true, imported = null, importGeneration = 0;
const cells = new Map();
let recordBrowser, recordLoad, inlineEditor = null, gridRows = 0, gridColumns = 0;
let panel = null, panelLoading = null, triggerSource = 'functions';
let officeVersion = null, saveQueued = false, saveNote = '', saveChain = Promise.resolve(), opening = false;
const history = { undo: [], redo: [] };
const recordHost = $('cell-records'), officeTrigger = $('open-office');
const formulaInput = $('cell-input'), referenceList = $('formula-references'), functionHelp = $('function-help'), functionsTrigger = $('open-functions');
const functionsByName = new Map(listFunctions().map(fn => [fn.name, fn]));
const uuid = () => crypto.randomUUID();
const error = value => { $('error').hidden = !value; $('error').textContent = value ? `${value.code ?? 'ERROR'}: ${value.message ?? value}` : ''; };
const code = text => { const element = document.createElement('code'); element.textContent = text; return element; };

const workbench = createOfficeWorkbench({
  $, getSelection: () => ({ selected, rangeEnd }),
  setSelection: (addr, end = addr, focus = false) => selectRange(addr, end, focus),
  getV1Workbook: () => workbook,
  onBeforeEnterOffice: () => { gridRows = 0; gridColumns = 0; },
  onOfficeChanged: change => { render(); if (change !== 'setActiveSheet') queueOfficeSave(); },
  onSheetDrawn: sheet => { gridTools.update(sheet); zoom.update(sheet.view.zoom ?? 100); }, onSelectionDrawn: sheet => { gridTools.select(sheet); drawRibbon(sheet); }, runCommand: (id, value) => runCommand(id, value),
  onError: error,
  insertIntoEditor(snippet) {
    if (!workbook && !workbench.isActive()) return;
    panel?.close(false); formulaInput.focus(); updateDraft(snippet);
    formulaInput.setSelectionRange(snippet.length, snippet.length);
  },
});

const grid = $('worksheet-grid'), colors = { 'fill-color': '#ffeb9c', 'font-color': '#c00000' };
let message = '';
const rangeText = () => { const r = parseA1Range(`${selected}:${rangeEnd}`); return r ? `${r.start}:${r.end}` : selected; };
const say = text => { message = text ?? ''; state(); };
/** Show a cell on any worksheet, or the place that a cell, range or defined name stands for. */
function goTo(sheetId, from, to = from) { workbench.openSheet(sheetId); selectRange(from, to, true); reveal(from); }
function goToText(text) {
  const book = workbench.ensure(), place = String(text).trim(), named = Object.entries(book.namedRanges).find(([name]) => name.toLowerCase() === place.toLowerCase())?.[1], bang = place.lastIndexOf('!');
  const owner = named ? book.sheets[named.sheetId] : bang < 0 ? book.sheets[book.activeSheetId] : Object.values(book.sheets).find(sheet => sheet.name.toLowerCase() === place.slice(0, bang).replace(/^'|'$/g, '').toLowerCase()), r = owner && parseA1Range(named?.range ?? place.slice(bang + 1).toUpperCase(), owner);
  if (!r) return false;
  goTo(owner.sheetId, r.start, r.end); return true;
}
/** Mark the cells a formula reads or feeds. Cells on other worksheets are named in the status bar. */
function trace(list, kind) {
  for (const cell of cells.values()) delete cell.dataset.agenticReference;
  if (!kind) { say(''); return; }
  const here = workbench.activeSheet().name, far = [];
  for (const key of list) { const bang = key.lastIndexOf('!'); if (key.slice(0, bang) !== here) far.push(key); else if (cells.has(key.slice(bang + 1))) cells.get(key.slice(bang + 1)).dataset.agenticReference = kind === 'precedents' ? '1' : '3'; }
  say(list.length ? `${list.length} ${list.length === 1 ? 'cell' : 'cells'} ${kind === 'precedents' ? 'read by' : 'using'} ${selected}${far.length ? `, including ${far.slice(0, 5).join(', ')}` : ''}.` : kind === 'precedents' ? `${selected} reads no other cells.` : `No formula uses ${selected}.`);
}
const commands = createCommands({
  book: () => workbench.ensure(), dispatch: command => workbench.dispatch(command), lastError: () => workbench.lastError(), preview: command => applyOfficeCommand(workbench.ensure(), command),
  selection: () => ({ selected, rangeEnd }), range: rangeText, select: (from, to) => { selectRange(from, to, true); reveal(from); }, goTo, goToText, trace, say, report: error, refresh: () => drawRibbon(workbench.activeSheet()),
  copy: cut => editing.copy(cut), paste: options => editing.paste(options), fill: direction => editing.fill(direction), edit: text => beginInlineEdit(text), insertText: text => beginInlineEdit(formulaInput.value + text),
  fitColumns: () => workbench.fitColumns(), makeTable: (name, range) => workbench.makeTable(name, range), remember(id, color) { colors[id] = color; }, browse: () => void browseCells(),
  chart(kind) { if (workbench.dispatch({ type: 'upsertChart', chart: { kind, range: rangeText() } })) $('sheet-charts').lastElementChild?.scrollIntoView({ block: 'nearest' }); },
  async openPanel(key) { if (key === 'functions') triggerSource = 'functions'; if (!panel) await ensureWorkbookPanel(key); else panel.open(key); },
  zoomToFit(r) { const frame = $('grid-section'), now = (workbench.activeSheet()?.view.zoom ?? 100) / 100, a = cells.get(r.start).getBoundingClientRect(), b = cells.get(r.end).getBoundingClientRect(); return Math.round(100 * now * Math.min(frame.clientWidth * 0.9 / (b.right - a.left), frame.clientHeight * 0.85 / (b.bottom - a.top))); },
  async print() { const { printSheet } = await import('./print.mjs'); printSheet(workbench.getBook(), workbench.activeSheet()); },
});
/** Hiding or filtering can take the selected cell away. The keyboard then goes on from the nearest cell that is shown. */
function keepVisible() {
  if (workbench.landing(selected) !== null) return;
  const { row, column } = coordinate(selected), reach = Math.max(gridRows, gridColumns);
  for (let step = 0; step <= reach; step++) for (const [r, c] of [[row, column + step], [row, column - step], [row + step, column], [row - step, column], [row + step, column + step]]) {
    if (r < 0 || c < 0 || r >= gridRows || c >= gridColumns) continue;
    const landed = workbench.landing(addressOf(r, c)); if (landed) { selectRange(landed, landed); return; }
  }
}
/** Save an open draft first, so a command never throws away what was typed. */
async function runCommand(id, value) {
  if (busy) return;
  if (dirty) { await commitDraft(); if (dirty) return; }
  message = ''; await commands.run(id, value); if (workbench.isActive() && !dirty) keepVisible();
  if (!document.querySelector('dialog[open]') && (document.activeElement === document.body || $('workbook-ribbon').contains(document.activeElement)) && !inlineEditor) cells.get(selected)?.focus({ preventScroll: true });
}
useFunctionCatalog(listOfficeFunctions);
const ribbon = mountCommandRibbon($('workbook-ribbon'), { label: 'Workbook', tabs: ribbonTabs($('workbook-actions')), activeKey: 'file', onCommand: (id, value) => void runCommand(id, value) }); ribbon.update(ribbonState({})); // the defaults, until a worksheet is drawn
const zoom = createZoomControl({ label: 'Worksheet zoom', ...ZOOM, onChange: value => void runCommand('zoom', value) });
$('status-bar').append(zoom.element);
const drawRibbon = sheet => ribbon.update({ ...ribbonState({ sheet, address: selected, painting: Boolean(commands.painting) }), ...Object.fromEntries(Object.entries(colors).map(([id, color]) => [id, { color }])) });
const gridTools = createGridTools({
  grid, body: $('grid-body'), cell: address => cells.get(address), isReady: () => !busy && Boolean(workbook || workbench.isActive()), selection: () => ({ selected, rangeEnd }), select: (from, to) => selectRange(from, to, true), sheet: () => workbench.activeSheet() ?? { cells: workbook?.cells ?? {}, filter: null, rowHeights: {} }, hiddenRows: () => workbench.hiddenRows(),
  run: (id, value) => void runCommand(id, value), dispatch: command => workbench.dispatch(command), selectLine: (axis, index) => axis === 'row' ? selectRange(addressOf(index, 0), addressOf(index, gridColumns - 1), true) : selectRange(addressOf(0, index), addressOf(gridRows - 1, index), true), fill: dragFill,
});
function dragFill(to) {
  const plan = fillRange(workbench.ensure().sheets[workbench.getBook().activeSheetId], { range: rangeText(), to });
  if (plan.changes.length && workbench.applyChanges(plan.changes)) { const r = parseA1Range(plan.range); selectRange(r.start, r.end, true); }
}
grid.addEventListener('mouseup', event => { if (commands.painting && event.button === 0) setTimeout(() => commands.paint(rangeText())); });
document.addEventListener('keydown', event => {
  const typing = ['INPUT', 'TEXTAREA', 'SELECT'].includes(document.activeElement?.tagName), command = event.ctrlKey || event.metaKey, id = SHORTCUTS[event.key.toLowerCase()];
  if (event.key === 'Escape' && commands.painting) commands.stopPainting();
  if (typing || event.defaultPrevented || document.querySelector('dialog[open]') || !(workbook || workbench.isActive())) return;
  if (command && !event.altKey && !event.shiftKey && id) { event.preventDefault(); void runCommand(id); } else if (event.altKey && !command && event.code === 'Equal') { event.preventDefault(); void runCommand('autosum'); }
});
const nameBox = $('name-box');
nameBox.addEventListener('focus', () => nameBox.select());
nameBox.addEventListener('blur', () => { nameBox.value = selected === rangeEnd ? selected : rangeText(); });
nameBox.addEventListener('keydown', event => {
  if (event.key === 'Escape') { event.preventDefault(); cells.get(selected)?.focus(); return; }
  if (event.key !== 'Enter' || event.isComposing) return;
  event.preventDefault(); const text = nameBox.value.trim(); if (!text || goToText(text)) return;
  // A new word names the selected cells, as the box shows a name only once it exists.
  if (workbench.dispatch({ type: 'setNamedRange', name: text, sheetId: workbench.getBook().activeSheetId, range: rangeText() })) { say(`${text} now names ${rangeText()}.`); cells.get(selected)?.focus(); }
});

/** Keep the office workbook on this device after every edit. Edits made while a save runs share the next one. */
function queueOfficeSave() {
  if (opening) return;
  saveNote = ' · saving…'; state();
  if (saveQueued) return;
  saveQueued = true;
  saveChain = saveChain.then(async () => {
    saveQueued = false;
    const book = workbench.isActive() ? workbench.snapshot() : null;
    if (!book && officeVersion === null) return;
    try { officeVersion = await store.saveOffice(book, officeVersion); if (!saveQueued) saveNote = ' · saved on this device'; }
    catch (failure) { saveNote = ' · not saved'; error(failure); }
    state();
  });
}
/** Open whichever workbook was last in use. Opening alone never writes, so a second tab can look without causing a conflict. */
let greeted = false;
/** The File tab greets an empty page. The first workbook brings the Home tab forward, once. A small screen folds the ribbon to leave room for cells. */
const greet = () => { if (!greeted && (workbook || workbench.isActive())) { greeted = true; ribbon.select('home'); if (matchMedia('(max-width: 768px), (max-height: 640px)').matches) ribbon.setCollapsed(true); } };
async function openStored() {
  await saveChain;
  opening = true;
  try {
    workbench.reset(); gridRows = 0; gridColumns = 0; history.undo = []; history.redo = [];
    workbook = await store.load();
    const saved = await store.loadOffice();
    officeVersion = saved?.version ?? null; saveNote = saved ? ' · saved on this device' : '';
    if (saved) workbench.open(saved.book);
  } finally { opening = false; }
  render();
}

async function browseCells() {
  recordHost.hidden = !recordHost.hidden;
  if (recordHost.hidden) return;
  try {
    recordLoad ??= import('./record-views.mjs').then(module => module.mountCellRecords(recordHost, address => {
      if (select(address, true)) cells.get(address)?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    }));
    recordBrowser = await recordLoad;
    if (!recordHost.hidden) { refreshResults(); recordHost.scrollIntoView({ block: 'nearest' }); }
  } catch (failure) {
    recordLoad = null; recordHost.hidden = true; error(failure);
  }
}

function state() {
  const officeActive = workbench.isActive(), hasBook = Boolean(workbook || officeActive);
  $('sample').disabled = $('blank').disabled = busy || hasBook;
  $('office-demo').disabled = busy;
  $('download').disabled = busy || !hasBook;
  $('reload').disabled = busy;
  $('editor-fieldset').disabled = busy || !hasBook;
  $('undo-action').disabled = busy || !(officeActive ? workbench.canUndo() : history.undo.length);
  $('redo-action').disabled = busy || !(officeActive ? workbench.canRedo() : history.redo.length);
  if (inlineEditor) inlineEditor.input.readOnly = busy;
  const activeId = officeActive ? workbench.getBook()?.workbookId : workbook?.workbookId;
  $('restore').disabled = busy || !imported || !activeId || imported.workbookId !== activeId;
  $('clone').disabled = busy || !imported;
  $('snapshot-file').disabled = busy;
  $('grid-section').setAttribute('aria-busy', String(busy));
  $('draft').textContent = dirty ? `Unsaved draft for ${selected}` : 'Accepted value';
  $('status').textContent = message ? message : officeActive ? workbench.statusText(dirty, selected) + saveNote
    : workbook ? `${workbook.name} · revision ${workbook.revision} saved on this device${dirty ? ' · editor has an unsaved draft' : ''}`
    : 'Create a sample or blank workbook, load the office suite, or import a snapshot.';
}

function editor() {
  $('address').textContent = selected; if (document.activeElement !== $('name-box')) $('name-box').value = selected;
  if (workbench.isActive()) {
    $('cell-kind').textContent = workbench.cellKindText(selected);
    formulaInput.value = workbench.cellInputValue(selected);
  } else {
    const cell = workbook?.cells[selected];
    $('cell-kind').textContent = cell ? `${cell.type} cell` : 'Empty cell';
    formulaInput.value = inputOf(cell);
  }
  dirty = false; showFormulaHints(null, null);
}

let helpOrigin = null;
function rememberEditor(field) {
  if (field !== formulaInput && (!inlineEditor || field !== inlineEditor.input)) return;
  helpOrigin = { field, address: selected, value: field.value, start: field.selectionStart, end: field.selectionEnd, direction: field.selectionDirection };
}
functionsTrigger.addEventListener('pointerdown', () => { triggerSource = 'functions'; rememberEditor(document.activeElement); });
functionsTrigger.addEventListener('focus', event => { triggerSource = 'functions'; rememberEditor(event.relatedTarget); });
functionsTrigger.addEventListener('blur', event => { if (!$('workbook-panel').contains(event.relatedTarget)) helpOrigin = null; });
officeTrigger.addEventListener('pointerdown', () => { triggerSource = 'office'; rememberEditor(document.activeElement); });

function returnToDraft() {
  const origin = helpOrigin; helpOrigin = null;
  const hasBook = Boolean(workbook || workbench.isActive());
  if (origin && !busy && hasBook && origin.field.isConnected && origin.address === selected && origin.value === origin.field.value) {
    origin.field.focus(); origin.field.setSelectionRange(origin.start, origin.end, origin.direction);
  } else (triggerSource === 'office' ? officeTrigger : functionsTrigger).focus();
}

async function ensureWorkbookPanel(initialTab) {
  if (panel) return panel;
  functionsTrigger.removeEventListener('click', firstOpen);
  try {
    panelLoading ??= import('./floating-panel.mjs').then(({ openWorkbookTools }) =>
      openWorkbookTools(functionsTrigger, $('workbook-panel'), returnToDraft, {
        initialTab,
        onChange({ open, key }) { officeTrigger.setAttribute('aria-expanded', String(open)); if (open) workbench.onTabVisible(key); },
      }));
    panel = await panelLoading; return panel;
  } catch (failure) {
    panelLoading = null; error(failure); functionsTrigger.addEventListener('click', firstOpen); return null;
  }
}
async function firstOpen() { triggerSource = 'functions'; await ensureWorkbookPanel('functions'); }
functionsTrigger.addEventListener('click', firstOpen);
officeTrigger.addEventListener('click', async () => {
  triggerSource = 'office';
  if (!panel) { await ensureWorkbookPanel('format'); return; }
  if (panel.isOpen && panel.activeKey === 'format') panel.close(); else panel.open('format');
});

let inspectedDraft = null, inspectedCaret = null, shownLabels = '';
const markedReferences = new Set();
function showFormulaHints(source, caret) {
  if (source === inspectedDraft && caret === inspectedCaret) return;
  let references = [], fn = null;
  if (workbench.isActive()) {
    const info = workbench.inspectDraft(source, caret, { rows: gridRows, columns: gridColumns });
    references = info.references; fn = info.functionMeta;
  } else {
    const info = inspectFormulaDraft(source, caret, { rows: gridRows, columns: gridColumns });
    references = info.references; fn = functionsByName.get(info.functionName) ?? null;
  }
  const labels = references.map(reference => reference.label).join(' ');
  if (labels !== shownLabels) {
    shownLabels = labels;
    for (const address of markedReferences) if (cells.has(address)) delete cells.get(address).dataset.agenticReference;
    markedReferences.clear();
    referenceList.replaceChildren(referenceList.firstElementChild);
    references.forEach(({ label, addresses }, index) => {
      const slot = String(1 + index % 3), item = document.createElement('code');
      item.className = 'agentic-reference-label'; item.dataset.agenticReference = slot; item.textContent = label;
      referenceList.append(item);
      for (const address of addresses) {
        if (markedReferences.has(address) || !cells.has(address)) continue;
        cells.get(address).dataset.agenticReference = slot; markedReferences.add(address);
      }
    });
    referenceList.hidden = references.length === 0;
  }
  if (fn && functionHelp.dataset.functionId !== fn.id) {
    functionHelp.replaceChildren(code(fn.signature), ' ', fn.summary);
    functionHelp.dataset.functionId = fn.id;
  }
  functionHelp.hidden = !fn;
  const descriptions = ['syntax', 'draft'];
  if (!referenceList.hidden) descriptions.push(referenceList.id);
  if (!functionHelp.hidden) descriptions.push(functionHelp.id);
  const description = descriptions.join(' ');
  formulaInput.setAttribute('aria-describedby', description);
  inlineEditor?.input.setAttribute('aria-describedby', description);
  inspectedDraft = source; inspectedCaret = caret;
}
function inspectEditor() {
  const field = document.activeElement, hasBook = Boolean(workbook || workbench.isActive());
  if ((field === formulaInput || field === inlineEditor?.input) && !busy && hasBook && field.value.startsWith('=')) {
    showFormulaHints(field.value, field.selectionStart);
  } else showFormulaHints(null, null);
}
function markSelected(element, active) {
  if (!element) return;
  element.tabIndex = active ? 0 : -1;
  element.setAttribute('aria-selected', String(active));
  element.classList.toggle('agentic-control-selected', active);
}
function closeInlineEditor() { inlineEditor?.destroy(); inlineEditor = null; }

function refreshResults() {
  if (workbench.isActive()) {
    if (!recordHost.hidden && recordBrowser) {
      const proj = workbench.activeRecordProjection();
      recordBrowser.update(proj.cells, proj.results, proj.links, selected);
      return proj.results;
    }
    return {};
  }
  if (recordHost.hidden || !recordBrowser) return workbook ? calculate(workbook) : {};
  const { results, links } = workbook ? calculateWithReferences(workbook) : { results: {}, links: [] };
  recordBrowser.update(workbook?.cells ?? {}, results, links, selected);
  return results;
}

function render() {
  closeInlineEditor(); greet();
  if (workbench.isActive()) {
    const sh = workbench.activeSheet(), rows = sh?.rows ?? 12, columns = sh?.columns ?? 8;
    const nextRows = Math.min(512, rows + 1), nextColumns = Math.min(128, columns + 1);
    if (nextRows !== gridRows || nextColumns !== gridColumns) buildGrid(nextRows, nextColumns);
    grid.setAttribute('aria-label', sh?.name || 'Worksheet');
    workbench.renderGrid(cells, { selected, rangeEnd });
    refreshResults();
    for (const [address, element] of cells) markSelected(element, selected === address);
    $('dimensions').textContent = `${rows} rows × ${columns} columns`;
    $('identity').textContent = `Workbook ${workbench.getBook().workbookId} · worksheet ${sh.sheetId}`;
    editor(); state(); return;
  }
  const rows = workbook?.rows ?? 1, columns = workbook?.columns ?? 1;
  const nextRows = fitsGrid(rows + 1, columns) ? rows + 1 : rows;
  const nextColumns = fitsGrid(rows, columns + 1) ? columns + 1 : columns;
  if (nextRows !== gridRows || nextColumns !== gridColumns) buildGrid(nextRows, nextColumns);
  grid.setAttribute('aria-label', 'Worksheet 1');
  const results = refreshResults();
  const rangeBox = selected !== rangeEnd ? parseA1Range(`${selected}:${rangeEnd}`, { rows: gridRows, columns: gridColumns }) : null;
  const inRange = new Set(rangeBox ? rangeBox.addresses : []);
  for (const [address, element] of cells) {
    const cell = workbook?.cells[address], result = results[address];
    const text = result?.error ? result.display : result?.value == null ? '' : String(result.value);
    element.textContent = text;
    element.title = result?.error ? `${result.error}: ${cell.value}` : text;
    element.dataset.kind = cell?.type ?? 'empty';
    if (result?.error) element.dataset.error = result.error; else delete element.dataset.error;
    if (inRange.has(address)) element.dataset.inRange = 'true'; else delete element.dataset.inRange;
    element.setAttribute('aria-label', `${address}, ${text || 'empty'}${cell?.type === 'formula' ? `, formula ${cell.value}` : ''}`);
    markSelected(element, selected === address);
  }
  workbench.syncV1State(workbook, results, { selected, rangeEnd });
  $('dimensions').textContent = workbook ? workbook.rows + ' rows × ' + workbook.columns + ' columns' : '';
  $('identity').textContent = workbook ? `Workbook ${workbook.workbookId} · worksheet ${workbook.sheetId}` : '';
  editor(); state();
}

function selectRange(anchor, end, focus = false) {
  if (busy) return false;
  if (dirty && anchor !== selected) {
    error('Commit or cancel the current draft before changing cells.');
    (inlineEditor?.input ?? formulaInput).focus();
    return false;
  }
  const changedAnchor = anchor !== selected;
  if (changedAnchor) {
    closeInlineEditor();
    markSelected(cells.get(selected), false);
    selected = cells.has(anchor) ? anchor : 'A1';
    markSelected(cells.get(selected), true);
    if (!recordHost.hidden) recordBrowser?.select(selected);
  }
  rangeEnd = cells.has(end) ? end : selected; message = '';
  if (document.activeElement !== $('name-box')) $('name-box').value = selected === rangeEnd ? selected : rangeText();
  if (workbench.isActive()) workbench.renderSelection(cells, { selected, rangeEnd });
  else {
    const results = workbook ? calculate(workbook) : {};
    const box = selected !== rangeEnd ? parseA1Range(`${selected}:${rangeEnd}`, { rows: gridRows, columns: gridColumns }) : null;
    const inRange = new Set(box ? box.addresses : []);
    for (const [addr, td] of cells) { if (inRange.has(addr)) td.dataset.inRange = 'true'; else delete td.dataset.inRange; }
    workbench.syncV1State(workbook, results, { selected, rangeEnd });
  }
  if (changedAnchor) editor();
  if (focus) cells.get(selected)?.focus({ preventScroll: true });
  state(); return true;
}
function select(address, focus = false) { return selectRange(address, address, focus); }

function beginInlineEdit(replacement) {
  if ((!workbook && !workbench.isActive()) || busy) return;
  if (!inlineEditor) {
    inlineEditor = mountInlineEditor(cells.get(selected), {
      value: formulaInput.value, label: 'Edit cell ' + selected,
      describedBy: formulaInput.getAttribute('aria-describedby'),
      onInput: value => updateDraft(value),
      onCommit: () => commitDraft([1, 0]), onCancel: cancel,
    });
    inlineEditor.input.addEventListener('keydown', event => {
      if (event.key !== 'Tab' || event.isComposing || event.ctrlKey || event.metaKey || event.altKey) return;
      event.preventDefault(); void commitDraft([0, event.shiftKey ? -1 : 1]);
    });
    inlineEditor.input.addEventListener('focus', inspectEditor);
    inlineEditor.input.addEventListener('blur', () => showFormulaHints(null, null));
  }
  const field = inlineEditor.input;
  if (replacement !== undefined) { field.value = replacement; updateDraft(replacement); }
  field.focus(); field.setSelectionRange(field.value.length, field.value.length); inspectEditor();
}

function buildGrid(rows, columns) {
  showFormulaHints(null, null); cells.clear();
  $('column-head').replaceChildren(); $('grid-body').replaceChildren();
  gridRows = rows; gridColumns = columns;
  grid.setAttribute('aria-rowcount', String(rows + 1)); grid.setAttribute('aria-colcount', String(columns + 1));
  const header = document.createElement('tr'), corner = document.createElement('th');
  corner.className = 'agentic-table-column-header'; corner.dataset.agenticTableFrozen = 'start';
  corner.scope = 'col'; corner.textContent = 'Cell'; header.append(corner);
  for (let column = 0; column < columns; column++) { const th = document.createElement('th'); th.scope = 'col'; th.className = 'agentic-table-column-header'; th.textContent = columnLabel(column); header.append(th); }
  $('column-head').append(header);
  const v1Mode = !workbench.isActive();
  for (let row = 0; row < rows; row++) {
    const tr = document.createElement('tr'), th = document.createElement('th');
    th.scope = 'row'; th.dataset.agenticTableFrozen = 'start'; th.textContent = String(row + 1); tr.append(th);
    for (let column = 0; column < columns; column++) {
      const address = addressOf(row, column), td = document.createElement('td'); td.setAttribute('role', 'gridcell');
      td.className = 'agentic-grid-cell'; td.id = `cell-${address}`;
      if (v1Mode && row === rows - 1 && column === columns - 1 && !fitsGrid(rows, columns)) { td.setAttribute('aria-disabled', 'true'); tr.append(td); continue; }
      td.addEventListener('click', event => {
        if (event.target.closest('input, a')) return;
        const hasBook = Boolean(workbook || workbench.isActive());
        if (event.shiftKey && hasBook && !dirty) { selectRange(selected, address, true); return; }
        if (selected === address && rangeEnd === address && hasBook) beginInlineEdit(); else select(address, true);
      });
      cells.set(address, td); tr.append(td);
    }
    $('grid-body').append(tr);
  }
  if (!cells.has(selected)) selected = 'A1';
  if (!cells.has(rangeEnd)) rangeEnd = selected;
}

async function act(operation, payload) {
  if (busy) return;
  busy = true; error(null); state();
  try {
    const result = await store.commit({ contract: CONTRACT, operationId: uuid(), operation, expectedRevision: workbook?.revision ?? 0, payload });
    workbook = result.workbook; render(); return true;
  } catch (failure) { error(failure); }
  finally { busy = false; state(); }
}

const markWorksheet = $('mark-worksheet');
markWorksheet.addEventListener('click', () => {
  const grid = $('grid-section'), marked = grid.dataset.agenticAnnotationTarget !== 'true';
  if (marked) grid.dataset.agenticAnnotationTarget = 'true'; else delete grid.dataset.agenticAnnotationTarget;
  markWorksheet.setAttribute('aria-pressed', String(marked));
});
$('sample').addEventListener('click', () => { workbench.reset(); void act('create', { workbookId: uuid(), sheetId: uuid(), name: 'Line-item workbook', cells: sampleCells() }); });
$('blank').addEventListener('click', () => { workbench.reset(); void act('create', { workbookId: uuid(), sheetId: uuid(), name: 'Local workbook' }); });

/** Write cells to whichever workbook is open. The v1 workbook keeps the replaced cells so the edit can be undone. */
async function writeCells(changes, { keep = 'undo' } = {}) {
  if (workbench.isActive()) return workbench.applyChanges(changes);
  const replaced = changes.map(({ address }) => ({ address, cell: workbook.cells[address] ?? null }));
  const saved = await act('setCells', { workbookId: workbook.workbookId, sheetId: workbook.sheetId, changes: changes.map(({ address, cell }) => ({ address, cell })) });
  if (saved) { history[keep] = [...history[keep].slice(-63), replaced]; state(); }
  return Boolean(saved);
}
async function stepHistory(from, to) {
  if (busy) return;
  if (workbench.isActive()) { workbench[from](); return; }
  const changes = history[from].at(-1); if (!changes) return;
  if (await writeCells(changes, { keep: to })) { history[from] = history[from].slice(0, -1); state(); cells.get(selected)?.focus({ preventScroll: true }); }
}
$('undo-action').addEventListener('click', () => void stepHistory('undo', 'redo'));
$('redo-action').addEventListener('click', () => void stepHistory('redo', 'undo'));

function moveBy([rowStep, columnStep]) {
  const { row, column } = coordinate(selected, { rows: gridRows, columns: gridColumns });
  const next = addressOf(Math.max(0, Math.min(gridRows - 1, row + rowStep)), Math.max(0, Math.min(gridColumns - 1, column + columnStep)));
  const landed = workbench.landing(next) ?? selected; if (select(landed, true)) reveal(landed);
}
/** Save the draft. `step` moves the selection afterwards, as Enter and Tab do inside a cell. */
async function commitDraft(step) {
  if ((!workbook && !workbench.isActive()) || busy) return;
  const editingInCell = Boolean(inlineEditor);
  if (editingInCell && !dirty) { cancel(); if (step) moveBy(step); return; }
  let saved = false;
  try {
    const cell = workbench.isActive() ? parseOfficeCell(formulaInput.value) : parseInput(formulaInput.value);
    saved = await writeCells([{ address: selected, cell }]);
    if (saved) history.redo = [];
  } catch (failure) { error(failure); }
  if (!saved) { if (editingInCell) inlineEditor?.input.focus(); return; }
  if (editingInCell) cells.get(selected)?.focus({ preventScroll: true });
  if (step) moveBy(step);
}
const reveal = address => cells.get(address)?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
const settled = () => { if (dirty) error('Commit or cancel the current draft before changing cells.'); return !dirty; };
const editing = bindGridEditing({
  grid, report: error, edit: text => beginInlineEdit(text),
  isReady: () => !busy && Boolean(workbook || workbench.isActive()),
  bounds: () => ({ rows: gridRows, columns: gridColumns }), selection: () => ({ selected, rangeEnd }),
  sheet: () => workbench.isActive() ? workbench.gridSource() : { sheetId: workbook.sheetId, cells: workbook.cells, display: address => cells.get(address)?.textContent ?? '' },
  land: address => workbench.landing(address),
  select(anchor, end, focus, follow = true) { if (selectRange(anchor, end, focus) && follow) reveal(end); },
  async apply(changes, range) {
    if (!changes.length || !settled()) return;
    if (!await writeCells(changes)) return;
    history.redo = [];
    const r = range && parseA1Range(range); if (r) selectRange(r.start, r.end, true); else cells.get(selected)?.focus({ preventScroll: true });
    state();
  },
  async move(range, to) {
    if (!settled()) return;
    const from = parseA1Range(range), at = coordinate(to), end = addressOf(at.row + from.endRow - from.startRow, at.column + from.endCol - from.startCol);
    if (workbench.isActive()) { if (!workbench.moveRange(range, to)) return; }
    else {
      const moved = applyOfficeCommand(upgradeV1ToOffice(workbook), { type: 'moveRange', range, to }).sheets[workbook.sheetId].cells;
      const changes = [...new Set([...Object.keys(workbook.cells), ...Object.keys(moved)])].filter(address => inputOf(moved[address]) !== inputOf(workbook.cells[address]) || moved[address]?.type !== workbook.cells[address]?.type)
        .map(address => ({ address, cell: moved[address] ?? null }));
      if (!changes.length || !await writeCells(changes)) return;
      history.redo = [];
    }
    selectRange(to, end, true); state();
  },
});
$('editor-form').addEventListener('submit', event => { event.preventDefault(); void commitDraft(); });
function updateDraft(value) {
  if (formulaInput.value !== value) formulaInput.value = value;
  if (inlineEditor && inlineEditor.input.value !== value) inlineEditor.input.value = value;
  dirty = value !== (workbench.isActive() ? workbench.cellInputValue(selected) : inputOf(workbook?.cells[selected]));
  inspectEditor(); state();
}
formulaInput.addEventListener('input', () => updateDraft(formulaInput.value));
formulaInput.addEventListener('focus', inspectEditor);
formulaInput.addEventListener('blur', () => showFormulaHints(null, null));
document.addEventListener('selectionchange', inspectEditor);
function cancel() { if (busy) return; closeInlineEditor(); editor(); state(); error(null); cells.get(selected)?.focus(); }
$('cancel').addEventListener('click', cancel);
formulaInput.addEventListener('keydown', event => { if (event.key === 'Escape' && !event.isComposing && event.keyCode !== 229) { event.preventDefault(); cancel(); } });
$('reload').addEventListener('click', async () => {
  if (busy) return; busy = true; state();
  try { await openStored(); error(null); }
  catch (failure) { error(failure); } finally { busy = false; state(); }
});
$('download').addEventListener('click', () => {
  if (workbench.isActive()) {
    const book = workbench.getBook(), url = URL.createObjectURL(new Blob([workbench.exportSnapshot()], { type: 'application/json' }));
    const a = document.createElement('a'); a.href = url; a.download = `office-workbook-${book.workbookId}-r${book.revision}.json`; a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000); return;
  }
  if (!workbook) return;
  const url = URL.createObjectURL(new Blob([encodeSnapshot(workbook)], { type: 'application/json' }));
  const anchor = document.createElement('a'); anchor.href = url; anchor.download = `workbook-${workbook.workbookId}-r${workbook.revision}.json`; anchor.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
});
$('snapshot-file').addEventListener('change', async event => {
  const generation = ++importGeneration; imported = null; state();
  const file = event.target.files[0]; if (!file) return;
  try {
    if (file.size > LIMITS.bytes) throw new Error('Snapshot exceeds 256 KiB');
    const text = await file.text(), raw = JSON.parse(text);
    if (workbench.canImport(raw)) {
      if (generation !== importGeneration) return;
      imported = raw; $('import-summary').textContent = `${raw.name} · office suite revision ${raw.revision} · ${raw.sheetOrder?.length ?? 1} sheets`;
      error(null); state(); return;
    }
    const snapshot = decodeSnapshot(text); calculate(snapshot);
    if (generation !== importGeneration) return;
    imported = snapshot; $('import-summary').textContent = `${snapshot.name} · imported revision ${snapshot.revision} · ${Object.keys(snapshot.cells).length} cells`;
    error(null);
  } catch (failure) { if (generation !== importGeneration) return; $('import-summary').textContent = 'Snapshot rejected; accepted workbook preserved'; error(failure); }
  state();
});
function restore(mode) {
  if (!imported) return;
  if (workbench.canImport(imported)) { workbench.importSnapshot(imported, mode === 'clone'); return; }
  workbench.reset(); gridRows = 0; gridColumns = 0;
  const payload = { workbookId: workbook?.workbookId ?? imported.workbookId, snapshot: imported, mode };
  if (mode === 'clone') Object.assign(payload, { newWorkbookId: uuid(), newSheetId: uuid() });
  void act('restore', payload).then(saved => { if (saved) { history.undo = []; history.redo = []; queueOfficeSave(); } });
}
$('restore').addEventListener('click', () => restore('replace'));
$('clone').addEventListener('click', () => restore('clone'));
render();
try { await openStored(); } catch (failure) { error(failure); }
finally { busy = false; state(); }
async function offline() {
  try {
    if (!('serviceWorker' in navigator)) throw new Error('Offline app shell unavailable in this browser');
    const scope = new URL('./', location.href);
    if (!scope.pathname.endsWith('/agentic-sheets/')) throw new Error('Unexpected service-worker scope');
    const existing = await navigator.serviceWorker.getRegistration(scope.href);
    if (navigator.onLine || !existing?.active) await navigator.serviceWorker.register('./sw.js', { scope: './' });
    await navigator.serviceWorker.ready;
    $('connection').textContent = navigator.onLine ? 'Offline app shell ready' : 'Offline · app shell ready';
  } catch (failure) { $('connection').textContent = failure.message; }
}
void offline();
addEventListener('offline', () => { $('connection').textContent = 'Offline · edits stay on this device'; });
addEventListener('online', () => { $('connection').textContent = 'Online · no remote sync'; });
fetch('./artifact-digest.json').then(response => { if (!response.ok) throw new Error('Artifact identity unavailable'); return response.json(); })
  .then(({ artifactDigest }) => { document.documentElement.dataset.artifactDigest = artifactDigest; $('identity').title = `Artifact ${artifactDigest}`; })
  .catch(failure => { $('identity').title = failure.message; });
