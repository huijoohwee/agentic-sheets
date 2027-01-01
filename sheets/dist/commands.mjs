import { addressOf, coordinate } from './schema.mjs';
import { parseA1Range, parseA1Ref } from './formula-parser.mjs';
import { ZOOM } from './sheet-commands.mjs';

const loadTools = () => import('./data-tools.mjs'), loadDialogs = () => import('./command-dialogs.mjs');

/**
 * The one place that turns a command id into a workbook change. The ribbon, the context menu and the keyboard all call `run`.
 * `app` supplies the workbook, the selection and the grid's clipboard. Less used tools and their dialogs load on first use.
 */
export function createCommands(app) {
  let painting = null;
  const sheet = () => app.book().sheets[app.book().activeSheetId], range = () => app.range(), box = () => parseA1Range(range()), address = () => app.selection().selected;
  const send = (type, extra = {}) => app.dispatch({ type, sheetId: sheet().sheetId, ...extra }), onRange = (type, extra = {}) => send(type, { range: range(), ...extra });
  const style = change => onRange('setStyle', { style: change }), styled = () => sheet().styles[address()] ?? {};
  const write = ({ changes, commands }) => commands ? send('batch', { commands }) : changes.length ? send('setCells', { changes }) : true;
  const lines = axis => { const r = box(); return axis === 'row' ? { index: r.startRow, count: r.endRow - r.startRow + 1 } : { index: r.startCol, count: r.endCol - r.startCol + 1 }; };
  const select = (from, to = from) => app.select(from, to);
  /** A single selected cell stands for the block of data around it. */
  const dataRange = async () => app.selection().selected === app.selection().rangeEnd ? (await loadTools()).dataRegion(sheet(), address()) : range();
  const ask = async (name, ...rest) => (await loadDialogs())[name]({ ...context, tools: await loadTools() }, ...rest);
  const context = { app, sheet, range, address, send, onRange, write, select, dataRange, run };
  const openPanel = key => app.openPanel(key);

  async function sort(direction) {
    const area = await dataRange(), r = parseA1Range(area), first = Array.from({ length: r.endCol - r.startCol + 1 }, (_, i) => sheet().cells[addressOf(r.startRow, r.startCol + i)]), second = Array.from({ length: r.endCol - r.startCol + 1 }, (_, i) => sheet().cells[addressOf(r.startRow + 1, r.startCol + i)]);
    // A first row of text over other kinds of values is a heading.
    const hasHeader = r.endRow > r.startRow && first.every(cell => !cell || cell.type === 'text') && (second.some((cell, i) => cell && first[i] && cell.type !== 'text') || Boolean(sheet().styles[addressOf(r.startRow, r.startCol)]?.bold) || sheet().freezeRows === r.startRow + 1);
    send('sortRange', { range: area, column: parseA1Ref(address()).column, direction, hasHeader });
  }
  async function toggleFilter() {
    if (sheet().filter) { send('setFilter', { range: null }); return; }
    const area = await dataRange(), r = parseA1Range(area); if (r.endRow === r.startRow) { app.report('Select a heading row with data below it.'); return; }
    send('setFilter', { range: area, predicates: {} });
  }
  function autosum(name = 'SUM') {
    const r = box(), cells = sheet().cells, numeric = at => ['number', 'formula'].includes(cells[at]?.type);
    if (r.start !== r.end) {
      // Totals go under a block, or beside a single row.
      const across = r.startRow === r.endRow, changes = across ? [{ address: addressOf(r.startRow, r.endCol + 1), cell: { type: 'formula', value: `=${name}(${r.start}:${r.end})` } }]
        : Array.from({ length: r.endCol - r.startCol + 1 }, (_, i) => r.startCol + i).filter(column => Array.from({ length: r.endRow - r.startRow + 1 }, (_, i) => addressOf(r.startRow + i, column)).some(numeric)).map(column => ({ address: addressOf(r.endRow + (cells[addressOf(r.endRow, column)] ? 1 : 0), column), cell: { type: 'formula', value: `=${name}(${addressOf(r.startRow, column)}:${addressOf(cells[addressOf(r.endRow, column)] ? r.endRow : r.endRow - 1, column)})` } }));
      if (changes.length) write({ changes }); else app.report('Select some numbers first.'); return;
    }
    const at = coordinate(address()); let top = at.row, left = at.column;
    while (top > 0 && numeric(addressOf(top - 1, at.column))) top--; while (left > 0 && numeric(addressOf(at.row, left - 1))) left--;
    const source = top < at.row ? `${addressOf(top, at.column)}:${addressOf(at.row - 1, at.column)}` : left < at.column ? `${addressOf(at.row, left)}:${addressOf(at.row, at.column - 1)}` : '';
    app.edit(`=${name}(${source}${source ? ')' : ''}`);
  }
  async function nextComment(step) {
    const book = app.book(), now = sheet(), spots = (book.comments ?? []).filter(item => !item.resolved && item.targetId?.includes('!')).map(item => { const bang = item.targetId.lastIndexOf('!'), key = item.targetId.slice(0, bang), owner = book.sheets[key] ?? Object.values(book.sheets).find(entry => entry.name === key); return owner && { sheetId: owner.sheetId, address: item.targetId.slice(bang + 1) }; }).filter(Boolean);
    const notes = Object.values(book.sheets).flatMap(entry => Object.keys(entry.notes).map(key => ({ sheetId: entry.sheetId, address: key }))), rank = ({ sheetId, address: key }) => { const at = coordinate(key); return book.sheetOrder.indexOf(sheetId) * 1e6 + at.row * 1000 + at.column; };
    const all = [...new Map([...spots, ...notes].map(spot => [rank(spot), spot])).entries()].sort(([a], [b]) => a - b), here = rank({ sheetId: now.sheetId, address: address() });
    if (!all.length) { app.report('There are no comments or notes.'); return; }
    const found = step > 0 ? all.find(([at]) => at > here) ?? all[0] : all.filter(([at]) => at < here).at(-1) ?? all.at(-1); app.goTo(found[1].sheetId, found[1].address);
  }
  async function goToFound(list, empty) { if (!list.length) { app.report(empty); return; } const at = coordinate(address()), rank = key => { const spot = coordinate(key); return spot.row * 1000 + spot.column; }, next = list.find(key => rank(key) > at.row * 1000 + at.column) ?? list[0]; select(next); app.say(`${list.length} found. Showing ${next}.`); }
  const view = change => send('setView', change), freeze = (rows, columns) => send('setFreeze', { freezeRows: rows, freezeColumns: columns });

  const COMMANDS = {
    cut: () => app.copy(true), copy: () => app.copy(), paste: options => app.paste(options), 'paste-special': () => ask('pasteSpecial'),
    painter() { painting = painting ? null : { from: range(), fromSheetId: sheet().sheetId }; app.refresh(); },
    font: font => style({ font: font || null }), 'font-size': size => style({ size: Number(size) === 11 ? null : Number(size) }), 'font-larger': () => onRange('stepFontSize', { step: 1 }), 'font-smaller': () => onRange('stepFontSize', { step: -1 }),
    bold: on => style({ bold: on ?? !styled().bold }), italic: on => style({ italic: on ?? !styled().italic }), underline: on => style({ underline: on ?? !styled().underline }), strike: on => style({ strike: on }), wrap: on => style({ wrap: on }),
    borders: value => onRange('setBorders', value ?? { kind: 'all' }), 'fill-color': color => { if (color) app.remember('fill-color', color); style({ fill: color ? color.slice(1).toUpperCase() : null }); }, 'font-color': color => { if (color) app.remember('font-color', color); style({ color: color ? color.slice(1).toUpperCase() : null }); },
    'align-left': on => style({ align: on ? 'left' : null }), 'align-center': on => style({ align: on ? 'center' : null }), 'align-right': on => style({ align: on ? 'right' : null }), 'align-top': on => style({ valign: on ? 'top' : null }), 'align-middle': on => style({ valign: on ? 'middle' : null }), 'align-bottom': on => style({ valign: on ? 'bottom' : null }),
    rotate: angle => style({ rotate: angle || null }), 'indent-more': () => style({ indent: Math.min(15, (styled().indent ?? 0) + 1) }), 'indent-less': () => style({ indent: Math.max(0, (styled().indent ?? 0) - 1) || null }),
    merge(kind = 'center') {
      const r = box(); if (kind === 'none' || (kind === 'center' && sheet().merges.some(item => item.start === r.start))) { onRange('unmergeRange'); return; }
      if (kind === 'across') { send('batch', { commands: Array.from({ length: r.endRow - r.startRow + 1 }, (_, i) => ({ type: 'mergeRange', range: `${addressOf(r.startRow + i, r.startCol)}:${addressOf(r.startRow + i, r.endCol)}` })) }); return; }
      send('batch', { commands: [{ type: 'mergeRange', range: range() }, ...(kind === 'center' ? [{ type: 'setStyle', range: r.start, style: { align: 'center' } }] : [])] });
    },
    format: numfmt => onRange('setNumberFormat', { numfmt }), 'format-currency': () => onRange('setNumberFormat', { numfmt: 'currency' }), 'format-percent': () => onRange('setNumberFormat', { numfmt: 'percent' }), 'format-comma': () => onRange('setNumberFormat', { numfmt: 'decimal2' }), 'decimal-more': () => onRange('stepDecimals', { step: 1 }), 'decimal-less': () => onRange('stepDecimals', { step: -1 }), 'number-format': () => ask('numberFormat'),
    'condition-new': () => ask('condition'), 'condition-add': rule => send('addConditionalRule', { rule: { ...rule, range: range() } }), 'condition-manage': () => ask('manageConditions'), 'cell-style': name => onRange('setCellStyle', { name }),
    table: () => ask('makeTable'), 'table-insert': () => ask('makeTable'),
    'insert-cells': shift => onRange('insertCells', { shift }), 'delete-cells': shift => onRange('deleteCells', { shift }), 'insert-lines': axis => send(axis === 'row' ? 'insertRows' : 'insertColumns', lines(axis)), 'delete-lines': axis => send(axis === 'row' ? 'deleteRows' : 'deleteColumns', lines(axis)),
    'row-height': () => ask('lineSize', 'row'), 'column-width': () => ask('lineSize', 'col'), autofit() { const r = box(), fit = app.fitColumns(), widths = Object.fromEntries(Object.entries(fit).filter(([column]) => column >= r.startCol && column <= r.endCol)); if (Object.keys(widths).length) send('setColumnWidths', { widths }); else app.report('These columns are empty.'); },
    'hide-lines': axis => onRange('setLinesHidden', { axis, hidden: true }), 'show-lines'(axis) { const r = box(), around = axis === 'row' ? `${addressOf(Math.max(0, r.startRow - 1), 0)}:${addressOf(Math.min(sheet().rows - 1, r.endRow + 1), 0)}` : `${addressOf(0, Math.max(0, r.startCol - 1))}:${addressOf(0, Math.min(sheet().columns - 1, r.endCol + 1))}`; send('setLinesHidden', { axis, hidden: false, range: around }); },
    'sheet-add': () => send('addSheet'), 'sheet-delete': () => ask('deleteSheet'), 'sheet-rename': () => ask('renameSheet'), 'sheet-duplicate': () => send('duplicateSheet'), 'sheet-hide': () => send('setSheetHidden', { hidden: true }), 'sheet-show': () => ask('showSheet'), 'sheet-color': () => ask('sheetColor'), 'sheet-move': step => send('reorderSheet', { toIndex: app.book().sheetOrder.indexOf(sheet().sheetId) + step }),
    autosum, fill: direction => app.fill(direction), 'fill-series': () => ask('series'), 'flash-fill': async () => write((await loadTools()).flashFill(app.book(), { address: address() })), 'data-flash-fill': () => COMMANDS['flash-fill'](), clear: layer => onRange('clearLayer', { layer }),
    sort, 'sort-asc': () => sort('asc'), 'sort-desc': () => sort('desc'), 'sort-custom': () => ask('sortLevels'), 'data-sort': () => ask('sortLevels'), filter: toggleFilter, 'data-filter': toggleFilter, 'filter-clear'() { const { filter } = sheet(); if (filter) send('setFilter', { range: filter.range, predicates: {} }); }, 'filter-reset': () => COMMANDS['filter-clear'](), 'filter-column': column => ask('filterColumn', column), 'filter-column-clear'(column) { const { filter } = sheet(), predicates = { ...filter.predicates }; delete predicates[column]; send('setFilter', { range: filter.range, predicates }); }, 'sort-filter': ({ column, direction }) => send('sortRange', { range: sheet().filter.range, column, direction, hasHeader: true }),
    find: () => ask('findReplace', false), replace: () => ask('findReplace', true), 'go-to': () => ask('goTo'), 'select-kind': async kind => goToFound((await loadTools()).findCells(app.book(), { kind }), 'No cells of that kind on this sheet.'), errors: () => COMMANDS['select-kind']('errors'),
    pivot: () => ask('pivot'), 'pivot-refresh': () => send('refreshPivots'), 'chart-column': () => app.chart('column'), 'chart-line': () => app.chart('line'), 'chart-area': () => app.chart('area'), 'sparkline-line': () => ask('sparkline', 'line'), 'sparkline-bar': () => ask('sparkline', 'bar'), 'sparkline-winloss': () => ask('sparkline', 'winloss'),
    link: () => ask('link'), comment: () => ask('comment'), 'comment-new': () => ask('comment'), note: () => ask('note'), 'comment-next': () => nextComment(1), 'comment-previous': () => nextComment(-1), symbol: () => ask('symbol'), 'header-footer': () => ask('headerFooter'),
    page: change => send('setPage', change), 'print-area': on => send('setPage', { printArea: on ? range() : null }), 'break-add'() { const r = box(), { page } = sheet(), add = (list, at) => at > 0 ? [...new Set([...(list ?? []), at])].sort((a, b) => a - b) : list ?? null; send('setPage', { rowBreaks: add(page.rowBreaks, r.startRow), columnBreaks: add(page.columnBreaks, r.startCol) }); }, 'break-clear': () => send('setPage', { rowBreaks: null, columnBreaks: null }), 'print-titles': () => ask('printTitles'), 'page-setup': () => ask('pageSetup'), print: () => app.print(), 'print-gridlines': on => send('setPage', { printGridlines: on }), 'print-headings': on => send('setPage', { printHeadings: on }),
    functions: () => openPanel('functions'), function: name => app.edit(`=${name}(`), names: () => ask('manageNames'), 'name-define': () => ask('defineName'), 'names-create': () => ask('namesFromLabels'), 'trace-precedents': async () => app.trace((await loadTools()).traceCells(app.book(), { address: address() }), 'precedents'), 'trace-dependents': async () => app.trace((await loadTools()).traceCells(app.book(), { address: address(), direction: 'dependents' }), 'dependents'), 'trace-clear': () => app.trace([], null), evaluate: () => ask('explainFormula'),
    'text-columns': () => ask('textToColumns'), duplicates: () => ask('duplicates'), validation: () => ask('validation'), consolidate: () => ask('consolidate'), 'goal-seek': () => ask('goalSeek'), scenarios: () => ask('scenarios'), 'what-if': () => ask('whatIf'), subtotal: () => ask('subtotal'),
    group: axis => onRange('groupLines', { axis }), ungroup: axis => onRange('groupLines', { axis, ungroup: true }), fold: () => fold(true), unfold: () => fold(false), statistics: () => ask('statistics'), protect: () => sheet().protection ? send('setProtection', { on: false }) : ask('protect'), locked: on => onRange('setLocked', { locked: on }),
    'view-gridlines': gridlines => view({ gridlines }), 'view-headings': headings => view({ headings }), 'view-focus': focus => view({ focus }), 'view-formulas': formulas => view({ formulas }), 'zoom-100': () => view({ zoom: 100 }), 'zoom-selection': () => view({ zoom: Math.max(ZOOM.min, Math.min(ZOOM.max, app.zoomToFit(box()))) }), zoom: zoom => view({ zoom }),
    freeze(kind = 'toggle') { const s = sheet(), at = coordinate(address()), on = s.freezeRows > 0 || s.freezeColumns > 0; if (kind === 'none' || (kind === 'toggle' && on)) freeze(0, 0); else if (kind === 'row') freeze(1, 0); else if (kind === 'column') freeze(0, 1); else freeze(at.row || at.column ? at.row : 1, at.column); },
    'panel-documents': () => openPanel('documents'), 'panel-slides': () => openPanel('slides'), 'panel-tables': () => openPanel('tables'), 'panel-format': () => openPanel('format'), 'panel-skills': () => openPanel('skills'), browse: () => app.browse(),
  };
  /** Fold the groups under the selection, or every group when the selected cell is in none. */
  function fold(folded) {
    const r = box(), rows = sheet().rowLevels[r.startRow] !== undefined, columns = sheet().columnLevels[r.startCol] !== undefined;
    if (rows) send('foldLines', { axis: 'row', line: r.startRow, folded }); else if (columns) send('foldLines', { axis: 'col', line: r.startCol, folded });
    else if (Object.keys(sheet().rowLevels).length + Object.keys(sheet().columnLevels).length) send('batch', { commands: ['row', 'col'].map(axis => ({ type: 'foldLines', axis, folded })) }); else app.report('Group some rows or columns first.');
  }
  async function run(id, value) {
    if (!Object.hasOwn(COMMANDS, id)) throw new RangeError(`Unknown command: ${id}`);
    try { app.report(null); await COMMANDS[id](value); } catch (failure) { app.report(failure); }
  }
  return {
    run, ids: Object.keys(COMMANDS), get painting() { return painting; },
    /** Selecting cells while the painter is on gives them the copied look. */
    paint(target) { if (!painting) return false; const from = painting; painting = null; return send('copyFormat', { ...from, range: target }); },
    stopPainting() { if (painting) { painting = null; app.refresh(); } },
  };
}
