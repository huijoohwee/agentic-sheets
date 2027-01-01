import { addressOf, requireValue } from './schema.mjs';
import { OFFICE_LIMITS, parseA1Range, parseA1Ref } from './formula-parser.mjs';
import { structuralEdit } from './structural-edit.mjs';

export const ROW_HEIGHT = Object.freeze({ min: 16, max: 400 }), ZOOM = Object.freeze({ min: 50, max: 200 }), FONT_SIZE = Object.freeze({ min: 6, max: 72, usual: 11 });
export const FONTS = Object.freeze(['Aptos', 'Arial', 'Calibri', 'Cambria', 'Courier New', 'Georgia', 'Helvetica', 'Times New Roman', 'Verdana']);
export const PAPER = Object.freeze({ letter: [1, 8.5, 11], legal: [5, 8.5, 14], a4: [9, 8.27, 11.69], a3: [8, 11.69, 16.54], a5: [11, 5.83, 8.27] });
export const MARGINS = Object.freeze({ normal: [0.7, 0.75], narrow: [0.25, 0.75], wide: [1, 1] });
/** Ready-made cell looks. Each replaces the look of a cell and keeps its number format. */
export const CELL_STYLES = Object.freeze({
  normal: ['Normal', {}], title: ['Title', { bold: true, size: 18 }], heading: ['Heading', { bold: true, size: 13, border: 'bottom:medium' }], total: ['Total', { bold: true, border: 'top:thin bottom:double' }],
  good: ['Good', { fill: 'C6EFCE', color: '006100' }], neutral: ['Neutral', { fill: 'FFEB9C', color: '7F6000' }], bad: ['Bad', { fill: 'FFC7CE', color: '9C0006' }],
  input: ['Input', { fill: 'FFF2CC', color: '3F3F76', border: 'left:thin right:thin top:thin bottom:thin' }], calculation: ['Calculation', { fill: 'F2F2F2', color: 'B45309', bold: true, border: 'left:thin right:thin top:thin bottom:thin' }], note: ['Explanation', { italic: true, color: '5F6776' }],
});
/** What a sheet allows while it is protected. Everything else that changes cells is refused. */
export const SHEET_PERMISSIONS = Object.freeze({ format: 'Format cells', lines: 'Size, hide, insert and delete rows and columns', sort: 'Sort', filter: 'Use filters' });
const SIDES = ['left', 'right', 'top', 'bottom'];
const lineRange = (r, axis) => { const [first, last] = axis === 'row' ? [r.startRow, r.endRow] : [r.startCol, r.endCol]; return Array.from({ length: last - first + 1 }, (_, i) => first + i); };
const sortedUnique = list => [...new Set(list)].sort((a, b) => a - b);

/** The layout fields of a worksheet, cleaned on the way in. An older workbook without them opens with the usual layout. */
export function normalizeLayout(raw) {
  const indexes = (list, limit) => sortedUnique((Array.isArray(list) ? list : []).map(Number).filter(at => Number.isInteger(at) && at >= 0 && at < limit));
  const sizes = (map, least, most) => Object.fromEntries(Object.entries(map || {}).map(([at, size]) => [at, Math.round(+size)]).filter(([at, size]) => /^\d+$/.test(at) && size >= least && size <= most));
  return {
    rowHeights: sizes(raw.rowHeights, ROW_HEIGHT.min, ROW_HEIGHT.max), hiddenRows: indexes(raw.hiddenRows, OFFICE_LIMITS.rows), hiddenColumns: indexes(raw.hiddenColumns, OFFICE_LIMITS.columns),
    rowLevels: sizes(raw.rowLevels, 1, 7), columnLevels: sizes(raw.columnLevels, 1, 7), view: structuredClone(raw.view || {}), page: structuredClone(raw.page || {}),
    protection: raw.protection ? structuredClone(raw.protection) : null, scenarios: structuredClone(raw.scenarios || []), pivots: structuredClone(raw.pivots || []),
  };
}

/** A worksheet saved by an earlier version, with the layout fields it lacks. */
export const withLayout = sheet => sheet.view && sheet.page && sheet.pivots ? sheet : { columnWidths: {}, charts: [], ...normalizeLayout(sheet), ...sheet };

const merge = (sheet, address, change) => {
  const next = { ...(sheet.styles[address] || {}), ...change };
  for (const [key, value] of Object.entries(next)) if (value === null || value === undefined || value === false || value === '') delete next[key];
  if (Object.keys(next).length) sheet.styles[address] = next; else delete sheet.styles[address];
};
const borderOf = style => new Map(String(style?.border ?? '').split(' ').filter(Boolean).map(side => side.split(':')));
const setSide = (sheet, address, side, line) => { const sides = borderOf(sheet.styles[address]); if (line) sides.set(side, line); else sides.delete(side); merge(sheet, address, { border: SIDES.filter(name => sides.has(name)).map(name => `${name}:${sides.get(name)}`).join(' ') }); };

/** Draw lines on a range: every edge, only the outline, one side, or none. A shared edge is cleared on both of its cells. */
function setBorders(sheet, r, kind, line = 'thin') {
  requireValue(['all', 'outline', 'none', ...SIDES].includes(kind) && /^(?:thin|medium|thick|double|dotted|dashed)$/.test(line), 'INVALID', 'Unknown border');
  const neighbour = { left: [0, -1, 'right'], right: [0, 1, 'left'], top: [-1, 0, 'bottom'], bottom: [1, 0, 'top'] };
  for (let row = r.startRow; row <= r.endRow; row++) for (let column = r.startCol; column <= r.endCol; column++) {
    const edge = { left: column === r.startCol, right: column === r.endCol, top: row === r.startRow, bottom: row === r.endRow };
    for (const side of SIDES) {
      if (kind === 'none') {
        setSide(sheet, addressOf(row, column), side, null);
        const [down, across, other] = neighbour[side], next = [row + down, column + across];
        if (edge[side] && next.every(at => at >= 0) && sheet.styles[addressOf(...next)]?.border) setSide(sheet, addressOf(...next), other, null);
      } else if (kind === 'all' || (edge[side] && (kind === 'outline' || kind === side))) setSide(sheet, addressOf(row, column), side, line);
    }
  }
}

/** Add or remove a decimal place in a number format. */
export function stepDecimals(code, step) {
  const named = { general: step > 0 ? '0' : 'General', currency: '$#,##0.00', accounting: '$#,##0.00;($#,##0.00);"-"', percent: '0.0%', integer: '#,##0', decimal2: '#,##0.00' }[code ?? 'general'] ?? code;
  if (named === 'General' || /[ymdhs]/i.test(named.replace(/"[^"]*"|\[[^\]]*\]/g, ''))) return code ?? 'general';
  return named.split(';').map(part => part.replace(/0(?:\.(0+))?(?![0#,.])/, (_, places = '') => { const count = Math.max(0, Math.min(10, places.length + step)); return count ? `0.${'0'.repeat(count)}` : '0'; })).join(';');
}

const LINE_COMMANDS = {
  setRowHeight(sheet, p, r) {
    const height = Math.round(Number(p.height));
    requireValue(p.height == null || (height >= ROW_HEIGHT.min && height <= ROW_HEIGHT.max), 'INVALID', `Row height must be ${ROW_HEIGHT.min} to ${ROW_HEIGHT.max} pixels`);
    for (const row of typeof p.row === 'number' ? [p.row] : lineRange(r(), 'row')) if (p.height == null) delete sheet.rowHeights[row]; else sheet.rowHeights[row] = height;
  },
  setColumnWidths(sheet, p) { for (const [column, width] of Object.entries(p.widths || {})) sheet.columnWidths[column] = Math.max(48, Math.min(640, Math.round(width))); },
  setLinesHidden(sheet, p, r) {
    const key = p.axis === 'row' ? 'hiddenRows' : 'hiddenColumns', size = p.axis === 'row' ? sheet.rows : sheet.columns, lines = lineRange(r(), p.axis), now = new Set(sheet[key]);
    for (const line of lines) if (p.hidden) now.add(line); else now.delete(line);
    requireValue([...now].filter(line => line < size).length < size, 'INVALID', `One ${p.axis === 'row' ? 'row' : 'column'} must stay visible`);
    sheet[key] = sortedUnique([...now]);
  },
  /** Group lines one level deeper, or one level out. Ungrouped lines are shown again. */
  groupLines(sheet, p, r) {
    const [levels, hidden] = p.axis === 'row' ? ['rowLevels', 'hiddenRows'] : ['columnLevels', 'hiddenColumns'], step = p.ungroup ? -1 : 1;
    for (const line of lineRange(r(), p.axis)) {
      const level = (sheet[levels][line] ?? 0) + step; requireValue(level <= 7, 'LIMIT', 'Groups can be at most 7 levels deep');
      if (level > 0) sheet[levels][line] = level; else { delete sheet[levels][line]; if (p.ungroup) sheet[hidden] = sheet[hidden].filter(at => at !== line); }
    }
  },
  /** Fold or open every group at a level and deeper, or the one group that holds a line. */
  foldLines(sheet, p) {
    const [levels, hidden] = p.axis === 'row' ? ['rowLevels', 'hiddenRows'] : ['columnLevels', 'hiddenColumns'], all = Object.keys(sheet[levels]).map(Number).sort((a, b) => a - b); let lines;
    if (p.line !== undefined) {
      const level = sheet[levels][p.line]; if (!level) return;
      const inside = at => (sheet[levels][at] ?? 0) >= level; let first = p.line, last = p.line; while (inside(first - 1)) first--; while (inside(last + 1)) last++;
      lines = all.filter(at => at >= first && at <= last);
    } else lines = all.filter(at => sheet[levels][at] >= (p.level ?? 1));
    const chosen = new Set(lines); sheet[hidden] = sortedUnique([...sheet[hidden].filter(at => !chosen.has(at)), ...(p.folded ? lines : [])]);
  },
  setView(sheet, p) {
    const view = { ...sheet.view };
    for (const key of ['gridlines', 'headings', 'formulas', 'focus']) if (p[key] !== undefined) view[key] = Boolean(p[key]);
    if (p.zoom !== undefined) { requireValue(p.zoom >= ZOOM.min && p.zoom <= ZOOM.max, 'INVALID', `Zoom must be ${ZOOM.min} to ${ZOOM.max} percent`); view.zoom = Math.round(p.zoom); }
    for (const [key, usual] of [['gridlines', true], ['headings', true], ['formulas', false], ['focus', false], ['zoom', 100]]) if (view[key] === usual) delete view[key];
    sheet.view = view;
  },
  setPage(sheet, p) {
    const page = { ...sheet.page }, { orientation, paper, margins, scale, fitWidth, fitHeight } = p;
    requireValue((!orientation || ['portrait', 'landscape'].includes(orientation)) && (!paper || PAPER[paper]) && (!margins || MARGINS[margins]) && (scale == null || (scale >= 10 && scale <= 400)) && [fitWidth, fitHeight].every(count => count == null || (Number.isInteger(count) && count >= 1 && count <= 99)), 'INVALID', 'Unknown page setting');
    for (const key of ['orientation', 'paper', 'margins', 'scale', 'fitWidth', 'fitHeight', 'header', 'footer', 'printGridlines', 'printHeadings', 'titleRows', 'titleColumns', 'rowBreaks', 'columnBreaks']) if (key in p) { if (p[key] === null || p[key] === '' || p[key] === false) delete page[key]; else page[key] = structuredClone(p[key]); }
    if ('printArea' in p) { const r = p.printArea && parseA1Range(p.printArea); requireValue(!p.printArea || r, 'REFERENCE', 'Invalid print area'); if (r) page.printArea = `${r.start}:${r.end}`; else delete page.printArea; }
    sheet.page = page;
  },
  setProtection(sheet, p) { sheet.protection = p.on === false ? null : { allow: Object.keys(SHEET_PERMISSIONS).filter(name => (p.allow || []).includes(name)) }; },
  setLocked(sheet, p, r) { for (const address of r().addresses) merge(sheet, address, { unlocked: !p.locked }); },
  setTabColor(sheet, p) { requireValue(p.color == null || /^#[0-9a-f]{6}$/i.test(p.color), 'INVALID', 'Unknown color'); sheet.tabColor = p.color ?? null; },
  setBorders(sheet, p, r) { setBorders(sheet, r(), p.kind, p.line); },
  setCellStyle(sheet, p, r) { const look = CELL_STYLES[p.name]?.[1]; requireValue(look, 'INVALID', 'Unknown cell style'); for (const address of r().addresses) { const { numfmt, unlocked } = sheet.styles[address] ?? {}; delete sheet.styles[address]; merge(sheet, address, { ...look, numfmt, unlocked }); } },
  stepDecimals(sheet, p, r) { for (const address of r().addresses) { const numfmt = stepDecimals(sheet.styles[address]?.numfmt, p.step); merge(sheet, address, { numfmt: numfmt === 'general' ? null : numfmt }); } },
  stepFontSize(sheet, p, r) { for (const address of r().addresses) { const size = Math.max(FONT_SIZE.min, Math.min(FONT_SIZE.max, (sheet.styles[address]?.size ?? FONT_SIZE.usual) + p.step)); merge(sheet, address, { size: size === FONT_SIZE.usual ? null : size }); } },
  /** Copy the look of one range onto another, repeating it as often as it fits. */
  copyFormat(sheet, p, r, book) {
    const from = parseA1Range(p.from), owner = book.sheets[p.fromSheetId] ?? sheet, to = r(); requireValue(from, 'REFERENCE', 'Invalid range');
    const height = from.endRow - from.startRow + 1, width = from.endCol - from.startCol + 1, single = to.start === to.end, looks = from.addresses.map(address => structuredClone(owner.styles[address]));
    for (let row = to.startRow; row <= (single ? to.startRow + height - 1 : to.endRow); row++) for (let column = to.startCol; column <= (single ? to.startCol + width - 1 : to.endCol); column++) {
      if (row >= OFFICE_LIMITS.rows || column >= OFFICE_LIMITS.columns) continue;
      const look = looks[((row - to.startRow) % height) * width + (column - to.startCol) % width], address = addressOf(row, column); if (look) sheet.styles[address] = structuredClone(look); else delete sheet.styles[address];
    }
  },
  /** Clear one layer of a range: contents, formats, comments and notes, links, rules, or all of them. */
  clearLayer(sheet, p, r, book) {
    const { addresses } = r(), inside = new Set(addresses), layers = { contents: ['cells', 'sparklines'], formats: ['styles'], notes: ['notes'], links: ['hyperlinks'], all: ['cells', 'sparklines', 'styles', 'notes', 'hyperlinks'] }[p.layer ?? 'all'] ?? [];
    for (const key of layers) for (const address of addresses) delete sheet[key][address];
    if (['formats', 'rules', 'all'].includes(p.layer ?? 'all')) sheet.conditionalRules = sheet.conditionalRules.filter(rule => !parseA1Range(rule.range || 'A1', sheet)?.addresses.every(address => inside.has(address)));
    if (['rules', 'all'].includes(p.layer ?? 'all')) for (const key of Object.keys(sheet.validations)) if (parseA1Range(key)?.addresses.every(address => inside.has(address))) delete sheet.validations[key];
    if (['notes', 'all'].includes(p.layer ?? 'all')) book.comments = book.comments.filter(comment => { const bang = comment.targetId?.lastIndexOf('!') ?? -1, key = comment.targetId?.slice(0, bang); return bang < 0 || ![sheet.sheetId, sheet.name].includes(key) || !inside.has(comment.targetId.slice(bang + 1)); });
  },
  insertCells(sheet, p, r, book) { shiftCells(sheet, r(), p.shift === 'right' ? 'col' : 'row', 1, book); },
  deleteCells(sheet, p, r, book) { shiftCells(sheet, r(), p.shift === 'left' ? 'col' : 'row', -1, book); },
  saveScenario(sheet, p, r) {
    const name = String(p.name ?? '').trim(), cells = p.cells ?? Object.fromEntries(r().addresses.map(address => [address, structuredClone(sheet.cells[address] ?? null)]));
    requireValue(name && name.length <= 60, 'INVALID', 'Name the scenario'); requireValue(Object.keys(cells).length <= 32 && Object.values(cells).every(cell => cell?.type !== 'formula'), 'INVALID', 'A scenario holds up to 32 cells with plain values');
    sheet.scenarios = [...sheet.scenarios.filter(item => item.name.toLowerCase() !== name.toLowerCase()), { name, cells }];
  },
  deleteScenario(sheet, p) { sheet.scenarios = sheet.scenarios.filter(item => item.name !== p.name); },
  applyScenario(sheet, p) { const found = sheet.scenarios.find(item => item.name === p.name); requireValue(found, 'REFERENCE', 'Scenario not found'); for (const [address, cell] of Object.entries(found.cells)) if (cell) sheet.cells[address] = structuredClone(cell); else delete sheet.cells[address]; },
};
function shiftCells(sheet, r, axis, sign, book) {
  const [index, count, first, last] = axis === 'row' ? [r.startRow, r.endRow - r.startRow + 1, r.startCol, r.endCol] : [r.startCol, r.endCol - r.startCol + 1, r.startRow, r.endRow];
  structuralEdit(book, sheet, axis, index, sign * count, { first, last });
}

/** Run a layout or look command. Returns false when the command belongs elsewhere. */
export function applySheetCommand(book, sheet, type, p, rangeOf) {
  if (!Object.hasOwn(LINE_COMMANDS, type)) return false;
  LINE_COMMANDS[type](sheet, p, () => rangeOf(sheet, p.range), book);
  return true;
}

const LOOK = new Set(['setStyle', 'setNumberFormat', 'setBorders', 'setCellStyle', 'stepDecimals', 'stepFontSize', 'copyFormat', 'addConditionalRule', 'deleteConditionalRule', 'mergeRange', 'unmergeRange']);
const LINES = new Set(['insertRows', 'deleteRows', 'insertColumns', 'deleteColumns', 'setColumnWidth', 'setColumnWidths', 'setRowHeight', 'setLinesHidden', 'groupLines', 'foldLines']);
const FREE = new Set(['setActiveSheet', 'setWorkbookName', 'setView', 'setPage', 'setProtection', 'setTabColor', 'addSheet', 'duplicateSheet', 'reorderSheet', 'setSheetHidden', 'setFreeze', 'addComment', 'replyComment', 'resolveComment', 'deleteComment',
  'upsertTable', 'deleteTable', 'upsertDocument', 'deleteDocument', 'upsertPresentation', 'deletePresentation', 'setNamedRange', 'deleteNamedRange', 'renameSheet']);
/** Stop a change that a protected sheet does not allow. Unlocked cells stay open for typing. */
export function checkProtection(sheet, type, p, rangeOf) {
  if (!sheet?.protection || FREE.has(type)) return;
  const allow = new Set(sheet.protection.allow), open = (name, set) => allow.has(name) && set.has(type);
  if (open('format', LOOK) || open('lines', LINES) || (allow.has('sort') && type === 'sortRange') || (allow.has('filter') && type === 'setFilter')) return;
  const touched = type === 'setCells' ? (Array.isArray(p.changes) ? p.changes.map(item => item.address) : Object.keys(p.cells || {})) : ['clearRange', 'clearLayer'].includes(type) && (p.layer ?? 'contents') === 'contents' ? rangeOf(sheet, p.range).addresses : null;
  const free = touched?.every(address => sheet.styles[parseA1Ref(address)?.address]?.unlocked);
  requireValue(touched?.length && free, 'PROTECTED', `${sheet.name} is protected. Turn off protection on the Review tab to change it.`);
}
