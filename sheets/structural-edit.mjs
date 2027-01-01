import { addressOf, requireValue } from './schema.mjs';
import { OFFICE_LIMITS, mapFormulaReferences, parseA1Range, parseA1Ref, shiftFormulaTokens, shiftRangeText, shiftSpan } from './formula-parser.mjs';

const CELL_MAPS = ['cells', 'styles', 'hyperlinks', 'notes', 'sparklines'];
const mapStrings = (value, map) => typeof value === 'string' ? map(value) : Array.isArray(value) ? value.map(item => mapStrings(item, map))
  : value && typeof value === 'object' ? Object.fromEntries(Object.entries(value).map(([key, item]) => [key, mapStrings(item, map)])) : value;
const rewriteFormulas = (book, map) => {
  for (const sheet of Object.values(book.sheets)) for (const [address, cell] of Object.entries(sheet.cells)) {
    if (cell.type === 'formula') sheet.cells[address] = { type: 'formula', value: map(cell.value, sheet) };
  }
};

/** Rewrite `{{Sheet!A1}}` bindings in documents and slides. Bindings without a sheet follow the active sheet and stay as written. */
export function mapLiveBindings(book, map) {
  const rewrite = text => text.replace(/\{\{([^{}\n]+)!([^{}\n!]+)\}\}/g, (token, sheet, range) => {
    const next = map(sheet.trim().replace(/^'|'$/g, '').replaceAll("''", "'"), range.trim());
    return next ? `{{${next.sheet}!${next.range}}}` : token;
  });
  book.documents = mapStrings(book.documents, rewrite); book.presentations = mapStrings(book.presentations, rewrite);
}

/** Point names, comments, table sources and live bindings at a range's new place. `map` returns null when the range is gone. */
function remapWorkbookReferences(book, sheet, map) {
  const isSheet = key => key === sheet.sheetId || key.toLowerCase() === sheet.name.toLowerCase();
  for (const [name, target] of Object.entries(book.namedRanges)) if (target.sheetId === sheet.sheetId) {
    const range = map(target.range); if (range) target.range = range; else delete book.namedRanges[name];
  }
  book.comments = book.comments.flatMap(comment => {
    const bang = comment.targetId?.lastIndexOf('!') ?? -1;
    if (bang < 0 || !isSheet(comment.targetId.slice(0, bang))) return [comment];
    const range = map(comment.targetId.slice(bang + 1));
    return range ? [{ ...comment, targetId: `${comment.targetId.slice(0, bang)}!${range}` }] : [];
  });
  for (const table of Object.values(book.tables)) if (table.sheetId === sheet.sheetId && table.range) {
    const range = map(table.range); if (range) table.range = range; else delete table.range;
  }
  mapLiveBindings(book, (key, range) => isSheet(key) ? { sheet: key, range: map(range) ?? '#REF!' } : null);
}

/** Each sheet keeps its sizes, hidden lines and outline levels by line number. */
const LINE_MAPS = { row: ['rowHeights', 'rowLevels'], col: ['columnWidths', 'columnLevels'] }, HIDDEN = { row: 'hiddenRows', col: 'hiddenColumns' }, BREAKS = { row: 'rowBreaks', col: 'columnBreaks' };

/**
 * Insert (`delta` > 0) or delete (`delta` < 0) rows or columns, keeping every reference on the same data.
 * With `band`, only the cells in those columns (or rows) move, as when cells are inserted rather than whole lines.
 */
export function structuralEdit(book, sheet, axis, index, delta, band = null) {
  const size = axis === 'row' ? 'rows' : 'columns', at = Math.max(0, Math.trunc(index ?? 0));
  const inBand = text => { const r = parseA1Range(text); return !r || (axis === 'row' ? r.startCol >= band.first && r.endCol <= band.last : r.startRow >= band.first && r.endRow <= band.last); };
  const shift = text => band && !inBand(text) ? text : shiftRangeText(text, axis, at, delta), shiftKeys = map => Object.fromEntries(Object.entries(map || {}).flatMap(([key, value]) => { const next = shift(key); return next ? [[next, value]] : []; }));
  if (delta > 0) requireValue(Object.keys(sheet.cells).every(shift), 'LIMIT', `Inserting here would push cells past the worksheet's ${OFFICE_LIMITS[size]} ${size}`);
  if (band) {
    const split = (sheet.merges || []).some(({ start, end }) => { const r = parseA1Range(`${start}:${end}`), [low, high, from] = axis === 'row' ? [r.startCol, r.endCol, r.endRow] : [r.startRow, r.endRow, r.endCol]; return from >= at && low <= band.last && high >= band.first && (low < band.first || high > band.last); });
    requireValue(!split, 'INVALID', 'This would split a merged cell. Unmerge it first.');
    if (delta > 0) sheet[size] = Math.min(OFFICE_LIMITS[size], sheet[size] + delta);
  } else sheet[size] = Math.min(OFFICE_LIMITS[size], Math.max(1, sheet[size] + delta));
  for (const key of [...CELL_MAPS, 'validations']) sheet[key] = shiftKeys(sheet[key]);
  const shiftRanges = list => (list || []).flatMap(item => { const range = shift(item.range || 'A1'); return range ? [{ ...item, range }] : []; });
  sheet.conditionalRules = shiftRanges(sheet.conditionalRules); sheet.charts = shiftRanges(sheet.charts);
  sheet.sparklines = Object.fromEntries(Object.entries(sheet.sparklines).flatMap(([address, spark]) => { const range = shift(spark.range); return range ? [[address, { ...spark, range }]] : []; }));
  sheet.merges = (sheet.merges || []).flatMap(merge => {
    const range = shift(`${merge.start}:${merge.end}`); if (!range) return [];
    const [start, end] = range.split(':'); return start === end ? [] : [{ start, end }];
  });
  if (sheet.filter) { const range = shift(sheet.filter.range); sheet.filter = range ? { ...sheet.filter, range } : null; }
  if (!band) {
    const line = key => { const number = /^\d+$/.test(key) ? +key : axis === 'col' ? parseA1Ref(`${key}1`)?.column : undefined, next = number === undefined ? null : shiftSpan(number, number, at, delta); return next && next[0] < OFFICE_LIMITS[size] ? next[0] : null; };
    const shiftIndex = map => Object.fromEntries(Object.entries(map || {}).flatMap(([key, value]) => { const next = line(key); return next === null ? [] : [[next, value]]; }));
    const shiftList = list => (list || []).map(line).filter(next => next !== null);
    for (const key of LINE_MAPS[axis]) sheet[key] = shiftIndex(sheet[key]);
    sheet[HIDDEN[axis]] = shiftList(sheet[HIDDEN[axis]]);
    if (sheet.page?.[BREAKS[axis]]) sheet.page[BREAKS[axis]] = shiftList(sheet.page[BREAKS[axis]]);
    if (sheet.page?.printArea) sheet.page.printArea = shift(sheet.page.printArea);
    if (axis === 'col' && sheet.filter) sheet.filter.predicates = shiftIndex(sheet.filter.predicates);
  }
  remapWorkbookReferences(book, sheet, shift);
  rewriteFormulas(book, (formula, owner) => shiftFormulaTokens(formula, { sheetName: sheet.name, currentSheet: owner.name, axis, index: at, delta, band }));
}

/** Move cells within a worksheet. Formulas, names and bindings that point inside the moved range follow it. */
export function moveRange(book, sheet, rangeText, to) {
  const from = parseA1Range(rangeText), target = parseA1Ref(to);
  requireValue(from && target, 'REFERENCE', 'Invalid range');
  const rows = target.row - from.startRow, columns = target.column - from.startCol;
  requireValue(from.endRow + rows < OFFICE_LIMITS.rows && from.endCol + columns < OFFICE_LIMITS.columns, 'LIMIT', 'The moved cells do not fit on this worksheet');
  if (!rows && !columns) return;
  const place = at => addressOf(at.row + rows, at.column + columns);
  for (const key of CELL_MAPS) {
    const taken = from.addresses.map(address => [place(parseA1Ref(address)), sheet[key][address]]);
    for (const address of from.addresses) delete sheet[key][address];
    for (const [address, value] of taken) if (value === undefined) delete sheet[key][address]; else sheet[key][address] = value;
  }
  const within = (start, end) => [start, end].every(at => at.row >= from.startRow && at.row <= from.endRow && at.column >= from.startCol && at.column <= from.endCol);
  const move = text => {
    const [first, last = first] = text.split(':').map(part => parseA1Ref(part));
    return !first || !last || !within(first, last) ? text : text.includes(':') ? `${place(first)}:${place(last)}` : place(first);
  };
  sheet.merges = sheet.merges.map(merge => { const [start, end] = move(`${merge.start}:${merge.end}`).split(':'); return { start, end }; });
  sheet.charts = (sheet.charts || []).map(chart => ({ ...chart, range: move(chart.range) }));
  for (const spark of Object.values(sheet.sparklines)) spark.range = move(spark.range);
  sheet.rows = Math.max(sheet.rows, from.endRow + rows + 1); sheet.columns = Math.max(sheet.columns, from.endCol + columns + 1);
  remapWorkbookReferences(book, sheet, move);
  rewriteFormulas(book, (formula, owner) => mapFormulaReferences(formula, ({ sheet: name, start, end }) => {
    if ((name ?? owner.name).toLowerCase() !== sheet.name.toLowerCase() || !within(start, end)) return { start, end };
    return { start: { row: start.row + rows, column: start.column + columns }, end: { row: end.row + rows, column: end.column + columns } };
  }));
}
