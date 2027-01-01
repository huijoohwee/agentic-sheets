import { addressOf, requireValue } from './schema.mjs';
import { OFFICE_LIMITS, offsetFormulaReferences, parseA1Range, parseA1Ref } from './formula-parser.mjs';
import { evaluateOfficeWorkbook, parseOfficeCell } from './formula-engine.mjs';
import { box, cellOf, span } from './fill-series.mjs';
import { findRoot } from './formula-library.mjs';
import { reduce } from './pivot.mjs';

/** Data tools plan their work as `{ changes }`, a list for the `setCells` command, so each one is a single undo step. */
const valueKey = value => value === null || value === undefined || value === '' ? '' : typeof value === 'string' ? 's' + value.toLowerCase() : typeof value + String(value);
const results = (book, sheet) => evaluateOfficeWorkbook(book).sheets[sheet.sheetId] ?? {};
const valueAt = (sheet, found, row, column) => { const address = addressOf(row, column); return found[address]?.error ? found[address].display : found[address]?.value ?? sheet.cells[address]?.value ?? null; };
const sheetOf = (book, sheetId) => { const sheet = book.sheets[sheetId ?? book.activeSheetId]; requireValue(sheet, 'REFERENCE', 'Worksheet not found'); return sheet; };
const fits = (row, column) => requireValue(row < OFFICE_LIMITS.rows && column < OFFICE_LIMITS.columns, 'LIMIT', 'The result does not fit on this worksheet from here');

/** The filled block around a cell, bounded by empty rows and columns. */
export function dataRegion(sheet, address) {
  const at = parseA1Ref(address); requireValue(at, 'REFERENCE', 'Invalid address');
  let r = { startRow: at.row, endRow: at.row, startCol: at.column, endCol: at.column };
  const cells = Object.keys(sheet.cells).map(key => parseA1Ref(key));
  for (let grown = true; grown;) {
    grown = false;
    for (const { row, column } of cells) if (row >= r.startRow - 1 && row <= r.endRow + 1 && column >= r.startCol - 1 && column <= r.endCol + 1 && (row < r.startRow || row > r.endRow || column < r.startCol || column > r.endCol)) {
      r = { startRow: Math.min(r.startRow, row), endRow: Math.max(r.endRow, row), startCol: Math.min(r.startCol, column), endCol: Math.max(r.endCol, column) }; grown = true;
    }
  }
  return `${addressOf(r.startRow, r.startCol)}:${addressOf(r.endRow, r.endCol)}`;
}

/** Keep the first of each repeated row. Rows below move up inside the range, and formulas follow their new row. */
export function removeDuplicates(book, { sheetId, range, columns, hasHeader = true }) {
  const sheet = sheetOf(book, sheetId), r = box(range, sheet), found = results(book, sheet), first = r.startRow + (hasHeader ? 1 : 0), keys = columns?.length ? columns : span(r.startCol, r.endCol), seen = new Set(), kept = [];
  for (const row of span(first, r.endRow)) {
    const values = span(r.startCol, r.endCol).map(column => valueAt(sheet, found, row, column)), key = JSON.stringify(keys.map(column => valueKey(valueAt(sheet, found, row, column))));
    if (values.every(value => value === null) || !seen.has(key)) { kept.push(row); if (values.some(value => value !== null)) seen.add(key); }
  }
  const rows = span(first, r.endRow), removed = rows.length - kept.length, changes = [];
  if (removed) rows.forEach((row, i) => { const from = kept[i]; if (from !== row) for (const column of span(r.startCol, r.endCol)) { const source = from === undefined ? undefined : addressOf(from, column), cell = source && sheet.cells[source]; changes.push({ address: addressOf(row, column), style: (source && sheet.styles[source]) ?? null, cell: cell?.type === 'formula' ? { type: 'formula', value: offsetFormulaReferences(cell.value, row - from, 0) } : cell ?? null }); } });
  return { changes, removed, kept: kept.length };
}

/** Split text in one column across the columns to its right, at a mark or at fixed positions. */
export function textToColumns(book, { sheetId, range, delimiter = ',', widths, merge = false }) {
  const sheet = sheetOf(book, sheetId), r = box(range, sheet), found = results(book, sheet), changes = []; let widest = 1;
  requireValue(r.startCol === r.endCol, 'INVALID', 'Select cells in one column'); requireValue(widths?.length || delimiter, 'INVALID', 'Choose where to split');
  for (const row of span(r.startRow, r.endRow)) {
    const value = valueAt(sheet, found, row, r.startCol); if (value === null) continue;
    const text = String(value), parts = widths?.length ? [0, ...widths].map((from, i, all) => text.slice(from, all[i + 1])) : splitText(text, delimiter, merge);
    widest = Math.max(widest, parts.length);
    parts.forEach((part, i) => { fits(row, r.startCol + i); changes.push({ address: addressOf(row, r.startCol + i), cell: parseOfficeCell(part.trim().replace(/^=/, "'=")) }); });
  }
  const covers = changes.filter(({ address }) => { const at = parseA1Ref(address); return at.column > r.startCol && sheet.cells[address]; }).length;
  return { changes, columns: widest, covers };
}
function splitText(text, mark, merge) {
  const out = []; let part = '', quoted = false;
  for (let i = 0; i < text.length; i++) {
    if (text[i] === '"' && (quoted || part === '')) { if (quoted && text[i + 1] === '"') { part += '"'; i++; } else quoted = !quoted; }
    else if (!quoted && text.startsWith(mark, i)) { if (!(merge && part === '')) out.push(part); part = ''; i += mark.length - 1; }
    else part += text[i];
  }
  return [...out, part];
}

/** Learn a pattern from examples typed beside the data, and fill the rest of the column with it. */
export function flashFill(book, { sheetId, address }) {
  const sheet = sheetOf(book, sheetId), at = parseA1Ref(address), found = results(book, sheet), region = box(dataRegion(sheet, address)), rows = span(region.startRow, region.endRow);
  const inputs = span(region.startCol, region.endCol).filter(column => column !== at.column), shown = (row, column) => { const value = valueAt(sheet, found, row, column); return value === null ? '' : String(value); };
  // A first row that is not made from its neighbours is a heading, unless it is the only example.
  const typed = rows.filter(row => sheet.cells[addressOf(row, at.column)]), heading = typed.length > 1 && typed[0] === region.startRow && !inputs.some(column => derive(shown(typed[0], column), shown(typed[0], at.column)));
  const examples = heading ? typed.slice(1) : typed;
  requireValue(inputs.length && examples.length, 'INVALID', 'Type one example beside the data first');
  const programs = learn(examples.map(row => ({ inputs: inputs.map(column => shown(row, column)), output: shown(row, at.column) })));
  requireValue(programs, 'INVALID', 'No clear pattern was found. Type another example.');
  const changes = rows.filter(row => !sheet.cells[addressOf(row, at.column)]).flatMap(row => { const value = programs(inputs.map(column => shown(row, column))); return value === null || value === '' ? [] : [{ address: addressOf(row, at.column), cell: { type: 'text', value } }]; });
  return { changes };
}
const PIECES = text => [...text.matchAll(/[A-Za-z]+|\d+/g)].map(match => match[0]);
const CASES = [['as written', text => text], ['upper', text => text.toUpperCase()], ['lower', text => text.toLowerCase()], ['title', text => text.toLowerCase().replace(/\b[a-z]/g, letter => letter.toUpperCase())]];
/** Every way one input could produce a piece of output: the whole text, one word from either end, or its first letters. */
function sources(inputs) {
  return inputs.flatMap((text, column) => {
    const words = PIECES(text), list = [[`${column}:all`, text]]; words.forEach((word, i) => { list.push([`${column}:w${i}`, word], [`${column}:e${words.length - i}`, word]); for (const size of [1, 2, 3]) if (word.length > size) list.push([`${column}:w${i}:${size}`, word.slice(0, size)], [`${column}:e${words.length - i}:${size}`, word.slice(0, size)]); }); return list;
  });
}
const derive = (input, output) => output !== '' && sources([input]).some(([, text]) => text.length > 1 && output.toLowerCase().includes(text.toLowerCase()));
function learn(examples) {
  let options = null;
  for (const { inputs, output } of examples) {
    const found = new Set(), parts = sources(inputs).filter(([, text]) => text), walk = (rest, plan, used, depth) => {
      if (found.size > 4000 || depth > 7) return; if (!rest) { if (used) found.add(JSON.stringify(plan)); return; }
      for (const [id, text] of parts) for (const [name, shape] of CASES) { const piece = shape(text); if (piece && rest.startsWith(piece) && (name === 'as written' || piece !== text)) walk(rest.slice(piece.length), [...plan, [id, name]], true, depth + 1); }
      const mark = /^[^A-Za-z0-9]+/.exec(rest)?.[0] ?? (used ? null : /^[A-Za-z]{1,12}(?=[^A-Za-z])/.exec(rest)?.[0]); if (mark) walk(rest.slice(mark.length), [...plan, mark], used, depth + 1);
    };
    walk(output, [], false, 0); options = options ? new Set([...options].filter(plan => found.has(plan))) : found;
  }
  // The shortest plan is the plainest reading. A whole value beats its pieces, and words count from the start.
  const plan = [...(options ?? [])].map(text => JSON.parse(text)).sort((a, b) => a.length - b.length || JSON.stringify(a).split(':e').length - JSON.stringify(b).split(':e').length || a.flat().filter(part => part !== 'as written').join().length - b.flat().filter(part => part !== 'as written').join().length)[0];
  return plan && (inputs => { const now = new Map(sources(inputs)); let out = ''; for (const step of plan) { if (typeof step === 'string') { out += step; continue; } const text = now.get(step[0]); if (text === undefined) return null; out += CASES.find(([name]) => name === step[1])[1](text); } return out; });
}

/** Insert a total under each group of equal values. The data must be sorted by the grouping column. */
export function subtotalRows(book, { sheetId, range, groupBy, columns, kind = 'sum' }) {
  const sheet = sheetOf(book, sheetId), r = box(range, sheet), found = results(book, sheet), code = { sum: 9, count: 3, average: 1, max: 4, min: 5 }[kind], name = { sum: 'Total', count: 'Count', average: 'Average', max: 'Max', min: 'Min' }[kind]; requireValue(code && columns?.length && r.endRow > r.startRow, 'INVALID', 'Choose the columns to total');
  const groups = []; for (const row of span(r.startRow + 1, r.endRow)) { const value = valueAt(sheet, found, row, groupBy); if (groups.at(-1) && valueKey(groups.at(-1).value) === valueKey(value)) groups.at(-1).end = row; else groups.push({ value, start: row, end: row }); }
  requireValue(r.endRow + groups.length + 1 < OFFICE_LIMITS.rows, 'LIMIT', 'The subtotals do not fit on this worksheet');
  const label = addressOf(0, groupBy).slice(0, -1), commands = [], letter = column => addressOf(0, column).slice(0, -1);
  groups.forEach((group, i) => { const row = group.end + 1 + i; commands.push({ type: 'insertRows', index: row, count: 1 }, { type: 'setCells', changes: [{ address: label + (row + 1), cell: { type: 'text', value: `${group.value ?? '(blank)'} ${name}` }, style: { bold: true } }, ...columns.map(column => ({ address: addressOf(row, column), style: { ...(sheet.styles[addressOf(group.start, column)] ?? {}), bold: true }, cell: { type: 'formula', value: `=SUBTOTAL(${code}, ${letter(column)}${group.start + i + 1}:${letter(column)}${row})` } }))] }, { type: 'groupLines', axis: 'row', range: `A${group.start + i + 1}:A${row}` }); });
  return { commands, groups: groups.length };
}

/** Combine ranges of the same shape, or ranges that share their row and column labels, into one table. */
export function consolidate(book, { ranges, kind = 'sum', labels = true, to, sheetId }) {
  const parts = ranges.map(text => { const bang = text.lastIndexOf('!'), key = text.slice(0, Math.max(0, bang)).replace(/^'|'$/g, ''), sheet = bang < 0 ? sheetOf(book, sheetId) : Object.values(book.sheets).find(item => item.name.toLowerCase() === key.toLowerCase()); requireValue(sheet, 'REFERENCE', `Worksheet not found: ${key}`); return { sheet, r: box(text.slice(bang + 1), sheet), found: results(book, sheet) }; });
  const rows = new Map(), columns = new Map(), values = new Map(), start = parseA1Ref(to), changes = []; requireValue(parts.length && start, 'INVALID', 'Choose the ranges and where the result goes');
  const shift = labels ? 1 : 0, place = (map, key, label) => { if (!map.has(key)) map.set(key, { at: map.size, label }); return map.get(key).at; };
  for (const { sheet, r, found } of parts) for (const row of span(r.startRow + shift, r.endRow)) for (const column of span(r.startCol + shift, r.endCol)) {
    const rowLabel = labels ? valueAt(sheet, found, row, r.startCol) : row - r.startRow, columnLabel = labels ? valueAt(sheet, found, r.startRow, column) : column - r.startCol, value = valueAt(sheet, found, row, column);
    const key = `${place(rows, valueKey(rowLabel), rowLabel)}:${place(columns, valueKey(columnLabel), columnLabel)}`; if (typeof value === 'number') values.set(key, [...(values.get(key) ?? []), value]);
  }
  fits(start.row + rows.size + shift - 1, start.column + columns.size + shift - 1);
  if (labels) { for (const { at, label } of rows.values()) changes.push({ address: addressOf(start.row + 1 + at, start.column), cell: cellOf(label) }); for (const { at, label } of columns.values()) changes.push({ address: addressOf(start.row, start.column + 1 + at), cell: cellOf(label), style: { bold: true } }); }
  for (const [key, list] of values) { const [row, column] = key.split(':').map(Number); changes.push({ address: addressOf(start.row + shift + row, start.column + shift + column), cell: { type: 'number', value: reduce(kind, list) } }); }
  return { changes };
}
/** Change one input until a formula reaches a target. */
export function goalSeek(book, { sheetId, formula, target, input }) {
  const sheet = sheetOf(book, sheetId), goal = parseA1Ref(formula)?.address, from = parseA1Ref(input)?.address; requireValue(sheet.cells[goal]?.type === 'formula', 'INVALID', 'The goal cell must hold a formula'); requireValue(from && sheet.cells[from]?.type !== 'formula', 'INVALID', 'The cell to change must hold a plain number');
  const trial = { ...book, sheets: { ...book.sheets, [sheet.sheetId]: { ...sheet, cells: { ...sheet.cells } } } }, cells = trial.sheets[sheet.sheetId].cells, start = Number(sheet.cells[from]?.value ?? 0);
  const miss = value => { cells[from] = { type: 'number', value }; const result = results(trial, sheet)[goal]; return result?.error || typeof result?.value !== 'number' ? NaN : result.value - target; };
  const width = Math.max(1, Math.abs(start)) * 1e7, value = findRoot(miss, start || 1, { low: -width, high: width }), rounded = value === null ? null : Number(value.toPrecision(12));
  requireValue(rounded !== null && Math.abs(miss(rounded)) <= Math.max(1e-6, Math.abs(target) * 1e-6), 'INVALID', 'No value reaches that goal');
  return { changes: [{ address: from, cell: { type: 'number', value: rounded } }], value: rounded };
}

/** Fill a what-if table: a formula in the corner, inputs along its edges, and the results as values. */
export function dataTable(book, { sheetId, range, rowInput, columnInput }) {
  const sheet = sheetOf(book, sheetId), r = box(range, sheet), cells = { ...sheet.cells }, trial = { ...book, sheets: { ...book.sheets, [sheet.sheetId]: { ...sheet, cells } } }, changes = [], across = parseA1Ref(rowInput)?.address, down = parseA1Ref(columnInput)?.address; requireValue(across || down, 'INVALID', 'Choose at least one input cell');
  requireValue((r.endRow - r.startRow) * (r.endCol - r.startCol) <= 1024, 'LIMIT', 'A what-if table holds up to 1,024 results');
  const run = (pairs, goal) => { const before = pairs.map(([address]) => cells[address]); for (const [address, cell] of pairs) cells[address] = cell; const result = results(trial, sheet)[goal]; pairs.forEach(([address], i) => { if (before[i]) cells[address] = before[i]; else delete cells[address]; }); return cellOf(result?.error ? result.display : result?.value); };
  for (const row of span(r.startRow + 1, r.endRow)) for (const column of span(r.startCol + 1, r.endCol)) {
    const top = sheet.cells[addressOf(r.startRow, column)], side = sheet.cells[addressOf(row, r.startCol)], both = across && down, goal = both ? r.start : across ? addressOf(row, r.startCol) : addressOf(r.startRow, column);
    requireValue(sheet.cells[goal]?.type === 'formula', 'INVALID', both ? 'Put the formula in the corner of the table' : 'Put the formulas along the edge of the table');
    changes.push({ address: addressOf(row, column), cell: run([...(across ? [[across, top]] : []), ...(down ? [[down, side]] : [])], goal) });
  }
  return { changes };
}

/** Name each column or row of a range by its label. */
export function namesFromSelection(book, { sheetId, range, from = 'top' }) {
  const sheet = sheetOf(book, sheetId), r = box(range, sheet), found = results(book, sheet), top = from === 'top';
  const list = (top ? span(r.startCol, r.endCol) : span(r.startRow, r.endRow)).flatMap(line => { const label = valueAt(sheet, found, top ? r.startRow : line, top ? line : r.startCol); if (typeof label !== 'string') return []; let name = label.trim().replace(/[^A-Za-z0-9_.]+/g, '_').replace(/^(?=[^A-Za-z_])/, '_').slice(0, 64); if (parseA1Ref(name)) name = '_' + name; return [{ type: 'setNamedRange', name, sheetId: sheet.sheetId, range: top ? `${addressOf(r.startRow + 1, line)}:${addressOf(r.endRow, line)}` : `${addressOf(line, r.startCol + 1)}:${addressOf(line, r.endCol)}` }]; });
  requireValue(list.length && (top ? r.endRow > r.startRow : r.endCol > r.startCol), 'INVALID', 'Select the labels and the cells they name'); return { commands: list };
}

/** Find cells of one kind, the next text match, or the cells a formula reads and feeds. */
export function findCells(book, { sheetId, kind, range }) {
  const sheet = sheetOf(book, sheetId), found = results(book, sheet), area = range ? new Set(box(range, sheet).addresses) : null, used = Object.keys(sheet.cells), inside = list => list.filter(address => !area || area.has(address));
  if (kind === 'blanks') { const r = area ? box(range, sheet) : box(`A1:${addressOf(Math.max(0, ...used.map(key => parseA1Ref(key).row)), Math.max(0, ...used.map(key => parseA1Ref(key).column)))}`); return r.addresses.filter(address => !sheet.cells[address]); }
  const tests = { formulas: address => sheet.cells[address].type === 'formula', constants: address => sheet.cells[address].type !== 'formula', numbers: address => sheet.cells[address].type === 'number', text: address => sheet.cells[address].type === 'text', errors: address => Boolean(found[address]?.error) };
  const sources = { notes: Object.keys(sheet.notes), links: Object.keys(sheet.hyperlinks), validation: Object.keys(sheet.validations).flatMap(key => parseA1Range(key)?.addresses ?? []), conditional: sheet.conditionalRules.flatMap(rule => parseA1Range(rule.range, sheet)?.addresses ?? []) };
  requireValue(tests[kind] || sources[kind], 'INVALID', 'Unknown kind of cell'); const order = key => { const at = parseA1Ref(key); return at.row * 1000 + at.column; };
  return inside(sources[kind] ?? used.filter(tests[kind])).sort((a, b) => order(a) - order(b));
}
export function findText(book, { query, sheetId, after, matchCase = false, wholeCell = false, inFormulas = false, allSheets = false }) {
  if (!query) return []; const needle = matchCase ? query : query.toLowerCase(), list = [], evaluated = evaluateOfficeWorkbook(book).sheets;
  for (const id of allSheets ? book.sheetOrder : [sheetId ?? book.activeSheetId]) { const sheet = book.sheets[id]; for (const [address, cell] of Object.entries(sheet.cells)) { const raw = String(inFormulas ? cell.value : evaluated[id][address]?.display ?? cell.value), text = matchCase ? raw : raw.toLowerCase(); if (wholeCell ? text === needle : text.includes(needle)) list.push({ sheetId: id, address, at: parseA1Ref(address) }); } }
  const rank = item => book.sheetOrder.indexOf(item.sheetId) * 1e6 + item.at.row * 1000 + item.at.column; list.sort((a, b) => rank(a) - rank(b));
  const start = after && list.findIndex(item => rank(item) > rank({ sheetId: after.sheetId, at: parseA1Ref(after.address) })); return (after ? [...list.slice(start < 0 ? 0 : start), ...list.slice(0, start < 0 ? 0 : start)] : list).map(({ sheetId: id, address }) => ({ sheetId: id, address }));
}
export function traceCells(book, { sheetId, address, direction = 'precedents' }) {
  const sheet = sheetOf(book, sheetId), found = evaluateOfficeWorkbook(book).sheets, local = key => key.includes('!') ? key : `${sheet.name}!${key}`;
  if (direction === 'precedents') return [...new Set((found[sheet.sheetId]?.[address]?.links ?? []).map(local))];
  const wanted = `${sheet.name}!${address}`; return Object.values(book.sheets).flatMap(owner => Object.entries(found[owner.sheetId] ?? {}).filter(([, result]) => result.links?.some(link => (link.includes('!') ? link : `${owner.name}!${link}`) === wanted)).map(([key]) => `${owner.name}!${key}`));
}
/** Counts for the workbook and for one sheet. */
export function workbookStatistics(book, sheetId = book.activeSheetId) {
  const count = sheets => ({ cells: sheets.reduce((sum, sheet) => sum + Object.keys(sheet.cells).length, 0), formulas: sheets.reduce((sum, sheet) => sum + Object.values(sheet.cells).filter(cell => cell.type === 'formula').length, 0), charts: sheets.reduce((sum, sheet) => sum + sheet.charts.length, 0), notes: sheets.reduce((sum, sheet) => sum + Object.keys(sheet.notes).length, 0) });
  const evaluated = evaluateOfficeWorkbook(book).sheets; return { sheet: count([book.sheets[sheetId]]), workbook: { sheets: book.sheetOrder.length, ...count(Object.values(book.sheets)), tables: Object.keys(book.tables).length, comments: book.comments.length, errors: Object.values(evaluated).reduce((sum, results) => sum + Object.values(results).filter(result => result.error).length, 0) } };
}
