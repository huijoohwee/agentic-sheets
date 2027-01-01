import { addressOf, coordinate, requireValue } from './schema.mjs';
import { OFFICE_LIMITS, offsetFormulaReferences, parseA1Range } from './formula-parser.mjs';
import { csvRows } from './csv.mjs';
import { parseOfficeCell } from './formula-engine.mjs';

export const CELLS_MIME = 'application/x-agentic-sheets+json';
const CELLS_CONTRACT = 'sheets/clipboard/v1';
const lines = (first, last) => Array.from({ length: last - first + 1 }, (_, index) => first + index);
const box = range => { const r = parseA1Range(range); requireValue(r, 'REFERENCE', 'Invalid range'); return r; };
const eachCell = (r, read) => lines(r.startRow, r.endRow).map(row => lines(r.startCol, r.endCol).map(column => read(addressOf(row, column))));

/** Describe a selection twice: calculated values for other apps, and cells with formulas and styles for this one. */
export function copyRange({ sheetId, cells, styles = {}, display, value = () => undefined }, range, cut = false) {
  const r = box(range), quote = text => /[\t\r\n"]/.test(text) ? `"${text.replaceAll('"', '""')}"` : text;
  const text = eachCell(r, address => quote(String(display(address) ?? ''))).map(row => row.join('\t')).join('\n');
  const rows = eachCell(r, address => ({ cell: cells[address] ?? null, style: styles[address] ?? null, ...(cells[address]?.type === 'formula' ? { value: value(address) ?? null } : {}) }));
  return { text, data: JSON.stringify({ contract: CELLS_CONTRACT, sheetId, range: `${r.start}:${r.end}`, cut, rows }) };
}

/** Read cells copied here, or a table copied from another app. Returns null when there is nothing to paste. */
export function readClipboard({ text = '', data = '' }) {
  if (data) {
    try {
      const copied = JSON.parse(data), width = copied?.rows?.[0]?.length;
      if (copied.contract === CELLS_CONTRACT && width && parseA1Range(copied.range)
        && copied.rows.every(row => row.length === width && row.every(item => item && (item.cell === null || parseOfficeCell(item.cell))))) return copied;
    } catch { /* Another app may reuse this type. Its plain text is still usable. */ }
  }
  if (!text) return null;
  const table = csvRows(text, { strict: false, separator: '\t' }), width = Math.max(...table.map(row => row.length));
  return { rows: table.map(row => Array.from({ length: width }, (_, column) => ({ cell: parseOfficeCell(row[column] ?? '') }))) };
}

const OPERATIONS = { add: (a, b) => a + b, subtract: (a, b) => a - b, multiply: (a, b) => a * b, divide: (a, b) => a / b };
/**
 * Plan a paste. A copy repeats to fill a selection that is a whole multiple of its size, and relative references follow it.
 * `what` takes only values, formulas or formats. `operation` works the copied numbers into the ones already there.
 */
export function pasteChanges(copied, selection, { what = 'all', transpose = false, skipBlanks = false, operation = null, cells = {} } = {}) {
  const source = transpose ? copied.rows[0].map((_, column) => copied.rows.map(row => row[column])) : copied.rows;
  const target = box(selection), height = source.length, width = source[0].length;
  const rows = target.endRow - target.startRow + 1, columns = target.endCol - target.startCol + 1;
  const repeat = rows % height === 0 && columns % width === 0, tall = repeat ? rows : height, wide = repeat ? columns : width;
  requireValue(target.startRow + tall <= OFFICE_LIMITS.rows && target.startCol + wide <= OFFICE_LIMITS.columns, 'LIMIT', 'The copied cells do not fit on this worksheet from here');
  const origin = copied.range ? box(copied.range) : null, changes = [];
  for (let r = 0; r < tall; r++) for (let c = 0; c < wide; c++) {
    const item = source[r % height][c % width], { cell, style } = item, row = target.startRow + r, column = target.startCol + c, address = addressOf(row, column), [fromRow, fromColumn] = transpose ? [c % width, r % height] : [r % height, c % width];
    if (skipBlanks && !cell) continue;
    const change = { address, ...(origin && ['all', 'formats'].includes(what) ? { style } : {}) };
    if (what === 'formats') change.cell = cells[address] ?? null;
    else if (cell?.type === 'formula' && what === 'values') change.cell = parseOfficeCell(item.value);
    else change.cell = origin && cell?.type === 'formula' ? { type: 'formula', value: offsetFormulaReferences(cell.value, row - origin.startRow - fromRow, column - origin.startCol - fromColumn) } : cell;
    if (operation) {
      const mine = cells[address], amount = change.cell?.type === 'number' ? change.cell.value : change.cell === null ? 0 : null;
      requireValue(OPERATIONS[operation] && amount !== null && (!mine || mine.type === 'number'), 'INVALID', 'Both the copied cells and the cells below must hold plain numbers. Copy values first.');
      const value = OPERATIONS[operation](mine?.value ?? 0, amount); requireValue(Number.isFinite(value), 'INVALID', 'The copied cells divide by zero'); change.cell = { type: 'number', value: Number(value.toPrecision(15)) }; delete change.style;
    }
    changes.push(change);
  }
  return { changes, range: `${target.start}:${addressOf(target.startRow + tall - 1, target.startCol + wide - 1)}` };
}

/** Copy the first row down or the first column across. With `series`, leading numbers continue at their own step. */
export function fillChanges({ cells, styles = {} }, range, direction = 'down', series = false) {
  const r = box(range), down = direction === 'down', changes = [];
  const at = (lane, step) => down ? addressOf(r.startRow + step, r.startCol + lane) : addressOf(r.startRow + lane, r.startCol + step);
  const lanes = down ? r.endCol - r.startCol : r.endRow - r.startRow, steps = down ? r.endRow - r.startRow : r.endCol - r.startCol;
  requireValue(steps > 0, 'INVALID', `Select the cell to copy and the cells ${down ? 'below it' : 'to its right'} first`);
  for (const lane of lines(0, lanes)) {
    const source = cells[at(lane, 0)] ?? null, style = styles[at(lane, 0)] ?? null;
    const known = lines(0, steps).findIndex(step => cells[at(lane, step)]?.type !== 'number'), count = known < 0 ? steps + 1 : known;
    const last = count ? cells[at(lane, count - 1)].value : 0, gap = count > 1 ? last - cells[at(lane, count - 2)].value : 1;
    for (const step of lines(series && count ? count : 1, steps)) changes.push({ address: at(lane, step), style,
      cell: series && count ? { type: 'number', value: Number((last + gap * (step - count + 1)).toPrecision(12)) }
        : source?.type === 'formula' ? { type: 'formula', value: offsetFormulaReferences(source.value, down ? step : 0, down ? 0 : step) } : source });
  }
  return changes;
}

/** The next stop when jumping through cells: the edge of a filled block, the next filled cell, or the edge of the grid. */
export function jumpAddress(cells, from, [rowStep, columnStep], bounds) {
  let { row, column } = coordinate(from);
  const inside = () => row + rowStep >= 0 && row + rowStep < bounds.rows && column + columnStep >= 0 && column + columnStep < bounds.columns;
  const filled = (r, c) => Boolean(cells[addressOf(r, c)]);
  const run = inside() && filled(row, column) && filled(row + rowStep, column + columnStep);
  while (inside()) {
    if (run && !filled(row + rowStep, column + columnStep)) break;
    row += rowStep; column += columnStep;
    if (!run && filled(row, column)) break;
  }
  return addressOf(row, column);
}

const ARROWS = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
const clamp = (value, last) => Math.max(0, Math.min(last, value));

/**
 * Connect clipboard, keyboard and heading selection to one grid. The host supplies the active worksheet and applies changes.
 * `host`: grid, bounds(), sheet(), selection(), select(anchor, end, focus, follow), land(address), edit(text), apply(changes, range), move(range, to), report(error), isReady().
 * Whole rows, columns and sheets select with `follow` false, so the view stays where it is.
 * `land` returns where a cell address is shown: the first cell of its merge, or null in a hidden row.
 */
export function bindGridEditing(host) {
  const { grid } = host, rangeOf = ({ selected, rangeEnd }) => { const r = box(`${selected}:${rangeEnd}`); return `${r.start}:${r.end}`; };
  const attempt = action => { try { action(); } catch (failure) { host.report(failure); } };
  const onCell = event => host.isReady() && event.target.closest?.('[role="gridcell"][aria-selected="true"]') && !event.target.closest('input');
  let leaving = false, held = null;

  /** Put copied cells on the worksheet. Cut cells move, and everything else is pasted as asked. */
  function place(copied, options) {
    if (!copied) return;
    const { selected } = host.selection();
    if (!copied.cut) { const { changes, range } = pasteChanges(copied, rangeOf(host.selection()), { ...options, cells: host.sheet().cells }); host.apply(changes, range); return; }
    requireValue(copied.sheetId === host.sheet().sheetId, 'INVALID', 'Cut and paste works within one worksheet. Copy the cells to use them on another one.');
    held = null; host.move(copied.range, selected);
  }
  /** Copy or cut from a button. The browser may refuse its clipboard, and then the cells can still be pasted here. */
  function copy(cut = false) { attempt(() => { held = copyRange(host.sheet(), rangeOf(host.selection()), cut); navigator.clipboard?.writeText(held.text).catch(() => {}); }); }
  async function paste(options) {
    let text = null;
    try { text = await navigator.clipboard.readText(); } catch { /* Reading needs a permission that the person may not give. */ }
    // Another app's newer copy wins over the cells held here.
    attempt(() => { const own = held && (text === null || text === held.text); requireValue(own || text, 'INVALID', 'Nothing to paste yet. Copy some cells first, or press Ctrl or Command with V.'); place(own ? readClipboard(held) : readClipboard({ text }), options); });
  }
  function writeClipboard(event, cut) {
    if (!onCell(event)) return;
    event.preventDefault();
    attempt(() => {
      const { text, data } = held = copyRange(host.sheet(), rangeOf(host.selection()), cut);
      event.clipboardData.setData('text/plain', text); event.clipboardData.setData(CELLS_MIME, data);
    });
  }
  grid.addEventListener('copy', event => writeClipboard(event, false));
  grid.addEventListener('cut', event => writeClipboard(event, true));
  grid.addEventListener('paste', event => {
    if (!onCell(event)) return;
    event.preventDefault();
    attempt(() => {
      place(readClipboard({ text: event.clipboardData.getData('text/plain'), data: event.clipboardData.getData(CELLS_MIME) }));
    });
  });

  function clear() { host.apply(box(rangeOf(host.selection())).addresses.filter(address => host.sheet().cells[address]).map(address => ({ address, cell: null }))); }
  function fill(direction, series = false) { attempt(() => host.apply(fillChanges(host.sheet(), rangeOf(host.selection()), direction, series))); }

  grid.addEventListener('keydown', event => {
    if (event.defaultPrevented || event.isComposing || event.keyCode === 229 || !onCell(event)) return;
    const { selected, rangeEnd } = host.selection(), { rows, columns } = host.bounds(), command = event.ctrlKey || event.metaKey, key = event.key;
    const from = coordinate(event.shiftKey ? rangeEnd : selected), exiting = leaving;
    leaving = key === 'Escape' || (exiting && key === 'Shift');
    const go = (row, column) => { const next = addressOf(clamp(row, rows - 1), clamp(column, columns - 1)); if (event.shiftKey) host.select(selected, next); else host.select(next, next, true); };
    if (key in ARROWS) {
      if (event.altKey) return;
      const [rowStep, columnStep] = ARROWS[key];
      let next = command ? coordinate(jumpAddress(host.sheet().cells, addressOf(from.row, from.column), ARROWS[key], { rows, columns })) : { row: from.row + rowStep, column: from.column + columnStep };
      // Step over filtered rows and the covered part of a merged cell.
      for (; next.row >= 0 && next.row < rows && next.column >= 0 && next.column < columns; next = { row: next.row + rowStep, column: next.column + columnStep }) {
        const landed = host.land(addressOf(next.row, next.column));
        if (landed && (event.shiftKey || landed !== selected)) { const at = event.shiftKey ? next : coordinate(landed); go(at.row, at.column); break; }
      }
    } else if (key === 'Tab' && !command && !event.altKey) {
      const { row, column } = coordinate(selected), step = event.shiftKey ? -1 : 1;
      let next = column + step;
      while (next >= 0 && next < columns && host.land(addressOf(row, next)) === selected) next += step;
      // The row's edges, and Escape first, let the keyboard leave the grid.
      if (exiting || next < 0 || next >= columns) return;
      const address = host.land(addressOf(row, next)); host.select(address, address, true);
    } else if (key === 'Home') go(command ? 0 : from.row, 0);
    else if (key === 'End') {
      const used = Object.keys(host.sheet().cells).map(address => coordinate(address)), inRow = command ? used : used.filter(cell => cell.row === from.row);
      go(command ? Math.max(0, ...used.map(cell => cell.row)) : from.row, Math.max(0, ...inRow.map(cell => cell.column)));
    } else if (key === 'PageUp' || key === 'PageDown') go(from.row + (key === 'PageUp' ? -10 : 10), from.column);
    else if (key === ' ' && (event.ctrlKey || event.shiftKey)) {
      const { row, column } = coordinate(selected);
      if (event.ctrlKey) host.select(addressOf(0, column), addressOf(rows - 1, column), true, false); else host.select(addressOf(row, 0), addressOf(row, columns - 1), true, false);
    } else if ((key === 'Delete' || key === 'Backspace') && !command) attempt(clear);
    else if (command && key.toLowerCase() === 'a') host.select('A1', addressOf(rows - 1, columns - 1), true, false);
    else if (command && key.toLowerCase() === 'd') fill('down');
    else if (command && key.toLowerCase() === 'r' && !event.shiftKey) fill('right');
    else if (key === 'Enter' || key === 'F2') host.edit();
    else if (key.length === 1 && !command && !event.altKey) host.edit(key);
    else return;
    event.preventDefault();
  });

  // Dragging a mouse from one cell to another selects the range between them.
  const cellAt = target => { const cell = target.closest?.('[role="gridcell"]'); return cell && !target.closest('input, a') ? addressOf(cell.parentElement.sectionRowIndex, cell.cellIndex - 1) : null; };
  let anchor = null;
  grid.addEventListener('mousedown', event => {
    anchor = event.button === 0 && !event.shiftKey && host.isReady() ? cellAt(event.target) : null;
    if (anchor || (event.shiftKey && cellAt(event.target))) event.preventDefault();
  });
  grid.addEventListener('mouseover', event => {
    if (!(event.buttons & 1)) anchor = null;
    const end = anchor && cellAt(event.target); if (!end) return;
    const { selected, rangeEnd } = host.selection(); if (selected !== anchor || rangeEnd !== end) host.select(anchor, end, true);
  });

  // Headings select their whole row or column. Shift extends the selection from the current cell.
  grid.addEventListener('click', event => {
    const heading = event.target.closest?.('th'); if (!heading || !host.isReady()) return;
    const { rows, columns } = host.bounds(), index = heading.cellIndex - 1, { selected } = host.selection(), start = coordinate(selected);
    if (heading.scope === 'row') { const row = heading.parentElement.sectionRowIndex; host.select(addressOf(event.shiftKey ? start.row : row, 0), addressOf(row, columns - 1), true, false); }
    else if (index < 0) host.select('A1', addressOf(rows - 1, columns - 1), true, false);
    else host.select(addressOf(0, event.shiftKey ? start.column : index), addressOf(rows - 1, index), true, false);
  });
  return { fill, clear: () => attempt(clear), copy, paste };
}
