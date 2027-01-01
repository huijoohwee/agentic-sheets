import { addressOf, requireValue } from './schema.mjs';
import { offsetFormulaReferences, parseA1Range } from './formula-parser.mjs';

/** Filling is part of everyday typing, so it ships with the workbook. The other data tools load on first use. */
export const box = (range, sheet) => { const r = parseA1Range(String(range ?? ''), sheet); requireValue(r, 'REFERENCE', 'Select a range first'); return r; };
export const span = (first, last) => Array.from({ length: last - first + 1 }, (_, i) => first + i);
export const cellOf = value => value === null || value === undefined || value === '' ? null : typeof value === 'number' ? { type: 'number', value } : typeof value === 'boolean' ? { type: 'boolean', value } : { type: 'text', value: String(value) };

const LISTS = ['Sunday Monday Tuesday Wednesday Thursday Friday Saturday', 'Sun Mon Tue Wed Thu Fri Sat', 'January February March April May June July August September October November December', 'Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec', 'Q1 Q2 Q3 Q4'].map(list => list.split(' '));
const isoDay = text => { const ms = /^\d{4}-\d{2}-\d{2}$/.test(text) ? Date.parse(text + 'T00:00:00Z') : NaN; return Number.isFinite(ms) ? ms : null; };
const sameCase = (word, like) => like === like.toUpperCase() && like.length > 2 ? word.toUpperCase() : like === like.toLowerCase() ? word.toLowerCase() : word;
/** Work out how a run of cells goes on. Returns a function from a step past the end (1, 2, ...) to the next cell, or null. */
export function continueSeries(cells) {
  const last = cells.at(-1), count = cells.length; if (!last || cells.some(cell => !cell) || cells.some(cell => cell.type === 'formula')) return null;
  if (cells.every(cell => cell.type === 'number')) {
    if (count === 1) return null;
    const xs = cells.map((_, i) => i), my = cells.reduce((sum, cell) => sum + cell.value, 0) / count, mx = (count - 1) / 2, slope = xs.reduce((sum, x) => sum + (x - mx) * (cells[x].value - my), 0) / xs.reduce((sum, x) => sum + (x - mx) ** 2, 0);
    return step => ({ type: 'number', value: Number((my + slope * (count - 1 + step - mx)).toPrecision(12)) });
  }
  if (!cells.every(cell => cell.type === 'text')) return null;
  const words = cells.map(cell => cell.value), list = LISTS.find(names => words.every(word => names.some(name => name.toLowerCase() === word.toLowerCase())));
  if (list) { const at = words.map(word => list.findIndex(name => name.toLowerCase() === word.toLowerCase())), gap = count > 1 ? at[1] - at[0] : 1; return step => ({ type: 'text', value: sameCase(list[(((at.at(-1) + gap * step) % list.length) + list.length) % list.length], words[0]) }); }
  const days = words.map(isoDay);
  if (days.every(day => day !== null)) {
    const [a, b] = days.slice(-2).map(day => new Date(day)), months = b ? (b.getUTCFullYear() - a.getUTCFullYear()) * 12 + b.getUTCMonth() - a.getUTCMonth() : 0, byMonth = b && months !== 0 && a.getUTCDate() === b.getUTCDate(), base = b ?? a, gap = b ? b - a : 86400000;
    return step => { const date = byMonth ? new Date(Date.UTC(base.getUTCFullYear(), base.getUTCMonth() + months * step, 1)) : new Date(+base + gap * step); if (byMonth) date.setUTCDate(Math.min(base.getUTCDate(), new Date(Date.UTC(date.getUTCFullYear(), date.getUTCMonth() + 1, 0)).getUTCDate())); return { type: 'text', value: date.toISOString().slice(0, 10) }; };
  }
  const tail = words.map(word => /^(.*?)(\d+)(\D*)$/.exec(word)); if (!tail.every(Boolean) || !tail.every(part => part[1] === tail[0][1] && part[3] === tail[0][3])) return null;
  const numbers = tail.map(part => +part[2]), gap = count > 1 ? numbers[1] - numbers[0] : 1;
  return step => { const next = numbers.at(-1) + gap * step; return next < 0 ? null : { type: 'text', value: tail[0][1] + String(next).padStart(tail.at(-1)[2].length, '0') + tail[0][3] }; };
}

/** Drag-fill a range outwards. Lists, dates and runs of numbers continue, and anything else repeats with its formulas moved. */
export function fillRange(sheet, { range, to, copy = false }) {
  const from = box(range), target = box(to), changes = [], down = target.endRow > from.endRow, up = target.startRow < from.startRow, right = target.endCol > from.endCol, left = target.startCol < from.startCol;
  const vertical = down || up, back = up || left; if (!vertical && !right && !left) return { changes, range: `${from.start}:${from.end}` };
  const lanes = vertical ? span(from.startCol, from.endCol) : span(from.startRow, from.endRow), source = vertical ? span(from.startRow, from.endRow) : span(from.startCol, from.endCol);
  const fill = vertical ? (down ? span(from.endRow + 1, target.endRow) : span(target.startRow, from.startRow - 1).reverse()) : right ? span(from.endCol + 1, target.endCol) : span(target.startCol, from.startCol - 1).reverse();
  const at = (lane, line) => vertical ? addressOf(line, lane) : addressOf(lane, line), order = back ? [...source].reverse() : source;
  for (const lane of lanes) {
    const next = copy ? null : continueSeries(order.map(line => sheet.cells[at(lane, line)]));
    fill.forEach((line, i) => {
      const origin = order[i % order.length], cell = sheet.cells[at(lane, origin)] ?? null, moved = line - origin;
      changes.push({ address: at(lane, line), style: sheet.styles[at(lane, origin)] ?? null, cell: next?.(i + 1) ?? (cell?.type === 'formula' ? { type: 'formula', value: offsetFormulaReferences(cell.value, vertical ? moved : 0, vertical ? 0 : moved) } : cell) });
    });
  }
  return { changes, range: vertical ? `${addressOf(Math.min(from.startRow, target.startRow), from.startCol)}:${addressOf(Math.max(from.endRow, target.endRow), from.endCol)}` : `${addressOf(from.startRow, Math.min(from.startCol, target.startCol))}:${addressOf(from.endRow, Math.max(from.endCol, target.endCol))}` };
}

/** Fill by a chosen rule: a fixed step, a growth factor, or days, weekdays, months and years. */
export function fillSeries(sheet, { range, kind = 'linear', step = 1, stop = null, axis = 'down' }) {
  const r = box(range), vertical = axis === 'down', lanes = vertical ? span(r.startCol, r.endCol) : span(r.startRow, r.endRow), lines = vertical ? span(r.startRow, r.endRow) : span(r.startCol, r.endCol), changes = [];
  requireValue(Number.isFinite(step) && step !== 0, 'INVALID', 'Use a step other than zero');
  for (const lane of lanes) {
    const at = line => vertical ? addressOf(line, lane) : addressOf(lane, line), start = sheet.cells[at(lines[0])]; if (!start) continue;
    const dated = ['day', 'weekday', 'month', 'year'].includes(kind), day = dated ? isoDay(String(start.value)) : null; requireValue(dated ? day !== null : start.type === 'number', 'INVALID', dated ? 'Start with a date such as 2025-01-31' : 'Start with a number');
    let value = start.value, ms = day;
    lines.slice(1).every((line, i) => {
      if (kind === 'linear') value = Number((start.value + step * (i + 1)).toPrecision(14)); else if (kind === 'growth') value = Number((value * step).toPrecision(14));
      else if (kind === 'day') ms += 86400000 * step; else if (kind === 'weekday') { for (let left = Math.abs(Math.trunc(step)) || 1; left;) { ms += 86400000 * Math.sign(step); if (![0, 6].includes(new Date(ms).getUTCDay())) left--; } }
      else { const from = new Date(day), month = from.getUTCMonth() + step * (i + 1) * (kind === 'year' ? 12 : 1), last = new Date(Date.UTC(from.getUTCFullYear(), month + 1, 0)).getUTCDate(); ms = Date.UTC(from.getUTCFullYear(), month, Math.min(from.getUTCDate(), last)); }
      const next = dated ? new Date(ms).toISOString().slice(0, 10) : value, limit = dated ? stop && isoDay(String(stop)) : stop, now = dated ? ms : value;
      if (limit !== null && limit !== '' && limit !== undefined && (step > 0 ? now > limit : now < limit)) return false;
      changes.push({ address: at(line), style: sheet.styles[at(lines[0])] ?? null, cell: cellOf(next) }); return true;
    });
  }
  requireValue(changes.length, 'INVALID', 'Select the first value and the cells to fill'); return { changes };
}
