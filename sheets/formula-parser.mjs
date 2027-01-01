import { addressOf, columnLabel } from './schema.mjs';

export const OFFICE_LIMITS = Object.freeze({ sheets: 32, rows: 512, columns: 128, tableRows: 2000, undoDepth: 64, formulaBytes: 1024, textBytes: 8192, steps: 65536 });
export function parseA1Ref(token, bounds = OFFICE_LIMITS) {
  const m = typeof token === 'string' && /^(\$?)([A-Za-z]{1,2})(\$?)([1-9]\d{0,2})$/.exec(token.trim());
  if (!m) return null;
  let c = 0; for (const ch of m[2].toUpperCase()) c = c * 26 + ch.charCodeAt(0) - 64;
  const row = +m[4] - 1, col = c - 1;
  return (row < (bounds?.rows ?? 512) && col < (bounds?.columns ?? 128)) ? { address: addressOf(row, col), row, column: col, absCol: !!m[1], absRow: !!m[3] } : null;
}
export function parseA1Range(text, bounds = OFFICE_LIMITS, normalize = true) {
  if (typeof text !== 'string') return null;
  const p = text.split(':'); if (p.length > 2) return null;
  const a = parseA1Ref(p[0], bounds), b = p.length === 2 ? parseA1Ref(p[1], bounds) : a;
  if (!a || !b || (!normalize && (b.row < a.row || b.column < a.column))) return null;
  const startRow = Math.min(a.row, b.row), endRow = Math.max(a.row, b.row), startCol = Math.min(a.column, b.column), endCol = Math.max(a.column, b.column), addresses = [];
  for (let r = startRow; r <= endRow; r++) for (let c = startCol; c <= endCol; c++) addresses.push(addressOf(r, c));
  return { start: addressOf(startRow, startCol), end: addressOf(endRow, endCol), startRow, endRow, startCol, endCol, addresses };
}
export const OFFICE_ERRORS = Object.freeze({
  CYCLE: '#CYCLE!', DIV_ZERO: '#DIV/0!', VALUE: '#VALUE!', REFERENCE: '#REF!',
  NAME: '#NAME?', NA: '#N/A', NUMBER: '#NUM!', PARSE: '#PARSE!',
});
const ERROR_BY_DISPLAY = new Map(Object.entries(OFFICE_ERRORS).map(([k, v]) => [v, k]));
export function tokenizeOfficeFormula(source, lenient = false, onError = code => { const error = new Error(code); error.code = code; throw error; }) {
  const tokens = [];
  for (let i = 1; i < source.length;) {
    if (/\s/.test(source[i])) { i++; continue; }
    const start = i, ch = source[i];
    if (ch === '"' || ch === "'") {
      i++; let val = '', closed = false;
      while (i < source.length) {
        if (source[i] === ch) { if (source[i + 1] === ch) { val += ch; i += 2; continue; } i++; closed = true; break; }
        val += source[i++];
      }
      if (ch === '"') { if (!closed && !lenient) onError('PARSE'); tokens.push({ kind: 'str', value: val, raw: source.slice(start, i), start, end: i }); continue; }
      if (closed && source[i] === '!') { i++; tokens.push({ kind: 'sheet', value: val, raw: source.slice(start, i), start, end: i }); continue; }
      if (lenient && !closed) { tokens.push({ kind: 'sheet', value: val, raw: source.slice(start, i), start, end: i }); continue; }
      onError('PARSE');
    }
    const rest = source.slice(i); let m;
    if ((m = /^#(CYCLE!|DIV\/0!|VALUE!|REF!|NAME\?|N\/A|NUM!|PARSE!)/i.exec(rest))) { i += m[0].length; tokens.push({ kind: 'err', value: ERROR_BY_DISPLAY.get(m[0].toUpperCase()) || 'VALUE', raw: m[0], start, end: i }); }
    else if ((m = /^([A-Za-z_][A-Za-z0-9_.]*)!/.exec(rest))) { i += m[0].length; tokens.push({ kind: 'sheet', value: m[1], raw: m[0], start, end: i }); }
    else if ((m = /^(?:<=|>=|<>|[+\-*/^%&=<>,():])/.exec(rest))) { i += m[0].length; tokens.push({ kind: 'op', value: m[0], raw: m[0], start, end: i }); }
    else if ((m = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/.exec(rest))) { i += m[0].length; tokens.push({ kind: 'num', value: Number(m[0]), raw: m[0], start, end: i }); }
    else if ((m = /^(?:@[A-Za-z0-9_][A-Za-z0-9_.$]*|\$?[A-Za-z_][A-Za-z0-9_.$]*)/.exec(rest))) { i += m[0].length; tokens.push({ kind: 'id', value: m[0][0] === '@' ? m[0].slice(1) : m[0], raw: m[0], start, end: i }); }
    else if (lenient) break; else onError('PARSE');
  }
  return tokens;
}

const refText = (ref, row, column) => `${ref.absCol ? '$' : ''}${columnLabel(column)}${ref.absRow ? '$' : ''}${row + 1}`;
/**
 * Rewrite every cell or range reference in a formula. A range is passed as one unit, so both corners keep its sheet.
 * `map({ sheet, start, end })` returns `{ start, end }` positions, or null when the reference no longer exists.
 */
export function mapFormulaReferences(formula, map) {
  if (typeof formula !== 'string' || !formula.startsWith('=')) return formula;
  let tokens; try { tokens = tokenizeOfficeFormula(formula); } catch { return formula; }
  const isOp = (index, value) => tokens[index]?.kind === 'op' && tokens[index].value === value;
  const refAt = index => tokens[index]?.kind === 'id' && !tokens[index].raw.startsWith('@') && !isOp(index + 1, '(') ? parseA1Ref(tokens[index].value) : null;
  let out = '=', cursor = 1;
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i], start = refAt(i);
    out += formula.slice(cursor, token.start); cursor = token.end;
    if (!start) { out += token.raw; continue; }
    const end = isOp(i + 1, ':') ? refAt(i + 2) : null;
    const next = map({ sheet: tokens[i - 1]?.kind === 'sheet' ? tokens[i - 1].value : null, start, end: end ?? start });
    const fits = at => at.row >= 0 && at.column >= 0 && at.row < OFFICE_LIMITS.rows && at.column < OFFICE_LIMITS.columns;
    if (end) { i += 2; cursor = tokens[i].end; }
    if (!next || !fits(next.start) || !fits(next.end)) out += '#REF!';
    else out += refText(start, next.start.row, next.start.column) + (end ? ':' + refText(end, next.end.row, next.end.column) : '');
  }
  return out + formula.slice(cursor);
}
/** Move the relative parts of each reference, as when a formula is copied or filled to another cell. */
export function offsetFormulaReferences(formula, rows, columns) {
  const move = ref => ({ row: ref.row + (ref.absRow ? 0 : rows), column: ref.column + (ref.absCol ? 0 : columns) });
  return mapFormulaReferences(formula, ({ start, end }) => ({ start: move(start), end: move(end) }));
}
/** Where a span lands after `delta` rows or columns are inserted (positive) or deleted (negative) at `index`. */
export function shiftSpan(first, last, index, delta) {
  if (delta >= 0) return [first >= index ? first + delta : first, last >= index ? last + delta : last];
  const stop = index - delta;
  if (first >= index && last < stop) return null;
  return [first < index ? first : Math.max(index, first + delta), last < index ? last : last < stop ? index - 1 : last + delta];
}
/** Shift an A1 range with its rows or columns. Returns null when the whole range was deleted. */
export function shiftRangeText(text, axis, index, delta) {
  const r = parseA1Range(text); if (!r) return text;
  const span = axis === 'row' ? shiftSpan(r.startRow, r.endRow, index, delta) : shiftSpan(r.startCol, r.endCol, index, delta);
  if (!span) return null;
  const limit = axis === 'row' ? OFFICE_LIMITS.rows : OFFICE_LIMITS.columns; if (span[0] >= limit) return null;
  const last = Math.min(span[1], limit - 1);
  const start = axis === 'row' ? addressOf(span[0], r.startCol) : addressOf(r.startRow, span[0]), end = axis === 'row' ? addressOf(last, r.endCol) : addressOf(r.endRow, last);
  return start === end && !text.includes(':') ? start : `${start}:${end}`;
}
/** Follow inserted or deleted lines in a formula. With `band`, only cells inside those columns or rows moved, so only references inside it follow. */
export function shiftFormulaTokens(formula, { sheetName = null, currentSheet = null, axis, index, delta, band = null }) {
  const target = (sheetName ?? currentSheet)?.toLowerCase(), key = axis === 'row' ? 'row' : 'column', cross = axis === 'row' ? 'column' : 'row';
  return mapFormulaReferences(formula, ({ sheet, start, end }) => {
    if ((sheet ?? currentSheet)?.toLowerCase() !== target) return { start, end };
    if (band && [start, end].some(at => at[cross] < band.first || at[cross] > band.last)) return { start, end };
    const reversed = start[key] > end[key], [low, high] = reversed ? [end, start] : [start, end];
    const span = shiftSpan(low[key], high[key], index, delta);
    if (!span) return null;
    const moved = [{ ...low, [key]: span[0] }, { ...high, [key]: span[1] }];
    return reversed ? { start: moved[1], end: moved[0] } : { start: moved[0], end: moved[1] };
  });
}
