import { addressOf } from './schema.mjs';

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
