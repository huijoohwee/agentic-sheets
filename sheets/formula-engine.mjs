import { SheetsError, addressOf, byteLength, columnLabel, requireValue } from './schema.mjs';

export const OFFICE_CONTRACT = 'sheets/office-workbook/v2';
export const OFFICE_LIMITS = Object.freeze({ sheets: 32, rows: 512, columns: 128, undoDepth: 64, formulaBytes: 1024, textBytes: 8192, steps: 65536 });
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
export function parseOfficeCell(raw) {
  if (raw === null || raw === undefined || raw === '') return null;
  if (typeof raw === 'object') {
    requireValue(['text', 'number', 'boolean', 'formula'].includes(raw.type) && (raw.type !== 'number' || (typeof raw.value === 'number' && Number.isFinite(raw.value))), 'INVALID_CELL', 'Invalid cell');
    return { type: raw.type, value: raw.value };
  }
  if (typeof raw === 'number') { requireValue(Number.isFinite(raw), 'INVALID_CELL', 'Finite number required'); return { type: 'number', value: raw }; }
  if (typeof raw === 'boolean') return { type: 'boolean', value: raw };
  const s = String(raw); if (!s) return null;
  if (s[0] === "'") return { type: 'text', value: s.slice(1) };
  if (s[0] === '=') return { type: 'formula', value: s };
  if (/^(true|false)$/i.test(s)) return { type: 'boolean', value: s.toLowerCase() === 'true' };
  return /^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(s) ? { type: 'number', value: +s } : { type: 'text', value: s };
}

export const OFFICE_ERRORS = Object.freeze({
  CYCLE: '#CYCLE!', DIV_ZERO: '#DIV/0!', VALUE: '#VALUE!', REFERENCE: '#REF!',
  NAME: '#NAME?', NA: '#N/A', NUMBER: '#NUM!', PARSE: '#PARSE!',
});
const ERROR_BY_DISPLAY = new Map(Object.entries(OFFICE_ERRORS).map(([k, v]) => [v, k]));
class FormulaSignal extends Error { constructor(code) { super(code); this.code = code; } }
const fail = code => { throw new FormulaSignal(code); };

const SPECS_BY_CAT = {
  Math: [['SUM(v1, [v2])', 'Sums numbers.', { A1: 12, A2: 18 }, '=SUM(A1:A2)', 30], ['SUMIF(range, criteria, [sum_range])', 'Conditional sum.', { A1: 10, A2: 25, A3: 40 }, '=SUMIF(A1:A3, ">20")', 65], ['PRODUCT(v1, [v2])', 'Multiplies numbers.', { A1: 4, A2: 5 }, '=PRODUCT(A1:A2)', 20], ['ABS(num)', 'Absolute value.', { A1: -42 }, '=ABS(A1)', 42], ['ROUND(num, [digits])', 'Rounds to digits.', { A1: 3.14159 }, '=ROUND(A1, 2)', 3.14], ['ROUNDUP(num, [digits])', 'Rounds away from zero.', { A1: 3.121 }, '=ROUNDUP(A1, 2)', 3.13], ['ROUNDDOWN(num, [digits])', 'Rounds toward zero.', { A1: 3.129 }, '=ROUNDDOWN(A1, 2)', 3.12], ['INT(num)', 'Rounds down to integer.', { A1: 8.9 }, '=INT(A1)', 8], ['MOD(num, div)', 'Remainder.', { A1: 17, A2: 5 }, '=MOD(A1, A2)', 2], ['POWER(num, pow)', 'Exponentiates.', { A1: 2, A2: 5 }, '=POWER(A1, A2)', 32], ['SQRT(num)', 'Square root.', { A1: 81 }, '=SQRT(A1)', 9], ['SIGN(num)', 'Sign (-1, 0, 1).', { A1: -15 }, '=SIGN(A1)', -1]],
  Statistical: [['AVERAGE(v1, [v2])', 'Arithmetic mean.', { A1: 10, A2: 20, A3: 30 }, '=AVERAGE(A1:A3)', 20], ['AVERAGEIF(range, criteria, [avg_range])', 'Conditional mean.', { A1: 10, A2: 20, A3: 30 }, '=AVERAGEIF(A1:A3, ">=20")', 25], ['COUNT(v1, [v2])', 'Counts numbers.', { A1: 10, A2: 'x', A3: 30 }, '=COUNT(A1:A3)', 2], ['COUNTA(v1, [v2])', 'Counts non-empty cells.', { A1: 10, A2: 'x' }, '=COUNTA(A1:A3)', 2], ['COUNTBLANK(range)', 'Counts empty cells.', { A1: 10, A3: 30 }, '=COUNTBLANK(A1:A3)', 1], ['COUNTIF(range, criteria)', 'Conditional count.', { A1: 5, A2: 15, A3: 25 }, '=COUNTIF(A1:A3, ">10")', 2], ['MIN(v1, [v2])', 'Minimum value.', { A1: 14, A2: 7, A3: 21 }, '=MIN(A1:A3)', 7], ['MAX(v1, [v2])', 'Maximum value.', { A1: 14, A2: 7, A3: 21 }, '=MAX(A1:A3)', 21], ['MEDIAN(v1, [v2])', 'Median value.', { A1: 2, A2: 9, A3: 5 }, '=MEDIAN(A1:A3)', 5], ['STDEV(v1, [v2])', 'Sample std deviation.', { A1: 2, A2: 4, A3: 6 }, '=STDEV(A1:A3)', 2], ['RANK(num, range, [order])', '1-based numeric rank.', { A1: 10, A2: 30, A3: 20 }, '=RANK(A3, A1:A3)', 2]],
  Logical: [['IF(cond, t, [f])', 'Conditional branch.', { A1: 120 }, '=IF(A1>100, "High", "Low")', 'High'], ['IFS(c1, v1, [c2, v2])', 'Multi-branch condition.', { A1: 85 }, '=IFS(A1>=90, "A", A1>=80, "B")', 'B'], ['AND(v1, [v2])', 'All arguments true.', { A1: 5, A2: 10 }, '=AND(A1>0, A2>5)', true], ['OR(v1, [v2])', 'Any argument true.', { A1: 0, A2: 10 }, '=OR(A1>0, A2>5)', true], ['NOT(val)', 'Boolean negation.', { A1: false }, '=NOT(A1)', true], ['XOR(v1, [v2])', 'Exclusive OR.', { A1: true, A2: false }, '=XOR(A1, A2)', true], ['IFERROR(val, fallback)', 'Fallback on error.', { A1: 10, A2: 0 }, '=IFERROR(A1/A2, 0)', 0], ['IFNA(val, fallback)', 'Fallback on #N/A.', { A1: 1 }, '=IFNA(NA(), "Missing")', 'Missing'], ['SWITCH(expr, k1, v1, [def])', 'Case value match.', { A1: 2 }, '=SWITCH(A1, 1, "One", 2, "Two", "Other")', 'Two'], ['CHOOSE(idx, v1, [v2])', '1-based choice.', { A1: 2 }, '=CHOOSE(A1, "Q1", "Q2", "Q3")', 'Q2']],
  Lookup: [['VLOOKUP(key, range, col, [approx])', 'Vertical table lookup.', { A1: 'SKU1', B1: 45, A2: 'SKU2', B2: 80 }, '=VLOOKUP("SKU2", A1:B2, 2, FALSE)', 80], ['HLOOKUP(key, range, row, [approx])', 'Horizontal table lookup.', { A1: 'Q1', B1: 'Q2', A2: 100, B2: 150 }, '=HLOOKUP("Q2", A1:B2, 2, FALSE)', 150], ['XLOOKUP(key, lookup_range, return_range, [def])', 'Modern array lookup.', { A1: 'West', A2: 'East', B1: 30, B2: 55 }, '=XLOOKUP("East", A1:A2, B1:B2, 0)', 55], ['INDEX(range, row, [col])', 'Cell at row and column.', { A1: 11, B1: 22, A2: 33, B2: 44 }, '=INDEX(A1:B2, 2, 2)', 44], ['MATCH(key, range, [mode])', '1-based match position.', { A1: 'Jan', A2: 'Feb', A3: 'Mar' }, '=MATCH("Feb", A1:A3, 0)', 2], ['OFFSET(range, dr, dc, [h], [w])', 'Shifted reference.', { A1: 10, B3: 99 }, '=OFFSET(A1, 2, 1)', 99], ['ROW([range])', '1-based row.', { A4: 1 }, '=ROW(A4)', 4], ['COLUMN([range])', '1-based column.', { D1: 1 }, '=COLUMN(D1)', 4], ['ROWS(range)', 'Row count.', { A1: 1, A5: 5 }, '=ROWS(A1:B5)', 5], ['COLUMNS(range)', 'Column count.', { A1: 1, D1: 4 }, '=COLUMNS(A1:D2)', 4]],
  Text: [['CONCAT(t1, [t2])', 'Concatenates text.', { A1: 'Core', A2: 'Suite' }, '=CONCAT(A1, " ", A2)', 'Core Suite'], ['TEXTJOIN(delim, skip_empty, t1)', 'Joins text with delimiter.', { A1: 'Q1', A2: '', A3: 'Q3' }, '=TEXTJOIN("-", TRUE, A1:A3)', 'Q1-Q3'], ['LEFT(text, [n])', 'Leading chars.', { A1: 'Workbook' }, '=LEFT(A1, 4)', 'Work'], ['RIGHT(text, [n])', 'Trailing chars.', { A1: 'Workbook' }, '=RIGHT(A1, 4)', 'book'], ['MID(text, start, n)', 'Substring.', { A1: 'Spreadsheet' }, '=MID(A1, 7, 5)', 'sheet'], ['LEN(text)', 'Text length.', { A1: 'Ledger' }, '=LEN(A1)', 6], ['TRIM(text)', 'Normalizes spaces.', { A1: '  Net   Sales  ' }, '=TRIM(A1)', 'Net Sales'], ['UPPER(text)', 'Uppercase text.', { A1: 'emea' }, '=UPPER(A1)', 'EMEA'], ['LOWER(text)', 'Lowercase text.', { A1: 'APAC' }, '=LOWER(A1)', 'apac'], ['PROPER(text)', 'Title-case words.', { A1: 'annual plan' }, '=PROPER(A1)', 'Annual Plan'], ['SUBSTITUTE(text, old, new, [nth])', 'Replaces substring.', { A1: '2024-Q4' }, '=SUBSTITUTE(A1, "2024", "2025")', '2025-Q4'], ['FIND(sub, text, [start])', 'Case-sensitive index.', { A1: 'INV-402' }, '=FIND("-", A1)', 4], ['VALUE(text)', 'Parses numeric text.', { A1: '$1,250.50' }, '=VALUE(A1)', 1250.5], ['TEXT(val, fmt)', 'Formats value.', { A1: 1250.5 }, '=TEXT(A1, "$#,##0.00")', '$1,250.50']],
  Date: [['DATE(y, m, d)', 'ISO calendar date.', { A1: 2025, A2: 3, A3: 15 }, '=DATE(A1, A2, A3)', '2025-03-15'], ['YEAR(date)', '4-digit year.', { A1: '2025-03-15' }, '=YEAR(A1)', 2025], ['MONTH(date)', 'Month (1-12).', { A1: '2025-03-15' }, '=MONTH(A1)', 3], ['DAY(date)', 'Day (1-31).', { A1: '2025-03-15' }, '=DAY(A1)', 15], ['EDATE(date, months)', 'Shifts by months.', { A1: '2025-01-31' }, '=EDATE(A1, 1)', '2025-02-28'], ['EOMONTH(date, months)', 'End of shifted month.', { A1: '2025-02-10' }, '=EOMONTH(A1, 0)', '2025-02-28'], ['DAYS(end, start)', 'Days between dates.', { A1: '2025-03-15', A2: '2025-03-01' }, '=DAYS(A1, A2)', 14], ['DATEDIF(start, end, unit)', 'Elapsed Y/M/D.', { A1: '2024-01-15', A2: '2025-03-15' }, '=DATEDIF(A1, A2, "M")', 14]],
  Financial: [['NPV(rate, v1, [v2])', 'Net present value.', { A1: 110, A2: 121 }, '=ROUND(NPV(0.1, A1:A2), 2)', 200], ['IRR(range, [guess])', 'Internal rate of return.', { A1: -100, A2: 125 }, '=IRR(A1:A2)', 0.25], ['PMT(rate, nper, pv, [fv], [type])', 'Periodic payment.', { A1: 0.05, A2: 10, A3: 1000 }, '=ROUND(PMT(A1, A2, A3), 2)', -129.5], ['PV(rate, nper, pmt, [fv], [type])', 'Present value.', { A1: 0.05, A2: 10, A3: -129.504575 }, '=ROUND(PV(A1, A2, A3), 0)', 1000], ['FV(rate, nper, pmt, [pv], [type])', 'Future value.', { A1: 0.1, A2: 2, A3: 0, A4: -100 }, '=ROUND(FV(A1, A2, A3, A4), 2)', 121], ['LAG(range, index, offset, [fallback])', 'Prior period value.', { A1: 100, B1: 125, C1: 160 }, '=LAG(A1:C1, 3, 1, 0)', 125], ['LEAD(range, index, offset, [fallback])', 'Next period value.', { A1: 100, B1: 125, C1: 160 }, '=LEAD(A1:C1, 1, 1, 0)', 125], ['YTD(range, index)', 'Year-to-date sum.', { A1: 40, B1: 50, C1: 60 }, '=YTD(A1:C1, 2)', 90], ['ROLLING_SUM(range, index, window)', 'Rolling window sum.', { A1: 10, B1: 20, C1: 30, D1: 40 }, '=ROLLING_SUM(A1:D1, 4, 3)', 90], ['ROLLING_AVG(range, index, window)', 'Rolling window mean.', { A1: 10, B1: 20, C1: 30, D1: 40 }, '=ROLLING_AVG(A1:D1, 4, 2)', 35]],
  Information: [['ISBLANK(val)', 'True if empty.', { A1: 1 }, '=ISBLANK(A2)', true], ['ISNUMBER(val)', 'True if number.', { A1: 42 }, '=ISNUMBER(A1)', true], ['ISTEXT(val)', 'True if text.', { A1: 'Hello' }, '=ISTEXT(A1)', true], ['ISLOGICAL(val)', 'True if boolean.', { A1: true }, '=ISLOGICAL(A1)', true], ['ISERROR(val)', 'True on error.', { A1: 0 }, '=ISERROR(1/A1)', true], ['NA()', 'Returns #N/A.', { A1: 1 }, '=ISERROR(NA())', true]],
};

const SORTED_CATALOG = Object.freeze(Object.entries(SPECS_BY_CAT).flatMap(([category, list]) => list.map(([signature, summary, cells, formula, result]) => {
  const open = signature.indexOf('('), name = signature.slice(0, open);
  const args = Object.freeze(signature.slice(open + 1, -1).split(',').map(s => s.trim()).filter(Boolean).map(a => Object.freeze({ name: a.replace(/^\[|\]$/g, ''), kind: /range/.test(a) ? 'range' : 'value', description: summary })));
  return Object.freeze({ id: `${category.toLowerCase()}.${name.toLowerCase()}`, name, category, binding: OFFICE_CONTRACT, signature, arguments: args, summary, example: Object.freeze({ cells: Object.freeze(cells), formula, result }) });
})).sort((a, b) => a.name.localeCompare(b.name)));
const CATALOG_BY_NAME = new Map(SORTED_CATALOG.map(fn => [fn.name, fn])), CATEGORY_CACHE = new Map();

export function listOfficeFunctions(category = null) {
  if (!category) return SORTED_CATALOG;
  const key = String(category).toLowerCase();
  if (!CATEGORY_CACHE.has(key)) CATEGORY_CACHE.set(key, Object.freeze(SORTED_CATALOG.filter(fn => fn.category.toLowerCase() === key)));
  return CATEGORY_CACHE.get(key);
}

export function tokenizeOfficeFormula(source, lenient = false) {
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
      if (ch === '"') { if (!closed && !lenient) fail('PARSE'); tokens.push({ kind: 'str', value: val, raw: source.slice(start, i), start, end: i }); continue; }
      if (closed && source[i] === '!') { i++; tokens.push({ kind: 'sheet', value: val, raw: source.slice(start, i), start, end: i }); continue; }
      if (lenient && !closed) { tokens.push({ kind: 'sheet', value: val, raw: source.slice(start, i), start, end: i }); continue; }
      fail('PARSE');
    }
    const rest = source.slice(i); let m;
    if ((m = /^#(CYCLE!|DIV\/0!|VALUE!|REF!|NAME\?|N\/A|NUM!|PARSE!)/i.exec(rest))) { i += m[0].length; tokens.push({ kind: 'err', value: ERROR_BY_DISPLAY.get(m[0].toUpperCase()) || 'VALUE', raw: m[0], start, end: i }); }
    else if ((m = /^([A-Za-z_][A-Za-z0-9_.]*)!/.exec(rest))) { i += m[0].length; tokens.push({ kind: 'sheet', value: m[1], raw: m[0], start, end: i }); }
    else if ((m = /^(?:<=|>=|<>|[+\-*/^%&=<>,():])/.exec(rest))) { i += m[0].length; tokens.push({ kind: 'op', value: m[0], raw: m[0], start, end: i }); }
    else if ((m = /^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/.exec(rest))) { i += m[0].length; tokens.push({ kind: 'num', value: Number(m[0]), raw: m[0], start, end: i }); }
    else if ((m = /^(?:@[A-Za-z0-9_][A-Za-z0-9_.$]*|\$?[A-Za-z_][A-Za-z0-9_.$]*)/.exec(rest))) { i += m[0].length; tokens.push({ kind: 'id', value: m[0][0] === '@' ? m[0].slice(1) : m[0], raw: m[0], start, end: i }); }
    else if (lenient) break; else fail('PARSE');
  }
  return tokens;
}

const resolveSheet = (book, key) => book?.sheets?.[key] || Object.values(book?.sheets || {}).find(s => s.name.toLowerCase() === String(key).toLowerCase()) || null;
const cleanIdent = k => String(k ?? '').replace(/^@/, '');
const buildCiMap = obj => { const m = new Map(); if (obj && typeof obj === 'object') for (const [k, v] of Object.entries(obj)) m.set(cleanIdent(k).toLowerCase(), { key: cleanIdent(k), value: v }); return m; };
const hasCiKey = (obj, name) => Boolean(obj && typeof obj === 'object' && Object.keys(obj).some(k => cleanIdent(k).toLowerCase() === cleanIdent(name).toLowerCase()));

function parseFormulaAst(source, bounds = OFFICE_LIMITS, namedRanges = null, scalars = null) {
  requireValue(typeof source === 'string' && source.startsWith('='), 'INVALID_CELL', 'Formula must begin with =');
  if (byteLength(source) > OFFICE_LIMITS.formulaBytes) fail('PARSE');
  const tokens = tokenizeOfficeFormula(source, false), references = [];
  let pos = 0;
  const peek = () => tokens[pos], next = () => tokens[pos++];
  const expectOp = op => { const t = next(); if (!t || t.kind !== 'op' || t.value !== op) fail('PARSE'); return t; };
  const isPrimary = t => t && (t.kind !== 'op' || t.value === '(');
  const expand = (a, b) => { const out = []; for (let r = a.row; r <= b.row; r++) for (let c = a.column; c <= b.column; c++) out.push(addressOf(r, c)); return out; };

  function atom(depth) {
    if (depth > 32) fail('PARSE');
    const t = next(); if (!t) fail('PARSE');
    if (t.kind === 'num') { if (!Number.isFinite(t.value)) fail('NUMBER'); return { kind: 'num', value: t.value }; }
    if (t.kind === 'str') return { kind: 'str', value: t.value };
    if (t.kind === 'err') return { kind: 'err', code: t.value };
    if (t.kind === 'op' && t.value === '(') { const expr = cmp(depth + 1); expectOp(')'); return expr; }
    if (t.kind === 'sheet') {
      const first = next(); if (!first || (first.kind !== 'id' && first.kind !== 'err')) fail('PARSE');
      if (first.kind === 'err') return { kind: 'err', code: first.value };
      let last = first;
      if (peek()?.kind === 'op' && peek().value === ':') { next(); last = next(); if (!last || last.kind !== 'id') fail('PARSE'); }
      const a = parseA1Ref(first.value, OFFICE_LIMITS), b = parseA1Ref(last.value, OFFICE_LIMITS);
      if (!a || !b || b.row < a.row || b.column < a.column) fail('REFERENCE');
      references.push({ kind: first === last ? 'cell' : 'range', sheet: t.value, text: source.slice(t.start, last.end), start: t.start, end: last.end, addresses: expand(a, b) });
      return { kind: 'range', sheet: t.value, a, b };
    }
    if (t.kind === 'id') {
      const upper = t.value.toUpperCase();
      if (peek()?.kind === 'op' && peek().value === '(') {
        next(); const args = [];
        if (!(peek()?.kind === 'op' && peek().value === ')')) { while (true) { args.push(cmp(depth + 1)); if (peek()?.kind === 'op' && peek().value === ',') next(); else break; } }
        expectOp(')'); return { kind: 'call', name: upper, args };
      }
      if (peek()?.kind !== 'op' || peek().value !== ':') {
        if (upper === 'TRUE' || upper === 'FALSE') return { kind: 'bool', value: upper === 'TRUE' };
        if (!t.value.includes('$') && (hasCiKey(namedRanges, t.value) || hasCiKey(scalars, t.value))) {
          references.push({ kind: 'name', sheet: null, text: t.raw, start: t.start, end: t.end, addresses: [] });
          return { kind: 'name', name: t.value };
        }
      }
      if (!t.raw.startsWith('@') && /^\$?[A-Za-z]{1,3}\$?\d+$/.test(t.value)) {
        const a = parseA1Ref(t.value, bounds); if (!a) fail('REFERENCE');
        let b = a, endTok = t;
        if (peek()?.kind === 'op' && peek().value === ':') {
          next(); endTok = next(); if (!endTok || endTok.kind !== 'id' || endTok.raw.startsWith('@')) fail('PARSE');
          b = parseA1Ref(endTok.value, bounds); if (!b || b.row < a.row || b.column < a.column) fail('REFERENCE');
        }
        references.push({ kind: endTok === t ? 'cell' : 'range', sheet: null, text: source.slice(t.start, endTok.end), start: t.start, end: endTok.end, addresses: expand(a, b) });
        return { kind: 'range', sheet: null, a, b };
      }
      if (peek()?.kind === 'op' && peek().value === ':') fail('REFERENCE');
      references.push({ kind: 'name', sheet: null, text: t.raw, start: t.start, end: t.end, addresses: [] });
      return { kind: 'name', name: t.value };
    }
    fail('PARSE');
  }
  const postfix = d => { let n = atom(d); while (peek()?.kind === 'op' && peek().value === '%' && !isPrimary(tokens[pos + 1])) { next(); n = { kind: 'pct', node: n }; } return n; };
  const unary = d => (peek()?.kind === 'op' && (peek().value === '+' || peek().value === '-')) ? { kind: 'unary', op: next().value, node: unary(d + 1) } : postfix(d);
  const power = d => { let l = unary(d); if (peek()?.kind === 'op' && peek().value === '^') { next(); l = { kind: 'bin', op: '^', left: l, right: power(d + 1) }; } return l; };
  const mul = d => { let l = power(d); while (peek()?.kind === 'op' && ['*', '/', '%'].includes(peek().value)) l = { kind: 'bin', op: next().value, left: l, right: power(d) }; return l; };
  const add = d => { let l = mul(d); while (peek()?.kind === 'op' && (peek().value === '+' || peek().value === '-')) l = { kind: 'bin', op: next().value, left: l, right: mul(d) }; return l; };
  const cat = d => { let l = add(d); while (peek()?.kind === 'op' && peek().value === '&') { next(); l = { kind: 'bin', op: '&', left: l, right: add(d) }; } return l; };
  const cmp = d => { let l = cat(d); while (peek()?.kind === 'op' && ['=', '<>', '<', '<=', '>', '>='].includes(peek().value)) l = { kind: 'bin', op: next().value, left: l, right: cat(d) }; return l; };
  const ast = cmp(0);
  if (pos !== tokens.length) fail('PARSE');
  return { ast, references };
}

export const extractOfficeReferences = (formula, bounds = OFFICE_LIMITS, namedRanges = null, scalars = null) => parseFormulaAst(formula, bounds, namedRanges, scalars).references;

export function inspectOfficeFormulaDraft(source, caret = source?.length, bounds = OFFICE_LIMITS, extraNames = null) {
  const empty = { references: [], functionName: null, functionMeta: null };
  if (typeof source !== 'string' || !source.startsWith('=') || byteLength(source) > OFFICE_LIMITS.formulaBytes) return empty;
  let tokens; try { tokens = tokenizeOfficeFormula(source, true); } catch { return empty; }
  const extraRangeMap = new Map(), extraScalarSet = new Set();
  if (extraNames) {
    if (Array.isArray(extraNames) || extraNames instanceof Set) {
      for (const k of extraNames) extraScalarSet.add(cleanIdent(k).toLowerCase());
    } else if (typeof extraNames === 'object') {
      const nr = extraNames.namedRanges && typeof extraNames.namedRanges === 'object' ? extraNames.namedRanges : (!extraNames.scalars ? extraNames : {});
      const sc = extraNames.scalars && typeof extraNames.scalars === 'object' ? extraNames.scalars : {};
      for (const [k, v] of Object.entries(nr)) {
        const ck = cleanIdent(k).toLowerCase(), rs = typeof v === 'string' ? v : v?.range;
        const parsed = typeof rs === 'string' ? parseA1Range(rs.includes('!') ? rs.slice(rs.lastIndexOf('!') + 1) : rs, OFFICE_LIMITS, false) : null;
        if (parsed) extraRangeMap.set(ck, parsed.addresses); else extraScalarSet.add(ck);
      }
      for (const k of Object.keys(sc)) extraScalarSet.add(cleanIdent(k).toLowerCase());
    }
  }
  const calls = [], refs = new Map();
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i], prev = tokens[i - 1];
    if (t.end <= caret) {
      if (t.kind === 'op' && t.value === '(') calls.push(prev?.kind === 'id' ? prev.value.toUpperCase() : null);
      if (t.kind === 'op' && t.value === ')') calls.pop();
    }
    if (t.kind === 'sheet' && tokens[i + 1]?.kind === 'id') {
      const s = tokens[i + 1], hasEnd = tokens[i + 2]?.value === ':' && tokens[i + 3]?.kind === 'id', e = hasEnd ? tokens[i + 3] : s;
      const r = parseA1Range(`${s.value}:${e.value}`, OFFICE_LIMITS, false);
      if (r) { const label = `${t.raw}${s.value.toUpperCase()}${hasEnd ? ':' + e.value.toUpperCase() : ''}`; if (!refs.has(label)) refs.set(label, { label, sheet: t.value, addresses: [], targetAddresses: r.addresses }); }
      i += hasEnd ? 3 : 1; continue;
    }
    if (t.kind === 'id' && !(tokens[i + 1]?.kind === 'op' && tokens[i + 1].value === '(')) {
      const hasEnd = tokens[i + 1]?.value === ':' && tokens[i + 2]?.kind === 'id', ck = t.value.toLowerCase();
      if (!hasEnd && (extraRangeMap.has(ck) || extraScalarSet.has(ck))) {
        if (!refs.has(t.raw)) refs.set(t.raw, { label: t.raw, sheet: null, addresses: extraRangeMap.get(ck) || [] });
        continue;
      }
      if (!t.raw.startsWith('@')) {
        const e = hasEnd ? tokens[i + 2] : t, r = parseA1Range(`${t.value}:${e.value}`, bounds, false);
        if (r) { const label = `${t.value.toUpperCase()}${hasEnd ? ':' + e.value.toUpperCase() : ''}`; if (!refs.has(label)) refs.set(label, { label, sheet: null, addresses: r.addresses }); }
        if (hasEnd) i += 2;
      }
    }
  }
  const fnName = [...calls].reverse().find(n => n && CATALOG_BY_NAME.has(n)) || null;
  return { references: [...refs.values()], functionName: fnName, functionMeta: fnName ? CATALOG_BY_NAME.get(fnName) : null };
}

const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
function parseDateParts(v) {
  if (typeof v === 'number' && Number.isFinite(v)) { const ms = Math.round(v) * 86400000 + EXCEL_EPOCH, d = new Date(ms); return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate(), ms }; }
  if (typeof v === 'string') {
    const m = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s].*)?$/.exec(v.trim());
    if (m) { const y = +m[1], mo = +m[2], da = +m[3], ms = Date.UTC(y, mo - 1, da), dt = new Date(ms); if (dt.getUTCFullYear() === y && dt.getUTCMonth() + 1 === mo && dt.getUTCDate() === da) return { y, m: mo, d: da, ms }; }
  }
  fail('VALUE');
}
function isoDate(y, m, d) {
  const dt = new Date(Date.UTC(y >= 0 && y < 100 ? 1900 + y : y, m - 1, d));
  if (Number.isNaN(dt.getTime())) fail('NUMBER');
  return `${String(dt.getUTCFullYear()).padStart(4, '0')}-${String(dt.getUTCMonth() + 1).padStart(2, '0')}-${String(dt.getUTCDate()).padStart(2, '0')}`;
}
function toNum(v) {
  if (v === null || v === undefined) return 0;
  if (typeof v === 'number') { if (!Number.isFinite(v)) fail('NUMBER'); return v; }
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (typeof v === 'string' && v.trim()) { const n = Number(v.trim()); if (Number.isFinite(n)) return n; }
  fail('VALUE');
}
const toStr = v => v === null || v === undefined ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v);
const toBool = v => typeof v === 'boolean' ? v : typeof v === 'number' ? v !== 0 : typeof v === 'string' && /^(true|false)$/i.test(v.trim()) ? v.trim().toLowerCase() === 'true' : fail('VALUE');
function formatWithPattern(val, pat) {
  const p = String(pat || '');
  if (/yyyy/i.test(p)) { const dt = parseDateParts(val); return isoDate(dt.y, dt.m, dt.d); }
  const n = toNum(val), dec = (p.split('.')[1] || '').replace(/[^0#]/g, '').length;
  if (p.endsWith('%')) return `${(n * 100).toFixed(dec)}%`;
  const [ip, fp] = Math.abs(n).toFixed(dec).split('.'), grouped = p.includes(',') ? ip.replace(/\B(?=(\d{3})+(?!\d))/g, ',') : ip;
  return `${n < 0 ? '-' : ''}${p.startsWith('$') ? '$' : ''}${grouped}${fp !== undefined ? '.' + fp : ''}`;
}
function compareScalars(a, b) {
  const na = a === null ? (typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0) : a;
  const nb = b === null ? (typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0) : b;
  if (typeof na === typeof nb) return typeof na === 'string' ? na.toLowerCase().localeCompare(nb.toLowerCase()) : (na === nb ? 0 : na < nb ? -1 : 1);
  const rank = x => typeof x === 'number' ? 1 : typeof x === 'string' ? 2 : 3;
  return rank(na) - rank(nb);
}
function wildcardRegex(pat) {
  let rx = '^';
  for (let i = 0; i < pat.length; i++) {
    if (pat[i] === '~' && i + 1 < pat.length) rx += pat[++i].replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    else rx += pat[i] === '*' ? '.*' : pat[i] === '?' ? '.' : pat[i].replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }
  return new RegExp(rx + '$', 'i');
}
function matchesCriteria(val, crit) {
  if (typeof crit === 'number' || typeof crit === 'boolean') return val === crit;
  const s = String(crit ?? ''), m = /^(<=|>=|<>|<|>|=)(.*)$/.exec(s), op = m ? m[1] : '=', raw = m ? m[2] : s;
  if (raw === '') return op === '<>' ? (val !== null && val !== '') : op === '=' ? (val === null || val === '') : false;
  const num = Number(raw);
  if (raw.trim() !== '' && Number.isFinite(num)) {
    if (op === '<>') return typeof val !== 'number' || val !== num;
    return typeof val === 'number' && (op === '=' ? val === num : op === '<' ? val < num : op === '<=' ? val <= num : op === '>' ? val > num : val >= num);
  }
  if ((op === '=' || op === '<>') && /[*?]/.test(raw)) { const hit = val !== null && val !== '' && wildcardRegex(raw).test(toStr(val)); return op === '=' ? hit : !hit; }
  if (val === null || val === '') return op === '<>';
  const cmp = toStr(val).toLowerCase().localeCompare(raw.toLowerCase());
  return op === '=' ? cmp === 0 : op === '<>' ? cmp !== 0 : op === '<' ? cmp < 0 : op === '<=' ? cmp <= 0 : op === '>' ? cmp > 0 : cmp >= 0;
}

const IRR_KNOTS = [-0.99, -0.9, -0.75, -0.5, -0.25, -0.1, 0, 0.05, 0.1, 0.2, 0.25, 0.5, 1, 2, 5, 10, 50, 100];
function solveIrr(cfs, guess, step) {
  if (!cfs.some(v => v > 0) || !cfs.some(v => v < 0)) fail('NUMBER');
  if (guess !== undefined && (!Number.isFinite(guess) || guess <= -1)) fail('NUMBER');
  const npvAt = r => { const u = 1 / (1 + r); let acc = 0; for (let i = cfs.length - 1; i >= 0; i--) acc = acc * u + cfs[i]; return acc; };
  const target = guess ?? 0, knots = [...new Set([...IRR_KNOTS, ...(guess !== undefined ? [Math.max(-0.9999, guess - 0.05), guess, guess + 0.05] : [])])].filter(k => k > -1).sort((a, b) => a - b);
  let best = null;
  for (let i = 0; i < knots.length; i++) {
    const r = knots[i], f = npvAt(r); if (!Number.isFinite(f)) continue;
    if (f === 0) return r === 0 ? 0 : r;
    if (i > 0) {
      const pr = knots[i - 1], pf = npvAt(pr);
      if (Number.isFinite(pf) && (pf > 0) !== (f > 0)) {
        const dist = Math.min(Math.abs(pr - target), Math.abs(r - target));
        if (!best || dist < best.dist) best = { lo: pr, flo: pf, hi: r, fhi: f, dist };
      }
    }
  }
  if (!best) fail('NUMBER');
  let { lo, flo, hi, fhi } = best, x0 = lo, f0 = flo, x1 = hi, f1 = fhi;
  for (let it = 0; it < 64; it++) {
    step();
    let nx = (lo + hi) / 2;
    if (it % 2 === 0 && Number.isFinite(f0) && Number.isFinite(f1) && f1 !== f0) {
      const sec = x1 - f1 * (x1 - x0) / (f1 - f0), pad = 0.05 * (hi - lo);
      if (sec > lo + pad && sec < hi - pad) nx = sec;
    }
    const fn = npvAt(nx);
    if (fn === 0 || hi - lo <= 1e-9) return Math.abs(nx) < 1e-12 ? 0 : nx;
    x0 = x1; f0 = f1; x1 = nx; f1 = fn;
    if ((fn > 0) === (flo > 0)) { lo = nx; flo = fn; } else { hi = nx; fhi = fn; }
  }
  const mid = (lo + hi) / 2;
  return Math.abs(mid) < 1e-12 ? 0 : mid;
}

function createEvalEngine(officeBook, { scalars = officeBook?.scalars, currentColumn = officeBook?.currentColumn } = {}) {
  const sheetsOut = {}, allLinks = [], compiled = new Map(), visiting = new Set(), sheetMap = officeBook?.sheets || {};
  const rangeMap = buildCiMap(officeBook?.namedRanges), scalarMap = buildCiMap(scalars);
  const evalContext = { currentColumn: currentColumn !== undefined && currentColumn !== null ? Math.trunc(currentColumn) : undefined };
  for (const sheetId of Object.keys(sheetMap)) sheetsOut[sheetId] = {};
  let steps = 0;
  const step = () => { if (++steps > OFFICE_LIMITS.steps) throw new SheetsError('LIMIT', 'Calculation operation limit exceeded'); };
  function getCellState(sheetId, address) {
    const sheet = sheetMap[sheetId]; if (!sheet) fail('REFERENCE');
    const outSheet = (sheetsOut[sheetId] ??= {});
    if (Object.hasOwn(outSheet, address)) return outSheet[address];
    const key = `${sheetId}!${address}`; if (visiting.has(key)) fail('CYCLE');
    const cell = sheet.cells?.[address]; if (!cell) return { value: null, display: '', links: [] };
    if (cell.type !== 'formula') return (outSheet[address] = { value: cell.value, display: cell.type === 'boolean' ? (cell.value ? 'TRUE' : 'FALSE') : String(cell.value ?? ''), links: [] });
    visiting.add(key); const deps = new Set(); let res;
    try {
      let parsed = compiled.get(key);
      if (!parsed) {
        try { parsed = parseFormulaAst(cell.value, sheet, officeBook.namedRanges, scalars); } catch (e) { if (e instanceof SheetsError) throw e; parsed = { error: e.code || 'PARSE' }; }
        compiled.set(key, parsed);
      }
      if (parsed.error) fail(parsed.error);
      const cellPos = parseA1Ref(address, OFFICE_LIMITS) || { row: 0, column: 0 };
      const rawVal = unwrapScalar(evalNode(parsed.ast, sheetId, cellPos, deps));
      const val = rawVal === null ? 0 : rawVal; if (typeof val === 'number' && !Number.isFinite(val)) fail('NUMBER');
      res = { value: val, display: typeof val === 'boolean' ? (val ? 'TRUE' : 'FALSE') : String(val), links: [...deps] };
    } catch (e) {
      if (!(e instanceof FormulaSignal)) throw e;
      res = { value: null, error: e.code, display: OFFICE_ERRORS[e.code] || '#VALUE!', links: [...deps] };
    } finally { visiting.delete(key); }
    outSheet[address] = res;
    for (const target of res.links) allLinks.push({ source: `${sheet.name}!${address}`, target });
    return res;
  }
  function makeRangeVal(sheetId, r1, r2, c1, c2, originSheetId, deps) {
    const sName = sheetMap[sheetId]?.name || sheetId, rec = addr => deps.add(sheetId === originSheetId ? addr : `${sName}!${addr}`);
    return {
      __range: true, sheetId, r1, r2, c1, c2, rows: r2 - r1 + 1, cols: c2 - c1 + 1,
      cell(dr, dc) { const addr = addressOf(r1 + dr, c1 + dc); rec(addr); const st = getCellState(sheetId, addr); if (st.error) fail(st.error); return st.value; },
      rawCell(dr, dc) { const addr = addressOf(r1 + dr, c1 + dc); rec(addr); return getCellState(sheetId, addr); },
      values() { const out = []; for (let r = 0; r <= r2 - r1; r++) for (let c = 0; c <= c2 - c1; c++) out.push(this.cell(r, c)); return out; },
    };
  }
  function resolveRefOrName(node, currentSheetId, deps) {
    if (node.kind === 'name') {
      const ck = cleanIdent(node.name).toLowerCase(), rHit = rangeMap.get(ck);
      if (rHit) {
        const entry = rHit.value;
        let ts = sheetMap[currentSheetId], rt = typeof entry === 'string' ? entry : entry?.range;
        if (typeof entry === 'object' && entry?.sheetId) ts = resolveSheet(officeBook, entry.sheetId);
        else if (typeof rt === 'string' && rt.includes('!')) {
          const b = rt.lastIndexOf('!'); ts = resolveSheet(officeBook, rt.slice(0, b).replace(/^'|'$/g, '').replaceAll("''", "'")); rt = rt.slice(b + 1);
        }
        if (!ts || !rt) fail('REFERENCE');
        const r = parseA1Range(rt, ts, false); if (!r) fail('REFERENCE');
        return makeRangeVal(ts.sheetId, r.startRow, r.endRow, r.startCol, r.endCol, currentSheetId, deps);
      }
      const sHit = scalarMap.get(ck);
      if (sHit) {
        deps.add(sHit.key);
        const sv = sHit.value;
        if (sv === null || sv === undefined) return null;
        if (typeof sv === 'number') { if (!Number.isFinite(sv)) fail('NUMBER'); return sv; }
        if (typeof sv === 'boolean' || typeof sv === 'string') return sv;
        fail('VALUE');
      }
      fail('NAME');
    }
    const ts = node.sheet ? resolveSheet(officeBook, node.sheet) : sheetMap[currentSheetId];
    if (!ts || node.b.row >= ts.rows || node.b.column >= ts.columns) fail('REFERENCE');
    return makeRangeVal(ts.sheetId, node.a.row, node.b.row, node.a.column, node.b.column, currentSheetId, deps);
  }
  const unwrapScalar = v => v && v.__range ? (v.rows === 1 && v.cols === 1 ? v.cell(0, 0) : fail('VALUE')) : v;
  const collectNums = (args, sheetId, cur, deps) => { const nums = []; for (const a of args) { const v = evalNode(a, sheetId, cur, deps); if (v && v.__range) { for (const x of v.values()) if (typeof x === 'number') nums.push(x); } else { const s = unwrapScalar(v); if (s !== null) nums.push(toNum(s)); } } return nums; };
  const flatSeries = (arg, sheetId, cur, deps) => { const v = evalNode(arg, sheetId, cur, deps); return v && v.__range ? v.values().map(x => x === null ? 0 : toNum(x)) : [v === null ? 0 : toNum(unwrapScalar(v))]; };
  const ctxIndex = (rv, cur) => evalContext.currentColumn !== undefined ? evalContext.currentColumn + 1 : (cur && rv?.__range && rv.rows === 1 && rv.cols > 1 && cur.column >= rv.c1 && cur.column <= rv.c2 ? cur.column - rv.c1 + 1 : (cur ? cur.column + 1 : fail('PARSE')));

  function evalCall(name, args, sheetId, cur, deps) {
    const need = (min, max = 256) => { if (args.length < min || args.length > max) fail('PARSE'); };
    const ev = i => unwrapScalar(evalNode(args[i], sheetId, cur, deps)), evRaw = i => evalNode(args[i], sheetId, cur, deps);
    const asRange = i => { const r = evRaw(i); if (!r || !r.__range) fail('VALUE'); return r; };
    switch (name) {
      case 'SUM': return collectNums(args, sheetId, cur, deps).reduce((a, b) => a + b, 0);
      case 'PRODUCT': { const ns = collectNums(args, sheetId, cur, deps); return ns.length ? ns.reduce((a, b) => a * b, 1) : 0; }
      case 'ABS': need(1, 1); return Math.abs(toNum(ev(0)));
      case 'ROUND': { need(1, 2); const n = toNum(ev(0)), f = 10 ** (args[1] ? Math.trunc(toNum(ev(1))) : 0); return Math.round((n + Number.EPSILON * Math.sign(n)) * f) / f; }
      case 'ROUNDUP': { need(1, 2); const n = toNum(ev(0)), f = 10 ** (args[1] ? Math.trunc(toNum(ev(1))) : 0); return n === 0 ? 0 : Math.sign(n) * Math.ceil(Math.abs(n) * f - 1e-12) / f; }
      case 'ROUNDDOWN': { need(1, 2); const n = toNum(ev(0)), f = 10 ** (args[1] ? Math.trunc(toNum(ev(1))) : 0); return Math.trunc(n * f) / f; }
      case 'INT': need(1, 1); return Math.floor(toNum(ev(0)));
      case 'MOD': { need(2, 2); const n = toNum(ev(0)), d = toNum(ev(1)); if (d === 0) fail('DIV_ZERO'); return n - d * Math.floor(n / d); }
      case 'POWER': { need(2, 2); const r = toNum(ev(0)) ** toNum(ev(1)); if (!Number.isFinite(r)) fail('NUMBER'); return r; }
      case 'SQRT': { need(1, 1); const n = toNum(ev(0)); if (n < 0) fail('NUMBER'); return Math.sqrt(n); }
      case 'SIGN': { need(1, 1); const n = toNum(ev(0)); return n > 0 ? 1 : n < 0 ? -1 : 0; }
      case 'SUMIF': case 'AVERAGEIF': {
        need(2, 3); const r = asRange(0), crit = ev(1), sr = args[2] ? asRange(2) : r; let sum = 0, cnt = 0;
        for (let dr = 0; dr < r.rows; dr++) for (let dc = 0; dc < r.cols; dc++) if (matchesCriteria(r.cell(dr, dc), crit)) { const sv = sr.cell(dr, dc); if (typeof sv === 'number') { sum += sv; cnt++; } }
        return name === 'AVERAGEIF' ? (cnt ? sum / cnt : fail('DIV_ZERO')) : sum;
      }
      case 'AVERAGE': { const ns = collectNums(args, sheetId, cur, deps); return ns.length ? ns.reduce((a, b) => a + b, 0) / ns.length : fail('DIV_ZERO'); }
      case 'COUNT': { let c = 0; for (const a of args) { const v = evalNode(a, sheetId, cur, deps); if (v && v.__range) { for (let r = 0; r < v.rows; r++) for (let k = 0; k < v.cols; k++) if (typeof v.rawCell(r, k).value === 'number') c++; } else if (typeof v === 'number') c++; } return c; }
      case 'COUNTA': { let c = 0; for (const a of args) { const v = evalNode(a, sheetId, cur, deps); if (v && v.__range) { for (let r = 0; r < v.rows; r++) for (let k = 0; k < v.cols; k++) { const st = v.rawCell(r, k); if (st.error || (st.value !== null && st.value !== '')) c++; } } else if (v !== null && v !== '') c++; } return c; }
      case 'COUNTBLANK': { need(1, 1); const r = asRange(0); let c = 0; for (let dr = 0; dr < r.rows; dr++) for (let dc = 0; dc < r.cols; dc++) { const st = r.rawCell(dr, dc); if (!st.error && (st.value === null || st.value === '')) c++; } return c; }
      case 'COUNTIF': { need(2, 2); const r = asRange(0), crit = ev(1); return r.values().filter(v => matchesCriteria(v, crit)).length; }
      case 'MIN': { const ns = collectNums(args, sheetId, cur, deps); return ns.length ? Math.min(...ns) : 0; }
      case 'MAX': { const ns = collectNums(args, sheetId, cur, deps); return ns.length ? Math.max(...ns) : 0; }
      case 'MEDIAN': { const ns = collectNums(args, sheetId, cur, deps).sort((a, b) => a - b); if (!ns.length) fail('NUMBER'); const m = ns.length >> 1; return ns.length % 2 ? ns[m] : (ns[m - 1] + ns[m]) / 2; }
      case 'STDEV': { const ns = collectNums(args, sheetId, cur, deps); if (ns.length < 2) fail('DIV_ZERO'); const mean = ns.reduce((a, b) => a + b, 0) / ns.length; return Math.sqrt(ns.reduce((s, x) => s + (x - mean) ** 2, 0) / (ns.length - 1)); }
      case 'RANK': { need(2, 3); const t = toNum(ev(0)), r = asRange(1), asc = args[2] ? toNum(ev(2)) !== 0 : false, ns = r.values().filter(v => typeof v === 'number').sort((a, b) => asc ? a - b : b - a), i = ns.indexOf(t); return i < 0 ? fail('NA') : i + 1; }
      case 'IF': need(2, 3); return toBool(ev(0) ?? false) ? ev(1) : (args[2] ? ev(2) : false);
      case 'IFS': { if (args.length < 2 || args.length % 2) fail('PARSE'); for (let i = 0; i < args.length; i += 2) if (toBool(ev(i) ?? false)) return ev(i + 1); fail('NA'); }
      case 'AND': case 'OR': case 'XOR': {
        need(1); const bs = [];
        for (const a of args) { const v = evalNode(a, sheetId, cur, deps); if (v && v.__range) { for (const x of v.values()) if (typeof x === 'boolean' || typeof x === 'number') bs.push(Boolean(x)); } else bs.push(toBool(unwrapScalar(v) ?? false)); }
        if (!bs.length) fail('VALUE');
        return name === 'AND' ? bs.every(Boolean) : name === 'OR' ? bs.some(Boolean) : bs.filter(Boolean).length % 2 === 1;
      }
      case 'NOT': need(1, 1); return !toBool(ev(0) ?? false);
      case 'IFERROR': need(2, 2); try { return ev(0); } catch (e) { if (e instanceof FormulaSignal && e.code !== 'CYCLE') return ev(1); throw e; }
      case 'IFNA': need(2, 2); try { return ev(0); } catch (e) { if (e instanceof FormulaSignal && e.code === 'NA') return ev(1); throw e; }
      case 'SWITCH': { need(3); const t = ev(0); let i = 1; for (; i + 1 < args.length; i += 2) if (compareScalars(t, ev(i)) === 0) return ev(i + 1); return i < args.length ? ev(i) : fail('NA'); }
      case 'CHOOSE': { need(2); const i = Math.trunc(toNum(ev(0))); return (i < 1 || i >= args.length) ? fail('VALUE') : ev(i); }
      case 'VLOOKUP': case 'HLOOKUP': {
        need(3, 4); const key = ev(0), r = asRange(1), idx = Math.trunc(toNum(ev(2))), approx = args[3] ? toBool(ev(3)) : true;
        const limit = name === 'VLOOKUP' ? r.cols : r.rows, span = name === 'VLOOKUP' ? r.rows : r.cols;
        if (idx < 1) fail('VALUE'); if (idx > limit) fail('REFERENCE');
        let best = -1;
        for (let i = 0; i < span; i++) {
          const kv = name === 'VLOOKUP' ? r.cell(i, 0) : r.cell(0, i);
          if (!approx) { if (matchesCriteria(kv, key)) return name === 'VLOOKUP' ? r.cell(i, idx - 1) : r.cell(idx - 1, i); }
          else if (kv !== null && typeof kv === typeof key && compareScalars(kv, key) <= 0) best = i;
        }
        return best >= 0 ? (name === 'VLOOKUP' ? r.cell(best, idx - 1) : r.cell(idx - 1, best)) : fail('NA');
      }
      case 'XLOOKUP': {
        need(3, 6); const key = ev(0), la = asRange(1).values(), ra = asRange(2).values();
        if (la.length !== ra.length) fail('VALUE');
        const mode = args[4] ? Math.trunc(toNum(ev(4))) : 0, search = args[5] ? Math.trunc(toNum(ev(5))) : 1;
        const order = search === -1 ? [...la.keys()].reverse() : [...la.keys()];
        for (const i of order) if (mode === 2 ? matchesCriteria(la[i], key) : compareScalars(la[i], key) === 0) return ra[i];
        if (mode === -1 || mode === 1) {
          let best = -1;
          for (const i of order) if (la[i] !== null) { const c = compareScalars(la[i], key); if ((mode === -1 && c < 0 && (best < 0 || compareScalars(la[i], la[best]) > 0)) || (mode === 1 && c > 0 && (best < 0 || compareScalars(la[i], la[best]) < 0))) best = i; }
          if (best >= 0) return ra[best];
        }
        return args[3] ? ev(3) : fail('NA');
      }
      case 'INDEX': {
        need(2, 3); const r = asRange(0), a1 = Math.trunc(toNum(ev(1))), row = r.rows === 1 && args.length === 2 ? 1 : a1, col = r.rows === 1 && args.length === 2 ? a1 : (args[2] ? Math.trunc(toNum(ev(2))) : 1);
        return (row < 1 || col < 1 || row > r.rows || col > r.cols) ? fail('REFERENCE') : r.cell(row - 1, col - 1);
      }
      case 'MATCH': {
        need(2, 3); const key = ev(0), r = asRange(1), mode = args[2] ? Math.trunc(toNum(ev(2))) : 1;
        if (r.rows > 1 && r.cols > 1) fail('NA');
        const arr = r.values();
        if (mode === 0) { const i = arr.findIndex(v => matchesCriteria(v, key)); return i < 0 ? fail('NA') : i + 1; }
        let best = -1;
        for (let i = 0; i < arr.length; i++) if (arr[i] !== null) { const c = compareScalars(arr[i], key); if ((mode > 0 && c <= 0) || (mode < 0 && c >= 0)) best = i; }
        return best < 0 ? fail('NA') : best + 1;
      }
      case 'OFFSET': {
        need(3, 5); const b = asRange(0), nr = b.r1 + Math.trunc(toNum(ev(1))), nc = b.c1 + Math.trunc(toNum(ev(2))), h = args[3] ? Math.trunc(toNum(ev(3))) : b.rows, w = args[4] ? Math.trunc(toNum(ev(4))) : b.cols, sh = sheetMap[b.sheetId];
        if (h < 1 || w < 1) fail('VALUE'); if (nr < 0 || nc < 0 || nr + h > sh.rows || nc + w > sh.columns) fail('REFERENCE');
        return makeRangeVal(b.sheetId, nr, nr + h - 1, nc, nc + w - 1, sheetId, deps);
      }
      case 'ROW': need(0, 1); return args.length ? asRange(0).r1 + 1 : (cur ? cur.row + 1 : 1);
      case 'COLUMN': need(0, 1); return args.length ? asRange(0).c1 + 1 : (evalContext.currentColumn !== undefined ? evalContext.currentColumn + 1 : (cur ? cur.column + 1 : 1));
      case 'ROWS': need(1, 1); return asRange(0).rows;
      case 'COLUMNS': need(1, 1); return asRange(0).cols;
      case 'CONCAT': { need(1); const p = []; for (const a of args) { const v = evalNode(a, sheetId, cur, deps); if (v && v.__range) p.push(...v.values().map(toStr)); else p.push(toStr(v)); } return p.join(''); }
      case 'TEXTJOIN': {
        need(3); const delim = toStr(ev(0)), skip = toBool(ev(1) ?? true), p = [];
        for (let i = 2; i < args.length; i++) { const v = evalNode(args[i], sheetId, cur, deps); for (const x of (v && v.__range ? v.values() : [v])) { const s = toStr(x); if (!skip || s !== '') p.push(s); } }
        return p.join(delim);
      }
      case 'LEFT': { need(1, 2); const s = toStr(ev(0)), n = args[1] ? Math.trunc(toNum(ev(1))) : 1; return n < 0 ? fail('VALUE') : s.slice(0, n); }
      case 'RIGHT': { need(1, 2); const s = toStr(ev(0)), n = args[1] ? Math.trunc(toNum(ev(1))) : 1; return n < 0 ? fail('VALUE') : (n === 0 ? '' : s.slice(-n)); }
      case 'MID': { need(3, 3); const s = toStr(ev(0)), st = Math.trunc(toNum(ev(1))), n = Math.trunc(toNum(ev(2))); return (st < 1 || n < 0) ? fail('VALUE') : s.slice(st - 1, st - 1 + n); }
      case 'LEN': need(1, 1); return toStr(ev(0)).length;
      case 'TRIM': need(1, 1); return toStr(ev(0)).trim().replace(/ +/g, ' ');
      case 'UPPER': need(1, 1); return toStr(ev(0)).toUpperCase();
      case 'LOWER': need(1, 1); return toStr(ev(0)).toLowerCase();
      case 'PROPER': need(1, 1); return toStr(ev(0)).toLowerCase().replace(/\b[a-z]/g, c => c.toUpperCase());
      case 'SUBSTITUTE': {
        need(3, 4); const s = toStr(ev(0)), oldT = toStr(ev(1)), newT = toStr(ev(2)); if (!oldT) return s;
        if (!args[3]) return s.split(oldT).join(newT);
        const nth = Math.trunc(toNum(ev(3))); if (nth < 1) fail('VALUE'); let c = 0;
        return s.replace(new RegExp(oldT.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'g'), m => (++c === nth ? newT : m));
      }
      case 'FIND': { need(2, 3); const sub = toStr(ev(0)), str = toStr(ev(1)), st = args[2] ? Math.trunc(toNum(ev(2))) : 1; if (st < 1) fail('VALUE'); const i = str.indexOf(sub, st - 1); return i < 0 ? fail('VALUE') : i + 1; }
      case 'VALUE': { need(1, 1); const raw = ev(0); if (typeof raw === 'number') return raw; const s = toStr(raw).trim(), pct = s.endsWith('%'), cl = (pct ? s.slice(0, -1) : s).replace(/^[$€£¥]/, '').replace(/,/g, '').trim(), n = Number(cl); if (!cl || !Number.isFinite(n)) fail('VALUE'); return pct ? n / 100 : n; }
      case 'TEXT': need(2, 2); return formatWithPattern(ev(0), toStr(ev(1)));
      case 'DATE': need(3, 3); return isoDate(Math.trunc(toNum(ev(0))), Math.trunc(toNum(ev(1))), Math.trunc(toNum(ev(2))));
      case 'YEAR': need(1, 1); return parseDateParts(ev(0)).y;
      case 'MONTH': need(1, 1); return parseDateParts(ev(0)).m;
      case 'DAY': need(1, 1); return parseDateParts(ev(0)).d;
      case 'EDATE': { need(2, 2); const p = parseDateParts(ev(0)), ms = p.m - 1 + Math.trunc(toNum(ev(1))), ty = p.y + Math.floor(ms / 12), tm = ((ms % 12) + 12) % 12; return isoDate(ty, tm + 1, Math.min(p.d, new Date(Date.UTC(ty, tm + 1, 0)).getUTCDate())); }
      case 'EOMONTH': { need(2, 2); const p = parseDateParts(ev(0)), dt = new Date(Date.UTC(p.y, p.m + Math.trunc(toNum(ev(1))), 0)); return isoDate(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate()); }
      case 'DAYS': need(2, 2); return Math.round((parseDateParts(ev(0)).ms - parseDateParts(ev(1)).ms) / 86400000);
      case 'DATEDIF': {
        need(3, 3); const s = parseDateParts(ev(0)), e = parseDateParts(ev(1)), u = toStr(ev(2)).toUpperCase(); if (s.ms > e.ms) fail('NUMBER');
        if (u === 'D') return Math.round((e.ms - s.ms) / 86400000);
        if (u === 'M') return (e.y - s.y) * 12 + (e.m - s.m) - (e.d < s.d ? 1 : 0);
        if (u === 'Y') return (e.y - s.y) - (e.m < s.m || (e.m === s.m && e.d < s.d) ? 1 : 0);
        if (u === 'YM') return (((e.m - s.m - (e.d < s.d ? 1 : 0)) % 12) + 12) % 12;
        if (u === 'MD') return e.d >= s.d ? e.d - s.d : new Date(Date.UTC(e.y, e.m - 1, 0)).getUTCDate() - s.d + e.d;
        fail('NUMBER');
      }
      case 'NPV': { need(2); const r = toNum(ev(0)); if (r <= -1) fail('DIV_ZERO'); const cfs = []; for (let i = 1; i < args.length; i++) cfs.push(...flatSeries(args[i], sheetId, cur, deps)); return cfs.reduce((acc, cf, i) => acc + cf / (1 + r) ** (i + 1), 0); }
      case 'IRR': { need(1, 2); const cfs = flatSeries(args[0], sheetId, cur, deps), guess = args[1] !== undefined ? toNum(ev(1)) : undefined; return solveIrr(cfs, guess, step); }
      case 'PMT': { need(3, 5); const r = toNum(ev(0)), n = toNum(ev(1)), pv = toNum(ev(2)), fv = args[3] ? toNum(ev(3)) : 0, tp = args[4] && toNum(ev(4)) ? 1 : 0; if (n === 0) fail('DIV_ZERO'); if (r === 0) return -(pv + fv) / n; const f = (1 + r) ** n; return -r * (pv * f + fv) / ((1 + r * tp) * (f - 1)); }
      case 'PV': { need(3, 5); const r = toNum(ev(0)), n = toNum(ev(1)), pmt = toNum(ev(2)), fv = args[3] ? toNum(ev(3)) : 0, tp = args[4] && toNum(ev(4)) ? 1 : 0; if (r === 0) return -(pmt * n + fv); const f = (1 + r) ** n; return -(pmt * (1 + r * tp) * (f - 1) / r + fv) / f; }
      case 'FV': { need(3, 5); const r = toNum(ev(0)), n = toNum(ev(1)), pmt = toNum(ev(2)), pv = args[3] ? toNum(ev(3)) : 0, tp = args[4] && toNum(ev(4)) ? 1 : 0; if (r === 0) return -(pv + pmt * n); const f = (1 + r) ** n; return -(pv * f + pmt * (1 + r * tp) * (f - 1) / r); }
      case 'LAG': case 'LEAD': {
        need(2, 4); const rv = evRaw(0), vals = rv && rv.__range ? rv.values().map(x => x === null ? 0 : toNum(x)) : [rv === null ? 0 : toNum(unwrapScalar(rv))];
        const hasIdx = args.length >= 3, idx = Math.round(hasIdx ? toNum(ev(1)) : ctxIndex(rv, cur)), off = Math.round(toNum(ev(hasIdx ? 2 : 1))), fb = args.length === 4 ? (ev(3) ?? 0) : 0;
        const p = name === 'LAG' ? idx - 1 - off : idx - 1 + off; return p >= 0 && p < vals.length ? vals[p] : fb;
      }
      case 'YTD': {
        need(1, 2); const rv = evRaw(0), vals = rv && rv.__range ? rv.values().map(x => x === null ? 0 : toNum(x)) : [rv === null ? 0 : toNum(unwrapScalar(rv))];
        const end = Math.min(vals.length, Math.max(0, Math.round(args.length === 2 ? toNum(ev(1)) : ctxIndex(rv, cur))));
        let sum = 0; for (let i = 0; i < end; i++) sum += vals[i]; return sum;
      }
      case 'ROLLING_SUM': case 'ROLLING_AVG': {
        need(2, 3); const rv = evRaw(0), vals = rv && rv.__range ? rv.values().map(x => x === null ? 0 : toNum(x)) : [rv === null ? 0 : toNum(unwrapScalar(rv))];
        const end = Math.min(vals.length, Math.max(0, Math.round(args.length === 3 ? toNum(ev(1)) : ctxIndex(rv, cur))));
        const w = Math.max(1, Math.round(toNum(ev(args.length === 3 ? 2 : 1)))), sl = vals.slice(Math.max(0, end - w), end);
        if (!sl.length) return 0;
        const s = sl.reduce((a, b) => a + b, 0); return name === 'ROLLING_SUM' ? s : s / sl.length;
      }
      case 'ISBLANK': need(1, 1); try { const v = evRaw(0); return v && v.__range && v.rows === 1 && v.cols === 1 ? v.rawCell(0, 0).value === null && !v.rawCell(0, 0).error : v === null; } catch (e) { if (e instanceof FormulaSignal && e.code !== 'CYCLE') return false; throw e; }
      case 'ISNUMBER': case 'ISTEXT': case 'ISLOGICAL': need(1, 1); try { const v = ev(0); return name === 'ISNUMBER' ? typeof v === 'number' : name === 'ISTEXT' ? typeof v === 'string' : typeof v === 'boolean'; } catch (e) { if (e instanceof FormulaSignal && e.code !== 'CYCLE') return false; throw e; }
      case 'ISERROR': need(1, 1); try { ev(0); return false; } catch (e) { if (e instanceof FormulaSignal && e.code !== 'CYCLE') return true; throw e; }
      case 'NA': need(0, 0); fail('NA');
      default: fail('NAME');
    }
  }

  function evalNode(node, sheetId, cur, deps) {
    step();
    if (node.kind === 'num' || node.kind === 'str' || node.kind === 'bool') return node.value;
    if (node.kind === 'err') fail(node.code);
    if (node.kind === 'range' || node.kind === 'name') return resolveRefOrName(node, sheetId, deps);
    if (node.kind === 'pct') return toNum(unwrapScalar(evalNode(node.node, sheetId, cur, deps))) / 100;
    if (node.kind === 'unary') { const v = toNum(unwrapScalar(evalNode(node.node, sheetId, cur, deps))); return node.op === '-' ? -v : v; }
    if (node.kind === 'call') return evalCall(node.name, node.args, sheetId, cur, deps);
    const l = unwrapScalar(evalNode(node.left, sheetId, cur, deps)), r = unwrapScalar(evalNode(node.right, sheetId, cur, deps));
    if (node.op === '&') return toStr(l) + toStr(r);
    if (['=', '<>', '<', '<=', '>', '>='].includes(node.op)) { const c = compareScalars(l, r); return node.op === '=' ? c === 0 : node.op === '<>' ? c !== 0 : node.op === '<' ? c < 0 : node.op === '<=' ? c <= 0 : node.op === '>' ? c > 0 : c >= 0; }
    const ln = toNum(l), rn = toNum(r);
    if ((node.op === '/' || node.op === '%') && rn === 0) fail('DIV_ZERO');
    const out = node.op === '+' ? ln + rn : node.op === '-' ? ln - rn : node.op === '*' ? ln * rn : node.op === '/' ? ln / rn : node.op === '%' ? ln % rn : ln ** rn;
    if (!Number.isFinite(out)) fail('NUMBER');
    return out;
  }
  return { sheetsOut, allLinks, sheetMap, getCellState, evalNode, unwrapScalar };
}

export function evaluateOfficeWorkbook(officeBook, options = {}) {
  const { sheetsOut, allLinks, sheetMap, getCellState } = createEvalEngine(officeBook, options);
  for (const sheetId of (officeBook?.sheetOrder || Object.keys(sheetMap))) {
    const sheet = sheetMap[sheetId]; if (!sheet?.cells) continue;
    for (const address of Object.keys(sheet.cells).sort()) getCellState(sheetId, address);
  }
  return { sheets: sheetsOut, links: allLinks };
}

export function evaluateFormulaExpression(source, { cells = {}, rows = 64, columns = 32, namedRanges = {}, scalars = {}, currentColumn } = {}) {
  requireValue(typeof source === 'string' && source.trim().length > 0, 'INVALID_CELL', 'Formula expression required');
  const expr = source.trim().startsWith('=') ? source.trim() : '=' + source.trim();
  let maxR = Math.max(1, Math.trunc(rows || 64)), maxC = Math.max(1, Math.trunc(columns || 32));
  const normCells = {};
  for (const [addr, raw] of Object.entries(cells || {})) {
    const ref = parseA1Ref(addr, OFFICE_LIMITS), parsed = parseOfficeCell(raw);
    if (ref && parsed) { normCells[ref.address] = parsed; maxR = Math.max(maxR, ref.row + 1); maxC = Math.max(maxC, ref.column + 1); }
  }
  for (const v of Object.values(namedRanges || {})) {
    const rs = typeof v === 'string' ? v : v?.range, r = typeof rs === 'string' ? parseA1Range(rs.includes('!') ? rs.slice(rs.lastIndexOf('!') + 1) : rs, OFFICE_LIMITS, false) : null;
    if (r) { maxR = Math.max(maxR, r.endRow + 1); maxC = Math.max(maxC, r.endCol + 1); }
  }
  const sheet = { sheetId: 'sheet_1', name: 'Sheet1', rows: Math.min(OFFICE_LIMITS.rows, maxR), columns: Math.min(OFFICE_LIMITS.columns, maxC), cells: normCells };
  const book = { contract: OFFICE_CONTRACT, activeSheetId: 'sheet_1', sheetOrder: ['sheet_1'], sheets: { sheet_1: sheet }, namedRanges: namedRanges || {} };
  const engine = createEvalEngine(book, { scalars, currentColumn });
  const deps = new Set(), cur = currentColumn !== undefined && currentColumn !== null ? { row: 0, column: Math.max(0, Math.trunc(currentColumn)) } : null;
  let references = [];
  try {
    const parsed = parseFormulaAst(expr, sheet, namedRanges, scalars);
    references = parsed.references;
    const rawVal = engine.unwrapScalar(engine.evalNode(parsed.ast, 'sheet_1', cur, deps));
    const val = rawVal === null ? 0 : rawVal; if (typeof val === 'number' && !Number.isFinite(val)) fail('NUMBER');
    const identifiers = [...new Set(references.filter(r => r.kind === 'name').map(r => cleanIdent(r.text)))];
    return { value: val, display: typeof val === 'boolean' ? (val ? 'TRUE' : 'FALSE') : String(val), links: [...deps], references, identifiers };
  } catch (e) {
    if (!(e instanceof FormulaSignal)) throw e;
    const identifiers = [...new Set(references.filter(r => r.kind === 'name').map(r => cleanIdent(r.text)))];
    return { value: null, error: e.code, display: OFFICE_ERRORS[e.code] || '#VALUE!', links: [...deps], references, identifiers };
  }
}

export function summarizeSelectionRange(values) {
  const flat = [], push = x => Array.isArray(x) ? x.forEach(push) : (x && typeof x === 'object' && ('value' in x || 'error' in x)) ? (!x.error && flat.push(x.value)) : flat.push(x);
  push(values ?? []);
  let count = 0, numericCount = 0, sum = 0, min = Infinity, max = -Infinity;
  for (const v of flat) {
    if (v !== null && v !== undefined && v !== '') count++;
    if (typeof v === 'number' && Number.isFinite(v)) { numericCount++; sum += v; if (v < min) min = v; if (v > max) max = v; }
  }
  return { count, numericCount, sum, average: numericCount ? sum / numericCount : null, min: numericCount ? min : null, max: numericCount ? max : null };
}

export function shiftFormulaTokens(formula, { sheetName = null, currentSheet = null, axis, index, delta }) {
  if (typeof formula !== 'string' || !formula.startsWith('=')) return formula;
  let tokens; try { tokens = tokenizeOfficeFormula(formula, false); } catch { return formula; }
  let out = '=', cursor = 1;
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i]; out += formula.slice(cursor, t.start); cursor = t.end;
    if (t.kind === 'id' && !t.raw.startsWith('@') && !(tokens[i + 1]?.kind === 'op' && tokens[i + 1].value === '(')) {
      const prevSheet = tokens[i - 1]?.kind === 'sheet' ? tokens[i - 1].value : null;
      const onTarget = prevSheet ? (sheetName && prevSheet.toLowerCase() === sheetName.toLowerCase()) : (!sheetName || sheetName === currentSheet);
      const ref = onTarget ? parseA1Ref(t.value, OFFICE_LIMITS) : null;
      if (ref) {
        const pos = axis === 'row' ? ref.row : ref.column;
        if (delta < 0 && pos >= index && pos < index - delta) { out += '#REF!'; continue; }
        const np = pos >= index ? pos + delta : pos, nr = axis === 'row' ? np : ref.row, nc = axis === 'col' ? np : ref.column;
        out += (nr < 0 || nc < 0 || nr >= OFFICE_LIMITS.rows || nc >= OFFICE_LIMITS.columns) ? '#REF!' : `${ref.absCol ? '$' : ''}${columnLabel(nc)}${ref.absRow ? '$' : ''}${nr + 1}`;
        continue;
      }
    }
    out += t.raw;
  }
  return out + formula.slice(cursor);
}
export function renameSheetInFormula(formula, oldName, newName) {
  if (typeof formula !== 'string' || !formula.startsWith('=')) return formula;
  let tokens; try { tokens = tokenizeOfficeFormula(formula, false); } catch { return formula; }
  const fmt = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(newName) ? `${newName}!` : `'${newName.replaceAll("'", "''")}'!`;
  let out = '=', cursor = 1;
  for (const t of tokens) {
    out += formula.slice(cursor, t.start); cursor = t.end;
    out += t.kind === 'sheet' && t.value.toLowerCase() === oldName.toLowerCase() ? fmt : t.raw;
  }
  return out + formula.slice(cursor);
}
