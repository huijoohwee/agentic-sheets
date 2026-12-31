export const CONTRACT = 'sheets/workbook/v1';
export const STARTER_GRID = Object.freeze({ rows: 32, columns: 16 });
export const LIMITS = Object.freeze({ rows: 512, columns: 128, gridCells: 4096, populatedCells: 512, formulas: 64, textBytes: 1024,
  formulaBytes: 256, bytes: 262144, tokens: 128, depth: 16, edges: 512, steps: 4096, operations: 64 });
/** The shared currency table: symbol and decimal places by ISO 4217 code. Each product keeps its own list of accepted codes. */
export const CURRENCIES = Object.freeze(Object.fromEntries(Object.entries({
  AUD: ['A$', 2], CAD: ['C$', 2], EUR: ['€', 2], GBP: ['£', 2], HKD: ['HK$', 2],
  JPY: ['¥', 0], MYR: ['RM', 2], NZD: ['NZ$', 2], SGD: ['S$', 2], USD: ['$', 2],
}).map(([code, [symbol, decimals]]) => [code, Object.freeze({ symbol, decimals })])));

/** Day 0 of a spreadsheet date serial. */
export const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
const MONTH_NAMES = 'January February March April May June July August September October November December'.split(' '), DAY_NAMES = 'Sunday Monday Tuesday Wednesday Thursday Friday Saturday'.split(' ');
const FORMAT_TOKEN = /"([^"]*)"|\\([\s\S])|_[\s\S]|\*[\s\S]|\[\$([^\]-]*)[^\]]*\]|\[([^\]]*)\]|(General|@)|(AM\/PM|A\/P)|([#0?][#0?,]*(?:\.[#0?]*,*)?|\.[#0?]+,*)(E[+-]0+)?|(y+|m+|d+|h+|s+(?:\.0+)?)|(%)|([\s\S])/gi;
const FORMATS = new Map();
/** Split a format code into its sections. Each section is a list of tokens, with the condition that selects it. */
function formatSections(code) {
  if (FORMATS.has(code)) return FORMATS.get(code);
  const sections = [{ tokens: [] }];
  for (const [, quoted, escaped, currency, bracket, general, half, digits, exponent, date, percent, other] of code.matchAll(FORMAT_TOKEN)) {
    const section = sections.at(-1), last = section.tokens.at(-1);
    if (other === ';') sections.push({ tokens: [] });
    else if (bracket !== undefined) {
      const test = /^(<=|>=|<>|<|>|=)(-?\d+(?:\.\d+)?)$/.exec(bracket);
      if (test) section.when = { op: test[1], value: +test[2] };
      else if (/^(?:h+|m+|s+)$/i.test(bracket)) section.tokens.push({ kind: 'elapsed', text: bracket.toLowerCase() });
    } else if (general) section.tokens.push({ kind: 'general' });
    else if (half) section.tokens.push({ kind: 'half', text: half });
    else if (digits) section.tokens.push({ kind: 'number', text: digits, exponent });
    else if (date) {
      // An m next to hours or seconds means minutes. Anywhere else it means the month.
      const kind = date[0].toLowerCase(), near = section.tokens.findLast(token => token.kind === 'date' || token.kind === 'elapsed');
      if (kind === 's' && near?.text[0] === 'm') near.minutes = true;
      section.tokens.push({ kind: 'date', text: date.toLowerCase(), minutes: kind === 'm' && near?.text[0] === 'h' });
    } else if (percent) section.tokens.push({ kind: 'percent' });
    else if (quoted ?? escaped ?? currency ?? other) {
      const text = quoted ?? escaped ?? currency ?? other;
      if (last?.kind === 'text') last.text += text; else section.tokens.push({ kind: 'text', text });
    }
  }
  if (FORMATS.size > 256) FORMATS.clear();
  FORMATS.set(code, sections); return sections;
}
export const isDateFormat = code => formatSections(String(code ?? ''))[0].tokens.some(token => token.kind === 'date' || token.kind === 'elapsed');
function fixedDigits(number, places) {
  // Round what a person reads: 1.005 becomes 1.01, although its stored value is slightly less.
  const shown = Number(number.toPrecision(15));
  return (shown < 1e15 && !/e/.test(String(shown)) ? Number(`${Math.round(Number(`${shown}e${places}`))}e-${places}`) : shown).toFixed(places);
}
function formatDigits(number, { text, exponent }) {
  // Commas at the end divide by a thousand each.
  const scale = /,*$/.exec(text.replace('.', ''))[0].length || /,*(?=\.|$)/.exec(text)[0].length, [whole, fraction = ''] = text.replace(/,+$/, '').split('.'), least = (whole.match(/0/g) ?? []).length, must = fraction.lastIndexOf('0') + 1;
  if (exponent) { const [base, power] = number.toExponential(fraction.length).split('e'); return `${base}E${power[0] === '-' ? '-' : exponent[1] === '+' ? '+' : ''}${power.slice(1).padStart(exponent.length - 2, '0')}`; }
  let [int, dec = ''] = fixedDigits(number / 1000 ** scale, fraction.length).split('.');
  while (dec.length > must && dec.endsWith('0')) dec = dec.slice(0, -1);
  int = (int === '0' && !least ? '' : int).padStart(least, '0');
  if (whole.replace(/,+$/, '').includes(',')) int = int.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return int + (text.includes('.') ? '.' + dec : '');
}
function formatDateToken(serial, { text, minutes, kind }, half) {
  const seconds = Math.round(serial * 86400), d = new Date(EXCEL_EPOCH + seconds * 1000), size = text.length, two = n => String(n).padStart(Math.min(size, 2), '0');
  if (kind === 'elapsed') return String(Math.floor(seconds / (text[0] === 'h' ? 3600 : text[0] === 'm' ? 60 : 1))).padStart(size, '0');
  if (text[0] === 'y') return size > 2 ? String(d.getUTCFullYear()).padStart(4, '0') : String(d.getUTCFullYear() % 100).padStart(2, '0');
  if (text[0] === 'd') return size > 2 ? DAY_NAMES[d.getUTCDay()].slice(0, size === 3 ? 3 : undefined) : two(d.getUTCDate());
  if (text[0] === 'h') return two(half ? d.getUTCHours() % 12 || 12 : d.getUTCHours());
  if (text[0] === 's') return two(d.getUTCSeconds());
  if (minutes) return two(d.getUTCMinutes());
  return size > 2 ? MONTH_NAMES[d.getUTCMonth()].slice(0, size === 3 ? 3 : size === 5 ? 1 : undefined) : two(d.getUTCMonth() + 1);
}
/** Show a number the way a spreadsheet format code describes it, such as #,##0.00;(#,##0.00) or d mmm yyyy. Cells and TEXT both use this. */
export function formatNumber(value, code) {
  const sections = formatSections(String(code)), holds = ({ op, value: limit }) => op === '<' ? value < limit : op === '>' ? value > limit : op === '<=' ? value <= limit : op === '>=' ? value >= limit : op === '=' ? value === limit : value !== limit;
  const conditional = sections.some(section => section.when), numeric = sections.slice(0, 3);
  const index = conditional ? Math.max(0, numeric.findIndex(section => !section.when || holds(section.when))) : value < 0 && numeric.length > 1 ? 1 : value === 0 && numeric.length > 2 ? 2 : 0;
  const { tokens } = numeric[index], general = number => String(Number(number.toPrecision(12)));
  if (tokens.some(token => token.kind === 'date' || token.kind === 'elapsed')) {
    if (value < 0 || value > 2958465.999999) return general(value);
    const half = tokens.some(token => token.kind === 'half');
    return tokens.map(token => token.kind === 'text' ? token.text : token.kind === 'half' ? (value % 1 >= 0.5 ? 'PM' : 'AM').slice(0, token.text.length === 3 ? 1 : 2) : token.kind === 'number' ? '' : formatDateToken(value, token, half)).join('');
  }
  if (tokens.filter(token => token.kind === 'number').length > 1) return general(value);
  const amount = Math.abs(value) * 100 ** tokens.filter(token => token.kind === 'percent').length;
  const body = tokens.map(token => token.kind === 'text' ? token.text : token.kind === 'percent' ? '%' : token.kind === 'general' ? general(amount) : token.kind === 'number' ? formatDigits(amount, token) : '').join('');
  // A section for negative numbers draws its own sign, such as brackets.
  return value < 0 && (index === 0 || conditional) && tokens.some(token => token.kind !== 'text') ? '-' + body : body;
}
const brightness = hex => [0, 2, 4].map(at => parseInt(hex.slice(at, at + 2), 16) / 255).map(part => part <= 0.04045 ? part / 12.92 : ((part + 0.055) / 1.055) ** 2.4).reduce((sum, part, i) => sum + part * [0.2126, 0.7152, 0.0722][i], 0);
/** The text colour for a filled cell: the file's own when it can be read on the fill, or else black or white. */
export function textOnFill(fill, color) {
  const contrast = text => { const [high, low] = [brightness(fill), brightness(text)].sort((a, b) => b - a); return (high + 0.05) / (low + 0.05); };
  return color && contrast(color) >= 4.5 ? color : contrast('000000') >= contrast('FFFFFF') ? '000000' : 'FFFFFF';
}
export class SheetsError extends Error {
  constructor(code, message) { super(message); this.name = 'SheetsError'; this.code = code; }
}
export function requireValue(condition, code, message) { if (!condition) throw new SheetsError(code, message); }
export const byteLength = text => new TextEncoder().encode(text).length;
export function record(value, label) {
  requireValue(value && typeof value === 'object' && !Array.isArray(value)
    && [Object.prototype, null].includes(Object.getPrototypeOf(value)), 'INVALID', `${label} must be an object`);
  return value;
}
export function keys(value, allowed, required = allowed) {
  record(value, 'Value');
  requireValue(Object.keys(value).every(key => allowed.includes(key)) && required.every(key => Object.hasOwn(value, key)),
    'INVALID', 'Unexpected or missing property');
}
export function identifier(value) {
  requireValue(typeof value === 'string' && /^[A-Za-z0-9][A-Za-z0-9:_-]{0,127}$/.test(value), 'INVALID_ID', 'Invalid identity');
  return value;
}
export function fitsGrid(rows, columns) {
  return Number.isSafeInteger(rows) && rows > 0 && rows <= LIMITS.rows
    && Number.isSafeInteger(columns) && columns > 0 && columns <= LIMITS.columns
    && rows * columns <= LIMITS.gridCells;
}
export function coordinate(address, bounds = LIMITS) {
  const match = typeof address === 'string' && /^([A-Z]{1,2})([1-9][0-9]{0,2})$/.exec(address);
  requireValue(match, 'REFERENCE', 'Invalid worksheet address');
  let column = 0;
  for (const letter of match[1]) column = column * 26 + letter.charCodeAt(0) - 64;
  const row = Number(match[2]);
  requireValue(row <= bounds.rows && column <= bounds.columns, 'REFERENCE', 'Address outside worksheet bounds');
  return { row: row - 1, column: column - 1 };
}
export function columnLabel(index) {
  requireValue(Number.isInteger(index) && index >= 0 && index < LIMITS.columns, 'REFERENCE', 'Invalid column index');
  let label = '';
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    label = String.fromCharCode(65 + (n - 1) % 26) + label;
  }
  return label;
}
export const addressOf = (row, column) => columnLabel(column) + (row + 1);
export function canonical(value) {
  let nodes = 0, bytes = 0;
  const charge = count => { bytes += count; requireValue(bytes <= LIMITS.bytes, 'LIMIT', 'Snapshot or command exceeds 256 KiB'); };
  const visit = (item, depth = 0) => {
    requireValue(++nodes <= 8192 && depth <= 16, 'LIMIT', 'JSON structure exceeds the limit');
    if (item === null || typeof item === 'boolean') { charge(5); return item; }
    if (typeof item === 'string') { requireValue(item.length <= LIMITS.bytes, 'LIMIT', 'String exceeds byte limit'); charge(byteLength(item) + 2); return item; }
    if (typeof item === 'number') { requireValue(Number.isFinite(item), 'INVALID', 'Numbers must be finite'); charge(String(item).length); return item; }
    if (Array.isArray(item)) { charge(item.length + 2); return item.map(entry => visit(entry, depth + 1)); }
    record(item, 'JSON value');
    requireValue(Object.getOwnPropertySymbols(item).length === 0, 'INVALID', 'Symbols are not JSON');
    charge(2);
    return Object.fromEntries(Object.keys(item).sort().map(key => { charge(byteLength(key) + 4); return [key, visit(item[key], depth + 1)]; }));
  };
  const text = JSON.stringify(visit(value));
  requireValue(byteLength(text) <= LIMITS.bytes, 'LIMIT', 'Snapshot or command exceeds 256 KiB');
  return text;
}
export function validateCell(cell) {
  keys(cell, ['type', 'value']);
  const { type, value } = cell;
  requireValue(['text', 'number', 'boolean', 'formula'].includes(type), 'INVALID_CELL', 'Unsupported cell type');
  if (type === 'number') requireValue(typeof value === 'number' && Number.isFinite(value), 'INVALID_CELL', 'Number must be finite');
  else if (type === 'boolean') requireValue(typeof value === 'boolean', 'INVALID_CELL', 'Boolean value required');
  else {
    requireValue(typeof value === 'string', 'INVALID_CELL', 'Text required');
    requireValue(byteLength(value) <= (type === 'formula' ? LIMITS.formulaBytes : LIMITS.textBytes), 'LIMIT', 'Cell exceeds byte limit');
    if (type === 'formula') requireValue(value.startsWith('='), 'INVALID_CELL', 'Formula must begin with =');
  }
  return { type, value };
}
function origin(value) {
  keys(value, ['workbookId', 'sheetId', 'revision']);
  identifier(value.workbookId); identifier(value.sheetId);
  requireValue(Number.isSafeInteger(value.revision) && value.revision > 0, 'INVALID_REVISION', 'Invalid source revision');
}
export function validateWorkbook(input) {
  keys(input, ['contract', 'schemaVersion', 'workbookId', 'sheetId', 'name', 'revision', 'rows', 'columns', 'cells', 'operations', 'provenance'],
    ['contract', 'schemaVersion', 'workbookId', 'sheetId', 'name', 'revision', 'rows', 'columns', 'cells', 'operations']);
  requireValue(input.contract === CONTRACT && input.schemaVersion === 1, 'VERSION', 'Unsupported workbook version');
  identifier(input.workbookId); identifier(input.sheetId);
  requireValue(typeof input.name === 'string' && input.name.trim() && byteLength(input.name) <= 80, 'INVALID', 'Workbook name must contain 1–80 bytes');
  requireValue(Number.isSafeInteger(input.revision) && input.revision >= 1, 'INVALID_REVISION', 'Invalid workbook revision');
  requireValue(fitsGrid(input.rows, input.columns), 'LIMIT', 'Workbook dimensions exceed the local grid limit');
  record(input.cells, 'Cells');
  requireValue(Object.keys(input.cells).length <= LIMITS.populatedCells, 'LIMIT', 'Cell limit exceeded');
  let formulas = 0;
  for (const [address, cell] of Object.entries(input.cells)) {
    coordinate(address, input); validateCell(cell);
    if (cell.type === 'formula') formulas++;
  }
  requireValue(formulas <= LIMITS.formulas, 'LIMIT', 'Formula cell limit exceeded');
  requireValue(Array.isArray(input.operations) && input.operations.length <= LIMITS.operations, 'LIMIT', 'Operation log exceeds limit');
  const ids = new Set();
  for (const op of input.operations) {
    keys(op, ['operationId', 'fingerprint', 'workbookId', 'revision']);
    identifier(op.operationId); identifier(op.workbookId);
    requireValue(!ids.has(op.operationId) && /^[a-f0-9]{64}$/.test(op.fingerprint)
      && Number.isSafeInteger(op.revision) && op.revision > 0, 'INVALID', 'Invalid operation receipt');
    ids.add(op.operationId);
  }
  if (input.provenance !== undefined) origin(input.provenance);
  return JSON.parse(canonical(input));
}
export function decodeSnapshot(text) {
  requireValue(typeof text === 'string' && byteLength(text) <= LIMITS.bytes, 'LIMIT', 'Snapshot exceeds 256 KiB');
  let data;
  try { data = JSON.parse(text); } catch { throw new SheetsError('INVALID', 'Snapshot is not valid JSON'); }
  return validateWorkbook(data);
}
export function parseInput(text) {
  if (text === '') return null;
  if (text.startsWith("'")) return validateCell({ type: 'text', value: text.slice(1) });
  if (text.startsWith('=')) return validateCell({ type: 'formula', value: text });
  if (/^(true|false)$/i.test(text)) return { type: 'boolean', value: text.toLowerCase() === 'true' };
  if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(text)) return validateCell({ type: 'number', value: Number(text) });
  return validateCell({ type: 'text', value: text });
}
/**
 * The cell for a value from a data file. It is a number only when the number says the same thing, so a postcode such as 018956,
 * a phone number, a code such as 1E5 and an ID longer than 15 digits stay text. A data file never brings a formula.
 */
export function dataCell(text) {
  if (text === '' || text == null) return null;
  if (/^(?:true|false)$/i.test(text)) return { type: 'boolean', value: text.toLowerCase() === 'true' };
  const plain = /^-?(?:0|[1-9]\d*)?(?:\.\d+)?$/.test(text) && /\d/.test(text) && text.replace(/^-?0*\.?0*|\./g, '').length <= 15;
  return plain ? { type: 'number', value: Number(text) } : { type: 'text', value: String(text) };
}
export function inputOf(cell) {
  if (!cell) return '';
  if (cell.type === 'text') return cell.value === '' || /^[=']|^(?:true|false)$|^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(cell.value) ? `'${cell.value}` : cell.value;
  return String(cell.value);
}
