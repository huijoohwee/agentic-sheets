import { CONTRACT, LIMITS, STARTER_GRID, SheetsError, byteLength, coordinate, addressOf, requireValue } from './schema.mjs';
class FormulaError extends Error { constructor(code) { super(code); this.code = code; } }
const problem = code => { throw new FormulaError(code); };
const errors = { PARSE: '#PARSE!', REFERENCE: '#REF!', VALUE: '#VALUE!', DIV_ZERO: '#DIV/0!', CYCLE: '#CYCLE!', NUMBER: '#NUM!' };

const argSpec = (name, kind, description) => Object.freeze({ name, kind, description });
const rangeArg = argSpec('start:end', 'range', 'One rectangular range, from its upper-left to lower-right cell.');
const indexArg = argSpec('index', 'number', 'One-based position within the flattened series.');
const offsetArg = argSpec('offset', 'number', 'Step count relative to the one-based index.');
const fallbackArg = argSpec('fallback', 'number', 'Optional value returned when the shifted index is out of bounds.');
const windowArg = argSpec('window', 'number', 'Trailing period count, clamped to at least 1.');
const rateArg = argSpec('rate', 'number', 'Periodic discount rate greater than -1.');

function fnSpec(id, name, args, summary, cells, formula, result) {
  return Object.freeze({
    id, name, binding: CONTRACT, signature: `${name}(${args.map(a => a.name).join(', ')})`,
    arguments: Object.freeze(args), summary,
    example: Object.freeze({ cells: Object.freeze(cells), formula, result }),
  });
}

const installedFunctions = Object.freeze([
  fnSpec('finance.irr', 'IRR', [rangeArg],
    'Solves the periodic internal rate of return for cashflows that change sign.',
    { A1: -100, A2: 125 }, '=IRR(A1:A2)', 0.25),
  fnSpec('series.lag', 'LAG', [rangeArg, indexArg, offsetArg, fallbackArg],
    'Returns an earlier value from the flattened series, or fallback when out of bounds.',
    { A1: 10, A2: 25, A3: 40 }, '=LAG(A1:A3, 3, 1, 0)', 25),
  fnSpec('series.lead', 'LEAD', [rangeArg, indexArg, offsetArg, fallbackArg],
    'Returns a later value from the flattened series, or fallback when out of bounds.',
    { A1: 10, A2: 25, A3: 40 }, '=LEAD(A1:A3, 1, 2, 0)', 40),
  fnSpec('finance.npv', 'NPV', [rateArg, rangeArg],
    'Discounts periodic cashflows from period 1 through n at the given rate.',
    { A1: 50, A2: 75 }, '=NPV(0.25, A1:A2)', 88),
  fnSpec('series.rolling_avg', 'ROLLING_AVG', [rangeArg, indexArg, windowArg],
    'Computes the trailing arithmetic mean ending at the one-based index.',
    { A1: 10, A2: 20, A3: 30 }, '=ROLLING_AVG(A1:A3, 3, 2)', 25),
  fnSpec('series.rolling_sum', 'ROLLING_SUM', [rangeArg, indexArg, windowArg],
    'Computes the trailing sum ending at the one-based index.',
    { A1: 10, A2: 20, A3: 30 }, '=ROLLING_SUM(A1:A3, 3, 2)', 50),
  fnSpec('math.sum', 'SUM', [rangeArg],
    'Adds the numbers in the range. Empty cells count as zero.',
    { A1: 2, A2: 3 }, '=SUM(A1:A2)', 5),
  fnSpec('series.ytd', 'YTD', [rangeArg, indexArg],
    'Accumulates the series from the first element through the one-based index.',
    { A1: 10, A2: 20, A3: 30 }, '=YTD(A1:A3, 2)', 30),
].sort((a, b) => a.name.localeCompare(b.name)));

export function listFunctions() { return installedFunctions; }

// Keep the recognized names in the lexer identical to the installed workbook bindings.
const functionNames = installedFunctions.map(fn => fn.name);
const functionSet = new Set(functionNames);
const fnPattern = [...functionNames].sort((a, b) => b.length - a.length).join('|');
const cellToken = String.raw`\$?[A-Z]+\$?[0-9]+`;
const isCell = new RegExp(`^${cellToken}$`);
const addressToken = token => typeof token === 'string' && isCell.test(token) ? token.replaceAll('$', '') : null;
const nextToken = new RegExp(String.raw`^(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?|^${cellToken}|^(?:${fnPattern})\b|^[+*/():,-]`, 'i');

function scan(source, visit, draft = false) {
  const text = source;
  for (let offset = 1; offset < text.length;) {
    if (/\s/.test(text[offset])) { offset++; continue; }
    const match = nextToken.exec(text.slice(offset));
    if (!match) {
      if (!draft) return false;
      const tail = text.slice(offset).toUpperCase();
      return /^\$?[A-Z]*\$?$/.test(tail) || functionNames.some(name => name.startsWith(tail));
    }
    offset += match[0].length;
    visit(match[0].toUpperCase(), offset);
  }
  return true;
}

function rectangle(start, end, bounds) {
  const a = coordinate(addressToken(start), bounds), b = coordinate(addressToken(end), bounds), addresses = [];
  if (b.row < a.row || b.column < a.column) return addresses;
  requireValue((b.row - a.row + 1) * (b.column - a.column + 1) <= LIMITS.edges, 'LIMIT', 'Range exceeds the dependency budget');
  for (let row = a.row; row <= b.row; row++) {
    for (let column = a.column; column <= b.column; column++) addresses.push(addressOf(row, column));
  }
  return addresses;
}

// Inspect bounded, potentially incomplete editor text without reading or changing a workbook.
export function inspectFormulaDraft(source, caret = source?.length, bounds = STARTER_GRID) {
  const empty = { references: [], functionName: null };
  if (typeof source !== 'string' || !source.startsWith('=') || source.length > LIMITS.formulaBytes
      || byteLength(source) > LIMITS.formulaBytes) return empty;
  const tokens = [], calls = [];
  let previous = '';
  const recognized = scan(source, (token, end) => {
    if (end <= caret) {
      if (token === '(') calls.push(functionSet.has(previous) ? previous : null);
      if (token === ')') calls.pop();
    }
    tokens.push(token);
    previous = token;
  }, true);
  if (!recognized || tokens.length > LIMITS.tokens) return empty;
  const references = new Map();
  for (let i = 0; i < tokens.length; i++) {
    const start = tokens[i];
    if (!isCell.test(start)) continue;
    const hasEnd = tokens[i + 1] === ':' && tokens[i + 2] !== undefined;
    const end = hasEnd ? tokens[i + 2] : start;
    if (hasEnd) i += 2;
    const label = hasEnd ? start + ':' + end : start;
    if (references.has(label)) continue;
    try {
      const addresses = rectangle(start, end, bounds);
      if (addresses.length) references.set(label, { label, addresses });
    } catch (failure) {
      if (!(failure instanceof SheetsError) || !['REFERENCE', 'LIMIT'].includes(failure.code)) throw failure;
    }
  }
  return { references: [...references.values()], functionName: calls.findLast(Boolean) ?? null };
}

function validArity(name, count) {
  if (name === 'SUM' || name === 'IRR') return count >= 1;
  if (name === 'NPV') return count >= 2;
  if (name === 'YTD') return count === 2;
  if (name === 'ROLLING_SUM' || name === 'ROLLING_AVG') return count === 3;
  if (name === 'LAG' || name === 'LEAD') return count === 3 || count === 4;
  return false;
}

export function compileFormula(source, bounds = STARTER_GRID) {
  const tokens = [], ends = [], dependencies = new Set(), references = [];
  requireValue(typeof source === 'string' && source.startsWith('='), 'INVALID_CELL', 'Formula must begin with =');
  requireValue(byteLength(source) <= LIMITS.formulaBytes, 'LIMIT', 'Cell exceeds byte limit');
  let index = 0;
  if (!scan(source, (token, end) => {
    tokens.push(token); ends.push(end);
    requireValue(tokens.length <= LIMITS.tokens, 'LIMIT', 'Formula token limit exceeded');
  })) problem('PARSE');
  const ref = address => {
    dependencies.add(address);
    return { kind: 'ref', address };
  };
  function reference(first, last) {
    const start = ends[first] - tokens[first].length, end = ends[last];
    let addresses;
    try { addresses = rectangle(tokens[first], tokens[last], bounds); }
    catch (error) { if (error.code === 'REFERENCE') problem('REFERENCE'); throw error; }
    if (!addresses.length) problem('REFERENCE');
    references.push({ kind: first === last ? 'cell' : 'range', text: source.slice(start, end), start, end, addresses });
    return addresses;
  }
  const take = token => { if (tokens[index++] !== token) problem('PARSE'); };
  function atom(depth) {
    requireValue(depth <= LIMITS.depth, 'LIMIT', 'Formula nesting limit exceeded');
    const token = tokens[index++];
    if (token === '(') { const node = expression(depth + 1); take(')'); return node; }
    if (functionSet.has(token)) {
      take('(');
      const args = [];
      if (tokens[index] !== ')') {
        while (true) {
          if (isCell.test(tokens[index]) && tokens[index + 1] === ':') {
            const first = index++;
            take(':');
            const last = index++;
            if (!isCell.test(tokens[last])) problem('REFERENCE');
            args.push({ kind: 'range', items: reference(first, last).map(ref) });
          } else {
            args.push(expression(depth + 1));
          }
          if (tokens[index] === ',') { index++; continue; }
          break;
        }
      }
      take(')');
      if (!validArity(token, args.length)) problem('PARSE');
      return { kind: 'call', name: token, args };
    }
    if (isCell.test(token)) return ref(reference(index - 1, index - 1)[0]);
    if (token && /^(?:\d|\.)/.test(token)) {
      const value = Number(token); if (!Number.isFinite(value)) problem('NUMBER');
      return { kind: 'number', value };
    }
    problem('PARSE');
  }
  function unary(depth) {
    requireValue(depth <= LIMITS.depth, 'LIMIT', 'Formula nesting limit exceeded');
    if (tokens[index] === '+' || tokens[index] === '-') return { kind: 'unary', op: tokens[index++], node: unary(depth + 1) };
    return atom(depth);
  }
  function term(depth) {
    let left = unary(depth);
    while (tokens[index] === '*' || tokens[index] === '/') left = { kind: 'binary', op: tokens[index++], left, right: unary(depth) };
    return left;
  }
  function expression(depth) {
    let left = term(depth);
    while (tokens[index] === '+' || tokens[index] === '-') left = { kind: 'binary', op: tokens[index++], left, right: term(depth) };
    return left;
  }
  const node = expression(0);
  if (index !== tokens.length) problem('PARSE');
  return { node, dependencies, references };
}

/** Accepted formula occurrences in source order, with zero-based UTF-16 spans. */
export function extractFormulaReferences(source, bounds = STARTER_GRID) {
  return compileFormula(source, bounds).references;
}

const IRR_KNOTS = [-0.99, -0.9, -0.75, -0.5, -0.25, -0.1, 0, 0.05, 0.1, 0.2, 0.25, 0.5, 1, 2, 5, 10];
function solveIrr(flat, step) {
  let hasPos = false, hasNeg = false;
  for (const v of flat) { if (v > 0) hasPos = true; else if (v < 0) hasNeg = true; }
  if (!hasPos || !hasNeg) problem('NUMBER');
  const npvAt = r => {
    const u = 1 / (1 + r);
    let acc = 0;
    for (let i = flat.length - 1; i >= 0; i--) acc = acc * u + flat[i];
    return acc;
  };
  let best = null;
  for (let i = 0; i < IRR_KNOTS.length; i++) {
    const r = IRR_KNOTS[i], f = npvAt(r);
    if (f === 0) return r === 0 ? 0 : r;
    if (i > 0) {
      const prevR = IRR_KNOTS[i - 1], prevF = npvAt(prevR);
      if ((prevF > 0) !== (f > 0)) {
        const dist = Math.min(Math.abs(prevR), Math.abs(r));
        if (!best || dist < best.dist) best = { lo: prevR, flo: prevF, hi: r, fhi: f, dist };
      }
    }
  }
  if (!best) problem('NUMBER');
  let { lo, flo, hi, fhi } = best, x0 = lo, f0 = flo, x1 = hi, f1 = fhi;
  for (let iter = 0; iter < 64; iter++) {
    step();
    let next = (lo + hi) / 2;
    if (iter % 2 === 0 && Number.isFinite(f0) && Number.isFinite(f1) && f1 !== f0) {
      const secant = x1 - f1 * (x1 - x0) / (f1 - f0), margin = 0.05 * (hi - lo);
      if (secant > lo + margin && secant < hi - margin) next = secant;
    }
    const fn = npvAt(next);
    if (fn === 0 || hi - lo <= 1e-9) return Math.abs(next) < 1e-12 ? 0 : next;
    x0 = x1; f0 = f1; x1 = next; f1 = fn;
    if ((fn > 0) === (flo > 0)) { lo = next; flo = fn; } else { hi = next; fhi = fn; }
  }
  const mid = (lo + hi) / 2;
  return Math.abs(mid) < 1e-12 ? 0 : mid;
}

export function calculate(workbook, visitDependencies) {
  const compiled = new Map(), results = {}, visiting = new Set();
  let edges = 0, steps = 0;
  for (const [address, cell] of Object.entries(workbook.cells)) {
    if (cell.type !== 'formula') continue;
    try {
      const code = compileFormula(cell.value, workbook); compiled.set(address, code);
      edges += code.dependencies.size;
      requireValue(edges <= LIMITS.edges, 'LIMIT', 'Workbook dependency limit exceeded');
    } catch (error) {
      if (error instanceof SheetsError) throw error;
      if (!(error instanceof FormulaError)) throw error;
      compiled.set(address, { error: error.code });
    }
  }
  const step = () => requireValue(++steps <= LIMITS.steps, 'LIMIT', 'Calculation operation limit exceeded');
  function numeric(address) {
    const result = cellResult(address);
    if (result.error) problem(result.error);
    if (result.value === null) return 0;
    if (typeof result.value !== 'number') problem('VALUE');
    return result.value;
  }
  const evalSeries = arg => arg.kind === 'range' ? arg.items.map(evaluate) : [evaluate(arg)];
  const evalScalar = arg => {
    if (arg.kind !== 'range') return evaluate(arg);
    if (arg.items.length !== 1) problem('VALUE');
    return evaluate(arg.items[0]);
  };
  function evaluateCall(name, args) {
    if (name === 'SUM') return args.flatMap(evalSeries).reduce((acc, v) => acc + v, 0);
    if (name === 'LAG' || name === 'LEAD') {
      const flat = evalSeries(args[0]), idx = Math.round(evalScalar(args[1])), off = Math.round(evalScalar(args[2]));
      const fb = args.length === 4 ? evalScalar(args[3]) : 0;
      const pos = name === 'LAG' ? idx - 1 - off : idx - 1 + off;
      return pos >= 0 && pos < flat.length ? flat[pos] : fb;
    }
    if (name === 'YTD') {
      const flat = evalSeries(args[0]), end = Math.min(flat.length, Math.max(0, Math.round(evalScalar(args[1]))));
      let sum = 0;
      for (let i = 0; i < end; i++) sum += flat[i];
      return sum;
    }
    if (name === 'ROLLING_SUM' || name === 'ROLLING_AVG') {
      const flat = evalSeries(args[0]), end = Math.min(flat.length, Math.max(0, Math.round(evalScalar(args[1]))));
      const w = Math.max(1, Math.round(evalScalar(args[2]))), slice = flat.slice(Math.max(0, end - w), end);
      if (!slice.length) return 0;
      const sum = slice.reduce((acc, v) => acc + v, 0);
      return name === 'ROLLING_SUM' ? sum : sum / slice.length;
    }
    if (name === 'NPV') {
      const rate = evalScalar(args[0]);
      if (rate <= -1) problem('DIV_ZERO');
      return args.slice(1).flatMap(evalSeries).reduce((acc, cf, i) => acc + cf / ((1 + rate) ** (i + 1)), 0);
    }
    return solveIrr(args.flatMap(evalSeries), step);
  }
  function evaluate(node) {
    step();
    if (node.kind === 'number') return node.value;
    if (node.kind === 'ref') return numeric(node.address);
    if (node.kind === 'unary') return node.op === '-' ? -evaluate(node.node) : evaluate(node.node);
    if (node.kind === 'call') return evaluateCall(node.name, node.args);
    const left = evaluate(node.left), right = evaluate(node.right);
    if (node.op === '/' && right === 0) problem('DIV_ZERO');
    return node.op === '+' ? left + right : node.op === '-' ? left - right : node.op === '*' ? left * right : left / right;
  }
  function cellResult(address) {
    if (Object.hasOwn(results, address)) return results[address];
    if (visiting.has(address)) problem('CYCLE');
    const cell = workbook.cells[address];
    if (!cell || cell.type !== 'formula') return { value: cell?.value ?? null };
    visiting.add(address);
    let result;
    try {
      const code = compiled.get(address);
      if (code.error) problem(code.error);
      const value = evaluate(code.node);
      if (!Number.isFinite(value)) problem('NUMBER');
      result = { value };
    } catch (error) {
      if (!(error instanceof FormulaError)) throw error;
      result = { value: null, error: error.code, display: errors[error.code] };
    } finally { visiting.delete(address); }
    results[address] = result;
    return result;
  }
  for (const address of Object.keys(workbook.cells).sort()) results[address] = cellResult(address);
  if (visitDependencies) {
    for (const [address, code] of compiled) {
      if (code.dependencies) visitDependencies(address, code.dependencies);
    }
  }
  return results;
}
