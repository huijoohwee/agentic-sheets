import { CONTRACT, LIMITS, STARTER_GRID, SheetsError, byteLength, requireValue } from './schema.mjs';
import { OFFICE_CONTRACT, compileOfficeFormula, evaluateOfficeWorkbook,
  inspectOfficeFormulaDraft, listOfficeFunctions, parseA1Range } from './formula-engine.mjs';

const FUNCTIONS = Object.freeze(listOfficeFunctions().map(fn => Object.freeze({
  ...fn,
  binding: CONTRACT,
  arguments: Object.freeze(fn.arguments.map(arg => Object.freeze({ ...arg }))),
  example: Object.freeze({ ...fn.example, cells: Object.freeze({ ...fn.example.cells }) }),
})));
const formulaKey = (sheetId, address) => `${sheetId}!${address}`;
const cellDependencies = links => new Set(links.filter(link => /^[A-Z]{1,2}[1-9]\d{0,2}$/.test(link)));
const asFormulaFailure = error => error?.code ? error : Object.assign(new Error('PARSE'), { code: 'PARSE' });
function publicReferences(references) { return references.map(({ sheet, ...reference }) => reference); }
function draftReferences(references) { return references.map(({ label, addresses }) => ({ label, addresses })); }
function namedRangeAddresses(reference, namedRanges, bounds) {
  const entry = Object.entries(namedRanges).find(([name]) => name.replace(/^@/, '').toLowerCase() === reference.text.replace(/^@/, '').toLowerCase())?.[1];
  const raw = typeof entry === 'string' ? entry : entry?.range;
  const range = typeof raw === 'string' ? raw.slice(raw.lastIndexOf('!') + 1) : null;
  return range ? parseA1Range(range, bounds, false)?.addresses ?? [] : [];
}

export function listFunctions() { return FUNCTIONS; }

export function compileFormula(source, bounds = STARTER_GRID, namedRanges = {}, scalars = {}) {
  requireValue(typeof source === 'string' && source.startsWith('='), 'INVALID_CELL', 'Formula must begin with =');
  requireValue(byteLength(source) <= LIMITS.formulaBytes, 'LIMIT', 'Cell exceeds byte limit');
  const compiled = compileOfficeFormula(source, bounds, namedRanges, scalars);
  requireValue(compiled.tokenCount <= LIMITS.tokens, 'LIMIT', 'Formula token limit exceeded');
  requireValue(compiled.maxDepth <= LIMITS.depth, 'LIMIT', 'Formula nesting limit exceeded');
  const references = publicReferences(compiled.references);
  const dependencies = new Set(compiled.references.flatMap(reference => reference.addresses.length
    ? reference.addresses : namedRangeAddresses(reference, namedRanges, bounds)));
  requireValue(dependencies.size <= LIMITS.edges, 'LIMIT', 'Range exceeds the dependency budget');
  return { node: compiled.ast, dependencies, references, tokenCount: compiled.tokenCount };
}

export function extractFormulaReferences(source, bounds = STARTER_GRID, namedRanges = {}, scalars = {}) {
  return compileFormula(source, bounds, namedRanges, scalars).references;
}

export function inspectFormulaDraft(source, caret = source?.length, bounds = STARTER_GRID, names = {}) {
  const inspected = inspectOfficeFormulaDraft(source, caret, bounds, names);
  if (inspected.tokenCount > LIMITS.tokens || (inspected.unknownCall && !inspected.knownCall) || inspected.invalidTail) return { references: [], functionName: null };
  return { references: draftReferences(inspected.references), functionName: inspected.functionName };
}

export function calculate(workbook, visitDependencies, context = {}) {
  const sheetId = 'sheet_1', sheetName = workbook.name || 'Sheet1';
  const namedRanges = context.namedRanges ?? workbook.namedRanges ?? {};
  const scalars = context.scalars ?? workbook.scalars ?? {};
  const compiled = new Map(), formulas = Object.entries(workbook.cells).filter(([, cell]) => cell.type === 'formula');
  let edges = 0, work = 0;
  for (const [address, cell] of formulas) {
    const key = formulaKey(sheetId, address);
    try {
      const code = compileFormula(cell.value, workbook, namedRanges, scalars);
      edges += code.dependencies.size;
      requireValue(edges <= LIMITS.edges, 'LIMIT', 'Workbook dependency limit exceeded');
      work += code.tokenCount + code.references.reduce((sum, reference) => sum + (reference.addresses.length
        ? reference.addresses.length : namedRangeAddresses(reference, namedRanges, workbook).length), 0);
      requireValue(work <= LIMITS.steps, 'LIMIT', 'Calculation operation limit exceeded');
      compiled.set(key, { ast: code.node, references: code.references });
    } catch (error) {
      if (error?.code === 'LIMIT' && error instanceof SheetsError) throw error;
      compiled.set(key, { error: asFormulaFailure(error).code });
    }
  }
  const book = { contract: OFFICE_CONTRACT, activeSheetId: sheetId, sheetOrder: [sheetId], namedRanges, scalars,
    sheets: { [sheetId]: { sheetId, name: sheetName, rows: workbook.rows, columns: workbook.columns, cells: workbook.cells } } };
  const evaluated = evaluateOfficeWorkbook(book, { scalars, currentColumn: context.currentColumn, compiled, maxSteps: LIMITS.steps });
  const sheet = evaluated.sheets[sheetId] ?? {}, results = {}, formulaAddresses = new Set(formulas.map(([address]) => address));
  let observedEdges = 0;
  for (const [address, cell] of Object.entries(workbook.cells).sort(([a], [b]) => a.localeCompare(b))) {
    if (!formulaAddresses.has(address)) { results[address] = { value: cell.value }; continue; }
    const result = sheet[address] ?? { value: null, error: 'PARSE', display: '#PARSE!', links: [] };
    const dependencies = cellDependencies(result.links ?? []);
    observedEdges += dependencies.size;
    requireValue(observedEdges <= LIMITS.edges, 'LIMIT', 'Workbook dependency limit exceeded');
    results[address] = result.error
      ? { value: null, error: result.error, display: result.display }
      : { value: result.value };
    if (visitDependencies) visitDependencies(address, dependencies);
  }
  return results;
}
