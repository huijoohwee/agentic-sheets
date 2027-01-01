import test from 'node:test';
import assert from 'node:assert/strict';
import { pathToFileURL } from 'node:url';
import * as core from 'agentic-sheets';

const typed = value => typeof value === 'number' ? { type: 'number', value }
  : typeof value === 'boolean' ? { type: 'boolean', value } : { type: 'text', value: String(value) };
const formula = value => ({ type: 'formula', value });
async function create(api, cells) {
  const result = await api.executeWorkbook(null, {
    contract: api.CONTRACT, operation: 'create', expectedRevision: 0, operationId: 'example',
    payload: { workbookId: 'functions', sheetId: 'sheet', name: 'Function fixtures', cells },
  });
  return result.workbook;
}

test('the canonical catalog is immutable and all 187 advertised examples calculate', async () => {
  const entries = core.listFunctions();
  assert.equal(entries.length, 187);
  assert.deepEqual(JSON.parse(JSON.stringify(entries)), entries);
  for (const fn of entries) {
    for (const value of [fn, fn.arguments, ...fn.arguments, fn.example, fn.example.cells]) assert.ok(Object.isFrozen(value));
    assert.equal(fn.binding, core.CONTRACT);
    assert.ok(fn.signature.startsWith(`${fn.name}(`));
    assert.equal(core.inspectFormulaDraft(`=${fn.name.toLowerCase()}(`).functionName, fn.name);
    const cells = Object.fromEntries(Object.entries(fn.example.cells).map(([address, value]) => [address, typed(value)]));
    cells.P32 = formula(fn.example.formula);
    const workbook = await create(core, cells);
    assert.equal(core.calculate(workbook).P32.value, fn.example.result, fn.name);
  }
});

test('the V1 entrypoints share the Office parser and support native names and period context', async () => {
  const compiled = core.compileFormula('=LAG(recurring, PERIOD_INDEX, 1, 0)', undefined, { recurring: 'A1:C1' });
  assert.ok(compiled.node);
  assert.deepEqual(compiled.dependencies, new Set(['A1', 'B1', 'C1']));
  const workbook = await create(core, { A1: typed(100), B1: typed(125), C1: typed(160), C2: formula('=LAG(recurring, PERIOD_INDEX, 1, 0)') });
  const output = core.calculate(workbook, undefined, { namedRanges: { recurring: 'A1:C1' } });
  assert.deepEqual(output.C2, { value: 125 });
  assert.equal(core.calculate(workbook).C2.error, 'NAME');
  const periodWorkbook = await create(core, {
    A1: typed(100), B1: typed(125), C1: typed(160),
    A2: typed(10), B2: typed(0), C2: typed(8),
    D3: formula('=IFERROR(recurring / active, 0)'),
  });
  assert.equal(core.calculate(periodWorkbook, undefined, {
    namedRanges: { recurring: 'A1:C1', active: 'A2:C2' }, currentColumn: 2,
  }).D3.value, 20);
  assert.equal(core.calculate(periodWorkbook, undefined, {
    namedRanges: { recurring: 'A1:C1', active: 'A2:C2' }, currentColumn: 1,
  }).D3.value, 0);
  assert.equal(core.calculate(await create(core, { A1: typed(2), B1: typed(0), C1: formula('=IFERROR(A1/B1, 0)') })).C1.value, 0);
});

test('V1 source and accepted snapshot bytes survive the engine upgrade', async () => {
  const predecessor = process.env.SHEETS_PREDECESSOR_CORE
    ? await import(pathToFileURL(process.env.SHEETS_PREDECESSOR_CORE)) : core;
  const cases = [
    ['=sum(A1:A3)', { A1: typed(2), A2: typed(3) }, 5],
    ['=SUM(A1:A2)', { A2: { type: 'text', value: '3' } }, 0],
    ['=SUM(A2:A1)', {}, 'REFERENCE'], ['=SUM(A1:Q2)', {}, 'REFERENCE'],
    ['=SUM(B1:B1)', { B1: formula('=C1') }, 'CYCLE'], ['=SUM(A1:A2)', { A2: formula('=1/0') }, 'DIV_ZERO'],
    ['=SUM(A1:A2)', { A1: typed(1e308), A2: typed(1e308) }, 'NUMBER'],
    ['=SUM(A1:B2)', { A1: typed(1e16), B1: typed(1), A2: typed(-1e16), B2: typed(1) }, 1],
    ['=AVERAGE(A1:A2)', {}, 'DIV_ZERO'],
  ];
  for (const [source, cells, expected] of cases) {
    const input = { ...cells, C1: formula(source) };
    const old = await create(predecessor, input);
    const candidate = await create(core, input);
    assert.equal(candidate.cells.C1.value, source);
    const result = core.calculate(candidate).C1;
    assert.equal(result.error ?? result.value, expected);
    const oldBytes = predecessor.encodeSnapshot(old), candidateBytes = core.encodeSnapshot(candidate);
    assert.equal(candidateBytes, oldBytes);
    assert.equal(core.encodeSnapshot(core.decodeSnapshot(oldBytes)), oldBytes);
    assert.equal(predecessor.encodeSnapshot(predecessor.decodeSnapshot(candidateBytes)), oldBytes);
  }
  const repeated = '=' + Array(9).fill('SUM(A1:A32)').join('+');
  const overBudget = Object.fromEntries(Array.from({ length: 16 }, (_, i) => ['B' + (i + 1), formula(repeated)]));
  await assert.rejects(create(core, overBudget), { code: 'LIMIT', message: 'Calculation operation limit exceeded' });
});
