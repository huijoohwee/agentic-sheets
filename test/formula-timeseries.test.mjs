import test from 'node:test';
import assert from 'node:assert/strict';
import {
  CONTRACT,
  calculate,
  calculateWithReferences,
  executeWorkbook,
  extractFormulaReferences,
  inspectFormulaDraft,
  listFunctions,
} from '../sheets/core.mjs';

const num = value => ({ type: 'number', value });
const txt = value => ({ type: 'text', value });
const fml = value => ({ type: 'formula', value });

let opSeq = 0;
async function buildBook(cells) {
  const { workbook } = await executeWorkbook(null, {
    contract: CONTRACT,
    operationId: `ts_op_${++opSeq}`,
    operation: 'create',
    expectedRevision: 0,
    payload: { workbookId: 'ts_book', sheetId: 'ts_sheet', name: 'Series fixture', cells },
  });
  return workbook;
}

test('listFunctions returns all 8 functions sorted alphabetically with frozen valid examples', async () => {
  const entries = listFunctions();
  assert.deepEqual(
    entries.map(fn => fn.name),
    ['IRR', 'LAG', 'LEAD', 'NPV', 'ROLLING_AVG', 'ROLLING_SUM', 'SUM', 'YTD'],
  );
  assert.deepEqual(JSON.parse(JSON.stringify(entries)), entries);
  assert.ok(Object.isFrozen(entries));
  for (const fn of entries) {
    for (const obj of [fn, fn.arguments, ...fn.arguments, fn.example, fn.example.cells]) {
      assert.ok(Object.isFrozen(obj), `Expected frozen metadata on ${fn.name}`);
    }
    assert.equal(fn.binding, CONTRACT);
    assert.equal(fn.signature, `${fn.name}(${fn.arguments.map(a => a.name).join(', ')})`);
    const inputCells = Object.fromEntries(
      Object.entries(fn.example.cells).map(([addr, v]) => [addr, num(v)]),
    );
    const workbook = await buildBook({ ...inputCells, D1: fml(fn.example.formula) });
    assert.equal(calculate(workbook).D1.value, fn.example.result, `Example mismatch for ${fn.name}`);
  }
});

test('LAG and LEAD shift across 1D ranges, 2D ranges, and scalars with optional fallback', async () => {
  const workbook = await buildBook({
    A1: num(100), B1: num(120), C1: num(150), D1: num(190),
    A2: num(10), B2: num(20), C2: num(30), D2: num(40),
    E1: fml('=LAG(A1:D1, 1, 1)'),
    E2: fml('=LAG(A1:D1, 1, 1, 85)'),
    E3: fml('=LAG(A1:D1, 3, 2)'),
    E4: fml('=LAG(A1:D1, 2.6, 0.9)'),
    E5: fml('=LAG(A1:D2, 6, 3)'),
    E6: fml('=LAG(42, 1, 0, 7)'),
    E7: fml('=LAG(42, 1, 1, 7)'),
    F1: fml('=LEAD(A1:D1, 1, 2)'),
    F2: fml('=LEAD(A1:D1, 4, 1)'),
    F3: fml('=LEAD(A1:D1, 4, 1, 210)'),
    F4: fml('=LEAD(A1:D2, 3, 4)'),
    F5: fml('=LEAD(A1:D1, 3, -2)'),
  });
  const res = calculate(workbook);
  assert.equal(res.E1.value, 0);
  assert.equal(res.E2.value, 85);
  assert.equal(res.E3.value, 100);
  assert.equal(res.E4.value, 120);
  assert.equal(res.E5.value, 150);
  assert.equal(res.E6.value, 42);
  assert.equal(res.E7.value, 7);
  assert.equal(res.F1.value, 150);
  assert.equal(res.F2.value, 0);
  assert.equal(res.F3.value, 210);
  assert.equal(res.F4.value, 30);
  assert.equal(res.F5.value, 100);
});

test('YTD, ROLLING_SUM, and ROLLING_AVG accumulate bounded windows across 1D and 2D ranges', async () => {
  const workbook = await buildBook({
    A1: num(10), B1: num(20), C1: num(30), D1: num(40),
    A2: num(50), C2: num(70),
    E1: fml('=YTD(A1:D1, 0)'),
    E2: fml('=YTD(A1:D1, -3)'),
    E3: fml('=YTD(A1:D1, 1)'),
    E4: fml('=YTD(A1:D1, 3)'),
    E5: fml('=YTD(A1:D1, 99)'),
    E6: fml('=YTD(A1:C2, 6)'),
    F1: fml('=ROLLING_SUM(A1:D1, 1, 3)'),
    F2: fml('=ROLLING_SUM(A1:D1, 2, 3)'),
    F3: fml('=ROLLING_SUM(A1:D1, 4, 3)'),
    F4: fml('=ROLLING_SUM(A1:D1, 4, 0)'),
    F5: fml('=ROLLING_SUM(A1:D1, 0, 3)'),
    G1: fml('=ROLLING_AVG(A1:D1, 1, 3)'),
    G2: fml('=ROLLING_AVG(A1:D1, 2, 3)'),
    G3: fml('=ROLLING_AVG(A1:D1, 4, 3)'),
    G4: fml('=ROLLING_AVG(A1:D1, 0, 3)'),
    G5: fml('=ROLLING_AVG(A1:D1, -2, 3)'),
    G6: fml('=ROLLING_AVG(18, 1, 4)'),
  });
  const res = calculate(workbook);
  assert.equal(res.E1.value, 0);
  assert.equal(res.E2.value, 0);
  assert.equal(res.E3.value, 10);
  assert.equal(res.E4.value, 60);
  assert.equal(res.E5.value, 100);
  assert.equal(res.E6.value, 180);
  assert.equal(res.F1.value, 10);
  assert.equal(res.F2.value, 30);
  assert.equal(res.F3.value, 90);
  assert.equal(res.F4.value, 40);
  assert.equal(res.F5.value, 0);
  assert.equal(res.G1.value, 10);
  assert.equal(res.G2.value, 15);
  assert.equal(res.G3.value, 30);
  assert.equal(res.G4.value, 0);
  assert.equal(res.G5.value, 0);
  assert.equal(res.G6.value, 18);
});

test('NPV discounts periodic cashflows and rejects rate <= -1 with DIV_ZERO', async () => {
  const workbook = await buildBook({
    A1: num(-100), B1: num(60), C1: num(60),
    A2: num(50), B2: num(75),
    D1: fml('=NPV(0.25, A2:B2)'),
    D2: fml('=NPV(0, A1:C1)'),
    D3: fml('=NPV(-0.5, 25)'),
    D4: fml('=NPV(0.1, 110, 121)'),
    D5: fml('=NPV(-1, A2:B2)'),
    D6: fml('=NPV(-1.25, A2:B2)'),
  });
  const res = calculate(workbook);
  assert.equal(res.D1.value, 88);
  assert.equal(res.D2.value, 20);
  assert.equal(res.D3.value, 50);
  assert.ok(Math.abs(res.D4.value - 200) < 1e-9);
  assert.equal(res.D5.error, 'DIV_ZERO');
  assert.equal(res.D5.display, '#DIV/0!');
  assert.equal(res.D6.error, 'DIV_ZERO');
});

test('IRR solves periodic roots deterministically within 1e-7 and rejects non-sign-changing series', async () => {
  const workbook = await buildBook({
    A1: num(-100), B1: num(125),
    A2: num(-1000), B2: num(400), C2: num(400), D2: num(400),
    A3: num(-100), B3: num(50),
    A4: num(-100), B4: num(100),
    A5: num(100), B5: num(50),
    A6: num(-100), B6: num(-50),
    A7: num(0), B7: num(0),
    E1: fml('=IRR(A1:B1)'),
    E2: fml('=IRR(A2:D2)'),
    E3: fml('=IRR(A3:B3)'),
    E4: fml('=IRR(A4:B4)'),
    E5: fml('=IRR(-100, 300)'),
    E6: fml('=NPV(IRR(A2:D2), A2:D2)'),
    F1: fml('=IRR(A5:B5)'),
    F2: fml('=IRR(A6:B6)'),
    F3: fml('=IRR(A7:B7)'),
    F4: fml('=IRR(100)'),
    F5: fml('=IRR(-10000, 1)'),
  });
  const res = calculate(workbook);
  assert.equal(res.E1.value, 0.25);
  assert.ok(Math.abs(res.E2.value - 0.097010257) < 1e-6);
  assert.ok(Math.abs(res.E3.value - (-0.5)) < 1e-7);
  assert.equal(res.E4.value, 0);
  assert.ok(Math.abs(res.E5.value - 2) < 1e-7);
  assert.ok(Math.abs(res.E6.value) < 1e-5);
  for (const addr of ['F1', 'F2', 'F3', 'F4', 'F5']) {
    assert.equal(res[addr].error, 'NUMBER', `Expected NUMBER error at ${addr}`);
    assert.equal(res[addr].display, '#NUM!');
  }
});

test('arity, type errors, cycles, reference extraction, and draft inspection work across all functions', async () => {
  const workbook = await buildBook({
    A1: num(10), B1: txt('invalid'), C1: num(30),
    A2: fml('=B2'), B2: fml('=A2'),
    D1: fml('=LAG(A1:C1, 2, 1)'),
    D2: fml('=YTD(A2:B2, 2)'),
    D3: fml('=LAG(A1:C1, A1:B1, 1)'),
    D4: fml('=LAG(A1:C1, 2)'),
    D5: fml('=ROLLING_AVG(A1:C1, 2)'),
    D6: fml('=NPV(0.1)'),
    D7: fml('=IRR()'),
    D8: fml('=YTD(C1:A1, 1)'),
  });
  const { results, links } = calculateWithReferences(workbook);
  assert.equal(results.D1.error, 'VALUE');
  assert.equal(results.D2.error, 'CYCLE');
  assert.equal(results.D3.error, 'VALUE');
  assert.equal(results.D4.error, 'PARSE');
  assert.equal(results.D5.error, 'PARSE');
  assert.equal(results.D6.error, 'PARSE');
  assert.equal(results.D7.error, 'PARSE');
  assert.equal(results.D8.error, 'REFERENCE');
  assert.deepEqual(
    links.filter(e => e.source === 'D1').map(e => e.target),
    ['A1', 'B1', 'C1'],
  );

  const source = '=LAG($A$1:D$1, B2, 1, YTD(A3:C3, 2))';
  const refs = extractFormulaReferences(source);
  assert.deepEqual(
    refs.map(r => [r.kind, r.text, r.addresses]),
    [
      ['range', '$A$1:D$1', ['A1', 'B1', 'C1', 'D1']],
      ['cell', 'B2', ['B2']],
      ['range', 'A3:C3', ['A3', 'B3', 'C3']],
    ],
  );
  for (const ref of refs) assert.equal(source.slice(ref.start, ref.end), ref.text);

  assert.equal(inspectFormulaDraft('=lag(A1:D1, ').functionName, 'LAG');
  assert.equal(inspectFormulaDraft('=lead(A1:D1, 1, ').functionName, 'LEAD');
  assert.equal(inspectFormulaDraft('=ytd(A1:D1, ').functionName, 'YTD');
  assert.equal(inspectFormulaDraft('=rolling_sum(A1:D1, 2, ').functionName, 'ROLLING_SUM');
  assert.equal(inspectFormulaDraft('=rolling_avg(A1:D1, 2, ').functionName, 'ROLLING_AVG');
  assert.equal(inspectFormulaDraft('=npv(0.1, ').functionName, 'NPV');
  assert.equal(inspectFormulaDraft('=irr(A1:').functionName, 'IRR');
  assert.deepEqual(inspectFormulaDraft('=rolling_'), { references: [], functionName: null });

  const nestedDraft = '=LAG(A1:C1, YTD(B1:D1, 2), 1)';
  assert.equal(inspectFormulaDraft(nestedDraft, nestedDraft.indexOf('B1')).functionName, 'YTD');
  assert.equal(inspectFormulaDraft(nestedDraft, nestedDraft.lastIndexOf('1')).functionName, 'LAG');
  assert.equal(inspectFormulaDraft(nestedDraft).functionName, null);
});
