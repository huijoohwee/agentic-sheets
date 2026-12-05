import test from 'node:test';
import assert from 'node:assert/strict';
import {
  MAX_CHUNK_BYTES,
  MAX_FILE_LINES,
  checkLineBudget,
  countLines,
  evaluateSheetsBudgets,
} from '../scripts/check-line-budget.mjs';

test('tracked Sheets source and artifact files satisfy <=600L and <500,000 B budgets', () => {
  const result = checkLineBudget();
  assert.ok(result.checkedFiles > 0);
  assert.equal(countLines(Buffer.from('')), 0);
  assert.equal(countLines(Buffer.from('alpha\nbeta\n')), 2);
});

test('Sheets budget evaluator fails closed on >600L authored files and >=500,000 B chunks', () => {
  const atLineCap = Buffer.from('x\n'.repeat(MAX_FILE_LINES));
  const overLineCap = Buffer.from('x\n'.repeat(MAX_FILE_LINES + 1));
  const overChunkCap = Buffer.alloc(MAX_CHUNK_BYTES, 0x61);

  assert.deepEqual(evaluateSheetsBudgets([
    { path: 'sheets/core.mjs', bytes: atLineCap },
    { path: 'sheets/dist/browser-data-view.js', bytes: overLineCap },
  ]), []);
  assert.match(
    evaluateSheetsBudgets([{ path: 'sheets/core.mjs', bytes: overLineCap }])[0],
    /601L > 600L budget/
  );
  assert.match(
    evaluateSheetsBudgets([{ path: 'sheets/dist/browser-data-view.js', bytes: overChunkCap }])[0],
    /500000 B >= 500000 B budget/
  );
});
