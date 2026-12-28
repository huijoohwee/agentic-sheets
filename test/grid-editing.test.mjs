import test from 'node:test';
import assert from 'node:assert/strict';
import { deflateRawSync } from 'node:zlib';
import { applyOfficeCommand, chartSeries, createOfficeWorkbook, evaluateSheetView, undoOffice } from '../sheets/workbook-model.mjs';
import { evaluateOfficeWorkbook, shiftFormulaTokens } from '../sheets/formula-engine.mjs';
import { offsetFormulaReferences, shiftRangeText } from '../sheets/formula-parser.mjs';
import { copyRange, fillChanges, jumpAddress, pasteChanges, readClipboard } from '../sheets/grid-editing.mjs';
import { createStoreZip, exportWorkbookXlsx, importSheetCsv, importWorkbookXlsx, openArchive, readStoreZipEntries } from '../sheets/exchange.mjs';

const values = (book, id) => Object.fromEntries(Object.entries(evaluateOfficeWorkbook(book).sheets[id]).map(([address, cell]) => [address, cell.error ?? cell.value]));
const plan = () => createOfficeWorkbook({
  sheets: [
    { sheetId: 'main', name: 'Main', cells: { A1: "=SUM('Q1 Data'!B2:B4)", A2: '=SUM(B2:B4)', B2: 1, B3: 2, B4: 3, C1: '=Total', D1: '=$B$4*2' }, sparklines: { D1: { kind: 'line', range: 'B2:B4' } },
      validations: { 'B2:B4': { kind: 'required' } }, conditionalRules: [{ id: 'big', kind: 'greaterThan', range: 'B2:B4', value: 1 }], charts: [{ id: 'c', kind: 'column', tone: 'blue', title: '', range: 'B2:B4', series: 0 }],
      columnWidths: { 1: 200 }, filter: { range: 'A1:B4', predicates: { B: { op: 'gt', value: 0 } } }, merges: [{ start: 'E3', end: 'F4' }] },
    { sheetId: 'data', name: 'Q1 Data', cells: { B2: 10, B3: 20, B4: 30 } },
  ],
  namedRanges: { Total: { sheetId: 'main', range: 'B4' } },
  comments: [{ id: 'note', targetId: 'main!B4', text: 'Check' }], tables: { t: { id: 't', sheetId: 'main', range: 'A1:B4', columns: [], rows: [] } },
  documents: { memo: { id: 'memo', markdown: "Total {{Main!B4}}, data {{Q1 Data!B2}}, here {{B4}}" } },
});

test('inserting and deleting rows keeps every reference on the same data', () => {
  const book = plan();
  const other = applyOfficeCommand(book, { type: 'insertRows', sheetId: 'data', index: 0 });
  assert.equal(other.sheets.main.cells.A1.value, "=SUM('Q1 Data'!B3:B5)");
  assert.equal(values(other, 'main').A1, 60);
  assert.equal(other.documents.memo.markdown, 'Total {{Main!B4}}, data {{Q1 Data!B3}}, here {{B4}}');

  const inserted = applyOfficeCommand(book, { type: 'insertRows', sheetId: 'main', index: 1, count: 2 }), main = inserted.sheets.main;
  assert.deepEqual([main.cells.A4.value, main.cells.D1.value, inserted.namedRanges.Total.range, main.sparklines.D1.range, Object.keys(main.validations)[0], main.conditionalRules[0].range, main.charts[0].range, main.filter.range],
    ['=SUM(B4:B6)', '=$B$6*2', 'B6', 'B4:B6', 'B4:B6', 'B4:B6', 'B4:B6', 'A1:B6']);
  assert.deepEqual([inserted.comments[0].targetId, inserted.tables.t.range, main.merges], ['main!B6', 'A1:B6', [{ start: 'E5', end: 'F6' }]]);
  assert.deepEqual([values(inserted, 'main').A4, values(inserted, 'main').C1], [6, 3]);

  const deleted = applyOfficeCommand(book, { type: 'deleteRows', sheetId: 'main', index: 3 });
  assert.equal(deleted.sheets.main.cells.A2.value, '=SUM(B2:B3)');
  assert.deepEqual([values(deleted, 'main').A2, values(deleted, 'main').C1, deleted.sheets.main.cells.D1.value], [3, 'NAME', '=#REF!*2']);
  assert.deepEqual(deleted.comments, []);
  assert.deepEqual(values(undoOffice(deleted), 'main'), values(book, 'main'));

  const column = applyOfficeCommand(book, { type: 'insertColumns', sheetId: 'main', index: 1 }).sheets.main;
  assert.deepEqual([column.columnWidths, column.filter.predicates, column.cells.A2.value], [{ 2: 200 }, { 2: { op: 'gt', value: 0 } }, '=SUM(C2:C4)']);
  const full = applyOfficeCommand(book, { type: 'setCells', sheetId: 'main', cells: { A512: 1 } });
  assert.throws(() => applyOfficeCommand(full, { type: 'insertRows', sheetId: 'main', index: 0 }), { code: 'LIMIT' });
});

test('range shifting covers both ends, reversed corners and whole-range deletion', () => {
  for (const [index, delta, expected] of [[0, 1, 'B3:B5'], [2, 1, 'B2:B5'], [4, 1, 'B2:B4'], [1, -1, 'B2:B3'], [3, -1, 'B2:B3'], [0, -2, 'B1:B2'], [1, -3, null], [0, -9, null]]) {
    assert.equal(shiftRangeText('B2:B4', 'row', index, delta), expected, `${index} ${delta}`);
  }
  assert.equal(shiftFormulaTokens('=SUM(B4:B2)+LOG(10)', { sheetName: 'Main', currentSheet: 'Main', axis: 'row', index: 3, delta: -1 }), '=SUM(B3:B2)+LOG(10)');
  assert.equal(shiftFormulaTokens('="B4"&Data!B4', { sheetName: 'Main', currentSheet: 'Main', axis: 'row', index: 0, delta: 1 }), '="B4"&Data!B4');
});

test('copied formulas follow relative references and keep absolute ones', () => {
  assert.equal(offsetFormulaReferences('=A1+$A1+A$1+$A$1+SUM(Data!A1:B2)', 2, 1), '=B3+$A3+B$1+$A$1+SUM(Data!B3:C4)');
  assert.equal(offsetFormulaReferences('=A1', -1, 0), '=#REF!');
  const sheet = { sheetId: 's', cells: { A1: { type: 'number', value: 2 }, B1: { type: 'formula', value: '=A1*2' }, A2: { type: 'text', value: 'a\t"b"\nc' } }, styles: { B1: { bold: true } }, display: address => ({ A1: '2', B1: '4', A2: 'a\t"b"\nc' })[address] ?? '' };
  const copied = copyRange(sheet, 'B2:A1');
  assert.equal(copied.text, '2\t4\n"a\t""b""\nc"\t');
  const paste = pasteChanges(readClipboard(copied), 'C3');
  assert.equal(paste.range, 'C3:D4');
  assert.deepEqual(paste.changes[1], { address: 'D3', style: { bold: true }, cell: { type: 'formula', value: '=C3*2' } });
  assert.deepEqual(readClipboard({ text: copied.text }).rows.map(row => row.map(item => item.cell?.value ?? null)), [[2, 4], ['a\t"b"\nc', null]]);
  const single = pasteChanges(readClipboard(copyRange(sheet, 'B1')), 'B2:B4');
  assert.deepEqual(single.changes.map(change => change.cell.value), ['=A2*2', '=A3*2', '=A4*2']);
  assert.equal(pasteChanges(readClipboard(copied), 'A1:C3').range, 'A1:B2');
  assert.throws(() => pasteChanges(readClipboard(copied), 'A512'), { code: 'LIMIT' });
  assert.equal(readClipboard({}), null);
  assert.equal(readClipboard({ data: '{"contract":"other"}', text: '5' }).rows[0][0].cell.value, 5);
});

test('fill copies, continues a number series, and jumps stop at block edges', () => {
  const cells = { A1: { type: 'number', value: 10 }, A2: { type: 'number', value: 12.5 }, B1: { type: 'formula', value: '=A1+$A$1' }, C1: { type: 'text', value: 'x' } };
  assert.deepEqual(fillChanges({ cells }, 'B1:B3').map(({ address, cell }) => [address, cell.value]), [['B2', '=A2+$A$1'], ['B3', '=A3+$A$1']]);
  assert.deepEqual(fillChanges({ cells }, 'A1:A4', 'down', true).map(({ address, cell }) => [address, cell.value]), [['A3', 15], ['A4', 17.5]]);
  assert.deepEqual(fillChanges({ cells }, 'B1:D1', 'right').map(({ cell }) => cell.value), ['=B1+$A$1', '=C1+$A$1']);
  assert.throws(() => fillChanges({ cells }, 'A1'), { code: 'INVALID' });
  const bounds = { rows: 20, columns: 8 };
  assert.equal(jumpAddress(cells, 'A1', [1, 0], bounds), 'A2');
  assert.equal(jumpAddress(cells, 'A2', [1, 0], bounds), 'A20');
  assert.equal(jumpAddress(cells, 'H1', [0, -1], bounds), 'C1');
});

test('moving cells carries formulas, names and bindings, in one undo step', () => {
  const book = plan(), moved = applyOfficeCommand(book, { type: 'moveRange', sheetId: 'main', range: 'B2:B4', to: 'F6' }), main = moved.sheets.main;
  assert.deepEqual([main.cells.A2.value, main.cells.D1.value, main.cells.B2, main.cells.F8.value, moved.namedRanges.Total.range, moved.comments[0].targetId, main.charts[0].range],
    ['=SUM(F6:F8)', '=$F$8*2', undefined, 3, 'F8', 'main!F8', 'F6:F8']);
  assert.deepEqual([values(moved, 'main').A1, values(moved, 'main').A2, values(moved, 'main').C1], [60, 6, 3]);
  assert.match(moved.documents.memo.markdown, /\{\{Main!F8\}\}/);
  assert.deepEqual(values(undoOffice(moved), 'main'), values(book, 'main'));
  const overlap = applyOfficeCommand(book, { type: 'moveRange', sheetId: 'main', range: 'B2:B4', to: 'B3' });
  assert.deepEqual(['B2', 'B3', 'B4', 'B5'].map(address => overlap.sheets.main.cells[address]?.value), [undefined, 1, 2, 3]);
  assert.match(applyOfficeCommand(book, { type: 'renameSheet', sheetId: 'main', name: 'Plan' }).documents.memo.markdown, /\{\{Plan!B4\}\}/);
});

test('charts read labels, headings and formatted values from cells', () => {
  let book = createOfficeWorkbook({ cells: { A1: 'Region', B1: 'Q1', C1: 'Q2', A2: 'East', B2: 5, C2: '=B2*2', A3: 'East', B3: 7, C3: 1, A4: 'West', B4: 'n/a', C4: 4 }, sheetId: 's' });
  book = applyOfficeCommand(book, { type: 'setNumberFormat', range: 'B2:B4', numfmt: 'currency' });
  book = applyOfficeCommand(book, { type: 'upsertChart', chart: { id: 'one', range: 'C4:A1', kind: 'line' } });
  const [chart] = book.sheets.s.charts;
  assert.deepEqual(chart, { id: 'one', kind: 'line', tone: 'blue', title: '', range: 'A1:C4', series: 0 });
  assert.deepEqual(chartSeries(book, 's', chart), { names: ['Q1', 'Q2'], points: [{ label: 'East', tickLabel: 'East', value: 5, detail: '$5' }, { label: 'East (2)', tickLabel: 'East', value: 7, detail: '$7' }] });
  assert.deepEqual(chartSeries(book, 's', { ...chart, series: 1 }).points.map(point => point.value), [10, 1, 4]);
  assert.throws(() => applyOfficeCommand(book, { type: 'upsertChart', chart: { range: 'A2:A4' } }), /number to chart/);
  assert.throws(() => applyOfficeCommand(book, { type: 'upsertChart', chart: { range: 'B2:B3', kind: 'pie' } }), /chart type/);
  assert.deepEqual(applyOfficeCommand(book, { type: 'deleteChart', chartId: 'one' }).sheets.s.charts, []);
});

test('workbooks saved by other apps open, including compressed parts and shared formulas', async () => {
  const source = createOfficeWorkbook({ sheetId: 's', sheetName: 'Data', cells: { A1: 1, A2: 2, B1: '=A1*3' } });
  const wide = applyOfficeCommand(source, { type: 'setColumnWidth', range: 'A1:B1', width: 180 }), plain = exportWorkbookXlsx(wide);
  const parts = Object.fromEntries([...readStoreZipEntries(plain)].map(([name, bytes]) => [name, new TextDecoder().decode(bytes)]));
  const sheet = 'xl/worksheets/sheet1.xml';
  parts[sheet] = parts[sheet].replace('<f>A1*3</f>', '<f t="shared" ref="B1:B2" si="0">A1*3</f>').replace('</sheetData>', '<row r="600"><c r="A600"><v>9</v></c></row></sheetData>').replace('</c></row><row r="600">', '</c><c r="B2"><f t="shared" si="0"/><v>6</v></c></row><row r="600">');
  const packed = compress(parts); let skipped = 0;
  assert.throws(() => importWorkbookXlsx(packed), { code: 'UNSUPPORTED' });
  const book = importWorkbookXlsx(await openArchive(packed), { onSkipped: count => { skipped = count; } }), [data] = Object.values(book.sheets);
  assert.deepEqual([data.cells.B1.value, data.cells.B2.value, skipped], ['=A1*3', '=A2*3', 1]);
  assert.deepEqual(data.columnWidths, { 0: 180, 1: 180 });
  assert.deepEqual([...readStoreZipEntries(await openArchive(plain)).keys()].sort(), [...readStoreZipEntries(plain).keys()].sort());
  const damaged = packed.slice(); damaged.fill(0, 60, 90);
  await assert.rejects(openArchive(damaged));
  importSheetCsv(Array.from({ length: 514 }, () => '1').join('\n'), { onSkipped: count => { skipped = count; } });
  assert.equal(skipped, 2);
});

test('a style travels with a pasted cell and a filter hides rows from the grid', () => {
  let book = createOfficeWorkbook({ sheetId: 's', cells: { A1: 'n', A2: 1, A3: 5 } });
  book = applyOfficeCommand(book, { type: 'setCells', changes: [{ address: 'B1', cell: 2, style: { bold: true } }, { address: 'B2', cell: 3 }] });
  assert.deepEqual(book.sheets.s.styles, { B1: { bold: true } });
  book = applyOfficeCommand(book, { type: 'setCells', changes: [{ address: 'B1', cell: 2, style: null }] });
  assert.deepEqual(book.sheets.s.styles, {});
  book = applyOfficeCommand(book, { type: 'setFilter', range: 'A1:A3', predicates: { A: { op: 'gt', value: 2 } } });
  assert.deepEqual(evaluateSheetView(book).hiddenRows, [1]);
  assert.throws(() => applyOfficeCommand(book, { type: 'setColumnWidth', range: 'A1', width: 5 }), { code: 'INVALID' });
});

/** Repack an archive with compressed parts, as other spreadsheet apps write it. */
function compress(parts) {
  const names = Object.keys(parts), stored = createStoreZip(Object.fromEntries(names.map(name => [name, deflateRawSync(parts[name])]))), view = new DataView(stored.buffer);
  let entry = view.getUint32(stored.length - 6, true);
  for (const name of names) {
    const size = new TextEncoder().encode(parts[name]).length, local = view.getUint32(entry + 42, true);
    view.setUint16(entry + 10, 8, true); view.setUint32(entry + 24, size, true); view.setUint16(local + 8, 8, true); view.setUint32(local + 22, size, true);
    entry += 46 + view.getUint16(entry + 28, true);
  }
  return stored;
}
