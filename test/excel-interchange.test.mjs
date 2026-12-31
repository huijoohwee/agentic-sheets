import assert from 'node:assert/strict';
import { test } from 'node:test';
import { createStoreZip, exportSheetCsv, exportWorkbookXlsx, importSheetCsv, importWorkbookXlsx, readStoreZipEntries } from '../sheets/exchange.mjs';
import { createOfficeWorkbook, evaluateSheetView, formatCellValue } from '../sheets/workbook-model.mjs';

const parts = bytes => Object.fromEntries([...readStoreZipEntries(bytes)].map(([name, data]) => [name, new TextDecoder().decode(data)]));
const RELS = 'xl/_rels/workbook.xml.rels', WORKBOOK = 'xl/workbook.xml';
const book = (styles = {}) => createOfficeWorkbook({
  name: 'Plan', namedRanges: { HL_1_runway: { sheetId: 'out', range: 'B2' }, Series: { sheetId: 'out', range: 'B2:C2' } },
  sheets: [
    { sheetId: 'in', name: 'Inputs', cells: { A1: { type: 'text', value: 'Price' }, B1: { type: 'number', value: 24 } }, styles },
    { sheetId: 'out', name: 'Key outputs', cells: { A2: { type: 'text', value: 'Runway' }, B2: { type: 'number', value: 5.4 }, C2: { type: 'number', value: 6 } }, styles: {} },
  ],
});

test('sheets open when the file gives their paths from the package root', () => {
  const files = parts(exportWorkbookXlsx(book()));
  assert.match(files[RELS], /Target="worksheets\/sheet1\.xml"/u);
  files[RELS] = files[RELS].replaceAll('Target="worksheets/', 'Target="/xl/worksheets/');
  const reopened = importWorkbookXlsx(createStoreZip(files)), [inputs, outputs] = reopened.sheetOrder.map(id => reopened.sheets[id]);
  assert.deepEqual([inputs.cells.B1.value, outputs.cells.B2.value], [24, 5.4]);
});

test('a listed sheet that is missing from the file is an error, never an empty sheet', () => {
  const files = parts(exportWorkbookXlsx(book()));
  files[RELS] = files[RELS].replace('worksheets/sheet2.xml', 'worksheets/elsewhere.xml');
  assert.throws(() => importWorkbookXlsx(createStoreZip(files)), { code: 'INVALID', message: /"Key outputs" could not be read/u });
});

test('named cells keep one fixed target', () => {
  const files = parts(exportWorkbookXlsx(book()));
  assert.match(files[WORKBOOK], /<definedName name="HL_1_runway">&apos;Key outputs&apos;!\$B\$2<\/definedName>/u);
  assert.match(files[WORKBOOK], /<definedName name="Series">&apos;Key outputs&apos;!\$B\$2:\$C\$2<\/definedName>/u);
  const reopened = importWorkbookXlsx(createStoreZip(files));
  assert.deepEqual([reopened.namedRanges.HL_1_runway.range, reopened.namedRanges.Series.range], ['B2', 'B2:C2']);
});

test('a named currency survives opening, display and saving again', () => {
  for (const [code, shown] of [['[$MYR] #,##0.00', 'MYR 1,234.50'], ['[$€-407]#,##0.00', '€1,234.50'], ['[$JPY] #,##0', 'JPY 1,235']]) {
    assert.equal(formatCellValue(1234.5, code), shown);
    assert.equal(formatCellValue(-1234.5, code), '-' + shown);
    const reopened = importWorkbookXlsx(exportWorkbookXlsx(book({ B1: { numfmt: code } }))), id = reopened.sheetOrder[0];
    assert.equal(reopened.sheets[id].styles.B1.numfmt, code);
    assert.match(evaluateSheetView(reopened, id).cells.B1.display, /^(?:MYR |€|JPY )24/u);
    assert.ok(parts(exportWorkbookXlsx(reopened))['xl/styles.xml'].includes(`formatCode="${code}"`));
  }
  // A dollar format, with or without Excel's US marker, is still the plain currency style.
  for (const code of ['$#,##0.00', '[$$-409]#,##0.00']) {
    const reopened = importWorkbookXlsx(exportWorkbookXlsx(book({ B1: { numfmt: code } })));
    assert.equal(reopened.sheets[reopened.sheetOrder[0]].styles.B1.numfmt, 'currency');
  }
});

test('font colours are written, read and kept, and other files are unchanged', () => {
  const plain = parts(exportWorkbookXlsx(book()))['xl/styles.xml'];
  assert.match(plain, /<fonts count="4">/u);
  assert.doesNotMatch(plain, /<color/u);

  const coloured = exportWorkbookXlsx(book({ A1: { bold: true, color: '008000' }, B1: { numfmt: 'percent', color: '0000ff' } })), styles = parts(coloured)['xl/styles.xml'];
  assert.match(styles, /<fonts count="6">/u);
  assert.match(styles, /<font><b\/><sz val="11"\/><color rgb="FF008000"\/><name val="Aptos"\/><\/font>/u);
  const reopened = importWorkbookXlsx(coloured), sheet = reopened.sheets[reopened.sheetOrder[0]];
  assert.deepEqual([sheet.styles.A1, sheet.styles.B1], [{ bold: true, color: '008000' }, { color: '0000FF', numfmt: 'percent' }]);
  assert.deepEqual(exportWorkbookXlsx(reopened), exportWorkbookXlsx(importWorkbookXlsx(exportWorkbookXlsx(reopened))));

  // Only a plain six-digit colour is written, so a style can never add markup to the file.
  assert.doesNotMatch(parts(exportWorkbookXlsx(book({ A1: { color: '"/><x' } })))['xl/styles.xml'], /<color|<x\b/u);
});

test('opening a CSV file never changes an ID, a postcode or a name', () => {
  const kept = ['00123', '018956', '+6591234567', '0123456789', '1234567890123456789', '1E5', '1,200', '12%', '2026-03-01', '+Kafe Kopi', '-Dash', '@home', "'Ohana", '=1+1', '1.', '-'], quote = text => `"${text}"`;
  const read = text => importSheetCsv(text).sheets.sheet_1.cells;
  assert.deepEqual(Object.values(read(kept.map(quote).join('\n'))), kept.map(value => ({ type: 'text', value })));
  assert.deepEqual(Object.values(read('5\n-5.50\n0\n0.05\n.5\n-0.000123456789012345\nTRUE')), [5, -5.5, 0, 0.05, 0.5, -0.000123456789012345, true].map(value => ({ type: typeof value, value })));
  const book = importSheetCsv(kept.map(quote).join('\n'));
  assert.deepEqual(read(exportSheetCsv(book)), book.sheets.sheet_1.cells);
  const again = importWorkbookXlsx(exportWorkbookXlsx(book));
  assert.deepEqual(again.sheets[again.sheetOrder[0]].cells, book.sheets.sheet_1.cells, 'and an Excel file keeps them too');
});
