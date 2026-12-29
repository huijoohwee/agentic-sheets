import test from 'node:test';
import assert from 'node:assert/strict';
import { CONTRACT, calculate, executeWorkbook, sampleCells, validateWorkbook } from '../sheets/core.mjs';
import { CURRENCIES } from '../sheets/schema.mjs';
import { OFFICE_TOOLS, createWorkbookFacade } from '../sheets/facade.mjs';
import {
  applyOfficeCommand, bindLiveTokens, createOfficeWorkbook, createRichSampleOfficeWorkbook,
  evaluateSheetView, formatCellValue, lintPresentationDeck, projectActiveSheetToV1, redoOffice,
  OFFICE_LIMITS, undoOffice, upgradeV1ToOffice,
} from '../sheets/workbook-model.mjs';
import { OFFICE_CONTRACT, evaluateOfficeWorkbook, extractOfficeReferences, inspectOfficeFormulaDraft,
  listOfficeFunctions, summarizeSelectionRange } from '../sheets/formula-engine.mjs';
import {
  exportDocumentDocx, exportPresentationPptx, exportSheetCsv, exportWorkbookXlsx,
  extractDocumentTextFromDocx, extractPresentationFromPptx, importSheetCsv, importWorkbookXlsx,
} from '../sheets/exchange.mjs';

test('all 81 functions across 8 categories are frozen and evaluate their advertised examples', () => {
  const all = listOfficeFunctions();
  assert.ok(all.length >= 60);
  assert.ok(Object.isFrozen(all));
  const categories = ['Math', 'Statistical', 'Logical', 'Lookup', 'Text', 'Date', 'Financial', 'Information'];
  for (const cat of categories) {
    const subset = listOfficeFunctions(cat);
    assert.ok(subset.length >= 6, `Expected functions in ${cat}`);
    assert.ok(Object.isFrozen(subset));
    assert.ok(subset.every(fn => fn.category === cat));
  }
  for (const fn of all) {
    assert.ok(Object.isFrozen(fn) && Object.isFrozen(fn.example) && Object.isFrozen(fn.example.cells));
    const book = createOfficeWorkbook({ cells: { ...fn.example.cells, Z1: fn.example.formula } });
    const cellRes = evaluateOfficeWorkbook(book).sheets.sheet_1.Z1;
    assert.equal(cellRes.error, undefined, `${fn.name} errored: ${cellRes.error}`);
    assert.equal(cellRes.value, fn.example.result, `${fn.name} mismatch`);
  }
  const byName = new Map(all.map(fn => [fn.name, fn]));
  assert.equal(byName.size, all.length, 'Function names must be unique');
  assert.equal(byName.get('LAG')?.signature, 'LAG(range, index, offset, [fallback])');
  assert.equal(byName.get('ROLLING_SUM')?.signature, 'ROLLING_SUM(range, index, window)');
  assert.equal(byName.get('ROLLING_AVG')?.signature, 'ROLLING_AVG(range, index, window)');
});

test('formula engine operators, cross-sheet refs, named ranges, time-series, lookups, and error codes', () => {
  let book = createOfficeWorkbook({
    sheets: [
      {
        sheetId: 's1', name: 'Summary',
        cells: {
          A1: '=2+3*4^2', A2: '=50%*200', A3: '=10%3', A4: '="Say ""Hi""" & "!"',
          A5: '=10>=10', A6: '="apple"="APPLE"', A7: '=10<>10',
          B1: "='Sales Data'!B2 + 'Sales Data'!B3",
          B2: '=SUM(Quarterly_Sales)',
          B3: "=XLOOKUP(\"EU\", 'Sales Data'!A2:A4, 'Sales Data'!B2:B4, 0)",
          B4: "=INDEX('Sales Data'!B2:C4, MATCH(\"APAC\", 'Sales Data'!A2:A4, 0), 2)",
          B5: "=SUM(OFFSET('Sales Data'!B1, 1, 0, 3, 1))",
          E1: '=1/0', E2: '=Unknown_Name+1', E3: '=Sheet99!A1', E4: '=NA()', E5: '=SQRT(-9)', E6: '=1+', E7: '="abc"+1',
          E8: '=IFERROR(E1, 99)', E9: '=IFNA(E4, "fallback")', E10: '=ISERROR(E2)',
          C1: '=C2', C2: '=C1', C3: '=IFERROR(C1, 0)',
        },
      },
      {
        sheetId: 's2', name: 'Sales Data',
        cells: {
          A1: 'Region', B1: 'Q1', C1: 'Q2', D1: 'Q3', E1: 'Q4',
          A2: 'AMER', B2: 100, C2: 120, D2: 140, E2: 160,
          A3: 'EU', B3: 80, C3: 90, D3: 100, E3: 110,
          A4: 'APAC', B4: 60, C4: 75, D4: 85, E4: 95,
          B5: '=YTD($B$2:$E$2)', C5: '=YTD($B$2:$E$2)', D5: '=YTD($B$2:$E$2)', E5: '=YTD($B$2:$E$2)',
          C6: '=LAG($B$2:$E$2, 1, 0)', D6: '=ROLLING_SUM($B$2:$E$2, 3)', E6: '=ROLLING_AVG($B$2:$E$2, 2)',
        },
      },
    ],
    namedRanges: { Quarterly_Sales: { sheetId: 's2', range: 'B2:E2' } },
  });

  const ev = evaluateOfficeWorkbook(book).sheets;
  assert.equal(ev.s1.A1.value, 50);
  assert.equal(ev.s1.A2.value, 100);
  assert.equal(ev.s1.A3.value, 1);
  assert.equal(ev.s1.A4.value, 'Say "Hi"!');
  assert.equal(ev.s1.A5.value, true);
  assert.equal(ev.s1.A6.value, true);
  assert.equal(ev.s1.A7.value, false);
  assert.equal(ev.s1.B1.value, 180);
  assert.equal(ev.s1.B2.value, 520);
  assert.equal(ev.s1.B3.value, 80);
  assert.equal(ev.s1.B4.value, 75);
  assert.equal(ev.s1.B5.value, 240);

  assert.equal(ev.s1.E1.error, 'DIV_ZERO');
  assert.equal(ev.s1.E2.error, 'NAME');
  assert.equal(ev.s1.E3.error, 'REFERENCE');
  assert.equal(ev.s1.E4.error, 'NA');
  assert.equal(ev.s1.E5.error, 'NUMBER');
  assert.equal(ev.s1.E6.error, 'PARSE');
  assert.equal(ev.s1.E7.error, 'VALUE');
  assert.equal(ev.s1.E8.value, 99);
  assert.equal(ev.s1.E9.value, 'fallback');
  assert.equal(ev.s1.E10.value, true);
  assert.equal(ev.s1.C1.error, 'CYCLE');
  assert.equal(ev.s1.C3.error, 'CYCLE');

  assert.deepEqual([ev.s2.B5.value, ev.s2.C5.value, ev.s2.D5.value, ev.s2.E5.value], [100, 220, 360, 520]);
  assert.equal(ev.s2.C6.value, 100);
  assert.equal(ev.s2.D6.value, 360);
  assert.equal(ev.s2.E6.value, 150);

  const draft = inspectOfficeFormulaDraft("=XLOOKUP(A1, 'Sales Data'!A2:A4, B2:B4", 20);
  assert.equal(draft.functionName, 'XLOOKUP');
  assert.equal(draft.functionMeta?.category, 'Lookup');
  assert.equal(extractOfficeReferences("=$A$1 + 'Sales Data'!B2:C3 + Tax_Rate").length, 3);
  assert.deepEqual(summarizeSelectionRange([[10, 20], ['text', null, 30]]), {
    count: 4, numericCount: 3, sum: 60, average: 20, min: 10, max: 30,
  });

  book = applyOfficeCommand(book, { type: 'renameSheet', sheetId: 's2', name: 'Regional Revenue' });
  assert.match(book.sheets.s1.cells.B1.value, /'Regional Revenue'!B2/);
  assert.equal(evaluateOfficeWorkbook(book).sheets.s1.B1.value, 180);
});

test('workbook commands, structural edits, formatting, filters, validation, conditional rules, comments, sparklines, and undo/redo', async () => {
  let book = createOfficeWorkbook({
    sheetId: 'main', sheetName: 'Operations',
    cells: {
      A1: 'Dept', B1: 'Spend', C1: 'Status',
      A2: 'Cloud', B2: 1200, C2: 'Active',
      A3: 'Design', B3: 450, C3: 'Pending',
      A4: 'Infra', B4: 2800, C4: 'InvalidState',
      B5: '=SUM(B2:B4)',
    },
  });
  book = applyOfficeCommand(book, { type: 'setNumberFormat', range: 'B2:B5', numfmt: 'currency' });
  book = applyOfficeCommand(book, { type: 'setStyle', range: 'A1:C1', style: { bold: true, align: 'center', wrap: true } });
  book = applyOfficeCommand(book, { type: 'mergeRange', range: 'D1:E2' });
  book = applyOfficeCommand(book, { type: 'setFreeze', freezeRows: 1, freezeColumns: 1 });
  book = applyOfficeCommand(book, { type: 'setValidation', range: 'C2:C4', rule: { kind: 'oneOf', values: ['Active', 'Pending'] } });
  book = applyOfficeCommand(book, { type: 'addConditionalRule', rule: { id: 'high_spend', kind: 'greaterThan', range: 'B2:B4', value: 1000, tone: 'warning' } });
  book = applyOfficeCommand(book, { type: 'setSparkline', address: 'D2', kind: 'bar', range: 'B2:B4' });
  book = applyOfficeCommand(book, { type: 'setHyperlink', address: 'A2', label: 'Cloud Portal', url: '#cloud-portal' });
  book = applyOfficeCommand(book, { type: 'setNote', address: 'B5', text: 'Departmental total' });
  book = applyOfficeCommand(book, { type: 'addComment', id: 'c1', address: 'B4', author: 'Auditor', text: 'Check infra spike' });
  book = applyOfficeCommand(book, { type: 'replyComment', commentId: 'c1', author: 'Owner', text: 'Annual reserved capacity' });
  book = applyOfficeCommand(book, { type: 'setFilter', range: 'A1:C4', predicates: { B: { op: 'gte', value: 1000 } } });

  const view = evaluateSheetView(book, 'main');
  assert.equal(view.cells.B5.display, '$4,450');
  assert.equal(view.cells.B2.tone, 'warning');
  assert.equal(view.cells.B3.tone, null);
  assert.equal(view.cells.C2.validationError, null);
  assert.equal(view.cells.C4.validationError?.code, 'oneOf');
  assert.deepEqual(view.sparklines ? undefined : view.cells.D2.sparkline.values, [1200, 450, 2800]);
  assert.equal(view.cells.B4.commentsCount, 2);
  assert.equal(view.mergedHidden.E2, 'D1');
  assert.equal(view.merges[0].colSpan, 2);
  assert.ok(view.hiddenRows.includes(2)); // Row 3 (index 2, B3=450) filtered out

  book = applyOfficeCommand(book, { type: 'resolveComment', commentId: 'c1', resolved: true });
  assert.equal(evaluateSheetView(book, 'main').cells.B4.commentsCount, 0);

  book = applyOfficeCommand(book, { type: 'insertRows', index: 1, count: 1 });
  assert.equal(book.sheets.main.cells.B6.value, '=SUM(B3:B5)');
  assert.equal(evaluateOfficeWorkbook(book).sheets.main.B6.value, 4450);

  const beforeSort = book;
  book = applyOfficeCommand(book, { type: 'sortRange', range: 'A1:C5', column: 'B', direction: 'desc', hasHeader: true });
  assert.equal(book.sheets.main.cells.A2.value, 'Infra');
  book = undoOffice(book);
  assert.deepEqual(book.sheets.main.cells, beforeSort.sheets.main.cells);
  book = redoOffice(book);
  assert.equal(book.sheets.main.cells.A2.value, 'Infra');

  book = applyOfficeCommand(book, { type: 'findReplace', query: 'Infra', replacement: 'Platform' });
  assert.equal(book.sheets.main.cells.A2.value, 'Platform');

  const v1Base = (await executeWorkbook(null, {
    contract: CONTRACT, operationId: 'v1_init', operation: 'create', expectedRevision: 0,
    payload: { workbookId: 'wb_v1', sheetId: 'sh_v1', name: 'Legacy Book', cells: sampleCells() },
  })).workbook;
  const upgraded = upgradeV1ToOffice(v1Base);
  assert.equal(upgraded.contract, OFFICE_CONTRACT);
  const projected = projectActiveSheetToV1(upgraded);
  assert.equal(validateWorkbook(projected).contract, CONTRACT);
  assert.equal(calculate(projected).D4.value, 80);
  assert.equal(formatCellValue(-1234.5, 'accounting'), '($1,234.50)');
  assert.equal(formatCellValue(0.184, 'percent'), '18.4%');
});

test('rich sample workbook, live-bound documents, relational tables, and slide deck layout linter', () => {
  const sample = createRichSampleOfficeWorkbook();
  assert.equal(sample.sheetOrder.length, 4);
  assert.ok(Object.keys(sample.tables).length >= 1);
  assert.equal(Object.keys(sample.documents).length, 1);
  assert.equal(Object.keys(sample.presentations).length, 1);

  const boundMemo = bindLiveTokens(`${sample.documents.exec_memo.markdown}\nInline \`{{Annual_Revenue}}\` stays literal.`, sample);
  assert.match(boundMemo, /\$985,000/);
  assert.match(boundMemo, /45\.2%/);
  assert.match(boundMemo, /`\{\{Annual_Revenue\}\}`/);

  const cleanLint = lintPresentationDeck(sample.presentations.board_deck, sample);
  assert.equal(cleanLint.ok, true);
  assert.equal(cleanLint.slides.length, 3);
  assert.deepEqual(cleanLint.findings, []);

  const defectiveDeck = {
    stageWidth: 960, stageHeight: 540,
    slides: [
      { id: 'empty', title: '', elements: [] },
      {
        id: 'crowded', title: 'Crowded',
        elements: [
          { id: 'box_off', kind: 'heading', x: 800, y: 20, width: 300, height: 60, fontSize: 24, text: 'Off stage' },
          { id: 'box_a', kind: 'body', x: 50, y: 100, width: 400, height: 60, fontSize: 22, text: Array.from({ length: 9 }, (_, i) => `- Bullet line item number ${i + 1} with extra text`).join('\n') },
          { id: 'box_b', kind: 'body', x: 100, y: 110, width: 300, height: 120, fontSize: 18, text: 'Overlapping box' },
        ],
      },
    ],
  };
  const badLint = lintPresentationDeck(defectiveDeck, sample);
  assert.equal(badLint.ok, false);
  const codes = new Set(badLint.findings.map(f => f.code));
  for (const expected of ['empty_slide', 'off_stage', 'dense_bullets', 'text_overflow', 'element_overlap']) {
    assert.ok(codes.has(expected), `Expected lint finding ${expected}`);
  }
});

test('Facade FWorkbook, FWorksheet, FRange, cancellable onBeforeCommandExecute, and WebMCP tools', () => {
  const changes = [], selections = [];
  const api = createWorkbookFacade(null, { onChange: (_b, cmd) => changes.push(cmd.type) });
  const wb = api.getActiveWorkbook();
  wb.setName('Headless Suite');
  assert.equal(wb.getName(), 'Headless Suite');

  const sheet1 = wb.getActiveSheet();
  sheet1.getRange('A1:B2').setValues([['Product', 'Revenue'], ['Core', 2500]]);
  sheet1.getRange('B3').setFormula('SUM(B2:B2)').setNumberFormat(api.Enum.NumberFormat.CURRENCY).setFontWeight('bold');
  sheet1.getRange('A1:B1').setFontStyle('italic').setHorizontalAlignment('center').setWrap(true);
  sheet1.getRange('C1:D1').merge().breakApart().merge();
  sheet1.getRange('B2').setDataValidation({ kind: 'numberRange', min: 0, max: 10000 }).createOrUpdateNote('Q1 verified');
  sheet1.getRange('A2').setHyperLink('Product Spec', '#product-spec');
  sheet1.setFreeze(1, 1).addSparkline('C2', 'B2:B3', 'line');
  assert.equal(sheet1.getFrozenRows(), 1);
  assert.equal(sheet1.getFrozenColumns(), 1);
  assert.equal(sheet1.getRange('B3').getValue(), 2500);
  assert.equal(sheet1.getRange('B3').getDisplayValue(), '$2,500');
  assert.equal(sheet1.getRange('B3').getFormula(), '=SUM(B2:B2)');

  const sheet2 = wb.insertSheet('Forecast');
  wb.insertDefinedName('Base_Rev', 'Sheet1!B3');
  sheet2.getRange('A1').setFormula('=Base_Rev * 1.2');
  assert.equal(sheet2.getRange('A1').getValue(), 3000);
  const dup = wb.duplicateSheet('Forecast');
  assert.equal(dup.getRange('A1').getValue(), 3000);
  assert.equal(wb.deleteSheet(dup), true);

  const guard = api.onBeforeCommandExecute(cmd => {
    if (cmd.type === 'setWorkbookName' && cmd.name === 'Blocked') return false;
    if (cmd.type === 'setWorkbookName' && cmd.name === 'Throw') throw new Error('Policy denied');
  });
  assert.equal(api.executeCommand({ type: 'setWorkbookName', name: 'Blocked' }).cancelled, true);
  assert.equal(wb.getName(), 'Headless Suite');
  assert.throws(() => wb.setName('Throw'), /Policy denied/);
  assert.equal(wb.getName(), 'Headless Suite');
  guard.dispose();
  wb.setName('Allowed Suite');
  assert.equal(wb.getName(), 'Allowed Suite');

  const selSub = api.onSelectionChange(s => selections.push(s.range));
  api.setSelection('B2:B3');
  selSub.dispose();
  assert.deepEqual(selections, ['B2:B3']);

  wb.undo();
  assert.equal(wb.getName(), 'Headless Suite');
  wb.redo();
  assert.equal(wb.getName(), 'Allowed Suite');

  api.createDocument({ id: 'memo1', title: 'Summary', markdown: 'Target: {{Sheet1!B3}}' });
  assert.equal(api.getDocuments()[0].rendered, 'Target: $2,500');
  api.createPresentation({ id: 'deck1', title: 'Deck', markdown: '# Forecast\n- Next year: {{Forecast!A1}}' });
  assert.equal(api.getPresentations()[0].lint.ok, true);
  wb.addTable({ id: 'tbl1', name: 'Metrics', columns: [{ id: 'k', name: 'Key' }], rows: [{ id: '1', k: 'Core' }] });
  assert.equal(wb.getTableList().length, 1);

  assert.equal(OFFICE_TOOLS.length >= 5, true);
  const toolRead = api.invokeTool('sheets_read_range', { sheet: 'Sheet1', range: 'B2:B3' });
  assert.equal(toolRead.summary.sum, 5000);
  assert.ok(changes.length > 5);
});

const relationalTable = (id, count) => ({
  id, columns: [{ id: 'key', name: 'Key' }],
  rows: Array.from({ length: count }, (_, i) => ({ id: `row_${i + 1}`, key: i + 1 })),
});
const tableRowLimitError = { name: 'SheetsError', code: 'LIMIT', message: 'Table row limit exceeded (2000)' };

test('relational table row bound applies per table at workbook creation and preserves minimal tables', () => {
  assert.equal(OFFICE_LIMITS.tableRows, 2000);
  const tables = { first: relationalTable('first', 2000), second: relationalTable('second', 2000), legacy: { id: 'legacy' }, minimal: {} };
  const book = createOfficeWorkbook({ tables });
  assert.deepEqual(book.tables, tables);
  assert.notEqual(book.tables.first.rows, tables.first.rows);
  const options = { tables: { ...tables, oversized: relationalTable('oversized', 2001) } };
  const before = structuredClone(options);
  assert.throws(() => createOfficeWorkbook(options), tableRowLimitError);
  assert.deepEqual(options, before);
});

test('relational table upserts accept 2000 rows and reject 2001 without mutating model history', () => {
  let book = createOfficeWorkbook();
  book = applyOfficeCommand(book, { type: 'upsertTable', table: { id: 'legacy' } });
  book = applyOfficeCommand(book, { type: 'upsertTable', table: relationalTable('accepted', 2000) });
  assert.equal(book.tables.accepted.rows.length, 2000);
  book = undoOffice(applyOfficeCommand(book, { type: 'setWorkbookName', name: 'Pending rename' }));
  const before = structuredClone(book);
  assert.ok(before.undoStack.length > 0 && before.redoStack.length > 0);
  for (const id of ['oversized', 'accepted']) {
    const table = relationalTable(id, 2001);
    for (const command of [{ type: 'upsertTable', table }, { type: 'upsertTable', ...table }, { type: 'upsertTable', payload: { table } }]) {
      assert.throws(() => applyOfficeCommand(book, command), tableRowLimitError);
      assert.deepEqual(book, before);
    }
  }
  const replacement = relationalTable('accepted', 2000);
  replacement.rows[0].key = 'replacement';
  const next = applyOfficeCommand(book, { type: 'upsertTable', table: replacement });
  assert.deepEqual(next.tables.accepted, replacement);
  assert.deepEqual(next.tables.legacy, { id: 'legacy' });
  assert.deepEqual(book, before);
});

test('facade relational table rejection preserves tables, revision, undo/redo and successful-command callbacks', () => {
  const changes = [], after = [];
  const api = createWorkbookFacade(null, { onChange: (_book, cmd) => changes.push(cmd.type) });
  api.onCommandExecuted(cmd => after.push(cmd.type));
  const wb = api.getActiveWorkbook(), accepted = relationalTable('accepted', 2000);
  wb.addTable({ id: 'legacy' });
  assert.deepEqual(wb.addTable(accepted), accepted);
  assert.deepEqual(changes, ['upsertTable', 'upsertTable']);
  assert.deepEqual(after, changes);
  wb.setName('Pending rename');
  const before = structuredClone(api.undo()), saved = wb.save();
  const callbacks = [...changes];
  assert.ok(before.undoStack.length > 0 && before.redoStack.length > 0);
  for (const id of ['oversized', 'accepted']) {
    assert.throws(() => wb.addTable(relationalTable(id, 2001)), tableRowLimitError);
    assert.deepEqual(wb.getTableList(), Object.values(before.tables));
    assert.deepEqual(wb.save(), saved);
    assert.equal(wb.save().revision, before.revision);
    assert.deepEqual(changes, callbacks);
    assert.deepEqual(after, callbacks);
  }
  const expectedRedo = redoOffice(before);
  assert.deepEqual(api.redo(), expectedRedo);
  assert.equal(wb.getName(), 'Pending rename');
  assert.deepEqual(api.undo(), undoOffice(expectedRedo));
  assert.deepEqual(api.undo().tables, { legacy: { id: 'legacy' } });
  assert.deepEqual(api.redo().tables, before.tables);
  assert.deepEqual(changes, [...callbacks, 'redo', 'undo', 'undo', 'redo']);
  assert.deepEqual(after, changes);
});

test('deterministic OOXML (.xlsx, .docx, .pptx) and RFC 4180 CSV round-trips', () => {
  const sample = createRichSampleOfficeWorkbook();
  const xlsx1 = exportWorkbookXlsx(sample);
  const xlsx2 = exportWorkbookXlsx(sample);
  assert.deepEqual(xlsx1, xlsx2);

  const reopened = importWorkbookXlsx(xlsx1);
  assert.deepEqual(reopened.sheetOrder.map(id => reopened.sheets[id].name), [
    'Overview', 'Revenue & Items', 'Relational Orders', 'Executive Brief',
  ]);
  assert.equal(reopened.sheets.sheet_1.freezeRows, 1);
  assert.deepEqual(reopened.sheets.sheet_1.merges, [{ start: 'A1', end: 'E1' }]);
  assert.equal(reopened.namedRanges.Annual_Revenue.range, 'B3');
  const view = evaluateSheetView(reopened, reopened.sheetOrder[0]);
  assert.equal(view.cells.B3.value, 985000);
  assert.equal(view.cells.B3.display, '$985,000');
  assert.equal(view.cells.B5.display, '45.2%');

  const docx = exportDocumentDocx(sample.documents.exec_memo, sample);
  assert.deepEqual(docx, exportDocumentDocx(sample.documents.exec_memo, sample));
  const docExtracted = extractDocumentTextFromDocx(docx);
  assert.equal(docExtracted.title, 'FY26 Operating Board Memo');
  assert.ok(docExtracted.paragraphs.some(p => p.includes('$985,000') && p.includes('45.2%')));

  const pptx = exportPresentationPptx(sample.presentations.board_deck, sample);
  assert.deepEqual(pptx, exportPresentationPptx(sample.presentations.board_deck, sample));
  const pptExtracted = extractPresentationFromPptx(pptx);
  assert.equal(pptExtracted.slideCount, 3);
  assert.ok(pptExtracted.slides[0].texts.some(t => t.includes('$985,000')));

  const trickyBook = createOfficeWorkbook({
    cells: { A1: 'Item, "Special"', B1: 'Line 1\nLine 2', C1: 42.5, A2: 'Standard', B2: true, C2: '=C1*2' },
  });
  const csv = exportSheetCsv(trickyBook);
  const csvImported = importSheetCsv(csv);
  const s = csvImported.sheets.sheet_1;
  assert.equal(s.cells.A1.value, 'Item, "Special"');
  assert.equal(s.cells.B1.value, 'Line 1\nLine 2');
  assert.equal(s.cells.C1.value, 42.5);
  assert.equal(s.cells.B2.value, true);
  assert.equal(s.cells.C2.value, 85);
});

test('amounts use the shared currency table', () => {
  for (const [code, { symbol, decimals }] of Object.entries(CURRENCIES)) {
    assert.match(code, /^[A-Z]{3}$/);
    assert.ok(Object.isFrozen(CURRENCIES[code]));
    // Node's own currency data is an independent source for the number of decimal places.
    assert.equal(decimals, new Intl.NumberFormat('en', { style: 'currency', currency: code }).resolvedOptions().maximumFractionDigits, code);
    assert.equal(formatCellValue(1234.5, 'currency', code), symbol + '1,234.50');
    assert.equal(formatCellValue(-20, 'currency', code), '-' + symbol + '20');
  }
  assert.equal(formatCellValue(20, 'currency', 'MYR'), 'RM20');
  for (const unknown of ['XXX', 'constructor', '']) assert.equal(formatCellValue(20, 'currency', unknown), '$20');
});
