import assert from 'node:assert/strict';
import { test } from 'node:test';
import { listOfficeFunctions } from '../sheets/formula-engine.mjs';
import { createStoreZip, exportWorkbookXlsx, importWorkbookXlsx, readStoreZipEntries } from '../sheets/exchange.mjs';
import { createOfficeWorkbook, createRichSampleOfficeWorkbook, evaluateSheetView } from '../sheets/workbook-model.mjs';

const parts = bytes => Object.fromEntries([...readStoreZipEntries(bytes)].map(([name, data]) => [name, new TextDecoder().decode(data)]));
const reopen = (book, options) => importWorkbookXlsx(exportWorkbookXlsx(book), options), sheetOf = (book, at = 0) => book.sheets[book.sheetOrder[at]];
const one = sheet => createOfficeWorkbook({ name: 'Plan', sheets: [{ sheetId: 's', name: 'Plan', ...sheet }] });
/** Change one part of an exported file, as another app would have written it. */
const edited = (book, part, change) => { const files = parts(exportWorkbookXlsx(book)); files[part] = change(files[part] ?? ''); return createStoreZip(files); };
const SHEET = 'xl/worksheets/sheet1.xml';

test('rules, notes, links, small charts and sheet settings survive saving to Excel and opening again', () => {
  const sheet = {
    cells: { A1: 'Region', B1: 'Sales', A2: 'North', B2: 5, A3: 'South', B3: 9, C2: 'Site', D2: 'Mail', E2: 'Jump' }, tabColor: '#336699', freezeRows: 1,
    styles: { A1: { bold: true, underline: true, fill: 'DDEBF7', border: 'top:thin bottom:double', align: 'center', wrap: true }, B2: { strike: true, color: 'C00000' }, G9: { fill: 'FFFF00' } },
    validations: { A2: { kind: 'oneOf', values: ['North', 'South', 'Say "hi"'] }, B2: { kind: 'numberRange', min: 1, max: 10, integerOnly: true, message: 'Use 1 to 10' }, B3: { kind: 'numberRange', min: 0 }, C2: { kind: 'textLength', maxLength: 20, allowBlank: false }, D2: { kind: 'dateRange', minDate: '2026-01-01', maxDate: '2026-12-31' }, E2: { kind: 'required' } },
    conditionalRules: [
      { id: 'cond_1', range: 'B2:B3', kind: 'greaterThan', value: 6, tone: 'positive' }, { id: 'cond_2', range: 'B1:B3', kind: 'lessThan', value: 6, tone: 'critical' }, { id: 'cond_3', range: 'B1:B3', kind: 'between', min: 1, max: 5, tone: 'warning' },
      { id: 'cond_4', range: 'A2:A3', kind: 'equals', value: 'North', tone: 'accent' }, { id: 'cond_5', range: 'A2:A3', kind: 'containsText', value: 'out"h', tone: 'warning' }, { id: 'cond_6', range: 'B2:B3', kind: 'topN', n: 1, tone: 'positive' }, { id: 'cond_7', range: 'B2:B3', kind: 'dataBar', tone: 'critical' },
    ],
    hyperlinks: { C2: { url: 'https://example.com/?a=1&b=2', label: 'Site' }, D2: { url: 'mailto:a@example.com', label: 'Mail' }, E2: { url: '#Plan!A1', label: 'Jump' } },
    notes: { B2: 'First line\nSecond <line> & more' }, sparklines: { F2: { kind: 'line', range: 'B2:B3' }, F3: { kind: 'bar', range: 'B2:B3' }, F4: { kind: 'winloss', range: 'B2:B3' } },
    charts: [{ id: 'chart_1', kind: 'line', tone: 'rose', title: 'Sales & region', range: 'A1:B3', series: 0 }, { id: 'chart_2', kind: 'column', tone: 'blue', title: '', range: 'B2:B3', series: 0 }, { id: 'chart_3', kind: 'area', tone: 'green', title: 'Area', range: 'A1:B3', series: 0 }],
  };
  const dropped = [], book = one(sheet), again = sheetOf(reopen(book, { onDropped: list => dropped.push(...list) }));
  for (const key of ['cells', 'styles', 'validations', 'conditionalRules', 'hyperlinks', 'notes', 'sparklines', 'charts', 'tabColor', 'freezeRows']) assert.deepEqual(again[key], sheetOf(book)[key], key);
  assert.deepEqual(dropped, []);
  assert.deepEqual(exportWorkbookXlsx(book), exportWorkbookXlsx(book), 'the same workbook always gives the same file');
});

test('a filter keeps its conditions and hides the same rows', () => {
  const cells = Object.fromEntries([['Name', 'Amount'], ['Ann', 5], ['Bob', 12], ['', 7], ['Anna', 20]].flatMap(([a, b], r) => [[`A${r + 1}`, a], [`B${r + 1}`, b]]));
  for (const [key, predicate] of [[1, { op: 'gt', value: '6' }], [1, { op: 'lte', value: '7' }], [0, { op: 'eq', value: 'Ann' }], [0, { op: 'in', value: ['Ann', 'Bob'] }], [0, { op: 'contains', value: 'nn' }], [0, { op: 'notContains', value: 'nn' }], [0, { op: 'neq', value: 'Bob' }], [0, { op: 'isEmpty' }], [0, { op: 'notEmpty' }]]) {
    const book = one({ cells, filter: { range: 'A1:B5', predicates: { [key]: predicate } } }), again = reopen(book), before = evaluateSheetView(book, 's').hiddenRows;
    assert.deepEqual(sheetOf(again).filter, { range: 'A1:B5', predicates: { [key]: predicate } });
    assert.deepEqual(evaluateSheetView(again, 'sheet_1').hiddenRows, before);
    assert.deepEqual([...parts(exportWorkbookXlsx(book))[SHEET].matchAll(/<row r="(\d+)" hidden="1"/g)].map(m => m[1] - 1), before, predicate.op);
    assert.deepEqual(again.namedRanges, {}, "Excel's own name for a filter is not one of the workbook's names");
  }
});

test('formulas use the names Excel stores, and read them back', () => {
  const cells = { A1: 'a', B1: 5, C1: '=XLOOKUP("a",A1:A1,B1:B1,0)', D1: '=IFNA(XLOOKUP("x",A1:A1,B1:B1),"XLOOKUP(1) stays")', E1: '=SUM(B1)' }, file = parts(exportWorkbookXlsx(one({ cells })))[SHEET];
  assert.match(file, /<f>_xlfn\.XLOOKUP\(&quot;a&quot;,A1:A1,B1:B1,0\)<\/f>/u);
  assert.match(file, /<f>_xlfn\.IFNA\(_xlfn\.XLOOKUP\([^<]*&quot;XLOOKUP\(1\) stays&quot;\)<\/f>/u);
  assert.match(file, /<f>SUM\(B1\)<\/f>/u);
  const again = reopen(one({ cells }));
  for (const address of ['C1', 'D1', 'E1']) assert.equal(sheetOf(again).cells[address].value, cells[address]);
  assert.equal(evaluateSheetView(again, 'sheet_1').cells.C1.value, 5);
});

test('every function is one Excel had by 2007, one it added later, or one only this app has', () => {
  const later = [], own = [], cells = {}, names = listOfficeFunctions().map(fn => fn.name);
  names.forEach((name, i) => { cells[`A${i + 1}`] = `=${name}(1)`; });
  const file = parts(exportWorkbookXlsx(one({ cells })))[SHEET];
  names.forEach((name, i) => { const text = new RegExp(`<c r="A${i + 1}"[^>]*>(?:<f>([^<]*)</f>)?`).exec(file)[1]; if (text === undefined) own.push(name); else if (text.startsWith('_xlfn.')) later.push(name); });
  // A new function belongs in one of these lists. Excel shows #NAME? when it is in the wrong one.
  assert.deepEqual(later, ['CONCAT', 'DAYS', 'IFNA', 'IFS', 'ISFORMULA', 'ISOWEEKNUM', 'MAXIFS', 'MINIFS', 'SWITCH', 'TEXTAFTER', 'TEXTBEFORE', 'TEXTJOIN', 'UNICHAR', 'UNICODE', 'XLOOKUP', 'XOR']);
  assert.deepEqual(own, ['LAG', 'LEAD', 'ROLLING_AVG', 'ROLLING_SUM', 'YTD']);
});

test('calculated dates are dates in Excel, and long sheet names still work in formulas', () => {
  const long = 'A very long worksheet name, more than Excel allows', book = createOfficeWorkbook({ sheets: [{ sheetId: 'a', name: 'First', cells: { A1: `='${long}'!A1+1`, B1: '=DATE(2026,3,1)', C1: '=TEXT(46000,"yyyy-mm-dd")' } }, { sheetId: 'b', name: long, cells: { A1: 2 } }, { sheetId: 'c', name: `${long} too`, cells: { A1: 3 } }] });
  const files = parts(exportWorkbookXlsx(book)), names = [...files['xl/workbook.xml'].matchAll(/<sheet name="([^"]+)"/g)].map(m => m[1]);
  assert.ok(names.every(name => name.length <= 31) && new Set(names).size === 3, names.join(' | '));
  assert.ok(files[SHEET].includes(`<f>&apos;${names[1]}&apos;!A1+1</f>`));
  assert.match(files[SHEET], /<c r="B1" s="\d+" t="n"><f>DATE\(2026,3,1\)<\/f><v>46082<\/v>/u);
  assert.match(files[SHEET], /<c r="C1" s="0" t="str">/u);
  const again = reopen(book);
  assert.equal(evaluateSheetView(again, 'sheet_1').cells.A1.value, 3);
});

test('what a file cannot hold is named, in both directions', () => {
  const left = [];
  exportWorkbookXlsx(createRichSampleOfficeWorkbook(), { onDropped: list => left.push(...list) });
  assert.deepEqual(left, ['4 formulas kept as their values because Excel lacks the function', '1 table without a worksheet range', '1 document', '1 presentation']);

  const book = one({ cells: { A1: 1, B1: 'x', B2: 'y' } }), lost = [];
  const file = edited(book, SHEET, xml => xml.replace('</sheetData>', '</sheetData><sheetProtection sheet="1" password="CC1A"/><conditionalFormatting sqref="A1"><cfRule type="colorScale" priority="1"><colorScale/></cfRule></conditionalFormatting><dataValidations count="2"><dataValidation type="list" allowBlank="1" sqref="A1:A1048576"><formula1>$B$1:$B$2</formula1></dataValidation><dataValidation type="custom" sqref="A2"><formula1>A2&gt;B2</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="A1" location="Plan!B1"/><hyperlink ref="B1" r:id="rId9"/></hyperlinks>'));
  const read = importWorkbookXlsx(file, { onDropped: list => lost.push(...list) });
  assert.deepEqual(lost, ['1 drop-down list that read other cells is now a fixed list', '1 validation rule', '1 conditional format', '1 link', '1 sheet password']);
  assert.deepEqual(sheetOf(read).validations, { 'A1:A512': { kind: 'oneOf', values: ['x', 'y'] } }, 'a whole-column rule keeps the part that fits');
  assert.deepEqual(sheetOf(read).hyperlinks, { A1: { url: '#Plan!B1', label: '#Plan!B1' } });
});

test('unsafe links are never read or written', () => {
  const book = one({ cells: { A1: 'x' }, hyperlinks: { A1: { url: 'javascript:alert(1)', label: 'x' } } }), lost = [], files = parts(exportWorkbookXlsx(book, { onDropped: list => lost.push(...list) }));
  assert.deepEqual(lost, ['1 link']);
  assert.ok(!Object.values(files).some(text => text.includes('javascript:')));
  const web = parts(exportWorkbookXlsx(one({ cells: { A1: 'x' }, hyperlinks: { A1: { url: 'https://example.com', label: 'x' } } }))), rels = 'xl/worksheets/_rels/sheet1.xml.rels';
  web[rels] = web[rels].replace('https://example.com', 'javascript:alert(1)');
  assert.deepEqual(sheetOf(importWorkbookXlsx(createStoreZip(web))).hyperlinks, {});
});

test('files from other apps open with their dates, hidden sheets and named cells intact', () => {
  const book = createOfficeWorkbook({ sheets: [{ sheetId: 'a', name: 'Data', cells: { A1: 1000, B1: 2 }, styles: { A1: { numfmt: 'date' } } }, { sheetId: 'b', name: 'Hidden', cells: { A1: 1 } }], namedRanges: { Rate: { sheetId: 'a', range: 'B1' } } });
  const files = parts(exportWorkbookXlsx(book));
  files['xl/workbook.xml'] = files['xl/workbook.xml'].replace('<bookViews>', '<workbookPr date1904="1"/><bookViews>').replace('name="Hidden" sheetId="2" state="visible"', 'name="Hidden" sheetId="2" state="veryHidden"').replace('</definedNames>', '<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$B$2</definedName></definedNames>');
  files[SHEET] = files[SHEET].replace('</row>', '<c r="C1" t="d"><v>2026-03-01</v></c><c r="D1" t="d"><v>2026-03-01T12:00:00</v></c></row>');
  const read = importWorkbookXlsx(createStoreZip(files));
  assert.equal(sheetOf(read).cells.A1.value, 2462, 'dates counted from 1904 move to the usual start');
  assert.equal(sheetOf(read).cells.B1.value, 2, 'plain numbers do not move');
  assert.deepEqual([sheetOf(read).cells.C1.value, sheetOf(read).cells.D1.value, evaluateSheetView(read, 'sheet_1').cells.C1.display], [46082, 46082.5, '2026-03-01']);
  assert.equal(sheetOf(read, 1).hidden, true, 'a sheet hidden by a macro does not appear');
  assert.deepEqual(read.namedRanges, { Rate: { sheetId: 'sheet_1', range: 'B1' } });
});

test('comments become notes in the file, and Excel comment threads are read as comments', () => {
  const book = createRichSampleOfficeWorkbook(), files = parts(exportWorkbookXlsx(book));
  assert.match(files['xl/comments1.xml'], /Live cross-sheet sum[^<]*\n\nFinance Lead: Verified Q4 enterprise expansion uplift\./u);
  assert.doesNotMatch(files['xl/comments1.xml'], /Board Chair/u, 'a comment on a document is not a cell note');
  const NS = 'schemas.microsoft.com/office/2017/10/relationships', rels = 'xl/worksheets/_rels/sheet1.xml.rels', main = 'xl/_rels/workbook.xml.rels';
  files[rels] = files[rels].replace('</Relationships>', `<Relationship Id="rId8" Type="http://${NS}/threadedComment" Target="../threadedComments/t1.xml"/></Relationships>`);
  files[main] = files[main].replace('</Relationships>', `<Relationship Id="rId80" Type="http://${NS}/person" Target="persons/person.xml"/></Relationships>`);
  files['xl/persons/person.xml'] = '<personList><person displayName="Ann Lee" id="{P1}"/></personList>';
  files['xl/threadedComments/t1.xml'] = '<ThreadedComments><threadedComment ref="C3" dT="2026-02-01T09:00:00Z" personId="{P1}" id="{1}"><text>Is this right?</text></threadedComment><threadedComment ref="C3" dT="2026-02-01T10:00:00Z" personId="{P2}" id="{2}" parentId="{1}"><text>Yes</text></threadedComment></ThreadedComments>';
  const [thread] = importWorkbookXlsx(createStoreZip(files)).comments;
  assert.deepEqual([thread.targetId, thread.author, thread.text, thread.replies.map(reply => [reply.author, reply.text])], ['Overview!C3', 'Ann Lee', 'Is this right?', [['Reviewer', 'Yes']]]);
});

test('a relational table on a worksheet is an Excel table', () => {
  const files = parts(exportWorkbookXlsx(createRichSampleOfficeWorkbook()));
  assert.match(files['xl/tables/table1.xml'], /displayName="Enterprise_Orders" ref="A1:F6"[\s\S]*<tableColumn id="6" name="Stage"\/>/u);
  const table = reopen(createRichSampleOfficeWorkbook()).tables.Enterprise_Orders;
  assert.deepEqual([table.name, table.range, table.columns.map(column => column.name), table.rows.length, table.rows[0].values.col_4], ['Enterprise Orders', 'A1:F6', ['Order ID', 'Account', 'Region', 'Product', 'Amount', 'Stage'], 5, '$145,000']);
});

test('the file follows the order and references Excel requires', () => {
  const files = parts(exportWorkbookXlsx(createRichSampleOfficeWorkbook())), order = ['sheetPr', 'dimension', 'sheetViews', 'cols', 'sheetData', 'autoFilter', 'mergeCells', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'drawing', 'legacyDrawing', 'tableParts', 'extLst'];
  for (const [name, xml] of Object.entries(files)) {
    if (/worksheets\/sheet\d+\.xml$/.test(name)) {
      const found = order.map(tag => xml.search(new RegExp(`<${tag}[ />]`))).filter(at => at >= 0);
      assert.deepEqual(found, [...found].sort((a, b) => a - b), name);
      const ids = [...xml.matchAll(/r:id="(rId\d+)"/g)].map(m => m[1]), rels = files[name.replace('worksheets/', 'worksheets/_rels/') + '.rels'] ?? '';
      for (const id of ids) assert.ok(rels.includes(`Id="${id}"`), `${name} ${id}`);
    }
    if (name.endsWith('.rels')) for (const [, target] of xml.matchAll(/Target="([^"]+)"(?! TargetMode)/g)) {
      const steps = name.replace(/_rels\/[^/]+$/, '').split('/').filter(Boolean); for (const step of target.split('/')) if (step === '..') steps.pop(); else steps.push(step);
      assert.ok(files[steps.join('/')], `${name} points to ${target}`);
    }
    if (name.endsWith('.xml') && name !== '[Content_Types].xml') assert.ok(files['[Content_Types].xml'].includes(`PartName="/${name}"`), `${name} has a type`);
  }
});

test('a column nobody has sized is wide enough for its amounts and labels', () => {
  const book = one({ cells: { A1: 'A fairly long label for a row', B1: 1234567.5, C1: 'A closing note that runs on over the empty cells to its right', A2: 1 }, styles: { B1: { numfmt: '[$MYR] #,##0.00' } }, columnWidths: { 4: 200 } }), sheet = parts(exportWorkbookXlsx(book))[SHEET];
  const width = column => { const found = new RegExp(`<col min="${column}" max="${column}" width="([\\d.]+)" (\\w+)="1"/>`).exec(sheet); return found && [+found[1], found[2]]; };
  assert.ok(width(1)[0] >= 'A fairly long label for a row'.length && width(1)[1] === 'bestFit');
  assert.ok(width(2)[0] >= 'MYR 1,234,567.50'.length);
  assert.equal(width(3), null, 'text that can run on does not widen its column');
  assert.deepEqual(width(5), [27.86, 'customWidth'], 'a chosen width is kept');
  assert.deepEqual(sheetOf(reopen(book)).columnWidths, { 4: 200 }, 'and only a chosen width is read back');
});

test('layout, page setup, protection, scenarios and the newer looks survive Excel', () => {
  const sheet = {
    cells: { A1: 'Plan', B1: 5, B2: 5, B3: 9, C1: '=WORKDAY("2025-03-14", 1)' }, rows: 20, columns: 8,
    styles: { A1: { font: 'Georgia', size: 18, valign: 'middle', rotate: 45 }, A2: { indent: 2, align: 'left' }, B1: { rotate: -30, valign: 'top', unlocked: true } },
    rowHeights: { 0: 40, 5: 24 }, hiddenRows: [3, 4], rowLevels: { 3: 1, 4: 2 }, hiddenColumns: [4], columnLevels: { 4: 1 }, columnWidths: { 1: 120 },
    view: { zoom: 130, gridlines: false, headings: false, formulas: true }, protection: { allow: ['format', 'sort'] },
    page: { orientation: 'landscape', paper: 'a4', margins: 'narrow', fitWidth: 1, header: 'R&D {page} of {pages}', footer: '{file}', printGridlines: true, printArea: 'A1:C20', titleRows: 2, titleColumns: 1, rowBreaks: [10], columnBreaks: [3] },
    scenarios: [{ name: 'Best case', cells: { B1: { type: 'number', value: 9 }, A1: { type: 'text', value: 'Up' } } }],
    conditionalRules: ['colorScale', 'iconSet', 'duplicate', 'unique', 'aboveAverage', 'belowAverage', 'bottomN'].map((kind, i) => ({ id: `cond_${i + 1}`, range: 'B1:B3', kind, ...(kind === 'colorScale' ? { scale: 'redGreen' } : kind === 'iconSet' ? { icons: 'dots' } : { tone: 'warning' }), ...(kind === 'bottomN' ? { n: 1 } : {}) })),
  };
  const dropped = [], book = one(sheet), before = sheetOf(book), after = sheetOf(reopen(book, { onDropped: list => dropped.push(...list) }));
  for (const key of ['rowHeights', 'hiddenRows', 'rowLevels', 'hiddenColumns', 'columnLevels', 'columnWidths', 'view', 'protection', 'page', 'scenarios', 'conditionalRules', 'cells']) assert.deepEqual(after[key], before[key], key);
  for (const address of ['A1', 'A2', 'B1']) assert.deepEqual(after.styles[address], before.styles[address], address);
  assert.deepEqual(dropped, []);
  const names = [...parts(exportWorkbookXlsx(book))[SHEET].matchAll(/<(sheetPr|dimension|sheetViews|sheetFormatPr|cols|sheetData|sheetProtection|scenarios|conditionalFormatting|printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks)\b/g)].map(match => match[1]);
  assert.deepEqual([...new Set(names)], ['sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetProtection', 'scenarios', 'conditionalFormatting', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks'], 'the file format fixes this order');
  const filtered = one({ cells: { A1: 'N', A2: 1, A3: 5, A4: 9 }, hiddenRows: [3], filter: { range: 'A1:A4', predicates: { 0: { op: 'gt', value: '3' } } } });
  assert.deepEqual(sheetOf(reopen(filtered)).hiddenRows, [3], 'a row the filter hides is not hidden by hand');
});
