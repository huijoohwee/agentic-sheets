import { addressOf } from './schema.mjs';
import { parseA1Range, parseA1Ref } from './formula-parser.mjs';
import { MARGINS, PAPER } from './sheet-commands.mjs';
import { evaluateSheetView } from './workbook-model.mjs';
import { showStyle } from './grid-tools.mjs';

const tokens = (text, book, sheet) => String(text ?? '').replace(/\{(\w+)\}/g, (token, name) => ({ date: new Date().toLocaleDateString(), time: new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }), file: book.name, sheet: sheet.name }[name] ?? token));
/** Page numbers come from the browser, so a header with {page} or {pages} becomes counters in the page margin. */
const marginText = text => JSON.stringify(text).replace(/\{page\}/g, '" counter(page) "').replace(/\{pages\}/g, '" counter(pages) "');

/** Print one worksheet with its page settings: area, size, margins, scale, repeated headings, breaks, header and footer. */
export function printSheet(book, sheet) {
  const view = evaluateSheetView(book, sheet.sheetId), { page } = sheet, used = Object.keys(sheet.cells).map(key => parseA1Ref(key));
  const area = page.printArea ? parseA1Range(page.printArea) : { startRow: 0, startCol: 0, endRow: Math.max(0, ...used.map(at => at.row)), endCol: Math.max(0, ...used.map(at => at.column)) };
  const hiddenRows = new Set(view.hiddenRows), hiddenColumns = new Set(view.hiddenColumns), masters = new Map(view.merges.map(merge => [merge.start, merge])), line = (from, to, hidden) => Array.from({ length: to - from + 1 }, (_, i) => from + i).filter(at => !hidden.has(at));
  const titles = line(0, (page.titleRows ?? 0) - 1, hiddenRows), rows = line(area.startRow, area.endRow, hiddenRows).filter(row => !titles.includes(row)), columns = [...line(0, (page.titleColumns ?? 0) - 1, hiddenColumns).filter(column => column < area.startCol), ...line(area.startCol, area.endCol, hiddenColumns)];
  const root = document.createElement('section'), table = document.createElement('table'), head = table.createTHead(), body = table.createTBody(), group = document.createElement('colgroup'); root.id = 'print-sheet';
  const put = (host, row) => {
    const tr = host.insertRow(); if (sheet.rowHeights[row]) tr.style.blockSize = `${sheet.rowHeights[row]}px`; if (page.rowBreaks?.includes(row)) tr.style.breakBefore = 'page';
    if (page.printHeadings) { const th = document.createElement('th'); th.textContent = String(row + 1); tr.append(th); }
    for (const column of columns) {
      const address = addressOf(row, column); if (view.mergedHidden[address]) continue; const cell = tr.insertCell(), shown = view.cells[address], style = sheet.styles[address] ?? {}, merge = masters.get(address);
      if (merge) { cell.colSpan = line(merge.startCol, merge.endCol, hiddenColumns).length || 1; cell.rowSpan = line(merge.startRow, merge.endRow, hiddenRows).length || 1; }
      cell.textContent = `${shown?.icon ? shown.icon + ' ' : ''}${shown?.display ?? ''}`; showStyle(cell, style); const set = cell.style, fill = shown?.scaleFill ?? style.fill;
      if (style.bold) set.fontWeight = '700'; if (style.italic) set.fontStyle = 'italic'; set.textDecoration = [style.underline && 'underline', style.strike && 'line-through'].filter(Boolean).join(' '); set.textAlign = style.align ?? (typeof shown?.value === 'number' ? 'end' : 'start'); set.whiteSpace = style.wrap ? 'normal' : 'nowrap'; if (fill) set.backgroundColor = `#${fill}`; if (style.color) set.color = `#${style.color}`;
    }
  };
  if (page.printHeadings) { const tr = head.insertRow(); for (const text of ['', ...columns.map(column => addressOf(0, column).slice(0, -1))]) { const th = document.createElement('th'); th.textContent = text; tr.append(th); } group.append(document.createElement('col')); }
  for (const column of columns) { const col = document.createElement('col'); if (sheet.columnWidths[column]) col.style.inlineSize = `${sheet.columnWidths[column]}px`; group.append(col); }
  for (const row of titles) put(head, row); for (const row of rows) put(body, row); table.prepend(group); root.append(table); document.body.append(root);
  const [, wide, tall] = PAPER[page.paper] ?? PAPER.letter, [side, top] = MARGINS[page.margins] ?? MARGINS.normal, across = page.orientation === 'landscape' ? tall : wide, rules = new CSSStyleSheet();
  const scale = page.fitWidth || page.fitHeight ? Math.min(1, (across - 2 * side) * 96 * (page.fitWidth ?? 1) / Math.max(1, table.offsetWidth)) : (page.scale ?? 100) / 100; table.style.zoom = String(scale);
  const margin = (place, text) => text ? `@${place}{content:${marginText(tokens(text, book, sheet))};font:9pt sans-serif}` : '';
  rules.replaceSync(`@page{size:${across}in ${page.orientation === 'landscape' ? wide : tall}in;margin:${top}in ${side}in;${margin('top-center', page.header)}${margin('bottom-center', page.footer)}}
    @media screen{#print-sheet{position:absolute;inset-inline-start:-200vw}}
    @media print{body>:not(#print-sheet){display:none!important}#print-sheet{color:#000;background:#fff;print-color-adjust:exact}}
    #print-sheet table{border-collapse:collapse;font:11pt sans-serif}#print-sheet :is(td,th){padding:2px 6px}#print-sheet thead{display:table-header-group}#print-sheet tr{break-inside:avoid}${page.printGridlines ? '#print-sheet td{border:1px solid #bbb}' : ''}#print-sheet th{color:#555;font-weight:400}`);
  document.adoptedStyleSheets = [...document.adoptedStyleSheets, rules];
  const done = () => { document.adoptedStyleSheets = document.adoptedStyleSheets.filter(sheetRules => sheetRules !== rules); root.remove(); };
  addEventListener('afterprint', done, { once: true }); print(); return done;
}
