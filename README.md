# Agentic Sheets

Agentic Sheets is the workbook part of **Agentic Office**, with [agentic-graph](https://github.com/huijoohwee/agentic-graph) for documents and slides and [agentic-base](https://github.com/huijoohwee/agentic-base) for records. It is an offline-first local workbook, with documents and slides beside it, built from zero-dependency ECMAScript modules and a browser workbench. It preserves the deterministic single-sheet `sheets/workbook/v1` contract while providing multi-sheet `sheets/office-workbook/v2` workbooks, 187 spreadsheet functions across nine categories, undo/redo command history, defined names, formatting, conditional rules, data validations, sparklines, relational tables, live-bound Markdown documents, presentation slide decks with layout linting, a programmable Facade API, and `.xlsx`, `.docx`, `.pptx`, and `.csv` exchange.

## Run locally

Use Node 22.22 or later. The core, office modules, browser workbench, builder, and tests use platform APIs with zero external runtime dependencies. Run `npm test` to check line and byte budgets, unit suites, sealed artifacts, and annotation targets; `npm run build:sheets` to regenerate `sheets/dist/`; and `npm run dev` to open the editor at http://127.0.0.1:4177/agentic-sheets/. A first online visit primes the scoped service worker (decompressing packed modules into Cache Storage) for full offline reload.

For a local Lark CLI-backed preview path, set `AGENTIC_SHEETS_LARK_CLI_PREVIEW=1` together with the Gateway Lark env contract, then request `http://127.0.0.1:4177/agentic-sheets/lark-cli-preview.json`. The dev server resolves the sibling `agentic-gateway` repo by default or honors `AGENTIC_GATEWAY_ROOT` when provided.

With the dev server running and Playwright available, run `node test-browser/formula-editor.mjs` to exercise inline formula editing and multi-tab conflict handling across desktop, touch, and forced-colors contexts. Run `node test-browser/grid-editing.mjs` for clipboard, keyboard, saving, chart and row checks. Run `node test-browser/workbook-ribbon.mjs` for the ribbon, its dialogs, the fill handle, filters, pivots and the phone layout. Run `node test-browser/table-arrangement.mjs` for table search, filter, sort and board checks, and `node test-browser/table-calendar.mjs` for the calendar. Run `node test-browser/function-discovery.mjs <candidate-url> [predecessor-url]` to verify offline multi-tab studio discovery, keyboard/touch editing, and snapshot compatibility across releases.

## Headless use & Facade API

Import `agentic-sheets` for the `v1` single-sheet core (`CONTRACT`, `executeWorkbook`, `calculate`). The `v2` office engine has its own entries, so the core stays small. Import `agentic-sheets/model` for workbooks and commands (`OFFICE_CONTRACT`, `createOfficeWorkbook`, `createRichSampleOfficeWorkbook`, `applyOfficeCommand`, `undoOffice`, `redoOffice`, `evaluateSheetView`) and `agentic-sheets/formula-engine` for calculation (`evaluateOfficeWorkbook`, `listOfficeFunctions`, `summarizeSelectionRange`).

Import `agentic-sheets/storage` for IndexedDB persistence (`createSheetsStore`), `agentic-sheets/facade` for fluent workbook automation (`createWorkbookFacade`), and `agentic-sheets/exchange` for deterministic OOXML/CSV import and export (`exportWorkbookXlsx`, `importWorkbookXlsx`, `exportSheetCsv`, `importSheetCsv`). For Word files, import `exportDocumentDocx`, `importDocumentDocx` and `trackMarkdownEdit` from `agentic-sheets/document`. For slides, import `layoutPresentation`, `renderPresentationSlide` and `exportPresentationPptx` from `agentic-sheets/presentation`, and pass `layoutPresentation` to `createWorkbookFacade` when you need its slide checks.

```js
import { CONTRACT, executeWorkbook, calculate } from 'agentic-sheets';
import { createWorkbookFacade } from 'agentic-sheets/facade';
import { exportWorkbookXlsx } from 'agentic-sheets/exchange';

const { workbook } = await executeWorkbook(null, {
  contract: CONTRACT,
  operation: 'create',
  operationId: 'first-edit',
  expectedRevision: 0,
  payload: {
    workbookId: 'schedule',
    sheetId: 'sessions',
    name: 'Session lengths',
    cells: {
      A1: { type: 'number', value: 12 },
      A2: { type: 'number', value: 18 },
      B1: { type: 'formula', value: '=SUM(A1:A2)' }
    }
  }
});
console.log(calculate(workbook).B1.value); // 30

const api = createWorkbookFacade();
const sheet = api.getActiveWorkbook().getActiveSheet();
sheet.getRange('A1:B1').setValues([[120, '=A1*1.25']]);
const xlsxBytes = exportWorkbookXlsx(api.getActiveWorkbook().save());
```

## Browser Workbench & Office Studio

The workbook fills the window: a ribbon, the formula bar, the grid, worksheet tabs and a status bar with zoom. On a small screen the ribbon folds to its tabs.

- **Ribbon**: `sheets/ribbon.mjs` lists every tab, group and control, and `sheets/commands.mjs` is the one place that turns a command into a workbook change. The ribbon, the right-click menus and the keyboard all call it. Less used commands and their dialogs (`command-dialogs.mjs`, `data-tools.mjs`, `print.mjs`) download on first use and then work offline.
  - **Home**: paste special, format painter, fonts, borders, colors, alignment, number formats, conditional formats, cell styles, inserting and deleting cells, sizes and hidden lines, AutoSum, fill, clear, sort, filter and find.
  - **Insert**: pivot tables, tables, charts, sparklines, links, comments, notes, symbols, headers and footers. **Page Layout**: margins, paper, print area, breaks, repeated headings, scaling and printing.
  - **Formulas**: function menus, names, tracing, showing and explaining formulas. **Data**: sort levels, text to columns, fill by example, duplicates, validation, consolidation, goal seek, scenarios, what-if tables, groups and subtotals. **Review**: statistics, comments and sheet protection, which has no password. **View**: gridlines, headings, focus cell, zoom and frozen panes.
- **Grid tools**: Drag the fill handle to continue numbers, dates, months and codes, or double-click it to fill beside the data. Type a cell, a range or a name in the name box. Filter buttons sit in the heading row. Right-click a cell, a heading or a worksheet tab for its commands.
- **Create sample / Create blank**: Operates directly on the `sheets/workbook/v1` IndexedDB store (`512` populated cells, explicit revision fencing). The first ribbon command that needs more turns it into an office workbook.
- **Grid editing**: Copy, cut and paste work inside the workbook and with other spreadsheet apps. A pasted or filled formula follows its new position, and a cut keeps every formula, name and binding on the moved cells. Delete clears cells, Ctrl or Command with D or R fills, Enter and Tab save and move, and a heading click selects its row or column. Escape then Tab leaves the grid. Undo and Redo cover both workbook types.
- **Load office suite**: Activates a multi-sheet `sheets/office-workbook/v2` workspace with linked worksheets, cross-sheet and named-range formulas, inline SVG sparklines, merged cells, freeze panes, conditional formatting, data validations, Undo/Redo, and rectangular drag / Shift+Click / Shift+Arrow range statistics (`Count · Numeric · Sum · Avg · Min · Max`).
- **Workbook tools (`FloatingPanel`)**:
  - **Functions**: Browse and filter `listFunctions()` and `listOfficeFunctions()` across Math, Statistical, Logical, Lookup, Text, Date, Financial, Information and Engineering categories with one-click formula insertion.
  - **Comments & File**: Comments on the selected cell, sharing with a read-only review tool, restoring a snapshot, and the workbook's keys, limits and identity. Opening and saving `.xlsx` and `.csv` files is on the File tab.
  - **Tables**: Promote worksheet ranges to typed relational tables rendered through the pinned `agentic-base` `mountDataView` (`Table`, `Multi-dimensional`, `Kanban`, `Calendar`, and `Timeline` layouts) with `createRecordRelation` foreign-key lookups. Search a table, filter it by a column's value, sort it by any column and choose which column forms the board. Amounts such as `$1,200` sort by value. A table with a column of `YYYY-MM-DD` dates also offers a calendar. Choose the start column and, for records that span several days, an end column. The same columns place the records on a timeline, grouped by the board column when one is chosen. The calendar and timeline are read-only and list records with no date separately. These choices are saved with the table as `view`, follow Undo, and are not written to `.xlsx`; the search text is not saved. The summary covers the records shown. Summarize a table by any column, optionally split across another, as a sum, count, average, minimum or maximum with totals. Grouping comes from the Base query, and a column is summed only when all its amounts share one unit.
  - **Documents**: Edit Markdown documents with live `{{A1}}` and `{{Sheet!B2}}` workbook cell bindings beside the page that Word will show. Open and export `.docx` files with headings, nested and checked lists, merged cells, pictures, links, footnotes, page breaks, a table of contents, headers, footers and page numbers. Turn on **Track changes** to keep old words until someone accepts or rejects them, one at a time or all at once. Comments and their replies go into the file. The preview, the changes and the file come from the pinned `agentic-graph` document engine, `sheets/graph-document.mjs`, which downloads when the tab first opens and then works offline.
  - **Slides**: Open a `.pptx` file with each part where PowerPoint put it, or write a deck here. Add, copy, move, hide and delete slides, write speaker notes, and set a transition or a time to move on. Choose a part on the slide, drag it or type its place, change its words, and give it a click step with an effect. Add text, pictures, a worksheet chart or the selected cells; charts, cells and `{{A1}}` words follow the workbook. **Present** shows the deck full screen and skips hidden slides. Comments belong to a slide and go into the file only when **Include comments** is on. Slide Layout Lint names `off_stage`, `element_overlap`, `text_overflow`, `dense_bullets`, `empty_slide` and other findings. Pictures and videos in one deck are limited to 4 MB, and what a file holds beyond this is named when it opens. The preview, the show, the checks and the file share one layout from the pinned `agentic-graph` slide engine, `sheets/graph-slides.mjs`. It downloads with the first workbook that has a deck, or when the tab first opens, and then works offline.
  - **Read-only review** — Open an isolated copy, select a range and choose **Share selected values and formulas for read-only review** under Format, Rules & Exchange. A browser with WebMCP registration and abort-signal support exposes only the approved coordinates and cells. Read `sheets_get_workbook`, then pass its exact `workbookId`, `revision`, `sheetId` and `range` to `sheets_read_range`. Selection is fixed until you stop sharing, edit or replace the workbook, or leave. Formulas and their calculated values may disclose dependencies. Only share reviewed copies. The local editing facade stays in the trusted page. For headless use, expose only `facade.openReview(scope).tools` and call the handle's `revoke()` when done.
  - **Skills & Commands**: Browse the pinned Agentic OS invocation catalog alongside an interactive `window.__agenticSheetsFacade` / WebMCP tool runner.

Currency symbols and decimal places come from `CURRENCIES` in `sheets/schema.mjs`. Other products read the same table and keep their own list of accepted currencies.

The office workbook is saved on this device after each edit and reopens on reload. A second tab can read it, and a save that would overwrite another tab's newer version is refused. Loading or importing another workbook is one undo step. Inserted and deleted rows and columns keep formulas, defined names, rules, charts, comments and document bindings on the same data. Charts use the renderer in the pinned `agentic-base` bundle.

Each data tool plans its work as a list of changes, so it is one undo step. Freeze panes holds the rows above and the columns left of the selected cell in view. On a small screen, an axis that would cover most of the grid scrolls normally. Drag a column's edge to resize it, or double-click the edge to reset it. Pinning and resizing come from the pinned Design System.

## Source and delivery

The Sheets v1 engine, browser adapter, and compatibility tests originate at `huijoohwee/agentic-base@5b28d4b46505de115dcef1eaa60937a0db4eb5f4` under the retained MIT license. Shared controls, typography, FloatingPanel, inline editor, and icons are verified against `design/shared-ui-profile.pin.json` from `huijoohwee/agentic-design-system`, and record views are verified against `design/base-views/pin.json` from `huijoohwee/agentic-base`. Auxiliary office modules are gzip-packed and SHA-256 verified during service worker installation so total offline install transfer stays below `20,000,000` bytes, the cap the site release uses for the whole build. The site release owner in `huijoohwee/agentic-graph` owns the `airvio.co/agentic-sheets/` route.

### Excel files

`agentic-sheets/exchange` is the one place that reads and writes `.xlsx`. Other products import it or carry a pinned copy. They do not write their own.

| Kept both ways | Notes |
|---|---|
| Values, formulas, named cells, merged cells, frozen panes, column widths, row heights, hidden and grouped rows and columns, tab colours, hidden sheets, zoom, gridlines and headings | A column nobody has sized is written wide enough for its amounts. |
| Fonts, sizes, fills, borders, alignment, indents, text angle, number formats | `formatNumber` shows a format code as Excel does, in cells and in `TEXT`. Theme colours are not read. |
| Validation, conditional formats, filters, links, notes, sparklines, tables, column, line and area charts, page setup, print area, breaks, headers and footers, scenarios, sheet protection without a password | Only `http`, `https`, `mailto`, `tel` and in-workbook links are read or written. |

Functions added to Excel after 2007, such as `XLOOKUP`, are stored under the name Excel expects. Excel shows `#NAME?` for one that its version lacks. `LAG`, `LEAD`, `ROLLING_AVG`, `ROLLING_SUM` and `YTD` exist only here, so their results are written as values. Comments on cells are written as notes, and Excel's comment threads are read as comments.

Both directions name what a file or a workbook cannot hold, such as macros, images, documents and slides. A pivot table is written as its values:

```js
const bytes = exportWorkbookXlsx(workbook, { onDropped: list => console.warn('Not in the file:', list) });
const reopened = importWorkbookXlsx(await openArchive(bytes), { onDropped: list => console.warn('Not kept:', list) }); // openArchive unpacks files from any app
```

Opening a CSV file never changes an ID. A value becomes a number only when the number says the same thing, so `018956`, `+6591234567`, `1E5` and IDs past 15 digits stay text. Text that starts with `=` stays text too.

### Word files

`agentic-sheets/document` is the one place that reads and writes `.docx` here, and it uses the engine from `agentic-graph`. Page settings sit in the document's header:

```yaml
---
title: Quarterly review
document:
  header: Quarterly review
  footer: Page {page} of {pages}
  size: A4
  orientation: landscape
  margins: narrow
---
```

A tracked change is a plain `<ins>` or `<del>` element with an optional `data-author` and `datetime`. Text boxes, charts and equations stay in the Word file; opening one names what was left behind.

### Literal interchange

Use `agentic-sheets/csv` and `literalRecords(text)` for UTF-8 tables with unique identifier headers, including transit feeds. The strict reader preserves padded IDs, times past midnight and formula-like strings as text. It rejects malformed quotes, ragged rows, more than 128 columns and inputs of 500,000 bytes or more. Use the workbook importer only when spreadsheet cell interpretation is intended.
