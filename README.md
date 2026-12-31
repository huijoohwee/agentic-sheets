# Agentic Sheets

Agentic Sheets is an offline-first local workbook and multi-modal Office Suite with zero-dependency ECMAScript modules and a browser workbench. It preserves the deterministic single-sheet `sheets/workbook/v1` contract while providing multi-sheet `sheets/office-workbook/v2` workbooks, 60+ spreadsheet functions across eight categories, undo/redo command history, defined names, formatting, conditional rules, data validations, sparklines, relational tables, live-bound Markdown documents, presentation slide decks with layout linting, a programmable Facade API, and `.xlsx`, `.docx`, `.pptx`, and `.csv` exchange.

## Run locally

Use Node 22.22 or later. The core, Office Suite modules, browser workbench, builder, and tests use platform APIs with zero external runtime dependencies. Run `npm test` to check line and byte budgets, unit suites, sealed artifacts, and annotation targets; `npm run build:sheets` to regenerate `sheets/dist/`; and `npm run dev` to open the editor at http://127.0.0.1:4177/agentic-sheets/. A first online visit primes the scoped service worker (decompressing packed modules into Cache Storage) for full offline reload.

For a local Lark CLI-backed preview path, set `AGENTIC_SHEETS_LARK_CLI_PREVIEW=1` together with the Gateway Lark env contract, then request `http://127.0.0.1:4177/agentic-sheets/lark-cli-preview.json`. The dev server resolves the sibling `agentic-gateway` repo by default or honors `AGENTIC_GATEWAY_ROOT` when provided.

With the dev server running and Playwright available, run `node test-browser/formula-editor.mjs` to exercise inline formula editing and multi-tab conflict handling across desktop, touch, and forced-colors contexts. Run `node test-browser/grid-editing.mjs` for clipboard, keyboard, saving, chart and row checks. Run `node test-browser/table-arrangement.mjs` for table search, filter, sort and board checks, and `node test-browser/table-calendar.mjs` for the calendar. Run `node test-browser/function-discovery.mjs <candidate-url> [predecessor-url]` to verify offline multi-tab studio discovery, keyboard/touch editing, and snapshot compatibility across releases.

## Headless use & Facade API

Import `agentic-sheets` for the `v1` single-sheet core (`CONTRACT`, `executeWorkbook`, `calculate`). The `v2` Office Suite engine has its own entries, so the core stays small. Import `agentic-sheets/model` for workbooks and commands (`OFFICE_CONTRACT`, `createOfficeWorkbook`, `createRichSampleOfficeWorkbook`, `applyOfficeCommand`, `undoOffice`, `redoOffice`, `evaluateSheetView`) and `agentic-sheets/formula-engine` for calculation (`evaluateOfficeWorkbook`, `listOfficeFunctions`, `summarizeSelectionRange`).

Import `agentic-sheets/storage` for IndexedDB persistence (`createSheetsStore`), `agentic-sheets/facade` for fluent workbook automation (`createWorkbookFacade`), and `agentic-sheets/exchange` for deterministic OOXML/CSV import and export (`exportWorkbookXlsx`, `importWorkbookXlsx`, `exportDocumentDocx`, `exportSheetCsv`, `importSheetCsv`). For slides, import `layoutPresentation`, `renderPresentationSlide` and `exportPresentationPptx` from `agentic-sheets/presentation`, and pass `layoutPresentation` to `createWorkbookFacade` when you need its slide checks.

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

- **Create sample / Create blank**: Operates directly on the `sheets/workbook/v1` IndexedDB store (`512` populated cells, adaptive dimensions, explicit revision fencing).
- **Grid editing**: Copy, cut and paste work inside the workbook and with other spreadsheet apps. A pasted or filled formula follows its new position, and a cut keeps every formula, name and binding on the moved cells. Delete clears cells, Ctrl or Command with D or R fills, Enter and Tab save and move, and a heading click selects its row or column. Escape then Tab leaves the grid. Undo and Redo cover both workbook types.
- **Load office suite**: Activates a multi-sheet `sheets/office-workbook/v2` workspace with linked worksheets, cross-sheet and named-range formulas, inline SVG sparklines, merged cells, freeze panes, conditional formatting, data validations, Undo/Redo, and rectangular drag / Shift+Click / Shift+Arrow range statistics (`Count · Numeric · Sum · Avg · Min · Max`).
- **Workbook tools (`FloatingPanel`)**:
  - **Functions**: Browse and filter `listFunctions()` and 60+ `listOfficeFunctions()` across Math, Statistical, Logical, Lookup, Text, Date, Financial, and Information categories with one-click formula insertion.
  - **Format & Data**: Fill, continue a number series, insert or delete rows and columns, set column widths, and chart a selection. Apply number formats (`currency`, `percent`, `integer`, `decimal2`, `date`), text styles, merges, freeze panes, filter/sort predicates, validation rules, conditional formatting tones, Find & Replace, cell comment threads, and `.xlsx` / `.csv` import and export. Files from other apps open when they are compressed or use shared formulas. Cells past 512 rows or 128 columns are reported, not dropped silently. Charts, sparklines, validation and conditional rules stay in the workbook snapshot and are not written to `.xlsx`.
  - **Tables**: Promote worksheet ranges to typed relational tables rendered through the pinned `agentic-base` `mountDataView` (`Table`, `Multi-dimensional`, `Kanban`, and `Calendar` layouts) with `createRecordRelation` foreign-key lookups. Search a table, filter it by a column's value, sort it by any column and choose which column forms the board. Amounts such as `$1,200` sort by value. A table with a column of `YYYY-MM-DD` dates also offers a calendar. Choose the start column and, for records that span several days, an end column. The calendar is read-only and lists records with no date separately. These choices are saved with the table as `view`, follow Undo, and are not written to `.xlsx`; the search text is not saved. The summary covers the records shown. Summarize a table by any column, optionally split across another, as a sum, count, average, minimum or maximum with totals. Grouping comes from the Base query, and a column is summed only when all its amounts share one unit.
  - **Documents**: Edit and preview Markdown documents with live `{{A1}}` and `{{Sheet!B2}}` workbook cell bindings, `H1..H6` Document Outline navigation, Find & Replace, threaded comments, and `.docx` export.
  - **Slides**: Navigate `1 / N` presentation decks with live cell bindings, a CSP-safe `960×540` SVG viewport, automated visual Slide Layout Lint (`off_stage`, `element_overlap`, `text_overflow`, `dense_bullets`, `empty_slide`), speaker notes, and `.pptx` export. The preview, the checks and the file share one layout from the pinned `agentic-graph` slide writer, `sheets/graph-slides.mjs`. It downloads with the first workbook that has a deck and then works offline.
  - **Read-only review** — Open an isolated copy, select a range and choose **Share selected values and formulas for read-only review** under Format, Rules & Exchange. A browser with WebMCP registration and abort-signal support exposes only the approved coordinates and cells. Read `sheets_get_workbook`, then pass its exact `workbookId`, `revision`, `sheetId` and `range` to `sheets_read_range`. Selection is fixed until you stop sharing, edit or replace the workbook, or leave. Formulas and their calculated values may disclose dependencies. Only share reviewed copies. The local editing facade stays in the trusted page. For headless use, expose only `facade.openReview(scope).tools` and call the handle's `revoke()` when done.
  - **Skills & Commands**: Browse the pinned Agentic OS invocation catalog alongside an interactive `window.__agenticSheetsFacade` / WebMCP tool runner.

Currency symbols and decimal places come from `CURRENCIES` in `sheets/schema.mjs`. Other products read the same table and keep their own list of accepted currencies.

The office workbook is saved on this device after each edit and reopens on reload. A second tab can read it, and a save that would overwrite another tab's newer version is refused. Loading or importing another workbook is one undo step. Inserted and deleted rows and columns keep formulas, defined names, rules, charts, comments and document bindings on the same data. Charts use the renderer in the pinned `agentic-base` bundle.

Freeze panes holds the rows above and the columns left of the selected cell in view. On a small screen, an axis that would cover most of the grid scrolls normally. Drag a column's edge to resize it, or double-click the edge to reset it. Pinning and resizing come from the pinned Design System.

## Source and delivery

The Sheets v1 engine, browser adapter, and compatibility tests originate at `huijoohwee/agentic-base@5b28d4b46505de115dcef1eaa60937a0db4eb5f4` under the retained MIT license. Shared controls, typography, FloatingPanel, inline editor, and icons are verified against `design/shared-ui-profile.pin.json` from `huijoohwee/agentic-design-system`, and record views are verified against `design/base-views/pin.json` from `huijoohwee/agentic-base`. Auxiliary Office Suite modules are gzip-packed and SHA-256 verified during service worker installation so total offline install transfer stays below `400,000` bytes. The site release owner in `huijoohwee/agentic-graph` owns the `airvio.co/agentic-sheets/` route.

### Excel files

`agentic-sheets/exchange` is the one place that reads and writes `.xlsx`. Other products import it or carry a pinned copy. They do not write their own.

| Kept both ways | Notes |
|---|---|
| Values, formulas, named cells, merged cells, frozen panes, column widths, tab colours, hidden sheets | A column nobody has sized is written wide enough for its amounts. |
| Fonts, fills, borders, alignment, number formats | `formatNumber` shows a format code as Excel does, in cells and in `TEXT`. Theme colours are not read. |
| Validation, conditional formats, filters, links, notes, sparklines, tables, column, line and area charts | Only `http`, `https`, `mailto`, `tel` and in-workbook links are read or written. |

Functions added to Excel after 2007, such as `XLOOKUP`, are stored under the name Excel expects. Excel shows `#NAME?` for one that its version lacks. `LAG`, `LEAD`, `ROLLING_AVG`, `ROLLING_SUM` and `YTD` exist only here, so their results are written as values. Comments on cells are written as notes, and Excel's comment threads are read as comments.

Both directions name what a file or a workbook cannot hold, such as pivot tables, macros, images, documents and slides:

```js
const bytes = exportWorkbookXlsx(workbook, { onDropped: list => console.warn('Not in the file:', list) });
const reopened = importWorkbookXlsx(await openArchive(bytes), { onDropped: list => console.warn('Not kept:', list) }); // openArchive unpacks files from any app
```

Opening a CSV file never changes an ID. A value becomes a number only when the number says the same thing, so `018956`, `+6591234567`, `1E5` and IDs past 15 digits stay text. Text that starts with `=` stays text too.

### Literal interchange

Use `agentic-sheets/csv` and `literalRecords(text)` for UTF-8 tables with unique identifier headers, including transit feeds. The strict reader preserves padded IDs, times past midnight and formula-like strings as text. It rejects malformed quotes, ragged rows, more than 128 columns and inputs of 500,000 bytes or more. Use the workbook importer only when spreadsheet cell interpretation is intended.
