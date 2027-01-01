import { CELL_STYLES, FONTS, MARGINS, PAPER } from './sheet-commands.mjs';

const MAC = /Mac|iPhone|iPad/.test(globalThis.navigator?.platform ?? ''), KEY = MAC ? '⌘' : 'Ctrl+';
const LINE = { separator: true };
const button = (id, label, icon, size = 'small', extra = {}) => ({ id, label, icon, size, ...extra });
const menu = (id, label, icon, items, size = 'small') => ({ id, label, icon, size, kind: 'menu', items });
const split = (id, label, icon, items, size = 'large') => ({ id, label, icon, size, kind: 'split', items });
const toggle = (id, label, icon, shortcut) => ({ id, label, icon, size: 'icon', kind: 'toggle', shortcut });
const check = (id, label) => ({ id, label, kind: 'check' });
const named = text => text[0].toUpperCase() + text.slice(1);
/** Office-style colours first, then quiet fills that keep dark text readable. */
const SWATCHES = ['#000000', '#5f6776', '#c00000', '#ed9b33', '#70ad47', '#4472c4', '#ffffff', '#f2f2f2', '#ffc7ce', '#ffeb9c', '#c6efce', '#ddebf7'];
export const SHORTCUTS = Object.freeze({ b: 'bold', i: 'italic', u: 'underline', f: 'find', h: 'replace', g: 'go-to', k: 'link', 1: 'number-format' });
export const FORMAT_CHOICES = Object.freeze([['general', 'General'], ['integer', 'Whole number'], ['decimal2', 'Number'], ['currency', 'Currency'], ['accounting', 'Accounting'], ['percent', 'Percentage'], ['date', 'Date'], ['h:mm AM/PM', 'Time'], ['0.00E+00', 'Scientific']]);
export const PASTE_CHOICES = Object.freeze([{ id: 'paste', value: { what: 'values' }, label: 'Values' }, { id: 'paste', value: { what: 'formulas' }, label: 'Formulas' }, { id: 'paste', value: { what: 'formats' }, label: 'Formats' }, { id: 'paste', value: { transpose: true }, label: 'Swap rows and columns' }, LINE, { id: 'paste-special', label: 'Paste special…' }]);

/** Every tab, group and control of the workbook. An id here is handled by `commands.mjs`, and nothing else defines one. */
export function ribbonTabs(fileActions) {
  return [
    { key: 'file', label: 'File', content: fileActions },
    { key: 'home', label: 'Home', groups: [
      { label: 'Clipboard', columns: [split('paste', 'Paste', 'ClipboardPaste', PASTE_CHOICES), [button('cut', 'Cut', 'Scissors', 'icon', { shortcut: `${KEY}X` }), button('copy', 'Copy', 'Copy', 'icon', { shortcut: `${KEY}C` }), toggle('painter', 'Format painter', 'Paintbrush')]] },
      { label: 'Font', columns: [[
        [{ id: 'font', label: 'Font', kind: 'select', options: [{ value: '', label: 'Default font' }, ...FONTS.map(value => ({ value, label: value }))] }, { id: 'font-size', label: 'Font size', kind: 'select', width: 'narrow', options: [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72].map(size => ({ value: String(size), label: String(size) })) }, button('font-larger', 'Larger text', 'Plus', 'icon'), button('font-smaller', 'Smaller text', 'Minus', 'icon')],
        [toggle('bold', 'Bold', 'Bold', `${KEY}B`), toggle('italic', 'Italic', 'Italic', `${KEY}I`), toggle('underline', 'Underline', 'Underline', `${KEY}U`), toggle('strike', 'Strikethrough', 'Strikethrough'),
          { ...split('borders', 'Borders', 'Grid2x2', [['all', 'All borders'], ['outline', 'Outside borders'], ['top', 'Top border'], ['bottom', 'Bottom border'], ['left', 'Left border'], ['right', 'Right border']].map(([value, label]) => ({ id: 'borders', value: { kind: value }, label })).concat(LINE, { id: 'borders', value: { kind: 'outline', line: 'medium' }, label: 'Thick outside border' }, { id: 'borders', value: { kind: 'bottom', line: 'double' }, label: 'Double bottom border' }, LINE, { id: 'borders', value: { kind: 'none' }, label: 'No border' })), size: 'icon' },
          { id: 'fill-color', label: 'Fill color', icon: 'PaintBucket', size: 'icon', kind: 'color', swatches: SWATCHES, clearLabel: 'No fill' }, { id: 'font-color', label: 'Text color', icon: 'Baseline', size: 'icon', kind: 'color', swatches: SWATCHES, clearLabel: 'Automatic' }],
      ]] },
      { label: 'Alignment', columns: [[
        [toggle('align-top', 'Align top', 'AlignTop'), toggle('align-middle', 'Align middle', 'AlignMiddle'), toggle('align-bottom', 'Align bottom', 'AlignBottom'), { ...menu('rotate', 'Text angle', 'RotateCcw', [[0, 'Level'], [45, 'Angle up'], [-45, 'Angle down'], [90, 'Turn up'], [-90, 'Turn down']].map(([value, label]) => ({ id: 'rotate', value, label }))), size: 'icon' }, toggle('wrap', 'Wrap text', 'WrapText')],
        [toggle('align-left', 'Align left', 'AlignLeft'), toggle('align-center', 'Center', 'AlignCenter'), toggle('align-right', 'Align right', 'AlignRight'), button('indent-less', 'Decrease indent', 'IndentDecrease', 'icon'), button('indent-more', 'Increase indent', 'IndentIncrease', 'icon'), { ...split('merge', 'Merge and center', 'TableCellsMerge', [{ id: 'merge', value: 'across', label: 'Merge across' }, { id: 'merge', value: 'cells', label: 'Merge cells' }, { id: 'merge', value: 'none', label: 'Unmerge cells' }]), size: 'icon' }],
      ]] },
      { label: 'Number', columns: [[[{ id: 'format', label: 'Number format', kind: 'select', options: [...FORMAT_CHOICES.map(([value, label]) => ({ value, label })), { value: 'custom', label: 'Custom', hidden: true }] }],
        [button('format-currency', 'Currency', 'CircleDollarSign', 'icon'), button('format-percent', 'Percent', 'Percent', 'icon'), button('format-comma', 'Thousands separator', 'Hash', 'icon'), button('decimal-more', 'More decimals', 'DecimalsArrowRight', 'icon'), button('decimal-less', 'Fewer decimals', 'DecimalsArrowLeft', 'icon')]]] },
      { label: 'Styles', columns: [[menu('conditional', 'Conditional formatting', 'Palette', [{ id: 'condition-new', label: 'Highlight cells…' }, { label: 'Data bars', items: [['accent', 'Blue'], ['positive', 'Green'], ['warning', 'Amber'], ['critical', 'Red']].map(([tone, label]) => ({ id: 'condition-add', value: { kind: 'dataBar', tone }, label })) }, { label: 'Color scales', items: [['greenRed', 'Red to green'], ['redGreen', 'Green to red'], ['white', 'White to blue']].map(([scale, label]) => ({ id: 'condition-add', value: { kind: 'colorScale', scale }, label })) }, { label: 'Icon sets', items: [['arrows', 'Arrows ▲ ► ▼'], ['signs', 'Signs ✓ ! ✕'], ['dots', 'Dots ● ◐ ○']].map(([icons, label]) => ({ id: 'condition-add', value: { kind: 'iconSet', icons }, label })) }, LINE, { id: 'condition-manage', label: 'Manage rules…' }]),
        button('table', 'Format as table', 'Table'), menu('cell-style', 'Cell styles', 'TableProperties', Object.entries(CELL_STYLES).map(([value, [label]]) => ({ id: 'cell-style', value, label })))]] },
      { label: 'Cells', columns: [[
        menu('insert', 'Insert', 'Plus', [{ id: 'insert-cells', value: 'down', label: 'Cells, move others down' }, { id: 'insert-cells', value: 'right', label: 'Cells, move others right' }, LINE, { id: 'insert-lines', value: 'row', label: 'Rows' }, { id: 'insert-lines', value: 'col', label: 'Columns' }, LINE, { id: 'sheet-add', label: 'Worksheet' }]),
        menu('delete', 'Delete', 'Trash2', [{ id: 'delete-cells', value: 'up', label: 'Cells, move others up' }, { id: 'delete-cells', value: 'left', label: 'Cells, move others left' }, LINE, { id: 'delete-lines', value: 'row', label: 'Rows' }, { id: 'delete-lines', value: 'col', label: 'Columns' }, LINE, { id: 'sheet-delete', label: 'Worksheet' }]),
        menu('layout', 'Size and hide', 'Rows3', [{ id: 'row-height', label: 'Row height…' }, { id: 'column-width', label: 'Column width…' }, { id: 'autofit', label: 'Fit columns to content' }, LINE, { id: 'hide-lines', value: 'row', label: 'Hide rows' }, { id: 'hide-lines', value: 'col', label: 'Hide columns' }, { id: 'show-lines', value: 'row', label: 'Show hidden rows' }, { id: 'show-lines', value: 'col', label: 'Show hidden columns' }]),
      ]] },
      { label: 'Editing', columns: [[split('autosum', 'AutoSum', 'Sigma', [['SUM', 'Sum'], ['AVERAGE', 'Average'], ['COUNT', 'Count numbers'], ['MAX', 'Largest'], ['MIN', 'Smallest']].map(([value, label]) => ({ id: 'autosum', value, label })), 'small'),
        menu('fill', 'Fill', 'Download', [{ id: 'fill', value: 'down', label: 'Down', shortcut: `${KEY}D` }, { id: 'fill', value: 'right', label: 'Right', shortcut: `${KEY}R` }, { id: 'fill-series', label: 'Series…' }, { id: 'flash-fill', label: 'By example' }]),
        menu('clear', 'Clear', 'Eraser', [['all', 'Everything'], ['formats', 'Formats'], ['contents', 'Contents'], ['notes', 'Comments and notes'], ['links', 'Links'], ['rules', 'Rules']].map(([value, label]) => ({ id: 'clear', value, label })))],
      menu('sort-menu', 'Sort and filter', 'ArrowDownAZ', [{ id: 'sort', value: 'asc', label: 'Sort A to Z' }, { id: 'sort', value: 'desc', label: 'Sort Z to A' }, { id: 'sort-custom', label: 'Custom sort…' }, LINE, { id: 'filter', label: 'Filter' }, { id: 'filter-clear', label: 'Clear filter' }], 'large'),
      menu('find-menu', 'Find and select', 'Search', [{ id: 'find', label: 'Find…', shortcut: `${KEY}F` }, { id: 'replace', label: 'Replace…', shortcut: `${KEY}H` }, { id: 'go-to', label: 'Go to…', shortcut: `${KEY}G` }, LINE, ...[['formulas', 'Formulas'], ['constants', 'Constants'], ['blanks', 'Empty cells'], ['errors', 'Errors'], ['notes', 'Notes'], ['conditional', 'Conditional formats'], ['validation', 'Data validation']].map(([value, label]) => ({ id: 'select-kind', value, label }))], 'large')] },
    ] },
    { key: 'insert', label: 'Insert', groups: [
      { label: 'Tables', columns: [button('pivot', 'Pivot table', 'TableColumnsSplit', 'large'), button('table-insert', 'Table', 'Table', 'large')] },
      { label: 'Charts', columns: [button('chart-column', 'Column', 'BarChart3', 'large'), button('chart-line', 'Line', 'ChartLine', 'large'), button('chart-area', 'Area', 'ChartArea', 'large')] },
      { label: 'Sparklines', columns: [[button('sparkline-line', 'Line sparkline', 'ChartLine'), button('sparkline-bar', 'Column sparkline', 'BarChart3'), button('sparkline-winloss', 'Win/loss sparkline', 'SlidersHorizontal')]] },
      { label: 'Links and notes', columns: [button('link', 'Link', 'Link', 'large', { shortcut: `${KEY}K` }), button('comment', 'Comment', 'MessageCircle', 'large'), button('note', 'Note', 'StickyNote', 'large')] },
      { label: 'Text', columns: [button('symbol', 'Symbol', 'Type', 'large'), button('header-footer', 'Header and footer', 'FileText', 'large')] },
      { label: 'Documents', columns: [[button('panel-documents', 'Documents', 'FileText'), button('panel-slides', 'Slides', 'MonitorPlay')]] },
    ] },
    { key: 'page', label: 'Page Layout', groups: [
      { label: 'Page setup', columns: [menu('margins', 'Margins', 'Square', Object.keys(MARGINS).map(value => ({ id: 'page', value: { margins: value === 'normal' ? null : value }, label: named(value) })), 'large'), menu('orientation', 'Orientation', 'FileText', ['portrait', 'landscape'].map(value => ({ id: 'page', value: { orientation: value }, label: named(value) })), 'large'), menu('paper', 'Size', 'Maximize2', Object.entries(PAPER).map(([value, [, wide, tall]]) => ({ id: 'page', value: { paper: value }, label: value.length < 3 ? value.toUpperCase() : named(value), hint: `${wide} × ${tall} in` })), 'large'),
        menu('print-area', 'Print area', 'Printer', [{ id: 'print-area', value: true, label: 'Set to the selection' }, { id: 'print-area', value: false, label: 'Clear' }], 'large'), menu('breaks', 'Breaks', 'Rows3', [{ id: 'break-add', label: 'Insert above and left of the cell' }, { id: 'break-clear', label: 'Remove all breaks' }], 'large'), button('print-titles', 'Repeat headings', 'TableProperties', 'large')] },
      { label: 'Scale to fit', columns: [[button('page-setup', 'Scale and pages…', 'SlidersHorizontal'), button('print', 'Print', 'Printer', 'small', { shortcut: `${KEY}P` })]] },
      { label: 'Sheet options', columns: [[check('print-gridlines', 'Print gridlines'), check('print-headings', 'Print headings')]] },
    ] },
    { key: 'formulas', label: 'Formulas', groups: [
      { label: 'Function library', columns: [button('functions', 'Insert function', 'Braces', 'large'), [menu('library-math', 'Math', 'Calculator', functionsIn('Math')), menu('library-statistical', 'Statistical', 'BarChart3', functionsIn('Statistical')), menu('library-financial', 'Financial', 'CircleDollarSign', functionsIn('Financial'))], [menu('library-logical', 'Logical', 'GitBranch', functionsIn('Logical')), menu('library-text', 'Text', 'Type', functionsIn('Text')), menu('library-date', 'Date and time', 'CalendarClock', functionsIn('Date'))], [menu('library-lookup', 'Lookup', 'Search', functionsIn('Lookup')), menu('library-information', 'Information', 'Info', functionsIn('Information')), menu('library-engineering', 'Engineering', 'Settings', functionsIn('Engineering'))]] },
      { label: 'Defined names', columns: [button('names', 'Name manager', 'Tags', 'large'), [button('name-define', 'Define name', 'Plus'), button('names-create', 'Name from labels', 'TableProperties')]] },
      { label: 'Formula checks', columns: [[button('trace-precedents', 'Cells this reads', 'LogIn'), button('trace-dependents', 'Cells that use this', 'Share2'), button('trace-clear', 'Clear marks', 'Eraser')], [check('view-formulas', 'Show formulas'), button('errors', 'Next error', 'TriangleAlert'), button('evaluate', 'Explain formula', 'Info')]] },
    ] },
    { key: 'data', label: 'Data', groups: [
      { label: 'Sort and filter', columns: [button('data-sort', 'Sort', 'ArrowDownAZ', 'large'), { ...button('data-filter', 'Filter', 'Funnel', 'large'), kind: 'toggle' }, [button('sort-asc', 'A to Z', 'ArrowDownAZ'), button('sort-desc', 'Z to A', 'ArrowUpAZ'), button('filter-reset', 'Clear filter', 'X')]] },
      { label: 'Data tools', columns: [button('text-columns', 'Text to columns', 'TableColumnsSplit', 'large'), [button('data-flash-fill', 'Fill by example', 'PlugZap'), button('duplicates', 'Remove duplicates', 'ListChecks'), button('validation', 'Data validation', 'CircleCheck')], [button('consolidate', 'Consolidate', 'Workflow'), button('pivot-refresh', 'Refresh pivots', 'RotateCcw'), button('panel-tables', 'Table views', 'LayoutGrid')]] },
      { label: 'What if', columns: [[button('goal-seek', 'Goal seek', 'Target'), button('scenarios', 'Scenarios', 'GitBranch'), button('what-if', 'What-if table', 'Table')]] },
      { label: 'Outline', columns: [[menu('group', 'Group', 'Plus', [{ id: 'group', value: 'row', label: 'Rows' }, { id: 'group', value: 'col', label: 'Columns' }]), menu('ungroup', 'Ungroup', 'Minus', [{ id: 'ungroup', value: 'row', label: 'Rows' }, { id: 'ungroup', value: 'col', label: 'Columns' }]), button('subtotal', 'Subtotal', 'Sigma')], [button('fold', 'Hide detail', 'Minimize2'), button('unfold', 'Show detail', 'Maximize2')]] },
    ] },
    { key: 'review', label: 'Review', groups: [
      { label: 'Workbook', columns: [button('statistics', 'Statistics', 'BarChart3', 'large')] },
      { label: 'Comments', columns: [button('comment-new', 'New comment', 'MessageCircle', 'large'), [button('comment-previous', 'Previous', 'Undo2'), button('comment-next', 'Next', 'Redo2'), button('panel-format', 'All comments', 'List')]] },
      { label: 'Protection', columns: [{ ...button('protect', 'Protect sheet', 'Lock', 'large'), kind: 'toggle' }, [check('locked', 'Lock these cells')]] },
    ] },
    { key: 'view', label: 'View', groups: [
      { label: 'Show', columns: [[check('view-gridlines', 'Gridlines'), check('view-headings', 'Headings'), check('view-focus', 'Focus cell')]] },
      { label: 'Zoom', columns: [button('zoom-100', '100%', 'Search', 'large'), button('zoom-selection', 'Zoom to selection', 'ZoomIn', 'large')] },
      { label: 'Window', columns: [split('freeze', 'Freeze panes', 'Snowflake', [{ id: 'freeze', value: 'cell', label: 'Above and left of the cell' }, { id: 'freeze', value: 'row', label: 'Top row' }, { id: 'freeze', value: 'column', label: 'First column' }, { id: 'freeze', value: 'none', label: 'Unfreeze' }])] },
      { label: 'Panels', columns: [[button('panel-skills', 'Skills and commands', 'SquareTerminal'), button('browse', 'Filled cells', 'List')]] },
    ] },
  ];
}
let listed = () => [];
/** The function menus read the catalog when they open, so a new function needs no change here. */
function functionsIn(category) { return () => listed(category).map(({ name, summary }) => ({ id: 'function', value: name, label: name, hint: summary.length > 42 ? undefined : summary })); }
export const useFunctionCatalog = list => { listed = list; };

/** What each control shows for the selected cell. */
export function ribbonState({ sheet, address, painting }) {
  const style = sheet?.styles[address] ?? {}, view = sheet?.view ?? {}, page = sheet?.page ?? {}, align = { start: 'left', end: 'right' }[style.align] ?? style.align, format = style.numfmt ?? 'general', size = String(style.size ?? 11);
  const pressed = Object.fromEntries(Object.entries({ bold: style.bold, italic: style.italic, underline: style.underline, strike: style.strike, wrap: style.wrap, 'align-left': align === 'left', 'align-center': align === 'center', 'align-right': align === 'right', 'align-top': style.valign === 'top', 'align-middle': style.valign === 'middle', 'align-bottom': style.valign === 'bottom', painter: painting, 'data-filter': Boolean(sheet?.filter), protect: Boolean(sheet?.protection) }).map(([id, on]) => [id, { pressed: Boolean(on) }]));
  const checked = { 'view-gridlines': view.gridlines !== false, 'view-headings': view.headings !== false, 'view-focus': Boolean(view.focus), 'view-formulas': Boolean(view.formulas), 'print-gridlines': Boolean(page.printGridlines), 'print-headings': Boolean(page.printHeadings), locked: !style.unlocked };
  return { ...pressed, ...Object.fromEntries(Object.entries(checked).map(([id, on]) => [id, { checked: on }])), font: { value: FONTS.includes(style.font) ? style.font : '' }, 'font-size': { value: size }, format: { value: FORMAT_CHOICES.some(([id]) => id === format) ? format : 'custom' } };
}
