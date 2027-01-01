import { bindContextMenu, bindMenuButton } from './command-menu.js';
import { createFillHandle, createFilterButton } from './worksheet.js';
import { createRowResizeHandle } from './collection-layout.js';
import { addressOf, coordinate } from './schema.mjs';
import { parseA1Range } from './formula-parser.mjs';
import { ROW_HEIGHT } from './sheet-commands.mjs';
import { PASTE_CHOICES } from './ribbon.mjs';

const LINE = { separator: true }, EDGE = { thin: '1px solid', medium: '2px solid', thick: '3px solid', double: '3px double', dashed: '1px dashed', dotted: '1px dotted' };
const SIDES = { left: 'borderInlineStart', right: 'borderInlineEnd', top: 'borderBlockStart', bottom: 'borderBlockEnd' };

/** Give a cell the look that its style asks for. Values go through the style object, so the page needs no inline styles. */
export function showStyle(cell, style) {
  const set = cell.style, sides = new Map(String(style.border ?? '').split(' ').filter(Boolean).map(side => side.split(':')));
  for (const [side, property] of Object.entries(SIDES)) set[property] = sides.has(side) ? `${EDGE[sides.get(side)] ?? EDGE.thin} currentColor` : '';
  set.fontFamily = style.font ? `"${style.font}", var(--agentic-font-sans)` : ''; set.fontSize = style.size ? `${style.size / 11}em` : '';
  set.verticalAlign = style.valign ?? ''; set.paddingInlineStart = style.indent ? `${style.indent * 0.75 + 0.5}rem` : '';
}

/**
 * Connect the fill handle, filter buttons, row edges, heading marks and context menu to the grid.
 * `host` supplies run(id, value), fill(range, to, copy), dispatch, selection(), select(from, to), sheet() and the grid element.
 */
export function createGridTools(host) {
  const { grid, body } = host; let marked = [], target = null, targets = [], focusLine = [];
  const cellAt = ({ x, y }) => { const found = document.elementFromPoint(x, y)?.closest?.('[role="gridcell"]'); return found && body.contains(found) ? coordinate(found.id.slice(5)) : null; };
  const clearTargets = () => { for (const cell of targets) delete cell.dataset.agenticFillTarget; targets = []; target = null; };
  /** A drag grows the range along the side it moved furthest. */
  function reach(at) {
    const { selected, rangeEnd } = host.selection(), r = parseA1Range(`${selected}:${rangeEnd}`), spot = cellAt(at); if (!spot) return null;
    const down = spot.row > r.endRow ? spot.row - r.endRow : spot.row < r.startRow ? spot.row - r.startRow : 0, across = spot.column > r.endCol ? spot.column - r.endCol : spot.column < r.startCol ? spot.column - r.startCol : 0;
    if (!down && !across) return null; const vertical = Math.abs(down) >= Math.abs(across);
    return vertical ? `${addressOf(Math.min(r.startRow, r.startRow + Math.min(0, down)), r.startCol)}:${addressOf(r.endRow + Math.max(0, down), r.endCol)}` : `${addressOf(r.startRow, r.startCol + Math.min(0, across))}:${addressOf(r.endRow, r.endCol + Math.max(0, across))}`;
  }
  const handle = createFillHandle(document, {
    label: 'Drag to fill. Double-click to fill down beside the data.',
    onMove(at) { const next = reach(at); if (next === target) return; clearTargets(); target = next; if (next) for (const address of parseA1Range(next).addresses) { const cell = host.cell(address); if (cell) { cell.dataset.agenticFillTarget = ''; targets.push(cell); } } },
    onCommit(at) { const to = reach(at); clearTargets(); if (to) host.fill(to); }, onCancel: clearTargets,
    onDouble() {
      const { selected, rangeEnd } = host.selection(), r = parseA1Range(`${selected}:${rangeEnd}`), cells = host.sheet().cells, beside = [r.startCol - 1, r.endCol + 1].find(column => column >= 0 && cells[addressOf(r.endRow + 1, column)]); if (beside === undefined) return;
      let last = r.endRow; while (cells[addressOf(last + 1, beside)] && !cells[addressOf(last + 1, r.startCol)]) last++; if (last > r.endRow) host.fill(`${r.start}:${addressOf(last, r.endCol)}`);
    },
  });

  bindContextMenu(grid, event => {
    if (!host.isReady()) return null;
    const heading = event.target.closest('th'), cell = event.target.closest('[role="gridcell"]'); if (!heading && !cell) return null;
    const { selected, rangeEnd } = host.selection(), r = parseA1Range(`${selected}:${rangeEnd}`), onSelect = host.run, clip = [{ id: 'cut', label: 'Cut', icon: 'Scissors' }, { id: 'copy', label: 'Copy', icon: 'Copy' }, { id: 'paste', label: 'Paste', icon: 'ClipboardPaste' }, { label: 'Paste as', items: PASTE_CHOICES }];
    if (heading) {
      const row = heading.scope === 'row', index = row ? heading.parentElement.sectionRowIndex : heading.cellIndex - 1; if (index < 0) return null;
      const inside = row ? r.startCol === 0 && index >= r.startRow && index <= r.endRow : r.startRow === 0 && index >= r.startCol && index <= r.endCol; if (!inside) host.selectLine(row ? 'row' : 'col', index);
      const axis = row ? 'row' : 'col', name = row ? 'rows' : 'columns';
      return { label: `${row ? 'Row' : 'Column'} commands`, onSelect, items: [...clip, LINE, { id: 'insert-lines', value: axis, label: `Insert ${name}`, icon: 'Plus' }, { id: 'delete-lines', value: axis, label: `Delete ${name}`, icon: 'Trash2' }, { id: 'clear', value: 'contents', label: 'Clear contents' }, LINE, { id: row ? 'row-height' : 'column-width', label: row ? 'Row height…' : 'Column width…' }, ...(row ? [] : [{ id: 'autofit', label: 'Fit to content' }]), { id: 'hide-lines', value: axis, label: 'Hide' }, { id: 'show-lines', value: axis, label: 'Show hidden' }, LINE, { id: 'group', value: axis, label: 'Group' }, { id: 'ungroup', value: axis, label: 'Ungroup' }] };
    }
    const address = cell.id.slice(5), at = coordinate(address); if (at.row < r.startRow || at.row > r.endRow || at.column < r.startCol || at.column > r.endCol) host.select(address, address);
    return { label: 'Cell commands', onSelect, items: [...clip, LINE, { label: 'Insert', items: [{ id: 'insert-cells', value: 'down', label: 'Cells, move others down' }, { id: 'insert-cells', value: 'right', label: 'Cells, move others right' }, { id: 'insert-lines', value: 'row', label: 'Rows' }, { id: 'insert-lines', value: 'col', label: 'Columns' }] }, { label: 'Delete', items: [{ id: 'delete-cells', value: 'up', label: 'Cells, move others up' }, { id: 'delete-cells', value: 'left', label: 'Cells, move others left' }, { id: 'delete-lines', value: 'row', label: 'Rows' }, { id: 'delete-lines', value: 'col', label: 'Columns' }] }, { id: 'clear', value: 'contents', label: 'Clear contents', icon: 'Eraser' }, LINE,
      { id: 'sort', value: 'asc', label: 'Sort A to Z', icon: 'ArrowDownAZ' }, { id: 'sort', value: 'desc', label: 'Sort Z to A', icon: 'ArrowUpAZ' }, { id: 'filter', label: host.sheet().filter ? 'Remove filter' : 'Filter', icon: 'Funnel' }, LINE, { id: 'comment', label: 'Comment', icon: 'MessageCircle' }, { id: 'note', label: 'Note', icon: 'StickyNote' }, { id: 'link', label: 'Link', icon: 'Link' }, { id: 'name-define', label: 'Define name…', icon: 'Tags' }, { id: 'number-format', label: 'Number format…', icon: 'Hash' }] };
  });

  function rowEdge(row) {
    const { heading, element } = row; let edge = null;
    const size = height => { element.style.blockSize = height ? `${height}px` : ''; };
    return { show(height) { size(height); if (!edge) { edge = createRowResizeHandle(document, { label: `Resize row ${heading.firstChild.textContent}`, height: element.offsetHeight || 28, ...ROW_HEIGHT, tabIndex: -1, onPreview: size, onCommit: next => host.dispatch({ type: 'setRowHeight', row: element.sectionRowIndex, height: next }), onReset: () => host.dispatch({ type: 'setRowHeight', row: element.sectionRowIndex, height: null }) }); heading.append(edge.element); } else if (height) edge.setHeight(height); } };
  }
  const edges = new WeakMap();
  const pointed = (() => { let row = null; return event => { const heading = event.target.closest?.('tbody th'); if (!heading || heading === row || !host.sheet()) return; row = heading; const element = heading.parentElement; if (!edges.has(element)) edges.set(element, rowEdge({ heading, element })); edges.get(element).show(host.sheet().rowHeights[element.sectionRowIndex]); }; })();
  // A row's edge appears when the pointer first reaches its heading, so a long sheet does not carry hundreds of them.
  grid.addEventListener('pointerover', pointed);

  return {
    /** Redraw what belongs to the whole sheet: sizes, hidden lines, filter buttons, gridlines and zoom. */
    update(sheet) {
      const { view } = sheet, hiddenColumns = new Set(sheet.hiddenColumns), heads = [...grid.tHead.rows[0].cells], shown = host.hiddenRows();
      const frame = grid.closest('#grid-section'); frame.toggleAttribute('data-hide-gridlines', view.gridlines === false); frame.toggleAttribute('data-hide-headings', view.headings === false); grid.style.zoom = view.zoom ? String(view.zoom / 100) : '';
      heads.forEach((head, i) => { if (!i) return; head.hidden = hiddenColumns.has(i - 1); if (hiddenColumns.has(i) && !hiddenColumns.has(i - 1)) head.dataset.agenticHiddenAfter = 'column'; else delete head.dataset.agenticHiddenAfter; });
      [...body.rows].forEach((row, i) => { const head = row.cells[0], height = sheet.rowHeights[i]; row.style.blockSize = height ? `${height}px` : ''; if (shown.has(i + 1) && !shown.has(i)) head.dataset.agenticHiddenAfter = 'row'; else delete head.dataset.agenticHiddenAfter; });
      for (const button of body.querySelectorAll('.agentic-grid-filter')) button.remove();
      const filter = sheet.filter && parseA1Range(sheet.filter.range, sheet); if (!filter) return;
      for (let column = filter.startCol; column <= filter.endCol; column++) {
        const cell = host.cell(addressOf(filter.startRow, column)); if (!cell || cell.hidden) continue;
        const button = createFilterButton(document, { label: `Filter ${cell.textContent || `column ${heads[column + 1].textContent}`}`, active: Boolean(sheet.filter.predicates[column]) }); button.tabIndex = -1;
        bindMenuButton(button, { label: button.title, onSelect(id, value) { host.select(addressOf(filter.startRow, column), addressOf(filter.startRow, column)); host.run(id, value); }, items: () => [{ id: 'sort-filter', value: { column, direction: 'asc' }, label: 'Sort A to Z', icon: 'ArrowDownAZ' }, { id: 'sort-filter', value: { column, direction: 'desc' }, label: 'Sort Z to A', icon: 'ArrowUpAZ' }, LINE, { id: 'filter-column', value: column, label: 'Choose values…', icon: 'Funnel' }, { id: 'filter-column-clear', value: column, label: 'Clear this filter', disabled: !sheet.filter.predicates[column] }] });
        cell.append(button);
      }
    },
    /** Move the fill handle and light the headings of the selection. */
    select(sheet) {
      const { selected, rangeEnd } = host.selection(), r = parseA1Range(`${selected}:${rangeEnd}`); for (const head of marked) delete head.dataset.agenticHeadingSelected; marked = []; for (const cell of focusLine) delete cell.dataset.agenticFocusLine; focusLine = []; if (!r) return;
      const heads = grid.tHead.rows[0]?.cells ?? []; for (let column = r.startCol; column <= r.endCol; column++) if (heads[column + 1]) marked.push(heads[column + 1]); for (let row = r.startRow; row <= r.endRow; row++) if (body.rows[row]) marked.push(body.rows[row].cells[0]); for (const head of marked) head.dataset.agenticHeadingSelected = '';
      const whole = r.endRow - r.startRow >= body.rows.length - 1 || r.endCol - r.startCol >= heads.length - 2, last = host.cell(r.end); if (last && !whole && !last.hidden) last.append(handle); else handle.remove();
      if (sheet?.view.focus) { const at = coordinate(selected); for (const cell of [...body.rows[at.row].cells, ...[...body.rows].map(row => row.cells[at.column + 1])]) if (cell?.getAttribute('role') === 'gridcell' && cell.id !== `cell-${selected}`) { cell.dataset.agenticFocusLine = ''; focusLine.push(cell); } }
    },
  };
}
