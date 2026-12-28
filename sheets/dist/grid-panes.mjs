/**
 * Connect the Design System's pinned panes and column edges to the worksheet grid.
 * The workbook owns the frozen counts and the widths. The shared owner does the pinning and the dragging.
 */
export function createGridPanes(table, { limits, onWidth, onError }) {
  const edges = new WeakMap();
  let shared = null, loading = null, panes = null, wanted = null;
  const size = (heading, width) => { heading.style.inlineSize = heading.style.minInlineSize = width ? `${width}px` : ''; };
  // Chosen widths are exact, so the table stops stretching to fill its frame once one is set.
  const fit = exact => { table.dataset.agenticTableFit = exact ? 'content' : 'container'; };

  function draw() {
    const headings = [...table.tHead.rows[0].cells].slice(1), widths = wanted?.widths ?? {};
    fit(Object.keys(widths).length > 0);
    headings.forEach((heading, column) => size(heading, widths[column]));
    if (!shared) return;
    const shown = headings.map(heading => heading.offsetWidth);
    headings.forEach((heading, column) => {
      const edge = edges.get(heading);
      if (!wanted) { edge?.destroy(); edges.delete(heading); }
      else if (edge) edge.setWidth(shown[column]);
      else {
        const added = shared.createColumnResizeHandle(document, { label: `Resize column ${heading.textContent}`, width: shown[column], ...limits,
          // The Format & Data panel sets widths from the keyboard, so edges stay out of the tab order.
          tabIndex: -1, onPreview: width => { fit(true); size(heading, width); }, onCommit: width => onWidth(column, width), onReset: () => onWidth(column, null) });
        edges.set(heading, added); heading.append(added.element);
      }
    });
    panes ??= shared.createFrozenPanes(table);
    panes.update({ rows: wanted?.rows ?? 0, columns: wanted?.columns ?? 0 });
  }
  /** Pass null when no office worksheet is shown. */
  return { update(next) {
    wanted = next; draw();
    if (next && !shared) loading ??= import('./collection-layout.js').then(module => { shared = module; draw(); }).catch(failure => { loading = null; onError(failure); });
  } };
}
