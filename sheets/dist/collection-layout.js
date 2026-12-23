import { createDesignIcon } from './toolbar-icons.js';

export const collectionLayouts = Object.freeze([
  Object.freeze({ layout: 'list', label: 'List layout', icon: 'List' }),
  Object.freeze({ layout: 'card', label: 'Card layout', icon: 'Rows3' }),
  Object.freeze({ layout: 'grid', label: 'Grid layout', icon: 'LayoutGrid' }),
]);

/** Keep the host's layout state and callbacks independent of the shared controls. */
export function mountCollectionLayoutPicker(host, { layout, label, labelPrefix = '', onChange }) {
  const doc = host.ownerDocument;
  const controls = doc.createElement('div');
  controls.className = 'agentic-toggle-group';
  controls.setAttribute('role', 'group');
  controls.setAttribute('aria-label', label);
  const choices = new Map();
  for (const choice of collectionLayouts) {
    const button = doc.createElement('button');
    const name = labelPrefix ? `${labelPrefix} ${choice.label.toLowerCase()}` : choice.label;
    button.type = 'button';
    button.title = name;
    button.setAttribute('aria-label', name);
    button.dataset.agenticLayoutChoice = choice.layout;
    button.append(createDesignIcon(choice.icon, doc));
    button.addEventListener('click', () => onChange(choice.layout));
    controls.append(button);
    choices.set(choice.layout, button);
  }

  function setLayout(value) {
    if (!choices.has(value)) throw new RangeError('Unknown collection layout: ' + value);
    for (const [key, button] of choices) button.setAttribute('aria-pressed', String(key === value));
  }
  setLayout(layout);
  host.replaceChildren(controls);
  return { setLayout, destroy: () => controls.remove() };
}

function usesScrollport(view, element, container) {
  for (let parent = element.parentElement; parent && parent !== container; parent = parent.parentElement) {
    if (/^(auto|scroll|overlay|hidden)$/.test(view.getComputedStyle(parent).overflowY)) return false;
  }
  return true;
}

function readStickyContentEdge(view, container, table, tableBounds, scrollport) {
  const edge = scrollport.top + container.clientTop;
  if (tableBounds.bottom <= edge || tableBounds.top >= scrollport.bottom) return edge;

  let visibleEdge = edge;
  const headings = container.querySelectorAll('h1,h2,h3,h4,h5,h6,[data-agentic-sticky="true"]');
  for (const heading of headings) {
    if (!(table.compareDocumentPosition(heading) & view.Node.DOCUMENT_POSITION_PRECEDING)) continue;
    const headingStyle = view.getComputedStyle(heading);
    const chrome = headingStyle.position === 'sticky' ? heading : heading.parentElement;
    if (!chrome || chrome.contains(table)) continue;
    const style = chrome === heading ? headingStyle : view.getComputedStyle(chrome);
    const inset = Number.parseFloat(style.top);
    if (style.position !== 'sticky' || !Number.isFinite(inset)) continue;

    const bounds = chrome.getBoundingClientRect();
    if (bounds.right <= tableBounds.left || bounds.left >= tableBounds.right) continue;
    // Use the rendered bottom only once the heading reaches its native sticky inset.
    if (bounds.top <= edge + inset + 1 && bounds.bottom > visibleEdge && usesScrollport(view, chrome, container)) {
      visibleEdge = bounds.bottom;
    }
  }
  return visibleEdge;
}

/** Keep a collection's controls below any pinned headings in its own scrollport. */
export function bindStickyCollectionToolbar(header) {
  const view = header.ownerDocument.defaultView;
  const collection = header.parentElement;
  if (!view || !collection) return () => {};
  let port = collection;
  while (port && !/^(auto|scroll|overlay|hidden)$/.test(view.getComputedStyle(port).overflowY)) {
    port = port.parentElement;
  }
  if (!port) return () => {};
  const property = '--agentic-collection-toolbar-clearance';
  const detachedAttribute = 'data-agentic-collection-toolbar-detached';
  const update = () => {
    const scrollport = port.getBoundingClientRect();
    const top = scrollport.top + port.clientTop;
    const collectionBounds = collection.getBoundingClientRect();
    const edge = readStickyContentEdge(view, port, header, collectionBounds, scrollport);
    const tableHead = collection.querySelector('thead.agentic-table-head');
    const table = tableHead?.closest('table');
    const limit = table
      ? table.getBoundingClientRect().bottom - tableHead.getBoundingClientRect().height - header.getBoundingClientRect().height
      : Infinity;
    const pinnedTop = Math.min(edge, limit);
    header.style.setProperty(property, `${pinnedTop - top}px`);
    header.toggleAttribute(detachedAttribute, pinnedTop > collectionBounds.top + collection.clientTop + 0.5);
  };
  port.addEventListener('scroll', update, { passive: true });
  view.addEventListener('resize', update);
  update();
  return () => {
    port.removeEventListener('scroll', update);
    view.removeEventListener('resize', update);
    header.style.removeProperty(property);
    header.removeAttribute(detachedAttribute);
  };
}

function linkTableHeaderToScroll(view, table, header) {
  if (typeof view.ScrollTimeline !== 'function' || !('rangeStart' in view.Animation.prototype)) return null;
  const collection = table.closest(':has(> [data-agentic-collection-toolbar])');
  const toolbar = collection?.querySelector(':scope > [data-agentic-collection-toolbar]');
  const targets = toolbar ? [toolbar, header] : [header];
  if (targets.some(element => view.getComputedStyle(element).translate !== 'none')) return null;
  const toolbarPosition = toolbar ? { position: toolbar.style.position, insetBlockStart: toolbar.style.insetBlockStart } : null;
  let animations, source, start, distance;
  const reset = () => {
    if (!animations) return;
    for (const animation of animations) animation.cancel();
    if (toolbar) Object.assign(toolbar.style, toolbarPosition);
    animations = source = undefined;
  };
  return {
    offset: () => animations ? Number.parseFloat(view.getComputedStyle(header).translate.split(' ')[1]) || 0 : 0,
    update(port, tableBounds, naturalTop, inset, travel) {
      const edge = readStickyContentEdge(view, port, toolbar ?? table,
        toolbar ? collection.getBoundingClientRect() : tableBounds, port.getBoundingClientRect());
      const toolbarHeight = toolbar?.getBoundingClientRect().height ?? 0;
      const nextStart = port.scrollTop + naturalTop - edge - toolbarHeight - inset;
      if (source === port && Math.abs(start - nextStart) < 0.1 && Math.abs(distance - travel) < 0.1) {
        return Math.max(0, Math.min(distance, port.scrollTop - start));
      }
      start = nextStart;
      distance = travel;
      const keyframes = [{ translate: '0 0' }, { translate: `0 ${distance}px` }];
      const rangeStart = `${start}px`, rangeEnd = `${start + distance}px`;
      if (source !== port) {
        reset();
        source = port;
        if (toolbar) Object.assign(toolbar.style, { position: 'relative', insetBlockStart: 'auto' });
        const timeline = new view.ScrollTimeline({ source, axis: 'y' });
        // Use the browser's scroll offset for the header and any associated toolbar.
        animations = targets.map(element => element.animate(keyframes, { timeline, rangeStart, rangeEnd, fill: 'both' }));
      } else {
        for (const animation of animations) {
          animation.rangeStart = rangeStart;
          animation.rangeEnd = rangeEnd;
          animation.effect.setKeyframes(keyframes);
        }
      }
      return Math.max(0, Math.min(distance, port.scrollTop - start));
    },
    reset,
  };
}

/** Align the original table header with the visible edge of its vertical scrollports. */
export function createStickyTableHeader(table, scrollContainers) {
  const header = table.tHead;
  const view = table.ownerDocument.defaultView;
  if (!header || !view) throw new TypeError('Sticky tables require a rendered header');
  const nativeScrollport = scrollContainers.some(container => container.classList?.contains('agentic-collection-scrollport'));
  if (nativeScrollport) {
    return { update: () => header.getBoundingClientRect().bottom, reset() {} };
  }

  const originalTransform = header.style.transform;
  const scrollLink = linkTableHeaderToScroll(view, table, header);
  let shift = 0;

  const update = () => {
    const activePorts = [];
    const tableBounds = table.getBoundingClientRect();
    for (const container of scrollContainers) {
      if (container.scrollHeight <= container.clientHeight + 1) continue;
      const { overflowY } = view.getComputedStyle(container);
      if (overflowY !== 'auto' && overflowY !== 'scroll' && overflowY !== 'overlay') continue;
      activePorts.push(container);
    }
    const inset = Number.parseFloat(view.getComputedStyle(header).insetBlockStart) || 0;
    const bounds = header.getBoundingClientRect();
    const naturalTop = bounds.top - shift - (scrollLink?.offset() ?? 0);
    const limit = tableBounds.bottom - bounds.height;
    if (scrollLink && activePorts.length === 1 && !usesScrollport(view, header, activePorts[0]) && limit > naturalTop) {
      if (shift) header.style.transform = originalTransform;
      shift = 0;
      const port = activePorts[0];
      return naturalTop + scrollLink.update(port, tableBounds, naturalTop, inset, limit - naturalTop) + bounds.height;
    }
    scrollLink?.reset();
    let clipTop = 0;
    for (const container of activePorts) {
      // Scroll padding changes navigation targets. The scrollport itself starts at its inner border.
      clipTop = Math.max(clipTop, readStickyContentEdge(view, container, table, tableBounds, container.getBoundingClientRect()));
    }
    const nextShift = Math.max(0, Math.min(clipTop + inset, limit) - naturalTop);
    if (nextShift !== shift) {
      shift = nextShift;
      header.style.transform = shift ? `translateY(${shift}px) ${originalTransform}`.trim() : originalTransform;
    }
    return naturalTop + shift + bounds.height;
  };
  // Keep the header aligned in the scroll event even when consumers defer row layout.
  for (const container of scrollContainers) container.addEventListener('scroll', update, { passive: true });
  return {
    update,
    reset() {
      for (const container of scrollContainers) container.removeEventListener('scroll', update);
      scrollLink?.reset();
      shift = 0;
      header.style.transform = originalTransform;
    },
  };
}

/**
 * Headless, device-local comparison tray shell. The host owns the selected records,
 * populates `items` and `status`, and toggles visibility (`element.hidden`) as needed.
 */
export function createComparisonTray(doc, {
  label = 'Comparison',
  compareLabel = 'Compare',
  clearLabel = 'Clear',
  onCompare,
  onClear,
} = {}) {
  if (!doc?.createElement || !label || typeof label !== 'string' ||
      !compareLabel || typeof compareLabel !== 'string' ||
      !clearLabel || typeof clearLabel !== 'string' ||
      (onCompare !== undefined && typeof onCompare !== 'function') ||
      (onClear !== undefined && typeof onClear !== 'function')) {
    throw new TypeError('Invalid comparison tray binding');
  }
  let expanded = false;
  const element = doc.createElement('section');
  element.className = 'agentic-comparison-tray';
  element.setAttribute('aria-label', label);
  element.hidden = true;

  const bar = doc.createElement('div');
  bar.className = 'agentic-comparison-tray-bar';

  const status = doc.createElement('p');
  status.className = 'agentic-comparison-tray-status';
  status.setAttribute('role', 'status');

  const items = doc.createElement('div');
  items.className = 'agentic-comparison-tray-items';
  items.setAttribute('role', 'list');

  const actions = doc.createElement('div');
  actions.className = 'agentic-comparison-tray-actions';

  const compareButton = doc.createElement('button');
  compareButton.type = 'button';
  compareButton.className = 'agentic-toolbar-item';
  compareButton.textContent = compareLabel;
  compareButton.setAttribute('aria-expanded', 'false');

  const clearButton = doc.createElement('button');
  clearButton.type = 'button';
  clearButton.className = 'agentic-toolbar-item';
  clearButton.textContent = clearLabel;

  function setExpanded(next) {
    if (typeof next !== 'boolean') throw new TypeError('Comparison tray expanded state must be boolean');
    expanded = next;
    compareButton.setAttribute('aria-expanded', String(expanded));
    if (expanded) element.setAttribute('data-agentic-expanded', 'true');
    else element.removeAttribute?.('data-agentic-expanded');
    return expanded;
  }

  compareButton.addEventListener('click', () => {
    setExpanded(!expanded);
    onCompare?.(expanded);
  });
  clearButton.addEventListener('click', () => {
    setExpanded(false);
    onClear?.();
  });

  actions.append(compareButton, clearButton);
  bar.append(status, actions);
  element.append(bar, items);
  return { element, items, status, compareButton, clearButton, setExpanded };
}
