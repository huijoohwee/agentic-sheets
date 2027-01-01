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

/**
 * Plays the clips of a picture grid while they are in view: muted, looping and on by default. A clip is `<video data-agentic-preview>`
 * above its still picture, with its address in data-src, so nothing is fetched before it is seen. Clips start paused when a
 * person prefers less motion. Give the grid a control that calls setPlaying, because these clips do not stop by themselves.
 */
export function bindCollectionPreviews(collection, { onChange } = {}) {
  const view = collection.ownerDocument.defaultView;
  const still = view.matchMedia('(prefers-reduced-motion: reduce)');
  const clips = new Set(), seen = new Set();
  let playing = !still.matches, chosen = false;

  function apply(clip) {
    if (!playing || !seen.has(clip)) { clip.pause(); return; }
    if (!clip.getAttribute('src')) clip.src = clip.dataset.src;
    // A browser that refuses to start a clip leaves the still picture in place.
    clip.play()?.catch(() => {});
  }
  const ready = event => { event.currentTarget.dataset.agenticPreview = 'ready'; };
  const failed = event => { const clip = event.currentTarget; if (clip.getAttribute('src')) { release(clip); clip.remove(); onChange?.(state()); } };
  const observer = new view.IntersectionObserver(entries => {
    for (const { target, isIntersecting } of entries) {
      if (isIntersecting) seen.add(target); else seen.delete(target);
      if (clips.has(target)) apply(target);
    }
  }, { threshold: 0.25 });
  function release(clip) {
    observer.unobserve(clip); clips.delete(clip); seen.delete(clip); clip.pause();
    clip.removeEventListener('playing', ready); clip.removeEventListener('error', failed);
  }
  const state = () => ({ playing, count: clips.size });
  function setPlaying(next) {
    if (typeof next !== 'boolean') throw new TypeError('Preview playback must be boolean');
    chosen = true; playing = next;
    for (const clip of clips) apply(clip);
    onChange?.(state());
  }
  // A person's own choice outlives a later change of the system setting.
  const motion = () => { if (chosen) return; playing = !still.matches; for (const clip of clips) apply(clip); onChange?.(state()); };
  still.addEventListener('change', motion);
  /** Call after the entries change. */
  function update() {
    const present = new Set(collection.querySelectorAll('.agentic-collection-preview > video[data-agentic-preview]'));
    for (const clip of [...clips]) if (!present.has(clip)) release(clip);
    for (const clip of present) if (!clips.has(clip)) {
      Object.assign(clip, { muted: true, defaultMuted: true, loop: true, playsInline: true, preload: 'none', disablePictureInPicture: true, disableRemotePlayback: true, tabIndex: -1 });
      clip.setAttribute('aria-hidden', 'true');
      clip.addEventListener('playing', ready); clip.addEventListener('error', failed);
      clips.add(clip); observer.observe(clip);
    }
    onChange?.(state());
    return state();
  }
  update();
  return {
    update, setPlaying, get playing() { return playing; }, get count() { return clips.size; },
    destroy() { still.removeEventListener('change', motion); for (const clip of [...clips]) release(clip); observer.disconnect(); },
  };
}

const HOST_GEOMETRY = /(?:^|;)\s*(--agentic-collection-[\w-]+|display|grid(?:-(?:template|auto)[\w-]*)?|(?:(?:row|column)-)?gap|columns|aspect-ratio|object-fit|padding[\w-]*|border[\w-]*|filter|opacity)\s*:/gu;
/** Lists what a host stylesheet changes about the shared collection. A host check expects an empty list, so no second grid can start. */
export function collectionStyleConflicts(css) {
  const found = [];
  for (const [, selector, body] of css.replace(/\/\*[\s\S]*?\*\//gu, '').matchAll(/([^{}]+)\{([^{}]*)\}/gu)) {
    const owned = /\.agentic-collection(?![\w-]*(?:toolbar|scrollport))|\[data-(?:layout|content|emphasis)\b/u.test(selector);
    for (const [, property] of body.matchAll(HOST_GEOMETRY)) if (owned || property.startsWith('--')) found.push(`${selector.trim()} sets ${property}`);
  }
  return found;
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

const FROZEN = 'data-agentic-table-frozen';
const FROZEN_OFFSETS = ['--agentic-table-frozen-inline', '--agentic-table-frozen-block'];

/**
 * Keep a table's leading rows and columns in view while its frame scrolls. Column headings and row headings stay pinned
 * with them. An axis is released while its pinned part would cover most of the frame, so a small screen can still scroll.
 */
export function createFrozenPanes(table) {
  const frame = table?.closest?.('.agentic-table-frame'), view = table?.ownerDocument.defaultView, header = table?.tHead, body = table?.tBodies[0];
  if (!frame || !view || !header?.rows.length || !body) throw new TypeError('Frozen panes require a framed table with headings');
  const MAX_SHARE = 0.6, marked = new Map();
  let wanted = { rows: 0, columns: 0 }, pinned = { rows: 0, columns: 0 };

  function release() {
    for (const [cell, original] of marked) {
      if (original === null) cell.removeAttribute(FROZEN); else cell.setAttribute(FROZEN, original);
      for (const property of FROZEN_OFFSETS) cell.style.removeProperty(property);
    }
    marked.clear();
  }
  function layout() {
    release();
    const headings = [...header.rows[0].cells].filter(cell => !cell.hidden), lead = headings.filter(cell => cell.hasAttribute(FROZEN)).length;
    const rtl = view.getComputedStyle(table).direction === 'rtl', bounds = table.getBoundingClientRect();
    // Offsets come from the table's own box, since a selected or pinned cell has another offset parent.
    const startOf = cell => { const box = cell.getBoundingClientRect(); return rtl ? bounds.right - box.right : box.left - bounds.left; };
    const edgeOf = index => headings.slice(0, index + 1).reduce((sum, cell) => sum + cell.getBoundingClientRect().width, 0);
    const columns = Math.min(wanted.columns, headings.length - lead), inlineEdge = edgeOf(lead + columns - 1);
    const rows = [...body.rows].slice(0, wanted.rows), headingHeight = header.offsetHeight;
    const blockEdge = headingHeight + rows.reduce((sum, row) => sum + row.offsetHeight, 0);
    pinned = {
      columns: columns && inlineEdge <= frame.clientWidth * MAX_SHARE ? columns : 0,
      rows: rows.length && blockEdge <= frame.clientHeight * MAX_SHARE ? rows.length : 0,
    };
    // Read every position before writing one, so a large table is measured once.
    const plan = [];
    let block = headingHeight;
    const mark = (cell, inRow) => {
      const heading = cell.getAttribute(FROZEN) === 'start', start = heading ? 0 : startOf(cell);
      const inColumn = heading || (pinned.columns > 0 && start + cell.offsetWidth <= inlineEdge + 1);
      if (cell.hidden || (!inRow && (heading || !inColumn))) return;
      plan.push([cell, inRow ? inColumn ? 'both' : 'block' : 'start', inColumn ? start : null, inRow ? block : null]);
    };
    if (pinned.columns) for (const cell of headings) mark(cell, false);
    [...body.rows].forEach((row, index) => {
      const inRow = index < pinned.rows;
      if (inRow || pinned.columns) for (const cell of row.cells) {
        if (!inRow && !cell.hidden && startOf(cell) >= inlineEdge) break;
        mark(cell, inRow);
      }
      if (inRow) block += row.offsetHeight;
    });
    for (const [cell, value, inline, blockStart] of plan) {
      marked.set(cell, cell.getAttribute(FROZEN));
      cell.setAttribute(FROZEN, value);
      if (inline !== null) cell.style.setProperty(FROZEN_OFFSETS[0], `${inline}px`);
      if (blockStart !== null) cell.style.setProperty(FROZEN_OFFSETS[1], `${blockStart}px`);
    }
    // Moving focus must not leave a cell underneath the pinned part.
    frame.style.scrollPaddingInlineStart = `${pinned.columns ? inlineEdge : edgeOf(lead - 1)}px`;
    frame.style.scrollPaddingBlockStart = `${pinned.rows ? blockEdge : headingHeight}px`;
    return { ...pinned };
  }
  const observer = typeof view.ResizeObserver === 'function' ? new view.ResizeObserver(() => { if (wanted.rows || wanted.columns) layout(); }) : null;
  observer?.observe(frame); observer?.observe(table);
  return {
    /** Returns the rows and columns that are pinned now. Call again after the table's cells are replaced. */
    update({ rows = 0, columns = 0 } = {}) {
      if (![rows, columns].every(count => Number.isInteger(count) && count >= 0)) throw new TypeError('Frozen rows and columns must be counts');
      wanted = { rows, columns };
      return layout();
    },
    destroy() {
      observer?.disconnect(); release();
      frame.style.removeProperty('scroll-padding-inline-start'); frame.style.removeProperty('scroll-padding-block-start');
    },
  };
}

/**
 * One draggable edge. Columns and rows share its drag, keyboard and reset behaviour and differ only in direction.
 * `size` is the current width or height in pixels.
 */
function createResizeHandle(doc, axis, { label, size, min, max, step = 16, tabIndex = 0, onPreview, onCommit, onReset }) {
  if (!label || typeof label !== 'string' || ![size, min, max, step].every(Number.isFinite) || min > max
    || typeof onPreview !== 'function' || typeof onCommit !== 'function') throw new TypeError(`Invalid ${axis} resize binding`);
  const element = doc.createElement('button'), column = axis === 'column', [less, more] = column ? ['ArrowLeft', 'ArrowRight'] : ['ArrowUp', 'ArrowDown'];
  element.type = 'button'; element.className = `agentic-${axis}-resize-handle`; element.tabIndex = tabIndex;
  element.setAttribute('role', 'separator'); element.setAttribute('aria-orientation', column ? 'vertical' : 'horizontal'); element.setAttribute('aria-label', label);
  element.setAttribute('aria-valuemin', String(min)); element.setAttribute('aria-valuemax', String(max));
  let current, drag = null;
  const setSize = value => { current = Math.round(Math.max(min, Math.min(max, value))); element.setAttribute('aria-valuenow', String(current)); return current; };
  const sign = () => column && doc.defaultView.getComputedStyle(element).direction === 'rtl' ? -1 : 1, at = event => column ? event.clientX : event.clientY;
  setSize(size);
  element.addEventListener('pointerdown', event => {
    if (event.button !== 0) return;
    event.preventDefault(); event.stopPropagation();
    drag = { from: at(event), size: current, sign: sign() };
    element.setPointerCapture(event.pointerId); element.setAttribute('data-agentic-resizing', '');
  });
  element.addEventListener('pointermove', event => { if (drag) onPreview(setSize(drag.size + (at(event) - drag.from) * drag.sign)); });
  const finish = commit => {
    if (!drag) return;
    const before = drag.size; drag = null; element.removeAttribute('data-agentic-resizing');
    if (!commit) onPreview(setSize(before)); else if (current !== before) onCommit(current);
  };
  element.addEventListener('pointerup', () => finish(true));
  element.addEventListener('pointercancel', () => finish(false));
  element.addEventListener('keydown', event => {
    if (event.key === 'Escape' && drag) { event.preventDefault(); event.stopPropagation(); finish(false); return; }
    if (event.key !== less && event.key !== more) return;
    event.preventDefault(); event.stopPropagation();
    onCommit(setSize(current + (event.key === more ? step : -step) * sign()));
  });
  element.addEventListener('dblclick', event => { event.stopPropagation(); onReset?.(); });
  // A click on the edge must not also activate the heading it sits on.
  element.addEventListener('click', event => event.stopPropagation());
  // A host that paints late sends back an older size during a drag. The pointer wins until it is released.
  return { element, setSize: value => drag ? current : setSize(value), destroy() { drag = null; element.remove(); } };
}
/** A column edge that resizes by pointer or arrow keys. The host owns the width, and `onReset` handles a double-click. */
export function createColumnResizeHandle(doc, { width, min = 48, max = 640, ...options }) {
  const { element, setSize, destroy } = createResizeHandle(doc, 'column', { ...options, size: width, min, max });
  return { element, setWidth: setSize, destroy };
}
/** The edge under a row heading. It works like a column edge, with Up and Down. */
export function createRowResizeHandle(doc, { height, min = 16, max = 400, step = 4, ...options }) {
  const { element, setSize, destroy } = createResizeHandle(doc, 'row', { ...options, size: height, min, max, step });
  return { element, setHeight: setSize, destroy };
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
