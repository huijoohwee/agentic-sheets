import { createDesignIcon, updatePanelControlGroup } from './toolbar-icons.js';

function tabKeys(root, pages, label) {
  const keys = pages.map(page => page.dataset.panelTab);
  if (!root.id || !label || !pages.length || new Set(keys).size !== pages.length ||
      pages.some(page => !/^[a-z][a-z0-9-]*$/.test(page.dataset.panelTab ?? '') || !page.dataset.panelLabel))
    throw new TypeError('Invalid tab list binding');
  return keys;
}
function element(doc, tag, className) {
  const node = doc.createElement(tag);
  node.className = className;
  return node;
}

/** Hosts own each panel's content. The rail owns ARIA, focus, scrolling and selection. */
export function createTabList(root, { label, activeKey, onChange }) {
  const doc = root.ownerDocument, pages = [...root.children];
  const keys = tabKeys(root, pages, label);
  let selected = activeKey ?? keys[0];
  if (!keys.includes(selected)) throw new RangeError('Unknown initial tab');
  const tabs = new Map();
  function select(key, focus = false) {
    if (!keys.includes(key)) throw new RangeError('Unknown tab');
    const changed = selected !== key;
    selected = key;
    for (const [index, page] of pages.entries()) {
      const active = keys[index] === key;
      const tab = tabs.get(keys[index]);
      tab.setAttribute('aria-selected', String(active));
      tab.tabIndex = active ? 0 : -1;
      page.hidden = !active;
    }
    const tab = tabs.get(key);
    if (focus) tab.focus({ preventScroll: true });
    const box = tab.getBoundingClientRect(), clip = rail.getBoundingClientRect();
    rail.scrollLeft += Math.min(0, box.left - clip.left) + Math.max(0, box.right - clip.right);
    if (changed) onChange?.(key);
  }
  const rail = element(doc, 'nav', 'agentic-floating-panel-tabs');
  rail.setAttribute('role', 'tablist');
  rail.setAttribute('aria-label', label);
  rail.setAttribute('aria-orientation', 'horizontal');
  for (const [i, page] of pages.entries()) {
    const key = keys[i], name = page.dataset.panelLabel;
    page.id ||= root.id + '-' + key;
    const tab = element(doc, 'button', 'agentic-floating-panel-tab');
    tab.type = 'button';
    tab.id = page.id + '-tab';
    tab.dataset.agenticFloatingPanelTabKey = key;
    tab.title = name;
    tab.setAttribute('role', 'tab');
    tab.setAttribute('aria-label', name);
    tab.setAttribute('aria-controls', page.id);
    if (page.dataset.panelIcon) tab.append(createDesignIcon(page.dataset.panelIcon, doc));
    const caption = doc.createElement('span');
    caption.textContent = name;
    tab.append(caption);
    page.setAttribute('role', 'tabpanel');
    page.setAttribute('aria-labelledby', tab.id);
    page.tabIndex = 0;
    tabs.set(key, tab);
    rail.append(tab);
    tab.addEventListener('click', () => select(key, true));
  }
  rail.addEventListener('keydown', event => {
    const index = keys.indexOf(event.target.closest('[role="tab"]')?.dataset.agenticFloatingPanelTabKey);
    if (index < 0) return;
    const next = { Home: 0, End: keys.length - 1, ArrowRight: (index + 1) % keys.length,
      ArrowLeft: (index + keys.length - 1) % keys.length }[event.key];
    if (typeof next !== 'number') return;
    event.preventDefault();
    select(keys[next], true);
  });
  select(selected);
  return { rail, select, get activeKey() { return selected; } };
}

/** Shared Escape guard: ignore IME composition, handled events, hidden roots and Escape inside an open native dialog. */
export function isDismissEscape(event, root) {
  return event.key === 'Escape' && !event.isComposing && !event.defaultPrevented && !root.hidden &&
    !event.composedPath().some(node => node.matches?.('dialog[open]'));
}

/** Mount the native shell around product-owned tab contents. Build its chrome on first open. */
export function mountFloatingPanel(trigger, root, {
  label, tablistLabel = label, activeKey, placement = 'viewport-overlay', selectionTarget, returnFocus = () => trigger.focus(), onChange,
  minimized = false, onMinimizedChange,
}) {
  const doc = root.ownerDocument;
  const pages = [...root.children];
  const keys = tabKeys(root, pages, tablistLabel);
  if (!label || !['flow', 'dock', 'viewport-overlay'].includes(placement) || typeof minimized !== 'boolean' ||
      onMinimizedChange !== undefined && typeof onMinimizedChange !== 'function') throw new TypeError('Invalid FloatingPanel binding');
  let selected = activeKey ?? keys[0], list, dialog, inner, controls, currentMinimized = minimized;
  if (!keys.includes(selected)) throw new RangeError('Unknown initial FloatingPanel tab');
  function updateControls() {
    if (controls) updatePanelControlGroup(controls, { actions: { close, minimize, restore }, minimized: currentMinimized });
  }
  function setMinimized(next, { focusControl = true } = {}) {
    if (typeof next !== 'boolean') throw new TypeError('FloatingPanel minimized state must be boolean');
    const changed = next !== currentMinimized;
    currentMinimized = next;
    if (dialog) {
      if (currentMinimized) dialog.dataset.agenticBasePanelMinimized = 'true';
      else delete dialog.dataset.agenticBasePanelMinimized;
      inner.classList.toggle('agentic-base-floating-panel-expanded', !currentMinimized);
      if (currentMinimized) pages.forEach(page => { page.hidden = true; });
      else list?.select(selected);
      updateControls();
      if (focusControl && !root.hidden) {
        const role = currentMinimized ? 'restore' : 'minimize';
        [...controls.children].find(button => button.dataset.agenticPanelControl === role)?.focus?.({ preventScroll: true });
      }
    }
    if (changed) onMinimizedChange?.(currentMinimized);
    return currentMinimized;
  }
  function minimize() { return setMinimized(true); }
  function restore() { return setMinimized(false); }
  function select(key, focus = false) {
    if (!keys.includes(key)) throw new RangeError('Unknown FloatingPanel tab');
    const changed = key !== selected;
    selected = key;
    list?.select(key, focus);
    if (currentMinimized) pages.forEach(page => { page.hidden = true; });
    if (changed && !root.hidden) onChange?.({ open: true, key });
  }
  function build() {
    dialog = element(doc, 'aside', 'agentic-base-floating-panel agentic-form-controls');
    if (selectionTarget) dialog.dataset.selectionTarget = selectionTarget;
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'false');
    dialog.setAttribute('aria-label', label);
    if (currentMinimized) dialog.dataset.agenticBasePanelMinimized = 'true';
    inner = element(doc, 'section', `agentic-base-floating-panel-inner${currentMinimized ? '' : ' agentic-base-floating-panel-expanded'}`);
    const header = element(doc, 'header', 'agentic-panel-header agentic-base-floating-panel-header');
    list = createTabList(root, { label: tablistLabel, activeKey: selected, onChange: key => select(key) });
    for (const page of pages) page.classList.add('agentic-floating-panel-body');
    controls = element(doc, 'section', 'agentic-panel-control-group');
    controls.setAttribute('role', 'group');
    controls.setAttribute('aria-label', 'Panel controls');
    updatePanelControlGroup(controls, { actions: { close } });
    updateControls();
    header.append(list.rail, controls);
    if (currentMinimized) pages.forEach(page => { page.hidden = true; });
    inner.append(header, ...pages);
    dialog.append(inner);
    root.replaceChildren(dialog);
  }
  function open(key = activeKey ?? selected, { focus = true } = {}) {
    if (!keys.includes(key)) throw new RangeError('Unknown FloatingPanel tab');
    if (!list) build();
    const wasHidden = root.hidden;
    root.hidden = false;
    // A newly opened panel emits just the open transition, even when it targets a different tab.
    if (wasHidden) selected = key;
    select(key, focus);
    trigger.setAttribute('aria-expanded', 'true');
    if (wasHidden) onChange?.({ open: true, key });
  }
  function close(restoreFocus = true) {
    if (root.hidden) return;
    root.hidden = true;
    trigger.setAttribute('aria-expanded', 'false');
    onChange?.({ open: false, key: selected });
    if (restoreFocus) returnFocus();
  }
  function escape(event) {
    if (!isDismissEscape(event, root)) return;
    event.preventDefault();
    event.stopPropagation();
    close();
  }
  root.hidden = true;
  root.classList.add('agentic-base-floating-panel-root');
  root.dataset.agenticFloatingPanelPlacement = placement;
  trigger.setAttribute('aria-controls', root.id);
  trigger.setAttribute('aria-expanded', 'false');
  trigger.setAttribute('aria-haspopup', 'dialog');
  trigger.addEventListener('click', () => root.hidden ? open() : close());
  root.addEventListener('keydown', escape);
  trigger.addEventListener('keydown', escape);
  return { open, close, select, setMinimized, minimize, restore,
    get activeKey() { return selected; }, get isOpen() { return !root.hidden; }, get isMinimized() { return currentMinimized; } };
}
