import { createDisclosureChevron } from './toolbar-icons.js'

export { createDisclosureChevron } from './toolbar-icons.js'

/** Canonical section mechanics. Hosts own content, persistence and available geometry. */
const PANEL_HEADING_PX = Object.freeze({
  chrome: Object.freeze([0, 36, 30, 24, 20, 18, 16]),
  presentation: Object.freeze([0, 48, 36, 30, 24, 20, 18]),
})

/** Pixel size of the shared chrome heading. Matches the CSS token fallbacks at a 16px root. */
export function panelHeadingFontSizePx(depth, presentation = false) {
  const level = Math.min(6, Math.max(1, Math.floor(Number(depth) || 1)))
  return (presentation ? PANEL_HEADING_PX.presentation : PANEL_HEADING_PX.chrome)[level]
}

export const PANEL_SECTION = Object.freeze({
  section: 'agentic-panel-section', header: 'agentic-panel-section-header',
  title: 'agentic-panel-section-title', actions: 'agentic-panel-section-actions',
  body: 'agentic-panel-section-body', content: 'agentic-panel-section-content', description: 'agentic-panel-section-description', scroll: 'agentic-panel-scroll-region',
  defaultCollapsed: true, expand: 'Expand section', collapse: 'Collapse section',
  expandAll: 'Expand All', collapseAll: 'Collapse All',
})

export function createPanelSectionsAction(doc, onToggle) {
  if (typeof onToggle !== 'function') throw new TypeError('A section action is required')
  const button = doc.createElement('button'), icon = createDisclosureChevron(doc, false, 'down', true)
  button.type = 'button'
  button.className = 'agentic-toolbar-item agentic-panel-expand-collapse-all'
  button.dataset.iconOnly = ''
  button.append(icon)
  button.addEventListener('click', onToggle)
  function setExpanded(expanded) {
    if (typeof expanded !== 'boolean') throw new TypeError('Expansion state must be boolean')
    const label = expanded ? PANEL_SECTION.collapseAll : PANEL_SECTION.expandAll
    button.title = label
    button.setAttribute('aria-label', label)
    button.dataset.collapsed = String(!expanded)
    icon.dataset.expanded = String(expanded)
  }
  setExpanded(false)
  return { button, setExpanded }
}

/** Restore focus before hiding content, without stealing focus from another section. */
export function recoverSectionFocus(body, trigger) {
  if (body?.contains(body.ownerDocument.activeElement)) trigger?.focus({ preventScroll: true })
}

export function isSectionGroupCollapsed(keys, collapsedKeys) {
  return keys.length > 0 && keys.every(key => collapsedKeys.has(key))
}
export function updateSectionGroup(previous, key, collapsed) {
  if (previous.has(key) === collapsed) return previous
  const next = new Set(previous)
  if (collapsed) next.add(key)
  else next.delete(key)
  return next
}

/** A native disclosure keeps the summary as the sole keyboard target and exposes a document heading. */
export function createPanelSectionSummary(doc, label, level = 3) {
  if (!Number.isInteger(level) || level < 1 || level > 6) throw new RangeError('Invalid section heading level')
  const summary = doc.createElement('summary')
  summary.className = PANEL_SECTION.header + ' agentic-panel-disclosure-summary'
  const heading = doc.createElement('h' + level)
  heading.className = PANEL_SECTION.title + ' agentic-panel-section-toggle'
  const text = doc.createElement('span')
  text.append(label)
  heading.append(text, createDisclosureChevron(doc))
  summary.append(heading)
  return summary
}

export function setPanelSectionExpanded(section, expanded) {
  if (section?.localName !== 'details' || typeof expanded !== 'boolean')
    throw new TypeError('A details section and boolean expansion state are required')
  const trigger = section.querySelector(':scope > summary')
  if (!trigger) throw new TypeError('A panel section requires a direct summary')
  if (!expanded && section.contains(section.ownerDocument.activeElement)
    && !trigger.contains(section.ownerDocument.activeElement)) trigger.focus({ preventScroll: true })
  if (section.open !== expanded) section.open = expanded
}

const installations = new WeakMap()
/** Enhance opted-in native details, retaining their nodes, events, values and native keys. */
export function installPanelSections(root = globalThis.document) {
  if (!root?.querySelectorAll || !root.addEventListener) throw new TypeError('A DOM root is required')
  if (installations.has(root)) return installations.get(root)
  const selector = 'details[data-agentic-section]'
  const prepare = section => {
    const summary = section.querySelector(':scope > summary')
    if (!summary) throw new TypeError('A panel section requires a direct summary')
    section.classList.add(PANEL_SECTION.section)
    summary.classList.add(PANEL_SECTION.header)
    summary.dataset.agenticSticky = section.dataset.agenticSticky === 'false' ? 'false' : 'true'
  }
  const refresh = () => {
    if (root.matches?.(selector)) prepare(root)
    root.querySelectorAll(selector).forEach(prepare)
  }
  const toggle = event => {
    const section = event.target
    if (!section.matches?.(selector) || section.open) return
    const summary = section.querySelector(':scope > summary')
    if (section.contains(section.ownerDocument.activeElement) && !summary.contains(section.ownerDocument.activeElement))
      summary.focus({ preventScroll: true })
  }
  const action = event => {
    const button = event.target.closest?.('[data-agentic-sections-action]')
    if (!button || !root.contains(button)) return
    const target = button.getAttribute('aria-controls')
    const group = target && (root.ownerDocument ?? root).getElementById(target)
    if (!group || !root.contains(group)) throw new TypeError('Section actions require a local aria-controls group')
    const sections = [...group.querySelectorAll(selector)]
    const command = button.dataset.agenticSectionsAction
    if (!['expand', 'collapse', 'toggle'].includes(command)) throw new TypeError('Unknown section action')
    const expanded = command === 'expand' || command === 'toggle' && sections.every(section => !section.open)
    sections.forEach(section => setPanelSectionExpanded(section, expanded))
  }
  refresh()
  root.addEventListener('toggle', toggle, true)
  root.addEventListener('click', action)
  const Observer = (root.ownerDocument ?? root).defaultView?.MutationObserver
  const observer = Observer && new Observer(refresh)
  observer?.observe(root, { childList: true, subtree: true })
  let active = true
  const dispose = () => {
    if (!active) return
    active = false
    observer?.disconnect()
    root.removeEventListener('toggle', toggle, true)
    root.removeEventListener('click', action)
    installations.delete(root)
  }
  installations.set(root, dispose)
  return dispose
}
