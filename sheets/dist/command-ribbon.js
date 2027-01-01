import { openColorPopover } from './color.js'
import { bindMenuButton } from './command-menu.js'
import { createTabList } from './floating-panel.js'
import { createDesignIcon } from './toolbar-icons.js'

const KINDS = new Set(['button', 'toggle', 'menu', 'split', 'color', 'select', 'check'])
const MOVES = { ArrowRight: 1, ArrowDown: 1, ArrowLeft: -1, ArrowUp: -1 }

function make(doc, tag, className, text) {
  const node = doc.createElement(tag)
  if (className) node.className = className
  if (text !== undefined) node.textContent = text
  return node
}

/** One control. `parts` are the elements that a state update reaches. */
function createControl(doc, item, run) {
  const kind = item.kind ?? 'button'
  if (!KINDS.has(kind) || !item.id || !item.label) throw new TypeError('A ribbon control requires a known kind, an id and a label')
  if (kind === 'select') {
    const select = make(doc, 'select', 'agentic-form-control agentic-ribbon-select')
    select.setAttribute('aria-label', item.label)
    select.dataset.ribbonWidth = item.width ?? 'medium'
    for (const option of item.options) {
      const entry = make(doc, 'option', '', option.label)
      entry.value = option.value
      if (option.hidden) entry.hidden = true
      select.append(entry)
    }
    select.addEventListener('change', () => run(item.id, select.value, select))
    return { element: select, parts: { main: select } }
  }
  if (kind === 'check') {
    const label = make(doc, 'label', 'agentic-ribbon-check'), input = make(doc, 'input')
    input.type = 'checkbox'
    input.addEventListener('change', () => run(item.id, input.checked, input))
    label.append(input, item.label)
    return { element: label, parts: { main: input } }
  }
  const button = make(doc, 'button', 'agentic-toolbar-item agentic-ribbon-button'), size = item.size ?? 'small'
  button.type = 'button'
  button.dataset.ribbonSize = size
  button.title = item.shortcut ? `${item.label} (${item.shortcut})` : item.label
  if (item.icon) button.append(createDesignIcon(item.icon, doc))
  if (size === 'icon') button.setAttribute('aria-label', item.label)
  else button.append(make(doc, 'span', 'agentic-ribbon-caption', item.caption ?? item.label))
  if (kind === 'toggle') button.setAttribute('aria-pressed', 'false')
  const arrow = () => { const icon = createDesignIcon('ChevronDown', doc); icon.classList.add('agentic-icon-compact'); return icon }
  const opens = target => bindMenuButton(target, { label: item.label, items: item.items, onSelect: (id, value) => run(id, value, target) })
  if (kind === 'menu') { button.append(arrow()); opens(button); return { element: button, parts: { main: button } } }
  const color = kind === 'color'
  button.addEventListener('click', () => run(item.id, color ? button.dataset.ribbonColor : kind === 'toggle' ? button.getAttribute('aria-pressed') !== 'true' : undefined, button))
  if (kind !== 'split' && !color) return { element: button, parts: { main: button } }
  const more = make(doc, 'button', 'agentic-toolbar-item agentic-ribbon-more'), pair = make(doc, 'span', 'agentic-ribbon-split')
  more.type = 'button'
  more.title = `${item.label} choices`
  more.setAttribute('aria-label', more.title)
  more.append(arrow())
  if (!color) opens(more)
  else {
    // A ready-made color applies at once. A mixed one applies when the palette closes, so it is one edit and not many.
    let popover = null, mixed = null
    more.setAttribute('aria-haspopup', 'dialog')
    more.setAttribute('aria-expanded', 'false')
    more.addEventListener('click', () => {
      if (popover) { popover.close(true); return }
      popover = openColorPopover({ anchor: more, label: item.label, value: button.dataset.ribbonColor, swatches: item.swatches, closeOnSwatch: true,
        actions: item.clearLabel ? [{ label: item.clearLabel, run: () => run(item.id, null, more) }] : [], onValueChange(next) { mixed = next },
        onClose() { popover = null; const next = mixed; mixed = null; if (next) run(item.id, next, more) } })
    })
  }
  pair.dataset.ribbonSize = size
  pair.append(button, more)
  return { element: pair, parts: { main: button, more } }
}

/** One tab stop for a tab's controls. Arrow keys move between them, and Home and End reach the edges. */
function bindRoving(panel) {
  const stops = () => [...panel.querySelectorAll('button, select, input')].filter(node => !node.disabled && node.getClientRects().length)
  function settle(current) {
    const all = [...panel.querySelectorAll('button, select, input')], active = current ?? all.find(node => node.tabIndex === 0 && !node.disabled) ?? all.find(node => !node.disabled)
    for (const node of all) node.tabIndex = node === active ? 0 : -1
  }
  panel.addEventListener('focusin', event => { if (event.target.matches('button, select, input')) settle(event.target) })
  panel.addEventListener('keydown', event => {
    if (event.defaultPrevented || event.ctrlKey || event.metaKey || event.altKey || !event.target.matches('button, select, input')) return
    // A field and a list keep the keys that change them.
    const own = event.target.matches('select') ? ['ArrowUp', 'ArrowDown'] : event.target.matches('input:not([type="checkbox"])') ? [...Object.keys(MOVES), 'Home', 'End'] : []
    if (own.includes(event.key)) return
    const list = stops(), at = list.indexOf(event.target)
    const next = event.key === 'Home' ? 0 : event.key === 'End' ? list.length - 1 : MOVES[event.key] ? (at + MOVES[event.key] + list.length) % list.length : -1
    if (next < 0 || !list[next]) return
    event.preventDefault()
    list[next].focus()
  })
  return settle
}

/**
 * A tabbed ribbon of commands. Tabs hold groups, and a group holds large controls or stacks of small rows.
 * A tab may hold the host's own `content` instead, such as the actions for a whole file.
 * The host keeps all state: `onCommand(id, value, control)` reports a press, and `update` shows the result.
 */
export function mountCommandRibbon(host, { label, tabs, activeKey, collapsed = false, onCommand, onTabChange, onCollapsedChange }) {
  const doc = host?.ownerDocument
  if (!doc || !host.id || !label || !tabs?.length || typeof onCommand !== 'function') throw new TypeError('A ribbon requires a host with an id, a label, tabs and a command callback')
  const controls = new Map(), pages = make(doc, 'div', 'agentic-ribbon-pages'), settle = []
  pages.id = `${host.id}-pages`
  for (const tab of tabs) {
    const page = make(doc, 'section', 'agentic-ribbon-page')
    page.dataset.panelTab = tab.key
    page.dataset.panelLabel = tab.label
    if (tab.content) page.append(tab.content)
    for (const group of tab.groups ?? []) {
      const section = make(doc, 'section', 'agentic-ribbon-group'), body = make(doc, 'div', 'agentic-ribbon-group-body')
      section.setAttribute('role', 'group')
      section.setAttribute('aria-label', group.label)
      const add = item => {
        const control = createControl(doc, item, (id, value, source) => onCommand(id, value, source))
        if (controls.has(item.id)) throw new RangeError(`Duplicate ribbon control: ${item.id}`)
        controls.set(item.id, control.parts)
        return control.element
      }
      for (const column of group.columns) {
        if (!Array.isArray(column)) { body.append(add(column)); continue }
        const stack = make(doc, 'div', 'agentic-ribbon-stack')
        for (const row of column) {
          const line = make(doc, 'div', 'agentic-ribbon-row')
          line.append(...[row].flat().map(add))
          stack.append(line)
        }
        body.append(stack)
      }
      const name = make(doc, 'span', 'agentic-ribbon-group-label', group.label)
      name.setAttribute('aria-hidden', 'true')
      section.append(body, name)
      page.append(section)
    }
    // Content that the host brings keeps its own tab stops.
    if (!tab.content) settle.push(bindRoving(page))
    pages.append(page)
  }
  host.classList.add('agentic-ribbon')
  host.setAttribute('role', 'region')
  host.setAttribute('aria-label', label)
  const header = make(doc, 'header', 'agentic-ribbon-header'), fold = make(doc, 'button', 'agentic-toolbar-item agentic-ribbon-fold')
  fold.type = 'button'
  fold.dataset.iconOnly = ''
  fold.append(createDesignIcon('ChevronDown', doc))
  fold.setAttribute('aria-controls', pages.id)
  host.replaceChildren(header, pages)
  const list = createTabList(pages, { label: `${label} tabs`, activeKey, onChange: key => onTabChange?.(key) })
  for (const page of pages.children) page.removeAttribute('tabindex')
  let folded = null
  function setCollapsed(value, notify = true) {
    const changed = folded !== value
    folded = value
    host.toggleAttribute('data-collapsed', value)
    pages.hidden = value
    fold.setAttribute('aria-expanded', String(!value))
    fold.title = value ? 'Show the ribbon' : 'Hide the ribbon'
    fold.setAttribute('aria-label', fold.title)
    if (changed && notify) onCollapsedChange?.(value)
  }
  fold.addEventListener('click', () => setCollapsed(!folded))
  // A tab always shows its commands, and a double press gives the space back.
  list.rail.addEventListener('click', event => { if (event.target.closest('[role="tab"]') && folded) setCollapsed(false) })
  list.rail.addEventListener('dblclick', event => { if (event.target.closest('[role="tab"]')) setCollapsed(!folded) })
  header.append(list.rail, fold)
  setCollapsed(collapsed, false)
  for (const run of settle) run()
  return {
    element: host,
    get activeKey() { return list.activeKey },
    get collapsed() { return folded },
    select: (key, focus) => list.select(key, focus),
    setCollapsed,
    /** `state` maps a control id to any of `disabled`, `pressed`, `checked`, `value` and `color`. */
    update(state) {
      for (const [id, next] of Object.entries(state)) {
        const parts = controls.get(id)
        if (!parts) throw new RangeError(`Unknown ribbon control: ${id}`)
        const { main, more } = parts
        if (next.disabled !== undefined) for (const node of [main, more]) if (node) node.disabled = next.disabled
        if (next.pressed !== undefined) main.setAttribute('aria-pressed', String(next.pressed))
        if (next.checked !== undefined) main.checked = next.checked
        if (next.value !== undefined && main.value !== next.value) main.value = next.value
        if (next.color !== undefined) { main.dataset.ribbonColor = next.color; main.style.setProperty('--agentic-ribbon-color', next.color) }
      }
      for (const run of settle) run()
    },
  }
}
