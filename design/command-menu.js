import { bindDropdownPopup, createMenuOption, createMenuSection, MENU_CLASS_NAME } from './dropdown-menu.js'

let sequence = 0

/** Fill a menu with commands, choices, nested groups and separators. */
function fill(doc, host, items, choose, id) {
  for (const [index, item] of items.entries()) {
    if (item.separator) {
      const line = doc.createElement('li')
      line.className = 'agentic-menu-separator'
      line.setAttribute('role', 'separator')
      host.append(line)
    } else if (item.items) {
      const section = createMenuSection({ id: `${id}-${index}`, label: item.label }, doc)
      fill(doc, section.group, item.items, choose, section.group.id)
      host.append(section.element)
    } else {
      const { checked } = item, { element, button } = createMenuOption({ label: item.label, icon: item.icon, description: item.hint, shortcut: item.shortcut,
        disabled: item.disabled === true, ...checked === undefined ? {} : { role: 'menuitemcheckbox', selected: checked, reserveIndicator: true } }, doc)
      button.addEventListener('click', () => choose(item))
      host.append(element)
    }
  }
}

/**
 * Open one menu of commands under a control, or at a point. It takes the focus and gives it back.
 * Returns a function that closes the menu.
 */
export function openCommandMenu({ anchor, target, point, label, items, onSelect, onClose }) {
  const source = anchor ?? target, doc = source?.ownerDocument
  if (!doc || (!anchor && !point) || !label || !items?.length || typeof onSelect !== 'function') {
    throw new TypeError('A command menu requires an anchor, or a target and a point, with a label, items and a select callback')
  }
  const layer = source.closest('dialog[open]') ?? doc.body, origin = doc.activeElement, menu = doc.createElement('ul')
  menu.id = `agentic-command-menu-${++sequence}`
  menu.className = `${MENU_CLASS_NAME} agentic-menu-popup`
  menu.setAttribute('role', 'menu')
  menu.setAttribute('aria-label', label)
  let place = anchor, closed = false, release = () => {}
  if (!anchor) {
    place = doc.createElement('span')
    place.className = 'agentic-menu-point'
    place.style.left = `${point.x}px`
    place.style.top = `${point.y}px`
    layer.append(place)
  }
  function close(restoreFocus = false) {
    if (closed) return
    closed = true
    release()
    menu.remove()
    if (anchor) anchor.setAttribute('aria-expanded', 'false')
    else place.remove()
    if (restoreFocus) (anchor ?? origin)?.focus?.({ preventScroll: true })
    onClose?.()
  }
  fill(doc, menu, items, item => { close(true); onSelect(item.id, item.value) }, menu.id)
  layer.append(menu)
  anchor?.setAttribute('aria-expanded', 'true')
  release = bindDropdownPopup(place, menu, close, { align: 'start' })
  if (closed) release()
  return close
}

/** Make one button open and close a command menu. `items` may be a function, so the choices are current. */
export function bindMenuButton(button, { label, items, onSelect }) {
  let close = null
  button.setAttribute('aria-haspopup', 'menu')
  button.setAttribute('aria-expanded', 'false')
  button.addEventListener('click', () => {
    if (close) { close(true); return }
    close = openCommandMenu({ anchor: button, label, items: typeof items === 'function' ? items() : items, onSelect, onClose() { close = null } })
  })
}

/**
 * Show a command menu where the browser would show its own: a right click, a long press, Shift with F10 or the menu key.
 * `menuFor(event)` returns `{ label, items, onSelect }`, or nothing to leave the browser's menu.
 */
export function bindContextMenu(root, menuFor) {
  const open = event => {
    const menu = menuFor(event)
    if (!menu) return
    event.preventDefault()
    // A keyboard request carries no pointer position, so it opens under the focused element.
    const box = event.target.getBoundingClientRect(), pointer = event.button === 2 || event.clientX || event.clientY
    openCommandMenu({ ...menu, target: event.target, point: pointer ? { x: event.clientX, y: event.clientY } : { x: box.left, y: box.bottom } })
  }
  root.addEventListener('contextmenu', open)
  return () => root.removeEventListener('contextmenu', open)
}
