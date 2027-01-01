import { createDesignIcon } from './toolbar-icons.js'

/**
 * The square at the end corner of a selected range. Dragging it reports pointer positions, and the host decides which
 * cells they reach. A double press fills as far as the neighbouring data. The keyboard fills through the host's own keys.
 */
export function createFillHandle(doc, { label, onStart, onMove, onCommit, onCancel, onDouble }) {
  if (!label || typeof onMove !== 'function' || typeof onCommit !== 'function') throw new TypeError('A fill handle requires a label with move and commit callbacks')
  const element = doc.createElement('span')
  element.className = 'agentic-fill-handle'
  element.title = label
  element.setAttribute('aria-hidden', 'true')
  let dragging = false
  const at = event => ({ x: event.clientX, y: event.clientY })
  const finish = (event, commit) => {
    if (!dragging) return
    dragging = false
    element.removeAttribute('data-agentic-filling')
    doc.removeEventListener('keydown', escape, true)
    if (commit) onCommit(at(event)); else onCancel?.()
  }
  function escape(event) {
    if (event.key !== 'Escape') return
    event.preventDefault()
    event.stopPropagation()
    finish(event, false)
  }
  element.addEventListener('pointerdown', event => {
    if (event.button !== 0) return
    event.preventDefault()
    event.stopPropagation()
    dragging = true
    element.setPointerCapture(event.pointerId)
    element.setAttribute('data-agentic-filling', '')
    doc.addEventListener('keydown', escape, true)
    onStart?.()
  })
  element.addEventListener('pointermove', event => { if (dragging) onMove(at(event)) })
  element.addEventListener('pointerup', event => finish(event, true))
  element.addEventListener('pointercancel', event => finish(event, false))
  // The press belongs to the handle, so the cell below neither moves the selection nor starts editing.
  for (const name of ['mousedown', 'click']) element.addEventListener(name, event => { event.preventDefault(); event.stopPropagation() })
  element.addEventListener('dblclick', event => { event.preventDefault(); event.stopPropagation(); onDouble?.() })
  return element
}

/** The button in a column's first cell that opens its sort and filter choices. `active` marks a column that hides rows. */
export function createFilterButton(doc, { label, active = false }) {
  if (!label) throw new TypeError('A filter button requires a label')
  const button = doc.createElement('button')
  button.type = 'button'
  button.className = 'agentic-toolbar-item agentic-grid-filter'
  button.title = active ? `${label} (filtered)` : label
  button.setAttribute('aria-label', button.title)
  button.toggleAttribute('data-active', active)
  button.append(createDesignIcon(active ? 'Funnel' : 'ChevronDown', doc))
  for (const name of ['mousedown', 'click']) button.addEventListener(name, event => event.stopPropagation())
  return button
}
