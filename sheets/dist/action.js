import { createDesignIcon } from './toolbar-icons.js'

/** What an action does. Icon-only controls belong to the toolbar. */
export const ACTION_TONES = Object.freeze(['default', 'primary', 'destructive'])
const guarded = new WeakSet()

/** One labelled button. The label is always visible; an icon only supports it. */
export function createActionButton({ label, icon, tone = 'default', type = 'button', onAction } = {}, doc = globalThis.document) {
  if (typeof label !== 'string' || !label.trim()) throw new TypeError('An action requires a visible label')
  if (!ACTION_TONES.includes(tone)) throw new RangeError(`Unknown action tone: ${tone}`)
  if (!['button', 'submit'].includes(type)) throw new RangeError(`Unknown action type: ${type}`)
  if (onAction !== undefined && typeof onAction !== 'function') throw new TypeError('An action callback must be a function')
  const button = doc.createElement('button'), text = doc.createElement('span')
  button.type = type
  button.className = 'agentic-action'
  button.dataset.tone = tone
  text.textContent = label
  if (icon) button.append(createDesignIcon(icon, doc))
  button.append(text)
  if (onAction) button.addEventListener('click', onAction)
  return button
}

/** Mark work the button started. Its label, size and focus stay, and more presses do nothing until the work ends. */
export function setActionBusy(button, busy) {
  if (button?.localName !== 'button' || !button.classList.contains('agentic-action') || typeof busy !== 'boolean')
    throw new TypeError('A busy state requires an action button and a boolean')
  if (!guarded.has(button)) {
    guarded.add(button)
    button.addEventListener('click', event => {
      if (button.getAttribute('aria-busy') !== 'true') return
      event.preventDefault()
      event.stopImmediatePropagation()
    }, { capture: true })
  }
  for (const name of ['aria-busy', 'aria-disabled']) {
    if (busy) button.setAttribute(name, 'true')
    else button.removeAttribute(name)
  }
  return button
}
