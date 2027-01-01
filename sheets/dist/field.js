import { bindRefusal } from './dropdown-menu.js'

/** Shared class names. The native and React fields render the same parts. */
export const FIELD = Object.freeze({
  field: 'agentic-field', label: 'agentic-field-label', note: 'agentic-field-note', value: 'agentic-field-value',
  hint: 'agentic-field-hint', error: 'agentic-field-error', switch: 'agentic-switch',
})
const LABELABLE = 'input, select, textarea, button, meter, output, progress'
const VALUE = 'input, select, textarea'
const watched = new WeakSet(), resets = new WeakMap()
let sequence = 0

/** A reset sends no input event, and changes the values only after its own event ends. */
function watchResets(doc) {
  if (watched.has(doc)) return
  watched.add(doc)
  doc.addEventListener('reset', event => setTimeout(() => {
    for (const field of event.target.querySelectorAll(`.${FIELD.field}`)) resets.get(field)?.()
  }))
}

/**
 * Join one control to its label, hint and error. The control keeps its node, value and listeners.
 * When someone submits a refused value, the browser's own message shows here instead of in a bubble, and clears once
 * the value is valid.
 */
export function createField({ label, control, hint, note, format } = {}, doc = control?.ownerDocument) {
  if (typeof label !== 'string' || !label.trim()) throw new TypeError('A field requires a visible label')
  if (control?.nodeType !== 1 || !doc?.createElement) throw new TypeError('A field requires one control element')
  if (format !== undefined && typeof format !== 'function') throw new TypeError('A field value format must be a function')
  const make = (tag, part, text) => {
    const node = doc.createElement(tag)
    node.className = FIELD[part]
    if (text) node.textContent = text
    return node
  }
  while (!control.id) {
    const id = `agentic-field-${++sequence}`
    if (!doc.getElementById(id)) control.id = id
  }
  const element = make('div', 'field'), labelable = control.matches(LABELABLE)
  const name = make(labelable ? 'label' : 'span', 'label', label)
  // The shared region class gives the native control its look.
  element.classList.add('agentic-form-controls')
  if (labelable) name.htmlFor = control.id
  else {
    name.id = `${control.id}-label`
    control.setAttribute('aria-labelledby', name.id)
  }
  if (note) name.append(' ', make('small', 'note', note))
  const help = hint ? make('p', 'hint', hint) : null, error = make('p', 'error')
  if (help) help.id = `${control.id}-hint`
  error.id = `${control.id}-error`
  error.setAttribute('role', 'alert')
  error.hidden = true

  // A slider or progress bar shows its value beside the label. It already announces that value itself.
  const measured = control.matches('input[type="range"], progress, meter'), range = control.matches('input')
  const output = measured ? make('output', 'value') : null
  if (output) {
    output.htmlFor = control.id
    output.setAttribute('aria-live', 'off')
    if (range) control.classList.add('agentic-slider')
  }
  function refresh() {
    if (!output) return
    const unknown = control.localName === 'progress' && !control.hasAttribute('value')
    output.textContent = unknown ? '' : format ? format(Number(control.value))
      : control.localName === 'progress' ? `${Math.round(control.position * 100)}%` : control.value
    if (range && format) control.setAttribute('aria-valuetext', output.textContent)
  }

  const described = (control.getAttribute('aria-describedby') ?? '').split(/\s+/u).filter(Boolean)
  let native = false
  function setError(message) {
    const text = message == null ? '' : String(message).trim()
    native = false
    error.hidden = !text
    error.textContent = text
    if (text) control.setAttribute('aria-invalid', 'true')
    else control.removeAttribute('aria-invalid')
    const ids = [...text ? [error.id] : [], ...described, ...help ? [help.id] : []]
    if (ids.length) control.setAttribute('aria-describedby', ids.join(' '))
    else control.removeAttribute('aria-describedby')
  }

  // A host may check values at any time, for example to enable a button. Only a submission shows a message.
  bindRefusal(control, (refused, submitted) => {
    if (!submitted) return false
    setError(refused.validationMessage)
    native = true
  })
  const changed = () => {
    refresh()
    const values = control.matches(VALUE) ? [control] : [...control.querySelectorAll(VALUE)]
    if (native && values.every(item => item.validity.valid)) setError(null)
  }
  control.addEventListener('input', changed)
  control.addEventListener('change', changed)

  watchResets(doc)
  resets.set(element, () => {
    if (native) setError(null)
    refresh()
  })
  element.append(name, ...output ? [output] : [], control, ...help ? [help] : [], error)
  setError(null)
  refresh()
  return { element, control, setError, refresh }
}

/** A native checkbox with the switch role, for a setting that applies at once. */
export function createSwitch({ checked = false, disabled = false, onChange } = {}, doc = globalThis.document) {
  if (onChange !== undefined && typeof onChange !== 'function') throw new TypeError('A switch callback must be a function')
  const input = doc.createElement('input')
  input.type = 'checkbox'
  input.className = FIELD.switch
  input.setAttribute('role', 'switch')
  input.checked = checked
  input.disabled = disabled
  if (onChange) input.addEventListener('change', () => onChange(input.checked))
  return input
}
