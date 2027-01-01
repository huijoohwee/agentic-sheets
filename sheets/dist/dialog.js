import { createActionButton, setActionBusy } from './action.js'
import { bindDialog, DIALOG } from './dialog-shell.js'
import { createField, createSwitch } from './field.js'
import { createPanelControlButton, updatePanelControlButton } from './toolbar-icons.js'

let sequence = 0

/**
 * Open one native modal dialog. `actions` are action button options; each closes the dialog unless its callback returns
 * false. `onClose` runs once, and the browser returns the focus to the control that opened it.
 */
export function openDialog({ title, content, actions = [], size, onClose } = {}, doc = globalThis.document) {
  if (typeof title !== 'string' || !title.trim() || !content) throw new TypeError('A dialog requires a title and content')
  const part = (tag, name) => { const node = doc.createElement(tag); node.className = DIALOG[name]; return node }
  const element = part('dialog', 'shell'), header = part('header', 'header'), heading = part('h2', 'title'), body = part('section', 'content'), footer = part('footer', 'footer')
  heading.id = `agentic-dialog-${++sequence}`
  heading.textContent = title
  element.setAttribute('aria-labelledby', heading.id)
  const dialog = bindDialog(element, { size, onClose() { element.remove(); onClose?.() } }), { close } = dialog
  header.append(heading, updatePanelControlButton(createPanelControlButton('close', doc), 'close', { action: close }))
  body.append(...[content].flat())
  const buttons = actions.map(({ onAction, ...options }) => createActionButton({ ...options, onAction: event => { if (onAction?.(event) !== false) close() } }, doc))
  footer.append(...buttons)
  element.append(header, body, ...buttons.length ? [footer] : [])
  // Keys and presses inside belong to the dialog, not to the page behind it.
  for (const name of ['pointerdown', 'keydown']) element.addEventListener(name, event => event.stopPropagation())
  doc.body.append(element)
  dialog.open()
  return { element, body, buttons, close }
}

function createControl(doc, field) {
  const { kind = 'text', value, options = [], rows = 4, min, max, step, placeholder, required } = field
  if (kind === 'switch') return createSwitch({ checked: value === true }, doc)
  const control = doc.createElement(kind === 'select' ? 'select' : kind === 'textarea' ? 'textarea' : 'input')
  if (kind === 'select') {
    for (const option of options) {
      const entry = doc.createElement('option')
      entry.value = option.value ?? option
      entry.textContent = option.label ?? option
      control.append(entry)
    }
  } else if (kind === 'textarea') control.rows = rows
  else if (kind === 'check') { control.type = 'checkbox'; control.checked = value === true }
  else if (kind === 'number' || kind === 'text' || kind === 'color') control.type = kind
  else throw new RangeError(`Unknown form field: ${kind}`)
  for (const [name, setting] of Object.entries({ min, max, step, placeholder })) if (setting !== undefined) control[name] = String(setting)
  if (kind === 'number' && step === undefined) control.step = 'any'
  if (required) control.required = true
  if (value !== undefined && kind !== 'check') control.value = String(value)
  return control
}
const read = ({ kind }, control) => kind === 'check' || kind === 'switch' ? control.checked
  : kind === 'number' ? (control.value === '' ? null : Number(control.value)) : control.value

/**
 * Ask for a few values in one dialog. `fields` are `{ key, label, kind, value, options, hint, required, min, max, visible }`,
 * where `kind` is text, number, select, textarea, check, switch or color, and `visible(values)` hides a field that does not apply.
 * `onSubmit(values)` may return a promise. A thrown error stays in the dialog, so no answer is lost.
 */
export function openFormDialog({ title, description, fields = [], content = [], submitLabel, tone = 'primary', onSubmit, onChange, onClose } = {}, doc = globalThis.document) {
  if (!submitLabel || typeof onSubmit !== 'function') throw new TypeError('A form dialog requires a submit label and a submit callback')
  const form = doc.createElement('form'), message = doc.createElement('p'), entries = new Map()
  form.className = 'agentic-dialog-form agentic-form-controls'
  form.id = `agentic-dialog-form-${++sequence}`
  message.className = 'agentic-field-error'
  message.setAttribute('role', 'alert')
  message.hidden = true
  if (description) { const text = doc.createElement('p'); text.textContent = description; form.append(text) }
  for (const field of fields) {
    const made = createField({ label: field.label, control: createControl(doc, field), hint: field.hint }, doc)
    entries.set(field.key, { ...made, field })
    form.append(made.element)
  }
  form.append(...[content].flat(), message)
  const values = () => Object.fromEntries([...entries].map(([key, { field, control }]) => [key, read(field, control)]))
  const refresh = () => {
    const now = values()
    for (const { element, control, field } of entries.values()) if (field.visible) {
      const shown = field.visible(now) === true
      element.hidden = !shown
      control.disabled = !shown
    }
    onChange?.(now, api)
  }
  const fail = error => { message.textContent = String(error?.message ?? error); message.hidden = false }
  let busy = false
  form.addEventListener('submit', async event => {
    event.preventDefault()
    if (busy) return
    message.hidden = true
    busy = true
    try {
      const pending = onSubmit(values())
      if (pending?.then) { setActionBusy(submit, true); await pending }
      dialog.close()
    } catch (error) { fail(error) } finally { busy = false; setActionBusy(submit, false) }
  })
  form.addEventListener('input', () => { message.hidden = true; refresh() })
  const dialog = openDialog({ title, content: form, onClose, actions: [{ label: 'Cancel' }, { label: submitLabel, tone, type: 'submit', onAction: () => false }] }, doc), submit = dialog.buttons[1]
  submit.setAttribute('form', form.id)
  const api = {
    element: dialog.element, close: dialog.close, values, fail,
    /** Change one field from the host, such as the options that depend on another answer. */
    set(key, { value, options, error }) {
      const { control, field, setError } = entries.get(key)
      if (options) control.replaceChildren(...createControl(doc, { ...field, kind: 'select', options }).children)
      if (value !== undefined) { if (field.kind === 'check' || field.kind === 'switch') control.checked = value; else control.value = String(value) }
      if (error !== undefined) setError(error)
    },
  }
  refresh()
  ;[...entries.values()].find(({ element }) => !element.hidden)?.control.focus()
  return api
}
