import { createActionButton } from './action.js'
import { bindDialog } from './dialog-shell.js'

/** What a slide bar can offer, in the order it shows them. */
export const SLIDE_ACTIONS = Object.freeze(['add', 'duplicate', 'earlier', 'later', 'hide', 'remove'])
const LABELS = { add: 'Add slide', duplicate: 'Duplicate', earlier: 'Move earlier', later: 'Move later', hide: 'Hide slide', remove: 'Delete slide' }
const ICONS = { add: 'Plus', duplicate: 'Copy', remove: 'Trash2', hide: 'Eye' }
let fields = 0

/**
 * The bar above a slide: step through the deck, change its slides, set how one looks and moves, and edit its notes.
 * The host owns the deck. It passes the slides to `update`, applies what a callback reports, and passes the result back.
 */
export function createSlideBar(doc, { label = 'Slides', actions = SLIDE_ACTIONS, settings = [], onSelect, onAction, onSetting, onNotes } = {}) {
  if (typeof onSelect !== 'function') throw new TypeError('A slide bar requires a select callback')
  for (const action of actions) if (!SLIDE_ACTIONS.includes(action)) throw new RangeError(`Unknown slide action: ${action}`)
  const element = doc.createElement('section'), status = doc.createElement('output'), group = name => Object.assign(doc.createElement('div'), { className: name })
  element.className = 'agentic-slide-bar'
  element.setAttribute('role', 'group')
  element.setAttribute('aria-label', label)
  status.className = 'agentic-slide-status'
  let slides = [], current = 0, back = false, forward = false
  const button = (text, run, icon) => createActionButton({ label: text, icon, onAction: run }, doc)
  const previous = button('Previous slide', () => onSelect(current - 1)), next = button('Next slide', () => onSelect(current + 1)), walk = group('agentic-slide-actions')
  walk.append(previous, next)
  const edit = group('agentic-slide-actions'), buttons = new Map()
  if (onAction) for (const action of SLIDE_ACTIONS) if (actions.includes(action)) {
    const made = button(LABELS[action], () => onAction(action, current), ICONS[action])
    buttons.set(action, made)
    edit.append(made)
  }
  const look = group('agentic-slide-settings'), inputs = new Map()
  if (onSetting) for (const { key, label: name, options } of settings) {
    const field = doc.createElement('label'), words = doc.createElement('span'), input = doc.createElement(options ? 'select' : 'input')
    words.textContent = name
    input.className = 'agentic-form-control'
    input.id = `agentic-slide-setting-${fields += 1}`
    field.htmlFor = input.id
    if (options) for (const option of options) { const item = doc.createElement('option'); item.value = option.value; item.textContent = option.label; input.append(item) }
    else Object.assign(input, { type: 'number', min: '0', step: 'any', placeholder: 'On click' })
    input.addEventListener('change', () => { if (input.checkValidity()) onSetting(key, input.value, current) })
    inputs.set(key, input)
    field.append(words, input)
    look.append(field)
  }
  const notes = onNotes && Object.assign(doc.createElement('textarea'), { className: 'agentic-form-control agentic-slide-notes', rows: 3, hidden: true, placeholder: 'What the speaker says on this slide' })
  const toggle = notes && button('Notes', () => { notes.hidden = !notes.hidden; toggle.setAttribute('aria-expanded', String(!notes.hidden)); if (!notes.hidden) notes.focus() }, 'StickyNote')
  if (notes) {
    notes.setAttribute('aria-label', 'Speaker notes')
    notes.addEventListener('change', () => onNotes(notes.value, current))
    toggle.setAttribute('aria-expanded', 'false')
    walk.append(toggle)
  }
  element.append(walk, status, ...(edit.childElementCount ? [edit] : []), ...(look.childElementCount ? [look] : []), ...(notes ? [notes] : []))
  const show = () => {
    const slide = slides[current], title = slide?.title?.replace(/\s+/gu, ' ').trim()
    status.textContent = slide ? `${current + 1} of ${slides.length}${title ? `: ${title}` : ''}${slide.hidden ? ' (hidden)' : ''}` : 'No slides'
    previous.disabled = !slide || current <= 0 && !back
    next.disabled = !slide || current >= slides.length - 1 && !forward
    for (const [action, made] of buttons) made.disabled = action !== 'add' && (!slide || action === 'earlier' && current === 0 || action === 'later' && current === slides.length - 1 || action === 'remove' && slides.length === 1)
    buttons.get('hide')?.setAttribute('aria-pressed', String(Boolean(slide?.hidden)))
    for (const [key, input] of inputs) {
      const value = slide?.settings?.[key] ?? ''
      input.disabled = !slide
      // A value this list does not offer stays visible instead of looking like the first choice.
      if (input.localName === 'select' && ![...input.options].some(option => option.value === value)) { const item = doc.createElement('option'); item.value = value; item.textContent = value; input.append(item) }
      if (doc.activeElement !== input) input.value = value
    }
    if (notes) { notes.disabled = !slide; if (doc.activeElement !== notes) notes.value = slide?.notes ?? '' }
  }
  show()
  return {
    element,
    /** The slide the bar is on, counted from 0. */
    get current() { return current },
    update(change = {}) {
      if (change.slides) slides = [...change.slides]
      if (change.back !== undefined) back = Boolean(change.back)
      if (change.forward !== undefined) forward = Boolean(change.forward)
      if (change.current !== undefined) {
        // Notes still being typed belong to the slide they were typed on.
        if (notes && doc.activeElement === notes && change.current !== current) notes.blur()
        current = change.current
      }
      current = Math.min(Math.max(0, current), Math.max(0, slides.length - 1))
      show()
    },
  }
}

const FORWARD = new Set(['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter']), BACK = new Set(['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace'])

/**
 * Show a deck over the whole page, one slide and one click step at a time.
 * The host draws: `render(slide, step)` returns the slide with its first `step` steps shown, and how it moves.
 */
export function createSlideShow(doc, { label = 'Slide show', count, render, onClose } = {}) {
  if (typeof render !== 'function' || !(count > 0)) throw new TypeError('A slide show requires slides and a render callback')
  const element = doc.createElement('dialog'), status = doc.createElement('output')
  element.className = 'agentic-slide-show'
  element.setAttribute('aria-label', label)
  status.className = 'agentic-slide-show-status'
  element.append(status)
  let position = 0, step = 0, steps = 0, timer
  const draw = entering => {
    const page = render(position, step), frame = doc.createElement('div')
    steps = page.steps ?? 0
    step = Math.min(step, steps)
    frame.className = 'agentic-slide-stage'
    // A step leaves the slide where it is, so only a new slide moves.
    if (entering) frame.dataset.agenticSlideTransition = page.transition || 'none'
    frame.append(page.element)
    element.replaceChildren(frame, status)
    status.textContent = `${position + 1} of ${count}`
    clearTimeout(timer)
    if (page.advance > 0 && step >= steps) timer = setTimeout(forward, page.advance * 1000)
  }
  const go = (to, at = 0) => { position = Math.min(Math.max(0, to), count - 1); step = at; draw(true) }
  function forward() {
    if (step < steps) { step += 1; draw(false) } else if (position < count - 1) go(position + 1); else close()
  }
  const back = () => { if (step > 0) { step -= 1; draw(false) } else if (position > 0) go(position - 1, Infinity) }
  let full = false
  const dialog = bindDialog(element, { framed: false, onClose() {
    clearTimeout(timer)
    doc.removeEventListener('fullscreenchange', leftFullscreen)
    if (full) doc.exitFullscreen().catch(() => {})
    full = false
    element.remove()
    onClose?.(position)
  } }), { close } = dialog
  const leftFullscreen = () => { if (full && !doc.fullscreenElement) { full = false; close() } }
  const show = opener => { doc.body.append(element); dialog.open({ opener }) }
  /** The page takes the whole screen, because a dialog may not. It then covers the dialog, so the dialog opens again above it. */
  const fillScreen = async opener => {
    if (doc.fullscreenElement || !doc.documentElement.requestFullscreen) return
    try { await doc.documentElement.requestFullscreen() } catch { return }
    if (!element.open) return void doc.exitFullscreen().catch(() => {})
    full = true
    element.removeAttribute('open')
    element.remove()
    show(opener)
  }
  element.addEventListener('click', forward)
  element.addEventListener('keydown', event => {
    if (event.altKey || event.ctrlKey || event.metaKey) return
    const move = BACK.has(event.key) || event.key === ' ' && event.shiftKey ? back : FORWARD.has(event.key) ? forward : event.key === 'Home' ? () => go(0) : event.key === 'End' ? () => go(count - 1) : null
    if (!move) return
    event.preventDefault()
    event.stopPropagation()
    move()
  })
  return {
    element, close,
    /** Start at a slide. The show fills the page, and the screen too where the browser allows it. */
    open(at = 0) {
      if (element.open) return
      doc.addEventListener('fullscreenchange', leftFullscreen)
      const opener = doc.activeElement === doc.body ? null : doc.activeElement
      show(opener)
      go(at)
      void fillScreen(opener)
    },
  }
}
