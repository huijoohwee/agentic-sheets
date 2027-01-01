/** Shared class names. The native and React dialogs render the same parts. */
export const DIALOG = Object.freeze({
  shell: 'agentic-dialog-shell', header: 'agentic-dialog-shell__header', title: 'agentic-dialog-shell__title',
  content: 'agentic-dialog-shell__content', footer: 'agentic-dialog-shell__footer',
})

const SIZES = ['medium', 'wide'], CONTROLS = 'a[href], button, input, select, textarea, summary, [tabindex]'

/** A press on the backdrop, not on the dialog's own padding. The press must also start there, so selecting text never closes it. */
function bindBackdrop(element, close, options) {
  const outside = event => {
    const box = element.getBoundingClientRect()
    return event.target === element && (event.clientX < box.left || event.clientX > box.right || event.clientY < box.top || event.clientY > box.bottom)
  }
  let started = false
  element.addEventListener('pointerdown', event => { started = outside(event) }, options)
  element.addEventListener('click', event => { if (started && outside(event)) close(); started = false }, options)
}

/** Tab goes around the controls inside. Without this a modal dialog lets it reach the browser's own buttons. */
function bindTab(element, options) {
  element.addEventListener('keydown', event => {
    if (event.key !== 'Tab' || event.defaultPrevented) return
    const controls = [...element.querySelectorAll(CONTROLS)].filter(control => control.tabIndex >= 0 && !control.disabled && control.getClientRects().length)
    const edge = event.shiftKey ? controls[0] : controls.at(-1)
    if (!edge || element.getRootNode().activeElement !== edge) return
    event.preventDefault()
    ;(event.shiftKey ? controls.at(-1) : controls[0]).focus()
  }, options)
}

/**
 * Take over a dialog that the page already contains. Its content, ids and order stay with the page, and this owns the
 * frame, closing and where the focus goes. Put `data-agentic-dialog-close` on each of its close buttons.
 * `framed: false` keeps a product's own frame, for a dialog whose look is part of its content.
 */
export function bindDialog(element, { framed = true, closeOnBackdrop = false, wrapTab = false, size, onClose } = {}) {
  if (element?.localName !== 'dialog') throw new TypeError('A dialog binding requires a dialog element')
  if (size !== undefined && !SIZES.includes(size)) throw new RangeError(`Unknown dialog size: ${size}`)
  // The signal has to come from the window that the dialog lives in.
  const listeners = new element.ownerDocument.defaultView.AbortController(), options = { signal: listeners.signal }
  let opener = null
  const giveBack = () => {
    const back = opener
    opener = null
    if (back?.isConnected && !back.disabled && !back.closest('[hidden]')) back.focus({ preventScroll: true })
  }
  // The focus goes back at once, so a caller can close the dialog and then move the focus somewhere else.
  const close = () => { if (!element.open) return; element.close(); giveBack() }
  if (framed) element.classList.add(DIALOG.shell)
  if (size) element.dataset.size = size
  element.addEventListener('click', event => { if (event.target.closest?.('[data-agentic-dialog-close]')) close() }, options)
  if (closeOnBackdrop) bindBackdrop(element, close, options)
  if (wrapTab) bindTab(element, options)
  element.addEventListener('close', event => {
    if (event.target !== element) return
    giveBack()
    onClose?.()
  }, options)
  return {
    element, close,
    /** `opener` gets the focus back, and `focus` is where it goes first. Without them the browser decides. */
    open({ opener: from = null, focus = null } = {}) {
      if (element.open) return
      opener = from
      element.showModal()
      focus?.focus({ preventScroll: true })
    },
    destroy() { close(); listeners.abort() },
  }
}
