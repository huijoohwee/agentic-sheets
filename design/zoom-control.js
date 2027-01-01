import { createIconButton, createDesignIcon } from './toolbar-icons.js'

/** Zoom in percent: two buttons, a slider and the current value, which resets on a press. The host applies the zoom. */
export function createZoomControl({ label = 'Zoom', value = 100, min = 50, max = 200, step = 10, onChange } = {}, doc = globalThis.document) {
  if (![value, min, max, step].every(Number.isFinite) || min >= max || typeof onChange !== 'function') throw new TypeError('A zoom control requires a range and a change callback')
  const element = doc.createElement('div'), slider = doc.createElement('input'), reset = doc.createElement('button')
  const less = createIconButton('Zoom out', createDesignIcon('Minus', doc)), more = createIconButton('Zoom in', createDesignIcon('Plus', doc))
  element.className = 'agentic-zoom-control'
  element.setAttribute('role', 'group')
  element.setAttribute('aria-label', label)
  slider.type = 'range'
  slider.className = 'agentic-slider'
  slider.setAttribute('aria-label', label)
  Object.assign(slider, { min: String(min), max: String(max), step: String(step) })
  reset.type = 'button'
  reset.className = 'agentic-toolbar-item'
  reset.title = 'Zoom to 100%'
  let current
  function update(next) {
    current = Math.round(Math.max(min, Math.min(max, next)))
    slider.value = String(current)
    slider.setAttribute('aria-valuetext', `${current}%`)
    reset.textContent = `${current}%`
    less.disabled = current <= min
    more.disabled = current >= max
    return current
  }
  const change = next => { const before = current; if (update(next) !== before) onChange(current) }
  less.addEventListener('click', () => change(current - step))
  more.addEventListener('click', () => change(current + step))
  slider.addEventListener('input', () => change(Number(slider.value)))
  reset.addEventListener('click', () => change(100))
  element.append(less, slider, more, reset)
  update(value)
  return { element, update, get value() { return current } }
}
