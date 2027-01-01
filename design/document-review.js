import { createActionButton } from './action.js'

const VERBS = { insert: 'added', delete: 'deleted' }
const shorten = text => { const words = text.replace(/<[^>]*>|[*`=~]/gu, '').replace(/\s+/gu, ' ').trim(); return words.length > 60 ? `${words.slice(0, 59)}…` : words }

/** Who made a change and when, as one line for a title or a list. */
export function describeChange({ kind, author, date }) {
  if (!Object.hasOwn(VERBS, kind)) throw new RangeError(`Unknown change: ${kind}`)
  const time = date ? new Date(date) : null
  return `${author || 'Someone'} ${VERBS[kind]}${time && !Number.isNaN(time.getTime()) ? `, ${time.toLocaleDateString(undefined, { dateStyle: 'medium' })}` : ''}`
}

/** Mark one rendered change as the current one and bring it into view. Changes carry `data-agentic-change`. */
export function showReviewChange(root, index) {
  const changes = [...root.querySelectorAll('[data-agentic-change]')]
  for (const change of changes) change.toggleAttribute('data-agentic-current', change === changes[index])
  changes[index]?.scrollIntoView({ block: 'nearest', inline: 'nearest' })
  return changes[index] ?? null
}

/**
 * The bar for tracked changes in a document: step through them, accept or reject one or all, and turn recording on.
 * The host owns the text. It passes the changes to `update`, applies a decision, and passes the new list back.
 */
export function createReviewBar(doc, { label = 'Tracked changes', onSettle, onSelect, onTrack } = {}) {
  if (typeof onSettle !== 'function') throw new TypeError('A review bar requires a settle callback')
  const element = doc.createElement('section'), status = doc.createElement('output'), one = doc.createElement('div'), all = doc.createElement('div')
  element.className = 'agentic-review-bar'
  element.setAttribute('role', 'group')
  element.setAttribute('aria-label', label)
  status.className = 'agentic-review-status'
  for (const group of [one, all]) group.className = 'agentic-review-actions'
  let changes = [], current = 0
  const action = (text, run, options) => createActionButton({ label: text, onAction: run, ...options }, doc)
  const track = onTrack && action('Track changes', () => onTrack(track.getAttribute('aria-pressed') !== 'true'))
  const show = () => {
    const change = changes[current]
    element.toggleAttribute('data-empty', !change)
    for (const group of [one, all]) group.hidden = !change
    status.textContent = change ? `${current + 1} of ${changes.length}: ${change.author || 'Someone'} ${VERBS[change.kind]} “${shorten(change.text)}”` : 'No tracked changes'
  }
  const step = by => { current = (current + by + changes.length) % changes.length; show(); onSelect?.(current) }
  one.append(action('Previous', () => step(-1)), action('Next', () => step(1)), action('Accept', () => onSettle('accept', current), { icon: 'Check' }), action('Reject', () => onSettle('reject', current), { icon: 'X' }))
  all.append(action('Accept all', () => onSettle('accept')), action('Reject all', () => onSettle('reject')))
  element.append(...(track ? [track] : []), status, one, all)
  show()
  return {
    element,
    /** The change the bar is on, counted from 0. */
    get current() { return current },
    update(next = {}) {
      if (next.changes) {
        for (const { kind } of next.changes) if (!Object.hasOwn(VERBS, kind)) throw new RangeError(`Unknown change: ${kind}`)
        changes = [...next.changes]
        current = Math.min(current, Math.max(0, changes.length - 1))
      }
      if (next.current !== undefined && changes[next.current]) current = next.current
      if (next.tracking !== undefined) track?.setAttribute('aria-pressed', String(Boolean(next.tracking)))
      show()
    },
  }
}
