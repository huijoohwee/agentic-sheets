import iconLibrary from './icons.json' with { type: 'json' };
import { createDesignIcon } from './toolbar-icons.js';
export const DROPDOWN_OPEN_EVENT = 'agentic:dropdown-open';
export const MENU_CLASS_NAME = 'agentic-menu';
export const MENU_OPTION_CLASS_NAME = 'agentic-form-control agentic-menu-option';
export const SHARED_ICON_NODES = iconLibrary.icons;
export const SHARED_ICON_VIEW_BOX = iconLibrary.viewBox;
export const MENU_INDICATOR_PATHS = { chevron: SHARED_ICON_NODES.ChevronDown[0][1].d, check: SHARED_ICON_NODES.Check[0][1].d };
export function menuIndicatorStyle(kind) {
    const size = `var(--agentic-icon-size-${kind === 'chevron' ? 'compact' : 'default'})`;
    return { inlineSize: size, blockSize: size, display: 'block', flex: '0 0 auto' };
}
export function createMenuIndicator(kind, label, doc = globalThis.document) {
    const icon = createDesignIcon(kind === 'chevron' ? 'ChevronDown' : 'Check', doc);
    icon.classList.add('agentic-menu-mark');
    Object.assign(icon.style, menuIndicatorStyle(kind));
    icon.removeAttribute('aria-hidden');
    icon.setAttribute('role', 'img');
    icon.setAttribute('aria-label', label);
    return icon;
}
export function menuOptionClassName(selected) {
    return `${MENU_OPTION_CLASS_NAME}${selected ? ' agentic-menu-selected' : ''}`;
}
/** Create a menu row using the shared label, icon, description, shortcut and selection indicator. */
export function createMenuOption({ label, icon, description = '', shortcut = '', role = 'menuitem', selected, disabled = false, reserveIndicator = false }, doc = globalThis.document) {
    if (!doc || !label) throw new TypeError('A document and label are required');
    const element = doc.createElement('li'), button = doc.createElement('button'), title = doc.createElement('span');
    element.setAttribute('role', 'none');
    button.type = 'button'; button.tabIndex = -1; button.disabled = disabled;
    button.className = menuOptionClassName(selected === true);
    button.setAttribute('role', role); button.setAttribute('aria-label', label);
    if (selected !== undefined) button.setAttribute('aria-checked', String(selected));
    title.className = 'agentic-menu-label'; title.textContent = label;
    if (icon) button.append(createDesignIcon(icon, doc));
    button.append(title);
    if (shortcut) {
        const keys = doc.createElement('kbd'); keys.className = 'agentic-menu-shortcut'; keys.textContent = shortcut;
        button.setAttribute('aria-keyshortcuts', shortcut); button.append(keys);
    }
    if (description) {
        const text = doc.createElement('span'); text.className = 'agentic-menu-section-description'; text.textContent = description;
        button.setAttribute('aria-description', description); button.append(text);
    }
    if (selected || reserveIndicator) {
        const mark = createMenuIndicator('check', 'Selected', doc);
        if (!selected) mark.style.visibility = 'hidden';
        button.append(mark);
    }
    element.append(button);
    return { element, button };
}
/** Create a nested menu section with one disclosure control and a labelled group. */
export function createMenuSection({ id, label, description = '', expanded = false, onExpandedChange }, doc = globalThis.document) {
    if (!doc || !id || !label) throw new TypeError('A document, section id and label are required');
    const { element, button } = createMenuOption({ label, description }, doc), group = doc.createElement('ul');
    element.dataset.agenticMenuSection = '';
    button.classList.add('agentic-menu-section-toggle');
    group.id = id; group.className = 'agentic-menu-items agentic-menu-section-children';
    group.setAttribute('role', 'group'); group.setAttribute('aria-label', label);
    button.setAttribute('aria-controls', id);
    const chevron = createMenuIndicator('chevron', 'Expand choices', doc); chevron.setAttribute('aria-hidden', 'true');
    button.append(chevron);
    function setExpanded(value, notify = true) {
        if (typeof value !== 'boolean') throw new TypeError('Expansion state must be boolean');
        const changed = button.getAttribute('aria-expanded') !== String(value);
        if (!value && group.contains(doc.activeElement)) button.focus({ preventScroll: true });
        button.setAttribute('aria-expanded', String(value)); group.hidden = !value;
        chevron.style.transform = value ? 'rotate(180deg)' : '';
        if (changed && notify) onExpandedChange?.(value);
    }
    button.addEventListener('click', () => setExpanded(group.hidden));
    setExpanded(expanded, false); element.append(button, group);
    return { element, button, group, setExpanded };
}
export function readDropdownOpenEventDetail(event) {
    const detail = event?.detail;
    if (!detail || typeof detail !== 'object' || Array.isArray(detail))
        return null;
    const sourceId = String(detail.sourceId || '').trim();
    return sourceId ? { sourceId } : null;
}
export function emitDropdownOpen(sourceId) {
    if (typeof window === 'undefined' || !sourceId.trim())
        return;
    window.dispatchEvent(new window.CustomEvent(DROPDOWN_OPEN_EVENT, { detail: { sourceId } }));
}
export function subscribeDropdownOpen(listener) {
    if (typeof window === 'undefined')
        return () => { };
    const handle = (event) => { const detail = readDropdownOpenEventDetail(event); if (detail)
        listener(detail); };
    window.addEventListener(DROPDOWN_OPEN_EVENT, handle);
    return () => window.removeEventListener(DROPDOWN_OPEN_EVENT, handle);
}
export function menuEntries(menu) {
    return [...menu.querySelectorAll('.agentic-menu-option, [role="menuitem"], [role="menuitemradio"], [role="menuitemcheckbox"]')]
        .filter(element => {
        if (element.matches(':disabled, [aria-disabled="true"], [hidden]') || element.closest('[hidden]'))
            return false;
        for (let parent = element; parent && parent !== menu; parent = parent.parentElement) {
            if (parent.tagName === 'DETAILS' && !parent.open && !parent.querySelector(':scope > summary')?.contains(element))
                return false;
            if (window.getComputedStyle(parent).display === 'none' || window.getComputedStyle(parent).visibility === 'hidden')
                return false;
        }
        return true;
    });
}
export function focusMenuEntry(element) {
    element?.focus({ preventScroll: true });
    element?.scrollIntoView?.({ block: 'nearest' });
}
/** Shared roving focus/typeahead for action, single-choice and nested menus. */
export function bindMenuKeyboard(menu, dismiss) {
    let search = '', searchedAt = 0;
    const keydown = (event) => {
        if (event.defaultPrevented || event.target.matches('input, textarea, [contenteditable="true"]'))
            return;
        if (event.key === 'Escape') {
            if (dismiss) {
                event.preventDefault();
                event.stopPropagation();
                dismiss(true);
            }
            ;
            return;
        }
        if (event.key === 'Tab') {
            dismiss?.(true);
            return;
        }
        const section = event.target.closest?.('[data-agentic-menu-section]');
        const trigger = section?.firstElementChild;
        if (section && event.key === 'ArrowRight' && event.target === trigger) {
            event.preventDefault(); event.stopPropagation();
            if (trigger.getAttribute('aria-expanded') !== 'true') trigger.click();
            else focusMenuEntry(menuEntries(section.lastElementChild)[0]);
            return;
        }
        if (section && event.key === 'ArrowLeft') {
            const parent = section.parentElement?.closest('[data-agentic-menu-section]');
            const target = event.target !== trigger || trigger.getAttribute('aria-expanded') === 'true' ? section : parent;
            if (target) {
                event.preventDefault(); event.stopPropagation();
                const toggle = target.firstElementChild;
                if (toggle.getAttribute('aria-expanded') === 'true') toggle.click();
                focusMenuEntry(toggle); return;
            }
        }
        const entries = menuEntries(menu), current = entries.indexOf(document.activeElement);
        if (!entries.length)
            return;
        let next;
        if (event.key === 'ArrowDown')
            next = (current + 1) % entries.length;
        if (event.key === 'ArrowUp')
            next = (current - 1 + entries.length) % entries.length;
        if (event.key === 'Home')
            next = 0;
        if (event.key === 'End')
            next = entries.length - 1;
        if (event.key.length === 1 && event.key !== ' ' && !event.ctrlKey && !event.metaKey && !event.altKey) {
            const now = Date.now();
            search = now - searchedAt > 700 ? event.key.toLowerCase() : search + event.key.toLowerCase();
            searchedAt = now;
            const query = [...search].every(char => char === search[0]) ? search[0] : search;
            const ordered = [...entries.slice(current + 1), ...entries.slice(0, current + 1)];
            const found = ordered.find(entry => (entry.getAttribute('aria-label') || entry.textContent || '').trim().toLowerCase().startsWith(query));
            if (found)
                next = entries.indexOf(found);
        }
        if (next !== undefined) {
            event.preventDefault();
            event.stopPropagation();
            focusMenuEntry(entries[next]);
        }
    };
    menu.addEventListener('keydown', keydown);
    return () => menu.removeEventListener('keydown', keydown);
}
/** Viewport placement is shared by framework and native-select adapters. `align` names the anchor edge that the menu follows. */
export function positionDropdownMenu(anchor, menu, align = 'end') {
    const rect = anchor.getBoundingClientRect(), style = window.getComputedStyle(menu);
    const dimension = style.getPropertyValue('--agentic-menu-edge-gap').trim();
    const edge = parseFloat(dimension) * (dimension.endsWith('rem') ? parseFloat(window.getComputedStyle(document.documentElement).fontSize) : 1) || 8;
    menu.style.width = `max(var(--agentic-menu-min-width), ${rect.width}px)`;
    menu.style.maxWidth = `calc(100vw - ${edge * 2}px)`;
    menu.style.maxHeight = `calc(100dvh - ${edge * 2}px)`;
    const size = menu.getBoundingClientRect(), viewport = window.visualViewport;
    const width = viewport?.width || window.innerWidth, height = viewport?.height || window.innerHeight;
    const left = viewport?.offsetLeft || 0, top = viewport?.offsetTop || 0;
    const below = rect.bottom + edge, above = rect.top - size.height - edge;
    menu.style.left = `${Math.max(left + edge, Math.min(align === 'start' ? rect.left : rect.right - size.width, left + width - size.width - edge))}px`;
    menu.style.top = `${Math.max(top + edge, Math.min(below + size.height <= top + height - edge ? below : above, top + height - size.height - edge))}px`;
}
/** Toolbar-compatible mouse dismissal leaves intercepted pointer gestures inspectable. */
export function bindOutsideDismiss(contains, dismiss, openingGuardMs = 0) {
    const openedAt = Date.now(), pending = new Set();
    const outside = (event) => {
        if (Date.now() - openedAt < openingGuardMs || contains(event))
            return;
        // Wait for the whole gesture dispatch, including later inspection listeners.
        const timer = setTimeout(() => { pending.delete(timer); if (!event.defaultPrevented)
            dismiss(); }, 0);
        pending.add(timer);
    };
    window.addEventListener('mousedown', outside, true);
    return () => {
        window.removeEventListener('mousedown', outside, true);
        pending.forEach(timer => clearTimeout(timer));
        pending.clear();
    };
}
/** One-open coordination, positioning, outside dismissal and focus lifecycle. */
export function bindDropdownPopup(anchor, menu, dismiss, { align = 'end' } = {}) {
    emitDropdownOpen(menu.id);
    const unsubscribe = subscribeDropdownOpen(detail => { if (detail.sourceId !== menu.id)
        dismiss(false); });
    const keyboard = bindMenuKeyboard(menu, dismiss);
    const place = () => { if (!anchor.isConnected || anchor.matches(':disabled'))
        dismiss(false);
    else
        positionDropdownMenu(anchor, menu, align); };
    const outside = bindOutsideDismiss(event => {
        const route = event.composedPath();
        return route.includes(anchor) || route.includes(menu);
    }, () => dismiss(false));
    window.addEventListener('resize', place);
    window.addEventListener('scroll', place, true);
    window.visualViewport?.addEventListener('resize', place);
    const observer = typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(place);
    observer?.observe(anchor);
    place();
    focusMenuEntry(menuEntries(menu).find(entry => entry.getAttribute('aria-checked') === 'true') || menuEntries(menu)[0]);
    return () => {
        unsubscribe();
        keyboard();
        observer?.disconnect();
        outside();
        window.removeEventListener('resize', place);
        window.removeEventListener('scroll', place, true);
        window.visualViewport?.removeEventListener('resize', place);
    };
}
const watched = new WeakSet(), submitting = new WeakSet();
/**
 * One rule for controls that show their own refused state. `show` returns false to leave a refusal to the browser.
 * Only the first refused control takes the focus. A check that the host makes never takes it from someone who is editing.
 */
export function bindRefusal(control, show) {
    const doc = control.ownerDocument;
    if (!watched.has(doc)) {
        watched.add(doc);
        // A person submits with this press, and Enter makes one too. Any other check is the host's own.
        doc.addEventListener('click', event => {
            const button = event.target.closest?.('button, input'), form = button?.form;
            if (!form || !['submit', 'image'].includes(button.type))
                return;
            submitting.add(form);
            setTimeout(() => submitting.delete(form));
        }, { capture: true });
    }
    const refuse = (event) => {
        const refused = event.target, { form } = refused, active = doc.activeElement, submitted = submitting.has(form);
        if (show(refused, submitted) === false)
            return;
        event.preventDefault();
        const first = !form || [...form.elements].find(item => item.willValidate && !item.validity.valid) === refused;
        const editing = form && active?.form === form && active.matches('input, select, textarea, .agentic-select-trigger');
        if (first && (submitted || !editing))
            refused.focus();
    };
    control.addEventListener('invalid', refuse, { capture: true });
    return () => control.removeEventListener('invalid', refuse, { capture: true });
}
