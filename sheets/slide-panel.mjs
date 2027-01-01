import { createSlideBar, createSlideShow } from './slide-deck.js';
import { addPicture, changeElement, changeSlides, exportPresentationPptx, importPresentationPptx, layoutPresentation, placeDeck, PPTX_MIME, renderPresentationSlide, slideAtStep, slideBody, slideSteps, slideTarget, SLIDE_STEP_EFFECTS, SLIDE_TRANSITIONS } from './presentation.mjs';

const AUTHOR = 'Reviewer', now = () => new Date().toISOString().replace(/\.\d+Z$/, 'Z');
const words = name => `${name.charAt(0).toUpperCase()}${name.slice(1).replace(/-/g, ' ')}`;
const PLACES = [['x', 'Left'], ['y', 'Top'], ['width', 'Width'], ['height', 'Height']];

/** Load the shared slide styles with the panel, so a workbook without slides never downloads them. */
function loadStyles(owner) {
  if (owner.querySelector('link[href="./slide-deck.css"]')) return;
  const link = owner.createElement('link'); link.rel = 'stylesheet'; link.href = './slide-deck.css';
  owner.head.insertBefore(link, owner.querySelector('link[href="./styles.css"]'));
}

/** The Slides tab: one slide at a time, its parts, notes, comments and motion, a full-screen show, and PowerPoint files. */
export function mountSlidePanel(host, { ui, getBook, getEval, getSelectedRange, ensureOffice, dispatch, onError, downloadBlob, slugify, renderCommentsList }) {
  const { el, ctrlBtn, inpEl, selEl, cardEl } = ui, owner = host.ownerDocument;
  loadStyles(owner);
  let deckId = null, index = 0, partId = '', layout = null;
  const active = () => getBook()?.presentations?.[deckId] ?? null;
  const attempt = run => { try { return run(); } catch (error) { onError(error); return undefined; } };
  const upsert = presentation => ({ type: 'upsertPresentation', presentation });
  const open = (deck, comments = []) => {
    const commands = [upsert(deck), ...comments.map(({ slideId, createdAt, resolved, ...comment }, at) => ({ type: 'addComment', id: `${deck.id}_comment_${at + 1}`, targetId: slideTarget(deck.id, slideId), targetKind: 'slide', ...comment, ...(createdAt ? { createdAt } : {}) })),
      ...comments.flatMap(({ resolved }, at) => resolved ? [{ type: 'resolveComment', commentId: `${deck.id}_comment_${at + 1}` }] : [])];
    if (dispatch(commands.length > 1 ? { type: 'batch', commands } : commands[0])) { deckId = deck.id; index = 0; partId = ''; refresh(); }
  };
  const change = (action, value, key) => attempt(() => {
    const deck = active(); if (!deck) return;
    const result = changeSlides(deck, { action, index, key, value }), gone = action === 'remove' ? slideTarget(deckId, layout.slides[index].id) : null;
    const orphans = gone ? (getBook().comments ?? []).filter(comment => comment.targetId === gone).map(comment => ({ type: 'deleteComment', commentId: comment.id })) : [], at = index;
    index = result.index;
    if (!dispatch(orphans.length ? { type: 'batch', commands: [...orphans, upsert(result.deck)] } : upsert(result.deck))) index = at;
    partId = index === at ? partId : ''; refresh();
  });
  /** A part has its own place, so changing one turns a deck written as text into placed parts. */
  const changePart = (id, next) => attempt(() => { const deck = active(); if (!deck) return; if (dispatch(upsert(changeElement(deck, index, id, next)))) { if (!next) partId = ''; else if (id === null) partId = active().slides[index].elements.at(-1).id; refresh(); } });

  const select = selEl([], 'Presentation deck'); select.id = 'deck-select'; select.addEventListener('change', () => { deckId = select.value; index = 0; partId = ''; refresh(); });
  const picker = (id, accept, label, read) => {
    const file = el('input'); file.type = 'file'; file.hidden = true; file.id = id; file.accept = accept; file.setAttribute('aria-label', label);
    file.addEventListener('change', async () => { const picked = file.files?.[0]; if (!picked) return; try { await read(picked); } catch (error) { onError(error); } finally { file.value = ''; } });
    return file;
  };
  const deckFile = picker('presentation-file', `.pptx,.potx,${PPTX_MIME}`, 'Open PPTX', async picked => {
    const { comments, dropped, ...deck } = importPresentationPptx(new Uint8Array(await picked.arrayBuffer()), { name: picked.name.replace(/\.(?:pptx|potx)$/i, '') });
    ensureOffice(); open({ id: `deck_${Date.now()}`, ...deck }, comments);
    onError(dropped.length ? `Not kept from this file: ${dropped.join(', ')}.` : null);
  });
  const withComments = el('input'); withComments.type = 'checkbox'; withComments.id = 'slide-export-comments';
  const withCommentsLabel = el('label', '', 'Include comments'); withCommentsLabel.prepend(withComments, ' ');
  const picture = (model, at) => { const drawn = owner.importNode(new DOMParser().parseFromString(renderPresentationSlide(model, at, active()), 'image/svg+xml').documentElement, true); drawn.removeAttribute('width'); drawn.removeAttribute('height'); return drawn; };
  const present = () => {
    const shown = layout?.slides.flatMap((slide, at) => slide.settings?.hidden ? [] : [at]) ?? []; if (!shown.length) { onError('Every slide in this deck is hidden.'); return; }
    let before = null;
    createSlideShow(owner, { label: active().title || 'Slide show', count: shown.length, onClose: at => { index = shown[at]; partId = ''; refresh(); }, render(at, step) {
      const slide = layout.slides[shown[at]], steps = slideSteps(slide), now = Math.min(step, steps), element = picture(slideAtStep(layout, shown[at], now), shown[at]);
      // Only a step forward plays; going back shows the slide as it was.
      if (before?.at === at && now === before.now + 1) for (const item of slide.elements) if (item.step === now) element.querySelector(`[data-element-id="${CSS.escape(item.id)}"]`)?.setAttribute('data-agentic-step-effect', item.effect ?? 'appear');
      before = { at, now };
      return { element, steps, transition: slide.settings?.transition, advance: slide.settings?.advance };
    } }).open(Math.max(0, shown.findIndex(at => at >= index)));
  };
  const actions = el('div', 'agentic-dashboard-actions');
  actions.append(
    ctrlBtn('+ Deck', () => { const book = ensureOffice(); open({ id: `deck_${Date.now()}`, title: `Deck ${Object.keys(book.presentations || {}).length + 1}`, stageWidth: 960, stageHeight: 540, slides: [{ id: 'slide_1', layout: 'title', title: 'New deck', subtitle: 'What this deck is about', speakerNotes: '' }] }); }),
    ctrlBtn('Open .pptx', () => deckFile.click()), deckFile,
    ctrlBtn('Export .pptx', () => attempt(() => { const deck = active(); if (deck) downloadBlob(exportPresentationPptx(deck, getBook(), getEval(), { comments: withComments.checked, onFindings: found => onError(found.length ? [...new Set(found.map(finding => `Slide ${finding.slideIndex + 1}: ${finding.message}`))].join(' ') : null) }), `${slugify(deck.title)}.pptx`, PPTX_MIME); })),
    withCommentsLabel, ctrlBtn('Present', present),
  );
  const head = el('header', 'agentic-panel-tab-header'), body = el('div', 'agentic-panel-tab-body');
  head.append(el('h2', 'agentic-panel-section-title', 'Presentation Studio'), select, actions);

  const bar = createSlideBar(owner, {
    settings: [{ key: 'transition', label: 'Transition', options: SLIDE_TRANSITIONS.map(name => ({ value: name === 'none' ? '' : name, label: words(name) })) }, { key: 'advance', label: 'Advance after (s)' }],
    onSelect: next => { index = next; partId = ''; refresh(); }, onAction: action => change(action), onSetting: (key, value) => change('setting', value, key), onNotes: notes => change('notes', notes),
  });
  const viewport = el('figure', 'agentic-slide-stage'); viewport.id = 'slide-viewport'; viewport.setAttribute('aria-label', 'Slide stage');

  // Press a part to choose it and drag to move it. The number fields below do the same without a pointer.
  let drag = null;
  const scaleOf = () => (active()?.stageWidth || 960) / (viewport.getBoundingClientRect().width || 960);
  const endDrag = commit => { if (!drag) return; const { id, node, dx, dy } = drag, item = active()?.slides?.[index]?.elements?.find(element => element.id === id); drag = null; if (commit && item && (dx || dy)) changePart(id, { x: Math.round(item.x + dx), y: Math.round(item.y + dy) }); else node.removeAttribute('transform'); };
  viewport.addEventListener('pointerdown', event => {
    const node = event.target.closest?.('[data-element-id]'), id = node?.getAttribute('data-element-id'); if (event.button || !active()?.slides?.[index]?.elements?.some(element => element.id === id)) return;
    event.preventDefault(); owner.activeElement?.blur?.(); partId = id; refresh();
    drag = { id, node: viewport.querySelector(`[data-element-id="${CSS.escape(id)}"]`), x: event.clientX, y: event.clientY, dx: 0, dy: 0 }; viewport.setPointerCapture(event.pointerId);
  });
  viewport.addEventListener('pointermove', event => { if (!drag) return; const scale = scaleOf(); drag.dx = (event.clientX - drag.x) * scale; drag.dy = (event.clientY - drag.y) * scale; drag.node.setAttribute('transform', `translate(${drag.dx} ${drag.dy})`); });
  viewport.addEventListener('pointerup', () => endDrag(true)); viewport.addEventListener('pointercancel', () => endDrag(false));

  const part = selEl([], 'Slide part'), editor = el('textarea', 'agentic-form-control'); part.id = 'slide-part'; editor.id = 'slide-editor'; editor.rows = 4; editor.setAttribute('aria-label', 'Slide text');
  part.addEventListener('change', () => { partId = part.value; refresh(); });
  editor.addEventListener('change', () => partId ? changePart(partId, { text: editor.value }) : change('body', editor.value));
  const number = (label, run) => { const input = inpEl('', label), field = el('label', '', `${label} `); input.type = 'number'; input.addEventListener('change', () => { if (input.value !== '' && input.checkValidity()) run(Number(input.value)); }); field.append(input); return { input, field }; };
  const places = PLACES.map(([key, label]) => { const made = number(label, value => changePart(partId, { [key]: value })); if (key === 'width' || key === 'height') made.input.min = '1'; return { key, ...made }; });
  const step = number('Click step', value => changePart(partId, { step: value })); step.input.min = '0'; step.input.step = '1';
  const effect = selEl(SLIDE_STEP_EFFECTS.map(name => [name, words(name)]), 'Step effect'), effectField = el('label', '', 'Effect '); effectField.append(effect); effect.addEventListener('change', () => changePart(partId, { effect: effect.value }));
  const partTools = el('div', 'agentic-slide-settings'), place = ctrlBtn('Place parts freely', () => attempt(() => { const deck = active(); if (deck && dispatch(upsert(placeDeck(deck)))) refresh(); }));
  partTools.append(...places.map(({ field }) => field), step.field, effectField, ctrlBtn('Delete part', () => changePart(partId, null)));

  const pictureFile = picker('slide-picture-file', 'image/png,image/jpeg,image/gif', 'Add picture', async picked => {
    const size = await createImageBitmap(picked), bytes = new Uint8Array(await picked.arrayBuffer()), deck = active(); if (!deck) return;
    if (dispatch(upsert(addPicture(deck, index, { name: picked.name, bytes, width: size.width, height: size.height, alt: picked.name.replace(/\.\w+$/, '').replace(/[-_]+/g, ' ') })))) { partId = active().slides[index].elements.at(-1).id; refresh(); }
  });
  const charts = selEl([], 'Worksheet chart'), insert = el('div', 'agentic-dashboard-actions'), box = { x: 56, y: 140, width: 848, height: 320 };
  const addChart = ctrlBtn('Add chart', () => { const [sheetId, chartId] = JSON.parse(charts.value || '[]'); if (chartId) changePart(null, { kind: 'chart', ...box, live: { sheetId, chartId } }); });
  insert.append(
    ctrlBtn('Add text', () => changePart(null, { kind: 'body', ...box, height: 80, text: 'New text' })),
    ctrlBtn('Add picture', () => pictureFile.click()), pictureFile,
    ctrlBtn('Add selected cells', () => { const book = getBook(); changePart(null, { kind: 'table', ...box, live: { sheetId: book.activeSheetId, range: getSelectedRange() } }); }),
    charts, addChart,
  );
  const comment = inpEl('Add slide comment…', 'Slide comment'), threads = el('ul', 'agentic-collection'); threads.dataset.layout = 'list';
  const commentCard = cardEl('Slide Comments', comment, ctrlBtn('Comment on slide', () => {
    const text = comment.value.trim(), slide = layout?.slides[index];
    if (slide && text && dispatch({ type: 'addComment', targetId: slideTarget(deckId, slide.id), targetKind: 'slide', author: AUTHOR, text, createdAt: now() })) { comment.value = ''; refresh(); }
  }), threads);
  const lint = el('section', 'agentic-dashboard-card'); lint.id = 'slide-lint-report'; lint.setAttribute('aria-label', 'Slide layout lint');
  const edit = [cardEl('Slide Parts', part, place, editor, partTools), cardEl('Add to Slide', insert), commentCard];
  body.append(bar.element, viewport, ...edit, lint);
  host.replaceChildren(head, body);

  const fill = (input, value) => { if (owner.activeElement !== input) input.value = value ?? ''; };
  function refresh() {
    const book = getBook(), decks = book?.presentations || {}, ids = Object.keys(decks);
    select.replaceChildren(...ids.map(id => { const option = el('option', '', decks[id].title || id); option.value = id; return option; }));
    if (!ids.includes(deckId)) { deckId = ids[0] ?? null; index = 0; partId = ''; }
    if (deckId) select.value = deckId;
    const deck = active();
    for (const node of [bar.element, ...edit]) node.hidden = !deck;
    if (!deck) { layout = null; viewport.replaceChildren(); lint.textContent = 'Load office suite, open a .pptx or create a deck to present live workbook cells.'; return; }
    try { layout = layoutPresentation(deck, book, getEval()); } catch (error) { layout = null; viewport.replaceChildren(); lint.textContent = error.message; return; }
    const { slides, findings } = layout;
    index = Math.max(0, Math.min(slides.length - 1, index));
    bar.update({ current: index, slides: slides.map((slide, at) => ({ title: slide.title, hidden: slide.settings?.hidden, notes: deck.slides?.[at]?.speakerNotes ?? slide.speakerNotes, settings: { transition: slide.settings?.transition === 'none' ? '' : slide.settings?.transition ?? '', advance: String(slide.settings?.advance ?? '') } })) });
    viewport.replaceChildren();
    if (slides.length) { const drawn = picture(layout, index); drawn.id = 'slide-stage-svg'; viewport.append(drawn); }
    viewport.toggleAttribute('data-agentic-slide-hidden', Boolean(slides[index]?.settings?.hidden));

    const whole = slideBody(deck, index), parts = deck.slides?.[index]?.elements ?? [];
    if (!parts.some(item => item.id === partId)) partId = parts[0]?.id ?? '';
    part.replaceChildren(...parts.map(item => { const option = el('option', '', `${words(item.kind || 'body')}: ${String(item.live ? item.live.range ?? 'worksheet chart' : item.text || 'no text').replace(/\s+/g, ' ').slice(0, 48)}`); option.value = item.id; return option; }));
    part.value = partId; part.hidden = !parts.length; partTools.hidden = !partId; place.hidden = whole === null;
    const chosen = parts.find(item => item.id === partId);
    editor.disabled = Boolean(chosen && (chosen.live || chosen.chart || chosen.video)) || !chosen && whole === null;
    fill(editor, chosen ? chosen.text : whole);
    for (const { key, input } of places) fill(input, chosen?.[key]);
    fill(step.input, chosen?.step ?? 0); fill(effect, chosen?.effect ?? 'appear'); effect.disabled = !chosen?.step;
    const found = Object.values(book.sheets).flatMap(sheet => (sheet.charts || []).map(chart => [JSON.stringify([sheet.sheetId, chart.id]), `${sheet.name}: ${chart.title || chart.range}`])), chart = charts.value;
    charts.replaceChildren(...found.map(([value, label]) => { const option = el('option', '', label); option.value = value; return option; }));
    if (found.some(([value]) => value === chart)) charts.value = chart;
    charts.hidden = addChart.hidden = !found.length;
    // Slides written as text are named by their place, so a comment could not follow one that moves.
    commentCard.hidden = !deck.slides?.length;
    threads.replaceChildren(); renderCommentsList(threads, (book.comments || []).filter(item => item.targetId === slideTarget(deckId, slides[index]?.id)));
    lint.replaceChildren(
      el('strong', '', findings.length ? `Slide Layout Lint: ${findings.length} finding(s)` : `Slide Layout Lint: Pass · 0 findings across ${slides.length} slides`),
      ...findings.map(finding => el('p', 'agentic-dashboard-observation', `[Slide ${(finding.slideIndex ?? 0) + 1} · ${finding.code}] ${finding.message}`)),
    );
  }
  refresh();
  return { refresh, layoutPresentation };
}
