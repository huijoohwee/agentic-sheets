import { createReviewBar, showReviewChange } from './document-review.js';
import { commentsOn, DOCX_MIME, exportDocumentDocx, importDocumentDocx, listMarkdownChanges, renderDocument, settleMarkdownChanges, trackMarkdownEdit } from './document.mjs';

const AUTHOR = 'Reviewer', now = () => new Date().toISOString().replace(/\.\d+Z$/, 'Z');

/** Load the shared review styles with the panel, so a workbook without documents never downloads them. */
function loadStyles(owner) {
  if (owner.querySelector('link[href="./document-review.css"]')) return;
  const link = owner.createElement('link'); link.rel = 'stylesheet'; link.href = './document-review.css';
  owner.head.insertBefore(link, owner.querySelector('link[href="./styles.css"]'));
}

/** The Documents tab: one page preview, its Markdown, tracked changes, comments and Word files. */
export function mountDocumentPanel(host, { ui, getBook, getEval, ensureOffice, dispatch, onError, downloadBlob, slugify, renderCommentsList }) {
  const { el, ctrlBtn, inpEl, selEl, cardEl } = ui, owner = host.ownerDocument;
  loadStyles(owner);
  let activeId = null, tracking = false, page = null;
  const active = () => getBook()?.documents?.[activeId] ?? null;
  const open = document => { if (dispatch({ type: 'upsertDocument', document })) { activeId = document.id; refresh(); } };
  /** Save new text. While tracking, the old words stay visible as deleted until someone decides. */
  const save = (markdown, { record = tracking } = {}) => {
    const doc = active(), before = doc?.markdown || ''; if (!doc || markdown === before) return;
    const edit = record ? trackMarkdownEdit(before, markdown, { author: AUTHOR, date: now() }) : { markdown, untracked: 0 };
    if (dispatch({ type: 'upsertDocument', document: { ...doc, markdown: edit.markdown } }) && edit.untracked) onError(`${edit.untracked} changed lines hold code or settings, so they were saved without a tracked change.`);
  };

  const select = selEl([], 'Document'); select.id = 'doc-select'; select.addEventListener('change', () => { activeId = select.value; refresh(); });
  const file = el('input'); file.type = 'file'; file.hidden = true; file.id = 'document-file'; file.accept = `.docx,${DOCX_MIME}`; file.setAttribute('aria-label', 'Open DOCX');
  file.addEventListener('change', async () => {
    const picked = file.files?.[0]; if (!picked) return;
    try {
      const { title, markdown, dropped } = importDocumentDocx(new Uint8Array(await picked.arrayBuffer()), { name: picked.name.replace(/\.docx$/i, '') });
      ensureOffice(); open({ id: `doc_${Date.now()}`, title, markdown });
      onError(dropped.length ? `Not kept from this file: ${dropped.join(', ')}.` : null);
    } catch (error) { onError(error); } finally { file.value = ''; }
  });
  const actions = el('div', 'agentic-dashboard-actions');
  actions.append(
    ctrlBtn('+ Document', () => { const book = ensureOffice(); open({ id: `doc_${Date.now()}`, title: `Memo ${Object.keys(book.documents || {}).length + 1}`, markdown: '# Executive Memo\n\nBound value: {{A1}}\n\n## Highlights\n- Live workbook calculation' }); }),
    ctrlBtn('Open .docx', () => file.click()), file,
    ctrlBtn('Export .docx', () => {
      const doc = active(); if (!doc) return;
      try { downloadBlob(exportDocumentDocx(doc, ensureOffice(), getEval(), { onFindings: found => onError(found.length ? found.join(' ') : null) }), `${slugify(doc.title)}.docx`, DOCX_MIME); } catch (error) { onError(error); }
    }),
  );
  const head = el('header', 'agentic-panel-tab-header'), body = el('div', 'agentic-panel-tab-body');
  head.append(el('h2', 'agentic-panel-section-title', 'Live-Bound Documents'), select, actions);

  const outline = el('nav', 'agentic-dashboard-actions'); outline.setAttribute('aria-label', 'Document outline');
  const review = createReviewBar(owner, {
    onSettle: (decision, index) => { const doc = active(); if (doc) save(settleMarkdownChanges(doc.markdown || '', decision, index === undefined ? undefined : [index]), { record: false }); },
    onSelect: index => { if (page) showReviewChange(page, index); },
    onTrack: next => { tracking = next; review.update({ tracking }); },
  });
  const preview = el('section'); preview.id = 'doc-preview'; preview.setAttribute('aria-label', 'Document page');
  const editor = el('textarea', 'agentic-form-control'); editor.id = 'doc-editor'; editor.rows = 6; editor.setAttribute('aria-label', 'Document markdown');
  editor.addEventListener('change', () => save(editor.value));
  const find = inpEl('Find in document…', 'Find in document'), replacement = inpEl('Replace with…', 'Replace in document');
  const comment = inpEl('Add document comment…', 'Document comment'), threads = el('ul', 'agentic-collection'), inText = el('ul', 'agentic-collection');
  for (const list of [threads, inText]) list.dataset.layout = 'list';
  body.append(outline, review.element, preview, editor,
    cardEl('Document Find & Replace', find, replacement, ctrlBtn('Replace in doc', () => {
      const text = active()?.markdown || ''; if (!find.value) return;
      const next = text.replace(new RegExp(find.value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi'), () => replacement.value);
      if (next === text) onError(`"${find.value}" is not in this document.`); else save(next);
    })),
    cardEl('Document Comments', comment, ctrlBtn('Comment on doc', () => {
      const text = comment.value.trim(); ensureOffice();
      if (active() && text && dispatch({ type: 'addComment', targetId: `doc:${activeId}`, targetKind: 'document', author: AUTHOR, text, createdAt: now() })) comment.value = '';
    }), threads, inText));
  host.replaceChildren(head, body);

  function refresh() {
    const documents = getBook()?.documents || {}, ids = Object.keys(documents);
    select.replaceChildren(...ids.map(id => { const option = el('option', '', documents[id].title || id); option.value = id; return option; }));
    if (!ids.includes(activeId)) activeId = ids[0] ?? null;
    if (activeId) select.value = activeId;
    const doc = active();
    outline.replaceChildren(); threads.replaceChildren(); inText.replaceChildren(); review.element.hidden = !doc; page = null;
    if (!doc) { preview.textContent = 'Load office suite, open a .docx or create a document to bind live workbook cells.'; editor.value = ''; return; }
    if (owner.activeElement !== editor) editor.value = doc.markdown || '';
    review.update({ changes: listMarkdownChanges(doc.markdown || ''), tracking });
    try {
      const drawn = renderDocument(owner, doc, getBook(), getEval());
      page = drawn.element; preview.replaceChildren(page);
      outline.replaceChildren(...drawn.headings.map(heading => ctrlBtn(`H${heading.level} ${heading.text}`, () => heading.element.scrollIntoView({ block: 'nearest' }))));
      for (const note of drawn.comments) { const item = el('li', 'agentic-collection-item'); item.dataset.layout = 'list'; item.append(el('strong', '', `${note.author || AUTHOR}${note.resolved ? ' (Resolved)' : ''}: `), note.text); inText.append(item); }
    } catch (error) { preview.textContent = error.message; }
    renderCommentsList(threads, commentsOn(doc, getBook()));
  }
  refresh();
  return { refresh };
}
