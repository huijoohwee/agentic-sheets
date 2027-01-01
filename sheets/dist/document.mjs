import { buildDocumentFromMarkdown, readDocumentAsMarkdown, renderDocumentPage } from './graph-document.mjs';
import { bindLiveTokens } from './workbook-model.mjs';

export { listMarkdownChanges, settleMarkdownChanges, trackMarkdownEdit } from './graph-document.mjs';
export const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const PICTURE_BYTES = 4 * 1024 * 1024;

/** The document's Markdown with its live cells filled in. */
const boundText = (unit, officeBook, evalResult) => {
  const markdown = String(unit?.markdown ?? unit?.content ?? '');
  return officeBook ? bindLiveTokens(markdown, officeBook, evalResult) : markdown;
};
export const commentsOn = (unit, officeBook) => (officeBook?.comments || []).filter(comment => comment.targetId === `doc:${unit?.id}`);

/** Write one document as a Word file. `template` is a .docx whose styles, page and headers it takes. */
export function exportDocumentDocx(unit, officeBook = null, evalResult = null, { review = true, template, onFindings } = {}) {
  const comments = commentsOn(unit, officeBook).map(({ author, text, createdAt: date, resolved, replies = [] }) => ({ author, text, date, resolved, replies: replies.map(reply => ({ author: reply.author, text: reply.text, date: reply.createdAt })) }));
  const built = buildDocumentFromMarkdown({ markdown: boundText(unit, officeBook, evalResult), title: String(unit?.title || 'Office Document').trim(), comments, review, ...(template ? { template } : {}) });
  onFindings?.(built.findings);
  return built.bytes;
}
/** Read a Word file as a document unit. Comments and tracked changes stay in its Markdown; `dropped` says what does not fit. */
export function importDocumentDocx(bytes, { name = 'Word document' } = {}) {
  const { markdown, title, dropped } = readDocumentAsMarkdown(bytes, { embedPictures: PICTURE_BYTES });
  return { title: title && title !== 'Document' ? title : name, markdown, dropped };
}
/** The page the Word file will show, as DOM. */
export const renderDocument = (owner, unit, officeBook, evalResult) => renderDocumentPage(owner, boundText(unit, officeBook, evalResult), { idPrefix: 'doc' });
