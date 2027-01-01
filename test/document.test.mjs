import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFile, readdir } from 'node:fs/promises';
import { exportDocumentDocx, importDocumentDocx, settleMarkdownChanges, trackMarkdownEdit } from '../sheets/document.mjs';
import { applyOfficeCommand, createRichSampleOfficeWorkbook } from '../sheets/workbook-model.mjs';

const read = path => readFile(new URL('../' + path, import.meta.url), 'utf8');

test('the document engine is the pinned file from its owner, and nothing else here writes Word XML', async () => {
  const pin = JSON.parse(await read('design/graph-document.pin.json'));
  assert.equal(pin.repository, 'github.com/huijoohwee/agentic-graph');
  assert.match(pin.revision, /^(?!0{40})[a-f0-9]{40}$/);
  assert.equal(createHash('sha256').update(await readFile(new URL('../sheets/graph-document.mjs', import.meta.url))).digest('hex'), pin.sha256);
  const sources = (await readdir(new URL('../sheets/', import.meta.url))).filter(name => name.endsWith('.mjs') && name !== 'graph-document.mjs');
  for (const name of sources) assert.doesNotMatch(await read('sheets/' + name), /word\/document\.xml|<w:\w|wordprocessingml\/2006/u, `${name} repeats the Word writer`);
});

test('an exported document has live values, its own comments and replies, and the same bytes each time', () => {
  let book = createRichSampleOfficeWorkbook();
  book = applyOfficeCommand(book, { type: 'addComment', targetId: 'doc:another', targetKind: 'document', text: 'Not for this memo' });
  book = applyOfficeCommand(book, { type: 'replyComment', commentId: 'comment_2', author: 'Finance Lead', text: 'Sent.' });
  const memo = book.documents.exec_memo, bytes = exportDocumentDocx(memo, book);
  assert.deepEqual(bytes, exportDocumentDocx(memo, book));
  const { title, markdown, dropped } = importDocumentDocx(bytes);
  assert.equal(title, 'FY26 Operating Board Memo');
  assert.match(markdown, /stands at \*\*\$985,000\*\* with a net operating margin of \*\*45\.2%\*\*/);
  assert.match(markdown, /^- Core Cloud run rate/m);
  assert.match(markdown, /author: Board Chair \| text: Ready for Q1/);
  assert.match(markdown, /author: Finance Lead \| text: Sent\..*reply: c-001/);
  assert.doesNotMatch(markdown, /Not for this memo|Verified Q4/);
  assert.deepEqual(dropped, []);
});

test('tracked edits reach the Word file and come back', () => {
  const { markdown } = trackMarkdownEdit('Closes in March.', 'Closes in April.', { author: 'Ana', date: '2027-01-01T00:00:00Z' });
  const back = importDocumentDocx(exportDocumentDocx({ id: 'a', title: 'Offer', markdown })).markdown;
  assert.match(back, /<del data-author="Ana" datetime="2027-01-01T00:00:00Z">March<\/del><ins [^>]*>April<\/ins>\./);
  assert.match(settleMarkdownChanges(back, 'reject'), /Closes in March\./);
  assert.match(importDocumentDocx(exportDocumentDocx({ id: 'a', title: 'Offer', markdown }, null, null, { review: false })).markdown, /Closes in April\./);
  assert.throws(() => importDocumentDocx(new Uint8Array([1, 2, 3])), /not a \.docx package/);
});
