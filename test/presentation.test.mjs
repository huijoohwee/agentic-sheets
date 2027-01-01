import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { inflateRawSync } from 'node:zlib';
import { buildSheetsArtifact } from '../scripts/build-sheets.mjs';
import { createWorkbookFacade } from '../sheets/facade.mjs';
import { addPicture, changeElement, changeSlides, exportPresentationPptx, importPresentationPptx, layoutPresentation, placeDeck, renderPresentationSlide, slideAtStep, slideBody, slideSteps, slideTarget } from '../sheets/presentation.mjs';
import { applyOfficeCommand, createRichSampleOfficeWorkbook } from '../sheets/workbook-model.mjs';

/** Read the package through its central directory, as other apps do. */
function unzip(bytes) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.length), end = bytes.length - 22, files = {};
  let at = view.getUint32(end + 16, true);
  for (let count = view.getUint16(end + 10, true); count > 0; count--) {
    const size = view.getUint32(at + 20, true), nameLength = view.getUint16(at + 28, true), local = view.getUint32(at + 42, true);
    const name = new TextDecoder().decode(bytes.subarray(at + 46, at + 46 + nameLength));
    const start = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true), data = bytes.subarray(start, start + size);
    files[name] = new TextDecoder().decode(view.getUint16(at + 10, true) ? inflateRawSync(data) : data);
    at += 46 + nameLength + view.getUint16(at + 30, true) + view.getUint16(at + 32, true);
  }
  return files;
}
const texts = xml => [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map(match => match[1]);
const sample = createRichSampleOfficeWorkbook(), deck = sample.presentations.board_deck;

test('the slide writer is the pinned file from its owner', async () => {
  const pin = JSON.parse(await readFile(new URL('../design/graph-slides.pin.json', import.meta.url)));
  assert.equal(pin.repository, 'github.com/huijoohwee/agentic-graph');
  assert.match(pin.revision, /^(?!0{40})[a-f0-9]{40}$/);
  assert.equal(createHash('sha256').update(await readFile(new URL('../sheets/graph-slides.mjs', import.meta.url))).digest('hex'), pin.sha256);
});

test('an exported deck has live values, notes and a theme', () => {
  const bytes = exportPresentationPptx(deck, sample), files = unzip(bytes);
  assert.deepEqual(bytes, exportPresentationPptx(deck, sample));
  assert.deepEqual(texts(files['ppt/slides/slide1.xml']).slice(0, 8), ['FY26 Operating Plan Overview', 'Live Multi-Sheet Financial Synthesis', 'Annual Revenue', '$985,000', 'Net Margin', '45.2%', 'Closed Orders', '$375,000']);
  assert.ok(!Object.entries(files).some(([name, xml]) => name.startsWith('ppt/slides/') && xml.includes('Highlight headline')), 'notes must stay off the slide');
  assert.deepEqual(texts(files['ppt/notesSlides/notesSlide1.xml']), ['Highlight headline revenue $985,000.']);
  assert.ok(files['ppt/theme/theme1.xml']);
  for (const [, id] of files['ppt/slideMasters/slideMaster1.xml'].matchAll(/<p:sldLayoutId id="(\d+)"/g)) assert.ok(Number(id) >= 2_147_483_648, 'the format reserves lower layout numbers');
  const [subtitle, body] = [...files['ppt/slides/slide2.xml'].matchAll(/<p:ph idx="1"\/>[\s\S]*?<\/p:sp>/g)].map(([shape]) => shape);
  assert.ok(subtitle.includes('<a:buNone/>') && !body.includes('<a:buNone/>'), 'list items keep their bullets');
  assert.match(files['docProps/core.xml'], /<dc:title>FY26 Executive Review Deck</);
});

test('the preview and the checks read the exported layout', () => {
  const layout = layoutPresentation(deck, sample);
  assert.equal(layout.ok, true);
  assert.deepEqual(layout.findings, []);
  assert.equal(layout.slides.length, 3);
  const svg = renderPresentationSlide(layout, 0);
  for (const text of ['$985,000', '45.2%', '>•</text>', '>Plan governance status: Approved<']) assert.ok(svg.includes(text), text);
  assert.ok(!/<script|\son\w+=|<style| style=/.test(svg));

  const placed = { slides: [{ id: 'own', title: 'Own', elements: [
    { id: 'own_title', kind: 'heading', x: 56, y: 48, width: 848, height: 68, fontSize: 28, text: 'Own' },
    { id: 'own_body', kind: 'body', x: 100, y: 140, width: 800, height: 320, fontSize: 18, text: '• Bound: {{B3}}\nplain' }] }] };
  const xml = unzip(exportPresentationPptx(placed, sample))['ppt/slides/slide1.xml'];
  assert.deepEqual(texts(xml).slice(0, 3), ['Own', 'Bound: $985,000', 'plain']);
  assert.ok(xml.includes('<a:off x="1270000" y="1778000"/>'), 'an element stays where it was placed');

  const markdown = layoutPresentation({ title: 'Deck', markdown: '# Forecast\n- Next year: {{B3}}\n<!-- private -->\n\n---\n\n## Second\ntext' }, sample);
  assert.deepEqual(markdown.slides.map(slide => slide.title), ['Forecast', 'Second']);
  assert.equal(markdown.slides[0].speakerNotes, 'private');
  assert.match(renderPresentationSlide(markdown, 0), /Next year: \$985,000/);
});

test('layout problems are reported', () => {
  const report = layoutPresentation({ stageWidth: 960, stageHeight: 540, slides: [
    { id: 'empty', title: '', elements: [] },
    { id: 'crowded', title: 'Crowded', elements: [
      { id: 'box_off', kind: 'heading', x: 800, y: 20, width: 300, height: 60, fontSize: 24, text: 'Off stage' },
      { id: 'box_a', kind: 'body', x: 50, y: 100, width: 400, height: 60, fontSize: 22, text: Array.from({ length: 9 }, (_, i) => `- Bullet line item number ${i + 1} with extra text`).join('\n') },
      { id: 'box_b', kind: 'body', x: 100, y: 110, width: 300, height: 120, fontSize: 18, text: 'Overlapping box' }] },
  ] }, sample);
  assert.equal(report.ok, false);
  const codes = new Set(report.findings.map(finding => finding.code));
  for (const expected of ['empty_slide', 'off_stage', 'dense_bullets', 'text_overflow', 'element_overlap']) assert.ok(codes.has(expected), expected);
});

const PIXEL = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='), character => character.charCodeAt(0));
const act = (deck, ...changes) => changes.reduce((found, change) => changeSlides(found, change).deck, deck);

test('a PowerPoint file opens as placed parts and is written back with everything in it', () => {
  let source = act(deck, { action: 'setting', index: 0, key: 'transition', value: 'wipe' }, { action: 'setting', index: 0, key: 'advance', value: '5' }, { action: 'hide', index: 1 });
  source = addPicture(source, 2, { name: 'Our logo.PNG', bytes: PIXEL, width: 40, height: 20, alt: 'Logo' });
  source = changeElement(source, 2, 'slide_3_body', { step: 1, effect: 'zoom' });
  const book = applyOfficeCommand(sample, { type: 'addComment', targetId: slideTarget(deck.id, 'slide_1'), targetKind: 'slide', author: 'Ana Lim', text: 'Check the margin', createdAt: '2027-01-01T08:00:00Z' });
  const findings = [], opened = importPresentationPptx(exportPresentationPptx(source, book, null, { comments: true, onFindings: found => findings.push(...found) }));
  assert.deepEqual([findings.filter(finding => finding.code !== 'element_overlap'), opened.dropped], [[], []]);
  assert.deepEqual([opened.title, opened.slides.length, opened.stageWidth, opened.stageHeight], [deck.title, 3, 960, 540]);
  const [first, second, third] = opened.slides;
  assert.deepEqual([first.settings.transition, first.settings.advance, second.settings.hidden, first.speakerNotes], ['wipe', 5, true, 'Highlight headline revenue $985,000.']);
  assert.deepEqual(opened.comments.map(({ slideId, author, text, createdAt }) => [slideId, author, text, createdAt]), [[first.id, 'Ana Lim', 'Check the margin', '2027-01-01T08:00:00Z']]);
  const image = third.elements.find(element => element.kind === 'image');
  assert.deepEqual([image.image.alt, typeof opened.assets[image.image.src]], ['Logo', 'string']);
  assert.deepEqual(third.elements.filter(element => element.step || element.paragraphs?.some(paragraph => paragraph.step)).map(element => element.effect ?? element.paragraphs[0].effect), ['zoom']);

  const again = { id: 'again', ...opened }, layout = layoutPresentation(again, sample);
  assert.match(renderPresentationSlide(layout, 2, again), /href="data:image\/png;base64,/);
  assert.doesNotMatch(renderPresentationSlide(layout, 2), /data:image/);
  assert.equal(slideSteps(layout.slides[2]), 1);
  const facade = createWorkbookFacade(sample);
  facade.createPresentation(again);
  assert.deepEqual(facade.getPresentations().find(unit => unit.id === 'again').assets, opened.assets, 'a deck made through the facade keeps its pictures');
  assert.doesNotMatch(renderPresentationSlide(slideAtStep(layout, 2, 0), 2), /Fiscal Start/);
  assert.match(renderPresentationSlide(slideAtStep(layout, 2, 1), 2), /Fiscal Start/);
  assert.deepEqual(importPresentationPptx(exportPresentationPptx(again, sample)).slides.map(slide => slide.title), deck.slides.map(slide => slide.title));
});

test('slide changes keep the rest of the deck, in both of its forms', () => {
  const markdown = { id: 'm', title: 'M', markdown: '# One\n- a {{B3}}\n\n---\n\n# Two\n<!-- notes: say it -->\n\n---\n\n# Three\n' }, placed = placeDeck(markdown);
  const titles = value => layoutPresentation(value).slides.map(slide => slide.title);
  for (const value of [markdown, placed]) {
    assert.deepEqual(titles(value), ['One', 'Two', 'Three']);
    assert.deepEqual(titles(act(value, { action: 'later', index: 0 })), ['Two', 'One', 'Three']);
    assert.deepEqual(titles(act(value, { action: 'duplicate', index: 1 }, { action: 'remove', index: 0 })), ['Two', 'Two', 'Three']);
    assert.deepEqual(titles(act(value, { action: 'add', index: 2 })), ['One', 'Two', 'Three', 'New slide']);
    assert.equal(layoutPresentation(act(value, { action: 'hide', index: 1 })).slides[1].settings.hidden, true);
    assert.ok(!layoutPresentation(act(value, { action: 'hide', index: 1 }, { action: 'hide', index: 1 })).slides[1].settings?.hidden);
    assert.equal(layoutPresentation(act(value, { action: 'notes', index: 0, value: 'New note' })).slides[0].speakerNotes, 'New note');
    assert.equal(layoutPresentation(value).slides[1].speakerNotes, 'say it');
    assert.deepEqual([changeSlides(value, { action: 'remove', index: 2 }).index, changeSlides(value, { action: 'earlier', index: 2 }).index], [1, 1]);
    assert.throws(() => act(value, { action: 'remove', index: 0 }, { action: 'remove', index: 0 }, { action: 'remove', index: 0 }), /at least one slide/);
    assert.throws(() => act(value, { action: 'setting', index: 0, key: 'advance', value: '-1' }), /above 0/);
    assert.match(renderPresentationSlide(layoutPresentation(value, sample), 0), /a \$985,000/, 'live cells stay live');
  }
  assert.equal(slideBody(markdown, 0), '# One\n- a {{B3}}');
  assert.deepEqual(titles(act(markdown, { action: 'body', index: 1, value: '# Second' })), ['One', 'Second', 'Three']);
  assert.equal(new Set(act(placed, { action: 'duplicate', index: 0 }, { action: 'duplicate', index: 0 }, { action: 'add', index: 0 }).slides.map(slide => slide.id)).size, 6, 'comments name a slide by its id');
});

test('placing the parts freely changes neither the preview nor the file', () => {
  const placed = placeDeck(deck), before = unzip(exportPresentationPptx(deck, sample)), after = unzip(exportPresentationPptx(placed, sample));
  for (const index of [0, 1, 2]) {
    assert.equal(renderPresentationSlide(layoutPresentation(placed, sample), index), renderPresentationSlide(layoutPresentation(deck, sample), index));
    assert.equal(after[`ppt/slides/slide${index + 1}.xml`], before[`ppt/slides/slide${index + 1}.xml`]);
  }
});

test('charts and cells on a slide follow the worksheet', () => {
  const sheetId = sample.activeSheetId, chart = { id: 'own', kind: 'column', range: 'A3:B5', title: 'Plan', tone: 'blue' };
  let book = applyOfficeCommand(sample, { type: 'upsertChart', sheetId, chart });
  let source = changeElement(deck, 0, null, { kind: 'chart', x: 56, y: 260, width: 400, height: 200, live: { sheetId, chartId: 'own' } });
  source = changeElement(source, 0, null, { kind: 'table', x: 480, y: 260, width: 400, height: 200, live: { sheetId, range: 'A3:B4' } });
  const parts = value => layoutPresentation(source, value).slides[0].elements.slice(-2), [drawn, cells] = parts(book);
  assert.deepEqual([drawn.chart.title, drawn.chart.series[0].type, drawn.chart.series[0].values[0]], ['Plan', 'bar', 985000]);
  assert.equal(cells.table.columns[1], '$985,000');
  const files = unzip(exportPresentationPptx(source, book));
  assert.ok(Object.keys(files).some(name => /^ppt\/charts\/chart\d+\.xml$/.test(name)) && /<a:tbl>/.test(files['ppt/slides/slide1.xml']), 'PowerPoint gets a real chart and table');
  book = applyOfficeCommand(book, { type: 'deleteChart', sheetId, chartId: 'own' });
  assert.equal(parts(book)[0].text, 'This chart is no longer in the workbook.');
});

test('new words keep the look of the line they replace', () => {
  const styled = { id: 's', title: 'S', slides: [{ id: 'a', title: 'T', elements: [{ id: 't', kind: 'body', x: 0, y: 0, width: 400, height: 200, fontSize: 20, text: 'Red\nPlain', paragraphs: [{ runs: [{ text: 'Red', color: 'FF0000', size: 30 }], marker: '', level: 0, step: 0 }, { runs: [{ text: 'Plain' }], marker: '', level: 0, step: 0 }] },
    { id: 'g', kind: 'table', x: 0, y: 220, width: 400, height: 100, fontSize: 14, text: 'A | B\n1 | 2', table: { columns: ['A', 'B'], rows: [['1', '2']], alignments: ['left', 'right'] } }] }] };
  const [text] = changeElement(styled, 0, 't', { text: 'Crimson\nPlain' }).slides[0].elements;
  assert.deepEqual(text.paragraphs.map(paragraph => paragraph.runs), [[{ text: 'Crimson', color: 'FF0000', size: 30 }], [{ text: 'Plain' }]]);
  assert.deepEqual(changeElement(styled, 0, 'g', { text: 'A | B | C\n1 | 2' }).slides[0].elements[1].table, { columns: ['A', 'B', 'C'], rows: [['1', '2', '']], alignments: ['left', 'right', null] });
  assert.equal(changeElement(styled, 0, 't', null).slides[0].elements.length, 1);
});

test('the facade checks slides only when it is given the layout', () => {
  const plain = createWorkbookFacade(sample), full = createWorkbookFacade(sample, { layoutPresentation });
  assert.equal(plain.getPresentations()[0].lint, undefined);
  assert.throws(() => plain.invokeTool('sheets_lint_presentation'), /not loaded/);
  assert.equal(full.getPresentations()[0].lint.ok, true);
  assert.equal(full.invokeTool('sheets_lint_presentation', { presentationId: 'board_deck' }).ok, true);
});

test('slides and documents stay out of the offline install and are verified on first use', async () => {
  const { files, manifest } = await buildSheetsArtifact(), worker = files.get('sw.js').toString();
  const list = name => JSON.parse(new RegExp(`const ${name} = (.*);`).exec(worker)[1]);
  assert.deepEqual(Object.keys(list('ON_DEMAND')), ['slide-panel.mjs', 'presentation.mjs', 'graph-slides.mjs', 'document-panel.mjs', 'document.mjs', 'graph-document.mjs', 'data-tools.mjs', 'command-dialogs.mjs', 'print.mjs', 'document-review.js', 'document-review.css', 'slide-deck.js', 'slide-deck.css']);
  for (const [name, expected] of Object.entries(list('ON_DEMAND'))) {
    assert.equal(manifest.files.find(file => file.path === name).sha256, expected);
    assert.ok(files.has(name + '.gz') && !(name in list('PACKED')) && !list('ASSETS').some(asset => asset.includes(name)));
  }
  for (const name of ['facade.mjs', 'exchange.mjs', 'workbook-model.mjs', 'workbench.mjs'])
    assert.doesNotMatch(files.get(name).toString(), /^import .*(?:slide-panel|presentation|graph-slides|document|document-panel|graph-document)\.mjs/m, `${name} must not load slides or documents up front`);
});
