import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { inflateRawSync } from 'node:zlib';
import { buildSheetsArtifact } from '../scripts/build-sheets.mjs';
import { createWorkbookFacade } from '../sheets/facade.mjs';
import { exportPresentationPptx, layoutPresentation, renderPresentationSlide } from '../sheets/presentation.mjs';
import { createRichSampleOfficeWorkbook } from '../sheets/workbook-model.mjs';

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
  for (const text of ['$985,000', '45.2%', '• Plan governance status: Approved']) assert.ok(svg.includes(text), text);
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
  assert.deepEqual(Object.keys(list('ON_DEMAND')), ['presentation.mjs', 'graph-slides.mjs', 'document-panel.mjs', 'document.mjs', 'graph-document.mjs', 'data-tools.mjs', 'command-dialogs.mjs', 'print.mjs', 'document-review.js', 'document-review.css']);
  for (const [name, expected] of Object.entries(list('ON_DEMAND'))) {
    assert.equal(manifest.files.find(file => file.path === name).sha256, expected);
    assert.ok(files.has(name + '.gz') && !(name in list('PACKED')) && !list('ASSETS').some(asset => asset.includes(name)));
  }
  for (const name of ['facade.mjs', 'exchange.mjs', 'workbook-model.mjs', 'workbench.mjs'])
    assert.doesNotMatch(files.get(name).toString(), /^import .*(?:presentation|graph-slides|document|document-panel|graph-document)\.mjs/m, `${name} must not load slides or documents up front`);
});
