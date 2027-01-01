import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import { verifyUpstreamAssets } from '../scripts/check-design-upstream.mjs';

const read = path => readFile(new URL('../' + path, import.meta.url), 'utf8');

test('the editor uses the sealed owner styles and native named targets', async () => {
  const [html, sheet, sealed, iconsJson] = await Promise.all([
    read('sheets/index.html'), read('sheets/styles.css'), read('sheets/dist/styles.css'), read('design/icons.json'),
  ]);
  const validIcons = new Set(Object.keys(JSON.parse(iconsJson).icons));
  assert.equal(sealed, sheet);
  assert.deepEqual([...html.matchAll(/<link rel="stylesheet" href="([^"]+)"/g)].map(match => match[1]),
    ['./shared-ui-profile.css', './styles.css']);
  const deliveredHtml = await read('sheets/dist/index.html');
  const sharedNames = ['toolbar.css', 'floating-panel.css', 'panel-section.css', 'collection-layout.css', 'skills-commands.css',
    'popover-surface.css', 'action.css', 'field.css', 'dialog-shell.css', 'rich-text.css', 'command-ribbon.css', 'worksheet.css'];
  assert.deepEqual([...deliveredHtml.matchAll(/<link rel="stylesheet" href="([^"]+)"/g)].map(match => match[1]),
    ['./shared-ui-profile.css', ...sharedNames.map(name => './' + name), './hover.css', './styles.css']);
  assert.equal(await read('sheets/dist/hover.css'), await readFile(new URL(import.meta.resolve('agentic-design-system/hover.css')), 'utf8'));
  for (const name of sharedNames) assert.equal(await read('sheets/dist/' + name), await read('design/' + name), name);
  assert.doesNotMatch(html, /<style\b|\sstyle\s*=/i);
  assert.match(html, /<body data-agentic-typography\b/);
  assert.match(html, /<main(?=[^>]*id="workbook")(?=[^>]*aria-labelledby="workbook-title")(?=[^>]*data-selection-target="workbook-editor")[^>]*>/);
  assert.match(html, /<label class="agentic-visually-hidden" for="cell-input">/);
  const actions = html.match(/<nav\b[^>]*id="workbook-actions"[^>]*>[\s\S]*?<\/nav>/)?.[0], history = html.match(/<nav\b[^>]*id="quick-actions"[^>]*>[\s\S]*?<\/nav>/)?.[0];
  assert.match(actions, /class="agentic-toolbar" data-scroll aria-label="Workbook actions" data-selection-target="workbook-actions"/);
  for (const [tag] of html.matchAll(/<button\b[^>]*>/g)) {
    const owner = (actions + history).includes(tag) ? 'agentic-toolbar-item' : 'agentic-form-control';
    assert.ok(tag.includes('class="' + owner + '"'), tag);
    assert.match(tag, /\bid="[^"]+"/);
  }
  for (const id of ['sample', 'office-demo', 'blank', 'open-file', 'save-xlsx', 'save-csv', 'open-office', 'mark-worksheet', 'download', 'reload']) {
    assert.match(actions, new RegExp(`id="${id}"`));
  }
  for (const [, icon] of html.matchAll(/data-panel-icon="([^"]+)"/g)) {
    assert.ok(validIcons.has(icon), 'Unknown Design System icon: ' + icon);
  }
  assert.match(actions, /<button(?=[^>]*id="mark-worksheet")(?=[^>]*aria-controls="worksheet-grid")(?=[^>]*aria-pressed="false")[^>]*>Mark worksheet<\/button>/);
  assert.doesNotMatch(html, /data-agentic-annotation-target="true"/);
  assert.match(html, /<section(?=[^>]*id="grid-section")(?=[^>]*class="agentic-table-frame")(?=[^>]*aria-label="Scrollable workbook grid")(?=[^>]*data-selection-target="worksheet-grid")[^>]*>/);
  assert.match(html, /<table [^>]*role="grid"[^>]*data-agentic-table-fit="container"/);
  assert.match(html, /<section id="snapshots"[^>]*aria-labelledby="snapshot-title"/);
});

test('workbook CSS reserves shared control styling and target geometry for the design system', async () => {
  const css = (await read('sheets/styles.css')).replace(/\/\*[\s\S]*?\*\//g, '').trim();
  // The workbook owns cell geometry. The shared collection stylesheet sizes the grid and frame.
  // Shared components and their interaction states are styled by the two sealed projections.
  const layout = new Set(['display', 'grid-template-columns', 'grid-template-rows', 'justify-items', 'justify-content', 'align-items', 'flex', 'flex-wrap', 'gap', 'margin', 'padding', 'border', 'overflow', 'text-overflow', 'white-space', 'box-sizing', 'font-size', 'line-height',
    'min-inline-size', 'inline-size', 'min-block-size', 'block-size', 'max-block-size', 'overflow-wrap']);
  const hosts = new Set([
    '#workbook', '#workbook-header', '#workbook-title', '#connection', '#formula-row', '#name-box', '#cell-input', '#function-help', '#formula-references', '#error',
    '#worksheet-stage', '#sheet-charts', '#cell-records', '#sheet-bar', '#status-bar', '#status', '#selection-summary', '#editor-fieldset', '#snapshots', '#snapshot-title', '#workbook-details',
    '#doc-editor', '#slide-editor', '#slide-notes', '#slide-viewport', '#slide-stage-svg', '#relational-table-host', '#table-summary-host', '#doc-preview', '#slide-lint-report',
  ]);
  const grid = new Set([
    '#grid-section', '#grid-section table', '#grid-section :is(th, td)', '#grid-section th',
    '#grid-section td > [data-rotate]', ...[45, -45, 90, -90].map(angle => `#grid-section td > [data-rotate="${angle}"]`),
    '#grid-section[data-hide-gridlines] td', '#grid-section[data-hide-headings] :is(thead, tbody th)', '#grid-section :is(tr, th, td)[hidden]',
    '#grid-section tr > th:first-child',
    '#grid-section td', '#grid-section td[colspan]',
    '#grid-section td:is([data-kind="number"], [data-kind="formula"])',
    '#grid-section td[data-align="start"]', '#grid-section td[data-align="center"]', '#grid-section td[data-align="end"]',
    '#grid-section td[data-bold="true"]', '#grid-section td[data-italic="true"]',
    '#grid-section td[data-underline="true"]', '#grid-section td[data-strike="true"]', '#grid-section td[data-wrap="true"]',
    '#grid-section td[data-error]', '#grid-section td[data-invalid="true"]',
    '#grid-section td[data-in-range="true"]',
    '#grid-section td[data-tone="positive"]', '#grid-section td[data-tone="accent"]',
    '#grid-section td[data-tone="warning"]', '#grid-section td[data-tone="critical"]',
    '#grid-section :is(th, td)[data-frozen-block="true"]', '#grid-section :is(th, td)[data-frozen-inline="true"]',
    '#grid-section td svg',
  ]);
  const rules = [...css.matchAll(/([^{}]+)\{([^{}]*)\}/g)];
  assert.equal(rules.map(([rule]) => rule).join('').trim(), css);
  assert.doesNotMatch(css, /@|!important|pointer-events\s*:|(?:^|[\s;{])(?:all|outline|opacity)\s*:/m);
  for (const [, rawSelector, declarations] of rules) {
    const selector = rawSelector.trim();
    if (selector === 'body') {
      assert.deepEqual(declarations.split(';').map(part => part.trim()).filter(Boolean).sort(), [
        'background: var(--agentic-panel-background)', 'color: var(--agentic-panel-foreground)',
        'margin: 0',
      ]);
    } else if (grid.has(selector)) {
      for (const [, property, value] of declarations.matchAll(/([\w-]+)\s*:\s*([^;]+);/g)) {
        if (property.startsWith('--')) {
          assert.equal(selector, '#grid-section');
          assert.equal(property, '--agentic-table-frame-max-block-size');
        }
        if (/^(?:background|border(?:-(?:inline|block)-end)?|font-family)$/.test(property)) {
          assert.match(value, /^var\(--agentic-[\w-]+\)$/, property + ' must use a shared token');
        }
        assert.ok(!['color', 'background-color', 'box-shadow', 'border-radius', 'position', 'z-index'].includes(property)
          && !/^(?:inset|top|right|bottom|left)/.test(property), property);
      }
    } else {
      for (const host of selector.split(/,\s*/)) assert.ok(hosts.has(host), 'Unowned UI selector: ' + host);
      for (const [key] of declarations.matchAll(/[\w-]+(?=\s*:)/g)) assert.ok(layout.has(key), selector + ': ' + key);
    }
  }
});

test('the Functions tab and inline editor use their pinned implementations', async () => {
  const [html, app, workbench, editor, bundle, pinText] = await Promise.all([
    read('sheets/index.html'), read('sheets/app.mjs'), read('sheets/workbench.mjs'),
    read('design/inline-editor.mjs'), read('sheets/dist/app.mjs'), read('design/shared-ui-profile.pin.json'),
  ]);
  const pin = JSON.parse(pinText);
  assert.equal(pin.inlineEditor.sourcePath, 'site/inline-editor.js');
  assert.equal(pin.floatingPanel.sourcePath, 'site/floating-panel.js');
  assert.ok(bundle.startsWith(editor));
  const binding = await read('sheets/workbook-panel.mjs');
  for (const name of ['floating-panel.js', 'toolbar-icons.js', 'icons.json', 'skills-commands.js', 'panel-section.js', 'collection-layout.js']) {
    assert.equal(await read('sheets/dist/' + name), await read('design/' + name), name);
  }
  const { openWorkbookTools } = await import('../sheets/dist/floating-panel.mjs');
  assert.equal(typeof openWorkbookTools, 'function');
  assert.match(binding, /mountFloatingPanel\(trigger/);
  assert.match(binding, /mountSkillsCommandsReference\(/);
  for (const tab of ['functions', 'format', 'tables', 'documents', 'slides', 'skills']) {
    assert.match(html, new RegExp(`data-panel-tab="${tab}"`));
  }
  assert.match(html, /data-panel-tab="functions" data-panel-label="Functions"/);
  assert.match(html, /id="function-list" class="agentic-collection" data-layout="list"/);
  assert.match(app + workbench, /item\.className = 'agentic-collection-item'/);
  // Dialogs, menus, palettes and the ribbon come from the Design System. A local one is a variant.
  const own = await Promise.all(['app', 'workbench', 'commands', 'command-dialogs', 'grid-tools', 'ribbon', 'sheet-charts', 'table-view', 'table-summary', 'record-views'].map(name => read(`sheets/${name}.mjs`)));
  assert.doesNotMatch(own.join('\n'), /\.showModal\(|createElement\('dialog'\)|agentic-dialog-shell|agentic-color-palette|addEventListener\('contextmenu'|setAttribute\('role', 'menu'\)|(?:col|row)-resize/u);
  assert.equal(await read('sheets/dist/collection-layout.css'), await read('design/collection-layout.css'));
  assert.doesNotMatch(html + app + workbench, /<style\b|\sstyle\s*=|<details|agentic-base-floating-panel|agentic-floating-panel-tab|role="tablist"/i);
});

test('upstream verification proves vendored assets equal authentic owner bytes, rejecting forks and drift', () => {
  const sha = bytes => createHash('sha256').update(bytes).digest('hex');
  const owner = 'github.com/huijoohwee/agentic-design-system';
  const sourceBytes = Buffer.from('{"tokens":[]}\n');
  const projectionBytes = Buffer.from(':root{--agentic-row-height:38px}\n');
  const toolbarBytes = Buffer.from('.agentic-toolbar{}\n');
  const layoutBytes = Buffer.from('.agentic-collection{}\n');
  const rev = 'a'.repeat(40);
  const layoutRev = 'b'.repeat(40);
  const pin = {
    profile: { owner, sourceRevision: rev, sourceSha256: `sha256:${sha(sourceBytes)}`, sourcePath: 'site/tokens/shared-ui-profile.json', registryRevision: rev, projectionSha256: `sha256:${sha(projectionBytes)}`, projectionPath: 'site/vendor/shared-ui-profile.css' },
    toolbar: { sourcePath: 'site/toolbar.css', sha256: `sha256:${sha(toolbarBytes)}` },
    collectionLayoutStyles: { sourcePath: 'site/collection-layout.css', sha256: `sha256:${sha(layoutBytes)}`, registryRevision: layoutRev },
  };
  const ownerStore = {
    [`site/tokens/shared-ui-profile.json@${rev}`]: sourceBytes,
    [`site/vendor/shared-ui-profile.css@${rev}`]: projectionBytes,
    [`site/toolbar.css@${rev}`]: toolbarBytes,
    [`site/collection-layout.css@${layoutRev}`]: layoutBytes,
  };
  const localStore = { 'shared-ui-profile.css': projectionBytes, 'toolbar.css': toolbarBytes, 'collection-layout.css': layoutBytes };
  const ownerBlob = (path, revision) => { const bytes = ownerStore[`${path}@${revision}`]; if (!bytes) throw new Error(`missing owner blob ${path}@${revision}`); return bytes; };
  const localAsset = name => { const bytes = localStore[name]; if (!bytes) throw new Error(`missing local ${name}`); return bytes; };
  const verified = verifyUpstreamAssets({ pin, localAsset, ownerBlob });
  assert.deepEqual(verified, ['shared-ui-profile.css', 'toolbar.css', 'collection-layout.css']);
  assert.throws(() => verifyUpstreamAssets({ pin, localAsset: name => name === 'toolbar.css' ? Buffer.from('fork') : localAsset(name), ownerBlob }), /vendored Design System asset differs/u);
  assert.throws(() => verifyUpstreamAssets({ pin: { ...pin, toolbar: { ...pin.toolbar, sha256: `sha256:${sha(Buffer.from('other'))}` } }, localAsset, ownerBlob }), /asset pin drift/u);
  assert.throws(() => verifyUpstreamAssets({ pin: { ...pin, profile: { ...pin.profile, owner: 'github.com/example/fork' } }, localAsset, ownerBlob }), /owner mismatch/u);
  assert.throws(() => verifyUpstreamAssets({ pin, localAsset, ownerBlob: (path, revision) => path === 'site/vendor/shared-ui-profile.css' ? Buffer.from('fork') : ownerBlob(path, revision) }), /projection differs from pinned owner bytes/u);
});
