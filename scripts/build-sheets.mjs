import { gunzipSync, gzipSync } from 'node:zlib';
import { createHash } from 'node:crypto';
import { readFile, readdir, mkdir, writeFile, rename } from 'node:fs/promises';
import { resolve, join } from 'node:path';
import { fileURLToPath } from 'node:url';
const root = fileURLToPath(new URL('..', import.meta.url)), output = resolve(root, 'sheets/dist');
const digest = value => createHash('sha256').update(value).digest('hex');
const entries = ['index.html', 'app.mjs', 'styles.css', 'record-views.mjs', 'core.mjs', 'schema.mjs', 'formula.mjs', 'storage.mjs', 'manifest.webmanifest'];
const packedModules = ['formula-library.mjs', 'sheet-commands.mjs', 'conditional-format.mjs', 'pivot.mjs', 'xml.mjs', 'exchange-layout.mjs', 'ribbon.mjs', 'grid-tools.mjs', 'commands.mjs', 'fill-series.mjs', 'formula-catalog.mjs', 'formula-parser.mjs', 'formula-engine.mjs', 'formula-v1.mjs', 'formula-stats.mjs', 'workbook-model.mjs', 'structural-edit.mjs', 'grid-editing.mjs', 'sheet-charts.mjs', 'table-summary.mjs', 'table-view.mjs', 'grid-panes.mjs', 'facade.mjs', 'exchange.mjs', 'csv.mjs', 'workbench.mjs'];
// Slides, documents, and the tools behind less used commands, are not part of the offline install: the service worker fetches and keeps them on first use.
const onDemandModules = ['slide-panel.mjs', 'presentation.mjs', 'graph-slides.mjs', 'document-panel.mjs', 'document.mjs', 'graph-document.mjs', 'data-tools.mjs', 'command-dialogs.mjs', 'print.mjs'];
const onDemandOwned = ['documentReview', 'documentReviewStyles', 'slideDeck', 'slideDeckStyles'];
// Shared styles for the ribbon, its palette, dialogs and the worksheet, in cascade order.
const surfaceStyles = ['popoverStyles', 'actionStyles', 'fieldStyles', 'dialogStyles', 'richTextStyles', 'commandRibbonStyles', 'worksheetStyles'];
const surfaceScripts = ['dropdownMenu', 'hoverText', 'color', 'commandMenu', 'commandRibbon', 'dialog', 'dialogShell', 'action', 'field', 'worksheet', 'zoomControl'];
export async function buildSheetsArtifact() {
  const files = new Map(), inputs = [];
  async function input(path) {
    const bytes = await readFile(join(root, path));
    inputs.push({ path, bytes: bytes.length, sha256: digest(bytes) }); return bytes;
  }
  for (const path of ['package.json', 'package-lock.json', 'scripts/build-sheets.mjs']) await input(path);
  for (const name of entries) files.set(name, await input(`sheets/${name}`));
  const profilePath = 'design/shared-ui-profile.css';
  const pin = JSON.parse(await input('design/shared-ui-profile.pin.json'));
  const profile = await input(profilePath);
  if (`sha256:${digest(profile)}` !== pin.profile.projectionSha256) throw new Error('Design System profile digest mismatch');
  files.set('shared-ui-profile.css', profile);
  for (const name of ['graph-slides', 'graph-document']) {
    const owner = JSON.parse(await input(`design/${name}.pin.json`));
    if (owner.repository !== 'github.com/huijoohwee/agentic-graph' || !/^[a-f0-9]{40}$/.test(owner.revision) || digest(await readFile(join(root, `sheets/${name}.mjs`))) !== owner.sha256)
      throw new Error(`Pinned Graph module digest mismatch: ${name}`);
  }
  async function ownedAsset(key, name) {
    const bytes = await input('design/' + name);
    if ('sha256:' + digest(bytes) !== pin[key].sha256) throw new Error('Design System asset digest mismatch: ' + name);
    return bytes;
  }
  // Only link the explicit imports in the pinned modules. The panel entry loads on first use.
  function afterImports(bytes, prefix) {
    const source = bytes.toString();
    if (!source.startsWith(prefix)) throw new Error('Unexpected offline module imports: ' + prefix);
    return source.slice(prefix.length);
  }
  // Expand the owner's stylesheet entry in its declared order for the offline artifact.
  // The first import is already loaded by the workbook HTML.
  const panelEntry = (await ownedAsset('panelStyles', 'panels.css')).toString();
  const cssSources = new Map(Object.entries(pin).filter(([key, asset]) =>
    key !== 'profile' && asset.sourcePath?.endsWith('.css')).map(([key, asset]) => [asset.sourcePath, key]));
  const imports = panelEntry.replace(/\/\*[\s\S]*?\*\//g, '').trim().split(/\n+/).map(line => {
    const match = /^@import "\.\/([\w/-]+\.css)";$/.exec(line.trim());
    if (!match) throw new Error('Unexpected Design System CSS entry: ' + line);
    return 'site/' + match[1];
  });
  if (imports.shift() !== pin.profile.projectionPath || new Set(imports).size !== imports.length)
    throw new Error('Invalid Design System panel stylesheet order');
  const panelStyles = [];
  const includedStyles = new Set([pin.profile.projectionPath]);
  for (const path of imports) {
    const key = cssSources.get(path);
    if (!key) throw new Error('Unpinned Design System stylesheet: ' + path);
    const css = (await ownedAsset(key, path.slice(5))).toString();
    // The offline entry already includes earlier dependencies in cascade order.
    const sealed = css.replace(/^@import "\.\/([\w/-]+\.css)";\s*/gmu, (_, source) => {
      if (!includedStyles.has('site/' + source)) throw new Error('Unresolved stylesheet dependency: ' + source);
      return '';
    });
    if (/@import\b/u.test(sealed)) throw new Error('Unexpected stylesheet import in ' + path);
    const name = path.slice(5);
    files.set(name, Buffer.from(css));
    panelStyles.push(name);
    includedStyles.add(path);
  }
  for (const key of surfaceStyles) {
    const name = pin[key].sourcePath.slice(5), css = await ownedAsset(key, name);
    for (const [, source] of css.toString().matchAll(/@import "\.\/([\w/-]+\.css)"/gu)) if (!includedStyles.has('site/' + source)) throw new Error('Unresolved stylesheet dependency: ' + source);
    files.set(name, css); panelStyles.push(name); includedStyles.add(pin[key].sourcePath);
  }
  // Chart details open in the page, outside the record view that carries its own styles. Read them from the pinned package.
  files.set('hover.css', await readFile(new URL(import.meta.resolve('agentic-design-system/hover.css')))); panelStyles.push('hover.css');
  const editor = await ownedAsset('inlineEditor', 'inline-editor.mjs');
  // Keep each owner's private bindings in its own ESM scope, including when served offline.
  for (const [key, name] of [
    ['floatingPanel', 'floating-panel.js'], ['panelSection', 'panel-section.js'],
    ['collectionLayout', 'collection-layout.js'], ['skillsCommands', 'skills-commands.js'],
    ['panelControls', 'toolbar-icons.js'], ['icons', 'icons.json'],
  ]) files.set(name, await ownedAsset(key, name));
  const surfaceNames = surfaceScripts.map(key => pin[key].sourcePath.slice(5));
  for (const [i, key] of surfaceScripts.entries()) files.set(surfaceNames[i], await ownedAsset(key, surfaceNames[i]));
  const workbookPanel = await input('sheets/workbook-panel.mjs');
  const catalog = JSON.parse(await input('sheets/invocation-catalog.json'));
  const osSpec = JSON.parse(await readFile(join(root, 'package.json'))).devDependencies['agentic-os'];
  const osPins = new Set([
    `github:${catalog.owner}#${catalog.revision}`,
    `https://codeload.github.com/${catalog.owner}/tar.gz/${catalog.revision}`,
  ]);
  if (!osPins.has(osSpec)) throw new Error('Agentic OS catalog revision drift');
  const notices = await ownedAsset('notices', 'THIRD-PARTY-NOTICES.txt');
  const app = afterImports(files.get('app.mjs'), "import { mountInlineEditor } from '../design/inline-editor.mjs';\n");
  const panelImport = "import('./workbook-panel.mjs')";
  if (!app.includes(panelImport)) throw new Error('Sheets must load the shared FloatingPanel');
  files.set('app.mjs', Buffer.concat([editor, Buffer.from('\n' + app.replaceAll(panelImport, "import('./floating-panel.mjs')"))]));
  files.set('floating-panel.mjs', Buffer.from([
    "import { mountFloatingPanel } from './floating-panel.js';",
    "import { mountSkillsCommandsReference } from './skills-commands.js';",
    'const catalog = ' + JSON.stringify({ entries: catalog.entries }) + ';',
    afterImports(workbookPanel, [
      "import { mountFloatingPanel } from '../design/floating-panel.js';",
      "import { mountSkillsCommandsReference } from '../design/skills-commands.js';",
      "import catalog from './invocation-catalog.json' with { type: 'json' };", '',
    ].join('\n')),
  ].join('\n')));
  const html = files.get('index.html').toString();
  const localStyles = '<link rel="stylesheet" href="./styles.css">';
  if (html.split(localStyles).length !== 2) throw new Error('Missing workbook stylesheet');
  files.set('index.html', Buffer.from(html.replace(localStyles,
    panelStyles.map(name => '<link rel="stylesheet" href="./' + name + '">').join('\n  ') + '\n  ' + localStyles)));
  files.set('LICENSE', await input('LICENSE'));
  const designLicense = Buffer.concat([await input('sheets/LICENSE.design-system'), Buffer.from('\n'), notices]);
  files.set('LICENSE.design-system', designLicense);
  files.set('LICENSE.base', await input('design/base-views/LICENSE'));
  const basePin = JSON.parse(await input('design/base-views/pin.json'));
  const names = ['browser-data-view.js', 'browser-data-view.css'];
  if (basePin.repository !== 'github.com/huijoohwee/agentic-base' || !/^[a-f0-9]{40}$/.test(basePin.revision))
    throw new Error('Invalid record view owner');
  const packedBuilt = ['index.html', 'styles.css', 'app.mjs', 'record-views.mjs', 'core.mjs', 'schema.mjs', 'storage.mjs', 'collection-layout.js', 'floating-panel.js', 'toolbar-icons.js', 'skills-commands.js',
    'shared-ui-profile.css', 'icons.json', 'panel-section.js', 'floating-panel.mjs', 'LICENSE', 'LICENSE.base', 'LICENSE.design-system', ...surfaceNames, ...panelStyles];
  const assets = [...files.keys()].filter(name => !packedBuilt.includes(name)).concat('artifact-digest.json').map(name => './' + name);
  const packedDigests = { ...basePin.files };
  for (const name of names) {
    const compressed = await input('design/base-views/' + name + '.gz');
    const raw = gunzipSync(compressed, { maxOutputLength: 500000 });
    if (digest(raw) !== basePin.files[name]) throw new Error('Base record view digest mismatch: ' + name);
    if (name === 'browser-data-view.css' && !raw.subarray(0, profile.length).equals(profile)) {
      throw new Error('The Base record view must embed the same Design System profile as Sheets');
    }
    if (name === 'browser-data-view.css') {
      // The Base bundle includes shared controls already loaded by Sheets.
      // Retain the Base profile and its component styles, using the pinned
      // Design System profile to verify the boundary before extracting them.
      const baseProfile = await readFile(new URL('./base-profile.css', import.meta.resolve('agentic-design-system/profile.css')));
      const componentStart = Buffer.from('.agentic-base-data-view{box-sizing:');
      const boundary = raw.indexOf(componentStart);
      if (!raw.subarray(profile.length, profile.length + baseProfile.length).equals(baseProfile)
          || boundary < profile.length + baseProfile.length || raw.indexOf(componentStart, boundary + 1) !== -1) {
        throw new Error('Unexpected Base component stylesheet boundary');
      }
      // The calendar's own rules come first in the block that is otherwise shared controls.
      const calendar = raw.subarray(profile.length + baseProfile.length, boundary).toString(), calendarEnd = calendar.indexOf('.agentic-');
      if (!calendar.startsWith('.base-data-calendar{') || !calendar.slice(0, calendarEnd).endsWith('}') || calendar.lastIndexOf('.base-calendar-') > calendarEnd) {
        throw new Error('Unexpected Base calendar stylesheet boundary');
      }
      const componentStyles = Buffer.concat([baseProfile, Buffer.from(calendar.slice(0, calendarEnd)), raw.subarray(boundary)]);
      const componentGzip = Buffer.from(gzipSync(componentStyles, { level: 9 }));
      componentGzip[9] = 255;
      packedDigests[name] = digest(componentStyles);
      files.set(name, componentStyles); files.set(name + '.gz', componentGzip);
    } else {
      files.set(name, raw); files.set(name + '.gz', compressed);
    }
  }
  for (const name of packedBuilt) {
    const raw = files.get(name), compressed = Buffer.from(gzipSync(raw, { level: 9 }));
    compressed[9] = 255; packedDigests[name] = digest(raw); files.set(name + '.gz', compressed);
  }
  const onDemandDigests = {};
  for (const name of [...packedModules, ...onDemandModules]) {
    const raw = await input('sheets/' + name);
    const compressed = Buffer.from(gzipSync(raw, { level: 9 }));
    compressed[9] = 255;
    (onDemandModules.includes(name) ? onDemandDigests : packedDigests)[name] = digest(raw);
    files.set(name, raw); files.set(name + '.gz', compressed);
  }
  for (const key of onDemandOwned) {
    const name = pin[key].sourcePath.slice(5), raw = await ownedAsset(key, name), compressed = Buffer.from(gzipSync(raw, { level: 9 }));
    compressed[9] = 255; onDemandDigests[name] = digest(raw);
    files.set(name, raw); files.set(name + '.gz', compressed);
  }
  const worker = await input('sheets/sw.js');
  inputs.sort((a, b) => a.path.localeCompare(b.path));
  const sourceDigest = digest(JSON.stringify(inputs));
  files.set('sw.js', Buffer.from(worker.toString().replace('__CACHE_REVISION__', sourceDigest.slice(0, 24))
    .replace('__ASSETS__', JSON.stringify(assets)).replace('__PACKED__', JSON.stringify(packedDigests)).replace('__ON_DEMAND__', JSON.stringify(onDemandDigests))));
  const inventory = [...files].sort(([a], [b]) => a.localeCompare(b)).map(([path, bytes]) => ({ path, bytes: bytes.length, sha256: digest(bytes) }));
  for (const entry of inventory) if (!entry.bytes || entry.bytes >= 500000) throw new Error(`Artifact chunk cap: ${entry.path}`);
  const totalBytes = inventory.reduce((sum, entry) => sum + entry.bytes, 0);
  const packedNames = [...names, ...packedBuilt, ...packedModules, ...Object.keys(onDemandDigests).flatMap(name => [name, name + '.gz'])];
  const installAssetBytes = totalBytes - packedNames.reduce((sum, name) => sum + files.get(name).length, 0);
  const artifact = { schema: 'sheets/artifact/v1', contract: 'sheets/workbook/v1', sourceDigest,
    designSystem: { revision: pin.profile.registryRevision, profileSource: pin.profile.sourceRevision, profileSha256: digest(profile), licenseSha256: digest(designLicense) },
    artifactDigest: digest(JSON.stringify(inventory)), totalBytes, installAssetBytes, baseRevision: basePin.revision, inputs, files: inventory };
  files.set('artifact-manifest.json', Buffer.from(`${JSON.stringify(artifact, null, 2)}\n`));
  // The page shows only its digest, so the full manifest stays on the server for whoever verifies a release.
  files.set('artifact-digest.json', Buffer.from(`${JSON.stringify({ artifactDigest: artifact.artifactDigest })}\n`));
  if (installAssetBytes + files.get('artifact-digest.json').length > 20_000_000) throw new Error('Offline install exceeds 20,000,000 bytes');
  return { files, manifest: artifact };
}
async function main() {
  const mode = process.argv[2]; if (!['--write', '--check'].includes(mode)) throw new Error('Use --write or --check');
  const artifact = await buildSheetsArtifact();
  let names = [];
  try { names = await readdir(output); } catch (error) { if (error.code !== 'ENOENT') throw error; }
  if (names.some(name => !artifact.files.has(name))) throw new Error('Unowned file in Sheets artifact directory');
  if (mode === '--write') await mkdir(output, { recursive: true });
  for (const [name, expected] of artifact.files) {
    const path = join(output, name);
    if (mode === '--write') { await writeFile(`${path}.tmp`, expected, { flag: 'wx' }); await rename(`${path}.tmp`, path); }
    else { const actual = await readFile(path); if (!actual.equals(expected)) throw new Error(`Sheets artifact drift: ${name}`); }
  }
  process.stdout.write(`${JSON.stringify({ ok: true, mode, bytes: artifact.manifest.totalBytes, artifactDigest: artifact.manifest.artifactDigest, files: artifact.files.size })}\n`);
}
if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) main().catch(error => { process.stderr.write(`${error.message}\n`); process.exitCode = 1; });
