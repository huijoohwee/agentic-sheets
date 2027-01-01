// Optional browser regression for grid editing. Use an installed Playwright and a running local dev server.
import assert from 'node:assert/strict';
const { chromium } = await import(process.env.PLAYWRIGHT_MODULE || 'playwright');
const url = process.argv[2] || 'http://127.0.0.1:4177/agentic-sheets/';
const browser = await chromium.launch();
const MOD = process.platform === 'darwin' ? 'Meta' : 'Control';
const ribbonTab = (page, name) => page.getByRole('tab', { name, exact: true }).click(), ribbonMenu = async (page, button, item) => { await page.getByRole('button', { name: button, exact: true }).click(); await page.getByRole('menuitem', { name: item, exact: true }).click(); };

async function open(options = {}) {
  const context = await browser.newContext({ viewport: { width: 1280, height: 900 }, serviceWorkers: 'block', ...options });
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  const page = await context.newPage(), errors = []; page.setDefaultTimeout(5000);
  page.on('pageerror', error => errors.push(error.message));
  await page.goto(url); await page.waitForFunction(() => !document.querySelector('#office-demo').disabled);
  const cell = address => page.locator('#cell-' + address);
  return { context, page, errors, cell, press: (...keys) => keys.reduce((run, key) => run.then(() => page.keyboard.press(key)), Promise.resolve()),
    text: (address, expected) => page.waitForFunction(([id, value]) => document.getElementById(id)?.textContent === value, ['cell-' + address, expected]),
    selected: () => page.evaluate(() => document.querySelector('td[aria-selected="true"]').id.slice(5)), input: () => page.locator('#cell-input').inputValue(),
    saved: () => page.waitForFunction(() => document.querySelector('#status').textContent.endsWith('saved on this device')) };
}
const checks = {
  async 'basic workbook'() {
    const { context, page, errors, cell, press, text, selected, input } = await open();
    await page.click('#sample'); await text('D4', '80');
    await cell('B2').click(); await page.keyboard.type('7'); await press('Enter'); await text('D4', '205'); assert.equal(await selected(), 'B3');
    await page.keyboard.type('4'); await press('Tab'); await text('D4', '215'); assert.equal(await selected(), 'C3');
    await cell('B2').click(); await cell('D3').click({ modifiers: ['Shift'] }); await press('Delete'); await text('D4', '0');
    await page.click('#undo-action'); await text('D4', '215'); await page.click('#redo-action'); await text('D4', '0'); await page.click('#undo-action'); await text('D4', '215');
    await cell('D2').click(); await press(MOD + '+c'); await cell('E3').click(); await press(MOD + '+v'); await text('E3', '400'); assert.equal(await input(), '=C3*D3');
    await cell('B2').click(); await press(MOD + '+x'); await cell('B5').click(); await press(MOD + '+v'); await text('B5', '7'); await text('D4', '215');
    await cell('D2').click(); assert.equal(await input(), '=B5*C2');
    assert.deepEqual(errors, []); await context.close();
  },
  async 'keyboard and selection'() {
    const { context, page, errors, cell, press, selected } = await open();
    await page.click('#office-demo'); await cell('A1').click();
    await press('ArrowRight'); assert.equal(await selected(), 'F1');
    await cell('B2').click(); await press('ArrowUp'); assert.equal(await selected(), 'A1');
    await cell('A3').click(); await press(MOD + '+ArrowDown'); assert.equal(await selected(), 'A8');
    await press('End'); assert.equal(await selected(), 'C8'); await press('Home'); assert.equal(await selected(), 'A8');
    await press('Tab'); assert.equal(await selected(), 'B8'); await press('Escape', 'Tab');
    assert.equal(await page.evaluate(() => Boolean(document.activeElement.closest('[role="grid"]'))), false);
    await page.locator('#column-head th').nth(3).click(); assert.match(await page.textContent('#selection-summary'), /^C1:C\d+: Count 7/);
    assert.equal(await page.evaluate(() => document.querySelector('#grid-section').scrollTop), 0);
    const at = async address => { const box = await cell(address).boundingBox(); return [box.x + box.width / 2, box.y + box.height / 2]; };
    await page.mouse.move(...await at('B3')); await page.mouse.down(); await page.mouse.move(...await at('C4')); await page.mouse.move(...await at('D5')); await page.mouse.up();
    assert.match(await page.textContent('#selection-summary'), /^B3:D5: Count 9/); assert.equal(await page.evaluate(() => getSelection().toString()), '');
    assert.deepEqual(errors, []); await context.close();
  },
  async 'saving, tables and charts'() {
    const { context, page, errors, cell, press, text, saved, input } = await open();
    await page.click('#office-demo'); await page.evaluate(() => navigator.clipboard.writeText('Region\tUnits\nNorth\t12\n"East\nWest"\t9'));
    await cell('A10').click(); await press(MOD + '+v'); await text('B12', '9');
    await ribbonTab(page, 'Insert'); await page.getByRole('button', { name: 'Column', exact: true }).click();
    const plot = page.getByRole('group', { name: 'Units, column chart of A10:B12' }), points = page.locator('[data-agentic-base-dashboard-chart-hit]');
    await plot.waitFor(); await points.first().waitFor(); assert.equal(await points.count(), 2);
    await ribbonTab(page, 'Home'); await ribbonMenu(page, 'Size and hide', 'Column width…'); await page.getByLabel('Pixels').fill('240'); await page.getByRole('button', { name: 'Apply' }).click();
    await cell('A1').click(); await ribbonMenu(page, 'Insert', 'Rows'); await page.getByRole('group', { name: 'Units, column chart of A11:B13' }).waitFor();
    await cell('B4').click(); assert.equal(await input(), "='Revenue & Items'!F6"); await saved();
    await page.reload(); await text('B13', '9'); await points.first().waitFor(); await saved();
    await points.first().hover(); await page.getByRole('tooltip').or(page.locator('.agentic-hover-panel')).first().waitFor();
    const peer = await context.newPage(); await peer.goto(url); await peer.waitForFunction(() => document.querySelector('#cell-B13')?.textContent === '9');
    await cell('B13').click(); await page.keyboard.type('11'); await press('Enter'); await saved();
    await peer.locator('#cell-B13').click(); await peer.keyboard.type('99'); await peer.keyboard.press('Enter');
    await peer.waitForFunction(() => document.querySelector('#error').textContent.includes('CONFLICT'));
    await page.reload(); await text('B13', '11');
    await ribbonTab(page, 'File'); await page.click('#office-demo'); await text('B13', ''); await page.click('#undo-action'); await text('B13', '11');
    assert.deepEqual(errors, []); await context.close();
  },
  async 'frozen panes and column edges'() {
    const { context, page, errors, cell, press, saved } = await open({ viewport: { width: 700, height: 760 }, colorScheme: 'dark' });
    await page.click('#office-demo'); await page.locator('#cell-A2[data-agentic-table-frozen="start"]').waitFor();
    await cell('B3').click(); await ribbonTab(page, 'View'); const toggle = page.getByRole('button', { name: 'Freeze panes', exact: true }); await toggle.click();
    await page.locator('td[data-agentic-table-frozen]').first().waitFor({ state: 'detached' }); await toggle.click(); await page.locator('#cell-A2[data-agentic-table-frozen="both"]').waitFor();
    const place = id => page.evaluate(name => { const box = document.getElementById(name).getBoundingClientRect(), port = document.querySelector('#grid-section').getBoundingClientRect(); return [Math.round(box.left - port.left), Math.round(box.top - port.top)]; }, 'cell-' + id);
    const still = await place('A2'), beside = await place('A6'), above = await place('C2');
    await page.evaluate(() => { const port = document.querySelector('#grid-section'); port.scrollTop = 90; port.scrollLeft = 120; });
    assert.deepEqual(await place('A2'), still); assert.equal((await place('A6'))[0], beside[0]); assert.notEqual((await place('A6'))[1], beside[1]);
    assert.equal((await place('C2'))[1], above[1]); assert.notEqual((await place('C2'))[0], above[0]);
    await cell('D8').click(); await press('ArrowUp', 'ArrowUp', 'ArrowUp', 'ArrowUp', 'ArrowUp', 'ArrowLeft', 'ArrowLeft');
    const [left, top] = await place('B3'), pinned = await cell('A2').boundingBox(); assert.ok(left >= still[0] + pinned.width - 2 && top >= still[1] + pinned.height - 2, 'a pinned pane covers the selected cell');
    await page.evaluate(() => { document.querySelector('#grid-section').scrollLeft = 0; });
    const edge = page.getByRole('separator', { name: 'Resize column B' }), wide = async () => Math.round((await cell('B3').boundingBox()).width);
    await edge.scrollIntoViewIfNeeded(); const box = await edge.boundingBox();
    const chosen = await page.locator('#selection-summary').textContent();
    await page.mouse.move(box.x + 3, box.y + 9); await page.mouse.down(); await page.mouse.move(box.x + 43, box.y + 9, { steps: 4 }); await page.mouse.up(); await saved();
    const grown = await wide(); assert.equal(grown, Number(await edge.getAttribute('aria-valuenow'))); assert.ok(grown > 130, String(grown));
    assert.equal(await page.locator('#selection-summary').textContent(), chosen);
    await page.reload(); await page.locator('#cell-A2[data-agentic-table-frozen="both"]').waitFor(); assert.equal(await wide(), grown);
    await edge.dblclick(); await page.waitForFunction(width => Math.round(document.querySelector('#cell-B3').getBoundingClientRect().width) !== width, grown);
    assert.deepEqual(errors, []); await context.close();
    const phone = await open({ viewport: { width: 375, height: 812 } }); await phone.page.click('#office-demo'); await phone.page.locator('#cell-A1[data-agentic-table-frozen="block"]').waitFor();
    await phone.page.locator('#cell-A5[data-agentic-table-frozen="start"]').waitFor(); await phone.page.evaluate(() => window.__agenticSheetsFacade.executeCommand({ type: 'setColumnWidth', column: 0, width: 300 }));
    // A first column that would cover most of a phone is let go, so the rest of the sheet can still be reached.
    await phone.page.locator('#cell-A5:not([data-agentic-table-frozen])').waitFor(); await phone.context.close();
  },
  async 'table summary'() {
    const { context, page, errors } = await open();
    await page.click('#office-demo'); await ribbonTab(page, 'Data'); await page.getByRole('button', { name: 'Table views' }).click();
    const host = page.locator('#table-summary-host'), text = expected => page.waitForFunction(value => document.querySelector('#table-summary-host').shadowRoot?.textContent.includes(value), expected);
    await page.getByLabel('Summary rows').selectOption({ label: 'Rows: Region' }); await page.getByLabel('Summary columns').selectOption({ label: 'Columns: Stage' }); await text('$517,000');
    assert.match(await host.locator('tr', { hasText: 'Americas' }).innerText(), /\$145,000[\s\S]*\$64,000[\s\S]*\$209,000/);
    await page.getByLabel('Summary measure').selectOption('count'); assert.equal(await page.getByLabel('Summary values').isHidden(), true);
    await page.waitForFunction(() => !document.querySelector('#table-summary-host').shadowRoot.textContent.includes('$'));
    await page.locator('#table-select').selectOption({ label: 'Enterprise Accounts' }); await text('Strategic');
    assert.deepEqual(errors, []); await context.close();
  },
  async 'phone'() {
    const { context, page, errors, cell, text, selected } = await open({ viewport: { width: 375, height: 812 }, hasTouch: true, isMobile: true, colorScheme: 'dark' });
    await page.tap('#sample'); await text('D4', '80'); await cell('B2').tap(); await cell('B2').tap(); await page.keyboard.type('3'); await page.keyboard.press('Enter');
    await text('D4', '605'); assert.equal(await selected(), 'B3');
    assert.ok((await page.locator('#cell-input').boundingBox()).width > 100);
    assert.ok(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth)); assert.deepEqual(errors, []); await context.close();
  },
};
try {
  const results = await Promise.allSettled(Object.entries(checks).map(async ([name, run]) => { await run(); console.log(name + ' passed'); }));
  const failed = results.filter(result => result.status === 'rejected');
  if (failed.length) throw new AggregateError(failed.map(result => result.reason), failed.map(result => result.reason.message).join('\n---\n'));
} finally { await browser.close(); }
