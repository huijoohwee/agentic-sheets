// Optional browser regression for grid editing. Use an installed Playwright and a running local dev server.
import assert from 'node:assert/strict';
const { chromium } = await import(process.env.PLAYWRIGHT_MODULE || 'playwright');
const url = process.argv[2] || 'http://127.0.0.1:4177/agentic-sheets/';
const browser = await chromium.launch();
const MOD = process.platform === 'darwin' ? 'Meta' : 'Control';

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
    await page.locator('#column-head th').nth(3).click(); assert.match(await page.textContent('#selection-summary'), /^Selection C1:C\d+: Count 7/);
    const at = async address => { const box = await cell(address).boundingBox(); return [box.x + box.width / 2, box.y + box.height / 2]; };
    await page.mouse.move(...await at('B3')); await page.mouse.down(); await page.mouse.move(...await at('C4')); await page.mouse.move(...await at('D5')); await page.mouse.up();
    assert.match(await page.textContent('#selection-summary'), /^Selection B3:D5: Count 9/); assert.equal(await page.evaluate(() => getSelection().toString()), '');
    assert.deepEqual(errors, []); await context.close();
  },
  async 'saving, tables and charts'() {
    const { context, page, errors, cell, press, text, saved, input } = await open();
    await page.click('#office-demo'); await page.evaluate(() => navigator.clipboard.writeText('Region\tUnits\nNorth\t12\n"East\nWest"\t9'));
    await cell('A10').click(); await press(MOD + '+v'); await text('B12', '9');
    await page.click('#open-office'); await page.getByRole('button', { name: 'Insert chart from selection' }).click();
    const plot = page.getByRole('group', { name: 'Units, column chart of A10:B12' }), points = page.locator('[data-agentic-base-dashboard-chart-hit]');
    await plot.waitFor(); await points.first().waitFor(); assert.equal(await points.count(), 2);
    await page.locator('#format-studio').getByLabel('Column width in pixels').fill('240'); await page.getByRole('button', { name: 'Set width', exact: true }).click();
    await cell('A1').click(); await page.getByRole('button', { name: 'Insert rows above' }).click(); await page.getByRole('group', { name: 'Units, column chart of A11:B13' }).waitFor();
    await cell('B4').click(); assert.equal(await input(), "='Revenue & Items'!F6"); await saved();
    await page.reload(); await text('B13', '9'); await points.first().waitFor(); await saved();
    await points.first().hover(); await page.getByRole('tooltip').or(page.locator('.agentic-hover-panel')).first().waitFor();
    const peer = await context.newPage(); await peer.goto(url); await peer.waitForFunction(() => document.querySelector('#cell-B13')?.textContent === '9');
    await cell('B13').click(); await page.keyboard.type('11'); await press('Enter'); await saved();
    await peer.locator('#cell-B13').click(); await peer.keyboard.type('99'); await peer.keyboard.press('Enter');
    await peer.waitForFunction(() => document.querySelector('#error').textContent.includes('CONFLICT'));
    await page.reload(); await text('B13', '11');
    await page.click('#office-demo'); await text('B13', ''); await page.click('#undo-action'); await text('B13', '11');
    assert.deepEqual(errors, []); await context.close();
  },
  async 'table summary'() {
    const { context, page, errors } = await open();
    await page.click('#office-demo'); await page.click('#open-office'); await page.getByRole('tab', { name: 'Tables' }).click();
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
