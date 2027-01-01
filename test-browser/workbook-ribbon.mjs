// Optional browser regression for the ribbon, its dialogs and the grid tools. Use an installed Playwright and a running local dev server.
import assert from 'node:assert/strict';
const { chromium } = await import(process.env.PLAYWRIGHT_MODULE || 'playwright');
const url = process.argv[2] || 'http://127.0.0.1:4177/agentic-sheets/', browser = await chromium.launch();
const SALES = { A1: 'Region', B1: 'Amount', A2: 'North', B2: 10, A3: 'South', B3: 30, A4: 'North', B4: 20 };

/** Each check has its own browser context, so they run at the same time without sharing a workbook. */
async function open(cells = SALES, options = {}) {
  const context = await browser.newContext({ viewport: { width: 1440, height: 900 }, serviceWorkers: 'block', ...options }); await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  const page = await context.newPage(), errors = []; page.setDefaultTimeout(5000); page.on('pageerror', error => errors.push(error.message)); page.on('console', message => { if (message.type() === 'error') errors.push(message.text()); });
  await page.goto(url); await page.waitForFunction(() => !document.querySelector('#office-demo').disabled); await page.click('#blank');
  await page.waitForFunction(() => !document.querySelector('#editor-fieldset').disabled); await page.getByRole('tab', { name: 'Home', exact: true }).click(); await page.locator('#cell-J9').click(); await page.keyboard.press('Control+b'); await page.waitForFunction(() => window.__agenticSheetsFacade.getActiveWorkbook().save().name === 'Local workbook'); await page.keyboard.press('Control+b');
  await page.evaluate(values => window.__agenticSheetsFacade.executeCommand({ type: 'setCells', cells: values }), cells);
  const cell = address => page.locator('#cell-' + address), dialog = page.locator('dialog[open]');
  const ui = { page, cell, dialog, tab: name => page.getByRole('tab', { name, exact: true }).click(), press: name => page.getByRole('button', { name, exact: true }).click(), item: name => page.getByRole('menuitem', { name, exact: true }).click(), ask: name => dialog.getByRole('button', { name, exact: true }).click(),
    async select(from, to = from) { await cell(from).click(); if (to !== from) await cell(to).click({ modifiers: ['Shift'] }); },
    async shows(expected) { await page.waitForFunction(want => Object.entries(want).every(([address, value]) => document.getElementById('cell-' + address)?.innerText.trim() === value), expected).catch(async () => assert.deepEqual(Object.fromEntries(await Promise.all(Object.keys(expected).map(async address => [address, (await cell(address).innerText()).trim()]))), expected)); },
    sheet: () => page.evaluate(() => { const book = window.__agenticSheetsFacade.getActiveWorkbook().save(); return book.sheets[book.activeSheetId]; }),
    async close() { assert.deepEqual(errors, []); await context.close(); } };
  return ui;
}
const checks = {
  async 'default boxes'() {
    const context = await browser.newContext({ viewport: { width: 1440, height: 900 }, serviceWorkers: 'block' }), page = await context.newPage(); page.setDefaultTimeout(5000);
    await page.goto(url); await page.click('#sample'); await page.getByRole('tab', { name: 'Home', exact: true }).click(); await page.locator('#cell-D2').click();
    assert.deepEqual([await page.getByLabel('Font size').inputValue(), await page.getByLabel('Number format', { exact: true }).inputValue()], ['11', 'general'], 'a plain workbook shows the default size'); await context.close();
  },
  async 'looks and undo'() {
    const { page, cell, press, item, select, sheet, tab, close } = await open();
    await select('A1', 'B1'); await press('Bold'); await press('Fill color'); await press('Borders choices'); await item('Outside borders');
    assert.deepEqual((await sheet()).styles.A1, { bold: true, fill: 'FFEB9C', border: 'left:thin top:thin bottom:thin' }); assert.equal(await page.getByRole('button', { name: 'Bold' }).getAttribute('aria-pressed'), 'true');
    await select('A2'); await page.keyboard.press('Control+i'); assert.equal((await sheet()).styles.A2.italic, true); await page.click('#undo-action'); assert.equal((await sheet()).styles.A2, undefined);
    await select('A1'); await press('Format painter'); await cell('D1').click(); await page.waitForFunction(() => getComputedStyle(document.querySelector('#cell-D1')).backgroundColor === 'rgb(255, 235, 156)');
    await select('B2', 'B4'); await press('Conditional formatting'); await item('Color scales'); await item('Red to green'); assert.equal(await cell('B3').evaluate(node => getComputedStyle(node).backgroundColor), 'rgb(99, 190, 123)');
    await press('Currency'); assert.equal(await cell('B3').innerText(), '$30'); await press('More decimals'); assert.equal((await cell('B3').innerText()).trim(), '$30.000');
    await tab('View'); await page.getByRole('checkbox', { name: 'Gridlines' }).uncheck(); assert.equal((await sheet()).view.gridlines, false); await close();
  },
  async 'typing, filling and copying'() {
    const { page, cell, press, item, select, shows, sheet, tab, close } = await open({ ...SALES, D1: 1, D2: 3 });
    await select('B5'); await press('AutoSum'); await page.keyboard.press('Enter'); await shows({ B5: '60' });
    await select('D1', 'D2'); const handle = await page.locator('.agentic-fill-handle').boundingBox(), goal = await cell('D5').boundingBox(); await page.mouse.move(handle.x + 4, handle.y + 4); await page.mouse.down(); await page.mouse.move(goal.x + 20, goal.y + 10, { steps: 4 }); await page.mouse.up(); await shows({ D3: '5', D5: '9' });
    await select('B5'); await press('Copy'); await select('F3'); await press('Paste choices'); await item('Values'); await shows({ F3: '60' }); assert.equal((await sheet()).cells.F3.type, 'number');
    await cell('A2').click({ button: 'right' }); await item('Insert'); await item('Rows'); await shows({ A2: '', A3: 'North', B6: '60' }); await page.click('#undo-action'); await shows({ A2: 'North' });
    await page.locator('#name-box').fill('H4'); await page.keyboard.press('Enter'); await page.keyboard.type('Ada Lovelace'); await page.keyboard.press('Enter'); await page.keyboard.type('Grace Hopper'); await page.keyboard.press('Enter'); await select('I4'); await page.keyboard.type('Ada'); await page.keyboard.press('Enter'); await select('I4'); await tab('Data'); await press('Fill by example'); await shows({ I5: 'Grace' }); await close();
  },
  async 'sorting, filtering and cleaning'() {
    const { page, cell, press, ask, item, select, shows, tab, dialog, sheet, close } = await open(); await tab('Data'); await select('A2'); await press('Filter'); await page.getByRole('button', { name: 'Filter Region' }).click(); await item('Choose values…'); await dialog.getByRole('checkbox', { name: 'South' }).uncheck(); await ask('Apply');
    await cell('A3').waitFor({ state: 'hidden' }); assert.equal(await cell('A4').isVisible(), true); await press('Clear filter'); await cell('A3').waitFor(); await press('Filter'); assert.equal((await sheet()).filter, null);
    await press('Sort'); await dialog.getByLabel('Then by').first().selectOption('1'); await dialog.getByLabel('Order').nth(1).selectOption('desc'); await ask('Sort'); await shows({ A2: 'North', B2: '20', B3: '10', A4: 'South' });
    await select('A1'); await press('Remove duplicates'); await dialog.getByRole('checkbox', { name: 'Amount (B)' }).uncheck(); await ask('Remove'); await shows({ A3: 'South', A4: '' }); assert.match(await page.textContent('#status'), /Removed 1 repeated row/);
    await select('A2', 'A3'); await press('Data validation'); await dialog.getByLabel('List').fill('North, South'); await ask('Apply'); assert.deepEqual((await sheet()).validations['A2:A3'], { kind: 'oneOf', values: ['North', 'South'] });
    await select('A8', 'A9'); await press('Group'); await item('Rows'); await press('Hide detail'); await cell('A8').waitFor({ state: 'hidden' }); await select('A1'); await press('Show detail'); await cell('A8').waitFor(); await close();
  },
  async 'formulas and what if'() {
    const { page, cell, press, ask, select, shows, tab, dialog, close } = await open({ ...SALES, F1: '=B2*2' }); await tab('Formulas'); await select('F1'); await press('Cells this reads'); await page.locator('#cell-B2[data-agentic-reference="1"]').waitFor(); await press('Explain formula'); await dialog.getByText('B2 = 10').waitFor(); await ask('Done');
    await press('Define name'); await dialog.getByLabel('Name').fill('Double'); await ask('Save name'); await select('A1'); await page.locator('#name-box').fill('double'); await page.keyboard.press('Enter'); assert.equal(await cell('F1').getAttribute('aria-selected'), 'true');
    await page.getByRole('checkbox', { name: 'Show formulas' }).check(); await shows({ F1: '=B2*2' }); await page.getByRole('checkbox', { name: 'Show formulas' }).uncheck();
    await tab('Data'); await press('Goal seek'); await dialog.getByLabel('Equal to').fill('100'); await dialog.getByLabel('By changing').fill('F1'); await ask('Find'); await dialog.getByText('must hold a plain number').waitFor(); await dialog.getByLabel('By changing').fill('B2'); await ask('Find'); await shows({ B2: '50', F1: '100' });
    await select('A1'); await page.keyboard.press('Control+f'); await dialog.getByRole('textbox', { name: 'Find' }).fill('South'); await ask('Find next'); await dialog.getByText(/1 found\. Showing .*A3/).waitFor(); await page.keyboard.press('Escape'); await close();
  },
  async 'inserting, sheets and protection'() {
    const { page, cell, press, ask, item, select, shows, tab, dialog, sheet, close } = await open(); await select('A1'); await tab('Insert'); await press('Pivot table'); await ask('Create'); await shows({ A2: 'North', B2: '30', B4: '60' });
    const first = page.locator('#sheet-tabs button').first(); await first.click(); await shows({ A2: 'North', B2: '10' }); await first.dblclick(); await dialog.getByLabel('Name').fill('Data'); await ask('Rename'); assert.equal(await first.innerText(), 'Data');
    await select('A1', 'B4'); await press('Column'); await page.locator('#sheet-charts > li').waitFor(); await select('B2', 'B4'); await press('Line sparkline'); await ask('Insert'); await cell('C2').locator('svg').waitFor();
    await select('G5'); await press('Link'); await dialog.getByLabel('Address').fill('example.com'); await ask('Save link'); assert.equal(await cell('G5').locator('a').getAttribute('href'), 'https://example.com');
    await tab('Review'); await press('Protect sheet'); await ask('Protect'); await select('A2'); await page.keyboard.type('x'); await page.keyboard.press('Enter'); await page.waitForFunction(() => document.querySelector('#error').textContent.includes('protected')); await page.keyboard.press('Escape'); await press('Protect sheet'); assert.equal((await sheet()).protection, null);
    await tab('Home'); await select('B1'); await press('Size and hide'); await item('Hide columns'); await cell('B2').waitFor({ state: 'hidden' }); assert.equal(await cell('C1').getAttribute('aria-selected'), 'true', 'the selection leaves a hidden column'); await page.keyboard.press('ArrowLeft'); assert.equal(await cell('A1').getAttribute('aria-selected'), 'true', 'arrow keys step over a hidden column'); await close();
  },
  async 'every command answers'() {
    // Each ribbon control and menu entry must belong to a command, so nothing in the ribbon is dead.
    const { page, tab, close } = await open(); const unknown = [];
    page.on('console', message => { if (/Unknown command/.test(message.text())) unknown.push(message.text()); });
    for (const name of ['Home', 'Insert', 'Page Layout', 'Formulas', 'Data', 'Review', 'View']) { await tab(name); const menus = page.locator('.agentic-ribbon-page:not([hidden]) [aria-haspopup="menu"]'); for (let i = 0; i < await menus.count(); i++) { await menus.nth(i).click(); assert.ok(await page.getByRole('menu').getByRole('menuitem').count() > 0); await page.keyboard.press('Escape'); } }
    assert.deepEqual(unknown, []); await close();
  },
  async 'dark phone'() {
    const { page, cell, select, tab, press, close } = await open(SALES, { viewport: { width: 375, height: 812 }, hasTouch: true, isMobile: true, colorScheme: 'dark' });
    assert.ok(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth)); assert.ok((await page.locator('#grid-section').boundingBox()).height >= 190);
    await select('A1'); await tab('Home'); await press('Bold'); assert.equal(await cell('A1').getAttribute('data-bold'), 'true'); await close();
  },
};
try {
  const results = await Promise.allSettled(Object.entries(checks).map(async ([name, run]) => { await run().catch(failure => { failure.message = `${name}: ${failure.message}`; throw failure; }); console.log(name + ' passed'); }));
  const failed = results.filter(result => result.status === 'rejected'); if (failed.length) { for (const { reason } of failed) console.error(reason.message.split('\n').slice(0, 7).join('\n')); process.exitCode = 1; }
} finally { await browser.close(); }
