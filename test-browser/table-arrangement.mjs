// Optional browser regression for searching, filtering, sorting and grouping a table. Use an installed Playwright and a running dev server.
import assert from 'node:assert/strict';
const { chromium } = await import(process.env.PLAYWRIGHT_MODULE || 'playwright');
const url = process.argv[2] || 'http://127.0.0.1:4177/agentic-sheets/', executablePath = process.env.CHROME_PATH;
const browser = await chromium.launch(executablePath ? { executablePath } : {}), errors = [];
try {
  const page = await (await browser.newContext({ viewport: { width: 1280, height: 900 }, serviceWorkers: 'block' })).newPage();
  page.setDefaultTimeout(5000); page.on('pageerror', error => errors.push(error.message));
  await page.goto(url); await page.waitForFunction(() => !document.querySelector('#office-demo').disabled);
  await page.click('#office-demo'); await page.getByRole('tab', { name: 'Data', exact: true }).click(); await page.getByRole('button', { name: 'Table views' }).click();
  const host = page.locator('#relational-table-host'), summary = page.locator('#table-summary-host');
  const choose = (label, value) => page.getByLabel(label, { exact: true }).selectOption(value);
  const orders = expected => page.waitForFunction(list => {
    const rows = [...document.querySelector('#relational-table-host').shadowRoot.querySelectorAll('tbody tr')];
    return JSON.stringify(rows.map(row => row.textContent.match(/ORD-\d+/)?.[0]).filter(Boolean)) === JSON.stringify(list);
  }, expected.map(number => `ORD-${number}`));
  await orders([101, 102, 103, 104, 105]);
  await choose('Table sort column', 'amount'); await orders([104, 105, 102, 103, 101]);
  await choose('Table sort order', 'desc'); await orders([101, 103, 102, 105, 104]);
  await choose('Table filter column', 'region'); await orders([101, 104]);
  await choose('Table filter value', { label: 'EMEA' }); await orders([102, 105]);
  await host.getByText('2 of 5 record(s)').waitFor();
  await page.waitForFunction(() => /\$170,000/.test(document.querySelector('#table-summary-host').shadowRoot?.textContent ?? ''));
  await page.getByLabel('Search table records').fill('pipeline');
  await page.getByText('No records match the search or filter.').waitFor(); assert.equal(await summary.isVisible(), false);
  await page.getByLabel('Search table records').fill(''); await orders([102, 105]);
  await choose('Table filter column', ''); await choose('Table board column', 'product'); await page.getByRole('button', { name: 'Kanban' }).click();
  await host.getByRole('region', { name: 'Group: Data Fabric' }).or(host.locator('[aria-label="Group: Data Fabric"]')).first().waitFor();
  await page.waitForFunction(() => document.querySelector('#status').textContent.endsWith('saved on this device'));
  await page.reload(); await page.getByRole('tab', { name: 'Data', exact: true }).click(); await page.getByRole('button', { name: 'Table views' }).click();
  await orders([101, 103, 102, 105, 104]); assert.equal(await page.getByLabel('Table board column').inputValue(), 'product');
  await choose('Relational table', 'accounts_table'); await page.waitForFunction(() => document.querySelector('[aria-label="Table sort column"]').value === '');
  assert.deepEqual(errors, []); console.log(JSON.stringify({ ok: true }));
} finally { await browser.close(); }
