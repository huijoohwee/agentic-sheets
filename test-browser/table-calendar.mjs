// Optional browser regression for the table calendar and timeline. Use an installed Playwright and a running dev server.
import assert from 'node:assert/strict';
const { chromium } = await import(process.env.PLAYWRIGHT_MODULE || 'playwright');
const url = process.argv[2] || 'http://127.0.0.1:4177/agentic-sheets/', executablePath = process.env.CHROME_PATH;
const browser = await chromium.launch(executablePath ? { executablePath } : {}), errors = [];
try {
  const context = await browser.newContext({ viewport: { width: 1280, height: 900 }, serviceWorkers: 'block', timezoneId: 'Asia/Singapore' });
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  const page = await context.newPage(); page.setDefaultTimeout(5000); page.on('pageerror', error => errors.push(error.message));
  await page.goto(url); await page.waitForFunction(() => !document.querySelector('#office-demo').disabled);
  await page.click('#office-demo');
  await page.evaluate(() => navigator.clipboard.writeText(['Task\tOwner\tStarts\tEnds', 'Kick-off\tAda\t2031-01-30\t2031-02-02', 'Review\tBo\t2031-02-10\t', 'Someday\tCy\t\t'].join('\n')));
  await page.locator('#cell-A10').click(); await page.keyboard.press(process.platform === 'darwin' ? 'Meta+v' : 'Control+v');
  await page.waitForFunction(() => document.querySelector('#cell-D11')?.textContent === '2031-02-02');
  await page.getByRole('tab', { name: 'Data', exact: true }).click(); await page.getByRole('button', { name: 'Table views' }).click();
  const host = page.locator('#relational-table-host'), layouts = host.getByLabel('View layout'), calendarButton = page.locator('#tables-studio').getByRole('button', { name: 'Calendar', exact: true });
  const select = label => page.getByLabel(label, { exact: true });
  await host.getByText('5 record(s)').waitFor();
  assert.deepEqual(await layouts.locator('option').evaluateAll(list => list.map(option => option.value)), ['table', 'multiDimensional', 'kanban'], 'no calendar without dates');
  for (const hidden of [calendarButton, select('Table date start'), select('Table date end')]) assert.equal(await hidden.isVisible(), false);

  await page.getByLabel('New table name').fill('Schedule'); await page.getByLabel('Source worksheet range').fill('A10:D13');
  await page.getByRole('button', { name: 'Promote range to table' }).click(); await host.getByText('3 record(s)').waitFor();
  await calendarButton.click(); await host.getByLabel('Calendar 2031-01', { exact: true }).waitFor();
  const placed = () => host.locator('.base-calendar-day').evaluateAll(days => days.filter(day => day.querySelector('[data-calendar-record]')).map(day => day.querySelector('time').dateTime.slice(5)));
  assert.deepEqual(await placed(), ['01-30']);
  await select('Table date end').selectOption({ label: 'Ends: Ends' });
  await page.waitForFunction(() => document.querySelector('#relational-table-host').shadowRoot.querySelectorAll('.base-calendar-day [data-calendar-record]').length === 3);
  await host.getByLabel('Next month').click(); await host.getByLabel('Calendar 2031-02', { exact: true }).waitFor();
  assert.deepEqual(await placed(), ['01-30', '01-31', '02-01', '02-02', '02-10']);
  await host.getByText('Unscheduled (1)').waitFor(); await host.getByText('Asia/Singapore').waitFor();
  await host.getByRole('button', { name: 'Open record: Review' }).click(); assert.equal(await host.locator('dialog[open]').count(), 0);
  await host.getByLabel('Calendar 2031-02', { exact: true }).waitFor();
  assert.equal(await host.locator('[draggable="true"], .base-calendar-new-row').count(), 0, 'the calendar is read-only');

  // The timeline uses the same date columns, and it is read-only too.
  const timelineButton = page.locator('#tables-studio').getByRole('button', { name: 'Timeline', exact: true });
  await timelineButton.click();
  const bars = host.locator('[data-timeline-record]');
  await bars.first().waitFor();
  assert.equal(await layouts.inputValue(), 'timeline');
  assert.equal(await bars.count(), 2);
  assert.equal(await host.getByLabel('Timeline start').inputValue(), '2031-01-01');
  assert.equal(await host.locator('[data-movable]').count(), 0, 'the timeline is read-only');
  await host.getByText('Unscheduled (1)').waitFor(); await host.getByText('Asia/Singapore').waitFor();
  await host.getByLabel('Timeline scale').selectOption('year');
  await host.getByRole('button', { name: 'Later dates' }).click();
  await host.getByText('No records between these dates.').waitFor(); await host.getByText('Other dates (2)').waitFor();
  await host.getByRole('button', { name: 'Earlier dates' }).click(); await bars.first().waitFor();
  if (process.argv[4]) await page.screenshot({ path: process.argv[4] });

  await select('Relational table').selectOption('orders_table'); await host.getByText('5 record(s)').waitFor();
  assert.equal(await layouts.inputValue(), 'table'); assert.equal(await calendarButton.isVisible(), false); assert.equal(await timelineButton.isVisible(), false);
  await page.waitForFunction(() => document.querySelector('#status').textContent.endsWith('saved on this device'));
  await page.reload(); await page.getByRole('tab', { name: 'Data', exact: true }).click(); await page.getByRole('button', { name: 'Table views' }).click();
  await select('Relational table').selectOption({ label: 'Schedule' }); await calendarButton.click();
  assert.equal(await select('Table date end').locator('option:checked').textContent(), 'Ends: Ends');
  if (process.argv[3]) await page.screenshot({ path: process.argv[3] });
  assert.deepEqual(errors, []); console.log(JSON.stringify({ ok: true }));
} finally { await browser.close(); }
