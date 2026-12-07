import test from 'node:test';
import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import { createWorkbookFacade } from 'agentic-sheets/facade';
import { projectCells } from '../sheets/record-views.mjs';
import { buildSheetsArtifact } from '../scripts/build-sheets.mjs';

test('record projections retain cell coordinates, calculated errors and literal display values', () => {
  const text = '<b>text</b>';
  const rows = projectCells({ A10: { type: 'formula' }, AA1: { type: 'text' }, B1: { type: 'boolean' } },
    { A10: { error: 'DIV_ZERO', display: '#DIV/0!' }, AA1: { value: text }, B1: { value: false } });
  assert.deepEqual(rows.map(row => row.cells), [['B1', 'B', 'boolean', 'false'], ['AA1', 'AA', 'text', text], ['A10', 'A', 'formula', '#DIV/0!']]);
});
test('the installed workbook includes all three owner views within its transfer budget', async () => {
  const { files, manifest } = await buildSheetsArtifact();
  assert.ok(manifest.installAssetBytes + files.get('artifact-manifest.json').length < 400000);
  for (const name of ['browser-data-view.js', 'browser-data-view.css']) {
    assert.ok(files.get(name).length < 500000);
    assert.ok(files.get(name + '.gz').length < files.get(name).length);
    assert.ok(files.get('sw.js').includes(manifest.files.find(file => file.path === name).sha256));
  }
});

test('public formula references preserve compiler semantics for blanks, repeated inputs, ranges and cycles', async () => {
  const { executeWorkbook, calculateWithReferences, calculate, CONTRACT } = await import('agentic-sheets');
  const formula = value => ({ type: 'formula', value });
  const { workbook } = await executeWorkbook(null, {
    contract: CONTRACT, operationId: 'op-links', operation: 'create', expectedRevision: 0,
    payload: { workbookId: 'sample', sheetId: 'sheet', name: 'References',
      cells: { A1: formula('=B1+B1'), B1: formula('=A1'), C1: formula('=SUM(A2:B2)'), D1: formula('=BAD(') } },
  });
  const { results, links } = calculateWithReferences(workbook);
  assert.deepEqual(results, calculate(workbook));
  assert.deepEqual(links, [
    { source: 'A1', target: 'B1' }, { source: 'B1', target: 'A1' },
    { source: 'C1', target: 'A2' }, { source: 'C1', target: 'B2' },
  ]);
});

test('installed Gateway read-only clients preserve literal workbook handoffs without network access', async t => {
  const originalFetch = globalThis.fetch;
  let externalCalls = 0;
  globalThis.fetch = async () => { externalCalls++; throw Error('Offline handoff forbids network access'); };
  try {
    const { createLarkBaseClient, projectLarkBaseSnapshot } = await import('agentic-gateway/connectors/lark-base');
    const { createNotionClient } = await import('agentic-gateway/connectors/notion');
    const { createAirtableClient } = await import('agentic-gateway/connectors/airtable');
    const { projectRecordSnapshot } = await import('agentic-gateway/connectors/record-snapshot');
    const { serializeRecordView } = await import('agentic-gateway/transfer/record-export');
    for (const provider of ['lark', 'notion', 'airtable']) await t.test(provider, async () => {
      const identifier = prefix => prefix + randomUUID().replaceAll('-', '');
      const sourceId = randomUUID(), principalId = randomUUID(), bearerToken = identifier('synthetic');
      const columns = [
        { id: identifier('fld'), name: 'Title', source: 'title', kind: 'text' },
        { id: identifier('fld'), name: 'Amount', source: 'amount', kind: 'number' },
        { id: identifier('fld'), name: 'Done', source: 'done', kind: 'boolean' },
      ];
      const values = ['plain', 'literal|pipe', '=1+1', '001', '', '漢字', 'under_score', 'non\u00a0breaking'];
      let records = values.map((title, i) => ({ key: identifier('row'), title, amount: i - 0.5, done: i % 2 === 0 }));
      records.push({ key: identifier('row'), title: null, amount: null, done: null });
      const expected = [['Title', 'Amount', 'Done'], ...records.map(row => [row.title, row.amount, row.done])];
      const requests = [], effects = [];
      let fail = false;
      const reserve = effect => {
        effects.push(effect);
        assert.equal(effect.sourceId, sourceId); assert.equal(effect.principalId, principalId);
        return { effect, freeTier: true, providerHardCapUsd: 0, reservedCalls: 1, expiresAt: Date.now() + 60000, bearerToken };
      };
      const binding = { sourceId, principalId, reserve, ...(provider === 'lark'
        ? { baseToken: identifier('base'), tableId: identifier('tbl'), identity: 'user', fieldIds: columns.map(column => column.id) }
        : { maxRows: 100, resultMapping: { encoding: 'structured', rowsPath: ['window'], keyPath: ['key'], valuesPath: [], hasMorePath: ['more'], columns },
          ...(provider === 'notion' ? { dataSourceId: randomUUID() }
            : { baseId: identifier('app'), tableId: identifier('tbl'), fieldIds: columns.map(column => column.id), protocolVersion: '2026-07-28' }) }) };
      const create = { lark: createLarkBaseClient, notion: createNotionClient, airtable: createAirtableClient }[provider];
      const client = create(binding, { fetchImpl: async (url, options) => {
        requests.push({ url, method: options.method });
        if (fail) throw Error(bearerToken);
        let response;
        if (provider === 'lark') {
          const items = options.method === 'GET'
            ? columns.map((column, i) => ({ field_id: column.id, field_name: column.name, type: [1, 2, 7][i] }))
            : records.map(row => ({ record_id: row.key, fields: { Title: row.title, Amount: row.amount, Done: row.done } }));
          response = { code: 0, data: { items, has_more: false } };
        } else {
          const request = JSON.parse(options.body);
          assert.equal(request.method, 'tools/call');
          assert.equal(request.params.name, provider === 'notion' ? 'notion-query-data-sources' : 'list_records_for_table');
          response = { jsonrpc: '2.0', id: request.id, result: { content: [], structuredContent: { window: records, more: true } } };
        }
        return new Response(JSON.stringify(response), { headers: { 'content-type': 'application/json' } });
      } });
      assert.equal(requests.length, 0);
      const snapshot = await client.read(), acquisitionCalls = provider === 'lark' ? 3 : 1;
      assert.equal(snapshot.contract, provider === 'lark' ? 'record-snapshot/v1' : 'record-query-window/v1');
      assert.equal(requests.length, acquisitionCalls);
      assert.equal(snapshot.completeness, 'query-window'); assert.equal(snapshot.transactionallyConsistent, false);
      if (provider !== 'lark') assert.equal(snapshot.hasMore, true);
      const project = provider === 'lark' ? projectLarkBaseSnapshot : projectRecordSnapshot;
      const projection = project(snapshot, { id: randomUUID(), name: 'Synthetic handoff' });
      assert.equal(projection.provenance.principalId, principalId);
      const workbook = createWorkbookFacade().getActiveWorkbook();
      workbook.addTable(projection.table);
      assert.deepEqual(workbook.getTableList()[0].rows, projection.table.rows);
      const range = workbook.getActiveSheet().getRange(`A1:C${expected.length}`);
      range.setValues(projection.cells);
      assert.deepEqual(range.getValues(), expected);
      assert.ok(range.getFormulas().flat().every(formula => formula === ''));
      assert.deepEqual(JSON.parse(serializeRecordView(projection.view, 'json')).rows, expected.slice(1));
      assert.ok(serializeRecordView(projection.view, 'csv').includes('"\'=1+1"'));
      assert.ok(serializeRecordView(projection.view, 'markdown').includes('literal\\|pipe'));
      assert.equal(await client.read(), snapshot); assert.equal(requests.length, acquisitionCalls);
      fail = true;
      await assert.rejects(client.read({ refresh: true }), error => !String(error).includes(bearerToken));
      assert.equal(await client.read(), snapshot);
      assert.equal(requests.length, acquisitionCalls + 1);
      fail = false; records = [];
      const empty = await client.read({ refresh: true });
      assert.deepEqual(project(empty, { id: randomUUID(), name: 'Empty handoff' }).cells, [projection.cells[0]]);
      assert.equal(requests.length, 2 * acquisitionCalls + 1);
      assert.equal(effects.length, requests.length);
      assert.ok(!JSON.stringify({ snapshot, projection, workbook: workbook.save() }).includes(bearerToken));
    });
  } finally {
    globalThis.fetch = originalFetch;
    assert.equal(externalCalls, 0);
  }
});
