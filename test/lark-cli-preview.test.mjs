import test from 'node:test';
import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import { readSheetsLarkCliPreview } from '../scripts/lark-cli-preview.mjs';

test('runtime helper returns null when preview mode is disabled', async () => {
  assert.equal(await readSheetsLarkCliPreview({ env: {} }), null);
});

test('runtime helper projects a CLI-backed Lark Base preview from env', async () => {
  const identifier = prefix => prefix + randomUUID().replaceAll('-', '');
  const principalId = identifier('ou_');
  const env = {
    AGENTIC_SHEETS_LARK_CLI_PREVIEW: '1',
    AGENTIC_GATEWAY_ROOT: '/Users/huijoohwee/Documents/GitHub/agentic-gateway',
    AGENTIC_GATEWAY_LARK_PROFILE: 'cli_app',
    AGENTIC_GATEWAY_LARK_CWD: '/tmp/agentic-sheets-lark-cli-runtime',
    AGENTIC_GATEWAY_LARK_BASE_SOURCE_ID: identifier('source_'),
    AGENTIC_GATEWAY_LARK_BASE_TOKEN: identifier('app_'),
    AGENTIC_GATEWAY_LARK_BASE_TABLE_ID: identifier('tbl_'),
    AGENTIC_GATEWAY_LARK_BASE_PRINCIPAL_ID: principalId,
    AGENTIC_GATEWAY_LARK_BASE_FIELD_IDS: 'fld_done,fld_title',
  };
  const calls = [];
  const execFileImpl = (_file, args, options, callback) => {
    calls.push({ args, options });
    const command = args[0] === '--profile' ? args.slice(2) : args;
    if (command[0] === 'whoami') {
      callback(null, JSON.stringify({
        profile: 'cli_app',
        appId: 'cli_app',
        identity: 'user',
        available: true,
        tokenStatus: 'ready',
        onBehalfOf: { openId: principalId, userName: 'Runtime Preview User' },
      }), '');
      return;
    }
    if (command[1] === 'GET') {
      callback(null, JSON.stringify({ ok: true, data: { items: [
        { field_id: 'fld_done', field_name: 'Done', type: 7 },
        { field_id: 'fld_title', field_name: 'Title', type: 1 },
      ], has_more: false } }), '');
      return;
    }
    callback(null, JSON.stringify({ ok: true, data: { items: [
      { record_id: 'rec_1', fields: { Done: false, Title: 'Runtime preview row' } },
    ], has_more: false } }), '');
  };
  const preview = await readSheetsLarkCliPreview({ env, execFileImpl });
  assert.equal(preview.contract, 'agentic-sheets/lark-cli-preview/v1');
  assert.equal(preview.snapshot.rows.length, 1);
  assert.deepEqual(preview.projection.cells, [
    [{ type: 'text', value: 'Done' }, { type: 'text', value: 'Title' }],
    [{ type: 'boolean', value: false }, { type: 'text', value: 'Runtime preview row' }],
  ]);
  assert.equal(preview.projection.provenance.principalId, principalId);
  assert.equal(calls[0].options.cwd, env.AGENTIC_GATEWAY_LARK_CWD);
});
