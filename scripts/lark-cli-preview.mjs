import { createLarkBaseCliClient, projectLarkBaseSnapshot } from 'agentic-gateway/connectors/lark-base';

function requirePreview(value, message) {
  if (!value) throw new TypeError(`Invalid Sheets Lark CLI preview config: ${message}`);
}

function text(value, label, max = 256) {
  requirePreview(typeof value === 'string' && value.length > 0 && value.length <= max, `${label} must be a non-empty string`);
  return value;
}

function fieldIds(value) {
  const parts = text(value, 'AGENTIC_GATEWAY_LARK_BASE_FIELD_IDS', 8_192).split(',').map(part => part.trim()).filter(Boolean);
  requirePreview(parts.length > 0, 'AGENTIC_GATEWAY_LARK_BASE_FIELD_IDS must contain at least one field id');
  requirePreview(new Set(parts).size === parts.length, 'AGENTIC_GATEWAY_LARK_BASE_FIELD_IDS must not repeat field ids');
  return parts;
}

export async function readSheetsLarkCliPreview({ env = process.env, execFileImpl } = {}) {
  if (env.AGENTIC_SHEETS_LARK_CLI_PREVIEW !== '1') return null;
  const binding = {
    sourceId: text(env.AGENTIC_GATEWAY_LARK_BASE_SOURCE_ID, 'AGENTIC_GATEWAY_LARK_BASE_SOURCE_ID', 128),
    baseToken: text(env.AGENTIC_GATEWAY_LARK_BASE_TOKEN, 'AGENTIC_GATEWAY_LARK_BASE_TOKEN', 128),
    tableId: text(env.AGENTIC_GATEWAY_LARK_BASE_TABLE_ID, 'AGENTIC_GATEWAY_LARK_BASE_TABLE_ID', 128),
    ...(env.AGENTIC_GATEWAY_LARK_BASE_VIEW_ID ? { viewId: text(env.AGENTIC_GATEWAY_LARK_BASE_VIEW_ID, 'AGENTIC_GATEWAY_LARK_BASE_VIEW_ID', 128) } : {}),
    principalId: text(env.AGENTIC_GATEWAY_LARK_BASE_PRINCIPAL_ID, 'AGENTIC_GATEWAY_LARK_BASE_PRINCIPAL_ID', 256),
    fieldIds: fieldIds(env.AGENTIC_GATEWAY_LARK_BASE_FIELD_IDS),
  };
  const client = createLarkBaseCliClient(binding, {
    profile: env.AGENTIC_GATEWAY_LARK_PROFILE,
    cwd: env.AGENTIC_GATEWAY_LARK_CWD,
    env,
    execFileImpl,
  });
  const snapshot = await client.read();
  const projection = projectLarkBaseSnapshot(snapshot, {
    id: 'agentic-sheets-lark-cli-preview',
    name: env.AGENTIC_SHEETS_LARK_CLI_NAME ?? 'Lark CLI preview',
  });
  return {
    contract: 'agentic-sheets/lark-cli-preview/v1',
    snapshot,
    projection,
  };
}
