import { resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { execFile as nodeExecFile } from 'node:child_process';

const repoRoot = fileURLToPath(new URL('..', import.meta.url));
const workspaceRoot = repoRoot.includes('/.worktrees/')
  ? resolve(repoRoot, '..', '..', '..')
  : resolve(repoRoot, '..');
const defaultGatewayRoot = resolve(workspaceRoot, 'agentic-gateway');

async function importGatewayModule(packagePath, relativePath, gatewayRoot) {
  try { return await import(packagePath); }
  catch { return import(pathToFileURL(resolve(gatewayRoot, relativePath)).href); }
}

async function importGatewayBaseModule(gatewayRoot) {
  const module = await importGatewayModule('agentic-gateway/connectors/lark-base', 'connectors/lark-base.mjs', gatewayRoot);
  if (typeof module.createLarkBaseCliClient === 'function' && typeof module.projectLarkBaseSnapshot === 'function') return module;
  const fallback = await import(pathToFileURL(resolve(gatewayRoot, 'connectors/lark-base.mjs')).href);
  if (typeof fallback.createLarkBaseCliClient === 'function' && typeof fallback.projectLarkBaseSnapshot === 'function') return fallback;
  return module;
}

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

function cliArgs(profile, command) {
  return [...(profile ? ['--profile', profile] : []), ...command];
}

function runCliJson(command, { cwd, execFileImpl = nodeExecFile } = {}) {
  return new Promise((resolve, reject) => {
    execFileImpl('lark-cli', command, { cwd, env: process.env, timeout: 30_000, maxBuffer: 512_000 }, (error, stdout) => {
      if (error) reject(error);
      else {
        try { resolve(JSON.parse(stdout)); }
        catch (parseError) { reject(parseError); }
      }
    });
  });
}

function createFallbackCliBaseClient(baseModule, binding, { profile, cwd, execFileImpl }) {
  async function reserve(effect) {
    const identity = await runCliJson(cliArgs(profile, ['whoami', '--json', '--as', 'user']), { cwd, execFileImpl });
    if (identity?.identity !== 'user' || identity?.available !== true || identity?.onBehalfOf?.openId !== binding.principalId) {
      throw new TypeError('Lark CLI preview requires a ready user session for the bound principal');
    }
    return {
      effect,
      freeTier: true,
      providerHardCapUsd: 0,
      reservedCalls: 1,
      expiresAt: Date.now() + 30_000,
      bearerToken: `sheets-lark-cli-${Date.now().toString(36)}`,
    };
  }
  async function fetchImpl(url, request = {}) {
    const endpoint = new URL(url);
    const method = String(request.method ?? 'GET').toUpperCase();
    const args = cliArgs(profile, ['api', method, endpoint.pathname, '--as', 'user', '--json']);
    const params = Object.fromEntries(endpoint.searchParams.entries());
    if (Object.keys(params).length > 0) args.push('--params', JSON.stringify(params));
    if (request.body !== undefined && request.body !== null) args.push('--data', typeof request.body === 'string' ? request.body : new TextDecoder().decode(request.body));
    const payload = await runCliJson(args, { cwd, execFileImpl });
    return new Response(JSON.stringify({ code: 0, data: payload.data ?? payload }), { headers: { 'content-type': 'application/json' } });
  }
  return baseModule.createLarkBaseClient({ ...binding, identity: 'user', reserve }, { fetchImpl });
}

export async function readSheetsLarkCliPreview({ env = process.env, execFileImpl } = {}) {
  if (env.AGENTIC_SHEETS_LARK_CLI_PREVIEW !== '1') return null;
  const gatewayRoot = resolve(env.AGENTIC_GATEWAY_ROOT ?? defaultGatewayRoot);
  const baseModule = await importGatewayBaseModule(gatewayRoot);
  const binding = {
    sourceId: text(env.AGENTIC_GATEWAY_LARK_BASE_SOURCE_ID, 'AGENTIC_GATEWAY_LARK_BASE_SOURCE_ID', 128),
    baseToken: text(env.AGENTIC_GATEWAY_LARK_BASE_TOKEN, 'AGENTIC_GATEWAY_LARK_BASE_TOKEN', 128),
    tableId: text(env.AGENTIC_GATEWAY_LARK_BASE_TABLE_ID, 'AGENTIC_GATEWAY_LARK_BASE_TABLE_ID', 128),
    ...(env.AGENTIC_GATEWAY_LARK_BASE_VIEW_ID ? { viewId: text(env.AGENTIC_GATEWAY_LARK_BASE_VIEW_ID, 'AGENTIC_GATEWAY_LARK_BASE_VIEW_ID', 128) } : {}),
    principalId: text(env.AGENTIC_GATEWAY_LARK_BASE_PRINCIPAL_ID, 'AGENTIC_GATEWAY_LARK_BASE_PRINCIPAL_ID', 256),
    fieldIds: fieldIds(env.AGENTIC_GATEWAY_LARK_BASE_FIELD_IDS),
  };
  const options = {
    profile: env.AGENTIC_GATEWAY_LARK_PROFILE,
    cwd: env.AGENTIC_GATEWAY_LARK_CWD,
    execFileImpl,
  };
  const client = typeof baseModule.createLarkBaseCliClient === 'function'
    ? baseModule.createLarkBaseCliClient(binding, options)
    : createFallbackCliBaseClient(baseModule, binding, options);
  const snapshot = await client.read();
  const projection = baseModule.projectLarkBaseSnapshot(snapshot, {
    id: 'agentic-sheets-lark-cli-preview',
    name: env.AGENTIC_SHEETS_LARK_CLI_NAME ?? 'Lark CLI preview',
  });
  return {
    contract: 'agentic-sheets/lark-cli-preview/v1',
    snapshot,
    projection,
  };
}
