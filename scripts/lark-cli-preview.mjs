import { resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const repoRoot = fileURLToPath(new URL('..', import.meta.url));
const workspaceRoot = repoRoot.includes('/.worktrees/')
  ? resolve(repoRoot, '..', '..', '..')
  : resolve(repoRoot, '..');
const defaultGatewayRoot = resolve(workspaceRoot, 'agentic-gateway');

async function importGatewayModule(packagePath, relativePath, gatewayRoot) {
  try { return await import(packagePath); }
  catch { return import(pathToFileURL(resolve(gatewayRoot, relativePath)).href); }
}

export async function readSheetsLarkCliPreview({ env = process.env, execFileImpl } = {}) {
  if (env.AGENTIC_SHEETS_LARK_CLI_PREVIEW !== '1') return null;
  const gatewayRoot = resolve(env.AGENTIC_GATEWAY_ROOT ?? defaultGatewayRoot);
  const hostModule = await importGatewayModule('agentic-gateway/docs/lark-cli-host-example', 'docs/lark-cli-host-example.mjs', gatewayRoot);
  const baseModule = await importGatewayModule('agentic-gateway/connectors/lark-base', 'connectors/lark-base.mjs', gatewayRoot);
  const host = hostModule.createExampleLarkCliHostFromEnv(env, execFileImpl ? { execFileImpl } : {});
  if (!host.baseClient) throw new TypeError('Lark CLI preview requires the Base reader env contract');
  const snapshot = await host.baseClient.read();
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
