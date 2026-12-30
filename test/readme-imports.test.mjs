import test from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';

const readme = await readFile(new URL('../README.md', import.meta.url), 'utf8');
// An entry in backticks, then the first brackets that follow it and hold only names in backticks.
const listed = [...readme.matchAll(/`(agentic-sheets(?:\/[\w-]+)?)`(?:(?!`agentic-sheets)[^(])*\(((?:`\w+`(?:, )?)+)\)/gu)]
  .map(([, entry, names]) => [entry, names.match(/\w+/gu)]);
const examples = [...readme.matchAll(/^import \{ ([^}]+) \} from '(agentic-sheets[^']*)';$/gmu)]
  .map(([, names, entry]) => [entry, names.split(', ')]);

test('every name the README lists is exported by the entry it names', async () => {
  assert.deepEqual(listed.map(([entry]) => entry), ['agentic-sheets', 'agentic-sheets/model', 'agentic-sheets/formula-engine',
    'agentic-sheets/storage', 'agentic-sheets/facade', 'agentic-sheets/exchange'], 'the README import list was not read in full');
  assert.equal(examples.length, 3, 'the README example imports were not read in full');
  const missing = [];
  for (const [entry, names] of [...listed, ...examples]) {
    const exported = await import(entry);
    for (const name of names) if (!Object.hasOwn(exported, name)) missing.push(`${entry}: ${name}`);
  }
  assert.deepEqual(missing, []);
});

test('every package entry the README mentions exists', async () => {
  const { exports } = JSON.parse(await readFile(new URL('../package.json', import.meta.url), 'utf8'));
  const mentioned = new Set([...readme.matchAll(/`agentic-sheets(\/[\w-]+)?`/gu)].map(([, path = '']) => `.${path}`));
  assert.deepEqual([...mentioned].filter(entry => !Object.hasOwn(exports, entry)), []);
});
