import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { dirname, extname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

export const MAX_FILE_LINES = 600;
export const MAX_CHUNK_BYTES = 500_000;

const LINE_CHECKED_EXTENSIONS = new Set([
  '.mjs', '.js', '.cjs', '.ts', '.mts', '.cts', '.jsx', '.tsx',
  '.css', '.html', '.md', '.yml', '.yaml', '.sh',
]);

export function isGeneratedDistAsset(path) {
  return path.startsWith('sheets/dist/');
}

export function countLines(buffer) {
  if (buffer.length === 0) return 0;
  let lines = 1;
  for (let index = 0; index < buffer.length; index += 1) {
    if (buffer[index] === 10) lines += 1;
  }
  return buffer[buffer.length - 1] === 10 ? lines - 1 : lines;
}

export function evaluateSheetsBudgets(entries, {
  maxLines = MAX_FILE_LINES,
  maxBytes = MAX_CHUNK_BYTES,
} = {}) {
  const violations = [];
  for (const entry of entries) {
    const { path, bytes } = entry;
    const checkLines = entry.checkLines ?? (!isGeneratedDistAsset(path) && LINE_CHECKED_EXTENSIONS.has(extname(path)));
    if (bytes.length >= maxBytes) {
      violations.push(`${path}: ${bytes.length} B >= ${maxBytes} B budget`);
    }
    if (checkLines) {
      const lines = countLines(bytes);
      if (lines > maxLines) {
        violations.push(`${path}: ${lines}L > ${maxLines}L budget`);
      }
    }
  }
  return violations;
}

export function checkLineBudget(repoRoot = resolve(dirname(fileURLToPath(import.meta.url)), '..')) {
  const tracked = execFileSync('git', ['ls-files', '-z'], { cwd: repoRoot, encoding: 'utf8' })
    .split('\0')
    .filter(Boolean);
  const entries = tracked.map(path => ({
    path,
    bytes: readFileSync(join(repoRoot, path)),
  }));
  const violations = evaluateSheetsBudgets(entries);
  if (violations.length > 0) {
    throw new Error(`Sheets file budget exceeded:\n${violations.join('\n')}`);
  }
  return { checkedFiles: entries.length };
}

if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) {
  checkLineBudget();
}
