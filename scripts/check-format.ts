// Checks formatting with Biome for the files a PR changes, never the whole
// tree: the repository predates the formatter, so the sweep is a separate
// commit. Usage: `bun scripts/check-format.ts [BASE]` (BASE defaults to
// origin/main; pass FETCH_HEAD in CI after fetching the PR base).
import { spawnSync } from 'node:child_process';
import { existsSync } from 'node:fs';

const FORMATTED = /\.(ts|tsx|mts|cts|js|jsx|mjs|cjs|json|jsonc|css)$/;
const SKIPPED =
  /(^|\/)(node_modules|dist|target|api|generated)\/|\.d\.ts$|\.min\.(js|css)$|\.generated\.[jt]sx?$/;

const base = process.argv[2] ?? 'origin/main';

function git(args: string[]): { ok: boolean; out: string } {
  const run = spawnSync('git', args, { encoding: 'utf8' });
  return { ok: run.status === 0, out: (run.stdout ?? '').trim() };
}

// Three-dot when the base history is present; a shallow CI checkout has no
// merge base, so diff the two trees directly.
let baseRef = base;
const mergeBase = git(['merge-base', base, 'HEAD']);
if (mergeBase.ok && mergeBase.out) baseRef = mergeBase.out;

const changed = git(['diff', '--name-only', '--diff-filter=ACMR', baseRef, 'HEAD']);
if (!changed.ok) {
  console.error(`check-format: cannot diff against ${base}`);
  process.exit(1);
}

const files = changed.out
  .split('\n')
  .map((line) => line.trim())
  .filter((file) => file && FORMATTED.test(file) && !SKIPPED.test(file) && existsSync(file));

if (files.length === 0) {
  console.log('check-format: no changed files to check');
  process.exit(0);
}

const biome = process.env.BIOME_BIN ?? 'node_modules/.bin/biome';
if (!existsSync(biome)) {
  console.error(`check-format: ${biome} not found — run bun install first`);
  process.exit(1);
}

console.log(`check-format: ${files.length} changed file(s) against ${base}`);
const run = spawnSync(biome, ['format', ...files], { stdio: 'inherit' });
process.exit(run.status ?? 1);
