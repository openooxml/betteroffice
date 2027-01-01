import { expect, spyOn, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { mkdtemp, readdir, readFile, rm, truncate, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { checkHostLimit, vendoredCurrent } from './wasm.ts';

const LIMIT = 26_214_400;
const WARN = { BETTEROFFICE_LARGE_WASM: 'warn' };

test('a published module above the limit stops the build, or warns where it is asked to', () => {
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    checkHostLimit('a.wasm', LIMIT, {});
    expect(() => checkHostLimit('a.wasm', LIMIT + 1, {})).toThrow('a.wasm has 26214401 bytes');
    checkHostLimit('a.wasm', LIMIT + 1, { CARGO_PROFILE_RELEASE_CODEGEN_UNITS: '16' });
    expect(warn).not.toHaveBeenCalled();
    checkHostLimit('a.wasm', LIMIT + 1, WARN);
    expect(warn.mock.calls).toEqual([
      ['::warning::a.wasm has 26214401 bytes, more than the 26214400 Cloudflare accepts for one file'],
    ]);
  } finally {
    warn.mockRestore();
  }
});

test('a module that a warning let through stops the next build without it', async () => {
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const dest = await mkdtemp(join(tmpdir(), 'wasm-limit-'));
  try {
    const file = join(dest, 'a_bg.wasm');
    await writeFile(file, '');
    await truncate(file, LIMIT + 1);
    const vendored = {
      'a_bg.wasm': createHash('sha256').update(await readFile(file)).digest('hex'),
    };
    expect(await vendoredCurrent(dest, 'a', vendored, WARN)).toBe(true);
    await expect(vendoredCurrent(dest, 'a', vendored, {})).rejects.toThrow('26214401 bytes');
    expect(await vendoredCurrent(dest, 'a', { 'a_bg.wasm': 'another' }, {})).toBe(false);
  } finally {
    warn.mockRestore();
    await rm(dest, { recursive: true, force: true });
  }
});

test('only the canary and the demo ask for the warning', async () => {
  const workflows = resolve(import.meta.dir, '../.github/workflows');
  const asking: string[] = [];
  for (const file of (await readdir(workflows)).sort()) {
    const text = await readFile(join(workflows, file), 'utf8');
    const [head, ...jobs] = text.split(/^(?= {2}[\w-]+:\s*$)/m);
    for (const block of [head, ...jobs]) {
      if (block.includes('BETTEROFFICE_LARGE_WASM')) asking.push(`${file} ${block.trim().split(':')[0]}`);
    }
  }
  expect(asking).toEqual(['deploy.yml deploy', 'release.yml canary']);
});
