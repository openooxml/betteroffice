import { expect, test } from 'bun:test';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';

const root = resolve(import.meta.dir, '..');
const from = (name: string) => JSON.stringify(Bun.resolveSync(name, root));

const loaded = `import { GlobalRegistrator } from ${from('@happy-dom/global-registrator')};
import { expect, test } from 'bun:test';
GlobalRegistrator.register();
const dom = await import(${from('@testing-library/dom')});
const react = await import(${from('@testing-library/react')});
test('a file that imports the testing library waits 2500 ms by default', () => {
  expect(dom.getConfig().asyncUtilTimeout).toBe(2500);
  expect(react.getConfig().asyncUtilTimeout).toBe(2500);
});
`;

const unloaded = `import { GlobalRegistrator } from ${from('@happy-dom/global-registrator')};
import { expect, test } from 'bun:test';
const testingLibrary = ${JSON.stringify(require.resolve('@testing-library/dom'))};
GlobalRegistrator.register();
test('a file that never imports the testing library leaves it unloaded', () => {
  expect(testingLibrary in require.cache).toBe(false);
});
`;

test('the test preload sets the wait default only in files that load the testing library', () => {
  const dir = mkdtempSync(join(tmpdir(), 'test-wait-default-'));
  try {
    writeFileSync(join(dir, 'loaded.test.ts'), loaded);
    writeFileSync(join(dir, 'unloaded.test.ts'), unloaded);
    const env = { ...process.env };
    delete env.BUN_OPTIONS;
    const child = Bun.spawnSync(
      [process.execPath, 'test', '--isolate', '--preload', join(root, 'scripts/test-preload.ts'), './loaded.test.ts', './unloaded.test.ts'],
      { cwd: dir, env, stdout: 'pipe', stderr: 'pipe', timeout: 20_000 },
    );
    const output = `${child.stdout.toString()}${child.stderr.toString()}`;
    expect({ exitCode: child.exitCode, passed: /\b2 pass\b/.test(output) && /\b0 fail\b/.test(output), output })
      .toMatchObject({ exitCode: 0, passed: true });
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}, 30_000);
