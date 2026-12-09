import { expect, test } from 'bun:test';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';

test('the preload leaves the testing library unloaded in a process that registers the DOM without importing it', () => {
  const root = resolve(import.meta.dir, '..');
  const registrator = Bun.resolveSync('@happy-dom/global-registrator', root);
  const testingLibrary = Bun.resolveSync('@testing-library/dom', root);
  const dir = mkdtempSync(join(tmpdir(), 'test-wait-default-'));
  try {
    const script = join(dir, 'register.ts');
    writeFileSync(script, [
      `const { GlobalRegistrator } = await import(${JSON.stringify(registrator)});`,
      'GlobalRegistrator.register();',
      `console.log(${JSON.stringify(testingLibrary)} in require.cache ? 'loaded' : 'unloaded');`,
      'await GlobalRegistrator.unregister();',
      '',
    ].join('\n'));
    const env = { ...process.env };
    delete env.BUN_OPTIONS;
    const child = Bun.spawnSync([process.execPath, '--preload', resolve(root, 'scripts/test-preload.ts'), script], { cwd: root, env, stderr: 'pipe' });
    expect(child.stderr.toString()).toBe('');
    expect(child.stdout.toString().trim()).toBe('unloaded');
    expect(child.exitCode).toBe(0);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});
