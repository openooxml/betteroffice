import { expect, test } from 'bun:test';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { NATIVE_ENGINES, nativeBuildSource, nativeEnginePlugin } from './native-engine';

const root = fileURLToPath(new URL('..', import.meta.url));

test('the native engine plugin replaces engine modules at load time', () => {
  const { engine } = NATIVE_ENGINES.docx[0];
  const path = join(root, engine);
  const plugin = nativeEnginePlugin('docx');
  expect(plugin.load(path)).toBe(nativeBuildSource('docx', path) ?? null);
  expect(plugin.load(join(root, 'packages/docx/src/core.ts'))).toBeNull();
});
