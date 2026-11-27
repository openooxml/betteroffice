import { test } from 'bun:test';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import * as nativeYrs from '@betteroffice/docx-native/yrs';
import { depths, editAndReopen, refuseAndRecover, shapes } from '../../packages/docx/src/yrs/deepNestingSupport.mjs';

const yrs = nativeYrs as unknown as Parameters<typeof editAndReopen>[0];

for (const shape of shapes) {
  for (const depth of depths) {
    test(`native opens and saves ${shape} at depth ${depth}`, () => editAndReopen(yrs, shape, depth));
  }
  test(`native refuses ${shape} above the nesting bound`, () => refuseAndRecover(yrs, shape));
}

test('native nesting on a Node worker with default resource limits', () => {
  const script = fileURLToPath(new URL('./deepNesting.worker.mjs', import.meta.url));
  const result = spawnSync('node', [script], { encoding: 'utf8', timeout: 120_000 });
  if (result.error) throw result.error;
  if (result.status !== 0) throw new Error(result.stderr || `Node worker exited with ${result.signal}`);
}, 125_000);
