import { expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

function constant(path: string, declaration: RegExp): string {
  const source = readFileSync(fileURLToPath(new URL(`../${path}`, import.meta.url)), 'utf8');
  const matches = [...source.matchAll(declaration)];
  expect(matches.length, path).toBe(1);
  return matches[0]![1]!;
}

test('the editor reads the workbook checkpoints its engine writes', () => {
  const engine = constant('crates/betteroffice-xlsx/src/workbook/recovery.rs', /^const CODEC_VERSION: u8 = (\d+);$/gm);
  expect(constant('packages/xlsx/src/session/recovery.ts', /^const ENGINE_CODEC_VERSION = (\d+);$/gm)).toBe(engine);
});
