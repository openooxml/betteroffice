import { expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { baseLatinFaces } from './baseLatinFaces.generated';

const sha256 = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');

test.each(['Regular', 'Bold', 'Italic', 'BoldItalic'] as const)('embedded Base Latin %s matches the source TTF', style => {
  const source = new URL(`../../../../../../crates/base-latin/fonts/BetterOfficeBaseLatin-${style}.ttf`, import.meta.url);
  expect(sha256(baseLatinFaces[style])).toBe(sha256(readFileSync(source)));
});
