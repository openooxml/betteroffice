import { expect, test } from 'bun:test';
import { updateCoreProperties } from './rezip';

test('modifier names escape markup and omit forbidden XML characters', () => {
  const xml = updateCoreProperties('<cp:coreProperties></cp:coreProperties>', {
    modifiedBy: 'A\u0001\u000B\f\uFFFFB&<😀\uD800',
  });
  expect(xml).toContain('<cp:lastModifiedBy>AB&amp;&lt;😀</cp:lastModifiedBy>');
});

test('modifier text forming a replacement token stays literal on insertion and update', () => {
  for (const previous of ['', '<cp:lastModifiedBy>old</cp:lastModifiedBy>']) {
    const xml = updateCoreProperties('<cp:coreProperties>' + previous + '</cp:coreProperties>', {
      modifiedBy: '$\u0001&',
    });
    expect(xml).toBe('<cp:coreProperties><cp:lastModifiedBy>$&amp;</cp:lastModifiedBy></cp:coreProperties>');
  }
});
