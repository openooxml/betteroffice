import { expect, test } from 'bun:test';
import { updateCoreProperties } from './rezip';

test('modifier names escape markup and omit forbidden XML characters', () => {
  const xml = updateCoreProperties('<cp:coreProperties></cp:coreProperties>', {
    modifiedBy: 'A\u0001\u000B\f\uFFFFB&<😀\uD800',
  });
  expect(xml).toContain('<cp:lastModifiedBy>AB&amp;&lt;😀</cp:lastModifiedBy>');
});
