import { expect, test } from 'bun:test';

const testingLibrary = require.resolve('@testing-library/dom');
const loadedByEarlierFile = testingLibrary in require.cache;

test.if(!loadedByEarlierFile)('the preload leaves the testing library unloaded in a file that never imports it', () => {
  expect(testingLibrary in require.cache).toBe(false);
});
