import { expect, test } from 'bun:test';
import { getConfig as domConfig } from '@testing-library/dom';
import { getConfig as reactConfig } from '@testing-library/react';

test('the preload gives every testing-library wait a 3000 ms default', () => {
  expect(domConfig().asyncUtilTimeout).toBe(3000);
  expect(reactConfig().asyncUtilTimeout).toBe(3000);
});
