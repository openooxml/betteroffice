import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { expect, test } from 'bun:test';

if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();
const dom = await import('@testing-library/dom');
const react = await import('@testing-library/react');

test('a test that imports the testing library waits 2500 ms by default', () => {
  expect(dom.getConfig().asyncUtilTimeout).toBe(2500);
  expect(react.getConfig().asyncUtilTimeout).toBe(2500);
});
