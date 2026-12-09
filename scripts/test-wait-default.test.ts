import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, expect, test } from 'bun:test';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const dom = await import('@testing-library/dom');
const react = await import('@testing-library/react');
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

test('a test that imports the testing library waits 2500 ms by default', () => {
  expect(dom.getConfig().asyncUtilTimeout).toBe(2500);
  expect(react.getConfig().asyncUtilTimeout).toBe(2500);
});
