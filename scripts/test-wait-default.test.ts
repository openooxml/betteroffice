import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, expect, test } from 'bun:test';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const dom = await import('@testing-library/dom');
const react = await import('@testing-library/react');
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

test.if(ownsDom)('registering the DOM gives every testing-library wait a 2500 ms default', () => {
  expect(dom.getConfig().asyncUtilTimeout).toBe(2500);
  expect(react.getConfig().asyncUtilTimeout).toBe(2500);
  document.body.innerHTML = '<p>ready</p>';
  expect(dom.screen.getByText('ready').tagName).toBe('P');
});
