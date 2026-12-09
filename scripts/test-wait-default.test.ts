import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { expect, test } from 'bun:test';

test('registering the DOM gives every testing-library wait a 2500 ms default', async () => {
  const ownsDom = !GlobalRegistrator.isRegistered;
  if (ownsDom) GlobalRegistrator.register();
  try {
    const dom = await import('@testing-library/dom');
    const react = await import('@testing-library/react');
    expect(dom.getConfig().asyncUtilTimeout).toBe(2500);
    expect(react.getConfig().asyncUtilTimeout).toBe(2500);
    document.body.innerHTML = '<p>ready</p>';
    expect(dom.screen.getByText('ready').tagName).toBe('P');
  } finally {
    if (ownsDom) await GlobalRegistrator.unregister();
  }
});
