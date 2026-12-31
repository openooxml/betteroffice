import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, test } from 'bun:test';
import { toast, Toaster } from 'sonner';
import { dependencies } from '../../package.json';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();

const { cleanup, render, waitFor } = await import('@testing-library/react');

afterEach(() => {
  cleanup();
  toast.dismiss();
});
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

test('a notice of a closed editor does not show in the next one', async () => {
  // From 2.0.8 on, a new Toaster repeats every active toast, so the version is exact.
  expect(dependencies.sonner).toMatch(/^\d+\.\d+\.\d+$/);
  const first = render(<Toaster />);
  toast('Link copied');
  await waitFor(() => expect(first.getByText('Link copied')).toBeTruthy());
  first.unmount();
  const next = render(<Toaster />);
  toast('Link removed');
  await waitFor(() => expect(next.getByText('Link removed')).toBeTruthy());
  expect(next.queryByText('Link copied')).toBeNull();
});
