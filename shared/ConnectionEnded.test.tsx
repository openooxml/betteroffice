import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, spyOn, test } from 'bun:test';
import { ConnectionEnded } from './ConnectionEnded';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, render } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

const labels = {
  'connection.ended': 'You are no longer connected.',
  'connection.notShared': 'What you type now is not shared with the others.',
  'connection.saveCopy': 'Save a copy first.',
  'connection.connectAgain': 'Connect again',
};
const t = (key: keyof typeof labels) => labels[key];
const line = (provider: object, readOnly = false) =>
  <ConnectionEnded provider={provider} readOnly={readOnly} t={t} reloadPage="Reload page" />;

test('only an ended connection shows the line and retry keeps focus in the document', () => {
  let notify!: (event: { status: string; ended?: 'retry' | 'reload' }) => void;
  const unsubscribe = mock(() => {});
  const provider = {
    onStatus(listener: typeof notify) { notify = listener; return unsubscribe; },
    connect() { expect(this).toBe(provider); notify({ status: 'connecting' }); },
  };
  const view = render(<><textarea />{line(provider)}</>);
  const input = view.getByRole('textbox');
  input.focus();
  act(() => notify({ status: 'disconnected' }));
  expect(view.queryByTestId('connection-ended')).toBeNull();
  act(() => notify({ status: 'disconnected', ended: 'retry' }));
  const status = view.getByRole('status');
  expect(status.textContent).toContain(`${t('connection.ended')} ${t('connection.notShared')}`);
  expect(status.textContent).not.toContain(t('connection.saveCopy'));
  expect(document.activeElement).toBe(input);
  const retry = view.getByRole('button', { name: 'Connect again' });
  expect(fireEvent.mouseDown(retry)).toBe(false);
  fireEvent.click(retry);
  expect(document.activeElement).toBe(input);
  expect(view.queryByTestId('connection-ended')).toBeNull();
  act(() => notify({ status: 'disconnected', ended: 'reload' }));
  expect(view.getByTestId('connection-ended').textContent).toContain(t('connection.saveCopy'));
  expect(view.getByRole('button', { name: 'Reload page' })).toBeTruthy();
  view.unmount();
  expect(unsubscribe).toHaveBeenCalledTimes(1);
});

test('a provider without connect offers reload, with saving advice only for writers', () => {
  const reload = spyOn(window.location, 'reload').mockImplementation(() => {});
  const unsubscribe = mock(() => {});
  const provider = { ended: 'retry', onStatus: () => unsubscribe };
  try {
    const view = render(line(provider));
    expect(view.getByTestId('connection-ended').textContent).toContain(t('connection.saveCopy'));
    view.rerender(line(provider, true));
    expect(view.getByTestId('connection-ended').textContent).toBe(t('connection.ended') + 'Reload page');
    fireEvent.click(view.getByRole('button', { name: 'Reload page' }));
    expect(reload).toHaveBeenCalledTimes(1);
    view.rerender(line({ ended: 'reload' }));
    expect(unsubscribe).toHaveBeenCalledTimes(1);
    expect(view.queryByRole('status')).toBeNull();
  } finally { reload.mockRestore(); }
});
