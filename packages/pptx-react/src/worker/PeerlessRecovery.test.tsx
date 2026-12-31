import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, spyOn, test } from 'bun:test';
import type { PeerlessPresentation, PeerlessRecoveryResult } from './usePeerlessPresentation';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, render } = await import('@testing-library/react');
const { PeerlessRecovery } = await import('./PeerlessRecovery');
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

const failed = "The recovered presentation couldn't be downloaded. Try again.";
const missing = 'Your last changes may be missing.';
const result: PeerlessRecoveryResult = { bytes: Uint8Array.of(1), throughSeq: 1, version: 'v1', recovery: true };

test('a failed recovery says so, and a second try that works takes the message away', async () => {
  const downloads = spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
  const recover = mock(async () => result).mockRejectedValueOnce(new Error('Recovery baseline is unavailable'));
  try {
    const view = render(<PeerlessRecovery run={{ recover } as unknown as PeerlessPresentation} />);
    const button = view.getByRole('button', { name: 'Download recovered presentation' }) as HTMLButtonElement;
    await act(async () => { button.click(); });
    expect(view.getByText(failed)).toBeTruthy();
    expect(button.disabled).toBe(false);
    expect(downloads).not.toHaveBeenCalled();
    await act(async () => { button.click(); });
    expect(view.queryByText(failed)).toBeNull();
    expect(view.queryByText(missing)).toBeNull();
    expect(downloads).toHaveBeenCalledTimes(1);
  } finally { downloads.mockRestore(); }
});

test('a recovery that left edits out downloads the rest and says what may be missing', async () => {
  const downloads = spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
  const unrecoveredIntents = [{ seq: 2, kind: 'insertText', reason: 'unknown-outcome' as const }];
  const recover = async (): Promise<PeerlessRecoveryResult> => ({ ...result, unrecoveredIntents });
  try {
    const view = render(<PeerlessRecovery run={{ recover } as unknown as PeerlessPresentation} />);
    await act(async () => { view.getByRole('button').click(); });
    expect(downloads).toHaveBeenCalledTimes(1);
    expect(view.getByText(missing)).toBeTruthy();
  } finally { downloads.mockRestore(); }
});
