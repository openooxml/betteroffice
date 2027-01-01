import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeEach, describe, expect, mock, spyOn, test } from 'bun:test';
import { de } from '@betteroffice/pptx-i18n';
import { PptxWorkerEditorDisposedError } from '@betteroffice/pptx/worker';
import { LocaleProvider } from '../i18n';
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

describe('when the presentation cannot be recovered', () => {
  const lastFile = (at = new Date().setHours(17, 5, 0, 0)) => ({ bytes: Uint8Array.of(9), at });
  const refuse = async () => { throw new Error('Recovery update refused'); };
  let files: { name: string; bytes: Promise<number[]> }[];
  let restore: () => void;

  beforeEach(() => {
    files = [];
    let blob: Blob;
    const url = spyOn(URL, 'createObjectURL').mockImplementation((value) => { blob = value as Blob; return 'blob:recovered'; });
    const click = spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(function (this: HTMLAnchorElement) {
      files.push({ name: this.download, bytes: blob.arrayBuffer().then((bytes) => [...new Uint8Array(bytes)]) });
    });
    restore = () => { url.mockRestore(); click.mockRestore(); };
  });
  afterEach(() => restore());

  const press = (view: ReturnType<typeof render>) => act(async () => { view.getByRole('button').click(); });
  const note = (view: ReturnType<typeof render>) => {
    const id = view.getByRole('button').getAttribute('aria-describedby');
    return id && document.getElementById(id)!.textContent;
  };

  test('the last whole file is offered under its time', async () => {
    const recover = mock(refuse);
    for (const [i18n, sentence, label] of [[undefined, /could not be recovered.*5:05/, /presentation: 5:05/],
      [de, /nicht wiederhergestellt.*17:05/, /herunterladen: 17:05/]] as const) {
      const view = render(<LocaleProvider i18n={i18n}><PeerlessRecovery fileName="Budget.pptx" run={{ recover, lastFile: lastFile() }} /></LocaleProvider>);
      files.length = 0;
      await press(view);
      expect(files).toEqual([]);
      expect(note(view)).toMatch(sentence);
      expect(view.getByRole('button').textContent).toMatch(label);
      await press(view);
      expect(files[0]!.name).toMatch(/^Budget \d{4}-\d\d-\d\d 17-05\.pptx$/);
      expect(await files[0]!.bytes).toEqual([9]);
      view.unmount();
    }
    expect(recover).toHaveBeenCalledTimes(4);
  });

  test('a file of another day is offered with its date', async () => {
    const view = render(<PeerlessRecovery run={{ recover: refuse, lastFile: lastFile(new Date(2025, 0, 2, 9, 0).getTime()) }} />);
    await press(view);
    expect(note(view)).toMatch(/9:00.*Jan 2, 2025/);
    await press(view);
    expect(files[0]!.name).toBe('presentation-recovery 2025-01-02 09-00.pptx');
  });

  test('every press tries to recover the newest state first, and says one thing at a time', async () => {
    const unrecoveredIntents = [{ seq: 2, kind: 'insertText', reason: 'unknown-outcome' as const }];
    const recover = mock(async (): Promise<PeerlessRecoveryResult> => ({ ...result, unrecoveredIntents })).mockRejectedValueOnce(new Error('refused'));
    const view = render(<PeerlessRecovery fileName="Budget.pptx" run={{ recover, lastFile: lastFile() }} />);
    await press(view);
    expect(note(view)).toMatch(/could not be recovered/);
    await press(view);
    expect(files.map(({ name }) => name)).toEqual(['Budget.pptx']);
    expect(await files[0]!.bytes).toEqual([1]);
    expect(note(view)).toBe(missing);
    expect(view.getByRole('button').textContent).toBe('Download recovered presentation');
  });

  test('a download that fails is said, and the next press offers the file again', async () => {
    const view = render(<PeerlessRecovery run={{ recover: refuse, lastFile: lastFile() }} />);
    await press(view);
    spyOn(URL, 'createObjectURL').mockImplementationOnce(() => { throw new Error('no room'); });
    await press(view);
    expect(note(view)).toBe(failed);
    await press(view);
    expect(files).toHaveLength(1);
    expect(note(view)).toMatch(/could not be recovered/);
  });

  test('nothing is downloaded or said once another presentation was opened', async () => {
    let open = true;
    const run = { recover: refuse, get lastFile() { if (!open) throw new PptxWorkerEditorDisposedError(); return lastFile(); } };
    const view = render(<PeerlessRecovery run={run} />);
    await press(view);
    const said = note(view);
    expect(said).toMatch(/could not be recovered/);
    open = false;
    await press(view);
    expect(files).toEqual([]);
    expect(note(view)).toBe(said);
  });

  test('the time stays in a long name, and a host may pass no name', async () => {
    for (const [fileName, expected] of [[null, /^presentation-recovery \d{4}-\d\d-\d\d 17-05\.pptx$/],
      [`${'x'.repeat(249)}.pptx`, /^x{233} \d{4}-\d\d-\d\d 17-05\.pptx$/], [`${'界'.repeat(80)}.pptx`, /^界{77} \d{4}-\d\d-\d\d 17-05\.pptx$/],
      [`A.${'界'.repeat(80)}`, /^A\.界{78} \d{4}-\d\d-\d\d 17-05$/], ['Budget', /^Budget \d{4}-\d\d-\d\d 17-05$/]] as const) {
      const view = render(<PeerlessRecovery fileName={fileName} run={{ recover: refuse, lastFile: lastFile() }} />);
      files.length = 0;
      await press(view);
      await press(view);
      expect(files[0]!.name).toMatch(expected);
      expect(new TextEncoder().encode(files[0]!.name).length).toBeLessThanOrEqual(255);
      view.unmount();
    }
  });
});
