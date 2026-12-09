import { deck } from './worker/peerlessTestHarness';
import { afterEach, expect, mock, spyOn, test } from 'bun:test';
import { act, render, waitFor } from '@testing-library/react';
import { StrictMode, Suspense, startTransition } from 'react';
import {
  FontOptionsError, resetFontOptionsForTests,
  type FontDefinition, type FontLoading, type FontSource,
} from '@betteroffice/fonts/options';
import { configureFonts, type PptxFontFace } from '@betteroffice/pptx';
import { PptxEditor, pptxFontOptionsLoader, type PptxEditorProps, type PptxAsyncEditorProps } from './PptxEditor';
import type { PptxBundledFont } from './bundledFonts';
import { peerlessSessionOpener } from './worker/usePeerlessPresentation';
import { MOUNTED } from './__fixtures__/mounted';
import { fontFaceLoader, type FontFaceLoading } from '../../../shared/pptxDefaultFonts';

afterEach(resetFontOptionsForTests);

type Equal<A, B> = (<T>() => T extends A ? 1 : 2) extends (<T>() => T extends B ? 1 : 2) ? true : false;

test('public font options have exact prop types', () => {
  const fonts: Equal<PptxEditorProps['fonts'], readonly (FontDefinition | PptxFontFace | PptxBundledFont)[] | undefined> = true;
  const source: Equal<PptxAsyncEditorProps['fontSource'], FontSource | undefined> = true;
  const loading: Equal<PptxAsyncEditorProps['fontLoading'], FontLoading | undefined> = true;
  expect(fonts && source && loading).toBe(true);
});

test('omitted fonts and equivalent configured defaults preserve legacy alias reopens', async () => {
  configureFonts({ fontSource: 'bundled', fontLoading: 'on-demand', fonts: [] });
  const loaded = spyOn(pptxFontOptionsLoader, 'load');
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const opened = spyOn(peerlessSessionOpener, 'open');
  const ready = mock(() => {});
  const file = await deck();
  try {
    const view = render(<PptxEditor file={file} onReady={ready} />);
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), MOUNTED);
    expect(opened.mock.calls[0]![1]!.fonts).toEqual([]);
    view.rerender(<PptxEditor file={file} onReady={ready} defaultFonts={false} />);
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(2), MOUNTED);
    expect(opened.mock.calls[1]![1]!.defaultFonts).toBe(false);
    expect(loaded).not.toHaveBeenCalled();
    expect(warn).not.toHaveBeenCalled();
  } finally { warn.mockRestore(); loaded.mockRestore(); }
});

test('50 inline equivalent font props and collaboration updates keep one open', async () => {
  const opened = spyOn(peerlessSessionOpener, 'open').mockReturnValue({
    ready: new Promise(() => {}), failure: undefined, subscribeFailure: () => () => {}, dispose: async () => {},
  });
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const file = await deck();
  const data = Uint8Array.of(1);
  const ui = () => <PptxEditor file={file} fontSource={{ bundled: { packs: ['latin'] } }}
    fonts={[{ family: 'Brand', data, weight: 600 }, { family: 'Legacy', bytes: Uint8Array.of(2) }]}
    collaboration={{ clientId: 7, initialUpdate: Uint8Array.of(1) }} />;
  try {
    const view = render(ui());
    await waitFor(() => expect(opened).toHaveBeenCalledTimes(1), MOUNTED);
    for (let renderIndex = 0; renderIndex < 50; renderIndex++) view.rerender(ui());
    expect(opened).toHaveBeenCalledTimes(1);
    expect(opened.mock.calls[0]![1]!.fonts).toEqual([
      { family: 'Brand', bold: true, italic: false, bytes: data },
      { family: 'Legacy', bold: false, italic: false, bytes: Uint8Array.of(2) },
    ]);
    expect(warn).not.toHaveBeenCalled();
  } finally { warn.mockRestore(); }
});

test('a change in a suspended transition does not replace the committed open', async () => {
  const file = await deck();
  const opened = spyOn(peerlessSessionOpener, 'open');
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const ready = mock(() => {});
  let suspended = false;
  const pending = new Promise(() => {});
  function Suspend({ active }: { active: boolean }) {
    if (active) { suspended = true; throw pending; }
    return null;
  }
  const ui = (active: boolean) => <Suspense fallback="Waiting">
    <PptxEditor file={active ? file.slice() : file} fontLoading={active ? 'preload' : 'on-demand'} onReady={ready} />
    <Suspend active={active} />
  </Suspense>;
  try {
    const view = render(ui(false));
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), MOUNTED);
    act(() => { startTransition(() => view.rerender(ui(true))); });
    await waitFor(() => expect(suspended).toBe(true));
    await act(async () => { view.rerender(ui(false)); });
    expect(opened).toHaveBeenCalledTimes(1);
    expect(warn).not.toHaveBeenCalled();
  } finally { warn.mockRestore(); }
});

test('omitted and empty fonts differ on the host route and warn once per editor', async () => {
  const opened = spyOn(peerlessSessionOpener, 'open');
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const ready = mock(() => {});
  const props = { file: await deck(), fontLoading: 'on-demand' as const, onReady: ready };
  try {
    const view = render(<PptxEditor {...props} />);
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), MOUNTED);
    view.rerender(<PptxEditor {...props} fonts={[]} />);
    view.rerender(<PptxEditor {...props} fontLoading="preload" />);
    expect(warn).toHaveBeenCalledTimes(1);
    expect(opened).toHaveBeenCalledTimes(1);
  } finally { warn.mockRestore(); }
});

test('late configureFonts is silent and a main-route editor ignores added definitions until a new room', async () => {
  const opened = spyOn(peerlessSessionOpener, 'open');
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const ready = mock(() => {});
  const props = { file: await deck(), onReady: ready };
  const fonts = [{ family: 'Brand', data: Uint8Array.of(9), style: 'italic' as const }];
  try {
    const view = render(<PptxEditor {...props} fonts={[]} collaboration={{ roomId: 'old', clientId: 7 }} />);
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), MOUNTED);
    configureFonts({ fontLoading: 'preload' });
    view.rerender(<PptxEditor {...props} fonts={[]} collaboration={{ roomId: 'old', clientId: 7 }} />);
    expect(opened).toHaveBeenCalledTimes(1);
    expect(warn).not.toHaveBeenCalled();
    view.rerender(<PptxEditor {...props} fonts={fonts} collaboration={{ roomId: 'old', clientId: 7 }} />);
    expect(opened).toHaveBeenCalledTimes(1);
    await waitFor(() => expect(warn).toHaveBeenCalledTimes(1), MOUNTED);
    view.rerender(<PptxEditor {...props} fonts={fonts} collaboration={{ roomId: 'new', clientId: 7 }} />);
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(2), MOUNTED);
    expect(opened.mock.calls[1]![1]!.fonts).toEqual([
      { family: 'Brand', italic: true, bold: false, bytes: fonts[0]!.data },
    ]);
    expect(warn).toHaveBeenCalledTimes(1);
  } finally { warn.mockRestore(); }
});

test.each(['runtime', 'configured'] as const)('%s defaults are captured before the host loads and refreshed in the next room', async (kind) => {
  const load = pptxFontOptionsLoader.load;
  let release!: () => void;
  const pending = new Promise<void>((resolve) => { release = resolve; });
  const loaded = spyOn(pptxFontOptionsLoader, 'load').mockImplementation(async () => {
    await pending;
    return load();
  });
  const opened = spyOn(peerlessSessionOpener, 'open');
  const ready = mock(() => {});
  const props = { file: await deck(), onReady: ready };
  const original = Uint8Array.of(7);
  const ui = (roomId: string) => <PptxEditor {...props} collaboration={{ roomId, clientId: 7 }}
    fontLoading={kind === 'runtime' ? 'on-demand' : undefined} />;
  if (kind === 'configured') configureFonts({ fontSource: 'backstop', fonts: [{ family: 'Original', data: original }] });
  try {
    const view = render(ui('old'));
    expect(loaded).toHaveBeenCalledTimes(1);
    const data = Uint8Array.of(9);
    configureFonts({ fontSource: 'bundled', fonts: [{ family: 'Configured', data }] });
    await act(async () => { release(); });
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), MOUNTED);
    expect(opened.mock.calls[0]![1]!.fonts).toEqual(kind === 'runtime' ? [] :
      [{ family: 'Original', bold: false, italic: false, bytes: original }]);
    expect(opened.mock.calls[0]![1]!.defaultFonts).toBe(kind === 'runtime' ? undefined : false);
    view.rerender(ui('new'));
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(2), MOUNTED);
    expect(opened.mock.calls[1]![1]!.fonts).toEqual([{ family: 'Configured', bold: false, italic: false, bytes: data }]);
    expect(opened.mock.calls[1]![1]!.defaultFonts).toBeUndefined();
  } finally { release(); loaded.mockRestore(); }
});

test('the font options route calls the latest loadFontFace without reopening', async () => {
  configureFonts({ fontSource: 'backstop' });
  const opened = spyOn(peerlessSessionOpener, 'open');
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const ready = mock(() => {});
  const loadFontFace = mock(async () => null);
  const bytes = new ArrayBuffer(16);
  const replacement = mock(async () => bytes);
  const props = { file: await deck(), onReady: ready };
  const request = { family: 'Host Sans', bold: false, italic: false };
  try {
    const view = render(<PptxEditor {...props} loadFontFace={loadFontFace} />);
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), MOUNTED);
    const options = opened.mock.calls[0]![1]!;
    const load = (options as FontFaceLoading)[fontFaceLoader]!;
    expect(options.defaultFonts).toBeUndefined();
    view.rerender(<PptxEditor {...props} loadFontFace={replacement} />);
    expect(await load(request)).toBe(bytes);
    expect(replacement).toHaveBeenCalledWith(request);
    expect(loadFontFace).not.toHaveBeenCalled();
    view.rerender(<PptxEditor {...props} />);
    expect(await load(request)).toBeNull();
    expect(opened).toHaveBeenCalledTimes(1);
    expect(warn.mock.calls).toEqual([['loadFontFace is deprecated; use fontSource']]);
  } finally { warn.mockRestore(); }
});

test.each(['bundled', undefined] as const)('defaultFonts takes precedence only without an explicit fontSource (%s)', async (fontSource) => {
  const opened = spyOn(peerlessSessionOpener, 'open');
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const ready = mock(() => {});
  const loadFontFace = mock(async () => null);
  const file = await deck();
  try {
    render(<PptxEditor file={file} fontSource={fontSource} fontLoading="on-demand" defaultFonts={false}
      loadFontFace={loadFontFace} onReady={ready} />);
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), MOUNTED);
    const options = opened.mock.calls[0]![1]!;
    expect(options.defaultFonts).toBe(fontSource === undefined ? false : undefined);
    expect((options as FontFaceLoading)[fontFaceLoader]).toBeUndefined();
    expect(warn.mock.calls).toEqual([[`defaultFonts is deprecated; use fontSource${
      fontSource === undefined ? '' : ' (fontSource wins when both are given)'}`]]);
  } finally { warn.mockRestore(); }
});

test('bundled descriptors with backstop report one error without opening', async () => {
  const opened = spyOn(peerlessSessionOpener, 'open');
  const onError = mock((_error: Error) => {});
  const file = await deck();
  const fonts: PptxBundledFont[] = [{ face: { family: 'Brand', file: 'Brand.ttf.zst', weight: 400,
    style: 'normal', byteLength: 1 }, baseUrl: '/fonts/' }];
  render(<StrictMode><PptxEditor file={file} fonts={fonts} fontSource="backstop" onError={onError} /></StrictMode>);
  await waitFor(() => expect(onError).toHaveBeenCalledTimes(1));
  expect(onError.mock.calls[0]![0]).toBeInstanceOf(FontOptionsError);
  expect(onError.mock.calls[0]![0]).toMatchObject({ code: 'InvalidFontOptions' });
  expect(opened).not.toHaveBeenCalled();
});

test('invalid options report once in StrictMode and a correction waits for another open', async () => {
  const opened = spyOn(peerlessSessionOpener, 'open');
  const error = mock((_error: Error) => {});
  const ready = mock(() => {});
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const file = await deck();
  const ui = (file: Uint8Array, fontSource: FontSource) => <StrictMode>
    <PptxEditor file={file} fontSource={fontSource} onError={error} onReady={ready} />
  </StrictMode>;
  try {
    const view = render(ui(file, { bundled: { profile: 'lean' } }));
    await waitFor(() => expect(error).toHaveBeenCalledTimes(1));
    expect(error.mock.calls[0]![0]).toBeInstanceOf(FontOptionsError);
    expect(error.mock.calls[0]![0]).toMatchObject({ code: 'UnsupportedProfile' });
    view.rerender(ui(file, 'bundled'));
    expect(opened).not.toHaveBeenCalled();
    expect(error).toHaveBeenCalledTimes(1);
    view.rerender(ui(file.slice(), 'bundled'));
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), MOUNTED);
    expect(error).toHaveBeenCalledTimes(1);
  } finally { warn.mockRestore(); }
});
