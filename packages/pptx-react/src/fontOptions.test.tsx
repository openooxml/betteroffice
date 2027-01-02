import { deck, fonts as deckFonts } from './worker/peerlessTestHarness';
import { afterEach, expect, mock, spyOn, test } from 'bun:test';
import { act, fireEvent, render, waitFor } from '@testing-library/react';
import { StrictMode, Suspense, startTransition } from 'react';
import {
  configureFonts, FontOptionsError, normalizeFontOptions, resetFontOptionsForTests,
  type FontDefinition, type FontLoading, type FontProvider, type FontSource,
} from '@betteroffice/fonts/options';
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import * as bundledFonts from '@betteroffice/fonts';
import type { PptxFontFace } from '@betteroffice/pptx';
import * as pptxWorker from '@betteroffice/pptx/worker';
import { PptxEditor, pptxFontOptionsLoader, type PptxEditorProps, type PptxAsyncEditorProps } from './PptxEditor';
import { BundledFontsResolver, type PptxBundledFont } from './bundledFonts';
import { FontOptionsHost } from './FontOptionsHost';
import type { FontOptionsOpen } from './fontOptionsRoute';
import { adaptFontProvider } from './fontOptionsProvider';
import { peerlessSessionOpener } from './worker/usePeerlessPresentation';
import { MOUNTED } from './__fixtures__/mounted';
import { fontFaceLoader, type FontFaceLoading, type FontFaceLoadRequest, type FontPolicyOption } from '@betteroffice/shared/pptxDefaultFonts';
import { createInProcessPair } from '@betteroffice/shared/office-session/testing/inProcessTransport';
import { isHostMessage } from '@betteroffice/shared/office-session/protocol';
import * as slicedFonts from '@betteroffice/shared/office-session/render/pptxSlicedFonts';
import { createPresentationSessionHost } from '../../pptx/src/session/host';
import { commandFontProvider } from '../../pptx/src/session/commandDefaultFonts';
import * as coverageScan from '../../pptx/src/session/coverageScan';
import { fontAssetResponse, fontRuntimeWithoutPacks } from '../../fonts/src/fontAssets.test-support';
import { spyOnFontFetch } from '../../fonts/src/fontFetch.test-support';
import { FONT_FALLBACK_MESSAGE } from './fontFaces';
import { fontOptionsDeadline } from './fontOptionsFaces';
import type { PptxAsyncEditorApi } from './worker/createPeerlessEditorApi';
import latinPack from '../../fonts-latin/assets/manifest.json';
import baseLatinManifest from '../../fonts/assets/base-latin.json';
import { createFontRuntime } from '../../fonts/src/fontRuntime';
import { decodeFontFace } from '../../pptx/src/wasm/loader';
import { engineKind, PptxRenderer } from '../../pptx/src/wasm/engine';

const pngStub = new TextEncoder().encode('png');
const expectPng = (bytes: Uint8Array) => engineKind === 'native'
  ? expect([...bytes.subarray(0, 4)]).toEqual([137, 80, 78, 71]) : expect(bytes).toEqual(pngStub);

afterEach(resetFontOptionsForTests);

type Equal<A, B> = (<T>() => T extends A ? 1 : 2) extends (<T>() => T extends B ? 1 : 2) ? true : false;
const ttf = (value: number) => Uint8Array.of(0, 1, 0, 0, value);

test('the fonts page documents the presentation editor', async () => {
  const docs = await Bun.file(new URL('../../../apps/docs/content/docs/fonts.mdx', import.meta.url)).text();
  expect(docs).toContain('| Presentation | Not yet: reports `UnsupportedSource` and uses the backstop | Same as on screen |');
  expect(docs).toContain('The same holds for the presentation editor.');
  expect(docs).toContain('`@betteroffice/pptx-react` need one');
  expect(docs).toContain('### Presentation editor');
  expect(docs).toContain('with the default source that is all three packs, about 33 MB.');
  expect(docs).toContain("With `'backstop'` the editor makes no request to any font, stylesheet or decoder URL, PNG export\nincluded;");
  expect(docs).toContain('`data` faces are registered before the first paint; `src` faces are fetched when text first needs them.');
  expect(docs).toContain('A file missing under that root is reported once per open through `onError` with the code `MissingFontPack`');
});

test('public font options have exact prop types', () => {
  const fonts: Equal<PptxEditorProps['fonts'], readonly (FontDefinition | PptxFontFace | PptxBundledFont)[] | undefined> = true;
  const source: Equal<PptxAsyncEditorProps['fontSource'], FontSource | undefined> = true;
  const loading: Equal<PptxAsyncEditorProps['fontLoading'], FontLoading | undefined> = true;
  expect(fonts && source && loading).toBe(true);
});

test.each(['default', 'in-thread', 'legacy'] as const)('opens the same deck with supplied fonts for each input (%s)', async (route) => {
  const bytes = (await deck()).slice();
  for (const file of [bytes, bytes.buffer, new Blob([bytes]), new File([bytes], 'slides.pptx')]) {
    const onReady = mock((_api: Pick<PptxAsyncEditorApi, 'readContent'>) => {});
    const props = { file, fonts: deckFonts, onReady };
    const view = render(route === 'legacy' ? <PptxEditor legacySyncApi {...props} />
      : <PptxEditor {...props} experimentalWorkerOpen={route === 'in-thread' ? false : undefined} />);
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1), MOUNTED);
    const read = await onReady.mock.calls[0]![0].readContent();
    if (!read.ok) throw new Error(read.failure.message);
    expect(read.stories[0]!.text).toContain('alpha beta');
    view.unmount();
  }
}, 30_000);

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
  const data = ttf(1);
  const ui = () => <PptxEditor file={file} fontSource={{ bundled: { packs: ['latin'] } }}
    fonts={[{ family: 'Brand', data, weight: 600 }, { family: 'Legacy', bytes: ttf(2) }]}
    collaboration={{ clientId: 7, initialUpdate: Uint8Array.of(1) }} />;
  try {
    const view = render(ui());
    await waitFor(() => expect(opened).toHaveBeenCalledTimes(1), MOUNTED);
    for (let renderIndex = 0; renderIndex < 50; renderIndex++) view.rerender(ui());
    expect(opened).toHaveBeenCalledTimes(1);
    expect(opened.mock.calls[0]![1]!.fonts).toEqual([
      { family: 'Brand', bold: true, italic: false, bytes: data },
      { family: 'Legacy', bold: false, italic: false, bytes: ttf(2) },
    ]);
    expect(warn).not.toHaveBeenCalled();
  } finally { warn.mockRestore(); }
});

test('bundled font policy is absent for all packs and frozen for each open', async () => {
  const opened = spyOn(peerlessSessionOpener, 'open').mockReturnValue({
    ready: new Promise(() => {}), failure: undefined, subscribeFailure: () => () => {}, dispose: async () => {},
  });
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const file = await deck();
  const next = file.slice();
  const baseUrl = 'https://fonts.example.test/pptx/';
  const scoped: FontSource = { bundled: { packs: ['latin'], baseUrl } };
  try {
    const view = render(<PptxEditor file={file} fontSource={{ bundled: { packs: ['cjk', 'latin', 'intl'] } }} />);
    await waitFor(() => expect(opened).toHaveBeenCalledTimes(1), MOUNTED);
    expect(opened.mock.calls[0]![1]).not.toHaveProperty('fontPolicy');
    await act(async () => { view.rerender(<PptxEditor file={file} fontSource={scoped} />); });
    expect(opened).toHaveBeenCalledTimes(1);
    view.rerender(<PptxEditor file={next} fontSource={scoped} experimentalSlicedFonts />);
    await waitFor(() => expect(opened).toHaveBeenCalledTimes(2), MOUNTED);
    const options = opened.mock.calls[1]![1] as FontPolicyOption;
    expect(options.fontPolicy).toEqual({ kind: 'bundled', packs: ['latin'], baseUrl });
    expect(opened.mock.calls[1]![1]!.slicedFonts).toBe(false);
    await act(async () => { view.rerender(<PptxEditor file={next} fontSource="bundled" experimentalSlicedFonts />); });
    expect(opened).toHaveBeenCalledTimes(2);
    expect(options.fontPolicy).toEqual({ kind: 'bundled', packs: ['latin'], baseUrl });
    view.rerender(<PptxEditor file={next.slice()} fontSource={{ bundled: { baseUrl } }} />);
    await waitFor(() => expect(opened).toHaveBeenCalledTimes(3), MOUNTED);
    expect(opened.mock.calls[2]![1]).toHaveProperty('fontPolicy', { kind: 'bundled', packs: ['latin', 'intl', 'cjk'], baseUrl });
  } finally { warn.mockRestore(); opened.mockRestore(); }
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
  const fonts = [{ family: 'Brand', data: ttf(9), style: 'italic' as const }];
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

test.each([
  { fontSource: 'bundled' }, { fontLoading: 'on-demand' }, { fonts: [{ family: 'Brand', data: ttf(1) }] },
] satisfies Partial<PptxAsyncEditorProps>[])('a late font option holds all deprecated props while it is set (%j)', async (late) => {
  const opened = spyOn(peerlessSessionOpener, 'open');
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const slicing = spyOn(slicedFonts, 'shouldSlicePresentationFonts').mockImplementation((value) => value !== false);
  const initial = mock(async () => null);
  const latest = mock(async () => null);
  const ignored = mock(async () => null);
  const ready = mock(() => {});
  const props = { file: await deck(), fonts: [{ family: 'Legacy', bytes: ttf(2) }], onReady: ready };
  const request = { family: 'Legacy', bold: false, italic: false };
  try {
    const view = render(<PptxEditor {...props} loadFontFace={initial} />);
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), MOUNTED);
    const options = opened.mock.calls[0]![1] as FontFaceLoading & FontPolicyOption;
    expect(options).not.toHaveProperty('appFontFaces');
    expect(opened.mock.calls[0]![1]!.slicedFonts).toBe(true);
    const load = options[fontFaceLoader]!;
    view.rerender(<PptxEditor {...props} loadFontFace={latest} />);
    await load(request);
    expect(latest).toHaveBeenCalledTimes(1);
    const changed = { ...props, fonts: [], defaultFonts: false, experimentalSlicedFonts: false, loadFontFace: ignored };
    view.rerender(<PptxEditor {...changed} {...late} />);
    await waitFor(() => expect(warn).toHaveBeenCalledTimes(1), MOUNTED);
    view.rerender(<PptxEditor {...changed} {...late} />);
    await load(request);
    expect(latest).toHaveBeenCalledTimes(2);
    expect(ignored).not.toHaveBeenCalled();
    expect(opened).toHaveBeenCalledTimes(1);
    view.rerender(<PptxEditor {...changed} />);
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(2), MOUNTED);
    expect(opened.mock.calls[1]![1]).toMatchObject({ fonts: [], defaultFonts: false, slicedFonts: false });
    expect(warn).toHaveBeenCalledTimes(1);
  } finally { slicing.mockRestore(); warn.mockRestore(); }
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
  const original = ttf(7);
  const ui = (roomId: string) => <PptxEditor {...props} collaboration={{ roomId, clientId: 7 }}
    fontLoading={kind === 'runtime' ? 'on-demand' : undefined} />;
  if (kind === 'configured') configureFonts({ fontSource: 'backstop', fonts: [{ family: 'Original', data: original }] });
  try {
    const view = render(ui('old'));
    expect(loaded).toHaveBeenCalledTimes(1);
    const data = ttf(9);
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

test('mixed with configureFonts, loadFontFace is read when a presentation opens', async () => {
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
    expect(await load(request)).toBeNull();
    expect(loadFontFace).toHaveBeenCalledWith(request);
    expect(replacement).not.toHaveBeenCalled();
    expect(opened).toHaveBeenCalledTimes(1);
    view.rerender(<PptxEditor {...props} file={props.file.slice()} loadFontFace={replacement} />);
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(2), MOUNTED);
    const next = opened.mock.calls[1]![1] as FontFaceLoading;
    expect(await next[fontFaceLoader]!(request)).toBe(bytes);
    expect(opened).toHaveBeenCalledTimes(2);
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
    expect((options as FontPolicyOption).fontPolicy).toEqual(fontSource === undefined ? { kind: 'host' } : undefined);
    expect(loadFontFace).not.toHaveBeenCalled();
    expect(warn.mock.calls).toEqual([[`defaultFonts is deprecated; use fontSource${
      fontSource === undefined ? '' : ' (fontSource wins when both are given)'}`]]);
  } finally { warn.mockRestore(); }
});

test('defaultFonts true selects bundled over a configured source', async () => {
  configureFonts({ fontSource: 'backstop' });
  const opened = spyOn(peerlessSessionOpener, 'open');
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const ready = mock(() => {});
  try {
    render(<PptxEditor file={await deck()} defaultFonts onReady={ready} />);
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), MOUNTED);
    expect(opened.mock.calls[0]![1]!.defaultFonts).toBe(true);
    expect(opened.mock.calls[0]![1]).not.toHaveProperty('fontPolicy');
    expect(warn.mock.calls).toEqual([['defaultFonts is deprecated; use fontSource']]);
  } finally { warn.mockRestore(); }
});

test('bundled descriptors receive Blob bytes and forward recoverable and fatal reports', async () => {
  const bytes = await deck();
  const release = mock(() => {});
  const prepare = spyOn(pptxWorker, 'preparePresentationFontDecoder').mockReturnValue({
    decoder: decodeFontFace, release, take: () => ({} as Worker),
  });
  const load = spyOn(bundledFonts, 'loadBundledFontBytes').mockResolvedValue(new ArrayBuffer(16));
  const opened = spyOn(peerlessSessionOpener, 'open').mockReturnValue({
    ready: new Promise(() => {}), failure: undefined, subscribeFailure: () => () => {}, dispose: async () => {},
  });
  const fonts = [{ face: bundledFonts.BUNDLED_FONTS[0]! }];
  const onError = mock((_error: Error, _info?: { recoverable: boolean }) => {});
  try {
    const view = render(<PptxEditor file={new Blob([bytes.slice()])} fonts={fonts} />);
    await waitFor(() => expect(opened).toHaveBeenCalledTimes(1), MOUNTED);
    expect(prepare.mock.calls[0]![0]).toBeInstanceOf(Uint8Array);
    expect(prepare.mock.calls[0]![0]).toEqual(bytes);
    expect(opened.mock.calls[0]![0]).toBe(prepare.mock.calls[0]![0]);
    view.unmount();
    release.mockClear();
    let report!: NonNullable<PptxAsyncEditorProps['onError']>;
    render(<BundledFontsResolver file={bytes} fonts={fonts} fallback={null} session={{}} onError={onError}>
      {(_fonts, _ready, failed) => { report = failed; return 'Loaded'; }}
    </BundledFontsResolver>);
    await waitFor(() => expect(report).toBeFunction());
    const warning = new Error('font');
    const failure = new Error('open');
    report(warning, { recoverable: true });
    report(failure);
    expect(release).toHaveBeenCalledTimes(1);
    expect(onError.mock.calls).toEqual([[warning, { recoverable: true }], [failure]]);
  } finally { opened.mockRestore(); load.mockRestore(); prepare.mockRestore(); }
});

test('bundled descriptors read the source root in the versioned layout and a descriptor URL flat', async () => {
  const face: bundledFonts.BundledFontFace = {
    family: 'Liberation Sans', file: 'LiberationSans-Regular.ttf.zst', weight: 400, style: 'normal', byteLength: 16,
  };
  const prepare = spyOn(pptxWorker, 'preparePresentationFontDecoder').mockReturnValue({
    decoder: async () => ({ font: new ArrayBuffer(0) }), release() {}, take: () => ({} as Worker),
  });
  const load = spyOn(bundledFonts, 'loadBundledFontBytes').mockResolvedValue(new ArrayBuffer(16));
  const resolveFamily = mock((_family: string, _bold: boolean, _italic: boolean) => async () => new ArrayBuffer(16));
  const real = bundledFonts.createFontProvider();
  const provider = spyOn(bundledFonts, 'createFontProvider').mockReturnValue({ ...real, resolveFamily });
  const baseUrl = 'https://fonts.example.test/source/';
  const descriptorUrl = 'https://fonts.example.test/descriptor/';
  try {
    const view = render(<PptxEditor file={await deck()} fonts={[{ face }, { face, baseUrl: descriptorUrl }]}
      fontSource={{ bundled: { packs: ['latin'], baseUrl } }} />);
    await waitFor(() => expect(load).toHaveBeenCalledTimes(1), MOUNTED);
    await waitFor(() => expect(resolveFamily).toHaveBeenCalledTimes(1), MOUNTED);
    expect(provider.mock.calls.map(([options]) => options)).toEqual([{ fontSource: { bundled: { baseUrl } } }]);
    expect(provider.mock.calls[0]![1]).toMatchObject({ strict: true });
    expect(resolveFamily.mock.calls).toEqual([['Liberation Sans', false, false]]);
    expect(load.mock.calls.map(([, options]) => options?.baseUrl)).toEqual([descriptorUrl]);
    expect(prepare.mock.calls[0]![1]?.defaultFonts).toBe(false);
    view.unmount();
  } finally { provider.mockRestore(); load.mockRestore(); prepare.mockRestore(); }
});

test('changing only the bundled font policy prepares the descriptor worker again', async () => {
  const prepare = spyOn(pptxWorker, 'preparePresentationFontDecoder').mockReturnValue({
    decoder: decodeFontFace, release() {}, take: () => ({} as Worker),
  });
  const load = spyOn(bundledFonts, 'loadBundledFontBytes').mockResolvedValue(new ArrayBuffer(16));
  const file = await deck();
  const fonts = [{ face: bundledFonts.BUNDLED_FONTS[0]! }];
  const ui = (packs: 'latin' | 'intl') => <BundledFontsResolver file={file} fonts={fonts} fallback={null}
    session={{ fontPolicy: { kind: 'bundled', packs: [packs] } }}>{() => null}</BundledFontsResolver>;
  try {
    const view = render(ui('latin'));
    await waitFor(() => expect(load).toHaveBeenCalledTimes(1), MOUNTED);
    view.rerender(ui('intl'));
    await waitFor(() => expect(load).toHaveBeenCalledTimes(2), MOUNTED);
    expect(prepare).toHaveBeenCalledTimes(2);
    view.unmount();
  } finally { load.mockRestore(); prepare.mockRestore(); }
});

test.each(['bytes', 'bold', 'italic', 'face', 'baseUrl'] as const)('changing legacy %s on the new path warns once', async (field) => {
  const prepare = spyOn(pptxWorker, 'preparePresentationFontDecoder').mockReturnValue({
    decoder: decodeFontFace, release() {}, take: () => ({} as Worker),
  });
  const load = spyOn(bundledFonts, 'loadBundledFontBytes').mockResolvedValue(new ArrayBuffer(16));
  const opened = spyOn(peerlessSessionOpener, 'open');
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const file = await deck();
  const ui = (changed: boolean) => <PptxEditor file={file} fontSource="bundled" fonts={[
    { family: 'Brand', bytes: ttf(changed && field === 'bytes' ? 2 : 1),
      bold: changed && field === 'bold', italic: changed && field === 'italic' },
    { face: { ...bundledFonts.BUNDLED_FONTS[0]!, ...(changed && field === 'face' ? { file: 'Other.ttf' } : {}) },
      baseUrl: new URL(changed && field === 'baseUrl' ? 'https://fonts.example.test/new/' : 'https://fonts.example.test/old/') },
  ]} />;
  try {
    const view = render(ui(false));
    await waitFor(() => expect(opened).toHaveBeenCalledTimes(1), MOUNTED);
    view.rerender(ui(false));
    expect(warn).not.toHaveBeenCalled();
    view.rerender(ui(true));
    view.rerender(ui(false));
    view.rerender(ui(true));
    expect(warn.mock.calls).toEqual([[expect.stringContaining('Changes apply at the next open')]]);
    expect(opened).toHaveBeenCalledTimes(1);
    view.unmount();
  } finally { warn.mockRestore(); load.mockRestore(); prepare.mockRestore(); }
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
  expect(onError.mock.calls[0]).toHaveLength(1);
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

async function fontDeck(family: string | readonly [string, string], text = 'alpha beta', bold: boolean | 'mixed' = false) {
  const zip = await JSZip.loadAsync(await deck());
  for (const index of [1, 2]) {
    const path = `ppt/slides/slide${index}.xml`;
    const typeface = typeof family === 'string' ? family : family[index - 1]!;
    const xml = (await zip.file(path)!.async('string')).replace(/Liberation Sans/g, typeface).replace(/alpha beta/g, text);
    zip.file(path, bold ? xml.replace(bold === 'mixed' ? 'sz="2400"' : /sz="2400"/g, 'sz="2400" b="1"') : xml);
  }
  return zip.generateAsync({ type: 'uint8array' });
}

function liveFontOptions(requestFont: Parameters<typeof spyOnFontFetch>[0] = fontAssetResponse, editorDefaultFonts = true,
  runtime = fontRuntimeWithoutPacks()) {
  const requests: FontFaceLoadRequest[] = [];
  const sessions: pptxWorker.PptxWorkerSession[] = [];
  const views: ReturnType<typeof render>[] = [];
  const fetch = spyOnFontFetch(requestFont);
  const provider = spyOn(bundledFonts, 'createFontProvider').mockImplementation(runtime.createFontProvider);
  const bundled = spyOn(commandFontProvider, 'load');
  const load = spyOn(bundledFonts, 'loadBundledFontBytes').mockImplementation(runtime.loadBundledFontBytes);
  const decoder = spyOn(pptxWorker, 'preparePresentationFontDecoder');
  const opener = spyOn(peerlessSessionOpener, 'open').mockImplementation((bytes, options) => {
    const pair = createInProcessPair();
    createPresentationSessionHost(pair.host, { initWasm: async () => {} });
    const endpoint = new EventTarget();
    const stop = pair.client.listen((data) => {
      if (isHostMessage(data) && data.kind === 'event' && data.name === 'fontFaceRequest') {
        requests.push(data.payload as FontFaceLoadRequest);
      }
      endpoint.dispatchEvent(new MessageEvent('message', { data }));
    });
    const worker = Object.assign(endpoint, { postMessage: pair.client.post, terminate() { stop(); pair.client.close(); } });
    const session = pptxWorker.createPptxWorkerSession(bytes, { ...options,
      ...(!editorDefaultFonts ? { defaultFonts: false } : {}), worker: () => worker as unknown as Worker });
    sessions.push(session);
    return session;
  });
  const png = new Blob(['png'], { type: 'image/png' });
  const encode = spyOn(HTMLCanvasElement.prototype, 'toBlob').mockImplementation((callback) => callback(png));
  const restore: (() => void)[] = [];
  for (const [object, key, value] of [
    [globalThis, 'FontFace', class { async load() { return this; } }],
    [document, 'fonts', new Set()],
    [globalThis, 'OffscreenCanvas', class {
      constructor(public width: number, public height: number) {}
      getContext() { return document.createElement('canvas').getContext('2d'); }
      async convertToBlob() { return png; }
    }],
  ] as const) {
    const previous = Object.getOwnPropertyDescriptor(object, key);
    Object.defineProperty(object, key, { configurable: true, value });
    restore.push(() => {
      if (previous) Object.defineProperty(object, key, previous);
      else Reflect.deleteProperty(object, key);
    });
  }
  const stylesheets = () => [...document.querySelectorAll('link[rel="stylesheet"]')];
  const links = stylesheets();
  function mount(props: Partial<PptxAsyncEditorProps>, strict = false) {
    const onReady = mock((_api: PptxAsyncEditorApi) => {});
    const editor = <PptxEditor fonts={[]} {...props} onReady={onReady} />;
    const view = render(strict ? <StrictMode>{editor}</StrictMode> : editor);
    views.push(view);
    return { view, onReady };
  }
  async function open(props: Partial<PptxAsyncEditorProps>, strict = false) {
    const { view, onReady } = mount(props, strict);
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1), MOUNTED);
    const session = sessions[sessions.length - 1]!;
    return { view, api: onReady.mock.calls[0]![0], client: await session.ready,
      async close() { view.unmount(); await session.dispose(); } };
  }
  return {
    mount, open, requests, fetch, opener, decoder,
    async control() {
      const { close } = await open({ file: await fontDeck('Calibri'),
        fontSource: { bundled: { packs: ['latin'], baseUrl: `https://font-options.test/${crypto.randomUUID()}/` } } });
      expect(bundled).toHaveBeenCalled();
      expect(fetch.mock.calls.some(([url]) => /\.ttf(?:\.zst)?$/.test(String(url)))).toBe(true);
      await close();
      fetch.mockClear(); provider.mockClear(); bundled.mockClear(); load.mockClear(); decoder.mockClear();
    },
    expectOffline() {
      expect(fetch).not.toHaveBeenCalled();
      expect(stylesheets()).toEqual(links);
      expect(provider).not.toHaveBeenCalled();
      expect(bundled).not.toHaveBeenCalled();
      expect(load).not.toHaveBeenCalled();
      expect(decoder).not.toHaveBeenCalled();
    },
    async dispose() {
      for (const view of views) view.unmount();
      try { await Promise.all(sessions.map((session) => session.dispose())); }
      finally {
        for (const undo of restore.reverse()) undo();
        encode.mockRestore(); opener.mockRestore(); decoder.mockRestore();
        load.mockRestore(); bundled.mockRestore(); provider.mockRestore(); fetch.mockRestore();
      }
    },
  };
}

function responseControl() {
  let release!: (response: Response) => void;
  const pending = new Promise<Response>((resolve) => { release = resolve; });
  return { pending, release };
}

const brandUrl = 'https://font-options.test/brand.ttf';
const brand = { family: 'Brand Sans', src: brandUrl };
const emptyPacks: FontSource = { bundled: { packs: [] } };
const versionedRoot = (baseUrl: string) => `${baseUrl}latin/${latinPack.version}/`;
const synthetic = (extension: string) => new Uint8Array(readFileSync(new URL(
  `../../../crates/betteroffice-fonts/tests/fixtures/Synthetic-Regular.${extension}`, import.meta.url)));
const syntheticTtf = synthetic('ttf');
const syntheticWoff2 = synthetic('woff2');
const syntheticSfnt = async () => new Uint8Array((await decodeFontFace(syntheticWoff2, { codec: 'woff2' })).font);
const brokenWoff2 = Uint8Array.from({ length: 64 }, (_, index) => [0x77, 0x4f, 0x46, 0x32][index] ?? 0xff);
const ttfUrl = 'https://font-options.test/synthetic.ttf';
const woff2Url = 'https://font-options.test/synthetic.woff2';

function expectWoff2Error(calls: [Error][]) {
  expect(calls).toHaveLength(1);
  expect(calls[0]![0]).toBeInstanceOf(FontOptionsError);
  expect(calls[0]![0]).toMatchObject({ code: 'InvalidFontOptions' });
  expect(calls[0]![0].message).toStartWith(`fonts: "${brand.family}" could not be decoded as WOFF2: `);
}

function installedLatinRuntime(installed: string) {
  const base = new URL('../../fonts/assets/', import.meta.url);
  return createFontRuntime(async (pack) => ({
    cdn: { baseUrl: 'https://fallback-pptx.test/', timeoutMs: 30_000 },
    urls: pack === 'latin' ? Object.fromEntries(latinPack.faces.map(({ file }) => [file, () => new URL(file, installed)]))
      : pack === 'base' ? Object.fromEntries(baseLatinManifest.faces.map(({ file }) => [file, () => new URL(file, base)])) : undefined,
  }));
}

test('the worker reads bundled faces only from the versioned root, and from installed packs without one', async () => {
  const baseUrl = 'https://font-options.test/worker-root/';
  const installed = 'https://installed-pptx.test/assets/';
  const live = liveFontOptions(fontAssetResponse, true, installedLatinRuntime(installed));
  try {
    const file = await fontDeck('Calibri', 'alpha beta', 'mixed');
    const cases: Array<[string, FontSource]> = [
      [baseUrl, { bundled: { packs: ['latin'], baseUrl } }], [installed, { bundled: { packs: ['latin'] } }],
    ];
    for (const [prefix, fontSource] of cases) {
      live.fetch.mockClear();
      const { close } = await live.open({ file: file.slice(), fontSource });
      const requested = () => live.fetch.mock.calls.map(([url]) => String(url));
      const files = prefix === baseUrl ? versionedRoot(baseUrl) : installed;
      await waitFor(() => expect(requested()).toEqual(
        expect.arrayContaining([`${files}Carlito-Regular.ttf.zst`, `${files}Carlito-Bold.ttf.zst`])), MOUNTED);
      expect(requested().filter((url) => !url.startsWith(prefix))).toEqual([]);
      await close();
    }
  } finally { await live.dispose(); }
});

test.skipIf(engineKind === 'native').each(['available', 'missing'] as const)(
  'PNG export reads bundled faces from the versioned root (%s)', async (pack) => {
    const baseUrl = `https://font-options.test/png-root-${pack}/`;
    const bold = `${versionedRoot(baseUrl)}Carlito-Bold.ttf.zst`;
    const live = liveFontOptions((input) => pack === 'missing' && String(input) === bold
      ? Promise.resolve(new Response(null, { status: 404 })) : fontAssetResponse(input), false);
    const onError = mock((_error: Error) => {});
    try {
      const { api } = await live.open({ file: await fontDeck('Calibri', 'alpha beta', 'mixed'), onError,
        fontSource: { bundled: { packs: ['latin'], baseUrl } } });
      expect(live.fetch).not.toHaveBeenCalled();
      const handle = await api.handleAsync();
      if (pack === 'available') expectPng(await handle.renderPng({ slide: 0 }));
      else await expect(handle.renderPng({ slide: 0 })).rejects.toMatchObject({ code: 'font-unavailable' });
      const requested = live.fetch.mock.calls.map(([url]) => String(url));
      expect(requested).toContain(bold);
      if (pack === 'available') expect(requested).toContain(`${versionedRoot(baseUrl)}Carlito-Regular.ttf.zst`);
      expect(requested.every((url) => url.startsWith(baseUrl))).toBe(true);
      expect(onError).not.toHaveBeenCalled();
    } finally { await live.dispose(); }
  });

test('a face descriptor reads the fontSource root versioned and its own root flat', async () => {
  const live = liveFontOptions();
  live.decoder.mockReturnValue({ decoder: decodeFontFace, release() {}, take: () => ({} as Worker) });
  const face = bundledFonts.resolveMetricCompatFace('Calibri', true, false)!;
  const sourceRoot = 'https://font-options.test/descriptor-source/';
  const ownRoot = 'https://font-options.test/descriptor-own/';
  const legacyRoot = 'https://font-options.test/descriptor-legacy/';
  const requested = () => live.fetch.mock.calls.map(([url]) => String(url));
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const file = await fontDeck('Arial');
    live.mount({ file, fonts: [{ face }], fontSource: { bundled: { packs: ['latin'], baseUrl: sourceRoot } } });
    await waitFor(() => expect(requested()).toContain(`${versionedRoot(sourceRoot)}${face.file}`), MOUNTED);
    expect(requested()).not.toContain(`${sourceRoot}${face.file}`);
    live.mount({ file: file.slice(), fonts: [{ face, baseUrl: ownRoot }],
      fontSource: { bundled: { packs: ['latin'], baseUrl: sourceRoot } } });
    await waitFor(() => expect(requested()).toContain(`${ownRoot}${face.file}`), MOUNTED);
    live.mount({ file: file.slice(), fonts: [{ face, baseUrl: legacyRoot }] });
    await waitFor(() => expect(requested()).toContain(`${legacyRoot}${face.file}`), MOUNTED);
    expect(requested().filter((url) => url.startsWith(`${ownRoot}latin/`) || url.startsWith(`${legacyRoot}latin/`))).toEqual([]);
  } finally { warn.mockRestore(); await live.dispose(); }
});

test.each(['inherited first', 'own first'] as const)(
  'a mounted editor reopened with the same face and URL reads the layout of the new owner (%s)', async (order) => {
    const live = liveFontOptions();
    live.decoder.mockReturnValue({ decoder: decodeFontFace, release() {}, take: () => ({} as Worker) });
    const face = bundledFonts.resolveMetricCompatFace('Calibri', true, false)!;
    const root = `https://font-options.test/descriptor-flip-${order === 'inherited first' ? 'inherited' : 'own'}/`;
    const inherited: Partial<PptxAsyncEditorProps> = { fonts: [{ face }], fontSource: { bundled: { packs: ['latin'], baseUrl: root } } };
    const own: Partial<PptxAsyncEditorProps> = { fonts: [{ face, baseUrl: root }], fontSource: { bundled: { packs: ['latin'] } } };
    const [first, second] = order === 'inherited first' ? [inherited, own] : [own, inherited];
    const versioned = `${versionedRoot(root)}${face.file}`;
    const flat = `${root}${face.file}`;
    const requested = () => live.fetch.mock.calls.map(([url]) => String(url));
    const warn = spyOn(console, 'warn').mockImplementation(() => {});
    try {
      const file = await fontDeck('Arial');
      const { view, onReady } = live.mount({ file, ...first });
      await waitFor(() => expect(requested()).toContain(first === inherited ? versioned : flat), MOUNTED);
      live.fetch.mockClear();
      view.rerender(<PptxEditor file={file.slice()} onReady={onReady} {...second} />);
      const [wanted, stale] = second === inherited ? [versioned, flat] : [flat, versioned];
      await waitFor(() => expect(requested()).toContain(wanted), MOUNTED);
      expect(requested()).not.toContain(stale);
    } finally { warn.mockRestore(); await live.dispose(); }
  });

test.each(['on-demand', 'preload'] as const)('a missing pack under the fontSource root reports onError once per open (%s)', async (fontLoading) => {
  const baseUrl = `https://font-options.test/missing-${fontLoading}/`;
  const held: Array<() => void> = [];
  let hold = false;
  const live = liveFontOptions((input) => {
    if (!String(input).startsWith(baseUrl)) return fontAssetResponse(input);
    const missing = () => new Response(null, { status: 404 });
    return hold ? new Promise<Response>((resolve) => { held.push(() => resolve(missing())); }) : Promise.resolve(missing());
  });
  live.decoder.mockReturnValue({ decoder: decodeFontFace, release() {}, take: () => ({} as Worker) });
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const requested = () => live.fetch.mock.calls.map(([url]) => String(url));
  const settle = () => act(async () => { await new Promise((resolve) => setTimeout(resolve, 50)); });
  try {
    const file = await fontDeck('Calibri', 'alpha beta', 'mixed');
    const onError = mock((_error: Error, _info?: { recoverable: boolean }) => {});
    const first = live.mount({ file, fontLoading, onError, fontSource: { bundled: { packs: ['latin'], baseUrl } } });
    await waitFor(() => expect(first.onReady).toHaveBeenCalledTimes(1), MOUNTED);
    await waitFor(() => expect(requested()).toEqual(expect.arrayContaining(
      [`${versionedRoot(baseUrl)}Carlito-Regular.ttf.zst`, `${versionedRoot(baseUrl)}Carlito-Bold.ttf.zst`])), MOUNTED);
    await waitFor(() => expect(onError).toHaveBeenCalledTimes(1), MOUNTED);
    await settle();
    expect(onError).toHaveBeenCalledTimes(1);
    expect(onError.mock.calls[0]![0]).toMatchObject({ code: 'MissingFontPack' });
    expect(onError.mock.calls[0]).toEqual([expect.anything(), { recoverable: true }]);

    first.view.rerender(<PptxEditor fonts={[]} file={file.slice()} fontLoading={fontLoading} onError={onError}
      onReady={first.onReady} fontSource={{ bundled: { packs: ['latin'], baseUrl } }} />);
    await waitFor(() => expect(onError).toHaveBeenCalledTimes(2), MOUNTED);
    await settle();
    expect(onError).toHaveBeenCalledTimes(2);
    first.view.unmount();
    await settle();
    expect(onError).toHaveBeenCalledTimes(2);

    hold = true;
    const disposed = mock((_error: Error) => {});
    const before = requested().length;
    const unmounted = live.mount({ file: file.slice(), fontLoading, onError: disposed,
      fontSource: { bundled: { packs: ['latin'], baseUrl } } });
    await waitFor(() => expect(requested().length).toBeGreaterThan(before), MOUNTED);
    unmounted.view.unmount();
    await act(async () => { for (const release of held.splice(0)) release(); });
    await settle();
    expect(disposed).not.toHaveBeenCalled();
    hold = false;

    const unrooted = mock((_error: Error) => {});
    const control = live.mount({ file: file.slice(), fontLoading, onError: unrooted, fontSource: { bundled: { packs: ['latin'] } } });
    await waitFor(() => expect(control.onReady).toHaveBeenCalledTimes(1), MOUNTED);
    await settle();
    expect(unrooted.mock.calls.filter(([error]) => (error as { code?: string }).code === 'MissingFontPack')).toEqual([]);
  } finally { warn.mockRestore(); await live.dispose(); }
}, 30_000);

test.each(['bundled', 'provider'] as const)('on-demand src is shared by exact %s requests and unused faces stay idle', async (kind) => {
  const response = responseControl();
  const live = liveFontOptions(() => response.pending);
  const resolve = mock(() => undefined);
  const provider: FontProvider = { resolve, resolveFamily: resolve, resolveScriptFallback: resolve,
    resolveLastResort: () => async () => null! };
  try {
    const { baseLatinFaces } = await import('@betteroffice/shared/baseLatinFaces.generated');
    const { onReady } = live.mount({ file: await fontDeck(brand.family), fontSource: kind === 'bundled' ? emptyPacks : provider,
      fonts: [brand, { ...brand, weight: 'bold', src: `${brandUrl}?bold` }, { ...brand, style: 'italic', src: `${brandUrl}?italic` },
        { family: 'Unused', src: `${brandUrl}?unused` }] });
    await waitFor(() => expect(live.fetch).toHaveBeenCalledTimes(1), MOUNTED);
    const [request] = live.requests;
    expect(request).toMatchObject({ family: brand.family, bold: false, italic: false });
    const { id: _id, ...lookup } = request!;
    expect(live.fetch.mock.calls[0]![0]).toBe(brandUrl);
    expect(onReady).not.toHaveBeenCalled();
    const load = (live.opener.mock.calls[0]![1] as FontFaceLoading)[fontFaceLoader]!;
    const duplicate = load(lookup);
    expect(live.fetch).toHaveBeenCalledTimes(1);
    await act(async () => { response.release(new Response(baseLatinFaces.Regular.slice())); await duplicate; });
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1), MOUNTED);
    expect(live.fetch).toHaveBeenCalledTimes(1);
    expect(resolve).not.toHaveBeenCalled();
  } finally { await live.dispose(); }
});

test('on-demand leaves an entirely unused src unfetched', async () => {
  const live = liveFontOptions();
  try {
    await live.open({ file: await fontDeck('Calibri'), fontSource: emptyPacks, fonts: [brand] });
    expect(live.fetch).not.toHaveBeenCalled();
  } finally { await live.dispose(); }
});

test('an app regular face leaves bold to the exact bundled face', async () => {
  const baseUrl = 'https://font-options.test/exact/';
  const live = liveFontOptions();
  try {
    const { baseLatinFaces } = await import('@betteroffice/shared/baseLatinFaces.generated');
    const { client } = await live.open({ file: await fontDeck('Calibri', 'alpha beta', 'mixed'),
      fontSource: { bundled: { packs: ['latin'], baseUrl } }, fonts: [{ family: 'Calibri', data: baseLatinFaces.Regular }] });
    const runs = pptxWorker.decodeCommandDisplayList(client.state.frame!).primitives.flatMap((item) =>
      item.kind === 'textBox' ? item.lines.flatMap((line) => line.runs) : []);
    const bold = runs.find((run) => run.fontFamily === 'Calibri' && run.bold);
    const regular = runs.find((run) => run.fontFamily === 'Calibri' && !run.bold);
    expect(bold?.fontId).toBeDefined();
    expect(regular?.fontId).toBeDefined();
    expect(bold?.fontId).not.toBe(0xffffffff);
    expect(bold?.fontId).not.toBe(regular?.fontId);
    expect(live.fetch.mock.calls.map(([url]) => String(url))).toContain(`${versionedRoot(baseUrl)}Carlito-Bold.ttf.zst`);
  } finally { await live.dispose(); }
});

test.skipIf(engineKind === 'native').each(['available', 'missing', 'woff2'] as const)('PNG asks for the exact app style before bundled (%s)', async (app) => {
  const { baseLatinFaces } = await import('@betteroffice/shared/baseLatinFaces.generated');
  const baseUrl = `https://font-options.test/png-${app}/`;
  const live = liveFontOptions((input) => String(input) === brandUrl
    ? Promise.resolve(app === 'missing' ? new Response(null, { status: 404 })
      : new Response(app === 'woff2' ? syntheticWoff2.slice() : baseLatinFaces.Bold.slice()))
    : fontAssetResponse(input), false);
  const register = spyOn(PptxRenderer.prototype, 'registerFont');
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const { api } = await live.open({ file: await fontDeck('Calibri', 'alpha beta', 'mixed'),
      fontSource: { bundled: { packs: ['latin'], baseUrl } }, fonts: [
        { family: 'Calibri', data: baseLatinFaces.Regular }, { family: 'Calibri', weight: 'bold', src: brandUrl },
      ] });
    expect(live.fetch).not.toHaveBeenCalled();
    register.mockClear();
    expectPng(await (await api.handleAsync()).renderPng({ slide: 0 }));
    expect(live.requests).toEqual([expect.objectContaining({ kind: 'primary', family: 'Calibri', bold: true, italic: false })]);
    const requested = live.fetch.mock.calls.map(([url]) => String(url));
    const bundledBold = `${versionedRoot(baseUrl)}Carlito-Bold.ttf.zst`;
    expect(requested[0]).toBe(brandUrl);
    if (app === 'missing') expect(requested).toContain(bundledBold);
    else expect(requested).not.toContain(bundledBold);
    const bold = register.mock.calls.find(([family, bold, italic]) => family === 'Calibri' && bold && !italic);
    expect(bold).toBeDefined();
    if (app !== 'missing') expect(bold![3]).toEqual(app === 'woff2' ? await syntheticSfnt() : baseLatinFaces.Bold);
  } finally { warn.mockRestore(); register.mockRestore(); await live.dispose(); }
});

test('the deprecated loader follows app faces', async () => {
  const { baseLatinFaces } = await import('@betteroffice/shared/baseLatinFaces.generated');
  const live = liveFontOptions(async () => new Response(baseLatinFaces.Regular.slice()));
  const loadFontFace = mock(async () => baseLatinFaces.Regular.slice().buffer);
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    await live.open({ file: await fontDeck(brand.family), fonts: [brand], loadFontFace });
    expect(live.fetch).toHaveBeenCalledTimes(1);
    expect(loadFontFace).not.toHaveBeenCalled();
    const load = (live.opener.mock.calls[0]![1] as FontFaceLoading)[fontFaceLoader]!;
    const missing = { family: brand.family, bold: true, italic: false };
    expect(await load(missing)).toBeInstanceOf(ArrayBuffer);
    expect(loadFontFace).toHaveBeenCalledWith(missing);
  } finally { warn.mockRestore(); await live.dispose(); }
});

function controlDeadline(ms: number) {
  const start = fontOptionsDeadline.start;
  let fire: (() => void) | undefined;
  const timer = spyOn(fontOptionsDeadline, 'start').mockImplementation((delay, expire) => {
    if (delay !== ms) return start(delay, expire);
    fire = expire;
    return () => {};
  });
  return { fire: () => { expect(fire).toBeDefined(); fire?.(); }, restore: () => timer.mockRestore() };
}

test.each(['404', 'undecodable WOFF2', 'unsettled'] as const)('an on-demand %s face warns once and opens', async (failure) => {
  const response = failure === '404' ? new Response(null, { status: 404 }) : new Response(brokenWoff2.slice());
  const live = liveFontOptions(async () => failure === 'unsettled' ? new Promise<Response>(() => {}) : response);
  const deadline = controlDeadline(4_000);
  const warning = spyOn(console, 'warn').mockImplementation(() => {});
  const onError = mock((_error: Error) => {});
  try {
    const { onReady } = live.mount({ file: await fontDeck(brand.family), fontSource: emptyPacks, fonts: [brand], onError });
    await waitFor(() => expect(live.fetch).toHaveBeenCalledTimes(1));
    if (failure === 'unsettled') await act(async () => { deadline.fire(); });
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1));
    expect(onError).not.toHaveBeenCalled();
    expect(warning.mock.calls).toEqual([[failure === 'undecodable WOFF2'
      ? expect.stringContaining(`${FONT_FALLBACK_MESSAGE} fonts: "${brand.family}" could not be decoded as WOFF2: `)
      : FONT_FALLBACK_MESSAGE]]);
  } finally { deadline.restore(); warning.mockRestore(); await live.dispose(); }
});

test('invalid app bytes fall back to bundled and are fetched again on a later slide', async () => {
  const { baseLatinFaces } = await import('@betteroffice/shared/baseLatinFaces.generated');
  const baseUrl = 'https://font-options.test/retry/';
  let valid = false;
  const live = liveFontOptions(async (input) => String(input) === brandUrl
    ? new Response(valid ? baseLatinFaces.Regular.slice() : 'not a font') : fontAssetResponse(input));
  const appFetches = () => live.fetch.mock.calls.filter(([url]) => String(url) === brandUrl).length;
  const now = Date.now();
  const clock = spyOn(Date, 'now').mockReturnValue(now);
  const warning = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const { api, client } = await live.open({ file: await fontDeck('Calibri'),
      fontSource: { bundled: { packs: ['latin'], baseUrl } }, fonts: [{ ...brand, family: 'Calibri' }] });
    expect(appFetches()).toBe(1);
    expect(live.fetch.mock.calls.map(([url]) => String(url))).toContain(`${versionedRoot(baseUrl)}Carlito-Regular.ttf.zst`);
    valid = true;
    clock.mockReturnValue(now + 2_001);
    await act(async () => { expect(await api.goToSlide(2)).toBe(true); });
    expect(appFetches()).toBe(2);
    const list = pptxWorker.decodeCommandDisplayList(client.state.frame!);
    expect(list.primitives.some((item) => item.kind === 'textBox' && item.lines.some((line) =>
      line.runs.some((run) => run.fontFamily === 'Calibri' && run.fontId !== 0xffffffff)))).toBe(true);
    expect(warning.mock.calls).toEqual([[FONT_FALLBACK_MESSAGE]]);
  } finally { clock.mockRestore(); warning.mockRestore(); await live.dispose(); }
});

test.each(['junk', 'ttcf', 'OT'] as const)('inline %s bytes are never supplied to the engine', async (signature) => {
  const live = liveFontOptions();
  const warning = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    await live.open({ file: await fontDeck(brand.family), fontSource: 'backstop',
      fonts: [{ family: brand.family, data: new TextEncoder().encode(signature) }] });
    expect(live.opener.mock.calls[0]![1]!.fonts).toEqual([]);
    expect(warning).toHaveBeenCalledTimes(1);
  } finally { warning.mockRestore(); await live.dispose(); }
});

test('unsupported inline WOFF bytes warn and open', async () => {
  const live = liveFontOptions();
  const warning = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    await live.open({ file: await fontDeck(brand.family), fontSource: 'backstop',
      fonts: [{ family: brand.family, data: new TextEncoder().encode('wOFF') }] });
    expect(live.opener.mock.calls[0]![1]!.fonts).toEqual([]);
    expect(warning.mock.calls).toEqual([[`${FONT_FALLBACK_MESSAGE} PptxEditor does not support WOFF fonts yet.`]]);
  } finally { warning.mockRestore(); await live.dispose(); }
});

async function syntheticLayout(live: ReturnType<typeof liveFontOptions>, fontLoading: FontLoading, onError: (error: Error) => void,
  face?: { data: Uint8Array } | { src: string }) {
  const { client, close } = await live.open({ file: await fontDeck('Synthetic', 'AB'), fontSource: emptyPacks, fontLoading, onError,
    fonts: face ? [{ family: 'Synthetic', ...face }] : [] });
  const primitives = pptxWorker.decodeCommandDisplayList(client.state.frame!).primitives;
  await close();
  return primitives;
}

test.each(['on-demand', 'preload'] as const)('WOFF2 data and src faces lay out like TrueType with %s loading', async (fontLoading) => {
  const live = liveFontOptions(async (input) => String(input) === woff2Url ? new Response(syntheticWoff2.slice())
    : String(input) === ttfUrl ? new Response(syntheticTtf.slice()) : new Response(null, { status: 404 }));
  const onError = mock((_error: Error) => {});
  const warning = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    const control = await syntheticLayout(live, fontLoading, onError);
    for (const via of ['data', 'src'] as const) {
      const face = (data: Uint8Array, src: string) => via === 'data' ? { data } : { src };
      const reference = await syntheticLayout(live, fontLoading, onError, face(syntheticTtf, ttfUrl));
      expect(reference).not.toEqual(control);
      expect(await syntheticLayout(live, fontLoading, onError, face(syntheticWoff2, woff2Url))).toEqual(reference);
      if (via === 'data') {
        expect(live.opener.mock.calls[live.opener.mock.calls.length - 1]![1]!.fonts).toEqual([{ family: 'Synthetic', bold: false, italic: false, bytes: await syntheticSfnt() }]);
      }
    }
    expect(live.fetch.mock.calls.filter(([url]) => String(url) === woff2Url)).toHaveLength(1);
    expect(onError).not.toHaveBeenCalled();
    expect(warning).not.toHaveBeenCalled();
  } finally { warning.mockRestore(); await live.dispose(); }
}, 30_000);

test.each(['on-demand', 'preload'] as const)('an undecodable inline WOFF2 face reports a FontOptionsError and opens without it (%s)', async (fontLoading) => {
  const live = liveFontOptions();
  const onError = mock((_error: Error) => {});
  try {
    await live.open({ file: await fontDeck(brand.family), fontSource: 'backstop', fontLoading, onError,
      fonts: [{ family: brand.family, data: brokenWoff2 }] });
    expect(live.opener.mock.calls[0]![1]!.fonts).toEqual([]);
    expectWoff2Error(onError.mock.calls);
  } finally { await live.dispose(); }
});

test('an undecodable preloaded WOFF2 src face reports a FontOptionsError and opens', async () => {
  const live = liveFontOptions(async () => new Response(brokenWoff2.slice()));
  const onError = mock((_error: Error) => {});
  const warning = spyOn(console, 'warn').mockImplementation(() => {});
  try {
    await live.open({ file: await fontDeck(brand.family), fontSource: emptyPacks, fontLoading: 'preload', fonts: [brand], onError });
    expectWoff2Error(onError.mock.calls);
  } finally { warning.mockRestore(); await live.dispose(); }
});

test('an inline WOFF2 face over the host limit is supplied undecoded', async () => {
  const opened = spyOn(peerlessSessionOpener, 'open').mockReturnValue({
    ready: new Promise(() => {}), failure: undefined, subscribeFailure: () => () => {}, dispose: async () => {},
  });
  const onError = mock((_error: Error) => {});
  const bytes = new Uint8Array(64 * 1024 * 1024 + 16);
  bytes.set([0x77, 0x4f, 0x46, 0x32]);
  try {
    render(<PptxEditor file={await deck()} fontSource={emptyPacks} fonts={[{ family: 'Brand', data: bytes }]} onError={onError} />);
    await waitFor(() => expect(opened).toHaveBeenCalledTimes(1), MOUNTED);
    expect(opened.mock.calls[0]![1]!.fonts![0]!.bytes).toBe(bytes);
    expect(onError).not.toHaveBeenCalled();
  } finally { opened.mockRestore(); }
});

test('deprecated byte faces keep their bytes on the configured route, WOFF2 included', async () => {
  configureFonts({ fontSource: { bundled: { packs: ['latin'] } } });
  const opened = spyOn(peerlessSessionOpener, 'open').mockReturnValue({
    ready: new Promise(() => {}), failure: undefined, subscribeFailure: () => () => {}, dispose: async () => {},
  });
  const bytes = new TextEncoder().encode('wOF2');
  try {
    render(<PptxEditor file={await deck()} fonts={[{ family: 'Brand', bytes }]} />);
    await waitFor(() => expect(opened).toHaveBeenCalledTimes(1), MOUNTED);
    expect(opened.mock.calls[0]![1]!.fonts).toEqual([{ family: 'Brand', bold: false, italic: false, bytes }]);
  } finally { opened.mockRestore(); }
});

test('preload fetches every selected Latin face and the unused app face before opening', async () => {
  const baseUrl = 'https://font-options.test/preload/';
  const { baseLatinFaces } = await import('@betteroffice/shared/baseLatinFaces.generated');
  const response = responseControl();
  const live = liveFontOptions((input) => String(input) === brandUrl ? response.pending : fontAssetResponse(input));
  const release = mock(() => {});
  const onError = mock((_error: Error) => {});
  live.decoder.mockReturnValue({ decoder: decodeFontFace, release, take: () => ({} as Worker) });
  const requested = () => live.fetch.mock.calls.map(([url]) => String(url)).sort();
  const expected = [brandUrl, ...latinPack.faces.map(({ file }) => `${versionedRoot(baseUrl)}${file}`)].sort();
  try {
    const bytes = await fontDeck('Calibri');
    const { onReady } = live.mount({ file: new File([bytes.slice()], 'slides.pptx'), fonts: [brand], fontLoading: 'preload', onError,
      fontSource: { bundled: { packs: ['latin'], baseUrl } } });
    await waitFor(() => {
      expect(requested()).toEqual(expected);
      expect(release).toHaveBeenCalledTimes(1);
    }, { timeout: 8_000 });
    expect(live.decoder.mock.calls[0]![0]).toBeInstanceOf(Uint8Array);
    expect(live.decoder.mock.calls[0]![0]).toEqual(bytes);
    expect(live.opener).not.toHaveBeenCalled();
    await act(async () => { response.release(new Response(baseLatinFaces.Regular.slice())); });
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1), MOUNTED);
    expect(live.opener.mock.calls[0]![1]!.fonts).toEqual([]);
    expect(onError).not.toHaveBeenCalled();
  } finally { await live.dispose(); }
}, 15_000);

test('preload fetches each family dictionary once when faces load one at a time', async () => {
  const baseUrl = 'https://font-options.test/preload-dictionary/';
  const { baseLatinFaces } = await import('@betteroffice/shared/baseLatinFaces.generated');
  const brandResponse = responseControl();
  const held: Array<() => void> = [];
  const live = liveFontOptions((input) => {
    const url = String(input);
    if (url === brandUrl) return brandResponse.pending;
    if (url.includes('/Selawik-') || url.endsWith('-Regular.ttf.zst')) return fontAssetResponse(input);
    return new Promise<Response>((resolve) => { held.push(() => { void fontAssetResponse(input).then(resolve); }); });
  });
  const release = mock(() => {});
  live.decoder.mockReturnValue({ decoder: (bytes, options) => decodeFontFace(bytes, options), release, take: () => ({} as Worker) });
  const requested = () => live.fetch.mock.calls.map(([url]) => String(url));
  const regular = `${versionedRoot(baseUrl)}Selawik-Regular.ttf.zst`;
  const expected = [brandUrl, ...latinPack.faces.map(({ file }) => `${versionedRoot(baseUrl)}${file}`)].sort();
  const onError = mock((_error: Error) => {});
  try {
    const { onReady } = live.mount({ file: await fontDeck('Calibri'), fonts: [brand], fontLoading: 'preload', onError,
      fontSource: { bundled: { packs: ['latin'], baseUrl } } });
    await waitFor(() => expect(held).toHaveLength(6), { timeout: 8_000 });
    while (!requested().includes(regular)) {
      await act(async () => { held.shift()?.(); });
      await waitFor(() => expect(held.length === 6 || requested().includes(regular)).toBe(true), { timeout: 8_000 });
    }
    while (held.length > 0 || requested().length < expected.length) {
      const before = requested().length;
      await act(async () => { for (const releaseHeld of held.splice(0)) releaseHeld(); });
      if (requested().length < expected.length) {
        await waitFor(() => expect(held.length > 0 || requested().length > before).toBe(true), { timeout: 8_000 });
      }
    }
    expect(requested().sort()).toEqual(expected);
    expect(live.opener).not.toHaveBeenCalled();
    await act(async () => { brandResponse.release(new Response(baseLatinFaces.Regular.slice())); });
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1), MOUNTED);
    expect(onError).not.toHaveBeenCalled();
  } finally { await live.dispose(); }
}, 30_000);

test('provider preload warms the app bytes before any session lookup', async () => {
  const { baseLatinFaces } = await import('@betteroffice/shared/baseLatinFaces.generated');
  const response = responseControl();
  const live = liveFontOptions(() => response.pending);
  const resolve = mock(() => undefined);
  const provider: FontProvider = { resolve, resolveFamily: resolve, resolveScriptFallback: resolve,
    resolveLastResort: () => async () => null! };
  try {
    const { onReady } = live.mount({ file: await fontDeck(brand.family), fonts: [brand], fontLoading: 'preload', fontSource: provider });
    await waitFor(() => expect(live.fetch).toHaveBeenCalledTimes(1));
    expect(live.opener).not.toHaveBeenCalled();
    expect(live.decoder).not.toHaveBeenCalled();
    await act(async () => { response.release(new Response(baseLatinFaces.Regular.slice())); });
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1), MOUNTED);
    expect(live.fetch).toHaveBeenCalledTimes(1);
    expect(resolve).not.toHaveBeenCalled();
  } finally { await live.dispose(); }
});

test.each(['failure', 'timeout', 'unmount', 'new file'] as const)('preload handles %s while the session is held', async (outcome) => {
  const response = responseControl();
  const failure = new Error('Font unavailable');
  const live = liveFontOptions(async () => {
    if (outcome === 'failure') throw failure;
    return response.pending;
  });
  const deadline = controlDeadline(30_000);
  const onError = mock((_error: Error, _info?: { recoverable: boolean }) => {});
  try {
    const file = await fontDeck('Calibri');
    const { view, onReady } = live.mount({ file, fonts: [brand], fontLoading: 'preload', fontSource: emptyPacks, onError });
    await waitFor(() => expect(live.fetch).toHaveBeenCalledTimes(1));
    const signal = live.fetch.mock.calls[0]![1]!.signal!;
    if (outcome === 'timeout') await act(async () => { expect(live.opener).not.toHaveBeenCalled(); deadline.fire(); });
    if (outcome === 'unmount' || outcome === 'new file') {
      expect(live.opener).not.toHaveBeenCalled();
      if (outcome === 'unmount') view.unmount();
      else view.rerender(<PptxEditor file={file.slice()} fonts={[]} fontSource={emptyPacks} onReady={onReady} onError={onError} />);
      await act(async () => { response.release(new Response('wOF2')); });
      expect(signal.aborted).toBe(true);
      expect(onError).not.toHaveBeenCalled();
      if (outcome === 'unmount') { expect(live.opener).not.toHaveBeenCalled(); return; }
    } else {
      await waitFor(() => expect(onError).toHaveBeenCalledTimes(1));
      if (outcome === 'failure') expect(onError.mock.calls[0]![0]).toBe(failure);
      else expect(onError.mock.calls[0]![0]).toEqual(new Error('Timed out preloading presentation fonts'));
      expect(onError.mock.calls[0]).toEqual([expect.anything(), { recoverable: true }]);
    }
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1), MOUNTED);
    expect(live.opener).toHaveBeenCalledTimes(1);
    expect(onError).toHaveBeenCalledTimes(outcome === 'failure' || outcome === 'timeout' ? 1 : 0);
  } finally { deadline.restore(); await live.dispose(); }
});

test('an open without preload clears the previous preload completion', async () => {
  const { baseLatinFaces } = await import('@betteroffice/shared/baseLatinFaces.generated');
  const fetch = spyOnFontFetch(async () => new Response(baseLatinFaces.Regular.slice()));
  const defaults = normalizeFontOptions({});
  const first: FontOptionsOpen = { defaults, props: { file: ttf(1), fontSource: emptyPacks, fontLoading: 'preload', fonts: [brand] } };
  const next: FontOptionsOpen = { defaults, props: { file: ttf(2), fontSource: emptyPacks } };
  const rendered = mock(() => 'Opened');
  const warned = { current: false };
  const ui = (open: FontOptionsOpen) => <FontOptionsHost open={open} editorProps={open.props} warned={warned}
    render={rendered} Failure={() => null} fallback="Loading" />;
  try {
    const view = render(ui(first));
    await waitFor(() => expect(rendered).toHaveBeenCalledTimes(1));
    view.rerender(ui(next));
    rendered.mockClear();
    view.rerender(ui(first));
    expect(rendered).not.toHaveBeenCalled();
    expect(view.getByText('Loading')).toBeDefined();
    await waitFor(() => expect(rendered).toHaveBeenCalledTimes(1));
    view.unmount();
  } finally { fetch.mockRestore(); }
});

test('a provider lookup stops after abort even if the first loader settles later', async () => {
  let finish!: (bytes: ArrayBuffer) => void;
  const pending = new Promise<ArrayBuffer>((resolve) => { finish = resolve; });
  const first = mock(() => pending);
  const next = mock(() => undefined);
  const load = adaptFontProvider({ resolve: () => first, resolveFamily: next, resolveLightVariant: next });
  const controller = new AbortController();
  const warn = mock(() => {});
  const loading = load({ kind: 'primary', family: 'Brand', bold: false, italic: false }, warn, controller.signal);
  await waitFor(() => expect(first).toHaveBeenCalledTimes(1));
  controller.abort();
  finish(new ArrayBuffer(0));
  expect(await loading).toBeNull();
  expect(next).not.toHaveBeenCalled();
  expect(warn).not.toHaveBeenCalled();
});

test.each([false, true])('a late opening scan does not repeat host coverage lookup (bold %s)', async (bold) => {
  type Scan = Awaited<ReturnType<typeof coverageScan.scanOpeningSlide>>;
  const { baseLatinFaces } = await import('@betteroffice/shared/baseLatinFaces.generated');
  let finishScan!: (result: Scan) => void;
  const scan = spyOn(coverageScan, 'scanOpeningSlide').mockReturnValue(new Promise((resolve) => { finishScan = resolve; }));
  let finishCoverage!: (bytes: ArrayBuffer) => void;
  const pending = new Promise<ArrayBuffer>((resolve) => { finishCoverage = resolve; });
  const provider: FontProvider = {
    resolve: () => undefined, resolveFamily: () => undefined,
    resolveScriptFallback: () => () => pending,
    resolveLastResort: () => async () => baseLatinFaces.Regular.slice().buffer,
  };
  const live = liveFontOptions();
  const coverage = () => live.requests.filter((request) =>
    'kind' in request && request.kind === 'coverage' && request.script === 'cjk-jp');
  try {
    const { onReady } = live.mount({ file: await fontDeck('Calibri', 'こんにちは', bold), fontSource: provider });
    await waitFor(() => expect(coverage()).toHaveLength(1), MOUNTED);
    expect(coverage()[0]).toMatchObject({ bold });
    await act(async () => {
      finishScan({ scripts: ['cjk-jp'], openingSlideMetafile: false, packageMetafile: false });
      finishCoverage(baseLatinFaces.Regular.slice().buffer);
    });
    await waitFor(() => expect(onReady).toHaveBeenCalledTimes(1), MOUNTED);
    expect(coverage()).toHaveLength(1);
  } finally { scan.mockRestore(); await live.dispose(); }
});

test('backstop uses embedded Base Latin through navigation, editing, presentation and both PNG paths', async () => {
  const live = liveFontOptions();
  const click = spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
  const createUrl = spyOn(URL, 'createObjectURL').mockReturnValue('blob:slide');
  const revokeUrl = spyOn(URL, 'revokeObjectURL').mockImplementation(() => {});
  try {
    await live.control();
    const { api, client, view } = await live.open({ file: await fontDeck(['Calibri', 'Cambria']),
      fontSource: 'backstop', experimentalSlicedFonts: true });
    const textRuns = () => pptxWorker.decodeCommandDisplayList(client.state.frame!).primitives
      .flatMap((primitive) => primitive.kind === 'textBox' ? primitive.lines.flatMap((line) => line.runs) : []);
    expect(textRuns().some((run) => 'paintFontFamily' in run &&
      run.paintFontFamily === 'BetterOffice Base Latin' && run.text.includes('alpha'))).toBe(true);
    await act(async () => { expect(await api.goToSlide(2)).toBe(true); });
    const content = (await client.read()).result;
    if (!content.ok) throw new Error(content.failure.message);
    const { slideId, shapeId, storyId } = content.stories.find((story) => story.slideId === client.state.activeSlideId)!;
    await act(async () => {
      await client.dispatch({ kind: 'insertText', payload: { text: 'こんにちは ', inputTime: 1, undoGroup: 'font',
        style: { fontFamily: 'New Family', bold: false, italic: false },
        at: { source: 'confirmed', selection: { slideId, shapeId, storyId, anchor: 0, focus: 0, affinity: 'downstream' } } } });
    });
    await waitFor(() => {
      expect(live.requests).toContainEqual(expect.objectContaining({ kind: 'primary', family: 'New Family' }));
      expect(live.requests).toContainEqual(expect.objectContaining({ kind: 'coverage', script: 'cjk-jp' }));
    });
    expect((await client.thumbnail(slideId)).status).toBe('frame');
    await act(async () => { fireEvent.click(view.getByTestId('pptx-present')); });
    const dialog = await waitFor(() => view.getByRole('dialog'));
    await waitFor(() => expect(dialog.querySelector('canvas')?.width).toBeGreaterThan(300));
    await act(async () => { fireEvent.keyDown(dialog, { key: 'Escape' }); });
    await waitFor(() => expect(view.queryByRole('dialog')).toBeNull());
    await act(async () => {
      expect(await api.commands.execute('exportPng', null)).toMatchObject({ ok: true });
      expectPng(await (await api.handleAsync()).renderPng({ slide: slideId }));
    });
    live.expectOffline();
  } finally { click.mockRestore(); createUrl.mockRestore(); revokeUrl.mockRestore(); await live.dispose(); }
});

test.skipIf(engineKind === 'native')('host lookups reach the provider with their arguments and a supplied exact face is skipped', async () => {
  const live = liveFontOptions();
  const receivers: FontProvider[] = [];
  const primary = (name: string) => mock(function (this: FontProvider, family: string, bold: boolean, italic: boolean) {
    receivers.push(this);
    calls.push([name, family, bold, italic]);
    return undefined;
  });
  const calls: unknown[][] = [];
  const provider: FontProvider = {
    resolve: primary('resolve'), resolveFamily: primary('resolveFamily'), resolveLightVariant: primary('resolveLightVariant'),
    resolveScriptFallback(script, bold, italic, ...family) {
      receivers.push(this); calls.push(['coverage', script, bold, italic, ...family]);
      return undefined;
    },
    resolveGlyphFallback(family, bold, italic, office) {
      receivers.push(this); calls.push(['glyph', family, bold, italic, office]);
      return undefined;
    },
    resolveLastResort(family, bold, italic, office) {
      receivers.push(this); calls.push(['last-resort', family, bold, italic, office]);
      return async () => null!;
    },
  };
  try {
    await live.control();
    const { baseLatinFaces } = await import('@betteroffice/shared/baseLatinFaces.generated');
    const { api, client, close } = await live.open({ file: await fontDeck('Simplified Arabic', 'alpha مرحبا こんにちは', true),
      fontSource: provider });
    expect(pptxWorker.decodeCommandDisplayList(client.state.frame!).primitives.some((primitive) =>
      primitive.kind === 'textBox' && primitive.lines.some((line) => line.runs.some((run) => run.fontId === 0xffffffff)))).toBe(true);
    expectPng(await (await api.handleAsync()).renderPng({ slide: 0 }));
    expect(calls).toEqual(expect.arrayContaining([
      ['resolve', 'Simplified Arabic', true, false],
      ['resolveFamily', 'Simplified Arabic', true, false],
      ['resolveLightVariant', 'Simplified Arabic', true, false],
      ['last-resort', 'Simplified Arabic', true, false, 'powerpoint'],
      ['coverage', 'arabic', true, false, 'Simplified Arabic'],
      ['coverage', 'arabic', false, false, 'Simplified Arabic'],
      ['coverage', 'cjk-jp', false, false],
      ['glyph', 'Simplified Arabic', true, false, 'powerpoint'],
    ]));
    expect(live.requests).toContainEqual(expect.objectContaining({ kind: 'last-resort', family: 'Simplified Arabic', office: 'powerpoint' }));
    expect(live.requests).toContainEqual(expect.objectContaining({ kind: 'coverage', script: 'cjk-jp', family: '', italic: false }));
    expect(receivers.every((receiver) => receiver === provider)).toBe(true);
    await close();
    live.requests.length = 0;
    const supplied = await live.open({ file: await fontDeck('Liberation Sans'), fontSource: provider,
      fonts: [{ family: 'Liberation Sans', data: baseLatinFaces.Regular }] });
    expect(pptxWorker.decodeCommandDisplayList(supplied.client.state.frame!).primitives.some((primitive) =>
      primitive.kind === 'textBox' && primitive.lines.some((line) => line.runs.some((run) =>
        run.fontFamily === 'Liberation Sans' && run.fontId !== 0xffffffff)))).toBe(true);
    await (await supplied.api.handleAsync()).renderPng({ slide: 0 });
    expect(live.requests.some((request) => 'kind' in request && request.kind === 'primary')).toBe(false);
    live.expectOffline();
  } finally { await live.dispose(); }
});

test.each(['rejects', 'never settles'] as const)('a provider that %s still opens and exports', async (behavior) => {
  const live = liveFontOptions();
  const warning = spyOn(console, 'warn').mockImplementation(() => {});
  const onError = mock((_error: Error) => {});
  const timeout = setTimeout;
  let deadlines = 0;
  const bytes = mock(() => behavior === 'rejects' ? Promise.reject(new Error('Unavailable'))
    : new Promise<ArrayBuffer>(() => {}));
  const provider: FontProvider = {
    resolve: () => bytes, resolveFamily: () => { throw new Error('Unavailable'); },
    resolveScriptFallback: () => undefined, resolveLastResort: () => bytes,
  };
  try {
    await live.control();
    warning.mockClear();
    globalThis.setTimeout = ((callback: () => void, delay?: number) => {
      if (delay === 5000) deadlines += 1;
      return timeout(callback, delay === 5000 ? 80 : delay);
    }) as typeof setTimeout;
    const { api } = await live.open({ file: await fontDeck('Calibri'), fontSource: provider, onError });
    expect(bytes).toHaveBeenCalled();
    expect(deadlines).toBeGreaterThan(0);
    expectPng(await (await api.handleAsync()).renderPng({ slide: 0 }));
    expect(onError).not.toHaveBeenCalled();
    expect(warning.mock.calls.filter(([message]) => message === FONT_FALLBACK_MESSAGE))
      .toHaveLength(behavior === 'rejects' ? 1 : 0);
    live.expectOffline();
  } finally { globalThis.setTimeout = timeout; warning.mockRestore(); await live.dispose(); }
});

test.each(['prop', 'configured'] as const)('google from %s reports UnsupportedSource once and opens', async (kind) => {
  const live = liveFontOptions();
  const fonts = [{ family: 'Remote Brand', src: 'https://font-options.test/brand.woff2' }];
  const onError = mock((_error: Error, _info?: { recoverable: boolean }) => {});
  try {
    await live.control();
    if (kind === 'configured') configureFonts({ fontSource: 'google', fonts });
    const { api, client } = await live.open({ file: await fontDeck('Calibri'),
      ...(kind === 'prop' ? { fontSource: 'google', fonts } : { fonts: undefined }), onError }, true);
    expect(onError).toHaveBeenCalledTimes(1);
    expect(onError.mock.calls[0]![0]).toBeInstanceOf(FontOptionsError);
    expect(onError.mock.calls[0]![0]).toMatchObject({ code: 'UnsupportedSource' });
    expect(onError.mock.calls[0]).toEqual([expect.anything(), { recoverable: true }]);
    expect((await (await api.handleAsync()).snapshot()).slides).toHaveLength(2);
    expect(pptxWorker.decodeCommandDisplayList(client.state.frame!).primitives
      .some((primitive) => primitive.kind === 'textBox' && primitive.lines.some((line) =>
        line.runs.some((run) => 'paintFontFamily' in run && run.paintFontFamily === 'BetterOffice Base Latin')))).toBe(true);
    live.expectOffline();
  } finally { await live.dispose(); }
});
