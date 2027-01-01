import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, beforeEach, expect, mock, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { createRef, useLayoutEffect } from 'react';
import { rezipPartsToArrayBuffer, toBytes } from '@betteroffice/docx/docx/rezip/parts';
import { residentWorkerFactory, type InProcessResidentWorker } from '@betteroffice/docx/yrs/__fixtures__/residentWorker';
import { preloadEditWasm } from '@betteroffice/docx/yrs/wasm/index';
import { preloadOpcWasm } from '@betteroffice/docx/wasm/opc';
import type { DocxEngineWorkerRequest, DocxFontEnvironment } from '@betteroffice/docx/yrs';
import { configureFonts, FontOptionsError, resetFontOptionsForTests } from '@betteroffice/fonts/options';
import { spyOnFontFetch } from '../../../../../fonts/src/fontFetch.test-support';
import { fontAssetResponse } from '../../../../../fonts/src/test-assets';
import { createFontRuntime } from '../../../../../fonts/src/fontRuntime';
import intlManifest from '../../../../../fonts-intl/assets/manifest.json';
import latinManifest from '../../../../../fonts-latin/assets/manifest.json';
import { DocxEditor, type DocxEditorProps, type DocxEditorRef, type DocxErrorInfo } from '../../DocxEditor';
import { usePeerlessEditSession, type PeerlessEditSessionBinding } from '../hooks/usePeerlessEditSession';
import { resetEngineChoiceForTests, setMissingWorkerCapabilitiesForTests } from '../internals/engineChoice';
import * as paged from './PeerlessPagedEditor';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, render, waitFor } = await import('@testing-library/react');
const docx = new URL('../../../../../docx/src/', import.meta.url);
const editWasm = new URL('wasm/generated/edit/docx_edit_bg.wasm', docx);
const opcWasm = new URL('wasm/generated/opc/ooxml_opc_bg.wasm', docx);
const applicationCode = new Set([
  editWasm.href,
  opcWasm.href,
  new URL('wasm/generated/parse/docx_parse_bg.wasm', docx).href,
  new URL('wasm/generated/query/docx_query_bg.wasm', docx).href,
  new URL('yrs/docxWorker.mjs', docx).href,
  new URL('yrs/docxWorker.browser.ts', docx).href,
]);
const appFace = new Uint8Array(readFileSync(new URL('../../../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
const baseLatin = new Uint8Array(readFileSync(new URL('../../../../../../crates/base-latin/fonts/BetterOfficeBaseLatin-Regular.ttf', import.meta.url)));
const appUrl = 'https://app.example/fonts/regular.ttf';
const unusedAppUrl = 'https://app.example/fonts/unused.ttf';
const woff2Url = 'https://app.example/fonts/synthetic.woff2';
const syntheticWoff2 = new Uint8Array(readFileSync(new URL(
  '../../../../../../crates/betteroffice-fonts/tests/fixtures/Synthetic-Regular.woff2', import.meta.url,
)));
const syntheticRun = '<w:p><w:r><w:rPr><w:rFonts w:ascii="Synthetic" w:hAnsi="Synthetic"/></w:rPr><w:t>AB</w:t></w:r></w:p>';
const intlFiles = intlManifest.faces.map(face => face.file);
const workers: InProcessResidentWorker[] = [];
const workerRequests: DocxEngineWorkerRequest[] = [];
const restorers: (() => void)[] = [];
let start: Awaited<ReturnType<typeof residentWorkerFactory>>;
let source: Uint8Array;

function documentBytes(bold = false, bodyXml?: string): Uint8Array {
  const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const parts = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const body = bodyXml ?? '<w:p><w:r><w:rPr><w:rFonts w:ascii="Noto Sans Thai" w:hAnsi="Noto Sans Thai" w:cs="Noto Sans Thai"/></w:rPr><w:t>ไทย</w:t></w:r></w:p>' +
    `<w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>${bold ? '<w:b/>' : ''}</w:rPr><w:t>Plain text</w:t></w:r></w:p>`;
  return new Uint8Array(rezipPartsToArrayBuffer(new Map<string, Uint8Array>([
    ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${parts}"><Relationship Id="doc" Type="${office}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${word}"><w:body>${body}<w:sectPr/></w:body></w:document>`)],
  ])));
}

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(editWasm)));
  await preloadOpcWasm(new Uint8Array(readFileSync(opcWasm)));
  start = await residentWorkerFactory({ transferBuffers: true });
  source = documentBytes();
}, 30_000);

beforeEach(() => {
  workerRequests.length = 0;
  setMissingWorkerCapabilitiesForTests([]);
  const descriptor = Object.getOwnPropertyDescriptor(globalThis, 'Worker');
  Object.defineProperty(globalThis, 'Worker', { configurable: true, value: class {
    constructor() {
      const worker = start();
      workers.push(worker);
      const post = worker.postMessage.bind(worker);
      worker.postMessage = (message, transfer) => {
        if ('id' in message) workerRequests.push(structuredClone(message));
        post(message, transfer);
      };
      return worker;
    }
  } });
  restorers.push(() => {
    for (const worker of workers.splice(0)) worker.terminate();
    if (descriptor) Object.defineProperty(globalThis, 'Worker', descriptor);
    else Reflect.deleteProperty(globalThis, 'Worker');
  });
});

afterEach(async () => {
  cleanup();
  await act(async () => { await new Promise<void>(resolve => setImmediate(resolve)); });
  for (const restore of restorers.splice(0).reverse()) restore();
  resetEngineChoiceForTests();
  resetFontOptionsForTests();
});

afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

function watchFonts(baseUrl?: string, fail?: string, woff2 = syntheticWoff2) {
  const requested: string[] = [];
  const fetch = spyOnFontFetch(async input => {
    const url = typeof input === 'string' ? input : 'url' in input ? input.url : input.href;
    if (applicationCode.has(url)) return new Response(new Uint8Array(readFileSync(new URL(url))));
    requested.push(url);
    if (url === fail) return new Response(null, { status: 503 });
    if (url === appUrl || url === unusedAppUrl) return new Response(appFace);
    if (url === woff2Url) return new Response(woff2, { headers: { 'Content-Type': 'font/woff2' } });
    if (baseUrl && url.startsWith(baseUrl)) return fontAssetResponse(url);
    return new Response(null, { status: 404 });
  });
  restorers.push(() => fetch.mockRestore());
  return requested;
}

type EditorOptions = Pick<DocxEditorProps, 'documentBuffer' | 'fontSource' | 'fontLoading' | 'fonts' | 'onError' | 'measurementFontProvider'>;

function mountEditor(props: EditorOptions, onPaint = () => {}) {
  const ref = createRef<DocxEditorRef>();
  let binding: PeerlessEditSessionBinding | undefined;
  const canvas = document.createElement('canvas');
  const canvasForPage = () => canvas;
  const drawImage = mock(onPaint);
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
    drawImage, save() {}, restore() {}, setTransform() {}, clearRect() {},
  } as unknown as CanvasRenderingContext2D);
  const surface = spyOn(paged, 'PeerlessPagedEditor').mockImplementation(function Surface({ sessionOptions, onReady }) {
    const session = usePeerlessEditSession({ ...sessionOptions, canvasForPage });
    useLayoutEffect(() => {
      if (session.status === 'ready') { binding = session.binding; onReady?.(session.binding); }
    }, [session, onReady]);
    return null;
  });
  restorers.push(() => context.mockRestore(), () => surface.mockRestore());
  const editor = (name?: string, options?: EditorOptions) => <DocxEditor ref={ref} documentBuffer={source} {...props} {...options}
    documentName={name} showToolbar={false} />;
  const view = render(editor());
  return {
    ref,
    rerender(name: string, options?: EditorOptions) { view.rerender(editor(name, options)); },
    unmount: view.unmount,
    async rendered() {
      await waitFor(() => {
        expect(binding?.viewStore.getSnapshot().geometry?.pages).toHaveLength(1);
        expect(drawImage).toHaveBeenCalled();
      });
    },
  };
}

function firstFace(key: string) {
  const init = workerRequests.find(request => request.type === 'commandInit')?.request;
  if (!init || typeof init.fontRegistrationSlots !== 'object') throw new Error('Missing first-frame font registrations');
  const slot = init.fontRegistrationSlots.fontChains?.[key]?.[0];
  if (slot === undefined) throw new Error(`Missing first-frame font chain for ${key}`);
  const face = init.fonts[slot];
  return face instanceof Uint8Array ? face : init.fonts[face!.substituteOf];
}

function faceRequests(urls: string[]): string[] {
  return urls.filter(url => !url.endsWith('/decoder/fontpack.wasm'));
}

async function settleFonts() {
  await act(async () => { await new Promise<void>(resolve => setTimeout(resolve, 50)); });
}

async function waitForFontRefresh() {
  await waitFor(() => expect(workerRequests.some(request =>
    request.type === 'edit' && request.command.kind === 'setFontEnvironment')).toBe(true));
}

function expectSyntheticFace(data: unknown) {
  const bytes = data instanceof Uint8Array ? data : data instanceof ArrayBuffer ? new Uint8Array(data) : undefined;
  expect(bytes).toBeDefined();
  if (bytes!.length === syntheticWoff2.length && bytes!.every((byte, index) => byte === syntheticWoff2[index])) return;
  expect(bytes!.subarray(0, 4)).toEqual(new Uint8Array([0, 1, 0, 0]));
  const name = Array.from('Synthetic', letter => [0, letter.charCodeAt(0)]).flat();
  expect(bytes!.some((_, index) => name.every((byte, offset) => bytes![index + offset] === byte))).toBe(true);
}

function expectSyntheticSfnt(data: unknown) {
  const bytes = data instanceof Uint8Array ? data : data instanceof ArrayBuffer ? new Uint8Array(data) : undefined;
  expect(bytes).toBeDefined();
  expect(bytes!.subarray(0, 4)).toEqual(new Uint8Array([0, 1, 0, 0]));
  const name = Array.from('Synthetic', letter => [0, letter.charCodeAt(0)]).flat();
  expect(bytes!.some((_, index) => name.every((byte, offset) => bytes![index + offset] === byte))).toBe(true);
}

for (const fontLoading of ['on-demand', 'preload'] as const) {
  for (const source of ['data', 'src'] as const) {
    test(`WOFF2 app face from ${source} shapes text with ${fontLoading} loading`, async () => {
      const urls = watchFonts();
      const onError = mock((_error: Error) => {});
      const editor = mountEditor({ documentBuffer: documentBytes(false, syntheticRun), fontLoading,
        fontSource: { bundled: { packs: [] } }, onError,
        fonts: [{ family: 'Synthetic', ...(source === 'data' ? { data: syntheticWoff2 } : { src: woff2Url }) }],
      });
      await editor.rendered();
      await waitForFontRefresh();
      const refresh = workerRequests.find(request => request.type === 'edit' && request.command.kind === 'setFontEnvironment');
      if (refresh?.type !== 'edit' || refresh.command.kind !== 'setFontEnvironment') throw new Error('No worker font update');
      const { chains, faces } = refresh.command.payload as DocxFontEnvironment;
      const face = faces[chains['synthetic|0|0']![0]!];
      expect(face).toMatchObject({ family: 'Synthetic' });
      expectSyntheticFace(face && 'data' in face ? face.data : undefined);
      if (fontLoading === 'preload') expectSyntheticSfnt(firstFace('synthetic|0|0'));
      expect(urls.includes(woff2Url)).toBe(source === 'src');
      expect(onError).not.toHaveBeenCalled();
    }, 20_000);
  }
}

for (const source of ['data', 'src'] as const) {
  test(`undecodable WOFF2 app face from ${source} reports a FontOptionsError once when preloaded`, async () => {
    const bytes = new Uint8Array(64).fill(0xff);
    bytes.set(new TextEncoder().encode('wOF2'));
    watchFonts(undefined, undefined, bytes);
    const onError = mock((_error: Error) => {});
    mountEditor({ documentBuffer: documentBytes(false, syntheticRun), fontLoading: 'preload',
      fontSource: { bundled: { packs: [] } }, onError,
      fonts: [{ family: 'Synthetic', ...(source === 'data' ? { data: bytes } : { src: woff2Url }) }],
    });
    await waitFor(() => expect(onError).toHaveBeenCalled());
    expect(onError.mock.calls[0]?.[0]).toBeInstanceOf(FontOptionsError);
    expect(onError.mock.calls[0]?.[0]).toMatchObject({ code: 'InvalidFontOptions' });
    await new Promise(resolve => setTimeout(resolve, 250));
    expect(onError).toHaveBeenCalledTimes(1);
  }, 20_000);
}

test('a preloaded WOFF2 face over the worker input limit is left to the worker as on-demand faces are', async () => {
  const bytes = new Uint8Array(64 * 1024 * 1024 + 16);
  bytes.set(new TextEncoder().encode('wOF2'));
  watchFonts();
  const onError = mock((_error: Error) => {});
  mountEditor({ documentBuffer: documentBytes(false, syntheticRun), fontLoading: 'preload',
    fontSource: { bundled: { packs: [] } }, onError, fonts: [{ family: 'Synthetic', data: bytes }],
  });
  await waitFor(() => expect(onError).toHaveBeenCalled());
  expect(onError.mock.calls[0]?.[0]).not.toBeInstanceOf(FontOptionsError);
}, 20_000);

test('a configured pack subset loads only selected faces and uses Base Latin for excluded families', async () => {
  const baseUrl = 'https://subset.example/fonts/';
  const urls = watchFonts(baseUrl);
  configureFonts({ fontSource: { bundled: { packs: ['intl'], baseUrl } } });
  const editor = mountEditor({});
  await editor.rendered();
  expect(faceRequests(urls)).toEqual([`${baseUrl}intl/${intlManifest.version}/NotoSansThai-Regular.ttf.zst`]);
  expect(firstFace('calibri|0|0')).toEqual(baseLatin);
}, 20_000);

test('a baseUrl reaches createFontProvider unchanged and changing loading after open keeps the provider', async () => {
  const baseUrl = 'https://on-demand.example/assets/';
  watchFonts(baseUrl);
  const create = spyOn(await import('@betteroffice/fonts'), 'createFontProvider');
  restorers.push(() => create.mockRestore());
  const editor = mountEditor({ fontSource: { bundled: { baseUrl } } });
  await editor.rendered();
  const options = create.mock.calls[0]?.[0];
  const source = options && 'fontSource' in options ? options.fontSource : undefined;
  expect(source && typeof source === 'object' && 'bundled' in source ? source.bundled.baseUrl : undefined).toBe(baseUrl);
  editor.rerender('Same document', { fontLoading: 'preload' });
  await settleFonts();
  expect(create).toHaveBeenCalledTimes(1);
  expect(workerRequests.filter(request => request.type === 'openSource')).toHaveLength(1);
}, 20_000);

test('a prepared bundled provider supplies a script fallback for an app family', async () => {
  const { prepareFontSource } = await import('./preparedFontSource');
  const { provider } = await prepareFontSource({ kind: 'bundled', packs: ['intl'], profile: 'full' }, 'on-demand', [
    { family: 'App Sans', key: 'app sans|false|false', bold: false, italic: false, weight: 400, style: 'normal', src: appUrl },
  ]);
  expect(provider.resolveScriptFallback('thai', false, false, 'App Sans')).toBeFunction();
});

test('a selected pack counts only families without any face as general fallbacks', async () => {
  const { prepareFontSource } = await import('./preparedFontSource');
  const { provider } = await prepareFontSource({ kind: 'bundled', packs: ['cjk'], profile: 'full' }, 'on-demand', [
    { family: 'App Sans', key: 'app sans|false|false', bold: false, italic: false, weight: 400, style: 'normal', src: appUrl },
  ]);
  for (const bold of [false, true]) {
    for (const family of ['Noto Sans SC', 'Montserrat Light', 'App Sans']) expect(provider.isGeneralFallback!(family, bold, false), family).toBe(false);
    expect(provider.isGeneralFallback!('Garden', bold, false)).toBe(true);
  }
});

test('preload completes the selected pack before paint and shares one preparation across refresh and 50 rerenders', async () => {
  const baseUrl = 'https://preload.example/fonts/';
  const urls = watchFonts(baseUrl);
  const preparation = spyOn(await import('./preparedFontSource'), 'prepareFontSource');
  restorers.push(() => preparation.mockRestore());
  let firstPaintUrls: string[] | undefined;
  const editor = mountEditor({ fontSource: { bundled: { packs: ['intl'], baseUrl } }, fontLoading: 'preload', fonts: [
    { family: 'Calibri', src: appUrl },
    { family: 'Calibri', weight: 700, src: appUrl },
    { family: 'Unused App Face', src: unusedAppUrl },
  ] }, () => { firstPaintUrls ??= [...urls]; });
  for (let index = 0; index < 50; index++) editor.rerender(`Rename ${index}`);
  await editor.rendered();
  await waitForFontRefresh();
  const expected = [...intlFiles.map(file => `${baseUrl}intl/${intlManifest.version}/${file}`), appUrl, unusedAppUrl].sort();
  expect(faceRequests(firstPaintUrls ?? []).sort()).toEqual(expected);
  expect(urls).toEqual(firstPaintUrls!);
  expect(firstFace('calibri|0|0')).toEqual(appFace);
  expect(preparation).toHaveBeenCalledTimes(1);
  expect(workerRequests.filter(request => request.type === 'openSource')).toHaveLength(1);
}, 30_000);

for (const explicitRoot of [true, false]) {
  test(`on-demand paint reports missing packs only with an explicit root (${explicitRoot})`, async () => {
    const root = 'https://missing-docx.example/fonts/';
    const files = { latin: 'Carlito-Regular.ttf.zst', intl: 'NotoSansThai-Regular.ttf.zst' };
    const runtime = createFontRuntime(async pack => {
      const file = pack === 'latin' || pack === 'intl' ? files[pack] : undefined;
      return { urls: file === undefined ? undefined : { [file]: () => new URL(file, root) } };
    });
    const create = spyOn(await import('@betteroffice/fonts'), 'createFontProvider').mockImplementation(runtime.createFontProvider);
    restorers.push(() => create.mockRestore());
    const urls = watchFonts();
    const onError = mock((_error: Error, _info?: DocxErrorInfo) => {});
    const fontSource: EditorOptions['fontSource'] = {
      bundled: { packs: ['latin', 'intl'], ...(explicitRoot ? { baseUrl: root } : {}) },
    };
    const editor = mountEditor({ fontSource, onError });
    const expected = explicitRoot
      ? [`${root}latin/${latinManifest.version}/${files.latin}`, `${root}intl/${intlManifest.version}/${files.intl}`]
      : [root + files.latin, root + files.intl];
    const checkOpen = async (count: number) => {
      await editor.rendered();
      await waitFor(() => {
        expect(workerRequests.filter(request => request.type === 'commandInit')).toHaveLength(count);
        expect(urls).toEqual(expect.arrayContaining(expected));
      });
      await settleFonts();
      expect(onError).toHaveBeenCalledTimes(explicitRoot ? count : 0);
      if (explicitRoot) expect(onError.mock.lastCall).toEqual([
        expect.objectContaining({ code: 'MissingFontPack' }), { recoverable: true },
      ]);
    };

    await checkOpen(1);
    urls.length = 0;
    editor.rerender('New document', { documentBuffer: documentBytes() });
    await checkOpen(2);
    if (explicitRoot) {
      urls.length = 0;
      let loaded!: Promise<void>;
      act(() => { loaded = editor.ref.current!.loadDocumentBuffer(documentBytes()); });
      await loaded;
      await checkOpen(3);
    }
  }, 20_000);
}

test('a missing file under a versioned preload root reports MissingFontPack', async () => {
  const baseUrl = 'https://missing-docx-preload.example/fonts/';
  const urls = watchFonts();
  const onError = mock((_error: Error, _info?: DocxErrorInfo) => {});
  const editor = mountEditor({ fontSource: { bundled: { packs: ['intl'], baseUrl } }, fontLoading: 'preload', onError });
  await editor.rendered();
  expect(onError).toHaveBeenCalledTimes(1);
  expect(onError.mock.lastCall).toEqual([expect.objectContaining({ code: 'MissingFontPack' }), { recoverable: true }]);
  expect(faceRequests(urls)).toEqual([expect.stringContaining(`${baseUrl}intl/${intlManifest.version}/`)]);
}, 20_000);

for (const fontSource of ['bundled', 'backstop', 'google'] as const) {
  test(`${fontSource} preload uses a regular app face for a bold run in the first frame`, async () => {
    const urls = watchFonts();
    const editor = mountEditor({ documentBuffer: documentBytes(true), fontLoading: 'preload',
      fontSource: fontSource === 'bundled' ? { bundled: { packs: [] } } : fontSource,
      fonts: [{ family: 'Calibri', data: appFace }],
    });
    await editor.rendered();
    expect(firstFace('calibri|1|0')).toEqual(appFace);
    await waitForFontRefresh();
    const refresh = workerRequests.find(request => request.type === 'edit' && request.command.kind === 'setFontEnvironment');
    if (refresh?.type !== 'edit' || refresh.command.kind !== 'setFontEnvironment') throw new Error('No worker font update');
    const { chains, faces } = refresh.command.payload as DocxFontEnvironment;
    expect(faces[chains['calibri|1|0']![0]!]).toMatchObject({ data: appFace });
    expect(urls).toEqual([]);
  }, 20_000);
}

test('a failed preload reports once and renders with Base Latin without retrying the app URL', async () => {
  const urls = watchFonts(undefined, appUrl);
  const onError = mock((_error: Error, _info?: DocxErrorInfo) => {});
  const editor = mountEditor({ fontSource: { bundled: { packs: [] } }, fontLoading: 'preload',
    fonts: [{ family: 'Calibri', src: appUrl }], onError });
  await editor.rendered();
  await waitForFontRefresh();
  expect(firstFace('calibri|0|0')).toEqual(baseLatin);
  expect(urls).toEqual([appUrl]);
  expect(onError).toHaveBeenCalledTimes(1);
  expect(onError).toHaveBeenCalledWith(expect.objectContaining({ message: expect.stringContaining('HTTP 503') }), { recoverable: true });
}, 20_000);

test('a preload failure after unmount does not call onError', async () => {
  watchFonts();
  let rejectPreparation!: (error: Error) => void;
  const preparation = spyOn(await import('./preparedFontSource'), 'prepareFontSource')
    .mockImplementation(() => new Promise((_resolve, reject) => { rejectPreparation = reject; }));
  restorers.push(() => preparation.mockRestore());
  const onError = mock((_error: Error) => {});
  const editor = mountEditor({ fontSource: { bundled: { packs: [] } }, fontLoading: 'preload', onError });
  await waitFor(() => expect(preparation).toHaveBeenCalledTimes(1));
  editor.unmount();
  rejectPreparation(new Error('Preload failed'));
  await settleFonts();
  expect(onError).not.toHaveBeenCalled();
}, 20_000);

test('a preload failure of an earlier open does not reach a later open of the same buffer', async () => {
  watchFonts();
  let rejectPreparation!: (error: Error) => void;
  const preparation = spyOn(await import('./preparedFontSource'), 'prepareFontSource')
    .mockImplementationOnce(() => new Promise((_resolve, reject) => { rejectPreparation = reject; }));
  restorers.push(() => preparation.mockRestore());
  const onError = mock((_error: Error) => {});
  const editor = mountEditor({ fontSource: { bundled: { packs: [] } }, fontLoading: 'preload', onError });
  await waitFor(() => expect(preparation).toHaveBeenCalledTimes(1));
  editor.rerender('Other document', { documentBuffer: new Uint8Array(source) } as EditorOptions);
  await settleFonts();
  editor.rerender('Same buffer again', { fontSource: 'backstop', fontLoading: 'on-demand' });
  await settleFonts();
  rejectPreparation(new Error('Preload failed'));
  await settleFonts();
  expect(onError).not.toHaveBeenCalled();
}, 20_000);

test('preload with a custom provider loads app faces before using the provider for document requirements', async () => {
  const urls = watchFonts();
  const requestsAtResolve: string[][] = [];
  const editor = mountEditor({ fontLoading: 'preload', fonts: [{ family: 'Calibri', src: appUrl }], fontSource: {
    resolve: () => { requestsAtResolve.push([...urls]); return undefined; },
    resolveFamily: () => undefined,
    resolveScriptFallback: () => undefined,
    resolveLastResort: () => async () => baseLatin.buffer,
  } });
  await editor.rendered();
  await waitForFontRefresh();
  expect(requestsAtResolve.length).toBeGreaterThan(0);
  expect(requestsAtResolve.every(requests => requests.length === 1 && requests[0] === appUrl)).toBe(true);
  expect(firstFace('calibri|0|0')).toEqual(appFace);
  expect(urls).toEqual([appUrl]);
}, 20_000);
