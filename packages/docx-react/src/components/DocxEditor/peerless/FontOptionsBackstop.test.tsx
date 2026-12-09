import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, beforeEach, expect, mock, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { createRef, useLayoutEffect } from 'react';
import { rezipPartsToArrayBuffer, toBytes } from '@betteroffice/docx/docx/rezip/parts';
import { residentWorkerFactory, type InProcessResidentWorker } from '@betteroffice/docx/yrs/__fixtures__/residentWorker';
import { preloadEditWasm } from '@betteroffice/docx/yrs/wasm/index';
import { preloadOpcWasm } from '@betteroffice/docx/wasm/opc';
import { FontOptionsError, resetFontOptionsForTests } from '@betteroffice/fonts/options';
import { spyOnFontFetch } from '../../../../../fonts/src/fontFetch.test-support';
import { DocxEditor, type DocxEditorProps, type DocxEditorRef, type DocxErrorInfo } from '../../DocxEditor';
import { usePeerlessEditSession, type PeerlessEditSessionBinding } from '../hooks/usePeerlessEditSession';
import { resetEngineChoiceForTests, setMissingWorkerCapabilitiesForTests } from '../internals/engineChoice';
import * as paged from './PeerlessPagedEditor';
import type { DocxEngineWorkerRequest } from '@betteroffice/docx/yrs';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, render, waitFor } = await import('@testing-library/react');
const restorers: (() => void)[] = [];
const workers: InProcessResidentWorker[] = [];
const requests: DocxEngineWorkerRequest[] = [];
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
  new URL('./FontOptionsPeerlessDocxEditor.tsx', import.meta.url).href,
  new URL('../../../../../../shared/baseLatinFaces.generated.ts', import.meta.url).href,
]);
const embeddedFace = readFileSync(new URL('../../../../../../crates/ooxml-text/tests/fonts/NotoSansKR-Subset.otf', import.meta.url));
const appFace = new Uint8Array(readFileSync(new URL('../../../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
const regularBackstop = readFileSync(new URL('../../../../../../crates/base-latin/fonts/BetterOfficeBaseLatin-Regular.ttf', import.meta.url));
let start: Awaited<ReturnType<typeof residentWorkerFactory>>;
let source: Uint8Array;

function documentBytes(): Uint8Array {
  const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const parts = 'http://schemas.openxmlformats.org/package/2006/relationships';
  return new Uint8Array(rezipPartsToArrayBuffer(new Map<string, Uint8Array>([
    ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="otf" ContentType="font/otf"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${parts}"><Relationship Id="doc" Type="${office}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${word}"><w:body><w:p><w:r><w:rPr><w:rFonts w:ascii="Test Sans" w:hAnsi="Test Sans" w:eastAsia="Test Sans"/></w:rPr><w:t>Café 한</w:t></w:r></w:p><w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/></w:rPr><w:t>Plain text</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="${parts}"><Relationship Id="fonts" Type="${office}/fontTable" Target="fontTable.xml"/></Relationships>`)],
    ['word/fontTable.xml', toBytes(`<w:fonts xmlns:w="${word}" xmlns:r="${office}"><w:font w:name="Test Sans"><w:embedRegular r:id="face" w:subsetted="1"/></w:font></w:fonts>`)],
    ['word/_rels/fontTable.xml.rels', toBytes(`<Relationships xmlns="${parts}"><Relationship Id="face" Type="${office}/font" Target="fonts/face.otf"/></Relationships>`)],
    ['word/fonts/face.otf', embeddedFace],
  ])));
}

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(editWasm)));
  await preloadOpcWasm(new Uint8Array(readFileSync(opcWasm)));
  start = await residentWorkerFactory({ transferBuffers: true });
  source = documentBytes();
}, 30_000);

beforeEach(() => {
  requests.length = 0;
  setMissingWorkerCapabilitiesForTests([]);
  const descriptor = Object.getOwnPropertyDescriptor(globalThis, 'Worker');
  Object.defineProperty(globalThis, 'Worker', { configurable: true, value: class {
    constructor() {
      const worker = start();
      workers.push(worker);
      const post = worker.postMessage.bind(worker);
      worker.postMessage = (message, transfer) => {
        if ('id' in message) requests.push(structuredClone(message));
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

function watchFetch() {
  const urlOf = (input: RequestInfo | URL) => typeof input === 'string' ? input : 'url' in input ? input.url : input.href;
  const reject = mock(async (url: string) => { throw new Error(`Unexpected fetch: ${url}`); });
  const fetch = spyOnFontFetch(async input => {
    const url = urlOf(input);
    if (!applicationCode.has(url)) return reject(url);
    return new Response(new Uint8Array(readFileSync(new URL(url))));
  });
  restorers.push(() => fetch.mockRestore());
  return () => {
    expect(fetch.mock.calls.map(([input]) => urlOf(input)).filter(url => !applicationCode.has(url))).toEqual([]);
    expect(reject).not.toHaveBeenCalled();
    expect(requests.some(request => request.type === 'decodeFontFace')).toBe(false);
  };
}

function mountEditor(props: Pick<DocxEditorProps, 'fontSource' | 'fonts' | 'onError'>) {
  const ref = createRef<DocxEditorRef>();
  let binding: PeerlessEditSessionBinding | undefined;
  const canvas = document.createElement('canvas');
  const canvasForPage = () => canvas;
  const drawImage = mock(() => {});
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
  const editor = (name?: string, onError = props.onError) => <DocxEditor {...props} onError={onError} ref={ref}
    documentBuffer={source} documentName={name} preloadFontScripts={['cjk-kr']} showToolbar={false} />;
  const view = render(editor());
  return {
    ref,
    rerender(name: string, onError?: DocxEditorProps['onError']) { view.rerender(editor(name, onError)); },
    async rendered() {
      await waitFor(() => {
        expect(binding?.viewStore.getSnapshot().geometry?.pages).toHaveLength(1);
        expect(drawImage).toHaveBeenCalled();
      });
    },
  };
}

async function settleFonts() {
  await act(async () => { await new Promise<void>(resolve => setTimeout(resolve, 50)); });
}

function assertBackstopRegistered() {
  const init = requests.find(request => request.type === 'commandInit')?.request;
  expect(init).toBeDefined();
  expect(init?.progressiveFonts).toBeUndefined();
  const registered = init?.fonts.find((face): face is Uint8Array =>
    face instanceof Uint8Array && Buffer.from(face).equals(regularBackstop));
  expect(registered?.byteLength ?? 0).toBeGreaterThan(0);
  const slots = init?.fontRegistrationSlots;
  const chain = typeof slots === 'object' ? slots.fontChains?.['calibri|0|0'] : undefined;
  expect(chain).toHaveLength(1);
  const face = init!.fonts[chain![0]!]!;
  const bytes = face instanceof Uint8Array ? face : init!.fonts[face.substituteOf];
  expect(bytes instanceof Uint8Array && Buffer.from(bytes).equals(regularBackstop)).toBe(true);
}

async function printPages(ref: ReturnType<typeof mountEditor>['ref']) {
  const popup = { document: document.implementation.createHTMLDocument(), opener: null, closed: false,
    focus() {}, print: mock(() => {}), close() {} };
  const open = spyOn(window, 'open').mockReturnValue(popup as unknown as Window);
  const png = spyOn(HTMLCanvasElement.prototype, 'toDataURL').mockReturnValue('data:image/png;base64,cGFnZQ==');
  restorers.push(() => open.mockRestore(), () => png.mockRestore());
  await act(async () => { expect(await ref.current!.commands.execute('print', null)).toMatchObject({ ok: true }); });
  expect(png).toHaveBeenCalledWith('image/png');
  expect(popup.document.querySelectorAll('img')).toHaveLength(1);
  expect(popup.print).toHaveBeenCalledTimes(1);
}

test("backstop makes no request to any font, stylesheet or decoder URL; its faces ship inside the editor's own code", async () => {
  const noFetch = watchFetch();
  const onError = mock((_error: Error) => {});
  const fontStyles = () => [...document.querySelectorAll('link[rel="stylesheet"], style')]
    .filter(element => element.tagName === 'LINK' || element.textContent?.includes('@font-face'));
  const initialStyles = fontStyles();
  const editor = mountEditor({ fontSource: 'backstop', onError });
  await editor.rendered();
  assertBackstopRegistered();
  await printPages(editor.ref);
  noFetch();
  expect(fontStyles().filter(element => !initialStyles.includes(element))).toEqual([]);
  expect(onError).not.toHaveBeenCalled();
}, 20_000);

test('backstop sends a data app face to the worker without fetching', async () => {
  const noFetch = watchFetch();
  const editor = mountEditor({ fontSource: 'backstop', fonts: [{ family: 'App Sans', data: appFace }] });
  await editor.rendered();
  await waitFor(() => {
    const setFonts = requests.find(request => request.type === 'edit' && request.command.kind === 'setFontEnvironment');
    if (setFonts?.type !== 'edit' || setFonts.command.kind !== 'setFontEnvironment') throw new Error('No worker font update');
    expect(setFonts.command.payload).toMatchObject({ faces: expect.arrayContaining([
      expect.objectContaining({ family: 'App Sans', data: appFace }),
    ]) });
  });
  noFetch();
}, 20_000);

test('a ref load after backstop rejects an app face URL uses the backstop without fetching', async () => {
  const noFetch = watchFetch();
  const onError = mock((_error: Error) => {});
  const editor = mountEditor({ fontSource: 'backstop', fonts: [{ family: 'App Sans', src: '/fonts/app.ttf' }], onError });
  await waitFor(() => expect(onError).toHaveBeenCalledTimes(1));
  await act(async () => {});
  expect(onError.mock.calls[0]?.[0]).toBeInstanceOf(FontOptionsError);
  expect(onError.mock.calls[0]?.[0]).toMatchObject({ code: 'InvalidFontOptions' });
  expect(requests.some(request => request.type === 'openSource')).toBe(false);
  let loaded!: Promise<void>;
  act(() => { loaded = editor.ref.current!.loadDocumentBuffer(source); });
  await loaded;
  await editor.rendered();
  await settleFonts();
  assertBackstopRegistered();
  noFetch();
  expect(onError).toHaveBeenCalledTimes(1);
}, 20_000);

test('google reports UnsupportedSource once across rerenders and uses the backstop for rendering and printing', async () => {
  const noFetch = watchFetch();
  const onError = mock((_error: Error, _info?: DocxErrorInfo) => {});
  const nextOnError = mock((_error: Error) => {});
  const editor = mountEditor({ fontSource: 'google', onError });
  await editor.rendered();
  editor.rerender('First rename', nextOnError);
  editor.rerender('Second rename', nextOnError);
  await printPages(editor.ref);
  expect(onError).toHaveBeenCalledTimes(1);
  expect(onError.mock.calls[0]?.[0]).toBeInstanceOf(FontOptionsError);
  expect(onError.mock.calls[0]?.[0]).toMatchObject({ code: 'UnsupportedSource' });
  expect(onError.mock.calls[0]?.[1]).toEqual({ recoverable: true });
  expect(nextOnError).not.toHaveBeenCalled();
  expect(requests.filter(request => request.type === 'openSource')).toHaveLength(1);
  assertBackstopRegistered();
  noFetch();
}, 20_000);
