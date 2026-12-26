import { afterEach, expect, mock, spyOn, test } from 'bun:test';
import * as fonts from '@betteroffice/fonts';
import type { TextCmd, XlsxPngFont, XlsxPngOptions, XlsxPngTarget } from '@betteroffice/xlsx';
import { getFontCdnConfiguration, setFontCdnConfiguration } from '@betteroffice/shared/office-session/fontCdn';
import { fontAssetResponse, fontRuntimeWithoutPacks, withBrowserFontGlobals } from '../../fonts/src/fontAssets.test-support';
import { spyOnFontFetch } from '../../fonts/src/fontFetch.test-support';
import { createFontRuntime } from '../../fonts/src/fontRuntime';
import { createXlsxCommandController } from './commands/createXlsxCommandStore';
import { createInThreadAsyncEditorApi } from './createInThreadAsyncEditorApi';
import { createDefaultFontPainter, exportFaces, xlsxDefaultFontManager } from './defaultFonts';
import { editorExportFaces } from './useDefaultFonts';
import type { XlsxEditorApi } from './XlsxEditor.types';

afterEach(() => { mock.restore(); });

function bundled(load: () => Promise<ArrayBuffer>, byteLength = 3) {
  const fonts = {
    createFontProvider: () => ({
      resolve: (family: string) => family === 'Calibri' ? load : undefined,
      resolveFamily: (family: string) => family === 'Inter' ? load : undefined,
    }),
    resolveMetricCompatFace: (family: string, bold: boolean) => family === 'Calibri' ? { weight: bold ? 700 : 400, style: 'normal', byteLength } : undefined,
    resolveBundledFamilyFace: (family: string, _bold: boolean, italic: boolean) => family === 'Inter' ? { weight: 400, style: italic ? 'italic' : 'normal', byteLength } : undefined,
  };
  return spyOn(xlsxDefaultFontManager, 'load').mockResolvedValue(fonts as never);
}

test('an export gets the faces the editor paints with, under the workbook family names', async () => {
  bundled(async () => new Uint8Array([1, 2, 3]).buffer);
  const faces = await exportFaces([
    { family: 'Calibri', bold: true, italic: false },
    { family: 'Inter', bold: false, italic: true },
    { family: 'Unbundled Sans', bold: false, italic: false },
  ], null);
  expect(faces).toEqual([
    { family: 'Calibri', bold: true, italic: false, bytes: new Uint8Array([1, 2, 3]) },
    { family: 'Inter', bold: false, italic: true, bytes: new Uint8Array([1, 2, 3]) },
  ]);
});

test('an export supplies only requested styles', async () => {
  bundled(async () => new ArrayBuffer(3));
  const calibri = { family: 'Calibri', bold: false, italic: false };
  expect(await exportFaces([calibri], null)).toEqual([{ ...calibri, bytes: new Uint8Array(3) }]);
});

function lastResortPainter() {
  const globals = ['document', 'FontFace'].map((key) => [key, Object.getOwnPropertyDescriptor(globalThis, key)] as const);
  const added: { family: string; weight?: string; style?: string }[] = [];
  Object.defineProperty(globalThis, 'FontFace', { configurable: true, value: class {
    constructor(readonly family: string, _bytes: ArrayBuffer, private readonly descriptors: FontFaceDescriptors) {}
    get weight() { return this.descriptors.weight; }
    get style() { return this.descriptors.style; }
    async load() { return this; }
  } });
  Object.defineProperty(globalThis, 'document', { configurable: true,
    value: { fonts: { add: (face: { family: string }) => added.push(face), [Symbol.iterator]: () => added[Symbol.iterator]() } } });
  const bytes = (byteLength: number) => async () => new ArrayBuffer(byteLength);
  const lastResort = (family: string, bold: boolean, italic: boolean) => fonts.resolveLastResortFace(family, bold, italic, 'word');
  const metric = (family: string) => family === 'Calibri' ? { weight: 400, style: 'normal', byteLength: 3 }
    : family === 'Cambria' ? { weight: 700, style: 'italic', byteLength: 4 } : undefined;
  spyOn(xlsxDefaultFontManager, 'load').mockResolvedValue({
    createFontProvider: () => ({
      resolve: (family: string) => {
        const face = metric(family);
        return face && bytes(face.byteLength);
      },
      resolveFamily: () => undefined,
      resolveLastResort: (family: string, bold: boolean, italic: boolean) => bytes(lastResort(family, bold, italic).byteLength),
    }),
    resolveMetricCompatFace: metric,
    resolveBundledFamilyFace: () => undefined,
    resolveLastResortFace: fonts.resolveLastResortFace,
  } as never);
  const painter = createDefaultFontPainter(null, () => {}, { remoteFonts: 'off' });
  return {
    added, lastResort,
    load: (requests: readonly XlsxPngFont[]) => painter.load({ width: 200, height: 100,
      commands: requests.map(({ family, bold, italic }): TextCmd =>
        ({ op: 'text', x: 0, y: 12, text: 'Example', color: '#000000', fontSize: 12, fontFamily: family, bold, italic })) }),
    restore() {
      painter.dispose();
      for (const [key, descriptor] of globals) {
        if (descriptor) Object.defineProperty(globalThis, key, descriptor);
        else Reflect.deleteProperty(globalThis, key);
      }
    },
  };
}

test('an export preserves the requested last resort style when a request has extra fields', async () => {
  const { lastResort, load, restore } = lastResortPainter();
  const calibri = { family: 'Calibri', bold: false, italic: false };
  const font = { family: 'Unbundled Sans', bold: true, italic: true };
  const request = { ...font, face: { bold: false, italic: false } };
  try {
    await load([font]);
    expect(await exportFaces([calibri, request], null)).toEqual([
      { ...calibri, bytes: new Uint8Array(3) },
      { ...font, bytes: new Uint8Array(lastResort(font.family, font.bold, font.italic).byteLength) },
    ]);
  } finally {
    restore();
  }
});

test('an export omits Verdana when bold italic has no exact last resort face', async () => {
  const { added, load, restore } = lastResortPainter();
  const verdana = [
    { family: 'Verdana', bold: true, italic: false },
    { family: 'Verdana', bold: false, italic: true },
    { family: 'Verdana', bold: true, italic: true },
  ];
  const calibri = { family: 'Calibri', bold: false, italic: false };
  try {
    await load(verdana.slice(0, 2));
    expect(added.map(({ weight, style }) => [weight, style])).toEqual([['700', 'normal'], ['400', 'italic']]);
    expect(await exportFaces([calibri, ...verdana], null)).toEqual([{ ...calibri, bytes: new Uint8Array(3) }]);
  } finally {
    restore();
  }
});

test('an export omits Oswald Black when italic and upright substitutes are inexact', async () => {
  const { added, load, restore } = lastResortPainter();
  const oswald = [true, false].map((italic) => ({ family: 'Oswald Black', bold: false, italic }));
  const calibri = { family: 'Calibri', bold: false, italic: false };
  try {
    await load([oswald[0]!]);
    await load([oswald[1]!]);
    expect(added.map(({ weight, style }) => [weight, style])).toEqual([['400', 'normal'], ['700', 'normal']]);
    expect(await exportFaces([calibri, ...oswald], null)).toEqual([{ ...calibri, bytes: new Uint8Array(3) }]);
    expect(await exportFaces([calibri, oswald[0]!, { ...oswald[1]!, bold: true }], null))
      .toEqual([{ ...calibri, bytes: new Uint8Array(3) }]);
  } finally {
    restore();
  }
});

test('an all-bundled export keeps the bundled faces and their flags', async () => {
  const { load, restore } = lastResortPainter();
  const requests = ['Calibri', 'Cambria'].map((family) => ({ family, bold: false, italic: false }));
  try {
    await load(requests);
    expect(await exportFaces(requests, null)).toEqual([
      { family: 'Calibri', bold: false, italic: false, bytes: new Uint8Array(3) },
      { family: 'Cambria', bold: true, italic: true, bytes: new Uint8Array(4) },
    ]);
  } finally {
    restore();
  }
});

test('an export with a bundled face also gets the last resort faces an editor with remote fonts off paints with', async () => {
  const { added, lastResort, load, restore } = lastResortPainter();
  try {
    const verdana = [false, true].map((bold) => ({ family: 'Verdana', bold, italic: false }));
    const calibri = { family: 'Calibri', bold: false, italic: false };
    await load(verdana);
    const exported = await exportFaces([calibri, ...verdana, { ...calibri, family: 'Tahoma' }], null);
    expect(exported.map(({ bytes, ...face }) => ({ ...face, byteLength: bytes.byteLength }))).toEqual([
      { ...calibri, byteLength: 3 },
      ...verdana.map((font) => ({ ...font, byteLength: lastResort(font.family, font.bold, font.italic).byteLength })),
    ]);
    // with no bundled face, the engine's own faces and their script and glyph fallbacks draw the sheet.
    expect(await editorExportFaces(verdana, null, undefined)).toBeUndefined();
    // a Verdana face the host registered since draws Verdana in place of the last resort face, so the export leaves it out.
    added.push({ family: 'Verdana', weight: '400', style: 'normal' });
    expect((await exportFaces([calibri, ...verdana], null)).map(({ family }) => family)).toEqual(['Calibri']);
  } finally {
    restore();
  }
});

test('a face the editor would paint with but cannot fetch rejects instead of exporting a substitute', async () => {
  bundled(async () => { throw new Error('offline'); });
  await expect(exportFaces([{ family: 'Calibri', bold: false, italic: false }], null))
    .rejects.toMatchObject({ name: 'PngExportError', code: 'font-unavailable', message: expect.stringContaining('Calibri') });
});

test('a face whose bytes do not match the manifest is left out, as the editor leaves it out', async () => {
  bundled(async () => new Uint8Array([1, 2]).buffer);
  expect(await exportFaces([{ family: 'Calibri', bold: false, italic: false }], null)).toEqual([]);
});

test('editors with default fonts off forward no faces and load no fonts', async () => {
  const load = bundled(async () => new Uint8Array([1, 2, 3]).buffer);
  expect(await editorExportFaces([{ family: 'Calibri', bold: false, italic: false }], null, false)).toBeUndefined();
  expect(await editorExportFaces([], null, undefined)).toBeUndefined();
  expect(load).not.toHaveBeenCalled();
});

test('editor export omits optional faces when the default CDN fails', async () => {
  const runtime = fontRuntimeWithoutPacks();
  spyOn(xlsxDefaultFontManager, 'load').mockResolvedValue({ ...fonts, ...runtime });
  const previous = getFontCdnConfiguration();
  const restore = withBrowserFontGlobals();
  const fetch = spyOnFontFetch((input) =>
    String(input).includes('cdn.jsdelivr.net') ? Promise.resolve(new Response(null, { status: 404 })) : fontAssetResponse(input));
  const requests = ['Calibri', 'Noto Sans Thai', 'MS Gothic'].map((family) => ({ family, bold: false, italic: false }));
  const [calibri, ...optional] = requests;
  try {
    setFontCdnConfiguration(undefined);
    await expect(exportFaces([calibri!], null)).rejects.toMatchObject({ code: 'font-unavailable' });
    await expect(exportFaces(optional, null)).resolves.toEqual([]);
    await expect(editorExportFaces(optional, null, undefined)).resolves.toBeUndefined();
    expect(fetch.mock.calls.filter(([url]) => String(url).includes('cdn.jsdelivr.net'))).toHaveLength(requests.length);
    fonts.configureFontCdn({ baseUrl: false });
    for (const family of ['Calibri', 'Noto Sans Arabic', 'Noto Sans Hebrew']) {
      await expect(exportFaces([{ family, bold: false, italic: false }], null)).rejects.toMatchObject({
        code: 'font-unavailable', message: expect.stringContaining(family),
      });
    }
    expect(fetch.mock.calls.filter(([url]) => String(url).includes('cdn.jsdelivr.net'))).toHaveLength(requests.length);
    fonts.configureFontCdn({ baseUrl: 'https://cdn.jsdelivr.net/npm/' });
    for (const request of optional) {
      await expect(exportFaces([request], null)).rejects.toMatchObject({
        code: 'font-unavailable', message: expect.stringContaining(request.family),
      });
    }
  } finally {
    restore();
    setFontCdnConfiguration(previous);
  }
});

test('editor PNG export omits absent optional faces with the CDN disabled', async () => {
  const runtime = createFontRuntime(async (pack) => {
    const urls = pack === 'latin' ? await fonts.fontAssetUrls(pack) : undefined;
    return {
      cdn: getFontCdnConfiguration(),
      urls: urls && Object.fromEntries(Object.entries(urls).map(([file, href]) => [file, () => new URL(href)])),
    };
  });
  spyOn(xlsxDefaultFontManager, 'load').mockResolvedValue({ ...fonts, ...runtime });
  const fetch = spyOnFontFetch(fontAssetResponse);
  const previous = getFontCdnConfiguration();
  const restore = withBrowserFontGlobals();
  const target = { sheet: 0, range: 'A1' };
  const optional = ['MS Gothic', 'Noto Sans Thai'].map((family) => ({ family, bold: false, italic: false }));
  const calibri = { family: 'Calibri', bold: false, italic: false };
  const png = new Uint8Array([1]);
  const renderPng = mock(async (_target: XlsxPngTarget, _options?: XlsxPngOptions) => png);
  const renderPngFonts = mock(() => optional);
  const sync = {
    commands: createXlsxCommandController().store,
    flushPendingInput: async () => {},
    handle: { renderPng, renderPngFonts },
  } as unknown as XlsxEditorApi;
  const api = createInThreadAsyncEditorApi(sync, false, () => {});
  try {
    fonts.configureFontCdn({ baseUrl: false });
    await expect(api.renderPng(target)).resolves.toBe(png);
    expect(renderPng.mock.lastCall).toEqual([target, { fonts: undefined, signal: undefined }]);
    await expect(exportFaces(optional, null)).resolves.toEqual([]);
    expect(fetch).not.toHaveBeenCalled();

    renderPngFonts.mockReturnValue([...optional, calibri]);
    await expect(api.renderPng(target)).resolves.toBe(png);
    expect(renderPng.mock.lastCall?.[1]?.fonts?.map(({ bytes, ...face }) => ({ ...face, byteLength: bytes.byteLength })))
      .toEqual([{ ...calibri, byteLength: fonts.resolveMetricCompatFace('Calibri', false, false)!.byteLength }]);
    expect(fetch.mock.calls.filter(([url]) => String(url).startsWith('https:'))).toHaveLength(0);
  } finally {
    restore();
    setFontCdnConfiguration(previous);
  }
});

test('an editor export with no resolved faces leaves core font selection enabled', async () => {
  bundled(async () => new ArrayBuffer(3));
  const png = new Uint8Array([1]);
  const renderPng = mock(async (_target: XlsxPngTarget, _options?: XlsxPngOptions) => png);
  const sync = {
    commands: createXlsxCommandController().store,
    flushPendingInput: async () => {},
    handle: { renderPng, renderPngFonts: () => [{ family: 'Unbundled Sans', bold: false, italic: false }] },
  } as unknown as XlsxEditorApi;
  const api = createInThreadAsyncEditorApi(sync, false, () => {});
  await expect(api.renderPng({ sheet: 0, range: 'A1' })).resolves.toBe(png);
  expect(renderPng.mock.lastCall?.[1]?.fonts).toBeUndefined();
});

test('an in-thread PNG export respects disabled default fonts', async () => {
  const load = bundled(async () => new Uint8Array([1, 2, 3]).buffer);
  const png = new Uint8Array([1]);
  const renderPng = mock(async (_target: XlsxPngTarget, _options?: XlsxPngOptions) => png);
  const sync = {
    commands: createXlsxCommandController().store,
    flushPendingInput: async () => {},
    handle: { renderPng, renderPngFonts: () => [{ family: 'Calibri', bold: false, italic: false }] },
  } as unknown as XlsxEditorApi;
  const api = createInThreadAsyncEditorApi(sync, false, () => {}, undefined, () => false);
  await expect(api.renderPng({ sheet: 0, range: 'A1' })).resolves.toBe(png);
  expect(renderPng.mock.lastCall?.[1]?.fonts).toBeUndefined();
  expect(load).not.toHaveBeenCalled();
});
