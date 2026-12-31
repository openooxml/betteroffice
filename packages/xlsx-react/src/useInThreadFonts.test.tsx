import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, spyOn, test } from 'bun:test';
import { configureFonts } from '@betteroffice/fonts';
import { resetFontOptionsForTests } from '@betteroffice/fonts/options';
import { StrictMode } from 'react';
import type { XlsxAsyncSessionProps } from './XlsxEditor.types';
import { createDefaultFontPainter, xlsxDefaultFontManager } from './defaultFonts';
import { fontDownloadsOff } from './fontEnvironment';
import { defaultFontPainterModule } from './useDefaultFonts';
import { inThreadExportFaces, useInThreadFonts } from './useInThreadFonts';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, renderHook, waitFor } = await import('@testing-library/react');
const restorers: (() => void)[] = [];

afterEach(() => {
  cleanup();
  resetFontOptionsForTests();
  for (const restore of restorers.splice(0).reverse()) restore();
});
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

const file = new Uint8Array([1]);
const target = { sheet: 0, range: 'A1' };

function painters() {
  const disposed: string[] = [];
  const create = mock((...[, , options]: Parameters<typeof createDefaultFontPainter>) =>
    ({ dispose: () => { disposed.push(options?.source?.kind ?? 'none'); } }) as unknown as ReturnType<typeof createDefaultFontPainter>);
  const prepare = spyOn(xlsxDefaultFontManager, 'prepare');
  const load = spyOn(defaultFontPainterModule, 'load').mockResolvedValue(
    { createDefaultFontPainter: create, xlsxDefaultFontManager } as unknown as Awaited<ReturnType<typeof defaultFontPainterModule.load>>);
  restorers.push(() => prepare.mockRestore(), () => load.mockRestore());
  return { create, prepare, disposed, load };
}

/** A font set that refuses faces of one byte as damaged; returns the families it took. */
function browserFonts(): string[] {
  const added: string[] = [];
  const fontFace = globalThis.FontFace;
  const fonts = Object.getOwnPropertyDescriptor(document, 'fonts');
  Object.defineProperty(globalThis, 'FontFace', { configurable: true, value: class {
    constructor(readonly family: string, readonly bytes: ArrayBuffer) {}
    async load() { if (this.bytes.byteLength === 1) throw new Error('damaged'); return this; }
  } });
  Object.defineProperty(document, 'fonts', { configurable: true, value: { add: (face: FontFace) => added.push(face.family), delete: () => true } });
  restorers.push(() => { Object.defineProperty(globalThis, 'FontFace', { configurable: true, value: fontFace }); },
    () => { if (fonts) Object.defineProperty(document, 'fonts', fonts); else Reflect.deleteProperty(document, 'fonts'); });
  return added;
}

const open = (props: Partial<XlsxAsyncSessionProps>, strict = false) => renderHook((props: XlsxAsyncSessionProps) => useInThreadFonts(props),
  { initialProps: { file, ...props } as XlsxAsyncSessionProps, ...(strict ? { wrapper: StrictMode } : {}) });

test('the deprecated font props alone keep their own way', () => {
  const { load } = painters();
  expect(open({}).result.current).toBeUndefined();
  expect(open({ defaultFonts: false }).result.current).toBeUndefined();
  expect(open({ remoteFonts: 'off' }).result.current).toBeUndefined();
  expect(load).not.toHaveBeenCalled();
});

for (const strict of [false, true]) {
  test(`fontSource "backstop" draws and exports without a font download${strict ? ' in StrictMode' : ''}`, async () => {
    const { create } = painters();
    const { result } = open({ fontSource: 'backstop' }, strict);
    expect(result.current?.current).toBeUndefined();
    expect(await inThreadExportFaces(result.current, [{ family: 'Garamond', bold: false, italic: false }], undefined, target)).toEqual([]);
    await waitFor(() => expect(result.current?.current?.source.kind).toBe('backstop'));
    expect(create.mock.calls.every(([, , options]) => options?.source?.kind === 'backstop')).toBe(true);
  });
}

test('page-wide options from configureFonts count as the props do', async () => {
  painters();
  configureFonts({ fontSource: 'backstop' });
  const { result } = open({});
  await waitFor(() => expect(result.current?.current?.source.kind).toBe('backstop'));
});

test('invalid options are reported once and draw without a font download', async () => {
  const { create } = painters();
  const onError = mock((..._report: unknown[]) => {});
  const { result } = open({ fonts: [{ family: 'Tahoma' }] as unknown as XlsxAsyncSessionProps['fonts'], onError });
  await waitFor(() => expect(result.current?.current?.source.kind).toBe('backstop'));
  expect(create).toHaveBeenCalledTimes(1);
  expect(onError).toHaveBeenCalledTimes(1);
  expect(onError.mock.calls[0]).toMatchObject([{ code: 'InvalidFontOptions' }, { recoverable: true }]);
});

test('an app face that cannot load is reported and the workbook keeps its other fonts', async () => {
  const { prepare } = painters();
  const added = browserFonts();
  const onError = mock((..._report: unknown[]) => {});
  const { result } = open({ onError, fonts: [{ family: 'Tahoma', data: new Uint8Array(1) }, { family: 'App Sans', data: new Uint8Array(2) }] });
  await waitFor(() => expect(result.current?.current).toBeDefined());
  expect(prepare).toHaveBeenCalledTimes(1);
  expect(onError.mock.calls).toMatchObject([[{ code: 'InvalidFontOptions', message: 'Could not decode font "Tahoma"' }, { recoverable: true }]]);
  const { prepared } = result.current!.current!;
  expect(added).toHaveLength(1);
  expect([prepared?.suppliesFamily('tahoma'), prepared?.appFamilyFor('App Sans', false, false)]).toEqual([true, added[0]]);
});

test('packs that fail to preload are reported, and the app fonts and their families stay', async () => {
  painters();
  const load = spyOn(xlsxDefaultFontManager, 'load').mockResolvedValue({
    BUNDLED_FONTS: [{ family: 'Carlito', weight: 400, style: 'normal', file: 'Carlito-Regular.ttf.zst', byteLength: 4 }],
    loadBundledFontBytes: async () => { throw new Error('HTTP 404'); }, isMissingFontAddon: () => false,
  } as unknown as Awaited<ReturnType<typeof xlsxDefaultFontManager.load>>);
  restorers.push(() => load.mockRestore());
  browserFonts();
  const onError = mock((..._report: unknown[]) => {});
  const { result } = open({ onError, fontLoading: 'preload',
    fonts: [{ family: 'App Sans', data: new Uint8Array(2) }, { family: 'Tahoma', data: new Uint8Array(1) }] });
  await waitFor(() => expect(result.current?.pending).toBe(false));
  const { prepared } = result.current!.current!;
  expect([prepared?.suppliesFamily('App Sans'), prepared?.suppliesFamily('Tahoma'), prepared?.appFamilyFor('App Sans', false, false) !== undefined])
    .toEqual([true, true, true]);
  expect(onError.mock.calls.map(([error]) => (error as Error).message)).toEqual([
    'Could not decode font "Tahoma"', 'Could not load bundled font "Carlito": HTTP 404']);
});

test('a font painter that cannot load is reported once, and the PNG asks for no font', async () => {
  painters().load.mockRejectedValue(new Error('chunk is gone'));
  const onError = mock((..._report: unknown[]) => {});
  const { result } = open({ fontLoading: 'preload', onError });
  await waitFor(() => expect(result.current?.pending).toBe(false));
  expect(onError.mock.calls).toMatchObject([[{ message: 'chunk is gone' }, { recoverable: true }]]);
  expect(await inThreadExportFaces(result.current, [{ family: 'Garamond', bold: false, italic: false }], undefined, target)).toEqual([]);
});

for (const [name, fails, props] of [
  ['a font painter that loads at the second try', { message: 'chunk is gone' }, { fontLoading: 'on-demand' }],
  ['a pack address with a query', { code: 'InvalidFontOptions' }, { fontLoading: 'preload', fontSource: { bundled: { baseUrl: 'https://packs-page.example/packs/?v=1' } } }],
] as [string, object, Partial<XlsxAsyncSessionProps>][]) {
  test(`${name} is reported once, and the app's own font stays`, async () => {
    const { load } = painters();
    if ('message' in fails) load.mockRejectedValueOnce(new Error('chunk is gone'));
    const added = browserFonts();
    const onError = mock((..._report: unknown[]) => {});
    const { result } = open({ ...props, onError, fonts: [{ family: 'App Sans', data: new Uint8Array(2) }, { family: 'Tahoma', data: new Uint8Array(1) }] });
    await waitFor(() => expect(result.current?.current).toBeDefined());
    const { prepared, source } = result.current!.current!;
    expect([source.kind, prepared?.appFamilyFor('App Sans', false, false)]).toEqual(['bundled', added[added.length - 1]]);
    const reports = onError.mock.calls.map(([error]) => error as Error);
    expect(reports.filter(({ message }) => message.includes('Tahoma'))).toHaveLength(1);
    expect(reports.filter(({ message }) => !message.includes('Tahoma'))).toMatchObject([fails]);
  });
}

test('another workbook reads the options again and gives the earlier fonts back', async () => {
  const { disposed } = painters();
  const { result, rerender, unmount } = open({ fontSource: 'backstop' });
  await waitFor(() => expect(result.current?.current).toBeDefined());
  rerender({ file, fontSource: 'bundled' } as XlsxAsyncSessionProps);
  expect(result.current?.current?.source.kind).toBe('backstop');
  await act(async () => { rerender({ file: new Uint8Array([2]), fontSource: 'bundled' } as XlsxAsyncSessionProps); });
  await waitFor(() => expect(result.current?.current?.source.kind).toBe('bundled'));
  expect(disposed).toEqual(['backstop']);
  unmount();
  expect(disposed).toEqual(['backstop', 'bundled']);
});

test('the editors without font options know when font downloads are off', () => {
  expect(fontDownloadsOff({})).toBe(false);
  expect(fontDownloadsOff({ fontSource: 'backstop' })).toBe(true);
  configureFonts({ fontSource: 'backstop' });
  expect(fontDownloadsOff({})).toBe(true);
  expect(fontDownloadsOff({ fontSource: 'bundled' })).toBe(false);
});
