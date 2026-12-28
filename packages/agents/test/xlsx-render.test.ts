import { expect, spyOn, test } from 'bun:test';
import { createCanvas, GlobalFonts, loadImage } from '@napi-rs/canvas';
import { createFontProvider, resolveLastResortFace } from '@betteroffice/fonts';
import { decodeFontFace, paintDisplayList } from '@betteroffice/xlsx';
import { openXlsx } from '../src/xlsx';
import { rangeExtent, renderXlsxRange } from '../src/xlsx-render';
import { xlsxFixture } from './format-fixtures';

test('XLSX previews paint a non-active sheet range at the requested size', async () => {
  const book = await openXlsx(await xlsxFixture());
  const render = spyOn(book.handle, 'renderPng');
  try {
    book.handle.setActiveSheet(0);
    book.formatRanges({ version: book.handle.version(), edits: [{ sheet: 'sheet:1', range: 'B2:C4', fill: '#ff0000' }] });
    const first = book.handle.cellRect(1, 1, 1);
    const last = book.handle.cellRect(1, 3, 2);
    const version = book.handle.version();
    const saved = await book.export();
    const previewing = book.previewRange({ sheet: 'sheet:1', range: 'B2:C4', scale: 1.5 });
    expect(book.handle.sheetInfo().activeSheet).toBe(0);
    const preview = await previewing;
    const image = await loadImage(Buffer.from(preview.png));
    expect([...preview.png.subarray(0, 8)]).toEqual([137, 80, 78, 71, 13, 10, 26, 10]);
    expect(preview).toMatchObject({
      version, sheet: 'sheet:1', range: 'B2:C4', warnings: [],
      width: Math.ceil((last.x + last.w - first.x) * 1.5),
      height: Math.ceil((last.y + last.h - first.y) * 1.5),
    });
    expect(image.width).toBe(preview.width);
    expect(image.height).toBe(preview.height);
    const canvas = createCanvas(image.width, image.height);
    const ctx = canvas.getContext('2d');
    ctx.drawImage(image, 0, 0);
    expect([...ctx.getImageData(5, 5, 1, 1).data]).toEqual([255, 0, 0, 255]);
    expect(book.overview().capabilities.render).toBe(true);
    expect(book.handle.sheetInfo().activeSheet).toBe(0);
    expect(book.handle.version()).toBe(version);
    expect(await book.export()).toEqual(saved);
  } finally { render.mockRestore(); book.close(); }
});

test('XLSX pattern fills use the supplied canvas without browser globals', () => {
  const canvas = createCanvas(16, 16);
  const ctx = canvas.getContext('2d');
  paintDisplayList(ctx as unknown as CanvasRenderingContext2D, {
    width: 16, height: 16,
    commands: [{ op: 'patternFill', x: 0, y: 0, w: 16, h: 16, pattern: 'darkDown', fg: '#ff0000', bg: '#ffffff', originX: 0, originY: 0 }],
  }, 1);
  const pixels = ctx.getImageData(0, 0, 16, 16).data;
  const green = new Set<number>();
  for (let at = 0; at < pixels.length; at += 4) {
    expect(pixels[at]).toBe(255);
    green.add(pixels[at + 1]);
  }
  expect(Math.min(...green)).toBeLessThan(128);
  expect(Math.max(...green)).toBeGreaterThan(128);
});

test('XLSX previews use the engine PNG where it can draw', async () => {
  const book = await openXlsx(await xlsxFixture());
  const canvas = createCanvas(12, 7);
  const png = new Uint8Array(await canvas.encode('png'));
  const render = spyOn(book.handle, 'renderPng').mockResolvedValue(png);
  try {
    const preview = await book.previewRange({ sheet: 'sheet:1', range: 'B2:C4' });
    expect(render).toHaveBeenCalledTimes(1);
    expect(preview.png).toBe(png);
    expect([preview.width, preview.height]).toEqual([12, 7]);
  } finally { render.mockRestore(); book.close(); }
});

test('XLSX canvas previews draw unbundled families with the Word last-resort face', async () => {
  const family = 'Humnst777 BT';
  expect(resolveLastResortFace(family, false, false, 'word').family).toBe('Liberation Sans');
  const provider = createFontProvider(undefined, { decoder: decodeFontFace });
  const word = Buffer.from(await provider.resolveLastResort(family, false, false, 'word')());
  expect(word.equals(Buffer.from(await provider.resolveLastResort(family, false, false)()))).toBe(false);
  const book = (name: string) => ({
    sheetInfo: () => ({ activeSheet: 0 }),
    setActiveSheet: () => {},
    displayList: () => ({ width: 60, height: 20, commands: [{ op: 'text', x: 2, y: 14, text: 'Quarterly', fontFamily: name, fontSize: 11, color: '#000000' }] }),
    renderPngFonts: () => [],
  });
  const viewport = { x: 0, y: 0, width: 60, height: 20 };
  const forced = (bytes: Buffer) => ({ ...provider, resolve: () => async () => new Uint8Array(bytes).buffer });
  const drawn = Buffer.from(await renderXlsxRange(book(family) as never, 0, 'A1', viewport, 1, provider));
  const asWord = Buffer.from(await renderXlsxRange(book('Word Reference') as never, 0, 'A1', viewport, 1, forced(word)));
  const asPowerPoint = Buffer.from(await renderXlsxRange(book('PowerPoint Reference') as never, 0, 'A1', viewport, 1, forced(Buffer.from(await provider.resolveLastResort(family, false, false)()))));
  expect(drawn.equals(asWord)).toBe(true);
  expect(drawn.equals(asPowerPoint)).toBe(false);
});

test('XLSX canvas previews draw Aptos Narrow with Carlito, then Liberation Sans for the signs it lacks', async () => {
  const complete = createFontProvider(undefined, { decoder: decodeFontFace });
  const viewport = { x: 0, y: 0, width: 60, height: 20 };
  const render = async (text: string, cmd: object, provider: object = complete) => Buffer.from(await renderXlsxRange({
    sheetInfo: () => ({ activeSheet: 0 }),
    setActiveSheet: () => {},
    displayList: () => ({ width: 60, height: 20, commands: [{ op: 'text', x: 2, y: 14, text, fontSize: 11, color: '#000000', ...cmd }] }),
    renderPngFonts: () => [],
  } as never, 0, 'A1', viewport, 1, provider as never));
  expect((await render('123456', { fontFamily: 'Calibri' })).equals(await render('123456', { fontFamily: 'Arial' }))).toBe(false);
  for (const [text, family] of [['123456', 'Calibri'], ['▲■├', 'Arial']] as const) {
    const cell = await render(text, { fontFamily: family });
    expect((await render(text, { fontFamily: 'Aptos Narrow' })).equals(cell)).toBe(true);
    const run = { fontFamily: 'Georgia', runs: [{ start: 0, end: text.length, fontFamily: 'Aptos Narrow' }] };
    expect((await render(text, run)).equals(cell)).toBe(true);
    const chart = await render(text, { chart: true, fontFamily: `${family}, Georgia` });
    expect((await render(text, { chart: true, fontFamily: "'Aptos Narrow', Georgia" })).equals(chart)).toBe(true);
  }
  const offline = () => { throw new Error('offline'); };
  const aptos = { fontFamily: 'Aptos Narrow' };
  const calibri = await render('123456', { fontFamily: 'Calibri' });
  const arial = await render('123456', { fontFamily: 'Arial' });
  expect((await render('123456', aptos, { ...complete, resolveGlyphFallback: offline })).equals(calibri)).toBe(true);
  expect((await render('123456', aptos, { ...complete, resolveLastResort: () => async () => offline() })).equals(arial)).toBe(true);
  await expect(render('123456', aptos, { ...complete, resolveGlyphFallback: offline, resolveLastResort: offline })).rejects.toThrow('offline');
});

test('XLSX canvas previews in one process keep each workbook\'s faces apart', async () => {
  const base = createFontProvider(undefined, { decoder: decodeFontFace });
  const hebrew = await base.resolveFamily('Noto Sans Hebrew', false, false)!();
  const sans = await base.resolve('Arial', false, false)!();
  const provider = (bytes: ArrayBuffer) => ({ ...base, resolve: () => async () => bytes });
  const book = (family: string) => ({
    sheetInfo: () => ({ activeSheet: 0 }),
    setActiveSheet: () => {},
    displayList: () => ({ width: 120, height: 24, commands: [{ op: 'text', x: 4, y: 18, text: 'Quarterly', fontFamily: family, fontSize: 12, color: '#000000' }] }),
    renderPngFonts: () => [],
  });
  const viewport = { x: 0, y: 0, width: 120, height: 24 };
  const alone = await renderXlsxRange(book('Unshared Face') as never, 0, 'A1', viewport, 1, provider(sans));
  const other = await renderXlsxRange(book('Shared Face') as never, 0, 'A1', viewport, 1, provider(hebrew));
  const shared = await renderXlsxRange(book('Shared Face') as never, 0, 'A1', viewport, 1, provider(sans));
  expect(Buffer.from(other).equals(Buffer.from(alone))).toBe(false);
  expect(Buffer.from(shared).equals(Buffer.from(alone))).toBe(true);
  const [overlappedOther, overlappedShared] = await Promise.all([
    renderXlsxRange(book('Shared Face') as never, 0, 'A1', viewport, 1, provider(hebrew)),
    renderXlsxRange(book('Shared Face') as never, 0, 'A1', viewport, 1, provider(sans)),
  ]);
  expect(Buffer.from(overlappedOther).equals(Buffer.from(other))).toBe(true);
  expect(Buffer.from(overlappedShared).equals(Buffer.from(alone))).toBe(true);
  GlobalFonts.register(Buffer.from(hebrew), 'Host Face');
  const delayed = (bytes: ArrayBuffer, slow: ArrayBuffer) => ({ ...base, resolve: (family: string) => family === 'Slow Face' ? async () => { await Bun.sleep(30); return slow; } : async () => bytes });
  const twoFaces = { ...book('Shared Face'), displayList: () => ({ width: 120, height: 48, commands: [
    { op: 'text', x: 4, y: 18, text: 'Quarterly', fontFamily: 'Shared Face', fontSize: 12, color: '#000000' },
    { op: 'text', x: 4, y: 42, text: 'Quarterly', fontFamily: 'Slow Face', fontSize: 12, color: '#000000' },
  ] }) };
  const tall = { x: 0, y: 0, width: 120, height: 48 };
  const twoAlone = await renderXlsxRange(twoFaces as never, 0, 'A1', tall, 1, delayed(sans, hebrew));
  const families = GlobalFonts.families.length;
  const [, twoOverlapped] = await Promise.all([
    renderXlsxRange(book('Shared Face') as never, 0, 'A1', viewport, 1, provider(sans)),
    renderXlsxRange(twoFaces as never, 0, 'A1', tall, 1, delayed(sans, hebrew)),
  ]);
  expect(Buffer.from(twoOverlapped).equals(Buffer.from(twoAlone))).toBe(true);
  expect(GlobalFonts.families.length).toBe(families);
  expect(GlobalFonts.has('Host Face')).toBe(true);
});

test('XLSX canvas previews paint a text run with the face of its own family', async () => {
  const base = createFontProvider(undefined, { decoder: decodeFontFace });
  const hebrew = await base.resolveFamily('Noto Sans Hebrew', false, false)!();
  const sans = await base.resolve('Arial', false, false)!();
  const asked: string[] = [];
  const provider = { ...base, resolve: (family: string, bold: boolean, italic: boolean) => {
    asked.push(`${family}/${bold}/${italic}`);
    return async () => family === 'Run Face' ? sans : hebrew;
  } };
  const book = (cmd: object) => ({
    sheetInfo: () => ({ activeSheet: 0 }),
    setActiveSheet: () => {},
    displayList: () => ({ width: 120, height: 24, commands: [{ op: 'text', x: 4, y: 18, text: 'Quarterly', fontSize: 12, color: '#000000', ...cmd }] }),
    renderPngFonts: () => [],
  });
  const viewport = { x: 0, y: 0, width: 120, height: 24 };
  const plain = await renderXlsxRange(book({ fontFamily: 'Run Face' }) as never, 0, 'A1', viewport, 1, provider);
  asked.length = 0;
  const run = await renderXlsxRange(book({ fontFamily: 'Cell Face', runs: [{ start: 0, end: 9, fontFamily: 'Run Face' }] }) as never, 0, 'A1', viewport, 1, provider);
  expect(asked).toEqual(['Cell Face/false/false', 'Run Face/false/false']);
  expect(Buffer.from(run).equals(Buffer.from(plain))).toBe(true);
});

test('XLSX canvas preview sizes match the engine\'s 32-bit range extent', () => {
  const first = { x: 0, y: Math.fround(1.1) };
  const last = { x: Math.fround(10.3), y: Math.fround(799.9), w: Math.fround(20.7), h: Math.fround(1.2) };
  const extent = rangeExtent(first, last, 1);
  const f = Math.fround;
  expect(extent.pixelHeight).toBe(Math.ceil(f(f(f(last.y + last.h) - f(first.y)) * f(1))));
  expect(extent.pixelWidth).toBe(Math.ceil(f(f(last.x + last.w) - first.x)));
  expect(rangeExtent({ x: 0, y: 0 }, { x: 0, y: 0, w: 100, h: 50 }, 1.5)).toEqual({ width: 100, height: 50, pixelWidth: 150, pixelHeight: 75 });
});

test('XLSX canvas previews of many workbooks with distinct families keep the face registry bounded', async () => {
  const provider = createFontProvider(undefined, { decoder: decodeFontFace });
  const viewport = { x: 0, y: 0, width: 40, height: 16 };
  const render = (name: string, bold: boolean) => renderXlsxRange({
    sheetInfo: () => ({ activeSheet: 0 }),
    setActiveSheet: () => {},
    displayList: () => ({ width: 40, height: 16, commands: [{ op: 'text', x: 2, y: 12, text: 'Q', fontFamily: name, bold, fontSize: 10, color: '#000000' }] }),
    renderPngFonts: () => [],
  } as never, 0, 'A1', viewport, 1, provider);
  for (let i = 0; i < 20; i++) await render(`Warmup Family ${i}`, i % 2 === 1);
  const families = GlobalFonts.families.length;
  const register = spyOn(GlobalFonts, 'register');
  try {
    for (let i = 0; i < 1000; i++) await render(`Workbook Family ${i}`, i % 2 === 1);
    expect(register).not.toHaveBeenCalled();
    expect(GlobalFonts.families.length).toBe(families);
  } finally { register.mockRestore(); }
}, 120_000);

test('XLSX canvas previews ask again until no conditional format is pending', async () => {
  const provider = createFontProvider(undefined, { decoder: decodeFontFace });
  const viewport = { x: 0, y: 0, width: 40, height: 16 };
  const fill = { op: 'fillRect' as const, x: 0, y: 0, w: 40, h: 16, color: '#ff0000' };
  const frames = [
    { width: 40, height: 16, commands: [], conditionalPending: 2 },
    { width: 40, height: 16, commands: [fill], conditionalPending: 1 },
    { width: 40, height: 16, commands: [fill] },
  ];
  let calls = 0;
  const book = (lists: typeof frames) => ({
    sheetInfo: () => ({ activeSheet: 0 }),
    setActiveSheet: () => {},
    displayList: () => lists[Math.min(calls++, lists.length - 1)],
    renderPngFonts: () => [],
  });
  const settled = await renderXlsxRange(book(frames) as never, 0, 'A1', viewport, 1, provider);
  expect(calls).toBe(3);
  calls = 0;
  const direct = await renderXlsxRange(book([frames[2]]) as never, 0, 'A1', viewport, 1, provider);
  expect(Buffer.from(settled).equals(Buffer.from(direct))).toBe(true);
});
