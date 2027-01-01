import { beforeAll, expect, mock, spyOn, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import * as fonts from '@betteroffice/fonts';
import JSZip from 'jszip';
import { createInProcessPair } from '@betteroffice/shared/office-session/testing/inProcessTransport';
import { isHostMessage } from '@betteroffice/shared/office-session/protocol';
import { xlsxSessionPaint, xlsxSessionPaintOf } from '@betteroffice/shared/office-session/xlsxSessionPaint';
import type { XlsxExportResult } from '../exports';
import { engineKind } from '../wasm/engine';
import type { XlsxPngOptions, XlsxPngTarget } from '../wasm/pngTarget';
import * as wasm from '../wasm/loader';
import { createWorkbookSession } from './client';
import { createWorkbookSessionHost } from './host';
import { translateWorkbookSheetIds } from './commandHandlers';

let bytes: Uint8Array;
const viewport = { x: 0, y: 0, width: 120, height: 48 };
const metrics = { dpi: 144, maxDigitWidth: 9, defaultRowHeightPt: 18, defaultColumnWidth: 10,
  fontSizePt: 12, fontFamily: 'Arial', fontAscent: 12, fontDescent: 4 };

beforeAll(async () => {
  await wasm.initWasm(new Uint8Array(await readFile(new URL('../wasm/generated/xlsx_wasm_bg.wasm', import.meta.url))));
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  zip.file('xl/workbook.xml', '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Other" sheetId="2" r:id="rId2"/></sheets></workbook>');
  zip.file('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>');
  for (const sheet of [1, 2]) zip.file(`xl/worksheets/sheet${sheet}.xml`, `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>${sheet}</v></c><c r="B1"><f>A1*2</f><v>${sheet * 2}</v></c></row></sheetData></worksheet>`);
  bytes = await zip.generateAsync({ type: 'uint8array' });
});

function content<T>(result: XlsxExportResult<T>): T {
  if (!result.ok) throw new Error(result.failure.message);
  return result.content;
}

async function opened() {
  const pair = createInProcessPair();
  const transferred: ArrayBuffer[] = [];
  createWorkbookSessionHost({ ...pair.host, post(message, transfer) {
    const buffers = isHostMessage(message) && message.kind === 'reply' && message.ok
      ? (transfer ?? []).filter((item): item is ArrayBuffer => item instanceof ArrayBuffer) : [];
    pair.host.post(message, transfer);
    transferred.push(...buffers);
  } });
  const session = await createWorkbookSession(bytes, {}, pair.client);
  return { session, transferred };
}

test('session paint keeps retained frames and per-paint pixels, yields to edits and isolates export families', async () => {
  const family = 'Synthetic Workbook Typeface';
  const workbook = wasm.openWorkbook(bytes);
  let source: Uint8Array;
  try {
    workbook.editCell(0, 0, 0, 'AliasProbe');
    workbook.patchRangeStyle(0, 'A1', { fontFamily: family });
    source = workbook.save();
  } finally { workbook.dispose(); }
  const pair = createInProcessPair();
  const faces = new Set<FontFace>();
  const aliases: string[] = [];
  const paintFonts = {
    add(face: FontFace) {
      faces.add(face);
      aliases.push(face.family);
      return this as unknown as FontFaceSet;
    },
    delete(face: FontFace) { return faces.delete(face); },
  };
  createWorkbookSessionHost(pair.host, { paintFonts });
  const options = { png: true, [xlsxSessionPaint]: true };
  const session = await createWorkbookSession(source, options, pair.client);
  const originalFace = globalThis.FontFace;
  const originalCanvas = globalThis.OffscreenCanvas;
  const drawn = new Map<number, string>();
  let startFont!: () => void;
  let releaseFont!: () => void;
  const fontStarted = new Promise<void>((resolve) => { startFont = resolve; });
  const fontReleased = new Promise<void>((resolve) => { releaseFont = resolve; });
  let first = true;
  class TestFace {
    constructor(readonly family: string) {}
    async load() {
      if (first) {
        first = false;
        startFont();
        await fontReleased;
      }
      return this;
    }
  }
  class TestCanvas {
    private texts: string[] = [];
    constructor(readonly width: number, readonly height: number) {}
    getContext() {
      const noop = () => {};
      const { texts, width } = this;
      let font = '';
      return {
        get font() { return font; },
        set font(value) { font = value; },
        canvas: this,
        save: noop, restore: noop, beginPath: noop, setTransform: noop, rect: noop, clip: noop,
        clearRect: noop, fillRect: noop, setLineDash: noop, moveTo: noop, lineTo: noop, stroke: noop,
        measureText: (text: string) => ({ width: text.length * 5 }),
        getImageData: () => ({ data: new Uint8ClampedArray(this.width * this.height * 4) }),
        fillText(text: string) {
          if (text === 'AliasProbe') drawn.set(width, this.font);
          texts.push(text, this.font);
        },
      };
    }
    convertToBlob() { return Promise.resolve(new Blob(this.texts, { type: 'image/png' })); }
  }
  globalThis.FontFace = TestFace as unknown as typeof FontFace;
  globalThis.OffscreenCanvas = TestCanvas as unknown as typeof OffscreenCanvas;
  try {
    const print = () => session.call.printDisplayList(0, 'A1:B1', metrics, true);
    const pngFonts = () => session.call.renderPngFonts({ sheet: 0, range: 'A1:B1' });
    const png = () => session.call.renderPng({ sheet: 0, range: 'A1:B1' }, { fonts: [] });
    const frame = await session.call.frame(viewport);
    for (let i = 0; i < 13; i++) await session.call.frame(viewport);
    const beforePng = await png();
    expect(beforePng.byteLength).toBeGreaterThan(0);
    const paint = xlsxSessionPaintOf(session)!;
    const readers = [1, 2].map((id) => {
      const data = new Uint8Array([id]).buffer;
      const painting = paint.paint(frame.displayList, { width: 120 + id, height: 48, scale: 1, attributes: {}, faces: [id],
        addedFaces: [[id, { family: ' Synthetic   Workbook Typeface ', bytes: data, descriptors: {} }]],
        scriptFamilies: [], textStyles: [], images: [],
      }, [data]);
      void painting.catch(() => {});
      expect(data.byteLength).toBe(0);
      return painting;
    });
    await fontStarted;
    const edit = session.submit({ ...session.commandIdentity, basis: session.confirmedBasis, seq: 1,
      kind: 'editCell', payload: { args: [1, 0, 0, '17'] } });
    const wait = setTimeout(releaseFont, 1_000);
    const outputs = () => Promise.all([session.call.exportStructured(), session.call.exportMarkdown(), print(), pngFonts()]);
    let before: Awaited<ReturnType<typeof outputs>> | undefined;
    try {
      expect(await Promise.race([edit, fontReleased])).toMatchObject({ status: 'applied' });
      before = await outputs();
    } finally {
      clearTimeout(wait);
      releaseFont();
    }
    const [firstPixels, secondPixels] = await Promise.all(readers);
    expect(firstPixels).toMatchObject({ width: 121, height: 48, fontBytes: 1 });
    expect(secondPixels).toMatchObject({ width: 122, height: 48, fontBytes: 1 });
    expect(aliases).toHaveLength(2);
    for (const [index, alias] of aliases.entries()) {
      expect(alias).toMatch(/^bo-xlsx-worker-font-[a-f0-9]+-v\d+$/);
      expect(drawn.get(121 + index)).toContain(`"${alias}"`);
    }
    expect(new Set(aliases).size).toBe(2);
    expect(faces.size).toBe(1);
    expect(await png()).toEqual(beforePng);
    expect(JSON.stringify((await session.call.frame(viewport)).displayList)).not.toContain('bo-xlsx-worker-font-');
    const after = await outputs();
    expect(after).toEqual(before);
    expect(JSON.stringify(after)).not.toContain('bo-xlsx-worker-font-');
    const saved = await JSZip.loadAsync(await session.save());
    expect(await saved.file('xl/styles.xml')!.async('string')).toContain(family);
    for (const part of saved.file(/\.(xml|rels)$/)) expect(await part.async('string')).not.toContain('bo-xlsx-worker-font-');
  } finally {
    releaseFont();
    globalThis.FontFace = originalFace;
    globalThis.OffscreenCanvas = originalCanvas;
    await session.dispose();
  }
});

test('a default workbook session has no worker paint method', async () => {
  const pair = createInProcessPair();
  const paintFonts = mock(() => undefined);
  createWorkbookSessionHost(pair.host, { get paintFonts() { return paintFonts(); } });
  const session = await createWorkbookSession(bytes, {}, pair.client);
  try {
    expect(xlsxSessionPaintOf(session)).toBeUndefined();
    const reply = new Promise((resolve) => {
      pair.client.listen((message) => {
        if (isHostMessage(message) && message.kind === 'reply' && message.id === 99) resolve(message);
      });
    });
    pair.client.post({ protocol: 1, kind: 'call', id: 99, method: 'paintSessionFrame', args: [] });
    expect(await reply).toMatchObject({ ok: false, error: { message: 'Unknown session method: paintSessionFrame' } });
    expect(paintFonts).not.toHaveBeenCalled();
  } finally { await session.dispose(); }
});

test('structured and Markdown exports match stored results, anchors and limits after edits', async () => {
  const { session } = await opened();
  const main = wasm.openWorkbook(bytes);
  try {
    const edit = session.submit({ ...session.commandIdentity, basis: session.confirmedBasis, seq: 1,
      kind: 'editCell', payload: { args: [1, 0, 0, '17'] } });
    main.editCell(1, 0, 0, '17');
    const options = { scope: [{ sheet: 1, range: 'A1:B2' }] };
    const exported = await session.call.exportStructured(options);
    expect(await edit).toMatchObject({ status: 'applied' });
    expect(exported.version).toBe(session.confirmedBasis.version);
    expect(content(exported)).toEqual(content(main.exportStructured(options)));
    expect(content(exported)).toMatchObject({ anchorScope: 'session',
      calculation: { policy: 'asStored', freshness: 'unverified' } });
    for (const limits of [
      {}, { maxRows: 1 }, { maxColumns: 1 }, { maxCells: 1 }, { maxBytes: 128 }, { blockMarkers: false },
    ]) {
      const markdown = await session.call.exportMarkdown(options, limits);
      expect(markdown.version).toBe(exported.version);
      expect(markdown).toEqual({ ...main.exportMarkdown(options, limits), version: exported.version });
      if (markdown.ok) expect(Array.from(markdown.content.markdown.match(/<!-- xlsx-export:\d+ -->/g) ?? []))
        .toEqual(markdown.content.anchors.map((anchor) => anchor.marker));
    }
    for (const limits of [{ maxCells: 1 }, { maxBytes: 1 }, { scope: [{ sheet: 8 }] }]) {
      const actual = await session.call.exportStructured(limits);
      const expected = main.exportStructured(limits);
      expect(actual).toEqual({ ...expected, version: exported.version });
    }
    expect(session.state.activeSheet).toBe(0);
  } finally { main.dispose(); await session.dispose(); }
});

test('export anchors keep command catalog identities after removing a sheet', async () => {
  const { session } = await opened();
  const main = wasm.openWorkbook(bytes);
  try {
    await session.submit({ ...session.commandIdentity, basis: session.confirmedBasis, seq: 1,
      kind: 'applyOps', payload: { args: [[{ type: 'removeSheet', index: 0 }]] } });
    main.applyOps([{ type: 'removeSheet', index: 0 }]);
    const ids = session.editState.sheets!.map((sheet) => sheet.id);
    const positional = main.sheetInfo().sheetIds;
    for (const method of ['exportStructured', 'exportMarkdown'] as const) {
      const actual = await session.call[method]({ scope: [{ sheet: 0 }] });
      const expected = translateWorkbookSheetIds(main[method]({ scope: [{ sheet: 0 }] }), positional, ids);
      expect(actual).toEqual({ ...expected, version: session.confirmedBasis.version });
    }
    const result = content(await session.call.exportStructured());
    expect(result.sheets[0].anchor).toMatchObject({ sheet: { sheetId: ids[0] } });
    const anchor = result.sheets[0].cells[0].anchor;
    if (anchor.kind !== 'cell') throw new Error('Missing cell anchor');
    expect(await session.call.readCells({ ranges: [{ sheetId: anchor.sheet.sheetId,
      range: { kind: 'a1', a1: anchor.a1 } }] })).toMatchObject({ ok: true });
  } finally { main.dispose(); await session.dispose(); }
});

test('only structured JSON counts command sheet identities toward maxBytes', async () => {
  const { session } = await opened();
  const main = wasm.openWorkbook(bytes);
  try {
    const operations = [{ type: 'addSheet', index: 2, name: 'Added' }];
    expect(await session.submit({ ...session.commandIdentity, basis: session.confirmedBasis, seq: 1,
      kind: 'applyOps', payload: { args: [operations] } })).toMatchObject({ status: 'applied' });
    main.applyOps(operations);
    const edits = Array.from({ length: 128 }, (_, row) => ({ row, col: 0, input: `row-${row + 1}` }));
    expect(await session.submit({ ...session.commandIdentity, basis: session.confirmedBasis, seq: 2,
      kind: 'editCells', payload: { args: [2, edits] } })).toMatchObject({ status: 'applied' });
    main.editCells(2, edits);
    const scope = [{ sheet: 2, range: 'A1:A128' }];
    const raw = content(main.exportStructured({ scope }));
    const ids = session.editState.sheets!.map((sheet) => sheet.id);
    expect(ids[2]).toMatch(/^command-sheet:/);
    const translated = translateWorkbookSheetIds(raw, main.sheetInfo().sheetIds, ids);
    const encoder = new TextEncoder();
    const maxBytes = encoder.encode(JSON.stringify(raw)).byteLength + 512;
    expect(content(main.exportStructured({ scope, maxBytes }))).toEqual(raw);
    expect(encoder.encode(JSON.stringify(translated)).byteLength).toBeGreaterThan(maxBytes);
    expect(await session.call.exportStructured({ scope, maxBytes })).toMatchObject({
      ok: false, version: session.confirmedBasis.version,
      failure: { code: 'limit-exceeded', target: null },
    });
    const result = await session.call.exportStructured({ scope, maxBytes: encoder.encode(JSON.stringify(translated)).byteLength });
    expect(content(result)).toEqual(translated);
    const expected = translateWorkbookSheetIds(main.exportMarkdown({ scope }), main.sheetInfo().sheetIds, ids);
    expect(await session.call.exportMarkdown({ scope, maxBytes })).toEqual({
      ...expected, version: session.confirmedBasis.version,
    });
    expect(session.failure).toBeUndefined();
  } finally { main.dispose(); await session.dispose(); }
});

for (const method of ['exportStructured', 'exportMarkdown'] as const) {
  for (const maxBytes of [NaN, Infinity]) {
    test(`${method} uses its default byte limit with maxBytes ${maxBytes}`, async () => {
      const { session } = await opened();
      const main = wasm.openWorkbook(bytes);
      try {
        const operations = [{ type: 'addSheet', index: 2, name: 'Added' }];
        expect(await session.submit({ ...session.commandIdentity, basis: session.confirmedBasis, seq: 1,
          kind: 'applyOps', payload: { args: [operations] } })).toMatchObject({ status: 'applied' });
        main.applyOps(operations);
        const edits = Array.from({ length: 128 }, (_, row) => ({ row, col: 0, input: `row-${row + 1}` }));
        main.editCells(2, edits);
        const scope = [{ sheet: 2, range: 'A1:A128' }];
        const encoder = new TextEncoder();
        const defaultMaxBytes = 8 * 1024 * 1024;
        const size = encoder.encode(JSON.stringify(content(main.exportStructured({ scope })))).byteLength;
        const padding = 'x'.repeat(Math.floor((defaultMaxBytes - size - 512) / (2 * edits.length)));
        const padded = edits.map((edit) => ({ ...edit, input: edit.input + padding }));
        expect(await session.submit({ ...session.commandIdentity, basis: session.confirmedBasis, seq: 2,
          kind: 'editCells', payload: { args: [2, padded] } })).toMatchObject({ status: 'applied' });
        main.editCells(2, padded);
        const raw = content(main.exportStructured({ scope, maxBytes: 2 * defaultMaxBytes }));
        expect(raw.truncated).toBe(false);
        expect(raw.sheets[0].cells).toHaveLength(edits.length);
        expect(content(main.exportStructured({ scope, maxBytes }))).toEqual(raw);
        const ids = session.editState.sheets!.map((sheet) => sheet.id);
        expect(ids[2]).toMatch(/^command-sheet:/);
        const translated = translateWorkbookSheetIds(raw, main.sheetInfo().sheetIds, ids);
        expect(encoder.encode(JSON.stringify(translated)).byteLength).toBeGreaterThan(defaultMaxBytes);
        expect(main[method]({ scope, maxBytes }).ok).toBe(true);
        const result = await session.call[method]({ scope, maxBytes });
        if (method === 'exportMarkdown') {
          expect(result).toMatchObject({ ok: true, content: { truncated: false } });
        } else {
          expect(result).toMatchObject({
            ok: false, version: session.confirmedBasis.version,
            failure: { code: 'limit-exceeded', target: null },
          });
        }
        expect(session.failure).toBeUndefined();
      } finally { main.dispose(); await session.dispose(); }
    }, 30_000);
  }
}

test('PNG and print exports use the requested sheet after edits without navigating', async () => {
  const { session, transferred } = await opened();
  const main = wasm.openWorkbook(bytes);
  try {
    const before = session.state;
    const editing = session.submit({ ...session.commandIdentity, basis: session.confirmedBasis, seq: 1,
      kind: 'editCell', payload: { args: [1, 0, 0, '23'] } });
    main.editCell(1, 0, 0, '23');
    const printing = session.call.printDisplayList(1, 'A1:B2', metrics, false);
    expect(await printing).toEqual(main.printDisplayList(1, 'A1:B2', metrics, false));
    await editing;
    expect(session.pngExport).toBe(wasm.isPngExportAvailable());
    const renders = [
      { call: () => session.call.renderPng({ sheet: 1, viewport }), expected: () => main.renderPng({ sheet: 1, viewport }) },
      { call: () => session.call.renderPng({ sheet: 'Other', range: 'A1:B2' }, { scale: 1.5 }),
        expected: () => main.renderPng({ sheet: 1, range: 'A1:B2' }, { scale: 1.5 }) },
    ];
    for (const render of renders) {
      if (session.pngExport) {
        const png = await render.call();
        expect(png).toEqual(await render.expected());
        expect([...png.slice(0, 8)]).toEqual([137, 80, 78, 71, 13, 10, 26, 10]);
      } else await expect(render.call()).rejects.toMatchObject({
        name: 'PngExportError', code: 'canvas-unavailable', message: expect.stringContaining('@betteroffice/xlsx-native'),
      });
    }
    expect(transferred.length).toBeGreaterThanOrEqual(session.pngExport ? 3 : 1);
    expect(transferred.every((buffer) => buffer.byteLength === 0)).toBe(true);
    expect(session.state.activeSheet).toBe(before.activeSheet);
    expect((await session.call.frame(viewport)).sheet).toBe(before.activeSheet);
    expect(session.failure).toBeUndefined();
  } finally { main.dispose(); await session.dispose(); }
});

test.skipIf(engineKind === 'native')('workbook range PNG rejects an unavailable default face and paints with a supplied face', async () => {
  const handle = wasm.openWorkbook(bytes);
  const unavailable = spyOn(fonts, 'loadBundledFontBytes').mockRejectedValue(new Error('offline'));
  const painted: Array<{ text: string; bytes?: Uint8Array }> = [];
  class Face {
    constructor(public family: string, public source: ArrayBuffer) {}
    load() { return Promise.resolve(this); }
  }
  const held = new Set<Face>();
  const matchingFaces = (font: string) => [...held].filter(({ family }) => font.includes(`"${family}"`));
  class Canvas {
    getContext() {
      return new Proxy({} as Record<string, unknown>, {
        get(target, property) {
          if (property === 'measureText') return (text: string) => ({ width: text.length });
          if (property === 'fillText') return (text: string) => {
            const [face] = matchingFaces(String(target.font));
            painted.push({ text, bytes: face && new Uint8Array(face.source) });
          };
          return target[property as string] ?? (() => {});
        },
      });
    }
    convertToBlob() { return Promise.resolve(new Blob(['png'], { type: 'image/png' })); }
  }
  const scope = globalThis as Record<string, unknown>;
  const saved = { document: scope.document, OffscreenCanvas: scope.OffscreenCanvas, FontFace: scope.FontFace, fonts: scope.fonts };
  Object.assign(scope, { document: undefined, OffscreenCanvas: Canvas, FontFace: Face,
    fonts: { add: held.add.bind(held), delete: held.delete.bind(held), load: async (font: string) => matchingFaces(font) } });
  try {
    handle.editCell(0, 0, 0, 'Total');
    handle.patchRangeStyle(0, 'A1', { fontFamily: 'Calibri' });
    const target = { sheet: 0, range: 'A1' };
    await expect(handle.renderPng(target)).rejects.toMatchObject({
      name: 'PngExportError', code: 'font-unavailable', message: expect.stringContaining('for Calibri could not load: offline'),
    });
    expect(painted).toEqual([]);
    unavailable.mockClear();
    const face = { family: 'Calibri', bytes: new Uint8Array([1, 2, 3]) };
    await expect(handle.renderPng(target, { fonts: [face] })).resolves.toEqual(new TextEncoder().encode('png'));
    expect(painted).toContainEqual({ text: 'Total', bytes: face.bytes });
    expect(unavailable).not.toHaveBeenCalled();
  } finally {
    Object.assign(scope, saved);
    unavailable.mockRestore();
    handle.dispose();
  }
});

test('a session passes on which pictures a PNG leaves out', async () => {
  const diagnostic = { code: 'picture-unavailable' as const, pictures: [{ id: 'xl/media/image1.png', reason: 'decode-failed' as const }] };
  const open = wasm.openWorkbook;
  const available = spyOn(wasm, 'isPngExportAvailable').mockReturnValue(true);
  const opening = spyOn(wasm, 'openWorkbook').mockImplementation((...args) => Object.assign(open(...args), {
    async renderPng(target: XlsxPngTarget, options?: XlsxPngOptions) {
      if (target.sheet === 1) options?.onDiagnostic?.(diagnostic);
      return new Uint8Array([1, 2, 3]);
    },
  }));
  try {
    const { session, transferred } = await opened();
    try {
      const told: unknown[] = [];
      const onDiagnostic = (given: unknown) => { told.push(given); };
      for (const sheet of [0, 1]) {
        expect(await session.call.renderPng({ sheet, range: 'A1' }, { onDiagnostic })).toEqual(new Uint8Array([1, 2, 3]));
        expect(told).toEqual(sheet ? [diagnostic] : []);
      }
      expect(await session.call.renderPng({ sheet: 1, range: 'A1' })).toEqual(new Uint8Array([1, 2, 3]));
      expect(transferred.every((buffer) => buffer.byteLength === 0)).toBe(true);
    } finally { await session.dispose(); }
  } finally { opening.mockRestore(); available.mockRestore(); }
});

test('PNG unavailability is typed and leaves the session usable', async () => {
  const availability = spyOn(wasm, 'isPngExportAvailable').mockReturnValue(false);
  try {
    const { session } = await opened();
    try {
      expect(session.pngExport).toBe(false);
      for (const call of [() => session.call.renderPng({ sheet: 0, viewport }), () => session.call.renderPng({ sheet: 0, range: 'A1' })]) {
        await expect(call()).rejects.toMatchObject({
          name: 'PngExportError', code: 'canvas-unavailable', message: expect.stringContaining('@betteroffice/xlsx-native'),
        });
      }
      expect(session.failure).toBeUndefined();
      expect(content(await session.call.exportStructured()).sheets).toHaveLength(2);
    } finally { await session.dispose(); }
  } finally { availability.mockRestore(); }
});
