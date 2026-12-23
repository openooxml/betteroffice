import { expect, mock, spyOn, test } from 'bun:test';
import JSZip from 'jszip';
import { engines } from '#agents-engines';
import { attachXlsx, detectFormat, engineInfo, openDocument, openDocx, openXlsx, type DocxAgentDocument, type OfficeDocument, type OfficeFormat } from '../src';
import { createEngineLoader, type EngineModules } from '../src/engine-loader';
import { boundEngine } from '../src/handle-engine';
import { renderDocxPage } from '../src/render';
import { fixture } from './fixture';
import { implicitFontWorkbook, pptxFixture, xlsxFixture } from './format-fixtures';

const fixtures = { docx: fixture, xlsx: xlsxFixture, pptx: pptxFixture };

for (const format of Object.keys(fixtures) as OfficeFormat[]) {
  test(`detect and open ${format}`, async () => {
    const bytes = await fixtures[format]();
    expect(detectFormat(bytes)).toBe(format);
    const document = await openDocument(bytes, { format, name: 'Report' });
    try {
      expect(document.format).toBe(format);
      expect(document.name).toBe('Report');
      expect(await engineInfo(format)).toEqual({ format, engine: expect.stringMatching(/^(native|wasm)$/), version: expect.stringMatching(/\S/) });
    } finally { document.close(); }
  });
}

test('format detection rejects an empty buffer, truncated package, unrelated ZIP and non-ZIP bytes', async () => {
  const zip = new JSZip().file('hello.txt', 'hello');
  expect(detectFormat(new Uint8Array())).toBeNull();
  expect(detectFormat(new TextEncoder().encode('This is not a ZIP archive.'))).toBeNull();
  expect(detectFormat((await fixture()).subarray(0, -1))).toBeNull();
  expect(detectFormat(await zip.generateAsync({ type: 'uint8array' }))).toBeNull();
  expect(detectFormat(new Uint8Array([0x50, 0x4b, 3, 4]))).toBeNull();
  zip.file('word/document.xml', '<document/>');
  expect(detectFormat(await zip.generateAsync({ type: 'uint8array' }))).toBeNull();
});

test('format detection reads a ZIP64 central directory', async () => {
  const standard = await fixture();
  const oldEnd = standard.length - 22;
  const original = new DataView(standard.buffer, standard.byteOffset, standard.byteLength);
  const count = original.getUint16(oldEnd + 10, true);
  const start = original.getUint32(oldEnd + 16, true);
  const extraSize = 28;
  const end = oldEnd + count * extraSize;
  const zip64 = new Uint8Array(end + 76 + 22);
  const output = new DataView(zip64.buffer);
  zip64.set(standard.subarray(0, start));
  let from = start;
  let to = start;
  for (let index = 0; index < count; index++) {
    const nameEnd = from + 46 + original.getUint16(from + 28, true);
    const oldExtraSize = original.getUint16(from + 30, true);
    const next = nameEnd + oldExtraSize + original.getUint16(from + 32, true);
    zip64.set(standard.subarray(from, nameEnd), to);
    output.setUint16(to + 6, 45, true);
    output.setUint16(to + 30, oldExtraSize + extraSize, true);
    output.setUint32(to + 20, 0xffffffff, true);
    output.setUint32(to + 24, 0xffffffff, true);
    output.setUint32(to + 42, 0xffffffff, true);
    const extra = to + nameEnd - from;
    output.setUint16(extra, 1, true);
    output.setUint16(extra + 2, 24, true);
    output.setBigUint64(extra + 4, BigInt(original.getUint32(from + 24, true)), true);
    output.setBigUint64(extra + 12, BigInt(original.getUint32(from + 20, true)), true);
    output.setBigUint64(extra + 20, BigInt(original.getUint32(from + 42, true)), true);
    zip64.set(standard.subarray(nameEnd, next), extra + extraSize);
    to += next - from + extraSize;
    from = next;
  }
  zip64.set(standard.subarray(oldEnd), end + 76);
  const directory = new DataView(zip64.buffer, end);
  directory.setUint32(0, 0x06064b50, true);
  directory.setBigUint64(4, 44n, true);
  directory.setUint16(12, 45, true);
  directory.setUint16(14, 45, true);
  directory.setBigUint64(24, BigInt(count), true);
  directory.setBigUint64(32, BigInt(count), true);
  directory.setBigUint64(40, BigInt(end - start), true);
  directory.setBigUint64(48, BigInt(start), true);
  directory.setUint32(56, 0x07064b50, true);
  directory.setBigUint64(64, BigInt(end), true);
  directory.setUint32(72, 1, true);
  directory.setUint16(84, 0xffff, true);
  directory.setUint16(86, 0xffff, true);
  directory.setUint32(88, 0xffffffff, true);
  directory.setUint32(92, 0xffffffff, true);
  expect(detectFormat(zip64)).toBe('docx');
  directory.setBigUint64(64, 2n ** 63n, true);
  expect(detectFormat(zip64)).toBeNull();
});

test('format detection reads a classic ZIP whose final entry comment starts with a ZIP64 locator signature', async () => {
  const zip = new JSZip().file('[Content_Types].xml', '<Types/>');
  for (const diskCount of ['\x00', '\x01']) {
    zip.file('word/document.xml', '<document/>', { comment: `PK\x06\x07${'\x00'.repeat(12)}${diskCount}\x00\x00\x00` });
    expect(detectFormat(await zip.generateAsync({ type: 'uint8array' }))).toBe('docx');
  }
});

test('explicit format opens a DOCX with a nonstandard main part name', async () => {
  const zip = await JSZip.loadAsync(await fixture());
  for (const path of ['[Content_Types].xml', '_rels/.rels']) {
    zip.file(path, (await zip.file(path)!.async('string')).replace('word/document.xml', 'word/report.xml'));
  }
  for (const [from, to] of [['word/document.xml', 'word/report.xml'], ['word/_rels/document.xml.rels', 'word/_rels/report.xml.rels']]) {
    zip.file(to, await zip.file(from)!.async('uint8array'));
    zip.remove(from);
  }
  const bytes = await zip.generateAsync({ type: 'uint8array' });
  expect(detectFormat(bytes)).toBeNull();
  await expect(openDocument(bytes)).rejects.toMatchObject({ code: 'UNSUPPORTED_FORMAT' });
  const document = await openDocument(bytes, { format: 'docx' });
  try {
    expect(document.format).toBe('docx');
    expect(document.grep({ query: 'Executive summary' }).matches).toHaveLength(1);
  } finally { document.close(); }
});

test('strict engine choices use independent caches and refuse unavailable native', async () => {
  const xlsx = {} as EngineModules['xlsx'];
  const docx = {} as EngineModules['docx'];
  const pptx = {} as EngineModules['pptx'];
  const wasm = { docx: async () => docx, xlsx: mock(async () => xlsx), pptx: async () => pptx };
  const nativeXlsx = mock(async (): Promise<never> => { throw new Error('native unavailable'); });
  const warn = mock((_warning: Error) => {});
  const loader = createEngineLoader({ ...wasm, xlsx: nativeXlsx }, wasm, warn);
  expect(await loader.load('xlsx', 'wasm')).toBe(await loader.load('xlsx', 'wasm'));
  expect(nativeXlsx).not.toHaveBeenCalled();
  expect(loader.getIfLoaded('xlsx', 'auto')).toBeUndefined();
  expect(loader.get('xlsx')).toBe(await loader.load('xlsx', 'wasm'));
  await expect(loader.load('xlsx', 'native')).rejects.toMatchObject({ code: 'ENGINE_UNAVAILABLE' });
  await expect(loader.load('xlsx', 'native')).rejects.toMatchObject({ code: 'ENGINE_UNAVAILABLE' });
  expect(nativeXlsx).toHaveBeenCalledTimes(2);
  expect(wasm.xlsx).toHaveBeenCalledTimes(1);
  expect(warn).not.toHaveBeenCalled();
  const load = spyOn(engines, 'load').mockImplementation(loader.load);
  try {
    await expect(openDocument(await implicitFontWorkbook(), { engine: 'native' })).rejects.toMatchObject({ code: 'ENGINE_UNAVAILABLE' });
  } finally { load.mockRestore(); }
});

test('auto retries native after a failed explicit native import and takes precedence over loaded WASM', async () => {
  const xlsx = {} as EngineModules['xlsx'];
  const wasm = { docx: async () => ({} as EngineModules['docx']), xlsx: async () => xlsx, pptx: async () => ({} as EngineModules['pptx']) };
  const nativeXlsx = mock(wasm.xlsx).mockRejectedValueOnce(new Error('native unavailable'));
  const loader = createEngineLoader({ ...wasm, xlsx: nativeXlsx }, wasm, () => {});
  const fallback = await loader.load('xlsx', 'wasm');
  expect(loader.getIfLoaded('xlsx')).toBe(fallback);
  await expect(loader.load('xlsx', 'native')).rejects.toMatchObject({ code: 'ENGINE_UNAVAILABLE' });
  const automatic = await loader.load('xlsx');
  expect(automatic.native).toBe(true);
  expect(loader.get('xlsx')).toBe(automatic);
  expect(loader.get('xlsx', 'wasm')).toBe(fallback);
});

async function xlsxEngineAvailable(engine: 'native' | 'wasm') {
  try {
    await engineInfo('xlsx', engine);
    return true;
  } catch (error) {
    if (error instanceof Error && 'code' in error && error.code === 'ENGINE_UNAVAILABLE') return false;
    throw error;
  }
}

const [xlsxNativeAvailable, xlsxWasmAvailable] = await Promise.all([
  xlsxEngineAvailable('native'), xlsxEngineAvailable('wasm'),
]);

test.skipIf(!xlsxNativeAvailable)('explicit native lets an attached native workbook sort formula cells', async () => {
  const bytes = await implicitFontWorkbook();
  const owner = await openXlsx(bytes, { engine: 'native' });
  const engine = boundEngine(owner.handle, 'xlsx')!;
  const handle = engine.module.openWorkbook(bytes);
  const attached = attachXlsx(handle);
  const loadNative = async () => engine.module;
  const importers = { docx: async () => ({} as EngineModules['docx']), xlsx: loadNative, pptx: async () => ({} as EngineModules['pptx']) };
  const loader = createEngineLoader(importers, importers, () => {});
  await loader.load('xlsx', 'native');
  const lookup = spyOn(engines, 'getIfLoaded').mockImplementation(loader.getIfLoaded);
  try {
    const written = attached.writeRanges({ version: handle.version(), sheet: 'Sales', edits: [{ range: 'D2:D3', formulas: [['=B2*2'], ['=B3*2']] }] });
    expect(attached.sortRange({ version: written.version, sheet: 'Sales', range: 'B2:D3', keys: [{ column: 'B', order: 'desc' }] }).applied).toBe(true);
    expect(attached.readCells({ sheet: 'Sales', range: 'D2' }).cells[0].formula).toBe('B2*2');
  } finally {
    lookup.mockRestore();
    attached.close();
    handle.dispose();
    owner.close();
  }
});

test.skipIf(!xlsxNativeAvailable || !xlsxWasmAvailable)('the same workbook opened twice retains each explicit engine', async () => {
  const bytes = await implicitFontWorkbook();
  const wasm = await openXlsx(bytes, { engine: 'wasm' });
  try {
    const native = await openXlsx(bytes, { engine: 'native' });
    try {
      expect(boundEngine(wasm.handle, 'xlsx')).toBe(engines.get('xlsx', 'wasm'));
      expect(boundEngine(native.handle, 'xlsx')).toBe(engines.get('xlsx', 'native'));
      expect(boundEngine(wasm.handle, 'xlsx')?.native).toBe(false);
      expect(boundEngine(native.handle, 'xlsx')?.native).toBe(true);
    } finally { native.close(); }
  } finally { wasm.close(); }
});

const testEngine = (globalThis as Record<symbol, unknown>)[Symbol.for('betteroffice.testEngine')] === 'native' ? 'native' : 'wasm';

test(`explicit ${testEngine} DOCX stays on its engine through edits, rendering and reopen`, async () => {
  const bytes = await fixture();
  const load = spyOn(engines, 'load');
  let document: DocxAgentDocument | undefined;
  try {
    document = await openDocx(bytes, { engine: testEngine, renderer: renderDocxPage });
    const [{ match }] = document.grep({ query: '€4.2 million' }).matches;
    const proposal = await document.proposeAsync({ author: 'Reviewer', edits: [{ match, newText: '€5 million' }] });
    expect(await document.render(1, proposal.id)).toMatchObject({ page: 1 });
    expect(await document.verify(proposal.id)).toMatchObject({ reopened: true });
    expect(await document.exportMarkdown()).toMatchObject({ ok: true });
    expect(load.mock.calls).toEqual([['docx', testEngine]]);
  } finally {
    load.mockRestore();
    document?.close();
  }
}, 30000);

test(`explicit ${testEngine} XLSX and PPTX stay on their engines through export and reopen`, async () => {
  const [bookBytes, deckBytes] = await Promise.all([implicitFontWorkbook(), pptxFixture()]);
  const load = spyOn(engines, 'load');
  let book: OfficeDocument | undefined;
  let deck: OfficeDocument | undefined;
  try {
    book = await openDocument(bookBytes, { engine: testEngine });
    deck = await openDocument(deckBytes, { engine: testEngine });
    if (book.format !== 'xlsx' || deck.format !== 'pptx') throw new Error('Expected XLSX and PPTX');
    const [{ cell }] = book.readCells({ range: 'B2' }).cells;
    const write = book.proposeCells({ author: 'Reviewer', edits: [{ cell, input: '42' }] });
    const [{ match }] = deck.grep({ query: 'Risk', caseSensitive: true }).matches;
    const replace = deck.propose({ author: 'Reviewer', edits: [{ match, newText: 'Opportunity' }] });
    expect(await book.verify(write.id)).toMatchObject({ reopened: true });
    expect(await deck.verify(replace.id)).toMatchObject({ reopened: true });
    expect(await deck.render(1, replace.id)).toMatchObject({ page: 1 });
    expect(await book.previewRange({ sheet: 'Sales', range: 'B2' })).toMatchObject({ range: 'B2' });
    expect(load.mock.calls).toEqual([['xlsx', testEngine], ['pptx', testEngine]]);
  } finally {
    load.mockRestore();
    book?.close();
    deck?.close();
  }
}, 30000);

test('a WASM-bound DOCX can apply tracked edits and export markup or accepted Markdown', async () => {
  const document = await openDocx(await fixture(), { engine: 'wasm' });
  try {
    expect(boundEngine(document.session, 'docx')?.native).toBe(false);
    const [{ match }] = document.grep({ query: '€4.2 million' }).matches;
    const proposal = await document.proposeAsync({ author: 'Reviewer', edits: [{ match, newText: '€5 million' }] });
    await document.accept(proposal.id, { tracked: true, date: '2026-04-12' });
    const markup = await document.exportMarkdown({ revisionView: 'markup', maxBlocks: 100 });
    const accepted = await document.exportMarkdown({ revisionView: 'accepted' });
    if (!markup.ok || !accepted.ok) throw new Error('Expected Markdown');
    const unmarked = await document.exportMarkdown({ revisionView: 'accepted' }, { blockMarkers: false });
    expect(accepted.content.markdown).toContain('docx-export:');
    expect(unmarked).toMatchObject({ ok: true, content: { anchors: [], markdown: expect.stringContaining('million') } });
    expect(JSON.stringify(unmarked)).not.toContain('docx-export:');
    expect(markup.content.markdown).toMatch(/<del[^>]*>\*\*4\.2\*\*<\/del>/);
    expect(markup.content.markdown).toMatch(/<ins[^>]*>\*\*5\*\*<\/ins>/);
    const acceptedText = accepted.content.markdown.replaceAll('**', '');
    expect(acceptedText).toContain('€5 million');
    expect(acceptedText).not.toContain('4.2');
    expect(accepted.content.markdown).not.toMatch(/<\/?(?:del|ins)\b/);
    const zip = await JSZip.loadAsync(await document.export());
    expect(await zip.file('word/document.xml')!.async('string')).toContain('2026-04-12T00:00:00Z');
  } finally { document.close(); }
});

test('XLSX and PPTX Markdown use the open document', async () => {
  const workbook = await openDocument(await implicitFontWorkbook());
  const deck = await openDocument(await pptxFixture());
  try {
    if (workbook.format !== 'xlsx' || deck.format !== 'pptx') throw new Error('Expected XLSX and PPTX');
    const sheet = await workbook.exportMarkdown({ maxRows: 2, maxColumns: 3, maxCells: 6, maxBytes: 8192 });
    const slides = await deck.exportMarkdown({ includeNotes: true });
    expect(sheet).toMatchObject({ ok: true, content: { markdown: expect.stringContaining('Revenue') } });
    expect(slides).toMatchObject({ ok: true, content: { markdown: expect.stringContaining('Revenue') } });
  } finally { workbook.close(); deck.close(); }
});
