import { expect, mock, spyOn, test } from 'bun:test';
import JSZip from 'jszip';
import { engines } from '#agents-engines';
import { detectFormat, engineInfo, openDocument, openDocx, type DocxAgentDocument, type OfficeDocument, type OfficeFormat } from '../src';
import { createEngineLoader, type EngineModules } from '../src/engine-loader';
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
    await expect(openDocument(bytes, { format: format === 'docx' ? 'pptx' : 'docx' })).rejects.toMatchObject({ code: 'UNSUPPORTED_FORMAT' });
  });
}

test('format detection rejects an unrelated ZIP and garbage', async () => {
  const zip = new JSZip().file('hello.txt', 'hello');
  expect(detectFormat(await zip.generateAsync({ type: 'uint8array' }))).toBeNull();
  expect(detectFormat(new Uint8Array([0x50, 0x4b, 3, 4]))).toBeNull();
  zip.file('word/document.xml', '<document/>');
  expect(detectFormat(await zip.generateAsync({ type: 'uint8array' }))).toBeNull();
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
  expect(loader.getIfLoaded('xlsx')).toBeUndefined();
  await expect(loader.load('xlsx', 'native')).rejects.toMatchObject({ code: 'ENGINE_UNAVAILABLE' });
  expect(wasm.xlsx).toHaveBeenCalledTimes(1);
  expect(warn).not.toHaveBeenCalled();
  const load = spyOn(engines, 'load').mockImplementation(loader.load);
  try {
    await expect(openDocument(await implicitFontWorkbook(), { engine: 'native' })).rejects.toMatchObject({ code: 'ENGINE_UNAVAILABLE' });
  } finally { load.mockRestore(); }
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

test('DOCX Markdown can show or accept tracked changes', async () => {
  const document = await openDocument(await fixture());
  try {
    if (document.format !== 'docx') throw new Error('Expected DOCX');
    const [{ match }] = document.grep({ query: '€4.2 million' }).matches;
    const proposal = await document.proposeAsync({ author: 'Reviewer', edits: [{ match, newText: '€5 million' }] });
    await document.accept(proposal.id, { tracked: true, date: '2026-04-12' });
    const markup = await document.exportMarkdown({ revisionView: 'markup', maxBlocks: 100 });
    const accepted = await document.exportMarkdown({ revisionView: 'accepted' });
    if (!markup.ok || !accepted.ok) throw new Error('Expected Markdown');
    expect(markup.content.markdown).toContain('€4.2 million');
    expect(accepted.content.markdown).toContain('€5 million');
    expect(accepted.content.markdown).not.toContain('€4.2 million');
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
