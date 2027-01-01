import { expect, test } from 'bun:test';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { openDocx, openPptx, openXlsx, XlsxAgentWorkbook } from '../src';
import { createOfficeMcpServer } from '../src/mcp';
import { fixture } from './fixture';
import { implicitFontWorkbook, pptxFixture } from './format-fixtures';

test('direct handles and MCP share format checks, date handling and worksheet targeting', async () => {
  const [docx, xlsx, pptx] = await Promise.all([fixture(), implicitFontWorkbook(), pptxFixture()]);
  const root = await mkdtemp(join(import.meta.dir, '.programmatic-'));
  const client = new Client({ name: 'programmatic-test', version: '1' });
  const server = await createOfficeMcpServer({ root });
  const doc = await openDocx(docx);
  const book = await openXlsx(xlsx);
  const deck = await openPptx(pptx);
  try {
    await Promise.all([
      writeFile(join(root, 'report.docx'), docx),
      writeFile(join(root, 'book.xlsx'), xlsx),
      writeFile(join(root, 'deck.pptx'), pptx),
    ]);
    const [a, b] = InMemoryTransport.createLinkedPair();
    await server.connect(b);
    await client.connect(a);
    const call = async (name: string, args: Record<string, unknown>) =>
      (await client.callTool({ name, arguments: args })).structuredContent as Record<string, any>;
    const report = (await call('office_open', { path: 'report.docx' })).document;
    const workbook = (await call('office_open', { path: 'book.xlsx' })).document;
    const presentation = (await call('office_open', { path: 'deck.pptx' })).document;

    const field = await call('office_read', { document: report, ref: 'invalid', field: 'value' });
    const readOptions = { field: 'value', start: 0 };
    expect(() => doc.read('invalid', readOptions)).toThrow(field.message);
    const cells = await call('office_cells', { document: presentation, sheet: 'sheet:0', range: 'A1' });
    expect(() => XlsxAgentWorkbook.prototype.readCells.call(deck, { sheet: 'sheet:0', range: 'A1' })).toThrow(cells.message);
    const render = await call('office_render', { document: presentation, page: 1 });
    await expect(deck.render()).rejects.toMatchObject({ code: render.code, message: render.message });

    const author = 'Reviewer';
    const query = '€4.2 million';
    const newText = '€5 million';
    const hits = await call('office_grep', { document: report, query });
    const proposal = await call('office_propose', { document: report, author, edits: [{ match: hits.matches[0].match, newText }] });
    const direct = await doc.proposeAsync({ author, edits: [{ match: doc.grep({ query }).matches[0].match, newText }] });
    const date = '2026-04-12';
    const accepted = await call('office_accept', { document: report, proposal: proposal.id, tracked: true, date });
    expect(accepted).toEqual({ ...await doc.accept(direct.id, { tracked: true, date }), id: proposal.id });

    const sheet = 'Sales';
    const edits = [{ range: 'B2', values: [[42]] }];
    const version = (await call('xlsx_outline', { document: workbook })).version;
    const written = await call('xlsx_write_range', { document: workbook, version, sheet, edits });
    const receipt = book.writeRanges({ version: book.outline().version, sheet, edits });
    expect(receipt.items[0].cells[0].value).toEqual(written.items[0].cells[0].value);
    expect(book.readCells({ range: 'B2' }).cells[0].value).toEqual({ kind: 'number', value: 42 });
    expect(book.writeRanges({ version: receipt.version, edits: [{ range: 'B2', values: [[43]] }] }).items[0].cells[0].value).toEqual({ kind: 'number', value: 43 });
  } finally {
    doc.close();
    book.close();
    deck.close();
    await client.close();
    await server.close();
    await rm(root, { recursive: true, force: true });
  }
});
