import { expect, test } from 'bun:test';
import { mkdtemp, readFile, readdir, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, posix, resolve } from 'node:path';
import JSZip from 'jszip';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import { blankDocument, openDocx, openPptx, openXlsx } from '../src';
import { cliEnv, unexpectedStderr } from './cli-env';

async function connect(root: string, extra: string[] = []) {
  const client = new Client({ name: 'create-test', version: '1' });
  const transport = new StdioClientTransport({ command: process.execPath, args: [resolve(import.meta.dir, '../src/cli.ts'), '--root', root, ...extra], stderr: 'pipe', env: cliEnv() });
  let stderr = '';
  transport.stderr?.on('data', chunk => { stderr += String(chunk); });
  await client.connect(transport);
  const call = async (name: string, args: Record<string, unknown> = {}) => {
    const output = await client.callTool({ name, arguments: args });
    expect(output.isError, JSON.stringify(output.structuredContent)).not.toBe(true);
    return output.structuredContent as Record<string, any>;
  };
  return { client, call, stderr: () => stderr };
}

test('blank packages open in every engine and round-trip', async () => {
  const docx = await openDocx(await blankDocument('docx'));
  try {
    expect(docx.overview().paragraphs).toBe(1);
    expect((await docx.verify()).reopened).toBe(true);
  } finally { docx.close(); }
  const xlsx = await openXlsx(await blankDocument('xlsx'));
  try {
    expect(xlsx.list().items.map(sheet => sheet.name)).toEqual(['Sheet1']);
    expect((await xlsx.verify()).reopened).toBe(true);
  } finally { xlsx.close(); }
  const pptx = await openPptx(await blankDocument('pptx'));
  try {
    const outline = pptx.outline();
    expect(outline.total).toBe(1);
    expect(outline.layouts.map(layout => layout.name)).toEqual(['Title Slide', 'Title and Content', 'Title Only', 'Blank']);
    expect((await pptx.verify()).reopened).toBe(true);
  } finally { pptx.close(); }
}, 30000);

test('blank packages declare every part and resolve every relationship', async () => {
  for (const format of ['docx', 'xlsx', 'pptx'] as const) {
    const zip = await JSZip.loadAsync(await blankDocument(format));
    const names = Object.keys(zip.files).filter(name => !zip.files[name]!.dir);
    const types = await zip.file('[Content_Types].xml')!.async('string');
    for (const name of names.filter(name => !name.endsWith('.rels') && name !== '[Content_Types].xml')) expect(types, `${format} ${name}`).toContain(`PartName="/${name}"`);
    for (const relsName of names.filter(name => name.endsWith('.rels'))) {
      const base = relsName.replace(/_rels\/[^/]*\.rels$/, '');
      const ids = new Set<string>();
      for (const [, id, target] of (await zip.file(relsName)!.async('string')).matchAll(/Id="([^"]+)"[^>]*Target="([^"]+)"/g)) {
        expect(ids.has(id!), `${relsName} ${id}`).toBe(false);
        ids.add(id!);
        expect(names, `${relsName} -> ${target}`).toContain(posix.normalize(posix.join(base, target!)));
      }
    }
  }
  const pptx = await JSZip.loadAsync(await blankDocument('pptx'));
  const xml = await pptx.file('ppt/slideMasters/slideMaster1.xml')!.async('string') + await pptx.file('ppt/presentation.xml')!.async('string');
  const ids = [...xml.matchAll(/<p:sld(?:Layout|Master)Id id="(\d+)"/g)].map(match => Number(match[1]));
  expect(new Set(ids).size).toBe(ids.length);
  expect(ids.every(id => id >= 2147483648)).toBe(true);
  await expect(blankDocument('vsdx' as never)).rejects.toMatchObject({ code: 'UNSUPPORTED_FORMAT' });
  await expect(blankDocument('toString' as never)).rejects.toMatchObject({ code: 'UNSUPPORTED_FORMAT' });
});

test('created documents count toward the open limit and close like opened ones', async () => {
  const root = await mkdtemp(join(tmpdir(), 'betteroffice-create-limit-'));
  const { client, call } = await connect(root);
  try {
    const created = [];
    for (let index = 0; index < 10; index++) created.push((await call('office_create', { format: 'docx' })).document);
    const refused = await client.callTool({ name: 'office_create', arguments: { format: 'xlsx' } });
    expect(refused.isError).toBe(true);
    expect(refused.structuredContent).toMatchObject({ code: 'DOCUMENT_LIMIT' });
    await call('office_close', { document: created[0] });
    expect((await call('office_files')).open.map((entry: { document: string }) => entry.document)).not.toContain(created[0]);
    expect((await call('office_create', { format: 'xlsx' })).format).toBe('xlsx');
    expect(await readdir(root)).toEqual([]);
  } finally {
    await client.close();
    await rm(root, { recursive: true, force: true });
  }
}, 60000);

test('office_create builds DOCX, XLSX and PPTX documents that export to new files', async () => {
  const root = await mkdtemp(join(tmpdir(), 'betteroffice-create-'));
  const { client, call, stderr } = await connect(root);
  try {
    const word = await call('office_create', { format: 'docx' });
    expect(word.format).toBe('docx');
    expect((await call('office_files')).open).toEqual([{ document: word.document, path: null }]);
    expect(await readdir(root)).toEqual([]);
    const outline = await call('office_outline', { document: word.document });
    const edited = await call('docx_edit', { document: word.document, version: outline.version, edits: [
      { op: 'insert_paragraphs', after: outline.items[0].ref, paragraphs: [{ text: 'Quarterly report', style: 'Title' }, { text: 'Revenue', style: 'Heading1' }, { text: 'Revenue grew.' }] },
    ] });
    const body = await call('office_outline', { document: word.document });
    const table = await call('docx_edit', { document: word.document, version: body.version, edits: [
      { op: 'insert_table', after: body.items.at(-1).ref, rows: [['Region', 'Revenue'], ['North', '1.2 M']], style: 'Table Grid' },
    ] });
    expect(edited.version).toBeDefined();
    expect(table.version).toBeDefined();
    expect((await call('office_verify', { document: word.document })).reopened).toBe(true);
    expect((await call('office_export', { document: word.document, path: 'report.docx' })).path).toBe('report.docx');
    const report = await openDocx(await readFile(join(root, 'report.docx')));
    try {
      expect(report.grep({ query: 'Quarterly report' }).matches).toHaveLength(1);
      expect(report.grep({ query: 'North' }).matches).toHaveLength(1);
    } finally { report.close(); }

    const book = await call('office_create', { format: 'xlsx' });
    const sheets = await call('xlsx_outline', { document: book.document });
    await call('xlsx_write_range', { document: book.document, version: sheets.version, sheet: 'Sheet1', edits: [{ range: 'A1:B2', values: [['Item', 'Price'], ['Widget', 12.5]] }] });
    await call('office_export', { document: book.document, path: 'prices.xlsx' });
    const prices = await openXlsx(await readFile(join(root, 'prices.xlsx')));
    try { expect(prices.readCells({ sheet: 'Sheet1', range: 'B2' }).cells[0].value).toEqual({ kind: 'number', value: 12.5 }); }
    finally { prices.close(); }

    const deck = await call('office_create', { format: 'pptx' });
    const slides = await call('pptx_outline', { document: deck.document });
    const content = slides.layouts.find((layout: { name: string }) => layout.name === 'Title and Content');
    await call('pptx_edit', { document: deck.document, version: slides.version, edits: [{ op: 'add_slide', layout: content.id }] });
    expect((await call('pptx_outline', { document: deck.document })).total).toBe(2);
    await call('office_export', { document: deck.document, path: 'deck.pptx' });
    const saved = await openPptx(await readFile(join(root, 'deck.pptx')));
    try { expect(saved.outline().total).toBe(2); }
    finally { saved.close(); }

    expect((await readdir(root)).sort()).toEqual(['deck.pptx', 'prices.xlsx', 'report.docx']);
    expect(unexpectedStderr(stderr())).toBe('');
  } finally {
    await client.close();
    await rm(root, { recursive: true, force: true });
  }
}, 60000);

test('office_create honours --formats', async () => {
  const root = await mkdtemp(join(tmpdir(), 'betteroffice-create-formats-'));
  const { client } = await connect(root, ['--formats', 'docx']);
  try {
    const refused = await client.callTool({ name: 'office_create', arguments: { format: 'xlsx' } });
    expect(refused.isError).toBe(true);
    expect(refused.structuredContent).toMatchObject({ code: 'UNSUPPORTED_FORMAT' });
    expect((await client.callTool({ name: 'office_create', arguments: { format: 'docx' } })).isError).not.toBe(true);
  } finally {
    await client.close();
    await rm(root, { recursive: true, force: true });
  }
}, 30000);
