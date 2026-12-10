import { expect, setSystemTime, test } from 'bun:test';
import { mkdtemp, readFile, readdir, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, posix, resolve } from 'node:path';
import JSZip from 'jszip';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import { openDocx, openPptx, openXlsx } from '../src';
import { blankDocument } from '../src/blank';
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
    expect(await docx.verify()).toMatchObject({ reopened: true, structure: { ok: true, lost: [] } });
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

function tags(xml: string, name: string) {
  return [...xml.matchAll(new RegExp(`<${name}\\s+([^>]+)>`, 'g'))].map(([, tag]) =>
    Object.fromEntries([...tag!.matchAll(/([^\s=]+)\s*=\s*(["'])(.*?)\2/g)].map(([, name, , value]) => [name!, value!])),
  );
}

test('blank packages declare every part and resolve every relationship', async () => {
  const mediaType = 'application/vnd.openxmlformats-officedocument';
  for (const [format, mainPart, mainType] of [
    ['docx', 'word/document.xml', 'wordprocessingml.document.main+xml'],
    ['xlsx', 'xl/workbook.xml', 'spreadsheetml.sheet.main+xml'],
    ['pptx', 'ppt/presentation.xml', 'presentationml.presentation.main+xml'],
  ] as const) {
    const zip = await JSZip.loadAsync(await blankDocument(format));
    const names = Object.keys(zip.files).filter(name => !zip.files[name]!.dir);
    const overrides = new Map(tags(await zip.file('[Content_Types].xml')!.async('string'), 'Override').map(tag => [tag.PartName, tag.ContentType]));
    for (const name of names.filter(name => !name.endsWith('.rels') && name !== '[Content_Types].xml')) expect(overrides.has(`/${name}`), `${format} ${name}`).toBe(true);
    expect(overrides.get(`/${mainPart}`)).toBe(`${mediaType}.${mainType}`);
    const mainRels = posix.join(posix.dirname(mainPart), '_rels', `${posix.basename(mainPart)}.rels`);
    expect(names).toContain(mainRels);
    for (const relsName of names.filter(name => name.endsWith('.rels'))) {
      const base = relsName.replace(/_rels\/[^/]*\.rels$/, '');
      const ids = new Set<string>();
      const relationships = tags(await zip.file(relsName)!.async('string'), 'Relationship');
      for (const { Id, Target } of relationships) {
        expect(Id).toBeTruthy();
        expect(Target).toBeTruthy();
        expect(ids.has(Id!), `${relsName} ${Id}`).toBe(false);
        ids.add(Id!);
        expect(names, `${relsName} -> ${Target}`).toContain(posix.normalize(posix.join(base, Target!)));
      }
      if (relsName === mainRels) {
        const xml = await zip.file(mainPart)!.async('string');
        for (const [, , id] of xml.matchAll(/\br:id\s*=\s*(["'])(.*?)\1/g)) expect(ids.has(id!), `${mainPart} ${id}`).toBe(true);
        if (format === 'pptx') expect(relationships).toContainEqual(expect.objectContaining({
          Type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps',
          Target: 'presProps.xml',
        }));
      }
    }
    if (format === 'pptx') {
      expect(names).toContain('ppt/presProps.xml');
      expect(await zip.file('ppt/presProps.xml')!.async('string')).toMatch(/<p:presentationPr\b/);
      expect(overrides.get('/ppt/presProps.xml')).toBe(`${mediaType}.presentationml.presProps+xml`);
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

test('blank packages are byte-stable across creation times', async () => {
  const formats = ['docx', 'xlsx', 'pptx'] as const;
  try {
    setSystemTime(new Date('2026-01-01T00:00:00Z'));
    const first = await Promise.all(formats.map(blankDocument));
    setSystemTime(new Date('2026-01-02T00:00:00Z'));
    for (const [index, format] of formats.entries()) expect(await blankDocument(format), format).toEqual(first[index]!);
  } finally { setSystemTime(); }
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
    const report = await call('office_open', { path: 'report.docx' });
    expect(report.document).not.toBe(word.document);
    expect((await call('office_files')).open).toEqual([{ document: word.document, path: null }, { document: report.document, path: 'report.docx' }]);
    expect((await call('office_grep', { document: report.document, query: 'Quarterly report' })).matches).toHaveLength(1);
    expect((await call('office_grep', { document: report.document, query: 'North' })).matches).toHaveLength(1);

    const book = await call('office_create', { format: 'xlsx' });
    const sheets = await call('xlsx_outline', { document: book.document });
    await call('xlsx_write_range', { document: book.document, version: sheets.version, sheet: 'Sheet1', edits: [{ range: 'A1:B2', values: [['Item', 'Price'], ['Widget', 12.5]] }] });
    await call('office_export', { document: book.document, path: 'prices.xlsx' });
    const prices = await openXlsx(await readFile(join(root, 'prices.xlsx')));
    try {
      expect(prices.readCells({ sheet: 'Sheet1', range: 'A1:B2' }).cells.map(cell => cell.value)).toEqual([
        { kind: 'text', value: 'Item' }, { kind: 'text', value: 'Price' },
        { kind: 'text', value: 'Widget' }, { kind: 'number', value: 12.5 },
      ]);
    } finally { prices.close(); }

    const deck = await call('office_create', { format: 'pptx' });
    const slides = await call('pptx_outline', { document: deck.document });
    const content = slides.layouts.find((layout: { name: string }) => layout.name === 'Title and Content');
    await call('pptx_edit', { document: deck.document, version: slides.version, edits: [{ op: 'add_slide', layout: content.id }] });
    expect((await call('pptx_outline', { document: deck.document })).total).toBe(2);
    await call('office_export', { document: deck.document, path: 'deck.pptx' });
    const saved = await openPptx(await readFile(join(root, 'deck.pptx')));
    try {
      const outline = saved.outline();
      expect(outline.total).toBe(2);
      expect(outline.slides[1]).toMatchObject({ layoutId: content.id, layoutName: 'Title and Content' });
    } finally { saved.close(); }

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
    const create = (await client.listTools()).tools.find(tool => tool.name === 'office_create');
    expect(create?.inputSchema.properties?.format).toMatchObject({ enum: ['docx'] });
    const refused = await client.callTool({ name: 'office_create', arguments: { format: 'xlsx' } });
    expect(refused.isError).toBe(true);
    expect(refused.structuredContent).toMatchObject({ code: 'INVALID_ARGUMENT' });
    expect((await client.callTool({ name: 'office_create', arguments: { format: 'docx' } })).isError).not.toBe(true);
  } finally {
    await client.close();
    await rm(root, { recursive: true, force: true });
  }
}, 30000);

test('startup instructions and document hints mention office_create only when enabled', async () => {
  const root = await mkdtemp(join(tmpdir(), 'betteroffice-create-help-'));
  try {
    for (const flags of [[], ['--read-only'], ['--tools', 'office_files,office_outline']]) {
      const { client } = await connect(root, flags);
      try {
        const enabled = flags.length === 0;
        const instructions = client.getInstructions();
        const missing = await client.callTool({ name: 'office_outline', arguments: { document: 'missing' } });
        expect(missing.structuredContent).toMatchObject({
          code: 'UNKNOWN_DOCUMENT',
          message: enabled
            ? 'Use office_open or office_create first, or office_files to list open document IDs.'
            : 'Use office_open first, or office_files to list open document IDs.',
        });
        if (enabled) expect(instructions).toContain('office_create');
        else {
          expect(instructions).toContain('Start with office_files, then office_open. ');
          expect(instructions).not.toContain('office_create');
          expect(JSON.stringify((await client.listTools()).tools)).not.toContain('office_create');
        }
      } finally { await client.close(); }
    }
  } finally { await rm(root, { recursive: true, force: true }); }
}, 30000);

test('office_create blanks render a DOCX page, an XLSX range and a PPTX slide', async () => {
  const root = await mkdtemp(join(tmpdir(), 'betteroffice-create-preview-'));
  const { client, call } = await connect(root);
  try {
    const word = await call('office_create', { format: 'docx' });
    const book = await call('office_create', { format: 'xlsx' });
    const deck = await call('office_create', { format: 'pptx' });
    const slides = await call('pptx_outline', { document: deck.document });
    for (const [name, args, metadata] of [
      ['office_render', { document: word.document, page: 1 }, { page: 1, pageCount: 1 }],
      ['xlsx_preview', { document: book.document, sheet: 'Sheet1', range: 'A1:B2' }, { range: 'A1:B2' }],
      ['pptx_preview', { document: deck.document, slide: slides.slides[0].id }, { page: 1, pageCount: 1 }],
    ] as const) {
      const preview = await client.callTool({ name, arguments: args });
      expect(preview.isError, JSON.stringify(preview.structuredContent)).not.toBe(true);
      expect(preview.structuredContent).toMatchObject(metadata);
      expect(preview.content).toContainEqual(expect.objectContaining({ type: 'image', mimeType: 'image/png', data: expect.stringMatching(/^iVBORw0KGgo/) }));
    }
  } finally {
    await client.close();
    await rm(root, { recursive: true, force: true });
  }
}, 60000);
