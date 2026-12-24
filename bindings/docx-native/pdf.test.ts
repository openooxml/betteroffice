import { readFileSync } from 'node:fs';
import { expect, test } from 'bun:test';
import { createYrsSession } from '@betteroffice/docx-native/yrs';
import pageEnd from '../../crates/docx-edit/tests/fixtures/page-end.json';

type Session = import('./index.js').EditSession;
const KNOWN_WARNING_KINDS = [
  'text_shadow_dropped',
  'effect_dropped',
  'picture_rasterized',
  'image_undecodable',
  'font_substituted',
  'font_collection_index_ignored',
  'font_variation_ignored',
  'font_embedded_whole',
  'link_scheme_rejected',
  'destination_missing',
  'vertical_text_unsupported',
  'op_unsupported',
  'text_unmapped',
  'other',
] as const;
type PdfResult = { bytes: Buffer; warnings: Array<{ page: number | null; kind: typeof KNOWN_WARNING_KINDS[number]; name: string | null }> };
type PdfSession = Session & { exportPdf(displayListJson: string, optionsJson: string): PdfResult };

const raw = require('./index.js') as typeof import('./index.js');
const fontBytes = new Uint8Array(readFileSync(new URL('../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
const encoder = new TextEncoder();

function docx(body: string): Uint8Array {
  return raw.rezip_docx({
    '[Content_Types].xml': encoder.encode('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'),
    '_rels/.rels': encoder.encode('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'),
    'word/document.xml': encoder.encode(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr/></w:body></w:document>`),
  });
}

const onePage = docx('<w:p><w:r><w:t>Engine text</w:t></w:r></w:p>');
const twoPages = docx('<w:p><w:r><w:t>First page</w:t></w:r></w:p><w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p><w:r><w:t>Second page</w:t></w:r></w:p>');

function pdfDisplayList(session: Session): string {
  const font = session.register_measure_font(fontBytes);
  const fontChains = Object.fromEntries(['calibri|0|0', 'calibri|1|0'].map((key) => [key, [font]]));
  const materialized = JSON.parse(session.materialize_docx()!) as {
    document: { package: { theme: { colorScheme: Record<string, string> } } };
  };
  const layout = session.layout_document_with_regions_json(pdfLayoutRequest(fontChains, materialized.document.package.theme.colorScheme));
  return session.build_display_list_json(JSON.stringify({ ...JSON.parse(layout), fontChains }));
}

function pdfLayoutRequest(fontChains: Record<string, number[]>, themeColors: Record<string, string>) {
  return JSON.stringify({
    bodyStory: 'body',
    regions: { sections: [{
      sectionId: 'main',
      properties: {
        pageWidth: 4320, pageHeight: 2880,
        marginTop: 300, marginRight: 300, marginBottom: 300, marginLeft: 300,
      },
    }] },
    measurement: {
      fontChains,
      defaults: { fontSize: 11, fontFamily: 'Calibri' },
      authoritativeShaping: true,
    },
    renderEnv: { themeColors },
  });
}

function exportPdf(session: Session, list: string, options: object = {}): PdfResult {
  return (session as PdfSession).exportPdf(list, JSON.stringify(options));
}

function caughtValue(call: () => unknown): unknown {
  try {
    call();
  } catch (error) {
    return error;
  }
  throw new Error('Expected the engine call to throw');
}

function pageCount(bytes: Uint8Array): number {
  const text = Buffer.from(bytes).toString('latin1');
  expect(text.startsWith('%PDF-')).toBe(true);
  expect(text.trimEnd().endsWith('%%EOF')).toBe(true);
  return (text.match(/\/Type \/Page(?!s)/g) ?? []).length;
}

test('native package session and PDF paginate the final empty paragraph', async () => {
  for (const { footnotes, pages } of pageEnd.cases) {
    const parts = { ...pageEnd.parts, 'word/footnotes.xml': footnotes };
    const bytes = raw.rezip_docx(Object.fromEntries(
      Object.entries(parts).map(([name, xml]) => [name, encoder.encode(xml)])
    ));
    const session = await createYrsSession({ clientId: 510 });
    try {
      session.openDocx(bytes, true);
      const fontChains = { 'calibri|0|0': [session.registerFont(fontBytes)] };
      const result = JSON.parse(session.layoutDocumentWithRegionsJson(pdfLayoutRequest(fontChains, {})));
      expect(result.layout.pages).toHaveLength(pages);
      const list = session.buildDisplayListJson(JSON.stringify({ ...result, fontChains }));
      const pdf = await session.exportPdf!(list, '{}');
      expect(pageCount(pdf.bytes)).toBe(pages);
    } finally { session.destroy(); }
  }
});

test('native docx PDF warning kinds match the Python stub', () => {
  const stub = readFileSync(new URL('../python-docx/python/betteroffice_docx/_betteroffice_docx.pyi', import.meta.url), 'utf8');
  const block = [...stub.matchAll(/Literal\[([\s\S]*?)\]/g)]
    .map((match) => match[1])
    .find((candidate) => candidate.includes('text_shadow_dropped'));
  expect(block).toBeDefined();
  const pythonKinds = [...block!.matchAll(/'([^']+)'|"([^"]+)"/g)].map((match) => match[1] ?? match[2]);
  expect(pythonKinds).toEqual([...KNOWN_WARNING_KINDS]);
});

test('native docx exports its laid-out pages as a PDF with metadata', async () => {
  const session = new raw.EditSession(501);
  try {
    session.open_docx(twoPages, true);
    const list = pdfDisplayList(session);
    expect((JSON.parse(list) as { pages: unknown[] }).pages.length).toBe(2);
    const exported = await exportPdf(session, list, { title: 'Synthetic Title', author: 'Synthetic Author' });
    expect(Buffer.isBuffer(exported.bytes)).toBe(true);
    expect(pageCount(exported.bytes)).toBe(2);
    const text = exported.bytes.toString('latin1');
    expect(text).toContain('Synthetic Title');
    expect(text).toContain('Synthetic Author');
    for (const warning of exported.warnings) {
      expect(KNOWN_WARNING_KINDS).toContain(warning.kind);
      expect(warning.page === null || typeof warning.page === 'number').toBe(true);
      expect(warning.name === null || typeof warning.name === 'string').toBe(true);
    }
  } finally {
    session.free();
  }
});

test('native docx PDF exports only the selected pages in document order', async () => {
  const session = new raw.EditSession(502);
  try {
    session.open_docx(twoPages, true);
    const list = pdfDisplayList(session);
    expect(pageCount((await exportPdf(session, list, { pages: [1] })).bytes)).toBe(1);
    expect(pageCount((await exportPdf(session, list, { pages: [1, 0, 1] })).bytes)).toBe(2);
    expect(pageCount((await exportPdf(session, list)).bytes)).toBe(2);
  } finally {
    session.free();
  }
});

test('native docx PDF refuses invalid page selections and oversized output', async () => {
  const session = new raw.EditSession(503);
  try {
    session.open_docx(onePage, true);
    const list = pdfDisplayList(session);
    for (const options of [{ pages: [] }, { pages: [1] }, { pages: [9999] }, { pages: [-1] }, { pages: [0.5] }, { extra: 1 }]) {
      const error = caughtValue(() => exportPdf(session, list, options));
      expect(error).toBeInstanceOf(Error);
      expect((error as Error).message).toStartWith('pdf-invalid:');
    }
    const error = caughtValue(() => exportPdf(session, list, { maxBytes: 1 }));
    expect(error).toBeInstanceOf(Error);
    expect((error as Error).message).toStartWith('pdf-resource-limit:');
  } finally {
    session.free();
  }
});

test('native docx PDF embeds a synthetic PNG picture from the document', async () => {
  const parts = raw.unzip_docx(onePage) as Record<string, Uint8Array>;
  const blue = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGNgYPj/HwADAgH/5ncLrgAAAABJRU5ErkJggg==';
  parts['word/media/image1.png'] = new Uint8Array(Buffer.from(blue, 'base64'));
  parts['[Content_Types].xml'] = encoder.encode(new TextDecoder().decode(parts['[Content_Types].xml'])
    .replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>'));
  const session = new raw.EditSession(505);
  try {
    session.set_media_tokens(true);
    session.open_docx(raw.rezip_docx(parts), true);
    const list = JSON.stringify({ pages: [{ pageIndex: 0, width: 160, height: 60, primitives: [{ kind: 'image', relId: 'media:0', x: 10, y: 10, w: 10, h: 10 }] }] });
    const exported = await exportPdf(session, list);
    expect(pageCount(exported.bytes)).toBe(1);
    expect(exported.bytes.toString('latin1')).toContain('/Subtype /Image');
    expect(exported.warnings.some((warning) => warning.kind === 'image_undecodable')).toBe(false);
  } finally {
    session.free();
  }
});

test('native docx PDF draws one picture referenced from many header regions', async () => {
  const parts = raw.unzip_docx(onePage) as Record<string, Uint8Array>;
  const blue = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGNgYPj/HwADAgH/5ncLrgAAAABJRU5ErkJggg==';
  parts['word/media/image1.png'] = new Uint8Array(Buffer.from(blue, 'base64'));
  parts['[Content_Types].xml'] = encoder.encode(new TextDecoder().decode(parts['[Content_Types].xml'])
    .replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>'));
  const session = new raw.EditSession(506);
  try {
    session.set_media_tokens(true);
    session.open_docx(raw.rezip_docx(parts), true);
    const pages = Array.from({ length: 64 }, (_, index) => ({
      pageIndex: index, width: 160, height: 60, primitives: [],
      header: { rId: `header${index}`, kind: 'header', y: 0, height: 20, primitives: [{ kind: 'image', relId: 'media:0', x: 10, y: 10, w: 10, h: 10 }] },
    }));
    const exported = await exportPdf(session, JSON.stringify({ pages }));
    expect(pageCount(exported.bytes)).toBe(64);
    expect(exported.bytes.toString('latin1')).toContain('/Subtype /Image');
    expect(exported.warnings.some((warning) => warning.kind === 'image_undecodable')).toBe(false);
  } finally {
    session.free();
  }
});

test('native docx PDF refuses an unbuilt page as not laid out', async () => {
  const session = new raw.EditSession(507);
  try {
    session.open_docx(onePage, true);
    const list = JSON.stringify({ pages: [{ pageIndex: 0, width: 160, height: 60, unbuilt: true, primitives: [] }] });
    const error = caughtValue(() => exportPdf(session, list));
    expect(error).toBeInstanceOf(Error);
    expect((error as Error).message).toStartWith('pdf-invalid:');
    expect((error as Error).message).toContain('not laid out');
    expect((error as Error).message).toContain('page is unavailable');
    expect((error as Error).message).not.toContain('out of range');
  } finally {
    session.free();
  }
});

test('native docx PDF refuses invalid page sizes as pdf-invalid', async () => {
  const session = new raw.EditSession(508);
  try {
    session.open_docx(onePage, true);
    for (const [width, height] of [[-160, 60], [0, 60], [160, 0], [160, -60]]) {
      const list = JSON.stringify({ pages: [{ pageIndex: 0, width, height, primitives: [] }] });
      const error = caughtValue(() => exportPdf(session, list));
      expect(error).toBeInstanceOf(Error);
      expect((error as Error).message).toStartWith('pdf-invalid:');
      expect((error as Error).message).not.toStartWith('pdf-render:');
    }
    const infinite = '{"pages":[{"pageIndex":0,"width":1e999,"height":60,"primitives":[]}]}';
    const error = caughtValue(() => exportPdf(session, infinite));
    expect(error).toBeInstanceOf(Error);
    expect((error as Error).message).toStartWith('pdf-invalid:');
  } finally {
    session.free();
  }
});

test('native docx PDF through the package facade reports a dropped picture with a known warning kind', async () => {
  const session = await createYrsSession({ clientId: 509 });
  try {
    session.seedFromDocx(onePage);
    const displayListJson = JSON.stringify({ pages: [{ pageIndex: 0, width: 160, height: 60, primitives: [{ kind: 'image', relId: 'media:999', x: 10, y: 10, w: 10, h: 10 }] }] });
    const exported = await session.exportPdf!(displayListJson, '{}');
    const dropped = exported.warnings.find((warning) => warning.kind === 'image_undecodable');
    expect(dropped).toBeDefined();
    expect(dropped!.page).toBe(0);
    expect(dropped!.name).toBeNull();
    expect(Object.keys(dropped!).sort()).toEqual(['kind', 'name', 'page']);
  } finally {
    session.destroy();
  }
});

test('native docx PDF reports a dropped picture with a known warning kind', async () => {
  const session = new raw.EditSession(504);
  try {
    session.open_docx(onePage, true);
    const list = JSON.stringify({ pages: [{ pageIndex: 0, width: 160, height: 60, primitives: [{ kind: 'image', relId: 'media:999', x: 10, y: 10, w: 10, h: 10 }] }] });
    const exported = await exportPdf(session, list);
    expect(pageCount(exported.bytes)).toBe(1);
    expect(exported.warnings.length).toBeGreaterThan(0);
    for (const warning of exported.warnings) expect(KNOWN_WARNING_KINDS).toContain(warning.kind);
    const dropped = exported.warnings.find((warning) => warning.kind === 'image_undecodable');
    expect(dropped).toBeDefined();
    expect(dropped!.page).toBe(0);
    expect(dropped!.name).toBeNull();
    expect(Object.keys(dropped!).sort()).toEqual(['kind', 'name', 'page']);
  } finally {
    session.free();
  }
});
