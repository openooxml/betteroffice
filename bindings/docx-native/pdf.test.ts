import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';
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
  'alt_text_missing',
  'other',
] as const;
type PdfResult = { bytes: Buffer; warnings: Array<{ page: number | null; kind: typeof KNOWN_WARNING_KINDS[number]; name: string | null }> };
type PdfSession = Session & { exportPdf(displayListJson: string, optionsJson: string): PdfResult };

const raw = require('./index.js') as typeof import('./index.js');
const fontBytes = new Uint8Array(readFileSync(new URL('../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
const encoder = new TextEncoder();

function docx(body: string, language?: string): Uint8Array {
  const parts: Record<string, Uint8Array> = {
    '[Content_Types].xml': encoder.encode('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'),
    '_rels/.rels': encoder.encode('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'),
    'word/document.xml': encoder.encode(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr/></w:body></w:document>`),
  };
  if (language) {
    parts['word/styles.xml'] = encoder.encode(`<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="${language}"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`);
    parts['word/_rels/document.xml.rels'] = encoder.encode('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  }
  return raw.rezip_docx(parts);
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

/** The PDF as text, with the objects its object streams hold. */
function pdfText(bytes: Uint8Array): string {
  const pdf = Buffer.from(bytes);
  let text = pdf.toString('latin1');
  for (const { index } of text.matchAll(/\/ObjStm/g)) {
    const length = Number(/^\/Length (\d+)/.exec(text.slice(text.lastIndexOf('/Length ', index)))![1]);
    const start = text.indexOf('stream\n', index) + 'stream\n'.length;
    text += inflateSync(pdf.subarray(start, start + length)).toString('latin1');
  }
  return text;
}

function pageCount(bytes: Uint8Array): number {
  const text = Buffer.from(bytes).toString('latin1');
  expect(text.startsWith('%PDF-')).toBe(true);
  expect(text.trimEnd().endsWith('%%EOF')).toBe(true);
  return (pdfText(bytes).match(/\/Type \/Page(?!s)/g) ?? []).length;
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

test('native PDF uses the session language, bookmarks and outline without changing its display list', async () => {
  const session = await createYrsSession({ clientId: 511 });
  try {
    session.openDocx(docx(
      '<w:p><w:fldSimple w:instr="REF Spot \\h"><w:r><w:t>Link</w:t></w:r></w:fldSimple></w:p>' +
      '<w:p><w:pPr><w:pageBreakBefore/><w:outlineLvl w:val="0"/></w:pPr>' +
      '<w:bookmarkStart w:id="1" w:name="Spot"/><w:r><w:t>Chapter</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>',
      'de-CH',
    ), true);
    const fontChains = { 'calibri|0|0': [session.registerFont(fontBytes)] };
    const layout = JSON.parse(session.layoutDocumentWithRegionsJson(pdfLayoutRequest(fontChains, {})));
    const input = JSON.stringify({ ...layout, fontChains });
    const list = session.buildDisplayListJson(input);
    const result = await session.exportPdf!(list, '{}');
    const pdf = pdfText(result.bytes);
    expect(pdf).toContain('/Lang (de-CH)');
    expect(pdf).toContain('/S /GoTo');
    expect(pdf).toContain('/Title (Chapter)');
    expect(session.buildDisplayListJson(input)).toBe(list);
    const first = await session.exportPdf!(list, '{"pages":[0]}');
    expect(pdfText(first.bytes)).not.toContain('/Subtype /Link');
    expect(first.warnings.filter(({ kind }) => kind === 'destination_missing')).toEqual([
      { page: 0, kind: 'destination_missing', name: 'Spot' },
    ]);
  } finally {
    session.destroy();
  }
});

test('native PDF takes places from the edited document, and only for pages of its current layout', async () => {
  const session = await createYrsSession({ clientId: 512 });
  try {
    session.openDocx(docx(
      '<w:p><w:bookmarkStart w:id="3" w:name="Late"/><w:r><w:t>Above</w:t></w:r><w:bookmarkEnd w:id="3"/></w:p>' +
      '<w:p><w:fldSimple w:instr="REF Spot \\h"><w:r><w:t>Link</w:t></w:r></w:fldSimple></w:p>' +
      '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:bookmarkStart w:id="1" w:name="Spot"/><w:r><w:t>Chapter</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>' +
      '<w:p><w:hyperlink w:anchor="Late"><w:r><w:t>Go on</w:t></w:r></w:hyperlink></w:p>' +
      '<w:p><w:hyperlink w:anchor="Inside"><w:r><w:t>Go</w:t></w:r></w:hyperlink></w:p>' +
      '<w:p><w:hyperlink w:anchor="Spot"><w:r><w:t>In </w:t></w:r><w:bookmarkStart w:id="2" w:name="Inside"/>' +
      '<w:r><w:t>here</w:t></w:r><w:bookmarkEnd w:id="2"/></w:hyperlink></w:p>' +
      '<w:p><w:sdt><w:sdtContent><w:r><w:t>Tag</w:t></w:r></w:sdtContent></w:sdt><w:bookmarkStart w:id="4" w:name="Late"/>' +
      '<w:r><w:t>\u0645\u0631\u062d\u0628\u0627</w:t></w:r><w:bookmarkEnd w:id="4"/></w:p>',
    ), true);
    const fontChains = { 'calibri|0|0': [session.registerFont(fontBytes)] };
    const paginate = () => JSON.parse(session.layoutDocumentWithRegionsJson(pdfLayoutRequest(fontChains, {})));
    const build = (layout = paginate()) => session.buildDisplayListJson(JSON.stringify({ ...layout, fontChains }));
    const places = async (list: string) => {
      const { bytes, warnings } = await session.exportPdf!(list, '{}');
      const pdf = pdfText(bytes);
      // A link has one area for each word.
      const links = [...pdf.matchAll(/\/Rect \[([^\]]+)\][\s\S]*?\/S \/GoTo\s+\/D \((b\d+)\)/g)];
      expect(new Set(links.map(([, area]) => area)).size).toBe(links.length);
      return {
        targets: new Set(links.map(([, , target]) => target)).size,
        titles: pdf.match(/\/Title \(/g)?.length ?? 0,
        tops: [...pdf.matchAll(/\((b\d+)\) \[\d+ 0 R \/XYZ \S+ (\S+)/g)].map(([, name, top]) => ({ name, top: Number(top) })),
        missing: warnings.filter(({ kind }) => kind === 'destination_missing').map(({ name }) => name).sort(),
      };
    };
    const early = paginate();
    const opened = build(early);
    const before = await places(opened);
    expect(before).toMatchObject({ targets: 3, titles: 1, missing: [] });
    const last = Math.min(...before.tops.map(({ top }) => top));
    expect(before.tops).toHaveLength(3);

    session.insertText({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 0 },
      'These words are long enough to need a second line of their own. ');
    const edited = build();
    const none = { targets: 0, titles: 0, tops: [], missing: ['Inside', 'Late', 'Spot'] };
    expect(await places(opened)).toEqual(none);
    const after = await places(edited);
    expect(after).toMatchObject({ targets: 3, titles: 1, missing: [] });
    expect(after.tops[0]!.top).toBeLessThan(before.tops[0]!.top - 5);
    expect(Math.min(...after.tops.map(({ top }) => top))).toBeLessThan(last - 5);
    expect(await places(build(early))).toEqual(none);

    const inside = session.paragraphs('body').find(({ text }) => text.startsWith('In '))!;
    session.insertText({ story: 'body', paraId: inside.paraId, offset: 0 }, 'x');
    expect(await places(build())).toMatchObject({ targets: 2, missing: ['Inside'] });
  } finally {
    session.destroy();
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
    const text = pdfText(exported.bytes);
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
    const withoutText = (warnings: typeof exported.warnings) =>
      warnings.filter(({ kind }) => kind === 'alt_text_missing').map(({ page }) => page);
    expect(withoutText(exported.warnings)).toEqual([0]);
    expect(pdfText(exported.bytes)).toContain('/StructTreeRoot');
    const plain = await exportPdf(session, list, { tagged: false });
    expect(withoutText(plain.warnings)).toEqual([]);
    expect(pdfText(plain.bytes)).not.toContain('/StructTreeRoot');
    expect(pageCount(plain.bytes)).toBe(1);
    const described = JSON.parse(list);
    described.pages[0].primitives[0].altText = 'A dot';
    expect(withoutText((await exportPdf(session, JSON.stringify(described))).warnings)).toEqual([]);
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

test('native PDF leaves out a link when a table cell shows other text by now, on lines of any length', async () => {
  const session = await createYrsSession({ clientId: 513 });
  try {
    session.openDocx(docx(
      '<w:p><w:hyperlink w:anchor="Cell"><w:r><w:t>Go</w:t></w:r></w:hyperlink></w:p>' +
      '<w:tbl><w:tblPr><w:tblW w:w="1300" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="1300"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="1300" w:type="dxa"/></w:tcPr>' +
      '<w:p><w:r><w:t xml:space="preserve">iiii </w:t></w:r><w:bookmarkStart w:id="1" w:name="Cell"/>' +
      '<w:r><w:t>Target tail</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p></w:tc></w:tr></w:tbl><w:p/>',
    ), true);
    const fontChains = { 'calibri|0|0': [session.registerFont(fontBytes)] };
    const paginate = () => JSON.parse(session.layoutDocumentWithRegionsJson(pdfLayoutRequest(fontChains, {})));
    const missing = async (layout: object) => {
      const list = session.buildDisplayListJson(JSON.stringify({ ...layout, fontChains }));
      const { warnings } = await session.exportPdf!(list, '{}');
      return warnings.filter(({ kind }) => kind === 'destination_missing').map(({ name }) => name);
    };
    const early = paginate();
    expect(await missing(early)).toEqual([]);
    const { rows } = session.tablePayload('body', 0) as { rows: { cells: { story: string }[] }[] };
    const story = rows[0]!.cells[0]!.story;
    const paraId = session.paragraphs(story)[0]!.paraId;
    session.deleteRange({ story, start: { paraId, offset: 0 }, end: { paraId, offset: 4 } });
    session.insertText({ story, paraId, offset: 0 }, 'WWWW');
    const now = paginate();
    expect(await missing(early)).toEqual(['Cell']);
    expect(await missing(now)).toEqual([]);

    // The same number of characters on every line, and other words.
    session.deleteRange({ story, start: { paraId, offset: 0 }, end: { paraId, offset: 4 } });
    session.insertText({ story, paraId, offset: 0 }, 'WWWM');
    paginate();
    expect(await missing(now)).toEqual(['Cell']);
  } finally {
    session.destroy();
  }
});

async function navigation(body: string, use: (tools: {
  session: Awaited<ReturnType<typeof createYrsSession>>;
  paginate: () => object;
  list: (extra?: object) => string;
  places: (list: string) => Promise<{ targets: number; titles: number; missing: number }>;
}) => Promise<void>, clientId: number) {
  const session = await createYrsSession({ clientId });
  try {
    session.openDocx(docx(body), true);
    const font = session.registerFont(fontBytes);
    const fontChains = { 'calibri|0|0': [font] };
    const request = pdfLayoutRequest(fontChains, {});
    const paginate = () => JSON.parse(session.layoutDocumentWithRegionsJson(request)) as object;
    const list = (extra = {}) => {
      const built = session.buildDisplayListJson(JSON.stringify({ ...paginate(), fontChains, ...extra }));
      return JSON.stringify({ ...JSON.parse(built), fontChains });
    };
    const places = async (json: string) => {
      const { bytes, warnings } = await session.exportPdf!(json, '{}');
      const pdf = pdfText(bytes);
      return {
        targets: pdf.match(/\(b\d+\) \[\d+ 0 R \/XYZ/g)?.length ?? 0,
        titles: pdf.match(/\/Title \(/g)?.length ?? 0,
        missing: warnings.filter(({ kind }) => kind === 'destination_missing').length,
      };
    };
    await use({ session, paginate, list, places });
  } finally {
    session.destroy();
  }
}

const go = '<w:p><w:hyperlink w:anchor="Spot"><w:r><w:t>Go</w:t></w:r></w:hyperlink></w:p>';
const chapter = '<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:bookmarkStart w:id="1" w:name="Spot"/>' +
  '<w:r><w:t xml:space="preserve">Chapter </w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>';
const found = { targets: 1, titles: 1, missing: 0 };

test('native PDF keeps links beside justified East Asian text and a watermark', async () => {
  const justified = `<w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t>${'\u4e2d\u6587\u65e5\u672c\u8a9e'.repeat(14)}</w:t></w:r></w:p>`;
  await navigation(go + chapter + justified, async ({ list, places }) => {
    expect(await places(list())).toMatchObject(found);
    const drafts = list({ headersFooters: { watermark: { kind: 'text', text: 'DRAFT' } } });
    expect(await places(drafts)).toMatchObject(found);
  }, 515);
});

test('native PDF gives a kept page no links after its text was typed again', () => navigation(
  go + chapter,
  async ({ session, paginate, list, places }) => {
    const kept = list();
    expect(await places(kept)).toMatchObject(found);
    const { paraId } = session.paragraphs('body')[1]!;
    session.deleteRange({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 8 } });
    session.insertText({ story: 'body', paraId, offset: 0 }, 'Chapter ');
    paginate();
    expect(await places(kept)).toMatchObject({ targets: 0, titles: 0, missing: 1 });
    expect((await places(list())).titles).toBe(1);
  }, 517));
