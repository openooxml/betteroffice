import { afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { getDocumentWatermark, setDocumentWatermark } from '../docx/watermarkApi';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import type { Document } from '../types/document';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';
import { createDocxCommandConnection } from './residentCommandConnection';
import { createDocxWorkerEditSession } from './createDocxWorkerEditSession';
import { hostSaveMetadata } from './editorSave';
import { createYrsSession } from './index';
import { createResidentEngineSession } from './residentEngineSession';
import { closeCommandEngines, openCommandEngine, TIMEOUT } from './residentCommandTestSupport';

let start: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  await openCommandEngine();
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(process.cwd(), 'packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm'))));
  start = await residentWorkerFactory({ transferBuffers: true });
}, 30_000);
afterEach(closeCommandEngines);

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const SEPARATOR = '<w:p><w:r><w:separator/></w:r></w:p>';
const text = (value: string) => `<w:p><w:r><w:t>${value}</w:t></w:r></w:p>`;

const PIXEL = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

/** A page number somebody added with tracked changes. */
const PAGE_NUMBER = '<w:ins w:id="9" w:author="A"><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:ins>';

const OLD_WATERMARK = '<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="PowerPlusWaterMarkObject1" type="#_x0000_t136" style="position:absolute;width:400pt;height:100pt;rotation:315" fillcolor="silver" stroked="f"><v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="OLDMARK"/></v:shape></w:pict></w:r>';

interface Shape {
  /** The header is only on the first page, or the first page has one of its own. */
  firstPage?: 'only' | 'own';
  /** A section of its own around the first paragraph; it has the header, the last one inherits it. */
  inherited?: boolean;
  /** No header and no footer, and a link to an outside address in their place. */
  plain?: boolean;
  /** The header holds a text watermark already. */
  marked?: boolean;
  /** Other spellings of the relationships to the headers: `./header1.xml` and `Id='header1'`. */
  spelling?: 'dotted' | 'single quotes';
  /** No header, footer or note. */
  bare?: boolean;
  /** A second paragraph with a citation that holds data, a third one behind another line, or one of the same work on either side of it. */
  cited?: boolean | 'third' | 'twice';
  /** The data of the citation stands in lines that end as on Windows. */
  windowsLines?: boolean;
  /** A table of contents of three lines in front of the last one, its end in a line of its own as Word writes it. */
  contents?: boolean;
  /** Paragraphs behind the first one. */
  lines?: number;
  /** Notes without the separators Word writes, two of each kind. */
  bareNotes?: boolean;
  /** More settings of the last section. */
  last?: string;
}

const CITATION_DATA = 'ZG9l';
const CITED = (() => {
  const mark = (kind: string, data = '') => `<w:r><w:fldChar w:fldCharType="${kind}">${data}</w:fldChar></w:r>`;
  const begin = mark('begin', `<w:fldData xml:space="preserve">${CITATION_DATA}</w:fldData>`), code = (name: string) => `<w:r><w:instrText xml:space="preserve"> ADDIN ${name} </w:instrText></w:r>`;
  return `<w:p w14:paraId="00000002">${begin}${code('EN.CITE')}${begin}${code('EN.CITE.DATA')}${mark('end')}${mark('separate')}<w:r><w:t>(Doe, 2020)</w:t></w:r>${mark('end')}</w:p>`;
})();

const CONTENTS = (() => {
  const mark = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`, entry = (id: number, inner: string) => `<w:p w14:paraId="0000001${id}">${inner}</w:p>`;
  const words = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`;
  return entry(1, `${mark('begin')}<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r>${mark('separate')}${words('First entry')}`) +
    entry(2, words('Second entry')) + entry(3, words('Third entry')) + entry(4, mark('end'));
})();

/** A document with a header, a footer, a footnote and an endnote. */
function documentBytes({ firstPage, bareNotes, inherited, plain, marked, spelling, bare, cited, windowsLines, contents, lines = 1, last = '' }: Shape = {}) {
  const between = `<w:p w14:paraId="00000003"><w:r><w:t>Between</w:t></w:r></w:p>`;
  const citation = windowsLines ? CITED.replaceAll(CITATION_DATA, `${CITATION_DATA}\r\n${CITATION_DATA}\r\n`) : CITED;
  const notes = (kind: 'footnote' | 'endnote', words: string) => `<w:${kind}s xmlns:w="${W}">` +
    (bareNotes ? '' : `<w:${kind} w:type="separator" w:id="-1">${SEPARATOR}</w:${kind}>`) + `<w:${kind} w:id="1">${text(words)}</w:${kind}>` +
    (bareNotes ? `<w:${kind} w:id="2">${text(`Second ${words}`)}</w:${kind}>` : '') + `</w:${kind}s>`;
  const parts: Record<string, readonly [string, string]> = {
    ...(plain ? {} : { header1: ['header', `<w:hdr xmlns:w="${W}"><w:p><w:r><w:t xml:space="preserve">Header</w:t></w:r>${PAGE_NUMBER}${marked ? OLD_WATERMARK : ''}</w:p></w:hdr>`],
    footer1: ['footer', `<w:ftr xmlns:w="${W}">${text('Footer')}</w:ftr>`] }),
    ...(firstPage === 'own' ? { header2: ['header', `<w:hdr xmlns:w="${W}">${text('First')}</w:hdr>`] } : {}),
    footnotes: ['footnotes', notes('footnote', 'Footnote')],
    endnotes: ['endnotes', notes('endnote', 'Endnote')],
  };
  const all = bare ? [] : Object.entries(parts);
  const reference = (type: string, id: string) => `<w:headerReference w:type="${type}" r:id="${id}"/>`;
  const references = plain || bare ? '' : (firstPage === 'own' ? reference('first', 'header2') : '') +
    `${reference(firstPage === 'only' ? 'first' : 'default', 'header1')}<w:footerReference w:type="default" r:id="footer1"/>`;
  const section = (named: string) => `<w:sectPr>${named}<w:pgSz w:w="12240" w:h="15840"/>${firstPage === 'only' || firstPage === 'own' ? '<w:titlePg/>' : ''}</w:sectPr>`;
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Override PartName="/word/document.xml" ContentType="${TYPE}.document.main+xml"/>` + all.map(([name, [kind]]) => `<Override PartName="/word/${name}.xml" ContentType="${TYPE}.${kind}+xml"/>`).join('') + '</Types>')],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="r1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships">` + all.map(([name, [kind]]) => spelling === 'single quotes' ? `<Relationship Id='${name}' Type='${R}/${kind}' Target='${name}.xml'/>` : `<Relationship Id="${name}" Type="${R}/${kind}" Target="${spelling ? './' : ''}${name}.xml"/>`).join('') + (plain ? `<Relationship Id="outside" Type="${R}/hyperlink" Target="https://example.com/header1.xml" TargetMode="External"/>` : '') + '</Relationships>')],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="${R}"><w:body><w:p${cited ? ' w14:paraId="00000001"' : ''}>${inherited ? `<w:pPr>${section(references)}</w:pPr>` : ''}<w:r><w:t>Body</w:t></w:r>` +
      `${(bare ? [] : bareNotes ? [1, 2] : [1]).map(id => `<w:r><w:footnoteReference w:id="${id}"/></w:r><w:r><w:endnoteReference w:id="${id}"/></w:r>`).join('')}</w:p>${cited === 'twice' ? citation + between + citation.replace('00000002', '00000004') : (cited === 'third' ? between : '') + (cited ? citation : '')}${contents ? CONTENTS : ''}` +
      `${Array.from({ length: lines }, (_, line) => text(lines === 1 ? 'End' : `Line ${line}`)).join('')}${section(inherited ? '' : references).replace(/<\/w:sectPr>$/, `${last}</w:sectPr>`)}</w:body></w:document>`)],
    ...all.map(([name, [, xml]]) => [`word/${name}.xml`, toBytes(xml)] as [string, Uint8Array]),
  ])));
}

const STORIES = { header1: 'hf:header1', footer1: 'hf:footer1', footnotes: 'fn:1', endnotes: 'en:1' };

async function open(state?: Uint8Array, bytes = documentBytes(), clientId = 9293) {
  const worker = start(clientId), client = new DocxSourceWorkerClient(worker);
  await client.openSource({ bytes, collaboration: { clientId, initialUpdate: state } });
  const engine = worker.sessions[0]!;
  const story = engine.geometryReader.storyIds().find(id => id.startsWith('body') && engine.paragraphs(id).length > 0)!;
  const at = { story, paraId: engine.paragraphs(story)[0]!.paraId, offset: 2 };
  const initial = await client.commandInit({ session: `replica-${clientId}`, incarnation: 1, epoch: 1,
    readOnly: false, selection: { anchor: at, focus: at },
    fonts: [new Uint8Array(readFileSync('crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf'))],
    layoutInput: JSON.stringify({ bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
      measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' }, fontChains: { 'liberation sans|0|0': [0] } }, renderEnv: {} }),
    layoutWithRegions: true, layoutRevision: 1, extras: '{}',
  });
  const session = createDocxWorkerEditSession({ source: bytes,
    connection: await createDocxCommandConnection(client, initial),
    echo: { paint() {}, drop() {}, present() {} }, maxRecoveryAttempts: 0,
    recovery: { reopen: () => Promise.reject(new Error('Unexpected reopen')) },
  });
  const applied = async (ack: Promise<{ status: string }>) => expect(await ack).toMatchObject({ status: 'applied' });
  return {
    client, engine, session, at, applied,
    type: async () => {
      for (const story of Object.values(STORIES)) {
        const caret = { story, paraId: engine.paragraphs(story)[0]!.paraId, offset: 0 };
        await applied(session.submit('insertText', { text: 'Typed ', selection: { anchor: caret, focus: caret } }).ack);
      }
    },
    setWidth: () => applied(session.submit('applyEdits', { request: { expectVersion: engine.proposalEngine.version(),
      steps: [{ op: 'setSectionProperties', section: 'final', properties: { pageWidth: 15000 } }] } }).ack),
    setUp: {
      dialog: () => applied(session.submit('setSectionProperties', { section: 'final', patch: { pageWidth: 15000 }, expectVersion: engine.proposalEngine.version() }).ack),
      ruler: () => applied(session.submit('setSectionMargins', { section: 'final', margins: { marginLeft: 2000 }, expectVersion: engine.proposalEngine.version() }).ack),
      program: () => applied(session.submit('applyEdits', { request: { expectVersion: engine.proposalEngine.version(),
        steps: [{ op: 'setSectionProperties', section: 'final', properties: { pageWidth: 15000 } }] } }).ack),
    },
    insert: (story: string, text: string) => {
      const caret = { story, paraId: engine.paragraphs(story)[0]!.paraId, offset: 0 };
      return applied(session.submit('insertText', { text, selection: { anchor: caret, focus: caret } }).ack);
    },
    command: (kind: string, payload: object) => applied(session.submit(kind as 'undo', { ...payload, expectVersion: engine.proposalEngine.version() } as never).ack),
    saved: async (host?: Document, stories?: string[]) => (await client.save({ comments: [], host, stories })).bytes as ArrayBuffer,
    files: async () => unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes)),
    footnote: () => applied(session.submit('insertFootnote', { selection: { anchor: at, focus: at } }).ack),
    removeHeader: () => applied(session.submit('removePart', { kind: 'header', variant: 'default', section: 'final', page: 0, expectVersion: engine.proposalEngine.version() }).ack),
    paragraph: (words: string) => engine.paragraphs('body').find(({ text }) => text === words)!.paraId,
    undo: () => applied(session.submit('undo', {}).ack),
    redo: () => applied(session.submit('redo', {}).ack),
    removeNote: (kind: 'footnote' | 'endnote', noteId = 1) => applied(session.submit('removePart', { kind, section: 'final', page: 0, noteId, expectVersion: engine.proposalEngine.version() }).ack),
    parts: async () => {
      const files = unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes));
      return Object.fromEntries(Object.keys(STORIES).map(name => [name, new TextDecoder().decode(files[`word/${name}.xml`]!)]));
    },
    save: async () => {
      const files = unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes));
      const read = (path: string) => new TextDecoder().decode(files[path]!);
      return { xml: read('word/document.xml'), texts: Object.keys(STORIES).map(name => Array.from(read(`word/${name}.xml`).matchAll(/<w:t\b[^>]*>([^<]*)/g), ([, words]) => words).join('').trim()) };
    },
  };
}

const TYPED = ['Typed Header', 'Typed Footer', 'Typed Footnote', 'Typed Endnote'];

for (const order of ['before', 'after']) test(`text_typed_${order}_page_setup_by_a_program_is_in_every_saved_file`, async () => {
  const page = await open();
  try {
    if (order === 'before') await page.type();
    await page.setWidth();
    if (order === 'after') await page.type();
    for (let save = 0; save < 2; save += 1) {
      const { xml, texts } = await page.save();
      expect(texts).toEqual(TYPED);
      expect(xml).toMatch(/r:id="header1"[\s\S]*r:id="footer1"[\s\S]*w:w="15000"/);
    }
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('a_shared_document_that_lists_only_the_page_setup_is_saved_with_its_notes_and_headers', async () => {
  const other = await createYrsSession({ clientId: 9290 });
  try {
    other.openDocx(documentBytes(), true);
    other.setSectionProperties('final', { pageWidth: 15000 });
    const page = await open(other.encodeState().slice());
    try {
      expect((await page.save()).texts).toEqual(['Header', 'Footer', 'Footnote', 'Endnote']);
      await page.type();
      expect((await page.save()).texts).toEqual(TYPED);
    } finally { page.session.dispose(); }
  } finally { other.destroy(); }
}, TIMEOUT);

test('a_section_break_after_page_setup_by_a_program_keeps_the_new_width_in_both_sections', async () => {
  const page = await open();
  try {
    await page.setWidth();
    await page.applied(page.session.submit('insertSectionBreak', { type: 'nextPage', selection: { anchor: page.at, focus: page.at } }).ack);
    expect((await page.save()).xml.match(/<w:pgSz[^>]*w:w="(\d+)"/g)?.map(tag => /w:w="(\d+)"/.exec(tag)![1])).toEqual(['15000', '15000']);
  } finally { page.session.dispose(); }
}, TIMEOUT);

for (const way of ['dialog', 'ruler', 'program'] as const) {
  test(`every_save_after_page_setup_starts_from_the_opened_file_by_the_${way}`, async () => {
    const page = await open();
    try {
      await page.insert('hf:footer1', 'Typed ');
      expect((await page.parts()).footer1).toContain('Typed ');
      await page.undo();
      await page.setUp[way]();
      expect((await page.parts()).footer1).not.toContain('Typed ');
    } finally { page.session.dispose(); }
  }, TIMEOUT);

  test(`a_footnote_removed_after_page_setup_by_the_${way}_stays_out_of_the_file`, async () => {
    const page = await open();
    try {
      await page.setUp[way]();
      await page.removeNote('footnote');
      for (let save = 0; save < 2; save += 1) expect((await page.parts()).footnotes).not.toContain('Footnote');
    } finally { page.session.dispose(); }
  }, TIMEOUT);
}

test('a_new_picture_is_in_every_file_saved_after_page_setup_by_the_dialog', async () => {
  const page = await open();
  try {
    await page.applied(page.session.submit('insertImage', { image: { src: `data:image/png;base64,${PIXEL}`, width: 20, height: 20 }, selection: { anchor: page.at, focus: page.at } } as never).ack);
    await page.setUp.dialog();
    for (let save = 0; save < 3; save += 1) {
      const files = await page.files(), read = (path: string) => new TextDecoder().decode(files[path]!);
      const id = /r:embed="([^"]*)"/.exec(read('word/document.xml'))?.[1];
      const tag = read('word/_rels/document.xml.rels').match(/<Relationship\b[^>]*>/g)?.find(entry => entry.includes(`Id="${id}"`));
      expect(Object.keys(files)).toContain(`word/${/Target="([^"]*)"/.exec(tag ?? '')?.[1]}`);
    }
  } finally { page.session.dispose(); }
}, TIMEOUT);

const WATERMARK = { kind: 'text', text: 'DRAFT', font: 'Calibri', color: '#C0C0C0', semitransparent: true, layout: 'diagonal' };

/** The headers the main document names, by section and type, and the parts they lead to. */
function namedHeaders(files: Record<string, Uint8Array>) {
  const read = (path: string) => new TextDecoder().decode(files[path]!);
  const targets = new Map(Array.from(read('word/_rels/document.xml.rels').matchAll(/<Relationship\b[^>]*>/g), ([tag]) => [/\bId="([^"]*)"/.exec(tag)![1], /Target="([^"]*)"/.exec(tag)![1]]));
  return Array.from(read('word/document.xml').matchAll(/<w:headerReference\b[^>]*>/g), ([tag]) => {
    const target = targets.get(/r:id="([^"]*)"/.exec(tag)![1])!.replace(/^\.\//, '');
    return { type: /w:type="([^"]*)"/.exec(tag)![1], target, xml: read(`word/${target}`) };
  });
}

for (const [shape, name] of [[{ firstPage: 'only' }, 'a_header_of_the_first_page_only'], [{ inherited: true }, 'a_header_the_last_section_inherits']] as const) {
  for (const way of ['dialog', 'ruler'] as const) test(`a_watermark_after_page_setup_by_the_${way}_is_in_the_file_beside_${name}`, async () => {
    const page = await open(undefined, documentBytes(shape));
    try {
      await page.setUp[way]();
      await page.command('setWatermark', { watermark: WATERMARK });
      for (let save = 0; save < 2; save += 1) {
        const headers = namedHeaders(await page.files());
        expect(headers.some(({ xml }) => xml.includes('DRAFT'))).toBe(true);
        expect(headers.some(({ xml }) => xml.includes('Header'))).toBe(true);
        for (const type of ['first', 'default']) for (const other of headers) if (other.type !== type) {
          expect(headers.filter(header => header.type === type).map(({ target }) => target)).not.toContain(other.target);
        }
      }
    } finally { page.session.dispose(); }
  }, TIMEOUT);
}

for (const kind of ['footnote', 'endnote'] as const) test(`the_last_${kind}_removed_after_a_save_is_not_in_the_next_file`, async () => {
  const page = await open(undefined, documentBytes({ bareNotes: true }));
  const words = async () => (await page.parts())[`${kind}s`]!.replace(/<[^>]*>/g, '');
  const name = kind === 'footnote' ? 'Footnote' : 'Endnote';
  try {
    await page.setUp.dialog();
    await page.removeNote(kind, 1);
    expect(await words()).toBe(`Second ${name}`);
    await page.removeNote(kind, 2);
    expect(await words()).toBe('');
    await page.undo();
    expect(await words()).toBe(`Second ${name}`);
  } finally { page.session.dispose(); }
}, TIMEOUT);

for (const way of ['typing', 'dialog'] as const) test(`created_lists_keep_their_numbers_in_every_file_after_${way}`, async () => {
  const page = await open(undefined, documentBytes({ lines: 24 }));
  const toggle = async (line: number) => {
    const at = { story: 'body', paraId: page.paragraph(`Line ${line}`), offset: 0 };
    await page.applied(page.session.submit('toggleList', { kind: line % 4 ? 'bullet' : 'numbered', selection: { anchor: at, focus: at } } as never).ack);
  };
  const numbers = async () => {
    const files = await page.files(), read = (path: string) => new TextDecoder().decode(files[path]!);
    const defined = new Set(Array.from(read('word/numbering.xml').matchAll(/<w:num\b[^>]*w:numId="(\d+)"/g), ([, id]) => id));
    return Object.fromEntries(Array.from(read('word/document.xml').matchAll(/<w:p\b[\s\S]*?<\/w:p>/g), ([xml]) => [/>(Line \d+)</.exec(xml)?.[1], /<w:numId w:val="(\d+)"/.exec(xml)?.[1]] as const)
      .filter(([line, id]) => line && id).map(([line, id]) => [line!, defined.has(id!) ? id! : 'undefined']));
  };
  try {
    if (way === 'dialog') await page.setUp.dialog();
    await toggle(0);
    await toggle(2);
    const first = await numbers();
    expect(Object.keys(first)).toEqual(['Line 0', 'Line 2']);
    await toggle(0);
    expect(await numbers()).toEqual({ 'Line 2': first['Line 2']! });
    for (let line = 4; line < 24; line += 2) await toggle(line);
    const many = await numbers();
    expect(many['Line 2']).toBe(first['Line 2']!);
    expect(Object.values(many)).not.toContain('undefined');
    await page.insert('body', 'x');
    expect(await numbers()).toEqual(many);
  } finally { page.session.dispose(); }
}, TIMEOUT);

for (const way of ['dialog', 'ruler', 'program'] as const) {
  test(`a_header_removed_after_page_setup_by_the_${way}_is_named_in_no_later_file`, async () => {
    const page = await open(undefined, documentBytes({ firstPage: 'own' }));
    try {
      await page.setUp[way]();
      await page.removeHeader();
      for (let save = 0; save < 2; save += 1) {
        await page.insert('body', 'x');
        expect(namedHeaders(await page.files()).map(({ target }) => target)).toEqual(['header2.xml']);
      }
    } finally { page.session.dispose(); }
  }, TIMEOUT);

  test(`a_file_without_headers_takes_a_watermark_after_page_setup_by_the_${way}`, async () => {
    const page = await open(undefined, documentBytes({ plain: true }));
    try {
      await page.setUp[way]();
      await page.command('setWatermark', { watermark: WATERMARK });
      for (let save = 0; save < 2; save += 1) {
        const files = await page.files(), headers = namedHeaders(files);
        expect(headers.length).toBeGreaterThan(0);
        for (const { xml } of headers) expect(xml).toContain('DRAFT');
        expect(new TextDecoder().decode(files['word/_rels/document.xml.rels']!)).toContain('https://example.com/header1.xml');
      }
    } finally { page.session.dispose(); }
  }, TIMEOUT);
}

for (const kind of ['footnote', 'endnote'] as const) test(`a_file_whose_last_${kind}_was_removed_opens_again${kind === 'footnote' ? '_and_takes_a_new_one' : ''}`, async () => {
  const page = await open(undefined, documentBytes({ bareNotes: true }));
  let emptied: ReturnType<typeof documentBytes>;
  try {
    await page.setUp.dialog();
    await page.removeNote(kind, 1);
    await page.removeNote(kind, 2);
    emptied = new Uint8Array((await page.saved()).slice(0));
  } finally { page.session.dispose(); }
  const again = await open(undefined, emptied);
  try {
    if (kind === 'footnote') {
      const before = new Set(again.engine.geometryReader.storyIds());
      await again.footnote();
      await again.insert(again.engine.geometryReader.storyIds().find(id => !before.has(id))!, 'New words');
    }
    const part = (await again.parts())[`${kind}s`]!;
    expect(part.replace(/<[^>]*>/g, '').trim()).toBe(kind === 'footnote' ? 'New words' : '');
    expect(part.match(/w:type="(?:separator|continuationSeparator)"/g)).toHaveLength(2);
  } finally { again.session.dispose(); }
}, TIMEOUT);

for (const way of ['dialog', 'program'] as const) {
  test(`a_watermark_after_the_default_header_was_removed_leaves_the_other_one_after_page_setup_by_the_${way}`, async () => {
    const page = await open(undefined, documentBytes({ firstPage: 'own', spelling: 'dotted' }));
    try {
      await page.setUp[way]();
      await page.removeHeader();
      await page.command('setWatermark', { watermark: WATERMARK });
      for (let save = 0; save < 2; save += 1) {
        const headers = namedHeaders(await page.files());
        expect(headers.some(({ xml }) => xml.includes('First'))).toBe(true);
        expect(headers.some(({ xml }) => xml.includes('DRAFT'))).toBe(true);
      }
    } finally { page.session.dispose(); }
  }, TIMEOUT);

  for (const spelling of [undefined, 'single quotes'] as const) test(`a_watermark_in_place_of_a_removed_one_is_the_only_one_after_page_setup_by_the_${way}${spelling ? '_with_ids_in_single_quotes' : ''}`, async () => {
    const page = await open(undefined, documentBytes({ marked: true, spelling }));
    try {
      await page.setUp[way]();
      await page.removeHeader();
      await page.command('setWatermark', { watermark: WATERMARK });
      const saved = new Uint8Array(await page.saved()), files = unzipContainer(saved);
      const ids = Array.from(new TextDecoder().decode(files['word/_rels/document.xml.rels']!).matchAll(/\bId\s*=\s*["']([^"']*)["']/g), ([, id]) => id);
      expect(new Set(ids).size).toBe(ids.length);
      const again = await createYrsSession({ clientId: 9292 });
      try {
        expect(getDocumentWatermark(again.openDocx(saved, true).document)).toMatchObject({ kind: 'text', text: 'DRAFT' });
      } finally { again.destroy(); }
    } finally { page.session.dispose(); }
  }, TIMEOUT);
}

/** `bytes` with the main document and its parts in another folder, named from the root of the package or not. */
function moved(bytes: Uint8Array, fromRoot: boolean) {
  const at = (name: string) => name.replace('word/document.xml', 'other/main.xml').replace('word/_rels/document.xml.rels', 'other/_rels/main.xml.rels').replace(/^word\//, 'other/');
  return new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(unzipContainer(bytes)).map(([name, part]) => {
    const xml = new TextDecoder().decode(part);
    return [at(name), toBytes(name === '[Content_Types].xml' ? xml.replaceAll('/word/document.xml', '/other/main.xml').replaceAll('/word/', '/other/') : name === '_rels/.rels' ? xml.replace('word/document.xml', 'other/main.xml') : fromRoot && name === 'word/_rels/document.xml.rels' ? xml.replaceAll('Target="', 'Target="/other/') : xml)];
  }))));
}

for (const fromRoot of [false, true]) test(`a_watermark_after_page_setup_leaves_the_first_page_header_of_a_file_with_its_main_part_elsewhere${fromRoot ? '_named_from_the_root' : ''}`, async () => {
  const page = await open(undefined, moved(documentBytes({ firstPage: 'only' }), fromRoot));
  try {
    await page.setUp.dialog();
    await page.command('setWatermark', { watermark: WATERMARK });
    for (let save = 0; save < 2; save += 1) {
      const files = await page.files(), headers = Object.entries(files).filter(([name]) => /^other\/header\d*\.xml$/.test(name)).map(([, part]) => new TextDecoder().decode(part));
      expect(headers.some(xml => xml.includes('Header'))).toBe(true);
      expect(headers.some(xml => xml.includes('DRAFT'))).toBe(true);
    }
  } finally { page.session.dispose(); }
}, TIMEOUT);

const ADDED = 'Added words';
const MERGE = { lane: 'collab', fence: true } as const;

for (const kind of ['header', 'footer', 'footnote'] as const) for (const who of ['one_person', 'another_person', 'one_person_and_page_setup_by_a_program'] as const) {
  test(`every_save_holds_the_${kind}_the_document_has_then_after_edits_of_${who}`, async () => {
    const bytes = documentBytes({ bare: true }), shared = await createYrsSession({ clientId: 9294 });
    shared.openDocx(bytes, true);
    const state = who === 'another_person' ? shared.encodeState().slice() : undefined;
    const writer = await open(state, bytes), saver = state ? await open(state, bytes, 9295) : writer;
    const sync = async () => {
      if (saver === writer) return;
      const { status } = await saver.session.submit('applyRemoteUpdate', { update: writer.engine.encodeStateAsUpdate().slice().buffer }, MERGE).ack;
      expect(['applied', 'noop']).toContain(status);
    };
    /** The parts of the next file that hold the words, its header, footer and note parts, and the lists that name one. */
    const file = async () => {
      await sync();
      const files = Object.entries(await saver.files());
      const part = /(?:header|footer|footnotes|endnotes)[^/"]*\.xml/, read = (bytes: Uint8Array) => new TextDecoder().decode(bytes);
      return {
        holding: files.filter(([, bytes]) => read(bytes).includes(ADDED)).map(([name]) => name),
        parts: files.map(([name]) => name).filter(name => part.test(name)),
        named: files.filter(([name, bytes]) => /(?:\.rels|\[Content_Types\]\.xml)$/.test(name) && part.test(read(bytes))).map(([name]) => name),
      };
    };
    try {
      const before = new Set(writer.engine.geometryReader.storyIds());
      if (kind === 'footnote') await writer.footnote();
      else await writer.command('ensurePart', { kind, section: 'final', page: 0 });
      const story = writer.engine.geometryReader.storyIds().find(id => !before.has(id))!;
      if (who.endsWith('program')) await writer.setUp.program();
      await writer.insert(story, ADDED);
      expect((await file()).holding).toHaveLength(1);
      let steps = 0;
      for (; steps < 6 && writer.engine.geometryReader.storyIds().includes(story); steps += 1) await writer.undo();
      for (let save = 0; save < 2; save += 1) expect(await file()).toEqual({ holding: [], parts: [], named: [] });
      for (; steps > 0; steps -= 1) await writer.redo();
      expect((await file()).holding).toHaveLength(1);
    } finally { writer.session.dispose(); if (saver !== writer) saver.session.dispose(); shared.destroy(); }
  }, TIMEOUT);
}

test('every_save_with_the_whole_document_of_an_app_starts_from_the_opened_file', async () => {
  const bytes = documentBytes(), other = await createYrsSession({ clientId: 9291 }), page = await open(undefined, bytes);
  try {
    const host = hostSaveMetadata(other.openDocx(bytes, true).document);
    host.package.document.finalSectionProperties = { ...host.package.document.finalSectionProperties, pageWidth: 15000 };
    const header = async () => new TextDecoder().decode(unzipContainer(new Uint8Array(await page.saved(host)))['word/header1.xml']!);
    await page.insert('hf:header1', ADDED);
    expect(await header()).toContain(ADDED);
    await page.undo();
    for (let save = 0; save < 2; save += 1) expect(await header()).not.toContain(ADDED);
  } finally { page.session.dispose(); other.destroy(); }
}, TIMEOUT);

for (const clientId of [9280, 9299]) test(`every_save_holds_a_header_of_the_first_section_after_page_setup_by_colleague_${clientId}_at_the_same_time`, async () => {
  const bytes = documentBytes({ bare: true }), page = await open(undefined, bytes), colleague = await createResidentEngineSession(undefined, clientId);
  try {
    await page.applied(page.session.submit('insertSectionBreak', { type: 'nextPage', selection: { anchor: page.at, focus: page.at } }).ack);
    colleague.openSourceDocx(bytes.slice(), { state: page.engine.encodeState() });
    const before = new Set(page.engine.geometryReader.storyIds());
    await page.command('ensurePart', { kind: 'header', section: page.engine.paragraphs('body')[0]!.paraId, page: 0 });
    const story = page.engine.geometryReader.storyIds().find(id => !before.has(id))!;
    await page.insert(story, ADDED);
    const holding = async () => {
      const files = await page.files(), read = (name: string) => new TextDecoder().decode(files[name]!);
      const id = /<w:headerReference\b[^>]*r:id="([^"]*)"/.exec(read('word/document.xml'))?.[1];
      const target = new RegExp(`<Relationship\\b[^>]*Id="${id}"[^>]*>`).exec(read('word/_rels/document.xml.rels'))?.[0].match(/Target="([^"]*)"/)?.[1];
      return target !== undefined && read(`word/${target}`).includes(ADDED);
    };
    expect(await holding()).toBe(true);
    const document = colleague.propertyDocument(), { document: body } = document.package;
    colleague.setPropertyDocument({ ...document, package: { ...document.package, document: { ...body, finalSectionProperties: { ...body.finalSectionProperties, pageWidth: 10000 } } } });
    await page.applied(page.session.submit('applyRemoteUpdate', { update: colleague.encodeStateAsUpdate().slice().buffer }, MERGE).ack);
    expect(page.engine.geometryReader.storyIds()).toContain(story);
    for (let save = 0; save < 2; save += 1) expect(await holding()).toBe(true);
  } finally { page.session.dispose(); colleague.destroy(); }
}, TIMEOUT);

test('an_app_whose_document_names_a_header_without_its_relationship_keeps_the_words_typed_into_it', async () => {
  const bytes = documentBytes(), other = await createYrsSession({ clientId: 9291 }), page = await open(undefined, bytes);
  try {
    const host = hostSaveMetadata(other.openDocx(bytes, true).document);
    delete host.package.relationships;
    const header = async (named?: Document) => new TextDecoder().decode(unzipContainer(new Uint8Array(await page.saved(named)))['word/header1.xml']!);
    await page.insert('hf:header1', ADDED);
    expect(await header()).toContain(ADDED);
    for (let save = 0; save < 2; save += 1) expect(await header(host)).toContain(ADDED);
  } finally { page.session.dispose(); other.destroy(); }
}, TIMEOUT);

test('citation_data_stays_when_an_app_names_a_part_of_the_document_in_one_save_only', async () => {
  // Data comes back only into a paragraph whose neighbours are known by their IDs too.
  const bytes = documentBytes({ cited: true, lines: 0 }), other = await createYrsSession({ clientId: 9291 }), page = await open(undefined, bytes);
  try {
    const host = hostSaveMetadata(other.openDocx(bytes, true).document);
    delete host.package.headers;
    const held: number[] = [];
    for (const named of [undefined, host, undefined, undefined]) {
      await page.insert('body', 'x');
      const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(await page.saved(named)))['word/document.xml']!);
      held.push(xml.split(CITATION_DATA).length - 1);
    }
    expect(held).toEqual([2, 2, 2, 2]);
  } finally { page.session.dispose(); other.destroy(); }
}, TIMEOUT);

for (const saved of [true, false]) test(`citation_data_behind_a_new_line_stays_in_the_file_after_page_setup_${saved ? 'and_a_save_before_it' : 'without_a_save_before_it'}`, async () => {
  const page = await open(undefined, documentBytes({ cited: true, lines: 0 }));
  try {
    await page.applied(page.session.submit('paragraphBreak', { selection: { anchor: page.at, focus: page.at } }).ack);
    if (saved) await page.saved();
    await page.setUp.dialog();
    const held: number[] = [];
    for (let save = 0; save < 2; save += 1) held.push((await page.save()).xml.split(CITATION_DATA).length - 1);
    expect(held).toEqual([2, 2]);
  } finally { page.session.dispose(); }
}, TIMEOUT);

const UNKNOWN = '<w:textDirection w:val="tbRl"/>';
for (const [step, setting] of [['a_header', '<w:noEndnote/>'], ['a_table', UNKNOWN]] as const) test(`citation_data_stays_when_${step}_is_added_to_a_document_with_an_unknown_setting`, async () => {
  const page = await open(undefined, documentBytes({ bare: true, cited: 'third', lines: 0, last: setting }));
  const held = async () => { const { xml } = await page.save(); return [xml.split(CITATION_DATA).length - 1, step === 'a_header' || xml.includes(setting)]; };
  try {
    if (step === 'a_table') await page.setUp.dialog();
    else await page.insert('body', 'x');
    expect(await held()).toEqual([2, true]);
    if (step === 'a_table') await page.applied(page.session.submit('insertTable', { rows: 2, columns: 2, selection: { anchor: page.at, focus: page.at } }).ack);
    else await page.command('ensurePart', { kind: 'header', section: 'final', page: 0 });
    for (let save = 0; save < 2; save += 1) expect(await held()).toEqual([2, true]);
  } finally { page.session.dispose(); }
}, TIMEOUT);

for (const [name, kind, payload] of [['a_header', 'ensurePart', { kind: 'header', section: 'final', page: 0 }], ['columns', 'setSectionProperties', { section: 'final', patch: { columnCount: 2, columnSpace: 720 } }]] as const) for (const [text, signs] of [['a_text_with_one', 'ab#cd'], ['a_text_without_one', 'abcd']] as const) test(`a_page_break_deleted_from_a_content_control_of_${text}_stays_deleted_beside_${name}`, async () => {
  const run = (words: string) => `<w:r><w:t>${words}</w:t></w:r>`, line = (id: number, inner: string) => `<w:p w14:paraId="0000000${id}">${inner}</w:p>`, pageBreak = '<w:r><w:br w:type="page"/></w:r>';
  const files = unzipContainer(documentBytes({ bare: true })), xml = new TextDecoder().decode(files['word/document.xml']);
  files['word/document.xml'] = toBytes(xml.replace(/<w:body>.*?(?=<w:sectPr)/s, `<w:body>${line(1, signs.split('#').map(run).join(pageBreak))}<w:sdt><w:sdtContent>${line(2, run('One') + pageBreak)}${line(3, run('Two'))}</w:sdtContent></w:sdt>${line(4, run('Next'))}`));
  const page = await open(undefined, new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(files)))));
  try {
    const story = page.engine.geometryReader.storyIds().find(id => page.engine.paragraphs(id)[0]?.text === 'One')!, at = { paraId: page.engine.paragraphs(story)[1]!.paraId, offset: 0 };
    page.engine.deleteRange({ story, start: at, end: { ...at, offset: 1 } });
    await page.command(kind, payload);
    expect(Array.from((await page.save()).xml.matchAll(/<w:t[ >][^<]*<|<w:br w:type="page"\/>/g), ([sign]) => sign.startsWith('<w:br') ? '#' : sign.replace(/^[^>]*>|<$/g, '')).join('')).toBe(`${signs}OneTwoNext`);
  } finally { page.session.dispose(); }
}, TIMEOUT);

for (const [name, kind, payload] of [['a_header', 'ensurePart', { kind: 'header', section: 'final', page: 0 }], ['columns', 'setSectionProperties', { section: 'final', patch: { columnCount: 2, columnSpace: 720 } }]] as const) test(`somebody_who_opened_another_version_keeps_the_lines_nobody_edited_beside_${name}`, async () => {
  const run = (words: string) => `<w:r><w:t>${words}</w:t></w:r>`, line = (id: number, inner: string) => `<w:p w14:paraId="0000000${id}" w:rsidR="00AB12CD">${inner}</w:p>`, pageBreak = '<w:r><w:br w:type="page"/></w:r>';
  const files = unzipContainer(documentBytes({ bare: true })), xml = new TextDecoder().decode(files['word/document.xml']);
  const lines = [line(1, run('cat') + pageBreak + run('dog')), line(2, run('one')), line(3, run('ab') + pageBreak + run('cd')), line(4, run('two'))];
  const version = (...more: string[]) => new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries({ ...files, 'word/document.xml': toBytes(xml.replace(/<w:body>.*?(?=<w:sectPr)/s, `<w:body>${[...lines, ...more].join('')}`)) }))));
  const host = await open(undefined, version());
  try {
    const at = { paraId: host.engine.paragraphs('body')[3]!.paraId, offset: 0 };
    host.engine.deleteRange({ story: 'body', start: at, end: { ...at, offset: 1 } });
    const guest = await open(host.engine.encodeState().slice(), version(line(5, run('more'))), 9294);
    try {
      await guest.command(kind, payload);
      const saved = (await guest.save()).xml;
      expect([lines[0]!, lines[1]!, lines[3]!].map(line => saved.includes(line))).toEqual([true, true, true]);
      expect(saved.match(/<w:br w:type="page"\/>/g)).toHaveLength(1);
    } finally { guest.session.dispose(); }
  } finally { host.session.dispose(); }
}, TIMEOUT);

for (const beside of ['a_header', 'columns', 'a_header_taken_back', 'columns_taken_back', 'nothing'] as const) for (const held of ['in_a_line_made_bold', ...(beside === 'nothing' ? [] : ['in_a_tracked_change', 'in_a_tracked_change_of_a_line_made_bold'])]) test(`somebody_who_opened_another_version_keeps_the_break_${held}_when_another_one_was_deleted_beside_${beside}`, async () => {
  const run = (words: string) => `<w:r><w:t>${words}</w:t></w:r>`, line = (id: number, inner: string) => `<w:p w14:paraId="0000000${id}">${inner}</w:p>`, pageBreak = '<w:r><w:br w:type="page"/></w:r>';
  const link = `<w:hyperlink w:anchor="here">${run('Go')}<w:fldSimple w:instr=" PAGE ">${run('1')}</w:fldSimple></w:hyperlink>`, bold = held.endsWith('made_bold'), tracked = held.startsWith('in_a_tracked_change');
  const files = unzipContainer(documentBytes({ bare: true })), xml = new TextDecoder().decode(files['word/document.xml']);
  const lines = [line(1, !tracked ? link + pageBreak : `${link}<w:ins w:id="7" w:author="A">${pageBreak}</w:ins>`), line(2, run('Next')), line(3, run('ab') + pageBreak), line(4, run('two'))];
  const version = (...more: string[]) => new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries({ ...files, 'word/document.xml': toBytes(xml.replace(/<w:body>.*?(?=<w:sectPr)/s, `<w:body>${[...lines, ...more].join('')}`)) }))));
  const host = await open(undefined, version());
  try {
    const last = { paraId: host.engine.paragraphs('body')[3]!.paraId, offset: 0 };
    host.engine.deleteRange({ story: 'body', start: last, end: { ...last, offset: 1 } });
    const guest = await open(host.engine.encodeState().slice(), version(line(5, run('more'))), 9294);
    try {
      const first = { story: 'body', paraId: guest.engine.paragraphs('body')[0]!.paraId, offset: 0 };
      if (bold) await guest.applied(guest.session.submit('toggleMark', { mark: { type: 'bold' }, selection: { anchor: first, focus: { ...first, offset: 2 } } }).ack);
      if (beside.startsWith('a_header')) await guest.command('ensurePart', { kind: 'header', section: 'final', page: 0 });
      if (beside.startsWith('columns')) await guest.command('setSectionProperties', { section: 'final', patch: { columnCount: 2, columnSpace: 720 } });
      if (beside.endsWith('taken_back')) { await guest.save(); await guest.undo(); }
      const saved = (await guest.save()).xml;
      expect(saved.match(/<w:br w:type="page"\/>/g)).toHaveLength(1);
      expect(saved.slice(0, saved.indexOf('Next'))).toContain('<w:br w:type="page"/>');
      if (bold && beside !== 'nothing') expect(saved.slice(0, saved.indexOf('Next'))).toContain('<w:b/>');
    } finally { guest.session.dispose(); }
  } finally { host.session.dispose(); }
}, TIMEOUT);

for (const story of ['header1', 'footnotes'] as const) test(`the_text_nobody_edited_stays_in_every_file_after_a_word_in_the_${story}_was_made_bold_and_the_page_made_wider`, async () => {
  const word = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`, line = (id: number, inner: string) => `<w:p w14:paraId="0000000${id}">${inner}</w:p>`;
  const text = line(7, `${word('Text')}<w:smartTag w:uri="urn:schemas-microsoft-com:office:smarttags" w:element="date">${word('today')}</w:smartTag>`);
  const files = unzipContainer(documentBytes()), part = (name: string, change: (xml: string) => string) => { files[`word/${name}.xml`] = toBytes(change(new TextDecoder().decode(files[`word/${name}.xml`]!))); };
  part('document', xml => xml.replace('<w:body>', `<w:body>${text}`));
  // The model does not hold this element, so the line takes its formatting only by being written anew.
  part(story, xml => xml.replace('>', ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">')
    .replace(story === 'header1' ? '</w:hdr>' : '</w:footnote></w:footnotes>', end => `${line(8, `<w:customXml w:element="a">${word('words')}</w:customXml>`)}${end}`));
  const page = await open(undefined, new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(files)))));
  try {
    const first = { story: STORIES[story], paraId: page.engine.paragraphs(STORIES[story]).at(-1)!.paraId, offset: 0 };
    await page.applied(page.session.submit('toggleMark', { mark: { type: 'bold' }, selection: { anchor: first, focus: { ...first, offset: 5 } } }).ack);
    for (const [patch, written] of [[{ pageWidth: 15000 }, 'w:w="15000"'], [{ columnCount: 2, columnSpace: 720 }, 'w:num="2"']] as const) {
      await page.command('setSectionProperties', { section: 'final', patch });
      const saved = await page.files(), xml = (name: string) => new TextDecoder().decode(saved[`word/${name}.xml`]!);
      expect(xml(story)).toMatch(/<w:b\/>(?:(?!<w:p[ >])[\s\S])*<w:t[^>]*>words/);
      expect(xml('document')).toContain(written);
      expect(xml('document')).toContain(text);
    }
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('a_deleted_page_break_is_the_one_that_goes_beside_a_link_made_bold', async () => {
  const run = (words: string) => `<w:r><w:t>${words}</w:t></w:r>`, line = (id: number, inner: string) => `<w:p w14:paraId="0000000${id}">${inner}</w:p>`, pageBreak = '<w:r><w:br w:type="page"/></w:r>';
  const link = `<w:hyperlink w:anchor="here">${run('Go')}<w:fldSimple w:instr=" PAGE ">${run('1')}</w:fldSimple></w:hyperlink>`;
  const files = unzipContainer(documentBytes({ bare: true })), xml = new TextDecoder().decode(files['word/document.xml']);
  files['word/document.xml'] = toBytes(xml.replace(/<w:body>.*?(?=<w:sectPr)/s, `<w:body>${line(1, run('ab') + pageBreak)}${line(2, run('Mid'))}${line(3, link + pageBreak + run('dog'))}${line(4, run('Next'))}`));
  const page = await open(undefined, new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(files)))));
  const at = (line: number, to = 0) => { const caret = { story: 'body', paraId: page.engine.paragraphs('body')[line]!.paraId, offset: 0 }; return { anchor: caret, focus: { ...caret, offset: to } }; };
  try {
    await page.applied(page.session.submit('toggleMark', { mark: { type: 'bold' }, selection: at(2, 2) }).ack);
    await page.command('ensurePart', { kind: 'header', section: 'final', page: 0 });
    await page.applied(page.session.submit('deleteForward', { selection: at(1) }).ack);
    const saved = (await page.save()).xml, breaks = Array.from(saved.matchAll(/<w:t[ >][^<]*<|<w:br w:type="page"\/>/g), ([sign]) => sign.startsWith('<w:br') ? '#' : sign.replace(/^[^>]*>|<$/g, ''));
    expect(breaks.join('')).toBe('abMidGo1#dogNext');
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('citation_data_an_earlier_save_wrote_stays_when_a_line_joins_a_table_of_contents', async () => {
  const page = await open(undefined, documentBytes({ bare: true, cited: 'third', contents: true, lines: 2 }));
  const at = (line: number, end = true) => { const { paraId, text } = page.engine.paragraphs('body')[line]!, caret = { story: 'body', paraId, offset: end ? text.length : 0 }; return { anchor: caret, focus: caret }; };
  const held = async () => (await page.save()).xml.split(CITATION_DATA).length - 1;
  try {
    await page.applied(page.session.submit('paragraphBreak', { selection: at(2) }).ack);
    expect(await held()).toBe(2);
    await page.setUp.dialog();
    await page.applied(page.session.submit('insertTable', { rows: 2, columns: 2, selection: at(9) }).ack);
    await page.applied(page.session.submit('deleteBackward', { selection: at(4, false) }).ack);
    for (let save = 0; save < 2; save += 1) expect(await held()).toBe(2);
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('the_first_file_with_a_header_holds_all_citation_data_of_two_joined_lines', async () => {
  // The last line has no Word ID.
  const page = await open(undefined, documentBytes({ bare: true, cited: 'twice' }));
  const press = (kind: 'paragraphBreak' | 'deleteBackward', line: number, offset: number) => {
    const caret = { story: 'body', paraId: page.engine.paragraphs('body')[line]!.paraId, offset };
    return page.applied(page.session.submit(kind, { selection: { anchor: caret, focus: caret } }).ack);
  };
  try {
    await press('deleteBackward', 1, 0);
    await page.command('ensurePart', { kind: 'header', section: 'final', page: 0 });
    await press('paragraphBreak', 0, 'Body'.length);
    expect((await page.save()).xml.split(CITATION_DATA).length - 1).toBe(4);
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('all_citation_data_of_two_joined_lines_stays_after_page_setup_is_undone', async () => {
  const page = await open(undefined, documentBytes({ bare: true, cited: 'twice', lines: 0 })), held: number[] = [];
  const at = (line: number) => { const caret = { story: 'body', paraId: page.engine.paragraphs('body')[line]!.paraId, offset: 0 }; return { anchor: caret, focus: caret }; };
  const save = async () => { held.push((await page.save()).xml.split(CITATION_DATA).length - 1); };
  try {
    await page.applied(page.session.submit('deleteBackward', { selection: at(2) }).ack);
    await page.setUp.dialog();
    await save();
    await page.undo();
    await page.applied(page.session.submit('insertTable', { rows: 2, columns: 2, selection: at(1) }).ack);
    await save();
    expect(held).toEqual([4, 4]);
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('a_list_created_before_page_setup_is_undone_is_defined_once_in_a_file_that_is_written_twice', async () => {
  const page = await open(undefined, documentBytes({ bare: true, cited: 'twice', lines: 0 }));
  const at = (line: number) => { const caret = { story: 'body', paraId: page.engine.paragraphs('body')[line]!.paraId, offset: 0 }; return { anchor: caret, focus: caret }; };
  const lists = async () => {
    const files = await page.files(), read = (path: string) => new TextDecoder().decode(files[path] ?? new Uint8Array()), xml = read('word/document.xml');
    return { data: xml.split(CITATION_DATA).length - 1, defined: Array.from(read('word/numbering.xml').matchAll(/<w:num\b[^>]*w:numId="(\d+)"/g), ([, id]) => id), kinds: read('word/numbering.xml').split('<w:abstractNum ').length - 1, used: [...new Set(Array.from(xml.matchAll(/<w:numId w:val="(\d+)"/g), ([, id]) => id))] };
  };
  try {
    await page.applied(page.session.submit('deleteBackward', { selection: at(2) }).ack);
    await page.setUp.dialog();
    await page.files();
    await page.undo();
    await page.applied(page.session.submit('toggleList', { kind: 'bullet', selection: at(0) } as never).ack);
    await page.applied(page.session.submit('insertTable', { rows: 2, columns: 2, selection: at(1) }).ack);
    const first = await lists();
    expect([first.data, first.defined.length, first.kinds, first.used]).toEqual([4, 1, 1, first.defined]);
    const { data: _, ...again } = await lists(), { data: __, ...before } = first;
    expect(again).toEqual(before);
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('citation_data_stays_when_a_header_that_got_a_link_is_removed', async () => {
  const page = await open(undefined, documentBytes({ cited: true, lines: 0 })), story = STORIES.header1;
  const held = async () => (await page.save()).xml.split(CITATION_DATA).length - 1;
  try {
    const { paraId } = page.engine.paragraphs(story)[0]!;
    await page.command('setHyperlink', { selection: { anchor: { story, paraId, offset: 0 }, focus: { story, paraId, offset: 6 } }, hyperlink: { href: 'https://example.com/linked' } });
    expect([await held(), Object.keys(await page.files()).includes('word/_rels/header1.xml.rels')]).toEqual([2, true]);
    await page.removeHeader();
    for (let save = 0; save < 2; save += 1) expect(await held()).toBe(2);
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('a_header_an_app_left_out_of_one_save_keeps_its_words_after_page_setup_by_a_program', async () => {
  const bytes = documentBytes(), other = await createYrsSession({ clientId: 9291 }), page = await open(undefined, bytes);
  try {
    const host = hostSaveMetadata(other.openDocx(bytes, true).document);
    delete host.package.headers;
    await page.saved(host);
    await page.insert('body', 'x');
    await page.setUp.program();
    for (let save = 0; save < 2; save += 1) {
      const files = unzipContainer(new Uint8Array(await page.saved(undefined, ['body'])));
      expect(new TextDecoder().decode(files['word/header1.xml']!)).toContain('Header');
    }
  } finally { page.session.dispose(); other.destroy(); }
}, TIMEOUT);

test('a_watermark_an_app_adds_after_page_setup_by_a_program_is_undone_is_in_the_file', async () => {
  const bytes = documentBytes(), other = await createYrsSession({ clientId: 9291 }), page = await open(undefined, bytes);
  try {
    const { document } = other.openDocx(bytes, true);
    await page.setUp.program();
    await page.saved();
    await page.undo();
    const host = hostSaveMetadata(setDocumentWatermark(document, { kind: 'text', text: 'Draft', font: 'Arial', color: '#c0c0c0', semitransparent: true, layout: 'diagonal' }));
    const files = unzipContainer(new Uint8Array(await page.saved(host)));
    expect(new TextDecoder().decode(files['word/header1.xml']!)).toContain('Draft');
  } finally { page.session.dispose(); other.destroy(); }
}, TIMEOUT);

const BESIDE_A_CITATION = {
  a_new_line: ['paragraphBreak', 'Body', 2],
  a_line_joined_to_the_one_before: ['deleteBackward', 'Between', 0],
} as const;
for (const [way, [kind, words, offset]] of Object.entries(BESIDE_A_CITATION)) test(`citation_data_stays_in_every_file_after_${way}_and_a_header_added_later`, async () => {
  const page = await open(undefined, documentBytes({ bare: true, cited: 'third', lines: 0 }));
  try {
    const caret = { story: 'body', paraId: page.paragraph(words), offset };
    await page.applied(page.session.submit(kind, { selection: { anchor: caret, focus: caret } }).ack);
    const held = [(await page.save()).xml.split(CITATION_DATA).length - 1];
    await page.command('ensurePart', { kind: 'header', section: 'final', page: 0 });
    for (let save = 0; save < 2; save += 1) held.push((await page.save()).xml.split(CITATION_DATA).length - 1);
    expect(held).toEqual([2, 2, 2]);
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('a_header_an_app_added_itself_stays_when_its_next_document_leaves_the_headers_out', async () => {
  const bytes = documentBytes({ bare: true }), other = await createYrsSession({ clientId: 9291 }), page = await open(undefined, bytes);
  try {
    const host = hostSaveMetadata(setDocumentWatermark(other.openDocx(bytes, true).document, { kind: 'text', text: 'Draft', font: 'Arial', color: '#c0c0c0', semitransparent: true, layout: 'diagonal' }));
    const marked = async (named: Document) => Object.entries(unzipContainer(new Uint8Array(await page.saved(named)))).some(([name, part]) => /header/.test(name) && new TextDecoder().decode(part).includes('Draft'));
    expect(await marked(host)).toBe(true);
    delete host.package.headers;
    for (let save = 0; save < 2; save += 1) expect(await marked(host)).toBe(true);
  } finally { page.session.dispose(); other.destroy(); }
}, TIMEOUT);

test('a_header_an_app_added_and_took_away_again_is_in_no_later_file', async () => {
  const bytes = documentBytes({ bare: true }), other = await createYrsSession({ clientId: 9291 }), page = await open(undefined, bytes);
  try {
    const { document } = other.openDocx(bytes, true), before = hostSaveMetadata(document);
    const added = hostSaveMetadata(setDocumentWatermark(document, { kind: 'text', text: 'Draft', font: 'Arial', color: '#c0c0c0', semitransparent: true, layout: 'diagonal' }));
    const headers = async (named: Document) => Object.keys(unzipContainer(new Uint8Array(await page.saved(named)))).filter(name => /header/.test(name)).length;
    expect(await headers(added)).toBeGreaterThan(0);
    for (let save = 0; save < 2; save += 1) expect(await headers(before)).toBe(0);
    expect(await headers(added)).toBeGreaterThan(0);
  } finally { page.session.dispose(); other.destroy(); }
}, TIMEOUT);

/** Deletes the last paragraph up to its end. */
const deleteLast = (page: Awaited<ReturnType<typeof open>>) => {
  const { paraId, length } = page.engine.geometryReader.paragraphSpans('body').at(-1)!;
  return page.applied(page.session.submit('deleteBackward', { selection: { anchor: { story: 'body', paraId, offset: 0 }, focus: { story: 'body', paraId, offset: length } } }).ack);
};

test('the_data_of_a_citation_stays_where_it_is_when_another_one_of_the_same_work_is_removed_and_brought_back', async () => {
  const page = await open(undefined, documentBytes({ bare: true, cited: 'twice', lines: 0 }));
  try {
    const cited = async () => (await page.save()).xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g)!.filter(line => line.includes('Doe')).map(line => line.split(CITATION_DATA).length - 1);
    await page.applied(page.session.submit('paragraphBreak', { selection: { anchor: page.at, focus: page.at } }).ack);
    // Two edits within half a second are one step to undo.
    await Bun.sleep(700);
    await deleteLast(page);
    expect(await cited()).toEqual([2]);
    await page.undo();
    await page.command('ensurePart', { kind: 'header', section: 'final', page: 0 });
    for (let save = 0; save < 2; save += 1) expect((await cited())[0]).toBe(2);
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('a_header_undone_after_a_citation_was_deleted_is_in_no_file', async () => {
  const page = await open(undefined, documentBytes({ bare: true, cited: 'twice', lines: 0 }));
  try {
    const file = async () => {
      const files = await page.files();
      return { headers: Object.keys(files).filter(name => /header/.test(name)).length, data: new TextDecoder().decode(files['word/document.xml']!).split(CITATION_DATA).length - 1 };
    };
    await page.command('ensurePart', { kind: 'footer', section: 'final', page: 0 });
    expect(await file()).toEqual({ headers: 0, data: 4 });
    await deleteLast(page);
    expect(await file()).toEqual({ headers: 0, data: 2 });
    await page.command('ensurePart', { kind: 'header', section: 'final', page: 0 });
    expect(await file()).toEqual({ headers: 1, data: 2 });
    await page.undo();
    for (let save = 0; save < 2; save += 1) expect(await file()).toEqual({ headers: 0, data: 2 });
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('a_new_picture_is_once_in_every_file_when_a_citation_is_deleted_between_two_saves', async () => {
  const page = await open(undefined, documentBytes({ bare: true, cited: 'twice', lines: 0 }));
  try {
    const pictures = async () => {
      const files = await page.files(), read = (path: string) => new TextDecoder().decode(files[path]!);
      const id = /r:embed="([^"]*)"/.exec(read('word/document.xml'))?.[1];
      const tag = read('word/_rels/document.xml.rels').match(/<Relationship\b[^>]*>/g)?.find(entry => entry.includes(`Id="${id}"`));
      expect(Object.keys(files)).toContain(`word/${/Target="([^"]*)"/.exec(tag ?? '')?.[1]}`);
      return Object.keys(files).filter(name => /^word\/media\//.test(name)).length;
    };
    await page.applied(page.session.submit('insertImage', { image: { src: `data:image/png;base64,${PIXEL}`, width: 20, height: 20 }, selection: { anchor: page.at, focus: page.at } } as never).ack);
    await page.setUp.program();
    expect(await pictures()).toBe(1);
    await deleteLast(page);
    for (let save = 0; save < 3; save += 1) expect(await pictures()).toBe(1);
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('a_header_added_and_undone_is_in_no_file_of_a_document_whose_citations_have_windows_line_ends', async () => {
  const page = await open(undefined, documentBytes({ bare: true, cited: 'third', windowsLines: true, lines: 0 }));
  try {
    const file = async () => {
      const files = await page.files();
      return { headers: Object.keys(files).filter(name => /header/.test(name)).length, data: new TextDecoder().decode(files['word/document.xml']!).split(CITATION_DATA).length - 1 };
    };
    expect(await file()).toEqual({ headers: 0, data: 4 });
    await page.command('ensurePart', { kind: 'header', section: 'final', page: 0 });
    expect(await file()).toEqual({ headers: 1, data: 4 });
    await page.undo();
    for (let save = 0; save < 2; save += 1) expect(await file()).toEqual({ headers: 0, data: 4 });
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('a_table_of_contents_whose_last_lines_were_removed_holds_its_other_lines_in_every_file', async () => {
  const page = await open(undefined, documentBytes({ bare: true, contents: true }));
  try {
    const held = async () => {
      const { xml } = await page.save(), end = xml.lastIndexOf('w:fldCharType="end"');
      return { second: xml.indexOf('Second entry') < end, marks: xml.split('<w:fldChar ').length - 1, third: xml.includes('Third entry') };
    };
    const place = (words: string) => ({ story: 'body', paraId: page.paragraph(words), offset: 0 });
    await page.applied(page.session.submit('deleteBackward', { selection: { anchor: place('Third entry'), focus: place('End') } }).ack);
    const whole = { second: true, marks: 3, third: false };
    expect(await held()).toEqual(whole);
    await page.command('ensurePart', { kind: 'header', section: 'final', page: 0 });
    for (let save = 0; save < 2; save += 1) expect(await held()).toEqual(whole);
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('lines_typed_behind_a_shortened_table_of_contents_stand_behind_it_in_every_file', async () => {
  const page = await open(undefined, documentBytes({ bare: true, contents: true }));
  try {
    const spans = page.engine.geometryReader.paragraphSpans('body'), second = page.paragraph('Second entry'), last = spans[spans.findIndex(({ paraId }) => paraId === second) + 2]!;
    const end = (paraId: string) => ({ story: 'body', paraId, offset: page.engine.geometryReader.paragraphSpans('body').find(span => span.paraId === paraId)!.length });
    await page.applied(page.session.submit('deleteBackward', { selection: { anchor: end(second), focus: { story: 'body', paraId: last.paraId, offset: last.length } } }).ack);
    const behind = async () => { const { xml } = await page.save(); return { third: xml.includes('Third entry'), behind: xml.indexOf('Chapter one') > xml.lastIndexOf('w:fldCharType="end"') }; };
    await page.save();
    let from = second;
    for (const words of ['Chapter one', 'Its first line']) {
      const at = end(from), before = new Set(page.engine.paragraphs('body').map(({ paraId }) => paraId));
      await page.applied(page.session.submit('paragraphBreak', { selection: { anchor: at, focus: at } }).ack);
      from = page.engine.paragraphs('body').find(({ paraId }) => !before.has(paraId))!.paraId;
      const caret = { story: 'body', paraId: from, offset: 0 };
      await page.applied(page.session.submit('insertText', { text: words, selection: { anchor: caret, focus: caret } }).ack);
    }
    await page.command('ensurePart', { kind: 'header', section: 'final', page: 0 });
    for (let save = 0; save < 2; save += 1) expect(await behind()).toEqual({ third: false, behind: true });
  } finally { page.session.dispose(); }
}, TIMEOUT);
