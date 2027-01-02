import { afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';
import { createDocxCommandConnection } from './residentCommandConnection';
import { createDocxWorkerEditSession } from './createDocxWorkerEditSession';
import { createYrsSession, saveYrsDocx } from './index';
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


/** A page number somebody added with tracked changes. */
const PAGE_NUMBER = '<w:ins w:id="9" w:author="A"><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:ins>';


interface Shape {
  /** A second relationship leads to the header, for the first page. */
  firstPage?: boolean;
  /** The body is one table, without notes in it. */
  table?: boolean;
}

/** A document with a header, a footer, a footnote and an endnote. */
function documentBytes({ firstPage, table }: Shape = {}) {
  const notes = (kind: 'footnote' | 'endnote', words: string) =>
    `<w:${kind}s xmlns:w="${W}"><w:${kind} w:type="separator" w:id="-1">${SEPARATOR}</w:${kind}><w:${kind} w:id="1">${text(words)}</w:${kind}></w:${kind}s>`;
  const parts = Object.entries({
    header1: ['header', `<w:hdr xmlns:w="${W}"><w:p><w:r><w:t xml:space="preserve">Header</w:t></w:r>${PAGE_NUMBER}</w:p></w:hdr>`],
    footer1: ['footer', `<w:ftr xmlns:w="${W}">${text('Footer')}</w:ftr>`],
    footnotes: ['footnotes', notes('footnote', 'Footnote')],
    endnotes: ['endnotes', notes('endnote', 'Endnote')],
  });
  const relationship = (id: string, kind: string, target: string) => `<Relationship Id="${id}" Type="${R}/${kind}" Target="${target}"/>`;
  const body = table ? `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${text('Cell')}</w:tc></w:tr></w:tbl>`
    : `<w:p><w:r><w:t>Body</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p>${text('End')}`;
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Override PartName="/word/document.xml" ContentType="${TYPE}.document.main+xml"/>` + parts.map(([name, [kind]]) => `<Override PartName="/word/${name}.xml" ContentType="${TYPE}.${kind}+xml"/>`).join('') + '</Types>')],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships">${relationship('r1', 'officeDocument', 'word/document.xml')}</Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships">${parts.map(([name, [kind]]) => relationship(name, kind!, `${name}.xml`)).join('')}${firstPage ? relationship('first', 'header', 'header1.xml') : ''}</Relationships>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}<w:sectPr>${firstPage ? '<w:headerReference w:type="first" r:id="first"/>' : ''}` +
      '<w:headerReference w:type="default" r:id="header1"/><w:footerReference w:type="default" r:id="footer1"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>')],
    ...parts.map(([name, [, xml]]) => [`word/${name}.xml`, toBytes(xml!)] as [string, Uint8Array]),
  ])));
}

const STORIES = { header1: 'hf:header1', footer1: 'hf:footer1', footnotes: 'fn:1', endnotes: 'en:1' };

async function open(state?: Uint8Array, bytes = documentBytes()) {
  const worker = start(9293), client = new DocxSourceWorkerClient(worker);
  await client.openSource({ bytes, collaboration: { clientId: 9293, initialUpdate: state } });
  const engine = worker.sessions[0]!;
  const story = engine.geometryReader.storyIds().find(id => id.startsWith('body') && engine.paragraphs(id).length > 0)!;
  const at = { story, paraId: engine.paragraphs(story)[0]!.paraId, offset: 0 };
  const initial = await client.commandInit({ session: 'replica-9293', incarnation: 1, epoch: 1,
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
  const applied = async (ack: Promise<{ status: string }>) => expect((await ack).status).toBe('applied');
  return {
    session, at, applied,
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
    files: async () => unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes)),
    removeNote: (kind: 'footnote' | 'endnote', noteId = 1) => applied(session.submit('removePart', { kind, section: 'final', page: 0, noteId, expectVersion: engine.proposalEngine.version() }).ack),
    parts: async () => {
      const files = unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes));
      return Object.fromEntries(Object.keys(STORIES).map(name => [name, new TextDecoder().decode(files[`word/${name}.xml`]!)]));
    },
  };
}

const opened = () => {
  const files = unzipContainer(documentBytes());
  return Object.fromEntries(Object.keys(STORIES).map(name => [name, new TextDecoder().decode(files[`word/${name}.xml`]!)]));
};

for (const way of ['dialog', 'ruler', 'program'] as const) {
  test(`page_setup_by_the_${way}_leaves_parts_nobody_edited_as_they_are_in_every_save`, async () => {
    const page = await open();
    try {
      await page.setUp[way]();
      for (let save = 0; save < 3; save += 1) {
        await page.insert('body', 'x');
        expect(await page.parts()).toEqual(opened());
      }
    } finally { page.session.dispose(); }
  }, TIMEOUT);

  test(`page_setup_by_the_${way}_writes_only_the_edited_part_anew`, async () => {
    const page = await open();
    try {
      await page.insert('hf:footer1', 'Typed ');
      await page.setUp[way]();
      const { footer1, ...rest } = await page.parts();
      const { footer1: before, ...others } = opened();
      expect(footer1).not.toBe(before);
      expect(footer1).toContain('Typed ');
      expect(rest).toEqual(others);
    } finally { page.session.dispose(); }
  }, TIMEOUT);

  test(`a_footnote_removed_after_page_setup_by_the_${way}_stays_out_of_the_file`, async () => {
    const page = await open();
    try {
      await page.setUp[way]();
      await page.removeNote('footnote');
      const { footnotes, header1, endnotes } = await page.parts();
      expect(footnotes).not.toContain('Footnote');
      expect({ header1, endnotes }).toEqual({ header1: opened().header1, endnotes: opened().endnotes });
    } finally { page.session.dispose(); }
  }, TIMEOUT);
}

test('a_watermark_is_in_a_header_two_relationships_lead_to', async () => {
  const page = await open(undefined, documentBytes({ firstPage: true }));
  try {
    await page.setUp.dialog();
    await page.command('setWatermark', { watermark: { kind: 'text', text: 'DRAFT', font: 'Calibri', color: '#C0C0C0', semitransparent: true, layout: 'diagonal' } });
    expect((await page.parts()).header1).toContain('DRAFT');
  } finally { page.session.dispose(); }
}, TIMEOUT);

/** `bytes` with the main document and its parts in another folder. */
function moved(bytes: Uint8Array) {
  const at = (name: string) => name.replace('word/document.xml', 'other/main.xml').replace('word/_rels/document.xml.rels', 'other/_rels/main.xml.rels').replace(/^word\//, 'other/');
  return new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(unzipContainer(bytes)).map(([name, part]) => {
    const xml = new TextDecoder().decode(part);
    return [at(name), toBytes(name === '[Content_Types].xml' ? xml.replaceAll('/word/document.xml', '/other/main.xml').replaceAll('/word/', '/other/') : name === '_rels/.rels' ? xml.replace('word/document.xml', 'other/main.xml') : xml)];
  }))));
}

for (const table of [false, true]) test(`page_setup_leaves_the_header_of_a_file_with_its_main_part_elsewhere_as_it_is${table ? '_whose_body_is_a_table' : ''}`, async () => {
  const bytes = moved(documentBytes({ table })), page = await open(undefined, bytes);
  try {
    await page.setUp.dialog();
    for (let save = 0; save < 2; save += 1) {
      const files = await page.files();
      expect(files['other/header1.xml']).toEqual(unzipContainer(bytes)['other/header1.xml']);
      expect(new TextDecoder().decode(files['other/main.xml'])).toContain('w:w="15000"');
    }
  } finally { page.session.dispose(); }
}, TIMEOUT);

for (const table of [false, true]) test(`a_header_added_to_a_file_with_its_main_part_elsewhere_is_named_in_it${table ? '_whose_body_is_a_table' : ''}`, async () => {
  const page = await open(undefined, moved(documentBytes({ table })));
  try {
    await page.command('ensurePart', { kind: 'header', variant: 'first', section: 'final', page: 0 });
    for (let save = 0; save < 2; save += 1) {
      const files = await page.files(), read = (name: string) => new TextDecoder().decode(files[name]);
      const id = /<w:headerReference\b(?=[^>]*w:type="first")[^>]*r:id="([^"]*)"/.exec(read('other/main.xml'))?.[1];
      const target = new RegExp(`<Relationship\\b(?=[^>]*Id="${id}")[^>]*Target="([^"]*)"`).exec(read('other/_rels/main.xml.rels'))?.[1];
      expect(Object.keys(files)).toContain(`other/${target}`);
    }
  } finally { page.session.dispose(); }
}, TIMEOUT);

for (const table of [false, true]) test(`a_server_saves_page_setup_into_a_file_with_its_main_part_elsewhere${table ? '_whose_body_is_a_table' : ''}`, async () => {
  const session = await createYrsSession({ clientId: 9296 });
  try {
    session.openDocx(moved(documentBytes({ table })), true);
    session.setSectionProperties('final', { pageWidth: 15000 });
    for (let save = 0; save < 2; save += 1) expect(new TextDecoder().decode(unzipContainer(new Uint8Array((await saveYrsDocx(session)).bytes))['other/main.xml'])).toContain('w:w="15000"');
  } finally { session.destroy(); }
}, TIMEOUT);

test('a_suggestion_after_page_setup_gets_another_number_than_one_in_a_header_that_stays_as_it_is', async () => {
  // The number of the suggested page number is the first one a save would give.
  const files = unzipContainer(documentBytes());
  files['word/header1.xml'] = toBytes(new TextDecoder().decode(files['word/header1.xml']!).replace('w:id="9"', 'w:id="1"'));
  const bytes = new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(files)))), other = await createYrsSession({ clientId: 9290 });
  other.openDocx(bytes.slice(), true);
  const page = await open(other.encodeState().slice(), bytes);
  try {
    await page.files();
    await page.setUp.ruler();
    await page.applied(page.session.submit('insertText', { text: 'New ', selection: { anchor: page.at, focus: page.at }, suggesting: { name: 'Ada', date: '2026-01-01T00:00:00Z' } }).ack);
    const saved = await page.files(), read = (name: string) => new TextDecoder().decode(saved[`word/${name}.xml`]!);
    expect(read('header1')).toBe(new TextDecoder().decode(files['word/header1.xml']!));
    const numbers = [...read('document').matchAll(/<w:ins [^>]*w:id="(\d+)"/g)].map(([, id]) => id);
    expect(numbers).toHaveLength(1);
    expect(numbers).not.toContain('1');
  } finally { page.session.dispose(); other.destroy(); }
}, TIMEOUT);
