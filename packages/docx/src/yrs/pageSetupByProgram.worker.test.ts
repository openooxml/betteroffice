import { afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';
import { createDocxCommandConnection } from './residentCommandConnection';
import { createDocxWorkerEditSession } from './createDocxWorkerEditSession';
import { createYrsSession } from './index';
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

/** A document with a header, a footer, a footnote and an endnote. */
function documentBytes() {
  const parts = {
    header1: ['header', `<w:hdr xmlns:w="${W}">${text('Header')}</w:hdr>`],
    footer1: ['footer', `<w:ftr xmlns:w="${W}">${text('Footer')}</w:ftr>`],
    footnotes: ['footnotes', `<w:footnotes xmlns:w="${W}"><w:footnote w:type="separator" w:id="-1">${SEPARATOR}</w:footnote><w:footnote w:id="1">${text('Footnote')}</w:footnote></w:footnotes>`],
    endnotes: ['endnotes', `<w:endnotes xmlns:w="${W}"><w:endnote w:type="separator" w:id="-1">${SEPARATOR}</w:endnote><w:endnote w:id="1">${text('Endnote')}</w:endnote></w:endnotes>`],
  } as const;
  const all = Object.entries(parts);
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Override PartName="/word/document.xml" ContentType="${TYPE}.document.main+xml"/>` + all.map(([name, [kind]]) => `<Override PartName="/word/${name}.xml" ContentType="${TYPE}.${kind}+xml"/>`).join('') + '</Types>')],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="r1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships">` + all.map(([name, [kind]]) => `<Relationship Id="${name}" Type="${R}/${kind}" Target="${name}.xml"/>`).join('') + '</Relationships>')],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body><w:p><w:r><w:t>Body</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p>${text('End')}` +
      '<w:sectPr><w:headerReference w:type="default" r:id="header1"/><w:footerReference w:type="default" r:id="footer1"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>')],
    ...all.map(([name, [, xml]]) => [`word/${name}.xml`, toBytes(xml)] as [string, Uint8Array]),
  ])));
}

const STORIES = { header1: 'hf:header1', footer1: 'hf:footer1', footnotes: 'fn:1', endnotes: 'en:1' };

async function open(state?: Uint8Array) {
  const bytes = documentBytes(), worker = start(9293), client = new DocxSourceWorkerClient(worker);
  await client.openSource({ bytes, collaboration: { clientId: 9293, initialUpdate: state } });
  const engine = worker.sessions[0]!;
  const at = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 2 };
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
    type: async () => {
      for (const story of Object.values(STORIES)) {
        const caret = { story, paraId: engine.paragraphs(story)[0]!.paraId, offset: 0 };
        await applied(session.submit('insertText', { text: 'Typed ', selection: { anchor: caret, focus: caret } }).ack);
      }
    },
    setWidth: () => applied(session.submit('applyEdits', { request: { expectVersion: engine.proposalEngine.version(),
      steps: [{ op: 'setSectionProperties', section: 'final', properties: { pageWidth: 15000 } }] } }).ack),
    save: async () => {
      const files = unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes));
      const read = (path: string) => new TextDecoder().decode(files[path]!);
      return { xml: read('word/document.xml'), texts: Object.keys(STORIES).map(name => read(`word/${name}.xml`).replace(/<[^>]*>/g, '').trim()) };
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
