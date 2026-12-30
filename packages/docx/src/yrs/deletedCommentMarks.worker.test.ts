import { afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { closeCommandEngines, openCommandEngine, TIMEOUT } from './residentCommandTestSupport';
import type { ResidentEngineSession } from './residentEngineSession';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';

let start: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  await openCommandEngine();
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(process.cwd(), 'packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm'))));
  start = await residentWorkerFactory({ transferBuffers: true });
}, 30_000);
afterEach(closeCommandEngines);

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const NAMES = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="${REL}"`;
const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const from = (id: number) => `<w:commentRangeStart w:id="${id}"/>`, to = (id: number) => `<w:commentRangeEnd w:id="${id}"/>`, mark = (id: number) => `<w:r><w:commentReference w:id="${id}"/></w:r>`;
let paragraphs = 0;
const line = (content: string) => `<w:p w14:paraId="0C0000${(paragraphs += 1).toString(16).padStart(2, '0').toUpperCase()}">${content}</w:p>`;
const TEXTS = {
  'in one line': () => line(run('Ab') + from(1) + run('noted') + to(1) + mark(1) + run('cd')),
  'over two lines': () => line(run('Ab') + from(1) + run('noted')) + line(run('noted too') + to(1) + mark(1) + run('cd')),
  'over three lines': () => line(from(1) + run('noted')) + line(run('between')) + line(run('noted too') + to(1) + mark(1)),
  'whose mark is in the line behind it': () => line(run('Ab') + from(1) + run('noted') + to(1)) + line(run('cd') + mark(1)),
  'in a table cell': () => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${line(run('Ab') + from(1) + run('noted'))}${line(run('noted too') + to(1) + mark(1))}</w:tc></w:tr></w:tbl>`,
} as const;

const BOX = (content: string) => `<w:r><w:pict><v:shape id="box" type="#_x0000_t202" style="width:120pt;height:40pt"><v:textbox><w:txbxContent>${content}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;

/** A document with the comments 1 to `count`: the first where `text` says, the second in a line behind it, further ones in a text box, a footnote and the header. */
function commented(text: keyof typeof TEXTS, count = 2): Uint8Array {
  paragraphs = 0;
  const type = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const comment = (id: number) => `<w:comment w:id="${id}" w:author="Reader" w:date="2026-01-01T00:00:00Z"><w:p w14:paraId="0D00000${id}">${run(`Remark ${id}`)}</w:p></w:comment>`;
  const whole = (id: number, words: string) => id > count ? run(words) : from(id) + run(words) + to(id) + mark(id);
  const body = `${TEXTS[text]()}${line(whole(2, 'stays'))}${line(run('Box') + BOX(line(whole(3, 'in the box'))))}${line(run('Note') + '<w:r><w:footnoteReference w:id="2"/></w:r>')}${line(run('The end'))}`;
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${type}.document.main+xml"/><Override PartName="/word/comments.xml" ContentType="${type}.comments+xml"/><Override PartName="/word/footnotes.xml" ContentType="${type}.footnotes+xml"/><Override PartName="/word/header1.xml" ContentType="${type}.header+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="r1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rIdComments" Type="${REL}/comments" Target="comments.xml"/><Relationship Id="rIdNotes" Type="${REL}/footnotes" Target="footnotes.xml"/><Relationship Id="rIdHeader" Type="${REL}/header" Target="header1.xml"/></Relationships>`)],
    ['word/comments.xml', toBytes(`<w:comments ${NAMES}>${Array.from({ length: count }, (_, index) => comment(index + 1)).join('')}</w:comments>`)],
    ['word/footnotes.xml', toBytes(`<w:footnotes ${NAMES}><w:footnote w:type="separator" w:id="0"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="1"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="2">${line(`<w:r><w:footnoteRef/></w:r>${whole(4, 'in the note')}`)}</w:footnote></w:footnotes>`)],
    ['word/header1.xml', toBytes(`<w:hdr ${NAMES}>${line(whole(5, 'in the header'))}</w:hdr>`)],
    ['word/document.xml', toBytes(`<w:document ${NAMES}><w:body>${body}<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`)],
  ])));
}

async function openPage(bytes: Uint8Array) {
  const worker = start(9601), client = new DocxSourceWorkerClient(worker);
  await client.openSource({ bytes: bytes.slice(), collaboration: { clientId: 9601 } });
  const engine = worker.sessions[0]!, all = structuredClone(engine.partDocument().package.document.comments ?? []);
  let comments = all;
  return { client, engine,
    /** As the page does it, which knows the text's own comments only. */
    remove(id: number) { try { engine.applyRawOps('body', [{ op: 'removeComment', id: String(id) }]); } catch {} comments = comments.filter((comment) => comment.id !== id); },
    restore() { comments = all; },
    /** How many starts, ends and marks of each comment 1 to `count` the parts of the file hold, and the remarks beside them. */
    async saved(count = 2) {
      const files = unzipContainer(new Uint8Array((await client.save({ comments: structuredClone(comments) })).bytes)), read = (path: string) => new TextDecoder().decode(files[path]!);
      const parts = ['document', 'footnotes', 'header1'].map((name) => read(`word/${name}.xml`)).join('');
      const marks = Array.from({ length: count }, (_, index) => ['RangeStart', 'RangeEnd', 'Reference'].map((name) => parts.match(new RegExp(`<w:comment${name} w:id="${index + 1}"/>`, 'g'))?.length ?? 0));
      return { marks, remarks: read('word/comments.xml').match(/Remark \d/g) ?? [], text: parts.replace(/<[^>]*>/g, '') };
    } };
}

const NONE = [0, 0, 0], WHOLE = [1, 1, 1];
const CHANGES = {
  margins: (engine: ResidentEngineSession) => engine.setSectionMargins('final', { marginLeft: 2880 }),
  'page size': (engine: ResidentEngineSession) => {
    const document = engine.propertyDocument(), body = document.package.document;
    return engine.setPropertyDocument({ ...document, package: { ...document.package, document: { ...body, finalSectionProperties: { ...body.finalSectionProperties, pageWidth: 10000 } } } });
  },
};

for (const text of Object.keys(TEXTS) as (keyof typeof TEXTS)[]) for (const [name, change] of Object.entries(CHANGES))
  test(`no save holds a mark of a deleted comment ${text} after new ${name}`, async () => {
    const page = await openPage(commented(text));
    try {
      page.remove(1);
      expect(change(page.engine)).toBe(true);
      const first = await page.saved();
      expect(first).toMatchObject({ marks: [NONE, WHOLE], remarks: ['Remark 2'] });
      for (let save = 0; save < 2; save += 1) expect(await page.saved()).toEqual(first);
    } finally { page.client.destroy(); }
  }, TIMEOUT);

test('a comment deleted after a save with new margins leaves no mark in the saves after it', async () => {
  const page = await openPage(commented('over two lines'));
  try {
    expect(CHANGES.margins(page.engine)).toBe(true);
    expect((await page.saved()).marks).toEqual([WHOLE, WHOLE]);
    page.remove(1);
    for (let save = 0; save < 3; save += 1) expect(await page.saved()).toMatchObject({ marks: [NONE, WHOLE], remarks: ['Remark 2'] });
  } finally { page.client.destroy(); }
}, TIMEOUT);

test('a comment whose deletion is taken back after a save is whole in the next one', async () => {
  const page = await openPage(commented('over two lines'));
  try {
    page.engine.insertText({ story: 'body', paraId: page.engine.paragraphs('body')[0]!.paraId, offset: 0 }, 'x');
    page.engine.addUndoBoundary();
    page.remove(1);
    expect(CHANGES.margins(page.engine)).toBe(true);
    for (let save = 0; save < 2; save += 1) expect((await page.saved()).marks).toEqual([NONE, WHOLE]);
    while (page.engine.canUndo()) page.engine.undo();
    page.restore();
    for (let save = 0; save < 2; save += 1) expect(await page.saved()).toMatchObject({ marks: [WHOLE, WHOLE], remarks: ['Remark 1', 'Remark 2'] });
  } finally { page.client.destroy(); }
}, TIMEOUT);

test('the only comment of a document leaves no mark in later saves', async () => {
  const page = await openPage(commented('over two lines', 1));
  try {
    page.remove(1);
    expect(CHANGES.margins(page.engine)).toBe(true);
    for (let save = 0; save < 3; save += 1) expect(await page.saved(1)).toMatchObject({ marks: [NONE], remarks: [] });
  } finally { page.client.destroy(); }
}, TIMEOUT);

for (const [id, place] of [[1, 'the text'], [3, 'a text box'], [4, 'a footnote'], [5, 'the header']] as const)
  test(`a comment deleted in ${place} leaves the marks of all others in every save`, async () => {
    const page = await openPage(commented('over two lines', 5));
    try {
      page.remove(id);
      expect(CHANGES.margins(page.engine)).toBe(true);
      const left = [1, 2, 3, 4, 5].filter((other) => other !== id);
      for (let save = 0; save < 3; save += 1) expect(await page.saved(5)).toMatchObject({ marks: [1, 2, 3, 4, 5].map((other) => other === id ? NONE : WHOLE), remarks: left.map((other) => `Remark ${other}`) });
    } finally { page.client.destroy(); }
  }, TIMEOUT);
