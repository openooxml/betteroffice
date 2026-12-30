import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import type { Document } from '../types/document';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { openCommandEngine, TIMEOUT } from './residentCommandTestSupport';
import { createResidentEngineSession, type ResidentEngineSession } from './residentEngineSession';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const NEW = 'rIdPartNew';
const paragraph = (text: string, properties = '') => `<w:p>${properties && `<w:pPr>${properties}</w:pPr>`}<w:r><w:t>${text}</w:t></w:r></w:p>`;

const bytes = new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries({
  '[Content_Types].xml': `<Types xmlns="${PACKAGE}/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${TYPE}.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="${TYPE}.header+xml"/></Types>`,
  '_rels/.rels': `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="r1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
  'word/_rels/document.xml.rels': `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rIdOwn" Type="${REL}/header" Target="header1.xml"/></Relationships>`,
  'word/header1.xml': `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${paragraph('Own')}</w:hdr>`,
  'word/document.xml': `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${REL}"><w:body>${paragraph('Intro text')}${paragraph('Section one', '<w:sectPr/>')}${paragraph('Middle')}${paragraph('Section two', '<w:sectPr><w:headerReference w:type="default" r:id="rIdOwn"/></w:sectPr>')}${paragraph('Tail')}<w:sectPr/></w:body></w:document>`,
}).map(([name, xml]) => [name, toBytes(xml)]))));

beforeAll(async () => {
  await openCommandEngine();
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(process.cwd(), 'packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm'))));
});

/** `document` with a new header in its first section. */
const withHeader = (document: Document): Document => ({ ...document, package: { ...document.package,
  headers: new Map([...document.package.headers ?? [], [NEW, { type: 'header', hdrFtrType: 'default', content: [] }]]),
  relationships: new Map([...document.package.relationships ?? [], [NEW, { id: NEW, type: `${REL}/header`, target: 'header-new.xml' }]]),
  document: { ...document.package.document, sections: document.package.document.sections!.map((section, index) => index ? section
    : { ...section, properties: { ...section.properties, headerReferences: [{ type: 'default', rId: NEW }] } }) } } });

const withoutHeader = (document: Document): Document => ({ ...document, package: { ...document.package,
  headers: new Map([...document.package.headers ?? []].filter(([id]) => id !== NEW)), relationships: new Map([...document.package.relationships ?? []].filter(([id]) => id !== NEW)),
  document: { ...document.package.document, sections: document.package.document.sections!.map(section => ({ ...section,
    properties: { ...section.properties, headerReferences: section.properties.headerReferences?.filter(({ rId }) => rId !== NEW) } })) } } });

/** Saves the document with the new header, runs `change` at pause `turn` of that save, and gives the file, the next one and the number of pauses. */
async function saveWith(turn: number, change: (engine: ResidentEngineSession) => void, ready?: (engine: ResidentEngineSession) => void) {
  const engine = await createResidentEngineSession(undefined, 9400);
  try {
    const hostJson = engine.openSourceDocx(bytes.slice(), {}), record = { full: false };
    expect(engine.setPartDocument(withHeader(engine.partDocument()))).toBe(true);
    ready?.(engine);
    let pauses = 0;
    const save = async (yieldSave?: () => Promise<void>) => {
      const files = unzipContainer(new Uint8Array(await engine.save(bytes.slice(), hostJson, undefined, [], record, undefined, yieldSave)));
      return { files, text: (name: string) => new TextDecoder().decode(files[name]) };
    };
    const first = await save(async () => { if (pauses++ === turn) change(engine); });
    return { first, second: await save(), pauses };
  } finally { engine.destroy(); }
}

/** The text of each paragraph that closes a section, and the headers that section names. */
const closing = (xml: string) => Object.fromEntries(Array.from(xml.matchAll(/<w:p\b(?:(?!<\/w:p>)[\s\S])*?<w:sectPr\b(?:(?!<\/w:p>)[\s\S])*<\/w:p>/g), ([paragraph]) => [
  Array.from(paragraph.matchAll(/<w:t\b[^>]*>([^<]*)/g), match => match[1]).join(''),
  Array.from(paragraph.matchAll(/<w:headerReference\b[^>]*r:id="([^"]*)"/g), match => match[1]!)]));

/** The text of each paragraph that closes a section, and the header that section shows: its own, or the one of the section before. */
const shown = (xml: string) => {
  let header: string | undefined;
  return Object.entries(closing(xml)).map(([text, ids]) => [text, header = ids[0] ?? header]);
};

// Both leave as many sections as before.
for (const [name, gone, change, after] of [
  ['a new section in front while the second goes', 'Section two', (engine, [intro, , middle, two]) => {
    engine.insertSectionBreak({ story: 'body', paraId: intro!, offset: 5 }, 'nextPage');
    engine.deleteRange({ story: 'body', start: { paraId: middle!, offset: 6 }, end: { paraId: two!, offset: 11 } });
  }, [['Intro', NEW], ['Section one', NEW]]],
  ['a new section behind while the first goes', 'Section one', (engine, [intro, one, , , tail]) => {
    engine.insertSectionBreak({ story: 'body', paraId: tail!, offset: 2 }, 'nextPage');
    engine.deleteRange({ story: 'body', start: { paraId: intro!, offset: 10 }, end: { paraId: one!, offset: 11 } });
  }, [['Section two', 'rIdOwn'], ['Ta', 'rIdOwn']]],
] as [string, string, (engine: ResidentEngineSession, paragraphs: string[]) => void, [string, string][]][]) test(`${name}, and every section keeps its header while the page saves`, async () => {
  const { pauses } = await saveWith(-1, () => {});
  let before = 0;
  for (let turn = 0; turn < pauses; turn++) {
    const { first, second } = await saveWith(turn, engine => change(engine, engine.paragraphs('body').map(({ paraId }) => paraId)));
    const sections = shown(first.text('word/document.xml'));
    before += Number(sections.some(([text]) => text === gone));
    expect([turn, sections.filter(([text, header]) => text === 'Section two' && header !== 'rIdOwn')]).toEqual([turn, []]);
    expect([turn, shown(second.text('word/document.xml'))]).toEqual([turn, after]);
  }
  expect(before).toBeGreaterThan(0);
}, TIMEOUT);

test('a footnote added while the page saves leaves the new header in its section', async () => {
  const { pauses } = await saveWith(-1, () => {});
  for (let turn = 0; turn < pauses; turn++) {
    const { first } = await saveWith(turn, engine => {
      const document = engine.partDocument();
      expect(engine.setPartDocument({ ...document, package: { ...document.package, footnotes: [{ type: 'footnote', id: 1, noteType: 'normal', content: [] }] } })).toBe(true);
    });
    expect([turn, closing(first.text('word/document.xml'))]).toEqual([turn, { 'Section one': [NEW], 'Section two': ['rIdOwn'] }]);
  }
}, TIMEOUT);

for (const split of [false, true]) test(`a new header ${split ? 'of two sections ' : ''}removed while the page saves leaves no part in the next file`, async () => {
  // A section break gives the section in front the header of the one it splits.
  const ready = split ? (engine: ResidentEngineSession) => { engine.insertSectionBreak({ story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 5 }, 'nextPage'); } : undefined;
  const { pauses } = await saveWith(-1, () => {}, ready);
  let written = 0;
  for (let turn = 0; turn < pauses; turn++) {
    const { first, second } = await saveWith(turn, engine => { expect(engine.setPartDocument(withoutHeader(engine.partDocument()), [engine.partStory(NEW)])).toBe(true); }, ready);
    written += Number(Object.keys(first.files).some(name => name.includes('header-new')));
    for (const file of [first, second]) for (const id of Object.values(closing(file.text('word/document.xml'))).flat()) expect([turn, file.text('word/_rels/document.xml.rels')]).toEqual([turn, expect.stringContaining(`"${id}"`)]);
    expect([turn, Object.keys(second.files).filter(name => name.startsWith('word/header'))]).toEqual([turn, ['word/header1.xml']]);
    expect(second.text('word/document.xml') + second.text('[Content_Types].xml') + second.text('word/_rels/document.xml.rels')).not.toMatch(/header-new|rIdPartNew/);
  }
  expect(written).toBeGreaterThan(0);
}, TIMEOUT);
