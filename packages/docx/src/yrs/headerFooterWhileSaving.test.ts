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

/** Saves the document with the new header, runs `change` at pause `turn` of that save, and gives the file, the next one and the number of pauses. */
async function saveWith(turn: number, change: (engine: ResidentEngineSession, before: Document) => void) {
  const engine = await createResidentEngineSession(undefined, 9400);
  try {
    const hostJson = engine.openSourceDocx(bytes.slice(), {}), before = engine.partDocument(), record = { full: false };
    expect(engine.setPartDocument(withHeader(before))).toBe(true);
    let pauses = 0;
    const save = async (yieldSave?: () => Promise<void>) => {
      const files = unzipContainer(new Uint8Array(await engine.save(bytes.slice(), hostJson, undefined, [], record, undefined, yieldSave)));
      return { files, text: (name: string) => new TextDecoder().decode(files[name]) };
    };
    const first = await save(async () => { if (pauses++ === turn) change(engine, before); });
    return { first, second: await save(), pauses };
  } finally { engine.destroy(); }
}

/** The text of each paragraph that closes a section, and the headers that section names. */
const closing = (xml: string) => Object.fromEntries(Array.from(xml.matchAll(/<w:p\b(?:(?!<\/w:p>)[\s\S])*?<w:sectPr\b(?:(?!<\/w:p>)[\s\S])*<\/w:p>/g), ([paragraph]) => [
  Array.from(paragraph.matchAll(/<w:t\b[^>]*>([^<]*)/g), match => match[1]).join(''),
  Array.from(paragraph.matchAll(/<w:headerReference\b[^>]*r:id="([^"]*)"/g), match => match[1]!)]));

test('a section that changes place while the page saves leaves the others their headers', async () => {
  const { pauses } = await saveWith(-1, () => {});
  let written = 0;
  for (let turn = 0; turn < pauses; turn++) {
    const { first, second } = await saveWith(turn, engine => {
      const [intro, , middle, two] = engine.paragraphs('body').map(({ paraId }) => paraId);
      // As many sections as before: a new one in front, and the second gone.
      engine.insertSectionBreak({ story: 'body', paraId: intro!, offset: 5 }, 'nextPage');
      engine.deleteRange({ story: 'body', start: { paraId: middle!, offset: 6 }, end: { paraId: two!, offset: 11 } });
    });
    const sections = closing(first.text('word/document.xml')), old = 'Section two' in sections;
    written += Number(old);
    // Written before the change: at worst the new header waits for the next save.
    if (old) expect([turn, sections['Section two']]).toEqual([turn, ['rIdOwn']]);
    expect([turn, Object.entries(sections).filter(([text, ids]) => ids.includes(NEW) && text === 'Section two')]).toEqual([turn, []]);
    expect([turn, closing(second.text('word/document.xml'))['Section one']]).toEqual([turn, [NEW]]);
  }
  expect(written).toBeGreaterThan(0);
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

test('a new header removed while the page saves leaves no part in the next file', async () => {
  const { pauses } = await saveWith(-1, () => {});
  let written = 0;
  for (let turn = 0; turn < pauses; turn++) {
    const { first, second } = await saveWith(turn, (engine, before) => { engine.setPartDocument(before, [engine.partStory(NEW)]); });
    written += Number(Object.keys(first.files).some(name => name.includes('header-new')));
    expect([turn, Object.keys(second.files).filter(name => name.startsWith('word/header'))]).toEqual([turn, ['word/header1.xml']]);
    expect(second.text('[Content_Types].xml') + second.text('word/_rels/document.xml.rels')).not.toContain('header-new');
  }
  expect(written).toBeGreaterThan(0);
}, TIMEOUT);
