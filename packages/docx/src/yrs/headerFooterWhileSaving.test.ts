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
  'word/document.xml': `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${REL}"><w:body>${paragraph('Start')}${paragraph('Section zero', '<w:sectPr/>')}${paragraph('Intro text')}${paragraph('Section one', '<w:sectPr/>')}${paragraph('Middle')}${paragraph('Section two', '<w:sectPr><w:headerReference w:type="default" r:id="rIdOwn"/></w:sectPr>')}${paragraph('Tail')}<w:sectPr/></w:body></w:document>`,
}).map(([name, xml]) => [name, toBytes(xml)]))));

beforeAll(async () => {
  await openCommandEngine();
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(process.cwd(), 'packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm'))));
});

/** `document` with a new header in its second section. */
const withHeader = (document: Document): Document => ({ ...document, package: { ...document.package,
  headers: new Map([...document.package.headers ?? [], [NEW, { type: 'header', hdrFtrType: 'default', content: [] }]]),
  relationships: new Map([...document.package.relationships ?? [], [NEW, { id: NEW, type: `${REL}/header`, target: 'header-new.xml' }]]),
  document: { ...document.package.document, sections: document.package.document.sections!.map((section, index) => index !== 1 ? section
    : { ...section, properties: { ...section.properties, headerReferences: [{ type: 'default', rId: NEW }] } }) } } });

const withoutHeader = (document: Document): Document => ({ ...document, package: { ...document.package,
  headers: new Map([...document.package.headers ?? []].filter(([id]) => id !== NEW)), relationships: new Map([...document.package.relationships ?? []].filter(([id]) => id !== NEW)),
  document: { ...document.package.document, sections: document.package.document.sections!.map(section => ({ ...section,
    properties: { ...section.properties, headerReferences: section.properties.headerReferences?.filter(({ rId }) => rId !== NEW) } })) } } });

type Change = (engine: ResidentEngineSession) => void;

/** Saves the document with the new header while `changes` run, each at its pause of that save, `again` after a save in front, and gives the file, the next one and the number of pauses. */
async function saveWith(changes: Record<number, Change>, ready?: Change, again = false) {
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
    if (again) await save();
    const first = await save(async () => { changes[pauses++]?.(engine); });
    return { first, second: await save(), pauses };
  } finally { engine.destroy(); }
}

/** The text of each paragraph that closes a section, and the headers that section names. */
const closing = (xml: string) => Object.fromEntries(Array.from(xml.matchAll(/<w:p\b(?:(?!<\/w:p>)[\s\S])*?<w:sectPr\b(?:(?!<\/w:p>)[\s\S])*<\/w:p>/g), ([paragraph]) => [
  Array.from(paragraph.matchAll(/<w:t\b[^>]*>([^<]*)/g), match => match[1]).join(''),
  Array.from(paragraph.matchAll(/<w:headerReference\b[^>]*r:id="([^"]*)"/g), match => match[1]!)]));

/** The text of each paragraph that closes a section, and the header that section shows: its own, or the one of the section before. */
const shown = (xml: string): [string, string | undefined][] => {
  let header: string | undefined;
  return Object.entries(closing(xml)).map(([text, ids]) => [text, header = ids[0] ?? header]);
};

/** The headers and footers the document names whose part the file does not have. */
const unheld = ({ files, text }: { files: Record<string, Uint8Array>; text: (name: string) => string }) => Array.from(text('word/document.xml').matchAll(/<w:(?:header|footer)Reference\b[^>]*r:id="([^"]*)"/g), match => match[1]!)
  .filter(id => { const target = new RegExp(`<Relationship\\b[^>]*Id="${id}"[^>]*>`).exec(text('word/_rels/document.xml.rels'))?.[0].match(/Target="([^"]*)"/)?.[1]; return target === undefined || !files[`word/${target}`]; });

const ids = (engine: ResidentEngineSession) => engine.paragraphs('body').map(({ paraId }) => paraId);
const cut = (engine: ResidentEngineSession, start: string, offset: number, end: string, last: number) =>
  engine.deleteRange({ story: 'body', start: { paraId: start, offset }, end: { paraId: end, offset: last } });
const own = { 'Section zero': undefined, 'Section two': 'rIdOwn' } as Record<string, string | undefined>;

// All leave as many sections as before.
for (const [name, gone, change, after] of [
  ['a new section in front while the last goes', 'Section two', engine => {
    const [, , intro, , middle, , tail] = ids(engine);
    engine.insertSectionBreak({ story: 'body', paraId: intro!, offset: 5 }, 'nextPage');
    cut(engine, middle!, 6, tail!, 0);
  }, [['Section zero', undefined], ['Intro', NEW], ['Section one', NEW]]],
  ['a new section without a header in front while the last goes', 'Section two', engine => {
    const [start, , , , middle, , tail] = ids(engine);
    engine.insertSectionBreak({ story: 'body', paraId: start!, offset: 2 }, 'nextPage');
    cut(engine, middle!, 6, tail!, 0);
  }, [['St', undefined], ['Section zero', undefined], ['Section one', NEW]]],
  ['a new section behind while the first goes', 'Section zero', engine => {
    const [start, , intro, , , , tail] = ids(engine);
    engine.insertSectionBreak({ story: 'body', paraId: tail!, offset: 2 }, 'nextPage');
    cut(engine, start!, 5, intro!, 0);
  }, [['Section one', NEW], ['Section two', 'rIdOwn'], ['Ta', 'rIdOwn']]],
] as [string, string, Change, [string, string | undefined][]][]) test(`${name}, and every section keeps its header while the page saves`, async () => {
  const { pauses } = await saveWith({});
  let before = 0;
  for (let turn = 0; turn < pauses; turn++) {
    const { first, second } = await saveWith({ [turn]: change });
    const sections = shown(first.text('word/document.xml'));
    before += Number(sections.some(([text]) => text === gone));
    expect([turn, sections.filter(([text, header]) => text! in own && header !== own[text!])]).toEqual([turn, []]);
    expect([turn, shown(second.text('word/document.xml'))]).toEqual([turn, after]);
  }
  expect(before).toBeGreaterThan(0);
}, TIMEOUT);

// The last line of a section keeps the section when it is joined with the line in front of it.
for (const [name, text, change] of [
  ['joined with the line in front of it', 'IntroSection one', engine => { const [, , intro, one] = ids(engine); cut(engine, intro!, 5, one!, 0); }],
  ['joined over a selection', 'Intion one', engine => { const [, , intro, one] = ids(engine); cut(engine, intro!, 3, one!, 4); }],
  ['emptied from the line in front of it', 'Intro', engine => { const [, , intro, one] = ids(engine); cut(engine, intro!, 5, one!, 11); }],
] as [string, string, Change][]) for (const before of [true, false]) test(`a new header stays with its section when the last line of that section is ${name}${before ? '' : ' while the page saves'}`, async () => {
  const { pauses } = await saveWith({}), header = (xml: string) => shown(xml).map(([line, id]) => [line === 'Section one' ? text : line, id]);
  for (let turn = 0; turn < (before ? 1 : pauses); turn++) {
    const { first, second } = before ? await saveWith({}, change) : await saveWith({ [turn]: change });
    for (const file of [first, second]) expect([turn, header(file.text('word/document.xml')), unheld(file)]).toEqual([turn, [['Section zero', undefined], [text, NEW], ['Section two', 'rIdOwn']], []]);
    expect(closing(second.text('word/document.xml'))[text]).toEqual([NEW]);
  }
}, TIMEOUT);

test('a footnote added while the page saves leaves the new header in its section', async () => {
  const { pauses } = await saveWith({});
  for (let turn = 0; turn < pauses; turn++) {
    const { first } = await saveWith({ [turn]: engine => {
      const document = engine.partDocument();
      expect(engine.setPartDocument({ ...document, package: { ...document.package, footnotes: [{ type: 'footnote', id: 1, noteType: 'normal', content: [] }] } })).toBe(true);
    } });
    expect([turn, closing(first.text('word/document.xml'))]).toEqual([turn, { 'Section zero': [], 'Section one': [NEW], 'Section two': ['rIdOwn'] }]);
  }
}, TIMEOUT);

test('a footer added elsewhere while the page saves leaves the new header in its section, and a removed one out of the file', async () => {
  const footer = 'rIdPartFooter';
  const add: Change = engine => {
    const document = engine.partDocument(), { document: body, footers, relationships } = document.package;
    expect(engine.setPartDocument({ ...document, package: { ...document.package, footers: new Map([...footers ?? [], [footer, { type: 'footer', hdrFtrType: 'default', content: [] }]]),
      relationships: new Map([...relationships ?? [], [footer, { id: footer, type: `${REL}/footer`, target: 'footer-new.xml' }]]),
      document: { ...body, finalSectionProperties: { ...body.finalSectionProperties, footerReferences: [{ type: 'default', rId: footer }] } } } })).toBe(true);
  };
  const removeOwn: Change = engine => {
    const document = engine.partDocument(), { document: body } = document.package, without = <T>(map?: ReadonlyMap<string, T>) => new Map([...map ?? []].filter(([id]) => id !== 'rIdOwn'));
    expect(engine.setPartDocument({ ...document, package: { ...document.package, headers: without(document.package.headers), relationships: without(document.package.relationships),
      document: { ...body, sections: body.sections!.map(section => ({ ...section, properties: { ...section.properties, headerReferences: section.properties.headerReferences?.filter(({ rId }) => rId !== 'rIdOwn') } })),
        finalSectionProperties: { ...body.finalSectionProperties, headerReferences: [] } } } }, [engine.partStory('rIdOwn')])).toBe(true);
  };
  const { pauses } = await saveWith({}, removeOwn);
  for (let turn = 0; turn < pauses; turn++) {
    const { first } = await saveWith({ [turn]: add }, removeOwn);
    expect([turn, closing(first.text('word/document.xml')), first.files['word/header1.xml'] === undefined, unheld(first)]).toEqual([turn, { 'Section zero': [], 'Section one': [NEW], 'Section two': [] }, true, []]);
  }
}, TIMEOUT);

for (const again of [false, true]) for (const split of [false, true]) test(`a new header ${split ? 'of two sections ' : ''}that goes while the page saves ${again ? 'again ' : ''}is in the file with its text and its reference, or not at all`, async () => {
  const write: Change = engine => { const story = engine.partStory(NEW); engine.insertText({ story, paraId: engine.paragraphs(story)[0]!.paraId, offset: 0 }, 'Draft');
    if (split) engine.insertSectionBreak({ story: 'body', paraId: ids(engine)[2]!, offset: 5 }, 'nextPage'); };
  const remove: Change = engine => { expect(engine.setPartDocument(withoutHeader(engine.partDocument()), [engine.partStory(NEW)])).toBe(true); };
  const { pauses } = await saveWith({}, write, again);
  for (let turn = 0; turn < pauses; turn++) {
    const { first, second } = await saveWith({ [turn]: remove }, write, again);
    const named = Object.values(closing(first.text('word/document.xml'))).flat().includes(NEW), part = first.files['word/header-new.xml'] !== undefined;
    expect([turn, part, part && !first.text('word/header-new.xml').includes('Draft'), unheld(first)]).toEqual([turn, named, false, []]);
    if (turn === pauses - 1) expect(part).toBe(true);
    expect([turn, /header-new|rIdPartNew/.test(first.text('word/_rels/document.xml.rels') + first.text('[Content_Types].xml'))]).toEqual([turn, named]);
    expect([turn, Object.values(closing(second.text('word/document.xml'))).flat().filter(id => id === NEW), second.files['word/header-new.xml'] === undefined]).toEqual([turn, [], true]);
  }
}, TIMEOUT);

const END = 'rIdPartEnd';
const story = (engine: ResidentEngineSession) => engine.partStory(END);
const addsAtEnd = (type: 'default' | 'first'): Change => engine => {
  engine.beginUndoCapture();
  engine.addUndoBoundary();
  const document = engine.partDocument(), { document: body, headers, relationships } = document.package;
  expect(engine.setPartDocument({ ...document, package: { ...document.package, headers: new Map([...headers ?? [], [END, { type: 'header', hdrFtrType: type, content: [] }]]),
    relationships: new Map([...relationships ?? [], [END, { id: END, type: `${REL}/header`, target: 'header-end.xml' }]]),
    document: { ...body, finalSectionProperties: { ...body.finalSectionProperties, headerReferences: [{ type, rId: END }], ...type === 'first' ? { titlePg: true } : {} } } } })).toBe(true);
  engine.insertText({ story: story(engine), paraId: engine.paragraphs(story(engine))[0]!.paraId, offset: 0 }, 'Draft');
};
const addAtEnd = addsAtEnd('default');
const undoAtEnd: Change = engine => { while (engine.geometryReader.hasStory(story(engine))) expect(engine.undo()).toBe(true); };
const removeAtEnd: Change = engine => {
  const document = engine.partDocument(), { document: body } = document.package, without = <T>(map?: ReadonlyMap<string, T>) => new Map([...map ?? []].filter(([id]) => id !== END));
  expect(engine.setPartDocument({ ...document, package: { ...document.package, headers: without(document.package.headers), relationships: without(document.package.relationships),
    document: { ...body, finalSectionProperties: { ...body.finalSectionProperties, headerReferences: [] } } } }, [story(engine)])).toBe(true);
};
for (const [name, gone] of [['undone', undoAtEnd], ['removed', removeAtEnd]] as const) for (const [when, during, again] of [['added before', false, false], ['added and saved before', false, true], ['added in the same save', true, false]] as const)
  test(`a header of the last section, ${when}, is ${name} while the page saves, and the file has it whole or not at all`, async () => {
    const { pauses } = await saveWith({}, undefined, again);
    for (let turn = 0; turn < pauses; turn++) for (const added of during ? Array.from({ length: turn }, (_, at) => at) : [undefined]) {
      const { first, second } = await saveWith({ ...added === undefined ? {} : { [added]: addAtEnd }, [turn]: gone }, during ? undefined : addAtEnd, again);
      for (const [index, file] of [first, second].entries()) {
        const part = file.files['word/header-end.xml'] !== undefined, named = file.text('word/document.xml').includes(`"${END}"`);
        expect([added, turn, index, part, unheld(file)]).toEqual([added, turn, index, named, []]);
        expect([added, turn, index, file.text('word/_rels/document.xml.rels').includes(`"${END}"`), file.text('[Content_Types].xml').includes('/word/header-end.xml')]).toEqual([added, turn, index, named, named]);
        if (part) expect([added, turn, index, file.text('word/header-end.xml')]).toEqual([added, turn, 0, expect.stringContaining('Draft')]);
        expect([added, turn, index, closing(file.text('word/document.xml'))['Section one']]).toEqual([added, turn, index, [NEW]]);
      }
    }
  }, TIMEOUT);

test('a first header undone when its text is in the file stays in that file with its page set apart, and the next file has neither', async () => {
  const { pauses } = await saveWith({}), kept: number[] = [];
  for (let turn = 0; turn < pauses; turn++) {
    const { first, second } = await saveWith({ [turn]: undoAtEnd }, addsAtEnd('first'));
    if (first.files['word/header-end.xml']) kept.push(turn);
    expect([turn, first.files['word/header-end.xml'] === undefined || first.text('word/header-end.xml').includes('Draft') && first.text('word/document.xml').includes('<w:titlePg')]).toEqual([turn, true]);
    expect([turn, second.files['word/header-end.xml'] === undefined, /titlePg|rIdPartEnd/.test(second.text('word/document.xml'))]).toEqual([turn, true, false]);
  }
  expect(kept).toContain(pauses - 1);
}, TIMEOUT);

for (const split of [false, true]) test(`a new header ${split ? 'of two sections ' : ''}removed while the page saves leaves no part in the next file`, async () => {
  // A section break gives the section in front the header of the one it splits.
  const ready: Change | undefined = split ? engine => { engine.insertSectionBreak({ story: 'body', paraId: ids(engine)[2]!, offset: 5 }, 'nextPage'); } : undefined;
  const remove: Change = engine => { expect(engine.setPartDocument(withoutHeader(engine.partDocument()), [engine.partStory(NEW)])).toBe(true); };
  // The section in front goes as well, later in the same save.
  const join: Change = engine => { const [, zero, intro] = ids(engine); cut(engine, zero!, 12, intro!, 5); };
  const { pauses } = await saveWith({}, ready);
  for (let turn = 0; turn < pauses; turn++) for (let later = split ? turn + 1 : pauses; later <= pauses; later++) {
    const { first, second } = await saveWith({ [turn]: remove, ...(later < pauses ? { [later]: join } : {}) }, ready);
    for (const file of [first, second]) for (const id of Object.values(closing(file.text('word/document.xml'))).flat()) expect([turn, later, file.text('word/_rels/document.xml.rels')]).toEqual([turn, later, expect.stringContaining(`"${id}"`)]);
    for (const file of [first, second]) expect([turn, later, Object.keys(file.files).some(name => name.startsWith('word/header-new'))]).toEqual([turn, later, Object.values(closing(file.text('word/document.xml'))).flat().includes(NEW)]);
    expect([turn, later, Object.keys(second.files).filter(name => name.startsWith('word/header'))]).toEqual([turn, later, ['word/header1.xml']]);
    expect(second.text('word/document.xml') + second.text('[Content_Types].xml') + second.text('word/_rels/document.xml.rels')).not.toMatch(/header-new|rIdPartNew/);
  }
}, TIMEOUT);
