import { afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseDocx } from '../docx/parser';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { setDocumentWatermark } from '../docx/watermarkApi';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { BOTH, CHANGES, named, openPage, reference, sections } from './__fixtures__/followingSections';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { saveEditorDocument } from './editorSave';
import { createYrsSession } from './index';
import { closeCommandEngines, openCommandEngine, TIMEOUT } from './residentCommandTestSupport';
import { createResidentEngineSession, type ResidentEngineSession } from './residentEngineSession';
import { yrsToDocument } from './yrsToDocument';

let start: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  await openCommandEngine();
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(process.cwd(), 'packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm'))));
  start = await residentWorkerFactory({ transferBuffers: true });
}, 30_000);
afterEach(closeCommandEngines);

/** Gives section `at` a header of its own, as the page does. */
const nameHeader = (engine: ResidentEngineSession, at: number, rId: string) => {
  const document = engine.propertyDocument(), pkg = document.package, body = pkg.document, headerReferences = [{ type: 'default' as const, rId }];
  return engine.setPropertyDocument({ ...document, package: { ...pkg, document: { ...body, sections: body.sections!.map((section, index) => index === at ? { ...section, properties: { ...section.properties, headerReferences } } : section),
    ...(at === body.sections!.length - 1 ? { finalSectionProperties: { ...body.finalSectionProperties, headerReferences } } : {}) } } });
};

const PICTURE = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
/** The part the first picture of `xml` shows. */
const pictureOf = (xml: string, relationships: string) => {
  const id = /r:embed="([^"]*)"/.exec(xml)?.[1];
  return `word/${new RegExp(`<Relationship\\b(?=[^>]*\\bId="${id}")[^>]*\\bTarget="([^"]*)"`).exec(relationships)?.[1]}`;
};

for (const [name, { apply, to }] of Object.entries(CHANGES)) {
  for (const [state, options] of [['takes over its header', {}], ['names the header of the one before', { last: BOTH }], ['takes over its header, in a text with a comment', { comment: true }]] as const)
    test(`after new ${name} each section names what it did in a document whose last section ${state}`, async () => {
      const { bytes, source } = sections(options);
      const page = await openPage(start, bytes);
      try {
        expect(apply(page.engine)).toBe(true);
        for (let save = 0; save < 2; save += 1) {
          const xml = await page.text();
          expect(named(xml)).toEqual(named(source));
          expect(xml.slice(xml.lastIndexOf('<w:sectPr'))).toContain(to);
        }
        expect(page.engine.undo()).toBe(true);
        expect(named(await page.text())).toEqual(named(source));
      } finally { page.client.destroy(); }
    }, TIMEOUT);

  test(`after new ${name} the sections that take over a header follow the first one to another`, async () => {
    const page = await openPage(start, sections().bytes);
    try {
      expect(apply(page.engine)).toBe(true);
      const files = await page.files();
      files['word/document.xml'] = toBytes(new TextDecoder().decode(files['word/document.xml']).replace('r:id="rIdHeader"', 'r:id="rIdOther"'));
      const reopened = await parseDocx(new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(files)))), { preloadFonts: false });
      expect(reopened.package.document.sections?.map(({ properties }) => properties.headerReferences?.map(({ rId }) => rId))).toEqual([['rIdOther'], ['rIdOther'], ['rIdOther']]);
    } finally { page.client.destroy(); }
  }, TIMEOUT);
}

for (const together of [false, true]) test(`a last section names a header of its own once it has one, with margins ${together ? 'a colleague changes at the same time' : 'changed before'}`, async () => {
  const { bytes } = sections();
  const page = await openPage(start, bytes), colleague = await createResidentEngineSession(undefined, 9402);
  try {
    if (together) {
      colleague.openSourceDocx(bytes.slice(), { state: page.engine.encodeState() });
      expect(CHANGES.margins.apply(colleague)).toBe(true);
    } else expect(CHANGES.margins.apply(page.engine)).toBe(true);
    expect(nameHeader(page.engine, 2, 'rIdOther')).toBe(true);
    if (together) page.engine.applyUpdate(colleague.encodeStateAsUpdate(page.engine.encodeStateVector()));
    for (let save = 0; save < 2; save += 1) {
      const xml = await page.text(), references = named(xml);
      expect(references.slice(0, 2)).toEqual([['rIdHeader', 'rIdFooter'], []]);
      expect(references[2]).toContain('rIdOther');
      expect(references[2]).not.toContain('rIdHeader');
      expect(xml.slice(xml.lastIndexOf('<w:sectPr'))).toContain('w:left="2880"');
    }
  } finally { colleague.destroy(); page.client.destroy(); }
}, TIMEOUT);

test('a section that had a header of its own names the one of the section before when it is given that', async () => {
  const page = await openPage(start, sections({ last: reference('header', 'rIdOther') }).bytes);
  try {
    expect(nameHeader(page.engine, 2, 'rIdHeader')).toBe(true);
    expect(CHANGES.margins.apply(page.engine)).toBe(true);
    for (let save = 0; save < 2; save += 1) expect(named(await page.text())[2]).toContain('rIdHeader');
  } finally { page.client.destroy(); }
}, TIMEOUT);

test('a last section that takes over its header still follows when the document given to the save names that header', async () => {
  const { bytes, source } = sections();
  const page = await openPage(start, bytes);
  try {
    expect(CHANGES.margins.apply(page.engine)).toBe(true);
    const document = page.engine.partDocument(), body = document.package.document;
    const host = { ...document, package: { ...document.package, document: { ...body, finalSectionProperties: { ...body.finalSectionProperties, headerReferences: [{ type: 'default' as const, rId: 'rIdHeader' }] } } } };
    expect(named(await page.text(host))).toEqual(named(source));
  } finally { page.client.destroy(); }
}, TIMEOUT);

test('a save an app calls itself writes the header its document names in the last section', async () => {
  const session = await createYrsSession();
  session.seedFromDocx(sections().bytes);
  try {
    const document = yrsToDocument(session, session.materializeDocx()!), body = document.package.document;
    body.finalSectionProperties = { ...body.finalSectionProperties, headerReferences: [{ type: 'default', rId: 'rIdHeader' }] };
    const files = unzipContainer(new Uint8Array(await saveEditorDocument(session, document, [])));
    expect(named(new TextDecoder().decode(files['word/document.xml']))).toEqual([['rIdHeader', 'rIdFooter'], [], ['rIdHeader']]);
  } finally { session.destroy(); }
}, TIMEOUT);

test('a new picture in a header that later sections take over is in every save after new margins', async () => {
  const page = await openPage(start, sections().bytes);
  try {
    const story = 'hf:rIdHeader', { paraId } = page.engine.paragraphs(story)[0]!;
    page.engine.insertImage({ story, paraId, offset: 0 }, { alt: 'picture', width: 40, height: 20,
      src: PICTURE });
    expect(CHANGES.margins.apply(page.engine)).toBe(true);
    for (let save = 0; save < 3; save += 1) {
      const files = await page.files(), read = (path: string) => new TextDecoder().decode(files[path] ?? new Uint8Array());
      expect(Object.keys(files)).toContain(pictureOf(read('word/header1.xml'), read('word/_rels/header1.xml.rels')));
      expect(named(read('word/document.xml'))).toEqual([['rIdHeader', 'rIdFooter'], [], []]);
    }
  } finally { page.client.destroy(); }
}, TIMEOUT);

test('sections that are given the same new header one after the other both name it', async () => {
  const page = await openPage(start, sections().bytes);
  try {
    for (const at of [1, 0]) {
      expect(nameHeader(page.engine, at, 'rIdOther')).toBe(true);
      expect(named(await page.text())[1]).toContain('rIdOther');
    }
    expect(named(await page.text())[0]).toContain('rIdOther');
  } finally { page.client.destroy(); }
}, TIMEOUT);

test('a new watermark in a document without headers is in every section of the saved file', async () => {
  const page = await openPage(start, sections({ first: reference('footer', 'rIdFooter'), headers: false }).bytes);
  try {
    expect(page.engine.setPropertyDocument(setDocumentWatermark(page.engine.propertyDocument(), { kind: 'text', text: 'Draft', font: 'Arial', color: '#c0c0c0', semitransparent: true, layout: 'diagonal' }))).toBe(true);
    for (let save = 0; save < 2; save += 1) {
      const { headers, document } = (await parseDocx(new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(await page.files())))), { preloadFonts: false })).package;
      expect(document.sections).toHaveLength(3);
      for (const { properties } of document.sections!) expect(headers!.get(properties.headerReferences!.find(({ type }) => type === 'default')!.rId)).toHaveProperty('watermark.text', 'Draft');
    }
  } finally { page.client.destroy(); }
}, TIMEOUT);
