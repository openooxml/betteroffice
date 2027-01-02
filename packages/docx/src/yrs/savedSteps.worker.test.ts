// Every change of how a file is saved runs these: is what somebody did in the file, whichever way it is saved?
import { afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { setDocumentWatermark } from '../docx/watermarkApi';
import type { Document } from '../types/document';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { createDocxWorkerEditSession } from './createDocxWorkerEditSession';
import { hostSaveMetadata, mergeDocxHostMetadata, saveEditorDocument } from './editorSave';
import { createYrsSession, type YrsSession } from './index';
import { createDocxCommandConnection } from './residentCommandConnection';
import { closeCommandEngines, openCommandEngine, TIMEOUT } from './residentCommandTestSupport';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';
import { saveYrsDocx } from './saveYrsDocx';
import { yrsToDocument } from './yrsToDocument';

let start: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  await openCommandEngine();
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(process.cwd(), 'packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm'))));
  start = await residentWorkerFactory({ transferBuffers: true });
}, 30_000);
afterEach(closeCommandEngines);

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
type Files = Record<string, Uint8Array>;
const read = (files: Files, path: string) => new TextDecoder().decode(files[path] ?? new Uint8Array());

const line = (id: number, inner: string, section = '') => `<w:p w14:paraId="0000000${id}">${section && `<w:pPr>${section}</w:pPr>`}<w:r><w:t>Line ${id}</w:t></w:r>${inner}</w:p>`;
const SECTION = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>', mark = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
/** A field whose code stands in two runs. */
const FIELD = `${mark('begin')}<w:r><w:instrText xml:space="preserve"> PA</w:instrText></w:r><w:r><w:instrText xml:space="preserve">GE </w:instrText></w:r>${mark('separate')}<w:r><w:t>1</w:t></w:r>${mark('end')}`;
/** A smart tag of an older Word, which the document model does not hold: a change of the formatting alone leaves such a text as it is. */
const TAGGED = '<w:smartTag w:uri="urn:schemas-microsoft-com:office:smarttags" w:element="date"><w:r><w:t>today</w:t></w:r></w:smartTag>';
/** Documents by how a save takes their text from the file. */
const DOCUMENTS = {
  line_by_line: line(1, '') + line(2, FIELD),
  as_a_whole: line(1, '<w:r><w:t>words </w:t></w:r>') + line(2, FIELD),
  // Some programs write words without saying that the space at their end counts.
  as_a_whole_and_kept: line(1, '') + line(2, `<w:r><w:t>words </w:t></w:r>${TAGGED}`),
  as_a_whole_and_kept_with_two_sections: line(1, '') + line(2, `<w:r><w:t>words </w:t></w:r>${TAGGED}`, SECTION) + line(3, ''),
  with_a_section_that_ends_in_a_content_control: line(1, '') + `<w:sdt><w:sdtContent>${line(2, FIELD, SECTION)}</w:sdtContent></w:sdt>` + line(3, ''),
};
function documentBytes(text: string): Uint8Array {
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${TYPE}.document.main+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="r1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"/>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="${R}"><w:body>${text}${SECTION}</w:body></w:document>`)],
  ])));
}

/** With `server` as somebody who opens the document there. */
async function open(bytes: Uint8Array, server?: YrsSession) {
  const clientId = 9410, worker = start(clientId), client = new DocxSourceWorkerClient(worker);
  await client.openSource((server ? { bytes, collaboration: { clientId, initialUpdate: server.encodeState().slice() } } : { bytes, fieldsInChanges: true }) as never);
  const engine = worker.sessions[0]!, caret = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 0 };
  const initial = await client.commandInit({ session: 'steps', incarnation: 1, epoch: 1, readOnly: false, selection: { anchor: caret, focus: caret },
    fonts: [new Uint8Array(readFileSync('crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf'))],
    layoutInput: JSON.stringify({ bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
      measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' }, fontChains: { 'liberation sans|0|0': [0] } }, renderEnv: {} }),
    layoutWithRegions: true, layoutRevision: 1, extras: '{}' });
  const session = createDocxWorkerEditSession({ source: bytes, connection: await createDocxCommandConnection(client, initial),
    echo: { paint() {}, drop() {}, present() {} }, maxRecoveryAttempts: 0, recovery: { reopen: () => Promise.reject(new Error('Unexpected reopen')) } });
  const applied = async (kind: string, payload: object) => expect(await session.submit(kind as 'undo', payload as never).ack).toMatchObject({ status: 'applied' });
  const sections = (patch: object, section = 'final') => applied('setSectionProperties', { section, patch, expectVersion: engine.proposalEngine.version() });
  return { session, engine, caret, applied, sections, files: async (): Promise<Files> => unzipContainer(new Uint8Array((await client.save({ comments: [] })).bytes)) };
}
type Page = Awaited<ReturnType<typeof open>>;

const WATERMARK = { kind: 'text', text: 'DRAFT', font: 'Calibri', color: '#C0C0C0', semitransparent: true, layout: 'diagonal' } as const;
/** The words of the headers the sections of `files` name. */
const headers = (files: Files) => {
  const links = read(files, 'word/_rels/document.xml.rels');
  return Array.from(read(files, 'word/document.xml').matchAll(/<w:headerReference\b[^>]*r:id="([^"]*)"/g), ([, id]) => read(files, `word/${new RegExp(`Id="${id}"[^>]*Target="([^"]*)"|Target="([^"]*)"[^>]*Id="${id}"`).exec(links)?.slice(1).find(Boolean)}`));
};
const last = (files: Files) => /<w:sectPr\b(?:(?!<w:sectPr\b)[\s\S])*<\/w:sectPr>(?=\s*<\/w:body>)/.exec(read(files, 'word/document.xml'))?.[0] ?? '';
const first = (files: Files) => /<w:sectPr\b[\s\S]*?<\/w:sectPr>/.exec(read(files, 'word/document.xml'))?.[0] ?? '';
const final = (document: Document, patch: object): Document => hostSaveMetadata({ ...document, package: { ...document.package, document: { ...document.package.document, finalSectionProperties: { ...document.package.document.finalSectionProperties, ...patch } } } });

/** What somebody does, how it is told in a file, and the same as an app's own document says it. */
const STEPS: Record<string, { act: (page: Page) => Promise<unknown>; isIn: (files: Files) => boolean; host?: (document: Document) => Document }> = {
  a_header: {
    act: async page => {
      const before = new Set(page.engine.geometryReader.storyIds());
      await page.applied('ensurePart', { kind: 'header', variant: 'default', section: 'final', page: 0, expectVersion: page.engine.proposalEngine.version() });
      const story = page.engine.geometryReader.storyIds().find(id => !before.has(id))!, caret = { story, paraId: page.engine.paragraphs(story)[0]!.paraId, offset: 0 };
      await page.applied('insertText', { text: 'Added', selection: { anchor: caret, focus: caret } });
    },
    isIn: files => headers(files).some(words => words.includes('Added')),
  },
  a_watermark: {
    act: page => page.applied('setWatermark', { watermark: WATERMARK, expectVersion: page.engine.proposalEngine.version() }),
    isIn: files => headers(files).length > 0 && headers(files).every(words => words.includes('DRAFT')), host: document => hostSaveMetadata(setDocumentWatermark(document, WATERMARK)),
  },
  columns: { act: page => page.sections({ columnCount: 2, columnSpace: 720 }), isIn: files => /<w:cols\b[^>]*w:num="2"/.test(last(files)), host: document => final(document, { columnCount: 2, columnSpace: 720 }) },
  a_different_first_page: { act: page => page.sections({ titlePg: true }), isIn: files => last(files).includes('<w:titlePg'), host: document => final(document, { titlePg: true }) },
  footnote_columns: { act: page => page.sections({ footnoteColumns: 2 }), isIn: files => /footnoteColumns\b[^>]*"2"/.test(last(files)) && /xmlns:w15=/.test(read(files, 'word/document.xml')), host: document => final(document, { footnoteColumns: 2 }) },
  the_page_size: { act: page => page.sections({ pageWidth: 15000 }), isIn: files => last(files).includes('w:w="15000"'), host: document => final(document, { pageWidth: 15000 }) },
};
/** What somebody did to the text before. */
const BEFORE: Record<string, (page: Page) => Promise<unknown>> = {
  nothing: async () => {},
  typed: page => page.applied('insertText', { text: 'Typed ', selection: { anchor: page.caret, focus: page.caret } }),
  bold: page => page.applied('formatRange', { selection: { anchor: page.caret, focus: { ...page.caret, offset: 4 } }, delta: { bold: true } }),
};

/** The document as a server has it. */
async function serverOf(bytes: Uint8Array): Promise<YrsSession> {
  const session = await createYrsSession({ clientId: 9411 });
  session.openDocx(bytes, true);
  return session;
}

for (const [document, text] of Object.entries(DOCUMENTS)) for (const [name, step] of Object.entries(STEPS)) for (const [before, prepare] of Object.entries(BEFORE)) {
  test(`${name}_after_${before}_is_in_every_file_of_a_document_taken_${document}`, async () => {
    const bytes = documentBytes(text), missing: string[] = [];
    const check = (way: string, files: Files) => {
      const body = read(files, 'word/document.xml');
      if (!step.isIn(files)) missing.push(`${way}: ${name}`);
      if (before === 'typed' && !body.includes('Typed')) missing.push(`${way}: typed`);
      // A page size alone is set in the file as it is, and a text that would lose something stays there as in any save, which says so.
      if (before === 'bold' && !/<w:b\/>/.test(body) && !(name === 'the_page_size' && document.startsWith('as_a_whole_and_kept'))) missing.push(`${way}: bold`);
    };
    for (const server of [undefined, await serverOf(bytes)]) {
      const page = await open(bytes, server);
      try {
        await prepare(page);
        await step.act(page);
        for (let save = 1; save <= 2; save += 1) check(`${server ? 'shared' : 'alone'} ${save}`, await page.files());
        if (!server) continue;
        server.applyUpdate(page.engine.encodeStateAsUpdate());
        for (let save = 1; save <= 2; save += 1) check(`server ${save}`, await saveYrsDocx(server).then(({ bytes: saved }) => unzipContainer(saved), (error: Error) => { missing.push(`server refused: ${error.message}`); return {}; }));
      } finally { page.session.dispose(); server?.destroy(); closeCommandEngines(); }
    }
    if (step.host) {
      const session = await createYrsSession({ clientId: 9412 });
      try {
        session.openDocx(bytes, true);
        const opened = session.materializeDocx()!, paraId = session.paragraphs('body')[0]!.paraId;
        if (before === 'typed') session.insertText({ story: 'body', paraId, offset: 0 }, 'Typed ');
        if (before === 'bold') session.formatRange({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 4 } } as never, { bold: true } as never);
        const projected = yrsToDocument(session, mergeDocxHostMetadata(opened, step.host(hostSaveMetadata(opened))), undefined);
        check('editor', unzipContainer(new Uint8Array(await saveEditorDocument(session, projected, []))));
      } finally { session.destroy(); }
    }
    expect(missing).toEqual([]);
  }, TIMEOUT);
}

/** What stands beside a formatted word, each something the document model does not hold whole. */
const BESIDE: Record<string, string> = {
  a_smart_tag: TAGGED, a_field: FIELD, a_field_in_a_smart_tag: TAGGED.replace('<w:r><w:t>today</w:t></w:r>', FIELD),
  a_smart_tag_and_a_setting_it_does_not_know: TAGGED,
  a_part_it_does_not_read: `<w:customXml w:element="place"><w:r><w:t>here</w:t></w:r></w:customXml>${TAGGED}`,
};
const WORD = { anchor: 0, focus: 6 };
/** What somebody does to the word, and how its line says so. */
const FORMATS: Record<string, { act?: (page: Page, paraId: string) => Promise<unknown>; set?: (server: YrsSession, paraId: string) => unknown; isIn: (line: string) => boolean }> = {
  cleared: { act: (page, paraId) => page.applied('clearFormatting', { selection: { anchor: { story: 'body', paraId, offset: WORD.anchor }, focus: { story: 'body', paraId, offset: WORD.focus } } }), isIn: text => !/<w:(?:color|snapToGrid)\b/.test(text) },
  bold: { act: (page, paraId) => page.applied('formatRange', { selection: { anchor: { story: 'body', paraId, offset: WORD.anchor }, focus: { story: 'body', paraId, offset: WORD.focus } }, delta: { bold: true } }), isIn: text => /<w:b\/>/.test(text) },
  a_style: { act: (page, paraId) => page.applied('applyParagraphStyle', { selection: { anchor: { story: 'body', paraId, offset: 0 }, focus: { story: 'body', paraId, offset: 0 } }, styleId: 'Heading1' }), isIn: text => /<w:pStyle w:val="Heading1"\/>/.test(text) },
  // No command of the editor sets a language, a program does.
  in_another_language: { set: (server, paraId) => server.formatRange({ story: 'body', start: { paraId, offset: WORD.anchor }, end: { paraId, offset: WORD.focus } }, { language: { lang: 'de-DE' } }), isIn: text => /<w:lang\b[^>]*w:val="de-DE"/.test(text) },
  aligned: { act: (page, paraId) => page.applied('setParagraphAttrs', { selection: { anchor: { story: 'body', paraId, offset: 0 }, focus: { story: 'body', paraId, offset: 0 } }, attrs: { alignment: 'center' } }), isIn: text => /<w:jc w:val="center"\/>/.test(text) },
};
for (const [beside, words] of Object.entries(BESIDE)) for (const [format, { act, set, isIn }] of Object.entries(FORMATS)) for (const [name, step] of Object.entries(STEPS)) {
  // With the page size alone such a line stays as it is in any save, which says so.
  if (name === 'the_page_size') continue;
  test(`${format}_beside_${beside}_and_${name}_are_in_every_file`, async () => {
    const red = `<w:r><w:rPr>${beside.endsWith('not_know') ? '<w:snapToGrid w:val="0"/>' : ''}<w:color w:val="FF0000"/></w:rPr><w:t>Target</w:t></w:r>`, bytes = documentBytes(line(1, '') + `<w:p w14:paraId="0000000C">${red}${words}</w:p>` + line(3, FIELD)), missing: string[] = [];
    const opened = read(unzipContainer(bytes), 'word/document.xml').split(/(?<=<\/w:p>)/);
    const check = (way: string, files: Files) => {
      const lines = read(files, 'word/document.xml').split(/(?<=<\/w:p>)/), target = lines.find(text => text.includes('Target')) ?? '';
      if (!step.isIn(files)) missing.push(`${way}: ${name}`);
      if (!isIn(target)) missing.push(`${way}: ${format}`);
      if (name !== 'footnote_columns' && [0, 2].some(at => lines[at]!.slice(lines[at]!.indexOf('<w:p ')) !== opened[at]!.slice(opened[at]!.indexOf('<w:p ')))) missing.push(`${way}: another line is not as it was`);
    };
    for (const server of [undefined, await serverOf(bytes)]) {
      if (server && set) set(server, server.paragraphs('body')[1]!.paraId);
      if (!server && !act) continue;
      const page = await open(bytes, server);
      try {
        await act?.(page, page.engine.paragraphs('body')[1]!.paraId);
        await step.act(page);
        for (let save = 1; save <= 2; save += 1) check(`${server ? 'shared' : 'alone'} ${save}`, await page.files());
        if (!server) continue;
        server.applyUpdate(page.engine.encodeStateAsUpdate());
        check('server', unzipContainer((await saveYrsDocx(server)).bytes));
      } finally { page.session.dispose(); server?.destroy(); closeCommandEngines(); }
    }
    expect(missing).toEqual([]);
  }, TIMEOUT);
}

for (const [name, step] of Object.entries({ a_header: STEPS.a_header!, columns: STEPS.columns! })) test(`bold_in_more_lines_than_a_save_lists_is_in_all_of_them_beside_${name}`, async () => {
  const LINES = 230, bytes = documentBytes(Array.from({ length: LINES }, (_, at) => `<w:p w14:paraId="${(0xB0000 + at).toString(16).toUpperCase().padStart(8, '0')}"><w:r><w:t>Target</w:t></w:r>${BESIDE.a_part_it_does_not_read}</w:p>`).join('')), server = await serverOf(bytes), page = await open(bytes, server);
  const bold = (files: Files) => read(files, 'word/document.xml').split(/(?<=<\/w:p>)/).filter(text => text.includes('Target') && /<w:b\/>/.test(text)).length;
  try {
    const lines = page.engine.paragraphs('body');
    await page.applied('formatRange', { selection: { anchor: { story: 'body', paraId: lines[0]!.paraId, offset: 0 }, focus: { story: 'body', paraId: lines[LINES - 1]!.paraId, offset: 6 } }, delta: { bold: true } });
    await step.act(page);
    const files = await page.files();
    server.applyUpdate(page.engine.encodeStateAsUpdate());
    const { bytes: saved, structureDropped } = await saveYrsDocx(server);
    expect([bold(files), step.isIn(files), bold(unzipContainer(saved)), structureDropped?.find(({ part }) => part === 'word/document.xml')?.dropped.includes('w:customXml')]).toEqual([LINES, true, LINES, true]);
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

for (const [beside, words] of [['a_part_it_does_not_read', `<w:r><w:t xml:space="preserve">near </w:t></w:r>${BESIDE.a_part_it_does_not_read}`], ['words_that_are_not_taken_line_by_line', `<w:r><w:t>near </w:t></w:r>${BESIDE.a_part_it_does_not_read}`]] as const) for (const format of ['bold', 'cleared'] as const) for (const name of ['a_header', 'a_watermark', 'columns'] as const) {
  test(`${format}_beside_${beside}_stays_in_the_file_when_${name}_is_undone`, async () => {
    const red = '<w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>Target</w:t></w:r>', page = await open(documentBytes(line(1, '') + `<w:p w14:paraId="0000000C">${red}${words}</w:p>` + line(3, FIELD)));
    const isIn = async () => FORMATS[format]!.isIn(read(await page.files(), 'word/document.xml').split(/(?<=<\/w:p>)/).find(text => text.includes('Target')) ?? '');
    try {
      await FORMATS[format]!.act!(page, page.engine.paragraphs('body')[1]!.paraId);
      await STEPS[name]!.act(page);
      const held = [await isIn()];
      for (let steps = name === 'a_header' ? 2 : 1; steps > 0; steps -= 1) await page.applied('undo', {});
      for (let save = 0; save < 2; save += 1) held.push(await isIn());
      expect([held, STEPS[name]!.isIn(await page.files())]).toEqual([[true, true, true], false]);
    } finally { page.session.dispose(); }
  }, TIMEOUT);
}

test('a_smart_tag_in_the_line_that_closes_a_section_stays_when_a_margin_is_set_and_set_back', async () => {
  const bytes = documentBytes(line(1, TAGGED, SECTION.replace('</w:sectPr>', '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>')) + line(2, '')), server = await serverOf(bytes), page = await open(bytes, server), closing = page.engine.paragraphs('body')[0]!.paraId;
  try {
    for (const marginLeft of [1800, 1440]) {
      await page.sections({ marginLeft }, closing);
      server.applyUpdate(page.engine.encodeStateAsUpdate());
      for (const files of [await page.files(), unzipContainer((await saveYrsDocx(server)).bytes)]) expect([first(files).includes(`w:left="${marginLeft}"`), read(files, 'word/document.xml').includes(TAGGED)]).toEqual([true, true]);
    }
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

test('columns_of_the_first_section_are_in_every_file_of_a_document_taken_as_a_whole', async () => {
  const bytes = documentBytes(DOCUMENTS.as_a_whole_and_kept_with_two_sections), server = await serverOf(bytes), page = await open(bytes, server), closing = page.engine.paragraphs('body')[1]!.paraId;
  try {
    await page.sections({ columnCount: 2, columnSpace: 720 }, closing);
    server.applyUpdate(page.engine.encodeStateAsUpdate());
    const cols = (files: Files) => /<w:cols\b[^>]*w:num="2"/.test(first(files));
    expect([cols(await page.files()), cols(await page.files()), cols(unzipContainer((await saveYrsDocx(server)).bytes))]).toEqual([true, true, true]);
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

test('words_typed_beside_a_section_that_ends_in_a_content_control_leave_every_other_line_as_it_is_on_a_server', async () => {
  const bytes = documentBytes(DOCUMENTS.with_a_section_that_ends_in_a_content_control), server = await serverOf(bytes), page = await open(bytes, server);
  try {
    await BEFORE.typed!(page);
    server.applyUpdate(page.engine.encodeStateAsUpdate());
    const lines = (files: Files) => read(files, 'word/document.xml').split(/(?<=<\/w:p>)/), opened = lines(unzipContainer(bytes)), saved = lines(unzipContainer((await saveYrsDocx(server)).bytes));
    expect([saved.length, saved.filter((text, at) => text !== opened[at]).length, saved[0]!.includes('Typed ')]).toEqual([opened.length, 1, true]);
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);
