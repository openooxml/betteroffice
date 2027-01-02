import { afterEach, beforeAll, expect, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { createDocxWorkerEditSession } from './createDocxWorkerEditSession';
import { hostSaveMetadata } from './editorSave';
import { createYrsSession } from './index';
import { createDocxCommandConnection } from './residentCommandConnection';
import { closeCommandEngines, openCommandEngine, TIMEOUT } from './residentCommandTestSupport';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';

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

/** One to three sections; the first one names a header and a footer, or none with `bare`, and has a footnote and an endnote. A comment is on the last line, and `last` in the properties of the last section. */
function documentBytes({ sections = 1, bare = false, last = '', headerId = 'header1' } = {}) {
  const words = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`, notes = (kind: 'footnote' | 'endnote', text: string) => `<w:${kind}s xmlns:w="${W}"><w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}><w:${kind} w:id="1"><w:p>${words(text)}</w:p></w:${kind}></w:${kind}s>`;
  const parts: Record<string, readonly [string, string]> = {
    ...(bare ? {} : { header1: ['header', `<w:hdr xmlns:w="${W}"><w:p>${words('Header')}</w:p></w:hdr>`], footer1: ['footer', `<w:ftr xmlns:w="${W}"><w:p>${words('Footer')}</w:p></w:ftr>`] }),
    footnotes: ['footnotes', notes('footnote', 'Footnote')], endnotes: ['endnotes', notes('endnote', 'Endnote')],
    comments: ['comments', `<w:comments xmlns:w="${W}"><w:comment w:id="0" w:author="Reader" w:date="2026-01-01T00:00:00Z"><w:p>${words('Remark')}</w:p></w:comment></w:comments>`],
  };
  const section = (references: string, more = '') => `<w:sectPr>${references}<w:pgSz w:w="12240" w:h="15840"/>${more}</w:sectPr>`;
  const named = bare ? '' : `<w:headerReference w:type="default" r:id="${headerId}"/><w:footerReference w:type="default" r:id="footer1"/>`;
  const line = (id: number, inner: string, properties = '') => `<w:p w14:paraId="0000000${id}">${properties && `<w:pPr>${properties}</w:pPr>`}${inner}</w:p>`;
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${TYPE}.document.main+xml"/>${Object.entries(parts).map(([name, [kind]]) => `<Override PartName="/word/${name}.xml" ContentType="${TYPE}.${kind}+xml"/>`).join('')}</Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="r1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships">${Object.entries(parts).map(([name, [kind]]) => `<Relationship Id="${name === 'header1' ? headerId : name}" Type="${R}/${kind}" Target="${name}.xml"/>`).join('')}</Relationships>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="${R}"><w:body>${line(1, `${words('Body')}<w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r>`)}${sections > 1 ? line(2, words('Closes'), section(named)) : ''}${sections > 2 ? line(4, words('Middle'), section('')) : ''}${line(3, `<w:commentRangeStart w:id="0"/>${words('End')}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>`)}${section(sections > 1 ? '' : named, last)}</w:body></w:document>`)],
    ...Object.entries(parts).map(([name, [, xml]]) => [`word/${name}.xml`, toBytes(xml)] as [string, Uint8Array]),
  ])));
}

/** With `recovered` as the editor opens a document again whose worker is gone, from its last checkpoint. */
async function open(bytes = documentBytes(), state?: Uint8Array, clientId = 9310, recovered?: Uint8Array) {
  const worker = start(clientId), client = new DocxSourceWorkerClient(worker);
  await client.openSource(recovered ? { bytes, state: recovered } : { bytes, collaboration: { clientId, initialUpdate: state } });
  const engine = worker.sessions[0]!, paragraphs = engine.paragraphs('body');
  const at = { story: 'body', paraId: paragraphs[0]!.paraId, offset: 2 };
  const initial = await client.commandInit({ session: `replica-${clientId}`, incarnation: 1, epoch: 1, readOnly: false, selection: { anchor: at, focus: at },
    fonts: [new Uint8Array(readFileSync('crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf'))],
    layoutInput: JSON.stringify({ bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
      measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' }, fontChains: { 'liberation sans|0|0': [0] } }, renderEnv: {} }),
    layoutWithRegions: true, layoutRevision: 1, extras: '{}' });
  const session = createDocxWorkerEditSession({ source: bytes, connection: await createDocxCommandConnection(client, initial),
    echo: { paint() {}, drop() {}, present() {} }, maxRecoveryAttempts: 0, recovery: { reopen: () => Promise.reject(new Error('Unexpected reopen')) } });
  const send = (kind: string, payload: object) => session.submit(kind as 'undo', payload as never).ack as Promise<{ status: string; reason?: string }>;
  const applied = async (kind: string, payload: object) => expect(await send(kind, payload)).toMatchObject({ status: 'applied' });
  const version = () => engine.proposalEngine.version();
  const insert = (story: string, text: string) => {
    const caret = { story, paraId: engine.paragraphs(story)[0]!.paraId, offset: 0 };
    return applied('insertText', { text, selection: { anchor: caret, focus: caret } });
  };
  /** Page width by a program's edit or by the dialog. */
  const setWidth = (way: 'program' | 'dialog', section = 'final', pageWidth = 15000) => way === 'dialog'
    ? applied('setSectionProperties', { section, patch: { pageWidth }, expectVersion: version() })
    : applied('applyEdits', { request: { expectVersion: version(), steps: [{ op: 'setSectionProperties', section, properties: { pageWidth } }] } });
  /** Adds a part and types into it. */
  const add = async (kind: 'header' | 'footer', variant: string, section = 'final') => {
    const before = new Set(engine.geometryReader.storyIds());
    await applied('ensurePart', { kind, variant, section, page: 0, expectVersion: version() });
    const story = engine.geometryReader.storyIds().find(id => !before.has(id))!;
    await insert(story, ADDED);
    return story;
  };
  const parts = async () => unzipContainer(new Uint8Array((await client.save({ comments: engine.partDocument().package.document.comments ?? [] })).bytes));
  /** What the next file holds: the texts, and by section its width and the parts it names with their types. */
  const saved = async () => {
    const files = await parts(), read = (path: string) => new TextDecoder().decode(files[path]!);
    const targets = new Map(Array.from(read('word/_rels/document.xml.rels').matchAll(/<Relationship\b[^>]*>/g), ([tag]) => [/\bId="([^"]*)"/.exec(tag)![1], /Target="([^"]*)"/.exec(tag)![1]]));
    const text = (name: string) => files[`word/${name}`] ? Array.from(read(`word/${name}`).matchAll(/<w:t\b[^>]*>([^<]*)/g), ([, words]) => words).join('').trim() : undefined;
    // IDs the main document names without a relationship, relationships and content types without a part.
    const broken = [...Array.from(read('word/document.xml').matchAll(/\br:(?:id|embed)="([^"]*)"/g), ([, id]) => id!).filter(id => !targets.has(id)),
      ...[...targets.values()].filter(target => !files[`word/${target}`]), ...Array.from(read('[Content_Types].xml').matchAll(/PartName="\/([^"]*)"/g), ([, name]) => name!).filter(name => !files[name])];
    return { broken, body: text('document.xml'), footnotes: text('footnotes.xml'), endnotes: text('endnotes.xml'), comments: text('comments.xml'), sections: Array.from(read('word/document.xml').matchAll(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g), ([xml]) => ({
      width: /w:w="(\d+)"/.exec(xml)?.[1], parts: Array.from(xml.matchAll(/<w:(header|footer)Reference\b[^>]*>/g), ([tag, kind]) => `${/w:type="(\w+)"/.exec(tag)![1]} ${kind}: ${text(targets.get(/r:id="([^"]*)"/.exec(tag)![1])!)}`).sort(),
    })) };
  };
  return { client, session, engine, at, send, applied, insert, setWidth, add, parts, saved, version };
}

const ADDED = 'Added words', OPENED = ['default footer: Footer', 'default header: Header'];
const TEXTS = { broken: [] as string[], body: 'BodyEnd', footnotes: 'Footnote', endnotes: 'Endnote', comments: 'Remark' };

for (const step of ['page_setup', 'a_section_break'] as const) for (const who of ['a_program', 'a_program_that_shares_the_document'] as const) {
  test(`every_text_is_in_the_file_after_${step}_by_${who}`, async () => {
    const bytes = documentBytes(), other = await createYrsSession({ clientId: 9311 });
    other.openDocx(bytes, true);
    const page = await open(bytes, other.encodeState().slice());
    try {
      const steps = [step === 'page_setup' ? { op: 'setSectionProperties', section: 'final', properties: { pageWidth: 15000 } } as const
        : { op: 'insertSectionBreakAfter', target: { story: 'body', paraId: page.at.paraId }, kind: 'nextPage' } as const];
      if (who === 'a_program') await page.applied('applyEdits', { request: { expectVersion: page.version(), steps } });
      else {
        expect(other.applyEdits({ expectVersion: other.version(), steps })).toMatchObject({ ok: true });
        await page.applied('applyRemoteUpdate', { update: other.encodeStateAsUpdate().slice().buffer });
      }
      for (let save = 0; save < 2; save += 1) {
        const file = await page.saved();
        expect(file).toMatchObject(TEXTS);
        expect(file.sections[0]!.parts).toEqual(OPENED);
      }
    } finally { page.session.dispose(); other.destroy(); }
  }, TIMEOUT);
}

for (const way of ['program', 'dialog'] as const) for (const kind of ['header', 'footer'] as const) for (const variant of ['default', 'first', 'even'] as const) {
  test(`a_${variant}_${kind}_can_be_added_after_page_setup_by_the_${way}`, async () => {
    const page = await open(documentBytes({ bare: variant === 'default' }));
    try {
      await page.setWidth(way);
      const story = await page.add(kind, variant);
      const others = variant === 'default' ? [] : OPENED, whole = { ...TEXTS, sections: [{ width: '15000', parts: [...others, `${variant} ${kind}: ${ADDED}`].sort() }] };
      for (let save = 0; save < 2; save += 1) expect(await page.saved()).toEqual(whole);
      let steps = 0;
      for (; steps < 6 && page.engine.geometryReader.hasStory(story); steps += 1) await page.applied('undo', {});
      expect((await page.saved()).sections).toMatchObject([{ width: '15000' }]);
      await page.applied('undo', {});
      expect((await page.saved()).sections).toMatchObject([{ width: '12240' }]);
      for (steps += 1; steps > 0; steps -= 1) await page.applied('redo', {});
      expect(await page.saved()).toEqual(whole);
    } finally { page.session.dispose(); }
  }, TIMEOUT);
}

for (const set of ['first', 'final'] as const) for (const added of ['first', 'final'] as const) test(`a_header_added_to_the_${added}_section_after_a_program_set_the_width_of_the_${set}_one`, async () => {
  const page = await open(documentBytes({ sections: 2 }));
  try {
    const id = (section: 'first' | 'final') => section === 'final' ? 'final' : page.engine.paragraphs('body')[1]!.paraId;
    await page.setWidth('program', id(set));
    await page.add('header', 'first', id(added));
    const [first, final] = (await page.saved()).sections;
    expect([first!.width, final!.width]).toEqual(set === 'first' ? ['15000', '12240'] : ['12240', '15000']);
    expect((added === 'first' ? first : final)!.parts).toContain(`first header: ${ADDED}`);
    expect(first!.parts).toEqual(expect.arrayContaining(OPENED));
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('a_header_goes_into_each_section_after_a_program_put_a_section_break_and_set_the_width_of_the_last_one', async () => {
  const page = await open(documentBytes({ sections: 2 }));
  try {
    await page.applied('applyEdits', { request: { expectVersion: page.version(), steps: [{ op: 'insertSectionBreakAfter', target: { story: 'body', paraId: page.at.paraId }, kind: 'nextPage' }] } });
    await page.setWidth('program');
    const before = (await page.saved()).sections, closing = page.engine.paragraphs('body').slice(0, 2).map(({ paraId }) => paraId);
    expect(before.map(({ width }) => width)).toEqual(['12240', '12240', '15000']);
    for (const [index, section] of [...closing, 'final'].entries()) {
      await page.add('header', 'first', section);
      const { broken, sections } = await page.saved();
      expect([broken, sections.map(({ width, parts }) => [width, parts.filter(part => part.startsWith('first header')).length])]).toEqual([[], before.map(({ width }, at) => [width, Number(at <= index)])]);
      expect(sections.map(({ parts }) => parts.filter(part => !part.startsWith('first header')))).toEqual(before.map(({ parts }) => parts));
    }
  } finally { page.session.dispose(); }
}, TIMEOUT);

for (const between of ['nothing', 'a_header'] as const) test(`the_width_a_program_gave_the_first_section_alone_stays_when_the_dialog_sets_the_last_one_with_${between}_in_between`, async () => {
  const page = await open(documentBytes({ sections: 3 }));
  try {
    await page.setWidth('program', page.engine.paragraphs('body')[1]!.paraId);
    if (between === 'a_header') await page.add('header', 'even');
    const parts = (await page.saved()).sections.map(({ parts }) => parts);
    await page.setWidth('dialog', 'final', 17000);
    expect((await page.saved()).sections).toEqual(['15000', '12240', '17000'].map((width, index) => ({ width, parts: parts[index]! })));
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('words_typed_into_a_header_after_page_setup_by_a_program_are_in_every_file', async () => {
  const page = await open();
  try {
    await page.setWidth('program');
    for (let save = 0; save < 2; save += 1) expect((await page.saved()).sections).toEqual([{ width: '15000', parts: OPENED }]);
    await page.insert('hf:header1', 'Changed ');
    const whole = { ...TEXTS, sections: [{ width: '15000', parts: ['default footer: Footer', 'default header: Changed Header'] }] };
    expect(await page.saved()).toEqual(whole);
    await page.insert('body', 'Typed ');
    for (let save = 0; save < 2; save += 1) expect(await page.saved()).toEqual({ ...whole, body: 'Typed BodyEnd' });
  } finally { page.session.dispose(); }
}, TIMEOUT);

for (const saved of [true, false]) test(`words_typed_into_a_header_and_a_footnote_before_page_setup_by_a_program_are_in_every_file_${saved ? 'saved_before' : 'not_saved_before'}`, async () => {
  const page = await open();
  try {
    await page.insert('hf:header1', 'Changed ');
    await page.insert('fn:1', 'Changed ');
    if (saved) await page.saved();
    await page.setWidth('program');
    const whole = { ...TEXTS, footnotes: 'Changed Footnote', sections: [{ width: '15000', parts: ['default footer: Footer', 'default header: Changed Header'] }] };
    for (let save = 0; save < 2; save += 1) expect(await page.saved()).toEqual(whole);
    await page.insert('body', 'Typed ');
    for (let save = 0; save < 2; save += 1) expect(await page.saved()).toEqual({ ...whole, body: 'Typed BodyEnd' });
  } finally { page.session.dispose(); }
}, TIMEOUT);

for (const saved of [true, false]) test(`words_typed_into_a_header_are_in_every_file_after_a_recovery_and_page_setup_by_a_program_${saved ? 'saved_before' : 'not_saved_before'}`, async () => {
  const bytes = documentBytes(), page = await open(bytes);
  let state: Uint8Array;
  try {
    await page.insert('hf:header1', 'Changed ');
    if (saved) await page.saved();
    state = new Uint8Array((await page.client.checkpoint()).state).slice();
  } finally { page.session.dispose(); }
  const again = await open(bytes, undefined, 9313, state);
  try {
    await again.setWidth('program');
    await again.insert('body', 'Typed ');
    for (let save = 0; save < 2; save += 1) expect(await again.saved()).toEqual({ ...TEXTS, body: 'Typed BodyEnd', sections: [{ width: '15000', parts: ['default footer: Footer', 'default header: Changed Header'] }] });
  } finally { again.session.dispose(); }
}, TIMEOUT);

const PIXEL = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const PAGES = ['default', 'first', 'even'] as const;

/** A header and a footer for every kind of page, each with its words, a page number and a picture. */
function pagesBytes() {
  const files = unzipContainer(documentBytes()), edit = (path: string, change: (xml: string) => string) => { files[path] = toBytes(change(new TextDecoder().decode(files[path]!))); };
  const field = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`, names = (['header', 'footer'] as const).flatMap(kind => PAGES.map((page, at) => ({ kind, page, name: `${kind}${at + 1}` })));
  const picture = '<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="9525" cy="9525"/><wp:docPr id="7" name="Logo"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="0" name="Logo"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="logo"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9525" cy="9525"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  for (const { kind, page, name } of names) {
    const root = kind === 'header' ? 'hdr' : 'ftr';
    files[`word/${name}.xml`] = toBytes(`<w:${root} xmlns:w="${W}" xmlns:r="${R}"><w:p><w:r><w:t xml:space="preserve">${page} ${kind} </w:t></w:r>${field('begin')}<w:r><w:instrText>PAGE</w:instrText></w:r>${field('separate')}<w:r><w:t>1</w:t></w:r>${field('end')}${picture}</w:p></w:${root}>`);
    files[`word/_rels/${name}.xml.rels`] = toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="logo" Type="${R}/image" Target="media/logo.png"/></Relationships>`);
  }
  files['word/media/logo.png'] = Uint8Array.from(atob(PIXEL), char => char.charCodeAt(0));
  files['word/settings.xml'] = toBytes(`<w:settings xmlns:w="${W}"><w:evenAndOddHeaders/></w:settings>`);
  const added = names.filter(({ page }) => page !== 'default');
  edit('[Content_Types].xml', xml => xml.replace('</Types>', `<Default Extension="png" ContentType="image/png"/><Override PartName="/word/settings.xml" ContentType="${TYPE}.settings+xml"/>${added.map(({ kind, name }) => `<Override PartName="/word/${name}.xml" ContentType="${TYPE}.${kind}+xml"/>`).join('')}</Types>`));
  edit('word/_rels/document.xml.rels', xml => xml.replace('</Relationships>', `<Relationship Id="settings" Type="${R}/settings" Target="settings.xml"/>${added.map(({ kind, name }) => `<Relationship Id="${name}" Type="${R}/${kind}" Target="${name}.xml"/>`).join('')}</Relationships>`));
  edit('word/document.xml', xml => xml.replace(/<w:sectPr>.*?<w:pgSz/, `<w:sectPr>${names.map(({ kind, page, name }) => `<w:${kind}Reference w:type="${page}" r:id="${name}"/>`).join('')}<w:pgSz`).replace('</w:sectPr>', '<w:titlePg/></w:sectPr>'));
  return new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(files))));
}

for (const left of ['all', 'some'] as const) test(`${left}_headers_footers_and_notes_an_app_left_out_of_a_save_are_whole_after_page_setup_by_a_program`, async () => {
  const bytes = pagesBytes(), other = await createYrsSession({ clientId: 9311 }), page = await open(bytes);
  try {
    const host = hostSaveMetadata(other.openDocx(bytes, true).document), { package: listed } = host;
    if (left === 'all') for (const kind of ['headers', 'footers', 'footnotes', 'endnotes'] as const) delete listed[kind];
    else for (const kind of ['headers', 'footers'] as const) listed[kind] = new Map([...listed[kind]!].slice(1));
    for (let round = 0; round < 2; round += 1) {
      await page.client.save({ comments: page.engine.partDocument().package.document.comments ?? [], host });
      await page.setWidth('program', 'final', 15000 + round * 100);
      for (let save = 0; save < 2; save += 1) {
        const { sections, ...texts } = await page.saved(), files = await page.parts();
        expect(texts).toEqual(TEXTS);
        expect(sections).toEqual([{ width: String(15000 + round * 100), parts: (['footer', 'header'] as const).flatMap(kind => PAGES.map(name => `${name} ${kind}: ${name} ${kind} 1`)).sort() }]);
        for (const kind of ['header', 'footer']) for (const at of [1, 2, 3]) {
          const xml = new TextDecoder().decode(files[`word/${kind}${at}.xml`]!);
          expect([xml.split('PAGE').length - 1, xml.split('<w:drawing').length - 1, /r:embed="([^"]*)"/.exec(xml)?.[1]]).toEqual([1, 1, 'logo']);
        }
      }
    }
  } finally { page.session.dispose(); other.destroy(); }
}, TIMEOUT);

/** The document a reader of `bytes` holds. */
async function parsed(bytes: Uint8Array) {
  const reader = await createYrsSession({ clientId: 9312 });
  try { reader.openDocx(bytes, true); return reader.materializeDocx()!; } finally { reader.destroy(); }
}

for (const [name, path, targets] of [['one_file', 'word/header1.xml', ['header1.xml', './header1.xml']], ['a_file_no_url_can_name', 'a^b/header1.xml', ['/a^b/header1.xml', '//a^b/header1.xml']]] as const) test(`words_typed_into_a_header_two_references_name_stay_after_an_app_listed_one_of_them_in_${name}`, async () => {
  const files = unzipContainer(documentBytes({ last: '<w:titlePg/>' })), edit = (path: string, from: string, to: string) => { files[path] = toBytes(new TextDecoder().decode(files[path]!).replace(from, to)); };
  edit('word/_rels/document.xml.rels', 'Target="header1.xml"', `Target="${targets[0]}"`);
  edit('word/_rels/document.xml.rels', '</Relationships>', `<Relationship Id="again" Type="${R}/header" Target="${targets[1]}"/></Relationships>`);
  edit('word/document.xml', '<w:footerReference', '<w:headerReference w:type="first" r:id="again"/><w:footerReference');
  edit('[Content_Types].xml', '/word/header1.xml', `/${path}`);
  const part = files['word/header1.xml']!; delete files['word/header1.xml']; files[path] = part;
  const page = await open(new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(files)))));
  const save = async (host?: Awaited<ReturnType<typeof parsed>>) => new Uint8Array((await page.client.save({ comments: page.engine.partDocument().package.document.comments ?? [], host })).bytes);
  const header = (file: Uint8Array) => Array.from(new TextDecoder().decode(unzipContainer(file)[path]!).matchAll(/<w:t\b[^>]*>([^<]*)/g), ([, words]) => words).join('');
  try {
    await page.insert('hf:header1', 'New ');
    const host = hostSaveMetadata({ ...page.engine.partDocument() });
    host.package = { ...host.package, headers: new Map([...host.package.headers!].filter(([id]) => id !== 'again')) };
    let file = await save(host);
    expect(header(file)).toBe('New Header');
    for (const next of ['parsed', 'own'] as const) {
      await page.insert('body', 'Typed ');
      file = await save(next === 'parsed' ? hostSaveMetadata(await parsed(file)) : undefined);
      expect(header(file)).toBe('New Header');
    }
  } finally { page.session.dispose(); }
}, TIMEOUT);

/** The footnote stands inside custom XML. */
function wrappedNoteBytes() {
  const files = unzipContainer(documentBytes()), notes = new TextDecoder().decode(files['word/footnotes.xml']!);
  files['word/footnotes.xml'] = toBytes(notes.replace(/(<w:footnote w:id="1">)([\s\S]*?)(<\/w:footnote>)/, '$1<w:customXml w:uri="urn:kept" w:element="kept">$2</w:customXml>$3'));
  return new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(files))));
}

test('a_save_that_names_no_changed_text_rewrites_no_note_and_forgets_no_word_of_a_header', async () => {
  const bytes = wrappedNoteBytes(), host = hostSaveMetadata(await parsed(bytes)), page = await open(bytes);
  const save = async (listed: typeof host, stories: string[]) => {
    const files = unzipContainer(new Uint8Array((await page.client.save({ comments: host.package.document.comments ?? [], host: listed, stories })).bytes));
    return (name: string) => new TextDecoder().decode(files[`word/${name}.xml`]!);
  };
  try {
    const peer = await open(bytes, page.engine.encodeState().slice(), 9313);
    await peer.insert('hf:header1', 'New ');
    page.engine.applyUpdate(peer.engine.encodeStateAsUpdate().slice());
    peer.session.dispose();
    await save({ ...host, package: { ...host.package, headers: undefined, footnotes: undefined } }, []);
    await page.insert('body', 'Typed ');
    const read = await save(host, ['body']);
    expect(read('footnotes')).toContain('urn:kept');
    expect(read('footnotes')).toContain('Footnote');
    expect(Array.from(read('header1').matchAll(/<w:t\b[^>]*>([^<]*)/g), ([, words]) => words).join('')).toBe('New Header');
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('a_note_nobody_changed_stays_as_it_is_while_an_app_leaves_the_header_out', async () => {
  const page = await open(wrappedNoteBytes());
  try {
    const host = hostSaveMetadata({ ...page.engine.partDocument() });
    host.package = { ...host.package, headers: undefined };
    for (const listed of [host, host, undefined]) {
      await page.insert('body', 'Typed ');
      const saved = unzipContainer(new Uint8Array((await page.client.save({ comments: page.engine.partDocument().package.document.comments ?? [], host: listed })).bytes));
      const xml = new TextDecoder().decode(saved['word/footnotes.xml']!);
      expect([xml.includes('urn:kept'), xml.includes('Footnote'), xml.includes('<w:separator/>')]).toEqual([true, true, true]);
    }
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('a_header_stays_whatever_its_relationship_is_called_after_page_setup_by_a_program', async () => {
  const page = await open(documentBytes({ headerId: 'constructor' }));
  try {
    await page.setWidth('program');
    await page.add('header', 'first');
    expect(await page.saved()).toEqual({ ...TEXTS, sections: [{ width: '15000', parts: [...OPENED, `first header: ${ADDED}`].sort() }] });
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('a_header_nobody_touches_stays_whatever_its_relationship_is_called_after_page_setup_by_a_program', async () => {
  const page = await open(documentBytes({ headerId: 'constructor' }));
  try {
    await page.setWidth('program');
    for (let save = 0; save < 2; save += 1) expect(await page.saved()).toEqual({ ...TEXTS, sections: [{ width: '15000', parts: OPENED }] });
  } finally { page.session.dispose(); }
}, TIMEOUT);

for (const [name, properties, holds] of [['width', { pageWidth: 15000 }, 'w:w="15000"'], ['margin', { margins: { left: 2880 } }, 'w:left="2880"'], ['landscape_page', { orientation: 'landscape', pageWidth: 15840, pageHeight: 12240 }, 'w:orient="landscape"']] as const)
  for (const between of ['nothing', 'a_header', 'a_header_and_another_program'] as const) test(`the_${name}_a_program_gave_the_first_section_stays_when_the_dialog_sets_the_last_one_with_${between}_in_between`, async () => {
    const page = await open(documentBytes({ sections: 2 }));
    try {
      const first = page.engine.paragraphs('body')[1]!.paraId;
      const program = (section: string, properties: object) => page.applied('applyEdits', { request: { expectVersion: page.version(), steps: [{ op: 'setSectionProperties', section, properties }] } });
      const mark = async () => /<w:sectPr\b[\s\S]*?<\/w:sectPr>/.exec(new TextDecoder().decode((await page.parts())['word/document.xml']))![0];
      await program(first, properties);
      await program('final', { pageWidth: 16000 });
      if (between !== 'nothing') await page.add('header', 'even', between === 'a_header' ? 'final' : first);
      if (between === 'a_header_and_another_program') await program(first, { pageHeight: 14000 });
      const before = await mark();
      expect(before).toContain(holds);
      await page.setWidth('dialog', 'final', 17000);
      expect(await mark()).toBe(before);
      expect((await page.saved()).sections[1]!.width).toBe('17000');
    } finally { page.session.dispose(); }
  }, TIMEOUT);

for (const who of ['the_person', 'somebody_else'] as const) test(`a_section_whose_line_end_${who}_deleted_with_its_text_leaves_no_header_after_page_setup_by_a_program`, async () => {
  const page = await open(documentBytes({ sections: 2 }));
  try {
    await page.setWidth('program');
    const paragraphs = page.engine.paragraphs('body').map(({ paraId }) => paraId), names = (of: string) => page.engine.partDocument().package.document.sections?.at(-1)?.properties.headerReferences?.some(({ rId }) => rId === of) ?? false;
    names('header1');
    const range = { story: 'body', start: { paraId: paragraphs[0]!, offset: 2 }, end: { paraId: paragraphs[2]!, offset: 1 } };
    if (who === 'the_person') page.engine.deleteRange(range);
    else {
      const other = await open(documentBytes({ sections: 2 }), page.engine.encodeState().slice(), 9312);
      other.engine.deleteRange(range);
      await page.applied('applyRemoteUpdate', { update: other.engine.encodeStateAsUpdate(page.engine.encodeStateVector()).slice().buffer });
      other.session.dispose();
    }
    expect([page.engine.paragraphs('body').length, names('header1')]).toEqual([1, false]);
    await page.add('header', 'default');
    const { broken, sections } = await page.saved();
    expect([broken, sections]).toEqual([[], [{ width: '15000', parts: [`default header: ${ADDED}`] }]]);
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('a_section_whose_line_end_was_deleted_with_its_text_has_its_header_again_after_undo_beside_page_setup_by_a_program', async () => {
  const page = await open(documentBytes({ sections: 2 }));
  try {
    await page.setWidth('program');
    const before = await page.saved(), paragraphs = page.engine.paragraphs('body').map(({ paraId }) => paraId);
    page.engine.beginUndoCapture();
    page.engine.addUndoBoundary();
    page.engine.deleteRange({ story: 'body', start: { paraId: paragraphs[0]!, offset: 2 }, end: { paraId: paragraphs[2]!, offset: 1 } });
    expect((await page.saved()).sections).toHaveLength(1);
    expect(page.engine.undo()).toBe(true);
    expect(await page.saved()).toEqual(before);
    expect(await page.send('openPart', { kind: 'header', variant: 'default', section: paragraphs[1], page: 0, expectVersion: page.version() })).toMatchObject({ status: 'noop' });
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('a_header_can_be_added_after_a_program_put_a_section_break', async () => {
  const page = await open();
  try {
    await page.applied('applyEdits', { request: { expectVersion: page.version(), steps: [{ op: 'insertSectionBreakAfter', target: { story: 'body', paraId: page.at.paraId }, kind: 'nextPage' }] } });
    await page.add('header', 'first');
    const { sections, ...texts } = await page.saved();
    expect(texts).toEqual(TEXTS);
    expect(sections.map(({ parts }) => parts)).toEqual([OPENED, [...OPENED, `first header: ${ADDED}`].sort()]);
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('a_program_can_put_a_section_break_before_a_last_section_with_settings_the_editor_does_not_know', async () => {
  const page = await open(documentBytes({ sections: 2, last: '<w:textDirection w:val="tbRl"/>' }));
  try {
    await page.applied('applyEdits', { request: { expectVersion: page.version(), steps: [{ op: 'insertSectionBreakAfter', target: { story: 'body', paraId: page.at.paraId }, kind: 'nextPage' }] } });
    const { sections, footnotes, endnotes } = await page.saved();
    expect({ footnotes, endnotes }).toEqual({ footnotes: 'Footnote', endnotes: 'Endnote' });
    expect(sections).toHaveLength(3);
    expect(sections[2]!.parts).toEqual([]);
  } finally { page.session.dispose(); }
}, TIMEOUT);

for (const set of ['the_one_before', 'the_last_one'] as const) test(`a_section_opens_the_header_it_takes_over_after_a_program_set_the_width_of_${set}`, async () => {
  const page = await open(documentBytes({ sections: 3 }));
  try {
    const [first, middle] = page.engine.paragraphs('body').slice(1, 3).map(({ paraId }) => paraId), stories = page.engine.geometryReader.storyIds();
    await page.setWidth('program', set === 'the_last_one' ? 'final' : first);
    for (const kind of ['openPart', 'ensurePart']) expect(await page.send(kind, { kind: 'header', variant: 'default', section: set === 'the_last_one' ? 'final' : middle, page: 0, expectVersion: page.version() })).toMatchObject({ status: 'noop' });
    expect(page.engine.geometryReader.storyIds()).toEqual(stories);
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('a_guest_reads_the_width_a_program_gave_each_section', async () => {
  const bytes = documentBytes({ sections: 2 }), first = await createYrsSession({ clientId: 9311 });
  first.openDocx(bytes, true);
  try {
    first.setSectionProperties(1, { pageWidth: 15000 });
    first.setSectionProperties('final', { pageWidth: 16000 });
    const guest = await open(bytes, first.encodeState().slice());
    try {
      expect(guest.engine.sectionProperties([]).sections.map(({ properties }) => properties.pageWidth)).toEqual([15000, 16000]);
      expect((await guest.saved()).sections.map(({ width }) => width)).toEqual(['15000', '16000']);
    } finally { guest.session.dispose(); }
  } finally { first.destroy(); }
}, TIMEOUT);

test('a_header_can_be_added_after_page_setup_by_a_program_that_shares_the_document', async () => {
  const bytes = documentBytes(), other = await createYrsSession({ clientId: 9311 });
  other.openDocx(bytes, true);
  const page = await open(bytes, other.encodeState().slice());
  try {
    other.setSectionProperties('final', { pageWidth: 15000 });
    await page.applied('applyRemoteUpdate', { update: other.encodeStateAsUpdate().slice().buffer });
    await page.add('header', 'first');
    expect(await page.saved()).toEqual({ ...TEXTS, sections: [{ width: '15000', parts: [...OPENED, `first header: ${ADDED}`].sort() }] });
    const guest = await open(bytes, page.engine.encodeStateAsUpdate().slice(), 9312);
    try {
      expect(await guest.saved()).toEqual(await page.saved());
    } finally { guest.session.dispose(); }
  } finally { page.session.dispose(); other.destroy(); }
}, TIMEOUT);

for (const clientId of [9290, 9330]) test(`a_header_removed_while_program_${clientId}_sets_the_page_is_in_no_file`, async () => {
  const bytes = documentBytes(), first = await createYrsSession({ clientId: 9289 }), other = await createYrsSession({ clientId });
  first.openDocx(bytes, true);
  const state = first.encodeState().slice(), page = await open(bytes, state);
  try {
    other.openDocx(bytes, false);
    other.loadState(state);
    await page.applied('removePart', { kind: 'header', variant: 'default', section: 'final', page: 0, expectVersion: page.version() });
    other.setSectionProperties('final', { pageWidth: 15000 });
    await page.applied('applyRemoteUpdate', { update: other.encodeStateAsUpdate().slice().buffer });
    const guest = await open(bytes, page.engine.encodeStateAsUpdate().slice(), 9331);
    try {
      for (const reader of [page, page, guest]) {
        const { sections, ...texts } = await reader.saved();
        expect(texts).toEqual(TEXTS);
        expect(sections.map(({ parts }) => parts)).toEqual([['default footer: Footer']]);
      }
    } finally { guest.session.dispose(); }
  } finally { page.session.dispose(); first.destroy(); other.destroy(); }
}, TIMEOUT);

test('a_removed_header_stays_removed_and_a_watermark_is_set_after_page_setup_by_a_program', async () => {
  const page = await open();
  try {
    await page.setWidth('program');
    await page.applied('removePart', { kind: 'header', variant: 'default', section: 'final', page: 0, expectVersion: page.version() });
    expect((await page.saved()).sections).toEqual([{ width: '15000', parts: ['default footer: Footer'] }]);
  } finally { page.session.dispose(); }
  const marked = await open();
  try {
    await marked.setWidth('program');
    await marked.applied('setWatermark', { watermark: { kind: 'text', text: 'DRAFT', font: 'Calibri', color: '#C0C0C0', semitransparent: true, layout: 'diagonal' }, expectVersion: marked.version() });
    expect(await marked.saved()).toEqual({ ...TEXTS, sections: [{ width: '15000', parts: OPENED }] });
    expect(new TextDecoder().decode((await marked.parts())['word/header1.xml']!)).toContain('DRAFT');
  } finally { marked.session.dispose(); }
}, TIMEOUT);

test('a_part_that_cannot_be_added_is_refused_and_leaves_the_document_as_it_was', async () => {
  const page = await open();
  try {
    await page.insert('body', 'Typed ');
    const before = await page.saved(), stories = page.engine.geometryReader.storyIds();
    const lost = spyOn(page.engine, 'partStory').mockImplementation(id => `hf:none-${id}`);
    const answer = await page.send('ensurePart', { kind: 'header', variant: 'first', section: 'final', page: 0, expectVersion: page.version() });
    lost.mockRestore();
    expect(answer).toMatchObject({ status: 'refused', reason: 'unsupported-part' });
    expect(page.engine.geometryReader.storyIds()).toEqual(stories);
    expect(await page.saved()).toEqual(before);
    expect((await page.send('redo', {})).status).toBe('noop');
    await page.applied('undo', {});
    expect(page.engine.paragraphs('body')[0]!.text).toBe('Body');
  } finally { page.session.dispose(); }
}, TIMEOUT);
