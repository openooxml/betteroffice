import { afterEach, expect, test } from 'bun:test';
import type { Comment } from '../types/content';
import type { HeaderFooter } from '../types/document';
import { unzipContainer } from '../wasm/opc';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { saveEditorDocument } from './editorSave';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { TIMEOUT, closeCommandEngines, openCommandEngine } from './residentCommandTestSupport';
import { wrapOpenedEditSession } from './yrsSessionFacade';
import { yrsToDocument } from './yrsToDocument';

afterEach(closeCommandEngines);

const run = (text: string, look = '') => `<w:r>${look && `<w:rPr>${look}</w:rPr>`}<w:t>${text}</w:t></w:r>`;
const mark = (kind: string) => `<w:r><w:rPr><w:noProof/></w:rPr><w:fldChar w:fldCharType="${kind}"/></w:r>`;
const open = (code: string) => `${mark('begin')}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>${mark('separate')}`;
const field = (name: string, result: string) => `${open(`PAGEREF ${name} \\h`)}${result}${mark('end')}`;
const simple = (name: string, value: string) => `<w:fldSimple w:instr=" PAGEREF ${name} \\h ">${run(value, '<w:b/>')}</w:fldSimple>`;
const tab = '<w:r><w:tab/></w:r>';
const linked = (name: string, title: string, number: string) => `<w:hyperlink w:anchor="${name}" w:history="1">${title}${tab}${number}</w:hyperlink>`;
const names = ['One', 'Two', 'Last'];
const pages = (count: number) => '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'.repeat(count);
const heading = (name: string, id: number) => `<w:p><w:bookmarkStart w:id="${id}" w:name="${name}"/>${run(name)}<w:bookmarkEnd w:id="${id}"/></w:p>`;
type Line = (name: string, value: string) => string;
const contents = (line: Line, value: string) => names.map((name, index) =>
  `<w:p>${index === 0 ? open('TOC \\o "1-3" \\h') : ''}${line(name, value)}${index === 2 ? mark('end') : ''}</w:p>`).join('');
const plain: Line = (name, value) => linked(name, run(name), field(name, run(value)));
const marked: Line = (name, value) =>
  linked(name, `<w:bookmarkStart w:id="70" w:name="_GoBack"/>${run(name, '<w:lang w:val="de-DE"/>')}<w:bookmarkEnd w:id="70"/><w:proofErr w:type="spellEnd"/>`, field(name, run(value)));

/** The body's XML with each tag on a line of its own. */
const bodyOf = (bytes: Uint8Array) => new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']).replaceAll('><', '>\n<');
const save = async (session: YrsSession) => new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);

async function opened<T>(bytes: Uint8Array, state: Uint8Array | null, use: (session: YrsSession) => Promise<T>): Promise<T> {
  const session = await createYrsSession();
  try {
    session.openDocx(bytes, state === null);
    if (state) session.loadState(state);
    return await use(session);
  } finally {
    session.destroy();
  }
}

async function refreshed(bytes: Uint8Array, changed: number, state?: Uint8Array, skipped = 0) {
  const { engine } = await openCommandEngine([], { bytes });
  if (state) engine.applyUpdate(state);
  const result = engine.refreshPageNumbers() as { ok: boolean; changed: number; skipped?: string[] };
  expect([result.ok, result.changed, result.skipped?.length ?? 0]).toEqual([true, changed, skipped]);
  return engine;
}

const runs = (...values: string[]) => values.map((value, index) => `<w:r w:rsidR="00A${index}"><w:t xml:space="preserve">${value}</w:t></w:r>`).join('');
const inserted = (name: string, inner: string) => `<w:ins w:id="${80 + names.indexOf(name)}" w:author="A">${inner}</w:ins>`;
const boxed = (inner: string) => `<w:sdt><w:sdtPr><w:id w:val="9"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
const cell = (inner: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${inner}</w:tc></w:tr></w:tbl>`;

test.each<[string, (value: string) => string, string, string, number]>([
  ['a linked line', value => contents(plain, value), '99', '1', 3],
  ['a number that gets longer', value => contents(plain, value) + pages(12), '7', '13', 3],
  ['a number in several runs', value => contents((name) => linked(name, run(name), field(name, value === 'old' ? runs('9', '8') : runs('1', ''))), value), 'old', 'new', 3],
  ['a title with bookmarks, languages and proof marks', value => contents(marked, value), '99', '1', 3],
  ['a title in a tracked insertion', value => contents((name, shown) => linked(name, inserted(name, run(name)), field(name, run(shown))), value), '99', '1', 3],
  ['a line in a tracked insertion', value => contents((name, shown) => inserted(name, plain(name, shown)), value), '99', '99', 0],
  ['a number of two looks', value => contents((name, shown) => linked(name, run(name), field(name, run(shown) + run('0', '<w:b/>'))), value), '99', '99', 0],
  ['simple references outside a link', value => contents((name, shown) => `${run(name)}${tab}${simple(name, shown)}`, value), '99', '1', 3],
  ['simple references in a link', value => contents((name, shown) => linked(name, run(name), simple(name, shown)), value), '99', '1', 3],
  ['another field in the title', value => contents((name, shown) => linked(name, `${open('SEQ x')}${run('4')}${mark('end')}${run(name)}`, field(name, run(shown))), value), '99', '1', 3],
  ['a smart tag and breaks in the title', value => contents((name, shown) => linked(name, `<w:smartTag w:uri="u" w:element="e">${run(name)}</w:smartTag><w:r><w:cr/></w:r><w:r><w:rPr><w:b/></w:rPr><w:br/></w:r>`, field(name, run(shown))), value), '99', '1', 3],
  ['the same bookmark twice in a line', value => contents((name, shown) => linked(name, run(name), field(name, run(shown)) + run(' ') + field(name, run(shown))), value), '99', '1', 6],
  ['contents in a control', value => boxed(contents(marked, value)), '99', '1', 3],
  ['contents in a table cell', value => cell(contents(marked, value)), '99', '1', 3],
])('an update writes only the digits: %s', async (_name, body, before, after, changed) => {
  const file = (value: string) => makeDocx(body(value) + names.map(heading).join(''));
  const engine = await refreshed(file(before), changed, undefined, changed ? 0 : 3);
  const saved = await opened(file(before), engine.encodeState(), save);
  expect(bodyOf(saved)).toBe(bodyOf(file(after)));
  engine.undo();
  expect(bodyOf(await opened(file(before), engine.encodeState(), save))).toBe(bodyOf(file(before)));
}, TIMEOUT);

/** Without the identities that a save makes up. */
const unnamed = (xml: string) => xml.replace(/ w14:(?:paraId|textId)="\w+"/g, '');
const digits = (xml: string) => xml.replaceAll('<w:t>99</w:t>', '<w:t>1</w:t>');
const source = makeDocx(contents(marked, '99') + names.map(heading).join('') + `<w:p>${run('Tail')}</w:p>`);
const textOf = (xml: string) => [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map(match => match[1]).join('');
const paragraph = (session: Pick<YrsSession, 'paragraphs'>, index: number) => session.paragraphs('body').at(index)!.paraId;

test('a line nobody typed in stays as it was when others are typed in after an update', async () => {
  const lines = (xml: string) => xml.match(/<w:p>.*?<\/w:p>/gs)!;
  const state = (await refreshed(source, 3)).encodeState();
  for (const typed of [0, 1, 2, -1]) {
    const saved = lines(await opened(source, state, async session => {
      session.insertText({ story: 'body', paraId: paragraph(session, typed), offset: 1 }, 'X');
      return bodyOf(await save(session));
    }));
    const wanted = lines(digits(bodyOf(source)));
    expect(saved).toHaveLength(wanted.length);
    wanted.forEach((line, index) => {
      if (index !== (typed + wanted.length) % wanted.length) expect(saved[index]).toBe(line);
      else expect(textOf(saved[index]!)).toBe(textOf(line).replace(/^./, '$&X'));
    });
  }
}, TIMEOUT);

const author = { name: 'A', date: '2026-01-01T00:00:00Z' };
test.each<[string, (session: YrsSession, paraId: string) => void]>([
  ['a comment', (session, paraId) => session.addComment([{ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 2 } }], 'A', author.date, [])],
  ['a tracked insertion', (session, paraId) => session.insertText({ story: 'body', paraId, offset: 1 }, 'X', author)],
  ['a tracked deletion', (session, paraId) => session.deleteRange({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 2 } }, author)],
  ['a typed letter', (session, paraId) => session.insertText({ story: 'body', paraId, offset: 1 }, 'X')],
  ['another link', (session, paraId) => session.setHyperlink({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 2 } }, { href: 'https://example.com/' })],
] as const)('an update beside %s in a contents line loses nothing that this alone would not', async (_name, change) => {
  const edited = async (file: Uint8Array, index: number, updates: 'never' | 'before' | 'after') => {
    const { engine, native, hostJson } = await openCommandEngine([], { bytes: file });
    const { session } = wrapOpenedEditSession(native, 8101, file, hostJson!);
    const update = () => expect(engine.refreshPageNumbers()).toEqual({ ok: true, changed: 3 });
    if (updates === 'before') update();
    change(session, paragraph(session, index));
    if (updates === 'after') update();
    return [await save(session), await opened(file, session.encodeState(), save)].map(bodyOf);
  };
  const suggested = contents((name, value) => `${inserted(name, run(name))}${tab}${simple(name, value)}`, '99');
  for (const file of [source, makeDocx(suggested + names.map(heading).join(''))]) {
    for (const index of [0, 1, 2]) {
      const alone = (await edited(file, index, 'never')).map(digits);
      expect(await edited(file, index, 'after')).toEqual(alone);
      expect(await edited(file, index, 'before')).toEqual(alone);
      expect(alone[0]!.match(/<w:t>1<\/w:t>/g)).toHaveLength(3);
    }
  }
}, TIMEOUT);

test('an edit behind a number that gets shorter is saved as this edit alone', async () => {
  const words = `<w:p><w:pPr/><w:proofErr w:type="spellStart"/>${run('ab')}<w:proofErr w:type="spellEnd"/></w:p>`;
  const file = (value: string) => makeDocx(contents(marked, value) + names.map(heading).join('') + words + cell(words) + `<w:p>${run('Tail')}</w:p>`);
  const edited = async (bytes: Uint8Array, update: boolean, index: number) => {
    const { engine, native, hostJson } = await openCommandEngine([], { bytes });
    const { session } = wrapOpenedEditSession(native, 8101, bytes, hostJson!);
    if (update) expect(engine.refreshPageNumbers()).toEqual({ ok: true, changed: 3 });
    const paraId = paragraph(session, index);
    session.replaceRange({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 2 } }, 'ba');
    return bodyOf(await save(session));
  };
  const alone = await edited(file('1'), false, 6);
  expect(await edited(file('99'), true, 6)).toBe(alone);
  expect(alone).toContain('spellStart');
}, TIMEOUT);

test('a letter in the first contents line keeps a simple reference behind the link', async () => {
  const beside: Line = (name, value) => `<w:hyperlink w:anchor="${name}">${run(name)}${tab}</w:hyperlink>${simple(name, value)}`;
  const file = makeDocx(contents(beside, '99') + names.map(heading).join(''));
  const xml = await opened(file, null, async session => {
    session.insertText({ story: 'body', paraId: paragraph(session, 0), offset: 1 }, 'X');
    return bodyOf(await save(session));
  });
  const first = xml.slice(0, xml.indexOf('</w:p>'));
  expect(textOf(first)).toBe('OXne99');
  expect(first).toContain('<w:fldSimple w:instr=" PAGEREF One \\h ">');
}, TIMEOUT);

test('each reference of a link gets its own number beside a comment', async () => {
  const twice: Line = (name, value) => linked(name, run(name), simple('Two', value) + run(' ').replace('<w:t>', '<w:t xml:space="preserve">') + field(name, run(value)));
  const bytes = makeDocx(contents(twice, '99') + names.map(heading).join(pages(1)));
  const { engine, native, hostJson } = await openCommandEngine([], { bytes });
  const { session } = wrapOpenedEditSession(native, 8101, bytes, hostJson!);
  const paraId = paragraph(session, 0);
  session.addComment([{ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 2 } }], 'A', author.date, []);
  expect(engine.refreshPageNumbers()).toEqual({ ok: true, changed: 6 });
  expect(bodyOf(await save(session)).split('</w:p>').slice(0, 3).map(textOf)).toEqual(['One2 1', 'Two2 2', 'Last2 3']);
}, TIMEOUT);

test.each<[string, (session: YrsSession) => void]>([
  ['new margins', session => session.setSectionProperties('final', { margins: { left: 1800 } })],
  ['new margins and a typed letter', session => {
    session.setSectionProperties('final', { margins: { left: 1800 } });
    session.insertText({ story: 'body', paraId: paragraph(session, -1), offset: 1 }, 'X');
  }],
  ['a new paragraph', session => { session.splitParagraph({ story: 'body', paraId: paragraph(session, -1), offset: 2 }) }],
  ['a removed paragraph', session => session.deleteRange({ story: 'body', start: { paraId: paragraph(session, -2), offset: 1 }, end: { paraId: paragraph(session, -1), offset: 1 } })],
])('an update saved together with %s writes the new digits', async (_name, change) => {
  const loose = makeDocx(bodyOf(source).match(/<w:body>(.*)<w:sectPr>/s)![1]! + '<w:p><w:r><w:t> loose</w:t></w:r></w:p>' + `<w:p>${run('Tail')}</w:p>`);
  // The second file is one whose body is written whole when anything in it is edited.
  for (const [file, whole] of [[source, false], [loose, true]] as const) {
    const state = (await refreshed(file, 3)).encodeState();
    const alone = await opened(file, null, async session => { change(session); return bodyOf(await save(session)); });
    const both = await opened(file, state, async session => { change(session); return bodyOf(await save(session)); });
    if (!whole) expect(unnamed(both)).toBe(unnamed(digits(alone)));
    expect(both).not.toContain('>99<');
    expect(both.match(/<w:t>1<\/w:t>/g)).toHaveLength(3);
  }
}, TIMEOUT);

test('an update keeps the lines whose section or whose table in front changes', async () => {
  const lines = contents(marked, '99').split('<w:p>');
  const last = `<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr>${lines.pop()}`;
  const file = makeDocx(cell(`<w:p>${run('Cell')}</w:p>`) + lines.join('<w:p>') + last + names.map(heading).join(''));
  const state = (await refreshed(file, 3)).encodeState();
  for (const change of [
    (session: YrsSession) => session.setSectionProperties(session.listSections()[0]!.closingParagraphId, { margins: { left: 1800 } }),
    (session: YrsSession) => session.insertRow({ story: 'body', tableIndex: 0, row: 0, column: 0 }, 'below'),
  ]) {
    const edited = async (session: YrsSession) => { change(session); return unnamed(bodyOf(await save(session))); };
    const both = await opened(file, state, edited);
    // The headings begin a page later here.
    expect(both).toBe((await opened(file, null, edited)).replaceAll('<w:t>99</w:t>', '<w:t>2</w:t>'));
    expect(both).toContain('_GoBack');
  }
}, TIMEOUT);

test('the editor save writes the new digits beside a reply, a new header and margins', async () => {
  const state = (await refreshed(source, 3)).encodeState();
  for (const kind of ['nothing', 'reply', 'header', 'margins'] as const) {
    const xml = await opened(source, state, async session => {
      const comments: Comment[] = [], commentIds = new Map<number, string>();
      if (kind === 'reply') {
        const paraId = paragraph(session, 1);
        const { commentId } = session.addComment([{ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 2 } }], 'A', author.date, []);
        commentIds.set(7, commentId);
        const note = { author: 'A', date: author.date, content: [{ type: 'paragraph' as const, content: [] }] };
        comments.push({ ...note, id: 7 }, { ...note, id: 8, parentId: 7 });
      }
      if (kind === 'margins') session.setSectionProperties('final', { margins: { left: 1800 } });
      const base = session.materializeDocx()!;
      base.package.document.comments = comments;
      const document = yrsToDocument(session, base, { commentIds });
      if (kind === 'header') {
        const header: HeaderFooter = { type: 'header', hdrFtrType: 'default', content: [] };
        document.package.headers = new Map([['rId90', header]]);
        document.package.document.finalSectionProperties = {
          ...document.package.document.finalSectionProperties, headerReferences: [{ type: 'default', rId: 'rId90' }],
        };
      }
      return bodyOf(new Uint8Array(await saveEditorDocument(session, document, comments, { full: false, commentIds })));
    });
    if (kind === 'reply') expect(xml).toContain('<w:commentRangeStart w:id="8"/>');
    expect([kind, xml.includes('>99<'), xml.match(/<w:t>1<\/w:t>/g)?.length]).toEqual([kind, false, 3]);
    if (kind === 'nothing') expect(xml).toBe(digits(bodyOf(source)));
  }
}, TIMEOUT);

test('a second save repeats the first, and undo after a save brings the file back', async () => {
  const engine = await refreshed(source, 3);
  await opened(source, engine.encodeState(), async session => {
    const first = await save(session);
    expect(bodyOf(first)).toBe(digits(bodyOf(source)));
    expect(bodyOf(await save(session))).toBe(bodyOf(first));
    engine.undo();
    session.applyUpdate(engine.encodeState());
    expect(bodyOf(await save(session))).toBe(bodyOf(source));
    engine.redo();
    session.applyUpdate(engine.encodeState());
    expect(bodyOf(await save(session))).toBe(bodyOf(first));
  });
  const again = (await openCommandEngine([], { bytes: makeDocx(contents(marked, '1') + names.map(heading).join('')) })).engine;
  expect(again.refreshPageNumbers()).toEqual({ ok: true, changed: 0 });
}, TIMEOUT);

test('an update keeps another field of the first line when its body is written whole', async () => {
  const date = `<w:fldSimple w:instr=" DATE ">${run('TODAY')}</w:fldSimple>`;
  const dated: Line = (name, value) => plain(name, value) + (name === 'One' ? date : '');
  const file = makeDocx(contents(dated, '99') + names.map(heading).join('') + '<w:p><w:r><w:t> loose</w:t></w:r></w:p>' + `<w:p>${run('Tail')}</w:p>`);
  const state = (await refreshed(file, 3)).encodeState();
  const xml = await opened(file, state, async session => {
    session.insertText({ story: 'body', paraId: paragraph(session, -1), offset: 1 }, 'X');
    return bodyOf(await save(session));
  });
  expect(xml).toContain('TXail');
  expect(xml.match(/<w:t>1<\/w:t>/g)).toHaveLength(3);
  expect(xml.match(/<w:hyperlink /g)).toHaveLength(3);
  expect(xml.match(/<w:fldSimple w:instr=" DATE ">[^]*?<\/w:fldSimple>/)?.[0]).toContain('TODAY');
}, TIMEOUT);

test('a locked reference in the first line keeps its runs when its body is written whole', async () => {
  const held = `<w:fldSimple w:instr=" PAGEREF One \\h " w:fldLock="true">${run('9')}${run('8', '<w:vanish/>')}</w:fldSimple>`;
  const both: Line = (name, value) => linked(name, run(name), simple(name, value) + (name === 'One' ? held : ''));
  const file = makeDocx(contents(both, '98') + names.map(heading).join('') + '<w:p><w:r><w:t> loose</w:t></w:r></w:p>' + `<w:p>${run('Tail')}</w:p>`);
  const state = (await refreshed(file, 3)).encodeState();
  const xml = await opened(file, state, async session => {
    session.insertText({ story: 'body', paraId: paragraph(session, -1), offset: 1 }, 'X');
    return bodyOf(await save(session));
  });
  expect(xml).toContain('TXail');
  expect(xml.match(/<w:t>1<\/w:t>/g)).toHaveLength(3);
  const locked = xml.match(/<w:fldSimple [^>]*w:fldLock[^]*?<\/w:fldSimple>/)?.[0] ?? '';
  expect(locked.match(/<w:r>[^]*?<\/w:r>/g)?.map(part => [part.includes('w:vanish'), textOf(part)])).toEqual([[false, '9'], [true, '8']]);
}, TIMEOUT);

test('a locked reference beside one to the same page keeps its number', async () => {
  const locked = (name: string, value: string) => field(name, run(value)).replace('"begin"', '"begin" w:fldLock="true"');
  // A digit in the run of the separator is missing in the text that is read.
  const early = (reference: string) => reference.replace(/"separate"\/><\/w:r><w:r><w:t>(\d)/, '"separate"/><w:t>$1</w:t></w:r><w:r><w:t>');
  for (const split of [false, true]) {
    const at = split ? early : (reference: string) => reference;
    const file = (value: string, second = value) => makeDocx(contents((name, shown) => name === 'Two'
      ? run(name) + tab + at(field(name, run(second))) + run(' ') + at(locked(name, '98')) : plain(name, shown), value) + names.map(heading).join(''));
    const engine = await refreshed(file('99', '198'), split ? 2 : 3, undefined, split ? 1 : 0);
    const saved = await opened(file('99', '198'), engine.encodeState(), save);
    expect(bodyOf(saved)).toBe(bodyOf(split ? file('1', '198') : file('1')));
  }
}, TIMEOUT);

test('a number behind an empty hidden run stays visible when its body is written whole', async () => {
  const hidden: Line = (name, value) => run(name) + tab + simple(name, value).replace('<w:r>', `${run('', '<w:vanish/>')}<w:r>`);
  const file = makeDocx(contents(hidden, '99') + names.map(heading).join('') + '<w:p><w:r><w:t> loose</w:t></w:r></w:p>' + `<w:p>${run('Tail')}</w:p>`);
  const state = (await refreshed(file, 3)).encodeState();
  const xml = await opened(file, state, async session => {
    session.insertText({ story: 'body', paraId: paragraph(session, -1), offset: 1 }, 'X');
    return bodyOf(await save(session));
  });
  expect(xml).toContain('TXail');
  expect(xml).not.toContain('>99<');
  const numbers = [...xml.matchAll(/<w:fldSimple.*?<\/w:fldSimple>/gs)].map(([number]) => number);
  expect(numbers.map(number => number.match(/<w:r>.*?<\/w:r>/gs)!.map(part => [part.includes('w:vanish'), textOf(part).trim()]))).toEqual(
    Array(3).fill([[true, ''], [false, '1']]));
}, TIMEOUT);
