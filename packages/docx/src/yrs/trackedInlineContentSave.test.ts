import { afterEach, beforeAll, beforeEach, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseDocx } from '../docx';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { documentToYrs } from './documentToYrs';
import { openedAsSet, readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession, saveYrsDocx, type YrsAuthor, type YrsSession } from './index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const OFFICE_DOC = 'application/vnd.openxmlformats-officedocument';
const NAMESPACES = [
  `xmlns:w="${W}"`,
  `xmlns:r="${R}"`,
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
  'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"',
].join(' ');
const SECTION = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>';

const INS = { tag: 'ins', kind: 'insertion', id: '41', author: 'Grace', date: '2025-03-04T05:06:07Z' } as const;
const DEL = { tag: 'del', kind: 'deletion', id: '42', author: 'Grace', date: '2025-03-04T05:06:07Z' } as const;
const MOVE_FROM = { tag: 'moveFrom', kind: 'deletion', id: '43', author: 'Grace', date: '2025-03-04T05:06:07Z' } as const;
const MOVE_TO = { tag: 'moveTo', kind: 'insertion', id: '44', author: 'Grace', date: '2025-03-04T05:06:07Z' } as const;
type Change = typeof INS | typeof DEL | typeof MOVE_FROM | typeof MOVE_TO;
const SUGGESTER: YrsAuthor = { name: 'Ada', date: '2026-01-01T00:00:00Z' };

const open = (change: Change) => `<w:${change.tag} w:id="${change.id}" w:author="${change.author}" w:date="${change.date}">`;
const tracked = (change: Change, inner: string) => `${open(change)}${inner}</w:${change.tag}>`;
const run = (inner: string) => `<w:r>${inner}</w:r>`;
const t = (value: string) => run(`<w:t xml:space="preserve">${value}</w:t>`);
const dt = (value: string) => run(`<w:delText xml:space="preserve">${value}</w:delText>`);
const BREAK = run('<w:br/>');
const COMMENT_REFERENCE = run('<w:commentReference w:id="5"/>');
const MATH = '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>';
const COMMENTED = '<w:commentRangeStart w:id="5"/><w:r><w:t>noted</w:t></w:r><w:commentRangeEnd w:id="5"/>';

const textFor = (change: Change) => (change.kind === 'deletion' ? dt : t);
const paragraph = (inner: string) => `<w:p w14:paraId="1A2B3C01" w14:textId="1A2B3C01">${t('Head')}${inner}${t(' tail')}</w:p>`;
const documentXml = (body: string) => `<w:document ${NAMESPACES}><w:body>${body}${SECTION}</w:body></w:document>`;

function docx(body: string): Uint8Array {
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${OFFICE_DOC}.wordprocessingml.document.main+xml"/><Override PartName="/word/comments.xml" ContentType="${OFFICE_DOC}.wordprocessingml.comments+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdComments" Type="${R}/comments" Target="comments.xml"/></Relationships>`)],
    ['word/comments.xml', toBytes(`<w:comments xmlns:w="${W}"><w:comment w:id="5" w:author="Lin" w:date="2025-03-04T05:06:07Z" w:initials="L"><w:p><w:r><w:t>note body</w:t></w:r></w:p></w:comment></w:comments>`)],
    ['word/document.xml', toBytes(documentXml(body))],
  ])));
}

const part = (bytes: Uint8Array, name: string) => new TextDecoder().decode(unzipContainer(bytes)[name]);
const count = (xml: string, pattern: RegExp) => xml.match(pattern)?.length ?? 0;
const EMPTY_RUN = /<w:r\b[^>]*\/>|<w:r\b[^>]*><\/w:r>/g;

const TOKEN = /<w:(t|delText)\b[^>]*>([^<]*)<\/w:\1>|<w:br\b[^>]*\/>|<w:commentReference\b[^>]*w:id="(\d+)"[^>]*\/>/g;

/** Text and deleted text verbatim; breaks and comment references as bracketed markers. */
function render(xml: string): string {
  let out = '';
  for (const [, , text, reference] of xml.matchAll(TOKEN)) {
    if (text !== undefined) out += text;
    else if (reference !== undefined) out += `[ref ${reference}]`;
    else out += '[br]';
  }
  return out;
}

const body = (xml: string) => xml.slice(xml.indexOf('<w:body>'), xml.indexOf('<w:sectPr'));

/** Every saved wrapper that carries the change's id, author and date, with its rendered and raw content. */
function trackedContent(xml: string, change: Change): { wrappers: number; content: string; raw: string } {
  const pattern = new RegExp(`<w:${change.tag}\\b([^>]*[^/])>([\\s\\S]*?)</w:${change.tag}>`, 'g');
  const matching = [...xml.matchAll(pattern)].filter(([, attributes]) =>
    attributes!.includes(`w:id="${change.id}"`) &&
    attributes!.includes(`w:author="${change.author}"`) &&
    attributes!.includes(`w:date="${change.date}"`));
  const raw = matching.map(([, , inner]) => inner).join('');
  return { wrappers: matching.length, content: render(raw), raw };
}

function expectCommentResolves(saved: Uint8Array): void {
  const xml = part(saved, 'word/document.xml');
  const range = xml.match(/<w:commentRangeStart\b[^>]*w:id="5"[^>]*\/>([\s\S]*?)<w:commentRangeEnd\b[^>]*w:id="5"[^>]*\/>/);
  expect(range).not.toBeNull();
  expect(render(range![1]!)).toBe('noted');
  expect(count(xml, /<w:commentRangeStart\b/g)).toBe(1);
  expect(count(xml, /<w:commentRangeEnd\b/g)).toBe(1);
  expect(part(saved, 'word/comments.xml')).toMatch(/<w:comment\b[^>]*w:id="5"[^>]*>[\s\S]*note body[\s\S]*<\/w:comment>/);
}

const sessions: YrsSession[] = [];
let clientId = 77300;

async function opened(bytes: Uint8Array): Promise<YrsSession> {
  const session = openedAsSet(await createYrsSession({ clientId: (clientId += 1) }));
  sessions.push(session);
  session.openDocx(bytes, true);
  return session;
}

async function save(session: YrsSession): Promise<Uint8Array> {
  return (await saveYrsDocx(session, { updateModifiedDate: false })).bytes;
}

async function typedAndSaved(bytes: Uint8Array, typed: string, suggesting?: YrsAuthor): Promise<Uint8Array> {
  const session = await opened(bytes);
  const { paraId } = session.paragraphs('body')[0]!;
  session.insertText({ story: 'body', paraId, offset: 0 }, typed, suggesting);
  return save(session);
}

async function resolvedAndSaved(bytes: Uint8Array, change: Change, resolution: 'accept' | 'reject'): Promise<Uint8Array> {
  const session = await opened(bytes);
  const revision = session.listRevisions().find(entry => entry.kind === change.kind && entry.author === change.author);
  expect(revision).toBeDefined();
  if (resolution === 'accept') session.acceptChange({ revisionId: revision!.revisionId });
  else session.rejectChange({ revisionId: revision!.revisionId });
  return save(session);
}

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);
afterEach(() => { sessions.splice(0).forEach(session => session.destroy()); });

const MODES: Array<[string, YrsAuthor | undefined]> = [
  ['after typing elsewhere in the paragraph', undefined],
  ['after a suggested insertion elsewhere in the paragraph', SUGGESTER],
];

const CASES: Array<{ name: string; change: Change; middle: string; content: string; pattern: RegExp; commented: boolean }> = [
  { name: 'a line break inside a tracked insertion stays inside it', change: INS, middle: BREAK, content: 'left[br]right', pattern: /<w:br\b/g, commented: false },
  { name: 'a line break inside a tracked deletion stays inside it', change: DEL, middle: BREAK, content: 'left[br]right', pattern: /<w:br\b/g, commented: false },
  { name: 'a comment reference inside a tracked insertion stays inside it', change: INS, middle: COMMENT_REFERENCE, content: 'left[ref 5]right', pattern: /<w:commentReference\b/g, commented: true },
  { name: 'a comment reference inside a tracked deletion stays inside it', change: DEL, middle: COMMENT_REFERENCE, content: 'left[ref 5]right', pattern: /<w:commentReference\b/g, commented: true },
];

describe('a line break and a comment reference inside a tracked change', () => {
  for (const { name, change, middle, content, pattern, commented } of CASES) {
    for (const [mode, suggesting] of MODES) {
      it(`${name} ${mode}`, async () => {
        const text = textFor(change);
        const source = paragraph(`${commented ? COMMENTED : ''}${tracked(change, `${text('left')}${middle}${text('right')}`)}`);
        const saved = await typedAndSaved(docx(source), 'X', suggesting);
        const xml = part(saved, 'word/document.xml');
        const wrapper = trackedContent(xml, change);
        expect(wrapper.wrappers).toBeGreaterThan(0);
        expect(wrapper.content).toBe(content);
        expect(render(body(xml))).toBe(`X${render(source)}`);
        expect(count(xml, pattern)).toBe(1);
        if (change === DEL) {
          expect(count(wrapper.raw, /<w:t\b/g)).toBe(0);
          expect(count(wrapper.raw, /<w:delText\b/g)).toBe(2);
        }
        if (commented) expectCommentResolves(saved);
      });
    }
  }

  const REFERENCE_BESIDE_RANGE = '<w:commentRangeEnd w:id="5"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="5"/></w:r>';

  function expectReferenceBesideRange(saved: Uint8Array): void {
    const xml = part(saved, 'word/document.xml');
    expect(count(xml, /<w:commentReference\b/g)).toBe(1);
    expect(xml.split(REFERENCE_BESIDE_RANGE)).toHaveLength(2);
    expect(count(xml, /<w:(ins|del)\b/g)).toBe(0);
    expect(render(body(xml))).toBe('Headnoted[ref 5] tail');
    expectCommentResolves(saved);
  }

  it('accepting a tracked deletion that holds a comment reference moves the reference beside the comment\'s range and keeps the comment', async () => {
    const source = paragraph(`${COMMENTED}${tracked(DEL, `${dt('left')}${COMMENT_REFERENCE}${dt('right')}`)}`);
    expectReferenceBesideRange(await resolvedAndSaved(docx(source), DEL, 'accept'));
  });

  it('rejecting a tracked insertion that holds a comment reference moves the reference beside the comment\'s range and keeps the comment', async () => {
    const source = paragraph(`${COMMENTED}${tracked(INS, `${t('left')}${COMMENT_REFERENCE}${t('right')}`)}`);
    expectReferenceBesideRange(await resolvedAndSaved(docx(source), INS, 'reject'));
  });

  it('accepting the deletion of commented text removes its anchor and leaves the comment entry in the comments part', async () => {
    const commentedReference = `<w:commentRangeStart w:id="5"/>${dt('noted')}<w:commentRangeEnd w:id="5"/>${COMMENT_REFERENCE}`;
    const saved = await resolvedAndSaved(docx(paragraph(tracked(DEL, commentedReference))), DEL, 'accept');
    const xml = part(saved, 'word/document.xml');
    const open: string[] = [];
    for (const [, closing, name, selfClosing] of xml.matchAll(/<(\/?)([\w:]+)\b[^>]*?(\/?)>/g)) {
      if (selfClosing) continue;
      if (closing) expect(open.pop()).toBe(name);
      else open.push(name!);
    }
    expect(open).toEqual([]);
    expect(render(body(xml))).toBe('Head tail');
    expect(count(xml, /<w:delText\b/g)).toBe(0);
    expect(count(xml, /<w:commentRange(Start|End)\b/g)).toBe(0);
    expect(count(xml, /<w:commentReference\b/g)).toBe(0);
    expect(count(xml, /<w:del\b/g)).toBe(0);
    expect(part(saved, 'word/comments.xml')).toMatch(/<w:comment\b[^>]*w:id="5"[^>]*>[\s\S]*note body[\s\S]*<\/w:comment>/);
  });

  it('saving without an edit writes the source document part unchanged', async () => {
    const bytes = docx(paragraph([
      COMMENTED,
      tracked(INS, `${t('left')}${BREAK}${t('right')}`),
      tracked(DEL, `${dt('left')}${COMMENT_REFERENCE}${dt('right')}`),
    ].join('')));
    const session = await opened(bytes);
    expect(part(await save(session), 'word/document.xml')).toBe(part(bytes, 'word/document.xml'));
  });

  it('an untracked line break next to a tracked insertion stays in place after typing elsewhere in the paragraph', async () => {
    const source = paragraph(`${BREAK}${t('mid')}${tracked(INS, t('added'))}`);
    const xml = part(await typedAndSaved(docx(source), 'X'), 'word/document.xml');
    expect(render(body(xml))).toBe('XHead[br]midadded tail');
    expect(count(xml, /<w:br\b/g)).toBe(1);
    expect(trackedContent(xml, INS).content).toBe('added');
  });

  it('a second edit after reopening a saved document keeps the tracked line break and comment reference', async () => {
    const source = paragraph([
      COMMENTED,
      tracked(INS, `${t('a')}${BREAK}${t('b')}`),
      t(' mid '),
      tracked(DEL, `${dt('c')}${COMMENT_REFERENCE}${dt('d')}`),
    ].join(''));
    const first = await typedAndSaved(docx(source), 'X');
    const firstXml = part(first, 'word/document.xml');
    expect(count(firstXml, EMPTY_RUN)).toBe(0);
    expect(trackedContent(firstXml, INS).content).toBe('a[br]b');
    expect(trackedContent(firstXml, DEL).content).toBe('c[ref 5]d');
    expectCommentResolves(first);

    const second = await typedAndSaved(first, 'Y');
    const secondXml = part(second, 'word/document.xml');
    expect(count(secondXml, EMPTY_RUN)).toBe(0);
    expect(trackedContent(secondXml, INS).content).toBe(trackedContent(firstXml, INS).content);
    expect(trackedContent(secondXml, DEL).content).toBe(trackedContent(firstXml, DEL).content);
    expect(render(body(secondXml))).toBe(`Y${render(body(firstXml))}`);
    const patterns = [/<w:br\b/g, /<w:commentReference\b/g, /<w:ins\b[^>]*[^/]>/g, /<w:del\b[^>]*[^/]>/g];
    const counts = (xml: string) => patterns.map(pattern => [String(pattern), count(xml, pattern)]);
    expect(counts(secondXml)).toEqual(counts(firstXml));
    expectCommentResolves(second);
  });

  for (const change of [MOVE_FROM, MOVE_TO]) {
    it(`a comment reference inside a tracked ${change.tag} stays with its text`, async () => {
      const text = textFor(change);
      const source = paragraph(`${COMMENTED}${tracked(change, `${text('left')}${COMMENT_REFERENCE}${text('right')}`)}`);
      const saved = await typedAndSaved(docx(source), 'X');
      const xml = part(saved, 'word/document.xml');
      const wrapper = trackedContent(xml, change);
      expect(wrapper.wrappers).toBeGreaterThan(0);
      expect(wrapper.content).toBe('left[ref 5]right');
      expect(count(wrapper.raw, /<w:commentReference\b/g)).toBe(1);
      expect(count(xml, /<w:commentReference\b/g)).toBe(1);
      expect(count(xml, /<w:(ins|del)\b/g)).toBe(0);
      expect(render(body(xml))).toBe(`X${render(source)}`);
      expectCommentResolves(saved);
    });
  }

  it('both seeders give a comment reference inside a tracked change the same marks as the text around it', async () => {
    for (const change of [INS, DEL, MOVE_FROM, MOVE_TO]) {
      const text = textFor(change);
      const bytes = docx(paragraph(`${COMMENTED}${tracked(change, `${text('left')}${COMMENT_REFERENCE}${text('right')}`)}`));
      const engine = await createYrsSession({ clientId: (clientId += 1) });
      const projected = await createYrsSession({ clientId: (clientId += 1) });
      sessions.push(engine, projected);
      engine.seedFromDocx(bytes);
      documentToYrs(projected, await parseDocx(bytes.buffer as ArrayBuffer, { preloadFonts: false }));
      const key = change.kind === 'insertion' ? 'ins' : 'del';
      const reference = (session: YrsSession) => {
        const segments = session.storySegments('body');
        const found = segments.filter(segment =>
          segment.kind === 'embed' && segment.payload.modelKind === 'commentReference');
        expect(found).toHaveLength(1);
        const around = segments.filter(segment => segment.kind === 'text' && ['left', 'right'].includes(segment.text));
        expect(around).toHaveLength(2);
        for (const segment of around) expect(segment.attributes[key]).toEqual(found[0]!.attributes[key]);
        return found[0]!.attributes;
      };
      const attributes = reference(projected);
      expect(Object.keys(attributes)).toEqual([key]);
      const revision = attributes[key] as Record<string, unknown>;
      expect(String(revision.id)).toBe(change.id);
      expect(revision.author).toBe(change.author);
      expect(revision.date).toBe(change.date);
      if (change === MOVE_FROM || change === MOVE_TO) expect(revision.isMovePair).toBe(true);
      else expect('isMovePair' in revision).toBe(false);
      expect(reference(engine)).toEqual(attributes);
    }
  });

  it('an equation inside a tracked insertion is not yet kept after typing elsewhere in the paragraph', async () => {
    const source = paragraph(tracked(INS, `${t('left')}${MATH}${t('right')}`));
    const xml = part(await typedAndSaved(docx(source), 'X'), 'word/document.xml');
    expect(render(body(xml))).toBe('XHeadleftright tail');
    expect(trackedContent(xml, INS).content).toBe('leftright');
    expect(count(xml, /<m:oMath\b/g)).toBe(0);
  });
});

(readFieldsInChanges ? describe : describe.skip)('a field inside a tracked change', () => {
  beforeEach(() => readFieldsInChanges!(true));
  afterEach(() => readFieldsInChanges!(false));
  const char = (type: string) => run(`<w:fldChar w:fldCharType="${type}"/>`);
  const complex = (deleted: boolean, result = '7') => {
    const code = deleted ? 'delInstrText' : 'instrText';
    return `${char('begin')}${run(`<w:${code} xml:space="preserve"> NUMPAGES </w:${code}>`)}${char('separate')}${(deleted ? dt : t)(result)}${char('end')}`;
  };
  const simple = (deleted: boolean) => `<w:fldSimple w:instr=" PAGE ">${(deleted ? dt : t)('7')}</w:fldSimple>`;
  const codes = (xml: string) => [...xml.matchAll(/<w:(?:instrText|delInstrText)\b[^>]*>[^<]*|w:instr="[^"]*"|w:fldCharType="\w+"/g)]
    .map(([code]) => code.replace(' xml:space="preserve"', ''));

  for (const change of [INS, DEL, MOVE_FROM, MOVE_TO]) for (const [name, field] of [['PAGE', simple], ['NUMPAGES', complex]] as const) {
    const deleted = change.kind === 'deletion', text = textFor(change);
    const inner = `${text('left')}${field(deleted)}${text('right')}`, written = codes(field(change === DEL));
    for (const [mode, suggesting] of MODES) {
      it(`${name} stays in w:${change.tag} ${mode}`, async () => {
        let bytes = docx(paragraph(tracked(change, inner)));
        for (const typed of ['X', 'Y']) {
          bytes = await typedAndSaved(bytes, typed, suggesting);
          const xml = part(bytes, 'word/document.xml');
          const wrapper = trackedContent(xml, change);
          expect(wrapper.content).toBe('left7right');
          expect(codes(wrapper.raw)).toEqual(written);
          expect(codes(xml)).toEqual(written);
          expect(count(wrapper.raw, change === DEL ? /<w:t\b/g : /<w:delText\b/g)).toBe(0);
        }
      });
    }
  }

  for (const change of [INS, DEL]) for (const resolution of ['accept', 'reject'] as const) {
    it(`${resolution} of w:${change.tag} ${(change === INS) === (resolution === 'accept') ? 'keeps' : 'removes'} the field`, async () => {
      for (const field of [simple, complex]) {
        const text = textFor(change);
        const saved = await resolvedAndSaved(docx(paragraph(tracked(change, `${text('left')}${field(change === DEL)}`))), change, resolution);
        const xml = part(saved, 'word/document.xml');
        const kept = (change === INS) === (resolution === 'accept');
        expect(render(body(xml))).toBe(kept ? 'Headleft7 tail' : 'Head tail');
        expect(codes(xml)).toEqual(kept ? codes(field(false)) : []);
        expect(count(xml, /<w:(?:ins|del|delText|delInstrText)\b/g)).toBe(0);
      }
    });
  }

  it('comes back when accepting its deletion is undone, and goes again on redo', async () => {
    for (const field of [simple, complex]) {
      const session = await opened(docx(paragraph(tracked(DEL, field(true)))));
      const saved = async () => codes(part(await save(session), 'word/document.xml'));
      session.beginUndoCapture();
      session.acceptChange({ revisionId: session.listRevisions()[0]!.revisionId });
      expect(await saved()).toEqual([]);
      expect(session.undo()).toBe(true);
      expect(await saved()).toEqual(codes(field(true)));
      expect(session.redo()).toBe(true);
      expect(await saved()).toEqual([]);
    }
  });

  it('is kept when a suggestion deletes the text around it', async () => {
    for (const field of [simple, complex]) {
      const session = await opened(docx(paragraph(field(false))));
      const { paraId } = session.paragraphs('body')[0]!;
      session.deleteRange({ story: 'body', start: { paraId, offset: 2 }, end: { paraId, offset: 7 } }, SUGGESTER);
      const xml = part(await save(session), 'word/document.xml');
      const deleted = [...xml.matchAll(/<w:del\b[^>]*>([\s\S]*?)<\/w:del>/g)].map(([, content]) => content).join('');
      expect(render(deleted)).toBe('ad7 t');
      expect(codes(deleted)).toEqual(codes(field(true)));
      expect(codes(xml)).toEqual(codes(field(true)));
    }
  });

  it('keeps only its text when its parts sit in separate insertions', async () => {
    const parts = [`${char('begin')}${run('<w:instrText> PAGE </w:instrText>')}${char('separate')}`, `${t('7')}${char('end')}`];
    const xml = part(await typedAndSaved(docx(paragraph(parts.map(inner => tracked(INS, inner)).join(''))), 'X'), 'word/document.xml');
    expect(render(body(xml))).toBe('XHead7 tail');
    expect(codes(xml)).toEqual([]);
    expect(count(xml, /<w:fldChar\b/g)).toBe(0);
  });

  it('keeps each field that ends in its insertion and the text of the others', async () => {
    const open = (code: string, result: string) => `${char('begin')}${run(`<w:instrText>${code}</w:instrText>`)}${char('separate')}${t(result)}`;
    const end = char('end');
    for (const [parts, kept] of [
      [[open('PAGE', '1'), `${end}${open('DATE', '2')}`, end], []],
      [[`${open('PAGE', '1')}${end}${open('DATE', '2')}`, end], ['PAGE']],
    ] as const) {
      const xml = part(await typedAndSaved(docx(paragraph(parts.map(inner => tracked(INS, inner)).join(''))), 'X'), 'word/document.xml');
      expect(render(body(xml))).toBe('XHead12 tail');
      expect(codes(xml).filter(code => code.includes('instrText'))).toEqual(kept.map(code => `<w:instrText>${code}`));
      expect(count(xml, /<w:fldChar\b/g)).toBe(kept.length * 3);
    }
  });

  const linked = (code: string, inner: string) =>
    `${char('begin')}${run(`<w:instrText xml:space="preserve"> ${code} </w:instrText>`)}${char('separate')}${inner}${char('end')}`;

  it('keeps the text of a link in a field that a suggestion deletes', async () => {
    const session = await opened(docx(paragraph(linked('REF a', `<w:hyperlink w:anchor="top">${t('link')}</w:hyperlink>`))));
    const { paraId } = session.paragraphs('body')[0]!;
    const at = (offset: number) => ({ story: 'body', paraId, offset });
    session.deleteRange({ story: 'body', start: at(4), end: at(9) }, SUGGESTER);
    const xml = body(part(await save(session), 'word/document.xml'));
    expect(render(xml)).toBe('Headlink tail');
    expect(count(xml, /<w:fldChar\b/g)).toBe(3);
    expect(count(xml, /<w:del\b/g)).toBeGreaterThan(0);
  });

  it('keeps the words of a contents line that a suggestion deletes when the file is opened again', async () => {
    const entry = `<w:hyperlink w:anchor="top">${t('Chapter 1')}${run('<w:tab/>')}${linked('PAGEREF top', t('3'))}</w:hyperlink>`;
    const session = await opened(docx(`<w:p w14:paraId="1A2B3C01">${linked('TOC', entry)}</w:p><w:p w14:paraId="1A2B3C02">${t('Next')}</w:p>`));
    const { paraId } = session.paragraphs('body')[0]!;
    const line = session.storySegments('body').slice(0, session.storySegments('body').findIndex(segment => segment.kind === 'pilcrow'));
    const length = line.reduce((sum, segment) => sum + (segment.kind === 'text' ? segment.text.length : 1), 0);
    session.deleteRange({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: length } }, SUGGESTER);
    const again = await opened(await save(session));
    for (const { revisionId } of again.listRevisions()) again.rejectChange({ revisionId });
    expect(render(body(part(await save(again), 'word/document.xml')))).toBe('Chapter 13Next');
  });

  it('keeps a page break in its place beside a field whose change is accepted or rejected', async () => {
    const pageBreak = run('<w:br w:type="page"/>');
    for (const [change, resolution, kept] of [[INS, 'accept', '7'], [INS, 'reject', ''], [DEL, 'accept', ''], [DEL, 'reject', '7']] as const) {
      const field = tracked(change, complex(change === DEL));
      for (const [inner, text] of [[`${pageBreak}${field}`, `[br]${kept}`], [`${field}${pageBreak}`, `${kept}[br]`]] as const) {
        const saved = await resolvedAndSaved(docx(paragraph(inner)), change, resolution);
        expect(render(body(part(saved, 'word/document.xml')))).toBe(`Head${text} tail`);
      }
    }
  });

  it('keeps a page break whose line loses its only field, unless the change held the break too', async () => {
    const pageBreak = run('<w:br w:type="page"/>');
    for (const [change, resolution] of [[INS, 'reject'], [DEL, 'accept']] as const) {
      const bytes = docx(`<w:p w14:paraId="1A2B3C01">${pageBreak}${tracked(change, complex(change === DEL))}</w:p><w:p w14:paraId="1A2B3C02">${t('Next')}</w:p>`);
      const saved = await resolvedAndSaved(bytes, change, resolution);
      expect(render(body(part(saved, 'word/document.xml')))).toBe('[br]Next');
      const inside = docx(`<w:p w14:paraId="1A2B3C01">${tracked(change, `${pageBreak}${complex(change === DEL)}`)}</w:p><w:p w14:paraId="1A2B3C02">${t('Next')}</w:p>`);
      expect(render(body(part(await resolvedAndSaved(inside, change, resolution), 'word/document.xml')))).toBe('Next');
    }
  });

  it('keeps a page break that another change or a link holds when the only field of its line goes', async () => {
    const pageBreak = run('<w:br w:type="page"/>'), another = 'w:id="51" w:author="Lin" w:date="2025-03-04T05:06:07Z"';
    const holders = [`<w:ins ${another}>${pageBreak}</w:ins>`, `<w:del ${another}>${pageBreak}</w:del>`, `<w:hyperlink w:anchor="top">${pageBreak}</w:hyperlink>`];
    for (const [change, resolution] of [[INS, 'reject'], [DEL, 'accept']] as const) for (const holder of holders) {
      const field = tracked(change, complex(change === DEL));
      for (const [line, next] of [[`${holder}${field}`, 'Next'], [`${holder}${field}`, ''], [`${field}${holder}`, '']] as const) {
        const behind = next && `<w:p w14:paraId="1A2B3C03">${t(next)}</w:p>`;
        const bytes = docx(`<w:p w14:paraId="1A2B3C01">${t('Head')}</w:p><w:p w14:paraId="1A2B3C02">${line}</w:p>${behind}`);
        expect(render(body(part(await resolvedAndSaved(bytes, change, resolution), 'word/document.xml')))).toBe(`Head[br]${next}`);
      }
    }
  });

  it('takes the page and column breaks in the text of a field in a change along with it', async () => {
    for (const type of ['page', 'column']) {
      const inner = `${t('One')}${run(`<w:br w:type="${type}"/>`)}${t('Two')}`, first = inner.replace(t('One'), '');
      for (const field of [linked('REF a', inner), linked('REF a', first), `<w:fldSimple w:instr=" REF a ">${inner}</w:fldSimple>`]) {
        for (const [change, resolution, kept] of [[INS, 'accept', true], [INS, 'reject', false], [DEL, 'accept', false], [DEL, 'reject', true]] as const) {
          for (const next of ['', 'Next']) {
            const behind = next && `<w:p w14:paraId="1A2B3C03">${t(next)}</w:p>`;
            const bytes = docx(`<w:p w14:paraId="1A2B3C01">${t('Head')}</w:p><w:p w14:paraId="1A2B3C02">${tracked(change, field)}</w:p>${behind}`);
            const saved = await resolvedAndSaved(bytes, change, resolution);
            expect(render(body(part(saved, 'word/document.xml')))).toBe(`Head${kept ? render(field) : ''}${next}`);
          }
        }
      }
    }
  });

  it('leaves a page break with the change that holds it and a link, whoever inserted the field behind it', async () => {
    const inserted = (id: string, author: string, inner: string) => `<w:ins w:id="${id}" w:author="${author}" w:date="2025-03-04T05:06:07Z">${inner}</w:ins>`;
    const first = inserted('41', 'Grace', `${run('<w:br w:type="page"/>')}<w:hyperlink w:anchor="top">${t('link')}</w:hyperlink>`);
    for (const author of ['Grace', 'Lin']) for (const rejected of [['Grace', 'Lin'], ['Lin']]) {
      const session = await opened(docx(`<w:p w14:paraId="1A2B3C01">${t('Head')}</w:p><w:p w14:paraId="1A2B3C02">${first}${inserted('42', author, `${t('Page')}${simple(false)}`)}</w:p>`));
      for (const revisionId of new Set(session.listRevisions().filter(entry => rejected.includes(entry.author)).map(entry => entry.revisionId))) session.rejectChange({ revisionId });
      const text = render(body(part(await save(session), 'word/document.xml')));
      expect(text).toBe(rejected.length === 2 ? 'Head' : author === 'Lin' ? 'Head[br]link' : 'Head[br]linkPage7');
    }
  });

  it('takes a page break along with the rest of its change, which a bookmark cuts in two', async () => {
    const bookmark = '<w:bookmarkStart w:id="9" w:name="here"/><w:bookmarkEnd w:id="9"/>', pageBreak = run('<w:br w:type="page"/>');
    for (const [change, resolution] of [[INS, 'reject'], [DEL, 'accept']] as const) for (const second of [change.id, '51']) for (const next of ['', 'Next']) {
      const rest = tracked(change, `${textFor(change)('Page')}${simple(change === DEL)}`).replace(`w:id="${change.id}"`, `w:id="${second}"`);
      const behind = next && `<w:p w14:paraId="1A2B3C03">${t(next)}</w:p>`;
      const bytes = docx(`<w:p w14:paraId="1A2B3C01">${t('Head')}</w:p><w:p w14:paraId="1A2B3C02">${tracked(change, pageBreak)}${bookmark}${rest}</w:p>${behind}`);
      const xml = body(part(await resolvedAndSaved(bytes, change, resolution), 'word/document.xml'));
      expect(render(xml)).toBe(`Head${next}`);
      expect(count(xml, /<w:bookmark(?:Start|End)\b/g)).toBe(2);
    }
  });

  it('tells two changes of one person without a date apart by their number', async () => {
    const inserted = (id: string, inner: string) => `<w:ins w:id="${id}" w:author="Grace">${inner}</w:ins>`;
    const pageBreak = run('<w:br w:type="page"/>'), link = `<w:hyperlink w:anchor="top">${t('link')}</w:hyperlink>`, page = `${t('Page')}${simple(false)}`;
    for (const [first, second, rejected, text] of [
      [`${pageBreak}${page}`, link, 0, 'Headlink'], [`${pageBreak}${link}`, page, 1, 'Head[br]link'],
    ] as const) {
      const session = await opened(docx(`<w:p w14:paraId="1A2B3C01">${t('Head')}</w:p><w:p w14:paraId="1A2B3C02">${inserted('41', first)}${inserted('42', second)}</w:p>`));
      session.rejectChange({ revisionId: [...new Set(session.listRevisions().map(entry => entry.revisionId))][rejected]! });
      expect(render(body(part(await save(session), 'word/document.xml')))).toBe(text);
    }
  });

  it('keeps a page break in front of an accepted field whose own text holds one', async () => {
    const pageBreak = run('<w:br w:type="page"/>'), inner = `${t('One')}${pageBreak}${t('Two')}`;
    for (const field of [linked('REF a', inner), `<w:fldSimple w:instr=" REF a ">${inner}</w:fldSimple>`]) for (const [change, resolution] of [[INS, 'accept'], [DEL, 'reject']] as const) {
      const bytes = docx(`<w:p w14:paraId="1A2B3C01">${t('Head')}</w:p><w:p w14:paraId="1A2B3C02">${pageBreak}${tracked(change, field)}</w:p><w:p w14:paraId="1A2B3C03">${t('Next')}</w:p>`);
      expect(render(body(part(await resolvedAndSaved(bytes, change, resolution), 'word/document.xml')))).toBe('Head[br]One[br]TwoNext');
    }
  });

  it('keeps a page break behind an accepted field whose own text holds one', async () => {
    const pageBreak = run('<w:br w:type="page"/>'), inner = `${t('One')}${pageBreak}${t('Two')}`;
    for (const field of [linked('REF a', inner), `<w:fldSimple w:instr=" REF a ">${inner}</w:fldSimple>`]) for (const next of ['', 'Next']) {
      const behind = next && `<w:p w14:paraId="1A2B3C03">${t(next)}</w:p>`;
      const session = await opened(docx(`<w:p w14:paraId="1A2B3C01">${t('Head')}</w:p><w:p w14:paraId="1A2B3C02">${tracked(INS, `${t('A')}${field}`)}${pageBreak}</w:p>${behind}`));
      session.acceptChange({ revisionId: session.listRevisions()[0]!.revisionId });
      const text = async () => render(body(part(await save(session), 'word/document.xml')));
      expect(await text()).toBe(`HeadAOne[br]Two[br]${next}`);
      session.insertText({ story: 'body', paraId: session.paragraphs('body')[1]!.paraId, offset: 0 }, 'X');
      expect(await text()).toBe(`HeadXAOne[br]Two[br]${next}`);
    }
  });

  it('writes a page break in front of or inside a field in a change once after an edit of its line or the next', async () => {
    const pageBreak = run('<w:br w:type="page"/>');
    for (const change of [INS, DEL]) for (const [line, shown] of [
      [`${pageBreak}${tracked(change, complex(change === DEL))}`, '[br]7'],
      [tracked(change, linked('REF a', `${t('One')}${pageBreak}${t('Two')}`)), 'One[br]Two'],
    ] as const) {
      const bytes = docx(`<w:p w14:paraId="1A2B3C01">${line}</w:p><w:p w14:paraId="1A2B3C02">${t('Next')}</w:p>`);
      for (const [edit, next] of [['bold', 'Next'], ['typing', 'XNext']] as const) {
        const session = await opened(bytes), [first, second] = session.paragraphSpans('body');
        if (edit === 'typing') session.insertText({ story: 'body', paraId: second!.paraId, offset: 0 }, 'X');
        else session.toggleMark({ story: 'body', start: { paraId: first!.paraId, offset: 0 }, end: { paraId: first!.paraId, offset: first!.length } }, { type: 'bold' });
        expect(render(body(part(await save(session), 'word/document.xml')))).toBe(`${shown}${next}`);
      }
    }
  });

  it('keeps comments, bookmarks and foreign markup in place behind a field in a change that holds a link', async () => {
    const mark = '<x:mark xmlns:x="urn:example:x" n="1"/>', bookmark = '<w:bookmarkStart w:id="9" w:name="here"/><w:bookmarkEnd w:id="9"/>';
    const field = tracked(INS, linked('REF a', `<w:hyperlink w:anchor="top">${t('link')}</w:hyperlink>`));
    const bytes = docx(paragraph(`${field}${bookmark}${t('one')}${mark}${t('two')}${COMMENTED}${COMMENT_REFERENCE}`));
    const typed = await typedAndSaved(bytes, 'X'), accepted = await resolvedAndSaved(bytes, INS, 'accept');
    for (const saved of [typed, accepted]) {
      const xml = body(part(saved, 'word/document.xml')).replace('X', '');
      const before = (sign: string) => render(xml.slice(0, xml.indexOf(sign)));
      expect(before('<w:bookmarkStart')).toBe('Headlink');
      if (saved === accepted) expect(before('<x:mark')).toBe('Headlinkone');
      expect(before('<w:commentRangeStart')).toBe('Headlinkonetwo');
      expect(before('<w:commentRangeEnd')).toBe('Headlinkonetwonoted');
      expect(render(xml)).toBe('Headlinkonetwonoted[ref 5] tail');
    }
  });

  it('keeps a bookmark and a comment behind a field with a link that a suggestion deletes', async () => {
    const bookmark = '<w:bookmarkStart w:id="9" w:name="here"/><w:bookmarkEnd w:id="9"/>', link = `<w:hyperlink w:anchor="top">${t('link')}</w:hyperlink>`;
    const number = linked('PAGEREF a', `${t('1')}<w:r><w:rPr><w:b/></w:rPr><w:t>2</w:t></w:r>`);
    const entry = linked('TOC', `<w:hyperlink w:anchor="a">${t('link')}${number}</w:hyperlink>`);
    for (const [field, shown] of [
      [linked('REF a', link), 'link'], [linked('REF a', `<w:fldSimple w:instr=" PAGE ">${t('link')}</w:fldSimple>`), 'link'], [entry, 'link12'],
    ] as const) {
      const session = await opened(docx(paragraph(`${field}${t('one')}${bookmark}${t('two')}${COMMENTED}${COMMENT_REFERENCE}`)));
      const { paraId } = session.paragraphs('body')[0]!, at = (offset: number) => ({ paraId, offset });
      const end = session.storySegments('body').slice(1).findIndex(segment => segment.kind === 'text' && segment.text.startsWith('one'));
      const length = session.storySegments('body').slice(1, end + 1).reduce((sum, segment) => sum + (segment.kind === 'text' ? segment.text.length : 1), 0);
      session.deleteRange({ story: 'body', start: at(4), end: at(4 + length) }, SUGGESTER);
      const xml = body(part(await save(session), 'word/document.xml')), before = (sign: string) => render(xml.slice(0, xml.indexOf(sign)));
      expect(before('<w:bookmarkStart')).toBe(`Head${shown}one`);
      expect(before('<w:commentRangeStart')).toBe(`Head${shown}onetwo`);
    }
  });

  it('keeps the end of a move and the font of the text behind a moved field that holds a link', async () => {
    const field = linked('REF a', `<w:hyperlink w:anchor="top">${t('link')}</w:hyperlink>`);
    const moved = `<w:moveFromRangeStart w:id="50" w:author="Grace" w:date="2025-03-04T05:06:07Z" w:name="move1"/>${tracked(MOVE_FROM, field)}<w:moveFromRangeEnd w:id="50"/>`;
    const code = '<w:r><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/></w:rPr><w:t>code</w:t></w:r>';
    const xml = body(part(await typedAndSaved(docx(paragraph(`${moved}${t('one')}${code}`)), 'X'), 'word/document.xml')).replace('X', '');
    expect(render(xml.slice(0, xml.indexOf('<w:moveFromRangeEnd')))).toBe('Headlink');
    expect(render(xml)).toBe('Headlinkonecode tail');
    const fonts = [...xml.matchAll(/<w:r\b[^>]*>(?:(?!<\/w:r>)[\s\S])*?<\/w:r>/g)].filter(([found]) => found.includes('Courier New'));
    expect(fonts.map(([found]) => render(found)).join('')).toBe('code');
  });

  it('keeps the words of a deleted contents line whose link holds deleted text and a page reference', async () => {
    const deleted = (code: string, inner: string) =>
      `${char('begin')}${run(`<w:delInstrText xml:space="preserve"> ${code} </w:delInstrText>`)}${char('separate')}${inner}${char('end')}`;
    const entry = `<w:hyperlink w:anchor="top">${dt('Entry')}${deleted('PAGEREF top', dt('7'))}</w:hyperlink>`;
    for (const line of [deleted('TOC', entry), entry]) {
      const bytes = docx(paragraph(tracked(DEL, line)));
      for (const [saved, words] of [
        [await typedAndSaved(bytes, 'X'), 'XHeadEntry7 tail'],
        [await resolvedAndSaved(bytes, DEL, 'reject'), 'HeadEntry7 tail'],
        [await resolvedAndSaved(bytes, DEL, 'accept'), 'Head tail'],
      ] as const) expect(render(body(part(saved, 'word/document.xml')))).toBe(words);
      const typed = body(part(await typedAndSaved(bytes, 'X'), 'word/document.xml')), change = typed.slice(typed.indexOf('<w:del '), typed.indexOf('</w:del>'));
      expect(change).toContain('<w:delText');
      expect(change).not.toMatch(/<w:t[ >]|<w:instrText[ >]/);
    }
  });

  it('both seeders leave the field out of a document that may be shared', async () => {
    readFieldsInChanges!(false);
    for (const change of [INS, DEL, MOVE_FROM, MOVE_TO]) for (const field of [simple, complex]) {
      const bytes = docx(paragraph(tracked(change, field(change.kind === 'deletion'))));
      const engine = await createYrsSession({ clientId: (clientId += 1) });
      const projected = await createYrsSession({ clientId: (clientId += 1) });
      sessions.push(engine, projected);
      engine.seedFromDocx(bytes);
      documentToYrs(projected, await parseDocx(bytes.buffer as ArrayBuffer, { preloadFonts: false }));
      const read = (session: YrsSession) => session.storySegments('body').filter(segment => segment.kind === 'embed');
      expect(read(engine)).toHaveLength(0);
      expect(read(projected)).toEqual(read(engine));
    }
  });
});

(readFieldsInChanges ? describe : describe.skip)('a tracked change inside a hyperlink', () => {
  beforeEach(() => readFieldsInChanges!(true));
  afterEach(() => readFieldsInChanges!(false));
  const inside = (change: Change) => paragraph(`<w:hyperlink w:anchor="top">${t('one')}${tracked(change, textFor(change)('two'))}${t('three')}</w:hyperlink>`);
  const linked = (xml: string) => [...xml.matchAll(/<w:hyperlink w:anchor="top"[^>]*>(.*?)<\/w:hyperlink>/g)].map(([, content]) => render(content!)).join('');

  for (const change of [INS, DEL]) {
    it(`keeps its words in w:${change.tag} after typing elsewhere in the paragraph`, async () => {
      let bytes = docx(inside(change));
      for (const typed of ['X', 'Y']) {
        bytes = await typedAndSaved(bytes, typed, undefined);
        const xml = part(bytes, 'word/document.xml');
        expect(linked(xml)).toBe('onetwothree');
        expect(trackedContent(xml, change).content).toBe('two');
      }
    });

    for (const resolution of ['accept', 'reject'] as const) it(`${resolution} of w:${change.tag}`, async () => {
      const xml = part(await resolvedAndSaved(docx(inside(change)), change, resolution), 'word/document.xml');
      expect(linked(xml)).toBe((change === INS) === (resolution === 'accept') ? 'onetwothree' : 'onethree');
      expect(count(xml, /<w:(?:ins|del|delText)\b/g)).toBe(0);
    });
  }

  it('saves the source document part unchanged without an edit', async () => {
    const bytes = docx(inside(INS));
    expect(part(await save(await opened(bytes)), 'word/document.xml')).toBe(part(bytes, 'word/document.xml'));
  });
});

describe('a hyperlink inside a tracked change', () => {
  const link = (change: Change) => `<w:hyperlink w:anchor="top">${textFor(change)('link')}</w:hyperlink>`;
  const around = (change: Change) => paragraph(tracked(change, `${textFor(change)('one')}${link(change)}${textFor(change)('two')}`));

  for (const change of [INS, DEL, MOVE_FROM, MOVE_TO]) {
    for (const [mode, suggesting] of MODES) {
      it(`keeps its text in w:${change.tag} ${mode}`, async () => {
        let bytes = docx(around(change));
        for (const typed of ['X', 'Y']) {
          bytes = await typedAndSaved(bytes, typed, suggesting);
          const xml = part(bytes, 'word/document.xml');
          const wrapper = trackedContent(xml, change);
          const tag = change === DEL ? 'delText' : 't';
          expect(wrapper.content).toBe('onelinktwo');
          expect(wrapper.raw).toMatch(new RegExp(`<w:hyperlink w:anchor="top"[^>]*><w:r>(?:<w:rPr>.*?</w:rPr>)?<w:${tag}\\b[^>]*>link</w:${tag}></w:r></w:hyperlink>`));
          if (change !== MOVE_FROM) expect(count(wrapper.raw, change === DEL ? /<w:t\b/g : /<w:delText\b/g)).toBe(0);
          expect(render(body(xml))).toContain('Headonelinktwo tail');
        }
      });
    }
  }

  it('goes when the deletion is accepted and comes back as live text when it is rejected', async () => {
    const accepted = part(await resolvedAndSaved(docx(around(DEL)), DEL, 'accept'), 'word/document.xml');
    expect(render(body(accepted))).toBe('Head tail');
    expect(count(accepted, /<w:hyperlink\b/g)).toBe(0);
    const rejected = part(await resolvedAndSaved(docx(around(DEL)), DEL, 'reject'), 'word/document.xml');
    expect(render(body(rejected))).toBe('Headonelinktwo tail');
    expect(count(rejected, /<w:(?:del|delText)\b/g)).toBe(0);
    expect(rejected).toMatch(/<w:hyperlink w:anchor="top"[^>]*><w:r>(?:<w:rPr>.*?<\/w:rPr>)?<w:t\b[^>]*>link<\/w:t><\/w:r><\/w:hyperlink>/);
  });

  it('with a page number that a suggestion deletes comes back whole when the file is opened again and the deletion is rejected', async () => {
    const code = `${run('<w:fldChar w:fldCharType="begin"/>')}${run('<w:instrText xml:space="preserve"> PAGEREF top </w:instrText>')}${run('<w:fldChar w:fldCharType="separate"/>')}${t('7')}${run('<w:fldChar w:fldCharType="end"/>')}`;
    for (const number of [`<w:fldSimple w:instr=" PAGEREF top ">${t('7')}</w:fldSimple>`, code]) {
      const session = await opened(docx(paragraph(`<w:hyperlink w:anchor="top">${t('Page ')}${number}</w:hyperlink>`)));
      const { paraId } = session.paragraphs('body')[0]!;
      session.deleteRange({ story: 'body', start: { paraId, offset: 4 }, end: { paraId, offset: 10 } }, SUGGESTER);
      const again = await opened(await save(session));
      const removed = new Set(again.listRevisions().filter(({ kind }) => kind === 'deletion').map(({ revisionId }) => revisionId));
      expect(removed.size).toBeGreaterThan(0);
      for (const revisionId of removed) again.rejectChange({ revisionId });
      expect(render(body(part(await save(again), 'word/document.xml')))).toBe('HeadPage 7 tail');
    }
  });

  it('keeps its text through undo, redo and in a peer session', async () => {
    const session = await opened(docx(around(DEL)));
    const peer = await createYrsSession({ clientId: (clientId += 1) });
    sessions.push(peer);
    peer.openDocx(docx(around(DEL)), false);
    peer.loadState(session.encodeState());
    session.beginUndoCapture();
    session.insertText({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 0 }, 'X');
    const saved = async (from: YrsSession) => {
      const xml = part(await save(from), 'word/document.xml');
      return [render(body(xml)), trackedContent(xml, DEL).content, count(xml, /<w:hyperlink\b/g)];
    };
    expect(await saved(session)).toEqual(['XHeadonelinktwo tail', 'onelinktwo', 1]);
    expect(session.undo()).toBe(true);
    expect(await saved(session)).toEqual(['Headonelinktwo tail', 'onelinktwo', 1]);
    expect(session.redo()).toBe(true);
    expect(await saved(session)).toEqual(['XHeadonelinktwo tail', 'onelinktwo', 1]);
    peer.applyUpdate(session.encodeStateAsUpdate(peer.encodeStateVector()));
    expect(await saved(peer)).toEqual(['XHeadonelinktwo tail', 'onelinktwo', 1]);
  });

  it('a formatting edit is saved and drops an equation inside a tracked insertion, as beside plain deleted text', async () => {
    for (const deleted of [dt('gone'), link(DEL)]) {
      const session = await opened(docx(paragraph(`${tracked(DEL, deleted)}${tracked(INS, `${t('in')}${MATH}`)}`)));
      const { paraId } = session.paragraphs('body')[0]!;
      session.toggleMark({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 4 } }, { type: 'bold' });
      const xml = part(await save(session), 'word/document.xml');
      expect(xml).toMatch(/<w:b\/><\/w:rPr><w:t\b[^>]*>Head<\/w:t>/);
      expect(trackedContent(xml, DEL).content).toBe(deleted === link(DEL) ? 'link' : 'gone');
      expect(count(xml, /<m:oMath\b/g)).toBe(0);
    }
  });

  it('saves the source document part unchanged without an edit', async () => {
    const bytes = docx(around(DEL));
    expect(part(await save(await opened(bytes)), 'word/document.xml')).toBe(part(bytes, 'word/document.xml'));
  });
});
