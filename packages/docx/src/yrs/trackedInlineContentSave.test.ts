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
const FOOTNOTE_REFERENCE = run('<w:footnoteReference w:id="2"/>');
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0));
const IMAGE = run('<w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="Picture"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>');
const COMMENTED = '<w:commentRangeStart w:id="5"/><w:r><w:t>noted</w:t></w:r><w:commentRangeEnd w:id="5"/>';

const textFor = (change: Change) => (change.kind === 'deletion' ? dt : t);
const paragraph = (inner: string) => `<w:p w14:paraId="1A2B3C01" w14:textId="1A2B3C01">${t('Head')}${inner}${t(' tail')}</w:p>`;
const documentXml = (body: string) => `<w:document ${NAMESPACES}><w:body>${body}${SECTION}</w:body></w:document>`;

function docx(body: string): Uint8Array {
  return docxOf(documentXml(body));
}

function docxOf(xml: string): Uint8Array {
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/footnotes.xml" ContentType="${OFFICE_DOC}.wordprocessingml.footnotes+xml"/><Override PartName="/word/document.xml" ContentType="${OFFICE_DOC}.wordprocessingml.document.main+xml"/><Override PartName="/word/comments.xml" ContentType="${OFFICE_DOC}.wordprocessingml.comments+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdComments" Type="${R}/comments" Target="comments.xml"/><Relationship Id="rIdFootnotes" Type="${R}/footnotes" Target="footnotes.xml"/><Relationship Id="rIdImage" Type="${R}/image" Target="media/image1.png"/></Relationships>`)],
    ['word/footnotes.xml', toBytes(`<w:footnotes xmlns:w="${W}"><w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>footnote</w:t></w:r></w:p></w:footnote></w:footnotes>`)],
    ['word/media/image1.png', PNG],
    ['word/comments.xml', toBytes(`<w:comments xmlns:w="${W}"><w:comment w:id="5" w:author="Lin" w:date="2025-03-04T05:06:07Z" w:initials="L"><w:p><w:r><w:t>note body</w:t></w:r></w:p></w:comment></w:comments>`)],
    ['word/document.xml', toBytes(xml)],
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

async function seededBoth(bytes: Uint8Array): Promise<[YrsSession, YrsSession]> {
  const engine = await opened(bytes);
  const projected = openedAsSet(await createYrsSession({ clientId: (clientId += 1) }));
  sessions.push(projected);
  documentToYrs(projected, await parseDocx(bytes.buffer as ArrayBuffer, { preloadFonts: false }));
  return [engine, projected];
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

  it('an equation inside a tracked insertion stays after typing elsewhere in the paragraph', async () => {
    const source = paragraph(tracked(INS, `${t('left')}${MATH}${t('right')}`));
    const xml = part(await typedAndSaved(docx(source), 'X'), 'word/document.xml');
    expect(render(body(xml))).toBe('XHeadleftright tail');
    expect(trackedContent(xml, INS).raw).toMatch(/left.*<m:oMath\b.*right/);
    expect(count(xml, /<m:oMath\b/g)).toBe(1);
  });
});

(readFieldsInChanges ? describe : describe.skip)('an equation inside a tracked change', () => {
  beforeEach(() => readFieldsInChanges!(true));
  afterEach(() => readFieldsInChanges!(false));

  for (const change of [INS, DEL, MOVE_TO] as const) {
    it(`an equation inside a tracked ${change.tag} stays between its text`, async () => {
      const text = textFor(change);
      const bytes = docx(paragraph(tracked(change, `${text('left')}${MATH}${text('right')}`)));
      const [engine, projected] = await seededBoth(bytes);
      expect(projected.storySegments('body')).toEqual(engine.storySegments('body'));
      for (const [, suggesting] of MODES) {
        const xml = part(await typedAndSaved(bytes, 'X', suggesting), 'word/document.xml');
        const { raw } = trackedContent(xml, change);
        expect(render(body(xml))).toBe('XHeadleftright tail');
        // An insertion or deletion is written inside the equation, a move around it.
        expect(raw).toMatch(/left[\s\S]*<m:t>x<\/m:t>[\s\S]*right/);
        expect(change === MOVE_TO ? raw : xml).toMatch(/left(?:(?!<m:oMath|right)[\s\S])*<m:oMath>[\s\S]*<\/m:oMath>(?:(?!right)[\s\S])*right/);
        expect(count(xml, /<m:oMath\b/g)).toBe(1);
      }
      for (const resolution of ['accept', 'reject'] as const) {
        const xml = part(await resolvedAndSaved(bytes, change, resolution), 'word/document.xml');
        const kept = (resolution === 'accept') === (change.kind === 'insertion');
        expect(count(xml, /<m:oMath\b/g)).toBe(kept ? 1 : 0);
        expect(render(body(xml))).toBe(kept ? 'Headleftright tail' : 'Head tail');
      }
    });
  }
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

  /** The marks and the letters of a saved line in order: `{` begins a field, `=` is its code, `|` separates it, `}` ends it. */
  const inOrder = (xml: string) => body(xml).replace(/<w:fldChar w:fldCharType="(\w+)"[^>]*>/g, (_, kind: string) => ({ begin: '{', separate: '|', end: '}' })[kind]!)
    .replace(/<w:instrText[^>]*>[^<]*<\/w:instrText>/g, '=').replace(/<[^>]*>/g, '');

  it('keeps a field whose parts sit in separate insertions, and its text', async () => {
    const parts = [`${char('begin')}${run('<w:instrText> PAGE </w:instrText>')}${char('separate')}`, `${t('7')}${char('end')}`];
    const source = docx(paragraph(parts.map(inner => tracked(INS, inner)).join('')));
    const xml = part(await typedAndSaved(source, 'X'), 'word/document.xml');
    expect(render(body(xml))).toBe('XHead7 tail');
    expect(codes(xml)).toEqual(codes(part(source, 'word/document.xml')));
    expect(inOrder(xml)).toStartWith('XHead{=|7} tail');
  });

  it('keeps each field, also one that ends in another insertion, and the text of each', async () => {
    const open = (code: string, result: string) => `${char('begin')}${run(`<w:instrText>${code}</w:instrText>`)}${char('separate')}${t(result)}`;
    const end = char('end');
    for (const parts of [
      [open('PAGE', '1'), `${end}${open('DATE', '2')}`, end],
      [`${open('PAGE', '1')}${end}${open('DATE', '2')}`, end],
    ]) {
      const xml = part(await typedAndSaved(docx(paragraph(parts.map(inner => tracked(INS, inner)).join(''))), 'X'), 'word/document.xml');
      expect(render(body(xml))).toBe('XHead12 tail');
      expect(codes(xml).filter(code => code.includes('instrText'))).toEqual(['PAGE', 'DATE'].map(code => `<w:instrText>${code}`));
      expect(inOrder(xml)).toStartWith('XHead{=|1}{=|2} tail');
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

describe('a change inside a hyperlink, in a document others can have open', () => {
  for (const change of [INS, DEL, MOVE_FROM, MOVE_TO]) {
    for (const [place, text] of [['alone in the link', ''], ['beside other text of the link', t('known ')]] as const) {
      it(`stays in the file in w:${change.tag} ${place} after typing in its line`, async () => {
        const link = `<w:hyperlink w:anchor="top">${text}${tracked(change, textFor(change)('new'))}</w:hyperlink>`;
        const xml = part(await typedAndSaved(docx(paragraph(link)), 'X'), 'word/document.xml');
        expect(xml).toContain(link);
        expect(xml).toContain('XHead');
      });
    }
  }
});

describe('what a document others can have open leaves out of a tracked change', () => {
  const code = (result: string, instruction = 'instrText') => run('<w:fldChar w:fldCharType="begin"/>') + run(`<w:${instruction} xml:space="preserve"> PAGEREF top </w:${instruction}>`) +
    run('<w:fldChar w:fldCharType="separate"/>') + result + run('<w:fldChar w:fldCharType="end"/>');
  const link = (inner: string) => `<w:hyperlink w:anchor="top">${inner}</w:hyperlink>`;
  const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p w14:paraId="1A2B3C02">${t('Cell')}</w:p></w:tc></w:tr></w:tbl>`;
  const LINES = {
    'a field in an insertion': tracked(INS, `${t('see ')}${code(t('12'))}${t(' there')}`),
    'only a field in an insertion': tracked(INS, code(t('12'))),
    'a simple field in an insertion': tracked(INS, `${t('see ')}<w:fldSimple w:instr=" PAGE ">${t('12')}</w:fldSimple>`),
    'a field in a deletion': tracked(DEL, `${dt('see ')}${code(dt('12'), 'delInstrText')}`),
    'a link with a field in an insertion': tracked(INS, link(`${t('see ')}${code(t('12'))}`)),
    'a link around an insertion': link(`${t('see ')}${tracked(INS, t('12'))}`),
    'a link around a deletion and an insertion': link(tracked(DEL, dt('11')) + tracked(INS, t('12'))),
    'a deletion in an insertion': tracked(INS, `${t('see ')}${tracked(DEL, dt('12'))}`),
    'an equation in an insertion': tracked(INS, `${t('see ')}${MATH}`),
  };
  const withTable = (line: string) => docx(`${paragraph(line)}${TABLE}<w:p w14:paraId="1A2B3C03">${t('Next')}</w:p>`);
  const center = (session: YrsSession) => session.setTableProperties({ story: 'body', tableIndex: 0 }, { justification: 'center' });
  const documentOf = async (session: YrsSession) => part(await save(session), 'word/document.xml');

  for (const [name, line] of Object.entries(LINES)) {
    it(`${name} stays in the file when a table elsewhere is changed`, async () => {
      const bytes = withTable(line);
      const session = await opened(bytes);
      center(session);
      const late = await createYrsSession({ clientId: (clientId += 1) });
      sessions.push(late);
      late.openDocx(bytes, false);
      late.loadState(session.encodeState());
      const again = await opened(await save(session));
      again.setTableProperties({ story: 'body', tableIndex: 0 }, { justification: 'right' });
      for (const [who, from] of [['editor', session], ['late', late], ['again', again]] as const) {
        const xml = await documentOf(from);
        expect(xml, who).toContain(line);
        expect(xml, who).toMatch(/<w:tblPr>.*<w:jc w:val="(?:center|right)"\/>/);
      }
    });
  }

  /** The words of the first paragraph with the changes, links and fields around them, however its runs are cut. */
  const shape = (xml: string) => [...xml.slice(xml.indexOf('<w:p '), xml.indexOf('</w:p>'))
    .matchAll(/<(\/?)(w:(?:ins|del|hyperlink|fldChar|fldSimple|instrText|delInstrText)|m:oMath)\b[^>]*>|<w:(?:t|delText)\b[^>]*>([^<]*)</g)]
    .map(([, end, name, text]) => text ?? `<${end}${name}>`).join('').replace(/<\/(w:\w+)><\1>/g, '');

  for (const [name, line] of Object.entries(LINES)) {
    for (const [mode, suggesting] of MODES) {
      it(`${name} stays in the file after typing in its line, ${mode}`, async () => {
        const source = paragraph(line);
        const typed = suggesting ? '<w:ins>X</w:ins>Head' : 'XHead';
        expect(shape(part(await typedAndSaved(docx(source), 'X', suggesting), 'word/document.xml'))).toBe(shape(source).replace('Head', typed));
      });
    }
  }

  const HELD = { 'a field in an insertion': tracked(INS, code(t('12'))), 'a link around an insertion': link(tracked(INS, t('12'))) };
  /** The opening of a document is only proven where it holds more lines than were added. */
  const MORE = ['1A2B3C21', '1A2B3C22', '1A2B3C23'].map(id => `<w:p w14:paraId="${id}">${t('More')}</w:p>`).join('');
  const lineAt = (offset: number) => ({ story: 'body', paraId: '1A2B3C01', offset });
  const remove = (session: YrsSession, from: number, to: number) =>
    session.deleteRange({ story: 'body', start: { paraId: '1A2B3C01', offset: from }, end: { paraId: '1A2B3C01', offset: to } });
  const lines = (xml: string) => [...xml.matchAll(/<w:p [^>]*?(?:\/>|>.*?<\/w:p>)/g)].map(([line]) => shape(`${line}</w:p>`));
  /** Expects the lines `whole` of `bytes` after `edit`, saved, saved again, by somebody who joins, and opened again. */
  const expectSaved = async (bytes: Uint8Array, edit: (session: YrsSession) => void, whole: string[]) => {
    const session = await opened(bytes);
    edit(session);
    const late = await createYrsSession({ clientId: (clientId += 1) });
    sessions.push(late);
    late.openDocx(bytes, false);
    late.loadState(session.encodeState());
    const again = await opened(await save(session));
    for (const [who, from] of [['editor', session], ['saved twice', session], ['late', late], ['reopened', again]] as const) {
      expect(lines(await documentOf(from)), who).toEqual(whole);
    }
  };
  /** What an edit makes of the lines of a document, `_` standing for what is left out of the first. */
  const EDITS: Array<[string, string, (session: YrsSession) => void, string[]]> = [
    ['the words in front typed once more', 'Head _ tail', session => session.insertText(lineAt(0), 'Head '), ['Head Head _ tail']],
    ['the words behind typed once more', 'Head _ tail', session => session.insertText(lineAt(10), ' tail'), ['Head _ tail tail']],
    ['a letter typed where it stands', 'Head _ tail', session => session.insertText(lineAt(5), 'X'), ['Head _X tail']],
    ['the letter in front deleted', 'Head _ tail', session => remove(session, 4, 5), ['Head_ tail']],
    ['the letter behind deleted', 'Head _ tail', session => remove(session, 5, 6), ['Head _tail']],
    ['both letters deleted', 'Head _ tail', session => remove(session, 4, 6), ['Headtail']],
    ['both letters deleted and typed again, as in the file', 'Head _ tail', session => { remove(session, 4, 6); session.insertText(lineAt(4), '  '); }, ['Head _ tail']],
    ['both letters deleted and typed again in an edited line', 'Head _ tail', session => { remove(session, 4, 6); session.insertText(lineAt(4), '  '); session.insertText(lineAt(10), '!'); }, ['Head  tail!']],
    ['the line emptied', 'Head _ tail', session => remove(session, 0, 10), ['']],
    ['Enter in front of it', 'Head _ tail', session => session.splitParagraph(lineAt(2)), ['He', 'ad _ tail']],
    ['Enter where it stands', 'Head _ tail', session => session.splitParagraph(lineAt(5)), ['Head _', ' tail']],
    ['Enter behind it', 'Head _ tail', session => session.splitParagraph(lineAt(7)), ['Head _ t', 'ail']],
    ['the next line joined', 'Head _ tail', session => session.mergeParagraphs('body', '1A2B3C01'), ['Head _ tailNext']],
    ['a letter typed, at the start of the line', '_tail', session => session.insertText(lineAt(4), 'X'), ['_tailX']],
    ['the first letter deleted, at the start of the line', '_tail', session => remove(session, 0, 1), ['_ail']],
    ['a letter typed, at the end of the line', 'Head_', session => session.insertText(lineAt(0), 'X'), ['XHead_']],
    ['the last letter deleted, at the end of the line', 'Head_', session => remove(session, 3, 4), ['Hea_']],
    ['a letter typed, alone in the line', '_', session => session.insertText(lineAt(0), 'X'), ['X_']],
    ['Enter, alone in the line', '_', session => session.splitParagraph(lineAt(0)), ['_', '']],
    ['the line deleted, alone in it', '_', session => session.deleteRange({ story: 'body', start: { paraId: '1A2B3C01', offset: 0 }, end: { paraId: '1A2B3C03', offset: 0 } }), ['Next']],
  ];
  for (const [held, inner] of Object.entries(HELD)) {
    it(`${held} does not come back beside what a colleague types while its neighbours are deleted`, async () => {
      const bytes = docx(`<w:p w14:paraId="1A2B3C01">${t('Head ')}${inner}${t(' tail')}</w:p>${MORE}`);
      const session = await opened(bytes);
      const colleague = await createYrsSession({ clientId: (clientId += 1) });
      sessions.push(colleague);
      colleague.openDocx(bytes, false);
      colleague.loadState(session.encodeState());
      colleague.insertText(lineAt(5), '  ');
      colleague.insertText(lineAt(12), '!');
      remove(session, 4, 6);
      session.applyUpdate(colleague.encodeStateAsUpdate(session.encodeStateVector()));
      colleague.applyUpdate(session.encodeStateAsUpdate(colleague.encodeStateVector()));
      for (const from of [session, colleague]) expect(lines(await documentOf(from))).toEqual(['Head  tail!', 'More', 'More', 'More']);
    });

    for (const [name, line, edit, expected] of EDITS) {
      it(`${held} goes with the letters around it: ${name}`, async () => {
        const [front, behind] = line.split('_') as [string, string];
        const bytes = docx(`<w:p w14:paraId="1A2B3C01">${front && t(front)}${inner}${behind && t(behind)}</w:p><w:p w14:paraId="1A2B3C03">${t('Next')}</w:p>${MORE}`);
        const whole = expected.map(text => text.replace('_', shape(`<w:p >${inner}</w:p>`)));
        if (!whole[0]!.includes('Next')) whole.push('Next');
        whole.push('More', 'More', 'More');
        await expectSaved(bytes, edit, whole);
      });
    }
  }

  const [BEGIN, SEPARATE, END] = ['begin', 'separate', 'end'].map(kind => run(`<w:fldChar w:fldCharType="${kind}"/>`)) as [string, string, string];
  /** `{` begins a field in one change, `}` ends it in another. */
  const PARTS = { '{': tracked(INS, `${BEGIN}${run('<w:instrText xml:space="preserve"> DATE </w:instrText>')}${SEPARATE}`), '}': tracked(INS, END) };
  const second = (offset: number) => ({ story: 'body', paraId: '1A2B3C04', offset });
  const PARTED: Array<[string, string[], (session: YrsSession) => void, string[]]> = [
    ['a letter typed in front of it', ['{May} tail'], session => session.insertText(lineAt(0), 'X'), ['X{May} tail']],
    ['a letter typed into what it shows', ['{May} tail'], session => session.insertText(lineAt(1), 'X'), ['{MXay} tail']],
    ['a letter of what it shows deleted', ['{May} tail'], session => remove(session, 0, 1), ['ay tail']],
    ['all it shows deleted', ['{May} tail'], session => remove(session, 0, 3), [' tail']],
    ['one of two in the line deleted', ['A{x}B{y}C'], session => remove(session, 1, 2), ['AB{y}C']],
    ['a letter typed ahead of its beginning', ['Head {', '}Next'], session => session.insertText(lineAt(0), 'X'), ['XHead ', 'Next']],
    ['a letter typed at the end of its first line', ['Head {', '}Next'], session => session.insertText(lineAt(5), 'X'), ['Head X', 'Next']],
    ['a letter typed at the start of its last line', ['Head {', '}Next'], session => session.insertText(second(0), 'X'), ['Head ', 'XNext']],
    ['a letter typed in a last line that holds nothing else', ['Head {', '}'], session => session.insertText(second(0), 'X'), ['Head ', 'X']],
    ['both lines edited', ['Head {', '}Next'], session => { session.insertText(lineAt(0), 'X'); session.insertText(second(4), 'X'); }, ['XHead ', 'NextX']],
    ['its lines joined', ['Head {', '}Next'], session => session.mergeParagraphs('body', '1A2B3C01'), ['Head Next']],
    ['its last line deleted', ['Head {', '}Next'], session => session.deleteRange({ story: 'body', start: { paraId: '1A2B3C04', offset: 0 }, end: { paraId: '1A2B3C21', offset: 0 } }), ['Head ']],
  ];
  for (const [name, source, edit, expected] of PARTED) {
    it(`a field that begins in one change and ends in another stays whole or goes: ${name}`, async () => {
      const inner = (line: string) => line.split(/([{}])/).filter(Boolean).map(text => PARTS[text as keyof typeof PARTS] ?? t(text)).join('');
      const bytes = docx(`${source.map((line, at) => `<w:p w14:paraId="${['1A2B3C01', '1A2B3C04'][at]}">${inner(line)}</w:p>`).join('')}${MORE}`);
      await expectSaved(bytes, edit, [...expected.map(line => shape(`<w:p >${inner(line)}</w:p>`)), 'More', 'More', 'More']);
    });
  }

  const FIELDS: Record<string, (deleted: boolean) => string> = {
    'a page number': deleted => `${BEGIN}${run(deleted ? '<w:delInstrText xml:space="preserve"> PAGE </w:delInstrText>' : '<w:instrText xml:space="preserve"> PAGE </w:instrText>')}${SEPARATE}${(deleted ? dt : t)('12')}${END}`,
    'an equation': () => MATH,
    'a simple field': deleted => `<w:fldSimple w:instr=" DATE ">${(deleted ? dt : t)('May')}</w:fldSimple>`,
  };
  const inParts = (names: Record<string, string>, body: string) => new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ...Object.entries(unzipContainer(docxOf(documentXml(body)))).filter(([name]) => !(name in names) && name !== '[Content_Types].xml' && name !== 'word/_rels/document.xml.rels'),
    ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="${OFFICE_DOC}.wordprocessingml.document.main+xml"/>${Object.keys(names).map(name => `<Override PartName="/${name}" ContentType="${OFFICE_DOC}.wordprocessingml.${name.includes('header') ? 'header' : 'footnotes'}+xml"/>`).join('')}</Types>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${Object.keys(names).map(name => `<Relationship Id="rId5" Type="${R}/${name.includes('header') ? 'header' : 'footnotes'}" Target="${name.slice(5)}"/>`).join('')}</Relationships>`)],
    ...Object.entries(names).map(([name, xml]) => [name, toBytes(xml)] as [string, Uint8Array]),
  ])));
  const PLACES: Record<string, { name: string; file: (lines: string) => Uint8Array }> = {
    'the text': { name: 'word/document.xml', file: lines => docx(lines) },
    'a cell': { name: 'word/document.xml', file: lines => docx(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${lines}</w:tc></w:tr></w:tbl>${MORE}`) },
    'a header': { name: 'word/header1.xml', file: lines => inParts({ 'word/header1.xml': `<w:hdr ${NAMESPACES}>${lines}</w:hdr>` }, `<w:p w14:paraId="1A2B3C90"><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rId5"/></w:sectPr></w:pPr>${t('Body')}</w:p>${MORE}`) },
    'a footnote': { name: 'word/footnotes.xml', file: lines => inParts({ 'word/footnotes.xml': `<w:footnotes ${NAMESPACES}><w:footnote w:id="2">${lines}</w:footnote></w:footnotes>` }, `<w:p w14:paraId="1A2B3C90">${t('Body')}${run('<w:footnoteReference w:id="2"/>')}</w:p>`) },
  };
  const LINE = 'w14:paraId="1A2B3C08"';
  /** Word gives the mark and what stands in the line a number each. */
  const markOf = (change: Change) => open(change).replace(`w:id="${change.id}"`, `w:id="9${change.id}"`).replace('>', '/>');
  const suggestedLine = (change: Change, inner: string) =>
    `<w:p ${LINE}><w:pPr><w:jc w:val="center"/><w:rPr>${markOf(change)}</w:rPr></w:pPr>${tracked(change, inner)}</w:p>`;
  const decideAll = (session: YrsSession, how: 'acceptChange' | 'rejectChange') => {
    for (let next = session.listRevisions()[0]; next; next = session.listRevisions()[0]) session[how]({ revisionId: next.revisionId });
  };
  /** Somebody who joins `session` later, with the file it was opened from. */
  const joined = async (bytes: Uint8Array, session: YrsSession) => {
    const late = await createYrsSession({ clientId: (clientId += 1) });
    sessions.push(late);
    late.openDocx(bytes, false);
    late.loadState(session.encodeState());
    return late;
  };
  for (const [place, { name, file }] of Object.entries(PLACES)) {
    for (const [held, field] of Object.entries(FIELDS)) {
      for (const change of [INS, DEL]) {
        for (const how of ['acceptChange', 'rejectChange'] as const) {
          for (const only of place === 'the text' ? [false] : [false, true]) {
            const goes = (change === INS) === (how === 'rejectChange');
            it(`${how === 'acceptChange' ? 'accepting' : 'rejecting'} the ${change.kind} of ${only ? 'the only' : 'the last'} line of ${place} ${goes ? 'takes' : 'leaves'} ${held} in it`, async () => {
              const last = suggestedLine(change, field(change === DEL));
              const bytes = file(`${only ? '' : `<w:p w14:paraId="1A2B3C07">${t('One')}</w:p>`}${last}`);
              const session = await opened(bytes);
              expect(part(await save(session), name)).toContain(last);
              decideAll(session, how);
              expect(session.listRevisions()).toHaveLength(0);
              for (const from of [session, await joined(bytes, session)]) {
                const xml = part(await save(from), name);
                expect(count(xml, /<w:jc w:val="center"\/>/g)).toBe(1);
                expect(xml.includes(field(change === DEL))).toBe(!goes);
                if (goes) expect(count(xml, /<w:(?:ins|del|delText|delInstrText)\b/g)).toBe(0);
              }
            });
          }
        }
      }
    }
  }

  for (const change of [INS, DEL]) {
    for (const how of ['acceptChange', 'rejectChange'] as const) {
      it(`${how === 'acceptChange' ? 'accepting' : 'rejecting'} only the mark of a last line leaves the ${change.kind} of its words and their field open`, async () => {
        const held = tracked(change, `${(change === DEL ? dt : t)('see ')}${FIELDS['a page number']!(change === DEL)}`);
        const mark = { ...change, id: '49', author: 'Lin' };
        const line = suggestedLine(change, '').replace(markOf(change), open(mark as unknown as Change).replace('>', '/>')).replace(tracked(change, ''), held);
        const session = await opened(docx(`${MORE}${line}`));
        const own = session.listRevisions().find(({ author }) => author === 'Lin')!;
        session[how]({ revisionId: own.revisionId });
        expect(session.listRevisions()).toHaveLength(1);
        expect(await documentOf(session)).toContain(held);
      });
    }
  }

  const at = (offset: number) => ({ story: 'body', paraId: '1A2B3C08', offset });
  const acceptedEnter = (session: YrsSession, offset: number) => {
    const known = new Set(session.listRevisions().map(({ revisionId }) => revisionId));
    session.splitParagraph(at(offset), SUGGESTER);
    session.acceptChange({ revisionId: session.listRevisions().find(({ revisionId }) => !known.has(revisionId))!.revisionId });
  };
  /** `|` a page break behind the line. */
  const EVERY = ['Four', 'Four|', '', '|'];
  const UNDECIDED: Array<[string, (session: YrsSession, width: number) => void, string[]]> = [
    ['a letter typed', session => session.insertText(at(0), 'X'), EVERY],
    ['Enter at its start', session => session.splitParagraph(at(0)), ['Four', 'Four|', '']],
    ['Enter in its words', (session, width) => session.splitParagraph(at(width / 2)), ['Four', 'Four|']],
    ['Enter at its end', (session, width) => session.splitParagraph(at(width)), ['Four', '']],
    ['a suggested Enter in its words', (session, width) => session.splitParagraph(at(width / 2), SUGGESTER), ['Four', 'Four|']],
    ['a suggested Enter in its words, accepted', (session, width) => acceptedEnter(session, width / 2), ['Four', 'Four|']],
    ['a suggested Enter at its end', (session, width) => session.splitParagraph(at(width), SUGGESTER), EVERY],
    ['a suggested Enter at its end, accepted', (session, width) => acceptedEnter(session, width), EVERY],
    ['another date on its change', session => session.setParagraphAttr('1A2B3C08', 'pPrIns', { revisionId: 941, author: 'Grace', date: '2025-03-04T05:07:07Z' }), EVERY],
    ['joined to the line ahead of it', session => session.mergeParagraphs('body', '1A2B3C23'), ['Four|']],
  ];
  for (const [name, edit, last] of UNDECIDED) {
    for (const line of last) {
      it(`a last line nobody decided keeps what stands in it: ${name}, "${line}"`, async () => {
        const [words, behind] = line.split('|') as [string, string | undefined];
        const field = FIELDS['a page number']!(false);
        const drawn = suggestedLine(INS, field).replace('</w:pPr>', `</w:pPr>${words && t(words)}`);
        const session = await opened(docx(`${MORE}${behind === undefined ? drawn : drawn.replace(/<\/w:p>$/, `${run('<w:br w:type="page"/>')}</w:p>`)}`));
        edit(session, words.length);
        expect(await documentOf(session)).toContain(tracked(INS, field));
      });
    }
  }

  const LAST = suggestedLine(INS, FIELDS['a page number']!(false));
  const GRACES = tracked(INS, FIELDS['a page number']!(false));

  it('undo brings a rejected last line back as it was, and redo takes it again', async () => {
    const session = await opened(docx(`${MORE}${LAST}`));
    session.beginUndoCapture();
    session.addUndoBoundary();
    decideAll(session, 'rejectChange');
    session.addUndoBoundary();
    const gone = await documentOf(session);
    expect(gone).not.toContain('PAGE');
    session.undo();
    expect(session.listRevisions()).toHaveLength(1);
    expect(await documentOf(session)).toContain(LAST);
    session.redo();
    expect(await documentOf(session)).toBe(gone);
  });

  const LATER: Record<string, (session: YrsSession) => void> = {
    Enter: session => session.splitParagraph(at(0)),
    'Enter twice': session => {
      for (let time = 0; time < 2; time += 1) session.splitParagraph({ ...at(0), paraId: session.paragraphs('body').at(-1)!.paraId });
    },
    'a suggested Enter': session => session.splitParagraph(at(0), SUGGESTER),
    'a suggested Enter, accepted': session => acceptedEnter(session, 0),
    'a word and Enter': session => {
      session.insertText(at(0), 'Word');
      session.splitParagraph(at(4));
    },
  };
  for (const change of [INS, DEL]) {
    for (const how of ['acceptChange', 'rejectChange'] as const) {
      for (const [name, act] of Object.entries(LATER)) {
        const goes = (change === INS) === (how === 'rejectChange');
        it(`${name} in a last line whose ${change.kind} was ${how.replace('Change', 'ed')} ${goes ? 'does not bring back' : 'leaves'} what stood in it`, async () => {
          const bytes = docx(`${MORE}${suggestedLine(change, FIELDS['a page number']!(change === DEL))}`);
          const session = await opened(bytes);
          decideAll(session, how);
          act(session);
          for (const from of [session, await joined(bytes, session)]) expect((await documentOf(from)).includes(' PAGE ')).toBe(!goes);
        });
      }
    }
  }

  // Where a story holds one line or two, an Enter adds as many lines as it was opened with.
  for (const [place, { name, file }] of Object.entries(PLACES)) {
    for (const only of [true, false]) {
      for (const change of [INS, DEL]) {
        for (const how of ['acceptChange', 'rejectChange'] as const) {
          for (const word of ['', 'Word']) {
            const goes = (change === INS) === (how === 'rejectChange');
            // The only line of a document is not told from one the editor added.
            if (goes && only && place === 'the text') continue;
            it(`${word && 'a word and '}Enter in the ${only ? 'only' : 'last of two'} line${only ? '' : 's'} of ${place} ${goes ? 'does not bring back' : 'leaves'} the page number of its ${change.kind}, ${how.replace('Change', 'ed')}`, async () => {
              const last = suggestedLine(change, FIELDS['a page number']!(change === DEL));
              const bytes = file(`${only ? '' : `<w:p w14:paraId="1A2B3C07">${t('One')}</w:p>`}${last}`);
              const session = await opened(bytes);
              const story = session.storyIds().find(story => session.paragraphs(story).some(({ paraId }) => paraId === '1A2B3C08'))!;
              decideAll(session, how);
              if (word) session.insertText({ ...at(0), story }, word);
              session.splitParagraph({ ...at(word.length), story });
              for (const from of [session, await joined(bytes, session)]) expect(part(await save(from), name).includes(' PAGE ')).toBe(!goes);
            });
          }
        }
      }
    }
  }

  for (const kind of ['pPrIns', 'pPrDel'] as const) {
    for (const how of ['acceptChange', 'rejectChange'] as const) {
      it(`Enter in a last line inserted by one and deleted by another keeps what stands in it: ${how} of its ${kind} alone`, async () => {
        const struck = LAST.replace('</w:rPr></w:pPr>', '<w:del w:id="77" w:author="Ada" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>');
        const session = await opened(docx(`${MORE}${struck}`));
        session[how]({ revisionId: session.listRevisions().find(change => String(change.kind) === kind)!.revisionId });
        session.splitParagraph(at(0));
        expect(await documentOf(session)).toContain(' PAGE ');
      });
    }
  }

  it('undo behind an Enter brings a rejected last line back as it was', async () => {
    const session = await opened(docx(`${MORE}${LAST}`));
    session.beginUndoCapture();
    session.addUndoBoundary();
    decideAll(session, 'rejectChange');
    session.addUndoBoundary();
    session.splitParagraph(at(0));
    session.undo();
    expect(await documentOf(session)).not.toContain('PAGE');
    session.undo();
    expect(await documentOf(session)).toContain(LAST);
  });

  describe('a decision on a last line that is taken back after an Enter in it', () => {
    type People = { first: YrsSession; second: YrsSession; third: YrsSession; sync(): void };
    /** `again` decides as the first one did, `otherwise` the other way; `kept` asks for what was decided to stay. */
    type Later = { again(session: YrsSession): void; otherwise(session: YrsSession): void; kept(): Promise<void> };
    const LAST_ID = '1A2B3C08';
    const end = (session: YrsSession) => ({ ...at(0), paraId: session.paragraphs('body').at(-1)!.paraId });
    const step = (session: YrsSession, act: () => void) => {
      session.addUndoBoundary();
      act();
      session.addUndoBoundary();
    };
    /** Each act by itself; `open` and `decided` ask all three people what they save. */
    const STORIES: Record<string, (people: People, open: () => Promise<void>, decided: () => Promise<void>, later: Later) => Promise<void>> = {
      'the other one pressed Enter': async ({ first, second, sync }, open, decided) => {
        step(second, () => second.splitParagraph(at(0)));
        sync();
        await decided();
        first.undo();
        sync();
        await open();
        first.redo();
        sync();
        await decided();
      },
      'the other one pressed Enter twice': async ({ first, second, sync }, open, decided) => {
        for (let time = 0; time < 2; time += 1) step(second, () => second.splitParagraph(end(second)));
        sync();
        await decided();
        first.undo();
        sync();
        await open();
      },
      'the other one pressed Enter in the line above and in it': async ({ first, second, sync }, open, decided) => {
        step(second, () => second.splitParagraph({ ...at(2), paraId: '1A2B3C23' }));
        step(second, () => second.splitParagraph(end(second)));
        sync();
        await decided();
        first.undo();
        sync();
        await open();
      },
      'the other one typed a word and pressed Enter': async ({ first, second, sync }, open) => {
        step(second, () => second.insertText(at(0), 'Word'));
        step(second, () => second.splitParagraph(at(4)));
        sync();
        first.undo();
        sync();
        await open();
      },
      'the other one pressed Enter and takes it back later': async ({ first, second, sync }, open, decided) => {
        step(second, () => second.splitParagraph(at(0)));
        sync();
        first.undo();
        sync();
        await open();
        second.undo();
        sync();
        await open();
        first.redo();
        sync();
        await decided();
      },
      'the other one pressed Enter and took it back before': async ({ first, second, sync }, open, decided) => {
        step(second, () => second.splitParagraph(at(0)));
        sync();
        second.undo();
        sync();
        await decided();
        first.undo();
        sync();
        await open();
      },
      'the other one pressed Enter and joined the two lines': async ({ first, second, sync }, open, decided) => {
        step(second, () => second.splitParagraph(at(0)));
        step(second, () => second.mergeParagraphs('body', LAST_ID));
        sync();
        await decided();
        first.undo();
        sync();
        await open();
      },
      'the other one suggested an Enter': async ({ first, second, sync }, open, decided) => {
        step(second, () => second.splitParagraph(at(0), SUGGESTER));
        sync();
        await decided();
        first.undo();
        sync();
        await open();
      },
      'two others pressed Enter': async ({ first, second, third, sync }, open, decided) => {
        step(second, () => second.splitParagraph(at(0)));
        sync();
        step(third, () => third.splitParagraph(end(third)));
        sync();
        await decided();
        first.undo();
        sync();
        await open();
      },
      'the other one pressed Enter at the same moment': async ({ first, second, sync }, open) => {
        first.undo();
        step(second, () => second.splitParagraph(at(0)));
        sync();
        await open();
      },
      'the same one pressed Enter': async ({ first, sync }, open, decided) => {
        step(first, () => first.splitParagraph(at(0)));
        sync();
        await decided();
        first.undo();
        sync();
        await decided();
        first.undo();
        sync();
        await open();
        first.redo();
        first.redo();
        sync();
        await decided();
      },
      'the other one pressed Enter, and after it is taken back it is decided the other way': async ({ first, second, sync }, open, _decided, { otherwise, kept }) => {
        step(second, () => second.splitParagraph(at(0)));
        sync();
        first.undo();
        sync();
        await open();
        step(second, () => otherwise(second));
        sync();
        await kept();
      },
      'the other one pressed Enter, and after it is taken back it is decided the same way again': async ({ first, second, sync }, open, decided, { again }) => {
        step(second, () => second.splitParagraph(at(0)));
        sync();
        first.undo();
        sync();
        await open();
        step(second, () => again(second));
        sync();
        await decided();
      },
      'the other one pressed Enter, and after it is taken back somebody presses Enter at the end': async ({ first, second, third, sync }, open, _decided, { otherwise, kept }) => {
        step(second, () => second.splitParagraph(at(0)));
        sync();
        first.undo();
        sync();
        step(third, () => third.splitParagraph(end(third)));
        sync();
        await open();
        step(first, () => otherwise(first));
        sync();
        await kept();
      },
      'the other one presses Enter while it is taken back and Enter is pressed here': async ({ first, second, sync }, open) => {
        step(second, () => second.splitParagraph(at(0)));
        first.undo();
        step(first, () => first.splitParagraph(end(first)));
        sync();
        sync();
        await open();
      },
    };
    for (const [change, how] of [[INS, 'rejectChange'], [DEL, 'acceptChange']] as const) {
      for (const [name, story] of Object.entries(STORIES)) {
        it(`${change.kind} ${how.replace('Change', 'ed')}: ${name}`, async () => {
          const bytes = docx(`${MORE}${suggestedLine(change, FIELDS['a page number']!(change === DEL))}`);
          const first = await opened(bytes);
          const [second, third] = [await joined(bytes, first), await joined(bytes, first)];
          const all = [first, second, third];
          for (const person of all) person.beginUndoCapture();
          const sync = () => {
            for (const from of all) for (const to of all) if (from !== to) to.applyUpdate(from.encodeStateAsUpdate(to.encodeStateVector()));
          };
          const saved = async (holds: boolean, listed = holds) => {
            for (const person of all) expect((await documentOf(person)).includes(' PAGE ')).toBe(holds);
            expect(first.listRevisions().some(({ author }) => author === 'Grace')).toBe(listed);
          };
          const opposite = how === 'rejectChange' ? 'acceptChange' : 'rejectChange';
          const later = { again: (session: YrsSession) => decideAll(session, how), otherwise: (session: YrsSession) => decideAll(session, opposite), kept: () => saved(true, false) };
          step(first, () => decideAll(first, how));
          sync();
          await saved(false);
          await story({ first, second, third, sync }, () => saved(true), () => saved(false), later);
        });
      }
    }

    for (const [change, how] of [[INS, 'rejectChange'], [DEL, 'acceptChange']] as const) {
      it(`${change.kind} ${how.replace('Change', 'ed')}: another line of the file has the same paragraph ID`, async () => {
        const bytes = docx(`<w:p ${LINE}>${t('Same')}</w:p>${MORE}${suggestedLine(change, FIELDS['a page number']!(change === DEL))}`);
        const first = await opened(bytes);
        const second = await joined(bytes, first);
        const sync = () => {
          for (const [from, to] of [[first, second], [second, first]] as const) to.applyUpdate(from.encodeStateAsUpdate(to.encodeStateVector()));
        };
        const saved = async (holds: boolean) => {
          for (const person of [first, second]) expect((await documentOf(person)).includes(' PAGE ')).toBe(holds);
        };
        first.beginUndoCapture();
        await saved(true);
        step(first, () => decideAll(first, how));
        sync();
        await saved(false);
        first.undo();
        sync();
        await saved(true);
      });
    }

    it('a change written back with its number as a text is the same change', async () => {
      const bytes = docx(`${MORE}${LAST}`);
      const first = await opened(bytes);
      const second = await joined(bytes, first);
      const mark = second.listRevisions().find(({ kind }) => String(kind) === 'pPrIns')!;
      const [known, other] = [first.encodeStateVector(), second.encodeStateVector()];
      decideAll(first, 'rejectChange');
      const value = { id: mark.revisionId, author: mark.author, date: mark.date };
      second.applyRawOps('body', [{ op: 'setEmbedAttr', index: second.locateParagraph('body', LAST_ID).end, key: 'pPrIns', value }]);
      const [mine, theirs] = [first.encodeStateAsUpdate(other), second.encodeStateAsUpdate(known)];
      first.applyUpdate(theirs);
      second.applyUpdate(mine);
      for (const person of [first, second]) {
        expect(person.listRevisions()).toHaveLength(1);
        expect(await documentOf(person)).toContain(' PAGE ');
      }
    });
  });

  it('a last line split by one while another rejects it stays open in both', async () => {
    const bytes = docx(`${MORE}${LAST}`);
    const first = await opened(bytes);
    const second = await joined(bytes, first);
    decideAll(first, 'rejectChange');
    second.splitParagraph(at(0));
    const [mine, theirs] = [first.encodeStateAsUpdate(second.encodeStateVector()), second.encodeStateAsUpdate(first.encodeStateVector())];
    first.applyUpdate(theirs);
    second.applyUpdate(mine);
    for (const person of [first, second]) {
      expect(person.listRevisions()).toHaveLength(1);
      expect(await documentOf(person)).toContain(GRACES);
    }
  });

  it('a rejected last line keeps its name, its caret and what is typed in it', async () => {
    const session = await opened(docx(`${MORE}${LAST}`));
    const names = session.paragraphs('body').map(({ paraId }) => paraId);
    session.setSelection(at(0));
    decideAll(session, 'rejectChange');
    expect(session.paragraphs('body').map(({ paraId }) => paraId)).toEqual(names);
    expect(session.selection()?.head).toMatchObject({ paraId: '1A2B3C08', offset: 0 });
    session.insertText(at(0), 'X');
    expect(lines(await documentOf(session))).toEqual(['More', 'More', 'More', 'X']);
  });

  it('two who reject a last line at once and one who types in it end with one line', async () => {
    const bytes = docx(`${MORE}${LAST}`);
    const first = await opened(bytes);
    const people = [first, await joined(bytes, first), await joined(bytes, first)];
    decideAll(people[0]!, 'rejectChange');
    decideAll(people[1]!, 'rejectChange');
    people[2]!.insertText(at(0), 'X');
    const updates = people.map(from => people.map(to => from.encodeStateAsUpdate(to.encodeStateVector())));
    updates.forEach((from, own) => from.forEach((update, to) => { if (own !== to) people[to]!.applyUpdate(update); }));
    for (const person of people) expect(lines(await documentOf(person))).toEqual(['More', 'More', 'More', 'X']);
  });

  it('what somebody else suggested stays open in a rejected last line', async () => {
    const adas = GRACES.replace('w:id="41"', 'w:id="46"').replace('Grace', 'Ada');
    for (const inner of [adas, `${GRACES}${adas}`, link(`${GRACES}${adas}`)]) {
      const session = await opened(docx(`${MORE}${LAST.replace(GRACES, inner)}`));
      decideAll(session, 'rejectChange');
      const xml = await documentOf(session);
      expect(xml).toContain('w:author="Ada"');
      expect(count(xml, / PAGE /g)).toBe(inner.startsWith('<w:hyperlink') ? 2 : 1);
    }
  });

  it('only the change the file has on the mark of a last line takes along what it does not show', async () => {
    const undated = (xml: string) => xml.replaceAll(` w:date="${INS.date}"`, '');
    const elsewhere = `<w:p w14:paraId="1A2B3C31">${tracked(INS, t('seen'))}</w:p>`;
    const struck = LAST.replace('</w:rPr></w:pPr>', '<w:del w:id="77" w:author="Ada" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>');
    const cases: Array<[string, string, ((session: YrsSession) => void)?]> = [
      ['two changes without a time', `${MORE}${undated(LAST)}`],
      ['two changes with an empty time', `${MORE}${LAST.replaceAll(INS.date, '')}`],
      ['the number of the field shown in another line', `${MORE}${elsewhere}${LAST}`],
      ['the same, written another way', `${MORE}${elsewhere.replace('w:id="41"', "\n  w:id = '41'")}${LAST}`],
      ['a range somebody else put around its result', `${MORE}${LAST.replace(t('12'), `<w:customXmlInsRangeStart w:id="78" w:author="Ada" w:date="2026-01-01T00:00:00Z"/>${t('12')}<w:customXmlInsRangeEnd w:id="78"/>`)}`],
      ['a format somebody else suggested in the field', `${MORE}${LAST.replace(t('12'), run('<w:rPr><w:b/><w:rPrChange w:id="78" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:t xml:space="preserve">12</w:t>'))}`],
      ['a mark that is struck too', `${MORE}${struck}`],
      ['a bookmark beside it in a link', `${MORE}${LAST.replace(GRACES, link(`<w:bookmarkStart w:id="8" w:name="b"/><w:bookmarkEnd w:id="8"/>${GRACES}`))}`],
      ['the change of a program in place of it', `${MORE}${LAST}`, session => session.setParagraphAttr('1A2B3C08', 'pPrIns', { revisionId: 49, author: 'Ada', date: '2026-01-01T00:00:00Z' })],
      ['the change of a program over it', `${MORE}${LAST}`, session => session.setParagraphAttr('1A2B3C08', 'pPrIns', { revisionId: 941, author: 'Grace', date: INS.date, info: { id: 49, author: 'Ada', date: '2026-01-01T00:00:00Z' } })],
    ];
    for (const [name, lines, before] of cases) {
      const session = await opened(docx(lines));
      before?.(session);
      const marks = session.listRevisions().filter(({ kind }) => String(kind).startsWith('pPr'));
      expect(marks.length, name).toBeGreaterThan(0);
      for (const { revisionId, kind } of marks) session[String(kind) === 'pPrDel' ? 'acceptChange' : 'rejectChange']({ revisionId });
      const xml = await documentOf(session);
      expect(xml.includes(' PAGE '), name).toBe(true);
      if (name.includes('bookmark')) expect(xml).toContain('w:name="b"');
    }
  });

  it('a rejected last line keeps a field whose number is that of a change in any other part', async () => {
    const { name, file } = PLACES['a header']!;
    const first = `<w:p w14:paraId="1A2B3C07">${t('One')}</w:p>`;
    const root = (tag: string, inner: string) => `<w:${tag} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${inner}</w:${tag}>`;
    const block = (inner: string) => root('glossaryDocument', `<w:docParts><w:docPart><w:docPartBody><w:p>${inner}</w:p></w:docPartBody></w:docPart></w:docParts>`);
    const svg = '<svg xmlns="http://www.w3.org/2000/svg"/>';
    const others: Array<[string, (xml: string) => string | Uint8Array, boolean, string?]> = [
      ['word/document.xml', xml => xml.replace(t('Body'), `${t('Body')}${tracked(INS, t('seen'))}`), true],
      ['word/document.xml', xml => xml.replace(t('Body'), `${t('Body')}${t('seen')}`), false],
      ['word/glossary/document.xml', () => block(tracked(INS, t('seen'))), true],
      ['word/glossary/document.xml', () => block(t('seen')), false],
      ['word/glossary/document.xml', () => block(tracked(INS, t('seen'))).slice(0, -3), true],
      ['word/glossary/document.xml', () => block(tracked(INS, t('seen'))).replaceAll('w:', 'x:').replace('xmlns:w', 'xmlns:x'), true],
      ['word/glossary/document.xml', () => block(tracked(INS, t('seen')).replace('<w:ins ', '<w:ins xmlns:id="urn:x" ')), true],
      ['word/glossary/document.dat', () => block(tracked(INS, t('seen'))), true, 'application/xml; charset=UTF-8'],
      ['word/glossary/document.dat', () => block(t('seen')), false, 'application/xml; charset=UTF-8'],
      ['word/glossary/document.dat', () => block(t('seen')), true],
      ['word/media/image1.svg', () => new Uint8Array(new Uint16Array([0xfeff, ...[...svg].map(letter => letter.charCodeAt(0))]).buffer), false, 'image/svg+xml'],
      ['word/comments.xml', () => root('comments', `<w:comment w:id="41" w:author="Ada"><w:p>${t('seen')}</w:p></w:comment>`), false],
    ];
    for (const [other, write, stays, type] of others) {
      const parts = unzipContainer(file(`${first}${LAST}`));
      const before = parts[other] ? new TextDecoder().decode(parts[other]) : '';
      const xml = write(before);
      expect(xml).not.toBe(before);
      const TYPES = '[Content_Types].xml';
      const types = new TextDecoder().decode(parts[TYPES]);
      const typed = type ? types.replace('</Types>', `<Override PartName="/${other}" ContentType="${type}"/></Types>`) : types;
      expect(typed !== types).toBe(Boolean(type));
      const written = { ...parts, [TYPES]: toBytes(typed), [other]: typeof xml === 'string' ? toBytes(xml) : xml };
      const session = await opened(new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(written)))));
      const mark = session.listRevisions().find(({ kind }) => String(kind) === 'pPrIns')!;
      session.rejectChange({ revisionId: mark.revisionId });
      expect(part(await save(session), name).includes(' PAGE '), `${other}: ${xml}`).toBe(stays);
    }
  });

  it('an accepted last line whose double id was repaired keeps what stands in it', async () => {
    const session = await opened(docx(`<w:p w14:paraId="1A2B3C08">${t('One')}</w:p>${MORE}${LAST}`));
    session.persistParagraphIds();
    decideAll(session, 'acceptChange');
    const xml = await documentOf(session);
    const last = xml.slice(xml.lastIndexOf('<w:p '));
    expect(last).not.toContain('1A2B3C08');
    expect(last).toContain('PAGE');
  });

  it('a file without paragraph ids keeps what stands in a decided last line', async () => {
    const session = await opened(docx(`${MORE}${LAST}`.replaceAll(/ w14:paraId="[^"]*"/g, '')));
    decideAll(session, 'rejectChange');
    expect(await documentOf(session)).toContain('PAGE');
  });

  for (const alone of readFieldsInChanges ? [false, true] : [false]) {
    it(`an inserted table of contents stays one when a table elsewhere is changed, ${alone ? 'one person alone' : 'shared'}`, async () => {
      const [begin, separate, end] = ['begin', 'separate', 'end'].map(kind => run(`<w:fldChar w:fldCharType="${kind}"/>`));
      const lines = [
        `${begin}${run('<w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText>')}${separate}${link(`${t('One ')}${code(t('1'))}`)}`,
        link(`${t('Two ')}${code(t('2'))}`), end!,
      ].map((line, index) => `<w:p w14:paraId="1A2B3C1${index}">${tracked(INS, line)}</w:p>`);
      readFieldsInChanges?.(alone);
      try {
        const session = await opened(docx(`${lines.join('')}${TABLE}<w:p w14:paraId="1A2B3C03">${t('Next')}</w:p>`));
        center(session);
        const xml = await documentOf(session);
        for (const line of lines) expect(xml).toContain(line);
        session.insertText({ story: 'body', paraId: '1A2B3C12', offset: 0 }, 'X');
        const edited = await documentOf(session);
        expect(count(edited, /w:fldCharType="begin"/g)).toBe(count(edited, /w:fldCharType="end"/g));
      } finally {
        readFieldsInChanges?.(false);
      }
    });
  }

  it('brings no mark back that a save writes beside another line, and no half of one', async () => {
    const simple = `<w:fldSimple w:instr=" PAGE ">${t('12')}</w:fldSimple>`;
    const next = (inner: string) => `<w:p w14:paraId="1A2B3C04">${inner}</w:p>`;
    const [begin, end] = ['begin', 'end'].map(kind => run(`<w:fldChar w:fldCharType="${kind}"/>`)) as [string, string];
    const half = '<w:bookmarkStart w:id="8" w:name="half"/>';
    for (const [name, first, second, opening, closing] of [
      ['a page break', tracked(INS, `${simple}${run('<w:br w:type="page"/>')}`), t('After'), /<w:br w:type="page"\/>/g, /<w:tbl>/g],
      ['a field that ends outside the change', tracked(INS, `${begin}${run('<w:instrText> TOC </w:instrText>')}`), `${t('Two')}${end}`, /w:fldCharType="begin"/g, /w:fldCharType="end"/g],
      ['a field that begins outside the change', `${begin}${run('<w:instrText> TOC </w:instrText>')}`, tracked(INS, `${t('Two')}${end}`), /w:fldCharType="begin"/g, /w:fldCharType="end"/g],
      ['a bookmark that ends in the next line', tracked(INS, `${simple}${half}`), tracked(INS, `${t('Two')}<w:bookmarkEnd w:id="8"/>`), /<w:bookmarkStart\b/g, /<w:bookmarkEnd\b/g],
    ] as const) {
      const session = await opened(docx(`${paragraph(first)}${next(second)}${TABLE}<w:p w14:paraId="1A2B3C03">${t('Next')}</w:p>`));
      center(session);
      const xml = await documentOf(session);
      expect(count(xml, opening), name).toBe(count(xml, closing));
    }
  });

  it('keeps a change with a bookmark inside a link when its line and a table are edited', async () => {
    const marks = (id: number, name: string, inner: string) => `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${inner}<w:bookmarkEnd w:id="${id}"/>`;
    const inside = link(tracked(INS, marks(1, 'in', t('new'))));
    const session = await opened(withTable(`${inside}${marks(0, 'out', t('Behind'))}`));
    session.insertText({ story: 'body', paraId: '1A2B3C01', offset: 0 }, 'X');
    center(session);
    const xml = await documentOf(session);
    expect(xml).toContain(inside);
    expect(xml).toContain('XHead');
    expect(xml).toContain('Behind');
    expect(xml).toMatch(/<w:jc w:val="center"\/>/);
    expect(count(xml, /<w:bookmarkStart\b[^>]*w:name="(?:in|out)"/g)).toBe(2);
    expect(count(xml, /<w:bookmarkEnd\b/g)).toBe(2);
  });

  const COLUMN = { story: 'body', tableIndex: 0, row: 0, column: 0 };
  it('stays in the lines around a table that gets a new column, and beneath it', async () => {
    for (const [name, inner] of Object.entries(HELD)) {
      const held = (id: string) => `<w:p w14:paraId="${id}">${t('Head ')}${inner}${t(' tail')}</w:p>`;
      for (const typed of ['', 'X']) {
        const session = await opened(docx(`${held('1A2B3C01')}${TABLE}${held('1A2B3C04')}${MORE}`));
        session.insertColumn(COLUMN, 'right');
        if (typed) session.insertText(second(0), typed);
        const saved = lines(await documentOf(session)).filter(line => line.includes('tail'));
        const whole = shape(held('1A2B3C01'));
        expect(saved, `${name} ${typed}`).toEqual([whole, `${typed}${whole}`]);
      }
    }
  });

  it('stays in a line that reads as before, saved from the records of its edits', async () => {
    for (const [name, inner] of Object.entries(HELD)) {
      const session = await opened(docx(`${paragraph(inner)}<w:p w14:paraId="1A2B3C03">${t('Next')}</w:p>${MORE}`));
      remove(session, 0, 1);
      session.insertText(lineAt(0), 'H');
      const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false, useLocalProvenance: true });
      expect(lines(part(new Uint8Array(bytes), 'word/document.xml'))[0], name).toBe(shape(paragraph(inner)));
    }
  });

  it('leaves out a field of two lines that accepting the deletion of a line end joins', async () => {
    const mark = `<w:pPr><w:rPr>${open(DEL).replace(/>$/, '/>')}</w:rPr></w:pPr>`;
    const first = `<w:p w14:paraId="1A2B3C01">${mark}${t('Head ')}${PARTS['{']}</w:p>`, last = `<w:p w14:paraId="1A2B3C04">${PARTS['}']}${t('Next')}</w:p>`;
    const session = await opened(docx(`${first}${last}${MORE}`));
    for (const { revisionId } of session.listRevisions()) session.acceptChange({ revisionId });
    expect(lines(await documentOf(session))[0]).toBe('Head Next');
  });

  it('puts nothing behind a field that stood inside its code or was its only separator', async () => {
    const mark = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
    const code = '<w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>';
    for (const inner of [tracked(INS, mark('separate')) + t('1'), HELD['a field in an insertion'] + mark('separate') + t('yes')]) {
      const session = await opened(docx(`<w:p w14:paraId="1A2B3C01">${t('Page ')}${mark('begin')}${code}${inner}${mark('end')}</w:p>${MORE}`));
      session.splitParagraph(lineAt(2));
      const xml = await documentOf(session);
      const marks = [...xml.matchAll(/w:fldCharType="(\w+)"/g)].map(([, kind]) => kind);
      expect([marks[0], marks.at(-1), marks.length]).toEqual(['begin', 'end', marks.includes('separate') ? 3 : 2]);
      expect(xml.slice(xml.lastIndexOf('w:fldCharType="end"'), xml.indexOf('More'))).not.toMatch(/<w:ins\b/);
    }
  });

  it('brings no field back without its code, and no half of a bookmark into a line somebody edited', async () => {
    const mark = (kind: string) => tracked(INS, run(`<w:fldChar w:fldCharType="${kind}"/>`));
    const code = run('<w:instrText xml:space="preserve"> DATE </w:instrText>');
    const nested = (inner: string) => tracked(INS, tracked(INS, inner));
    // The code plain in the line, and held back with half a bookmark.
    for (const between of [code, `${nested(`<w:bookmarkStart w:id="8" w:name="half"/>${code}`)}${nested('<w:bookmarkEnd w:id="8"/>')}`]) {
      const field = await opened(docx(`<w:p w14:paraId="1A2B3C01">${t('Head ')}${mark('begin')}${between}${mark('separate')}${t('May')}${mark('end')}</w:p>${MORE}`));
      field.insertText(lineAt(0), 'X');
      const saved = await documentOf(field);
      expect(saved.includes('w:fldChar ')).toBe(saved.includes(' DATE '));
      expect(lines(saved)[0]).toContain('XHead');
    }

    const half = tracked(INS, `<w:bookmarkStart w:id="8" w:name="half"/><w:fldSimple w:instr=" PAGE ">${t('12')}</w:fldSimple>`);
    const marked = `<w:p w14:paraId="1A2B3C01">${t('One')}${half}</w:p><w:p w14:paraId="1A2B3C04">${tracked(INS, `${t('Two')}<w:bookmarkEnd w:id="8"/>`)}</w:p>`;
    for (const [table, edit] of [
      ['', (session: YrsSession) => { session.insertText(lineAt(0), 'X'); session.insertText({ story: 'body', paraId: '1A2B3C04', offset: 0 }, 'Y'); }],
      ['', (session: YrsSession) => { session.insertText(lineAt(0), 'X'); session.deleteRange({ story: 'body', start: { paraId: '1A2B3C04', offset: 0 }, end: { paraId: '1A2B3C21', offset: 0 } }); }],
      [TABLE, (session: YrsSession) => { session.insertColumn(COLUMN, 'right'); }],
      ['', (session: YrsSession) => { session.insertTable({ story: 'body', paraId: '1A2B3C23', offset: 'More'.length }, 1, 1); }],
    ] as const) {
      const session = await opened(docx(`${table}${marked}${MORE}`));
      edit(session);
      const xml = await documentOf(session);
      expect(count(xml, /<w:bookmarkStart\b/g)).toBe(count(xml, /<w:bookmarkEnd\b/g));
    }
  });

  it('saves whole fields only, wherever their parts stood and whatever was deleted between them', async () => {
    const MARKS: Record<string, string> = { '{': 'begin', '|': 'separate', '}': 'end' };
    /** `{i|x}` is a field with its code and result, `[ ]` an insertion and `( )` a deletion around a part of it. */
    const drawn = (line: string) => {
      let gone = false;
      return [...line].map((at) => {
        if (at === '[' || at === '(') { gone = at === '('; return open(gone ? DEL : INS); }
        if (at === ']' || at === ')') { gone = false; return `</w:${at === ')' ? DEL.tag : INS.tag}>`; }
        if (MARKS[at]) return run(`<w:fldChar w:fldCharType="${MARKS[at]}"/>`);
        const name = `${gone ? 'del' : ''}${at === 'i' ? (gone ? 'InstrText' : 'instrText') : (gone ? 'Text' : 't')}`;
        return run(`<w:${name} xml:space="preserve">${at === 'i' ? ' DATE ' : at}</w:${name}>`);
      }).join('');
    };
    const whole = (xml: string) => {
      const fields: boolean[] = [];
      for (const [, kind] of xml.matchAll(/w:fldCharType="(\w+)"/g)) {
        if (kind === 'begin') fields.push(false);
        else if (kind === 'end' ? fields.pop() === undefined : fields.at(-1) !== false) return false;
        else if (kind === 'separate') fields[fields.length - 1] = true;
      }
      return fields.length === 0;
    };
    const across = ['AB[{i|] [}]CD', 'AB({i|) (})CD', 'AB[{i|x] [}]CD', 'AB[{i] [|x}]CD', 'AB[{i|x] }CD'];
    const inside = ['AB{i[{i|x]}[}]CD', 'AB{i[|]x}CD', 'AB{i[{i|x}]|x}CD', 'AB{i|x[{i|x}]x}CD', '[{i|]x[}]CD'];
    const ACTS: Array<(session: YrsSession, ids: string[]) => void> = [
      (session, [first]) => session.splitParagraph({ story: 'body', paraId: first!, offset: 1 }),
      (session, [first]) => session.insertText({ story: 'body', paraId: first!, offset: 1 }, 'X'),
      (session, [first, next]) => session.deleteRange({ story: 'body', start: { paraId: first!, offset: 1 }, end: { paraId: next!, offset: 1 } }),
      (session, [first, next]) => session.deleteRange({ story: 'body', start: { paraId: first!, offset: 1 }, end: { paraId: next!, offset: 0 } }),
    ];
    for (const shape of [...across, ...inside]) for (const named of [true, false]) for (const [act, edit] of ACTS.entries()) {
      const source = documentXml(`${shape.split(' ').map((line, at) => `<w:p w14:paraId="1A2B3C0${at + 1}">${drawn(line)}</w:p>`).join('')}${MORE}`);
      const session = await opened(docxOf(named ? source : source.replace(/ w14:paraId="[^"]*"/g, '')));
      edit(session, session.paragraphs('body').map(({ paraId }) => paraId));
      const saved = await documentOf(session);
      expect(whole(saved), `${shape} ${named ? 'with' : 'without'} IDs, act ${act}`).toBe(true);
      if (across.slice(0, 4).includes(shape)) expect(count(saved, /w:fldChar /g), shape).toBe(0);
    }

    // A field whose separator was deleted and written anew, in the line or in the next, covers for no other one.
    for (const shape of ['AB{i[{i|x]}[}]{i(|)[|]x}', 'AB{i[{i|x]}[}] CD{i(|)[|]x}', 'AB{i(|)[|]x} CD{i[{i|x]}[}]']) for (const [act, edit] of ACTS.slice(0, 2).entries()) {
      const session = await opened(docx(`${shape.split(' ').map((line, at) => `<w:p w14:paraId="1A2B3C0${at + 1}">${drawn(line)}</w:p>`).join('')}${MORE}`));
      const ids = session.paragraphs('body').map(({ paraId }) => paraId);
      edit(session, shape.startsWith('AB{i(') ? ids.slice(1) : ids);
      const saved = await documentOf(session);
      expect(count(saved, /w:fldCharType="end"/g), shape).toBeGreaterThan(1);
      for (const gone of ['ins', 'del']) expect(whole(saved.replace(new RegExp(`<w:${gone} .*?</w:${gone}>`, 'gs'), '')), `${shape}, act ${act}, without ${gone}`).toBe(true);
    }
  }, 30_000);

  describe('a field whose parts stand in changes of their own', () => {
    const PIECES: Record<string, string> = {
      '{': run('<w:fldChar w:fldCharType="begin"/>'), '|': run('<w:fldChar w:fldCharType="separate"/>'), '}': run('<w:fldChar w:fldCharType="end"/>'),
      '=': run('<w:instrText xml:space="preserve"> = </w:instrText>'), '*': '<w:bookmarkStart w:id="8" w:name="half"/>', '/': '<w:bookmarkEnd w:id="8"/>',
      '[': open(INS), ']': '</w:ins>', '(': open(DEL), ')': '</w:del>', '<': open(INS).repeat(2), '>': '</w:ins></w:ins>',
      '%': run('<w:br w:type="page"/>'),
    };
    const drawn = (shape: string) => shape.split(' ').map((line, at) => {
      let gone = false;
      const inner = [...line].map((at) => {
        gone = at === '(' || gone && at !== ')';
        return PIECES[at] ?? (gone ? dt(at) : t(at));
      });
      return `<w:p w14:paraId="1A2B3C0${at + 1}">${inner.join('')}</w:p>`;
    });
    const NAMES: Array<[RegExp, string]> = [
      [/<w:fldChar [^>]*"begin"[^>]*>/g, '{'], [/<w:fldChar [^>]*"separate"[^>]*>/g, '|'], [/<w:fldChar [^>]*"end"[^>]*>/g, '}'],
      [/<w:(?:instr|delInstr)Text[^>]*>[^<]*<[^>]*>/g, '='], [/<w:ins [^>]*>/g, '['], [/<\/w:ins>/g, ']'], [/<w:del [^>]*>/g, '('], [/<\/w:del>/g, ')'],
      [/<[^>]*>/g, ''],
    ];
    const savedAfter = async (bytes: Uint8Array, act: (session: YrsSession, ids: string[]) => void) => {
      const session = await opened(bytes);
      act(session, session.paragraphs('body').map(({ paraId }) => paraId));
      const xml = await documentOf(session);
      return [...xml.matchAll(/<w:p[ >].*?<\/w:p>/gs)].map(([line]) => NAMES.reduce((text, [tag, name]) => text.replace(tag, name), line));
    };
    const typed = (bytes: Uint8Array, line: number, offset: number) =>
      savedAfter(bytes, (session, ids) => session.insertText({ story: 'body', paraId: ids[line]!, offset }, 'X'));
    /** Whether the fields of the `saved` lines are whole and hold all code, and none of it an `X`. */
    const stands = (saved: string[]) => {
      const inCode: boolean[] = [];
      for (const at of saved.join('')) {
        if (at === '{') inCode.push(true);
        else if (at === '|') inCode[inCode.length - 1] = false;
        else if (at === '}' && inCode.pop() === undefined) return false;
        else if (at === '=' && !inCode.length || at === 'X' && inCode.includes(true)) return false;
      }
      return !inCode.length && count(saved.join(''), /X/g) === 1;
    };

    // As Word writes a number, a reference or a date that is inserted with changes tracked.
    for (const field of ['[{=][|][x][}]', '[{=]|[x][}]', '[{=|][x][}]', '[{][=][|][x][}]', '[{=][|][x](y)[}]', '[{=][{=][|x}][|][}]']) {
      it(`stays whole around a letter typed anywhere in its line: ${field}`, async () => {
        const inside = field.replace(/[^xy]/g, '').length;
        for (const [offset, saved] of [[0, `XA${field}B`], [1, `AX${field}B`], [1 + inside, `A${field}XB`], [2 + inside, `A${field}BX`]] as const)
          expect((await typed(docx(`${drawn(`A${field}B`).join('')}${MORE}`), 0, offset))[0]).toBe(saved);
      });
    }

    it('stays in the lines nobody edited, whichever way the document is saved', async () => {
      const FIELDS = ['[{=][|][x][}]', '[{=]|[x][}]', '[{=|][x][}]', '[{][=][|][x][}]', '[{=][|][x](y)[}]', '[{=][{=][|x}][|][}]', '[{=]|[x]}'];
      const others = FIELDS.map(field => `A${field}B`);
      const bytes = docx(`${drawn(`${others.slice(0, 3).join(' ')} C[{=]|[xy][}]D ${others.slice(3).join(' ')}`).join('')}${MORE}`);
      const edited = (ids: string[], offset: number) => ({ story: 'body', paraId: ids[3]!, offset });
      const last = (ids: string[]) => ({ story: 'body', paraId: ids.at(-1)!, offset: 'More'.length });
      for (const [name, act] of [
        ['a letter', (session, ids) => session.insertText(edited(ids, 2), 'X')],
        ['Enter inside a field', (session, ids) => session.splitParagraph(edited(ids, 2))],
        ['Enter in front of one', (session, ids) => session.splitParagraph(edited(ids, 1))],
        ['a new table', (session, ids) => session.insertTable(last(ids), 1, 1)],
        ['a new table and a letter', (session, ids) => { session.insertTable(last(ids), 1, 1); session.insertText(edited(ids, 2), 'X'); }],
      ] as Array<[string, (session: YrsSession, ids: string[]) => void]>) {
        const saved = await savedAfter(bytes, act);
        expect(others.map(line => saved.includes(line)), name).toEqual(others.map(() => true));
      }
    });

    it('comes back with all of its code or not at all, and never without a letter somebody typed', async () => {
      for (const shape of ['A[{=]<*></> <=>[|]May[}]', 'A[{=]<*></>[{={=|]1[}]<=>[|]2[}][|]2[}]', 'A[{=] <=> [|]May[}]B', 'A[{=]B [|][}]C', 'A{=|[x](y)}B']) {
        const lines = drawn(shape);
        const bytes = docx(`${lines.join('')}${MORE}`);
        const shown = shape.split(' ').map(line => line.replace(/\W|_/g, '').length);
        for (const line of lines.keys()) for (let offset = 0; shown[line] && offset <= shown[line]; offset += 1) {
          expect(stands(await typed(bytes, line, offset)), `${shape} ${line}:${offset}`).toBe(true);
        }
      }
    });

    it('leaves no change open around text whose own change was decided', async () => {
      for (const [field, decision] of [
        ['[{=][|][x][}]', 'accept'], ['[{=]|[x][}]', 'accept'], ['[{=|][x][}]', 'accept'], ['[{][=][|][x][}]', 'accept'],
        ['({=|)(x)(})', 'reject'], ['({=)(|)(x)(})', 'reject'], ['({=)|(x)(})', 'reject'],
      ] as const) {
        const saved = await savedAfter(docx(`${drawn(`A${field}B`).join('')}${MORE}`), (session) => {
          for (const { revisionId } of session.listRevisions()) session[`${decision}Change`]({ revisionId });
        });
        expect(saved[0], field).toBe('AxB');
      }
    });

    it('brings nothing back without the change around it where a page break stands beside it', async () => {
      for (const line of ['(%{=|x})', '[%{=|x}]', '[%(x)]', '(%{=|x}%)']) {
        const saved = await typed(docx(`${drawn(line).join('')}${MORE}`), 0, 0);
        expect(saved.join(' / '), line).not.toMatch(/[{|}=x]/);
        expect(saved[0], line).toContain('X');
      }
    });

    it('goes when something new stands between two of its lines', async () => {
      const at = (paraId: string, offset: number) => ({ story: 'body', paraId, offset });
      const type = (session: YrsSession) => session.insertText(at(session.paragraphs('body')[1]!.paraId, 0), 'X');
      const ACTS: Array<[string, (session: YrsSession, ids: string[]) => void]> = [
        ['Enter behind its first line', (session, [first]) => { session.splitParagraph(at(first!, 1)); type(session); }],
        ['Enter ahead of its last line', (session, [, last]) => { session.splitParagraph(at(last!, 0)); type(session); }],
        ['a table', (session, [first]) => {
          const story = session.insertTable(at(first!, 1), 1, 1).createdStoryIds[0]!;
          session.insertText({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 0 }, 'X');
        }],
      ];
      // A whole field in the code of another, whose own beginning stands in no change.
      const nested = await savedAfter(docx(`${drawn('A{= [{=|x}] [|]y[}]B').join('')}${MORE}`), (session, ids) =>
        session.insertTable(at(ids.at(-1)!, 'More'.length), 1, 1));
      expect(nested.slice(0, 3).join(' / ')).not.toContain('x');
      for (const shape of ['A[{=] [|]x[}]B', 'A[{=] [=|]x[}]B', 'A[{=|] x[}]B', 'A[{=|]x y[}]B']) for (const [name, act] of ACTS) {
        const saved = (await savedAfter(docx(`${drawn(shape).join('')}${MORE}`), act)).join(' / ');
        expect(count(saved, /X/g), `${shape} ${name}: ${saved}`).toBe(1);
        expect(saved, `${shape} ${name}`).not.toMatch(/[{|}=]/);
      }
    });
  });

  it('puts no typed letter into the code of a field whose parts stand in several changes', async () => {
    const mark = (kind: string) => run(`<w:fldChar w:fldCharType="${kind}"/>`);
    const begin = tracked(INS, `${mark('begin')}${run('<w:instrText xml:space="preserve"> DATE </w:instrText>')}`);
    for (const shown of [t('12'), '']) for (const between of ['', '<w:r></w:r>']) {
      const field = `${begin}${between}${tracked(INS, `${mark('separate')}${shown}${mark('end')}`)}`;
      const bytes = docx(`<w:p w14:paraId="1A2B3C01">${t('AB')}${field}${t('CD')}</w:p>${MORE}`);
      for (const act of ['a letter', 'Enter'] as const) for (let offset = 0; offset <= (shown ? 6 : 4); offset += 1) {
        const session = await opened(bytes);
        if (act === 'Enter') session.splitParagraph(lineAt(offset));
        else session.insertText(lineAt(offset), 'X');
        const xml = await documentOf(session);
        const code = [...xml.matchAll(/w:fldCharType="begin".*?w:fldCharType="separate"/gs)].map(([code]) => code);
        // Enter between the letters a field shows divides it; a letter typed there belongs to what it shows.
        expect(code, `${act} at ${offset}`).toHaveLength(shown && offset === 3 && act === 'Enter' ? 0 : 1);
        if (act === 'a letter') expect(xml.replace(/w:fldCharType="begin".*?w:fldCharType="separate"/gs, ''), `seen at ${offset}`).toMatch(/<w:t(?: [^>]*)?>[^<]*X/);
        expect(code.join(''), `${act} at ${offset}`).not.toMatch(/<w:t(?: [^>]*)?>[^<]|<\/w:p>/);
      }
    }
  });

  it('leaves a field out where the letters beside both its parts were deleted with the line end between them', async () => {
    const line = (n: number, inner: string) => `<w:p w14:paraId="1A2B3C0${n}">${inner}</w:p>`;
    const bytes = docx(`${line(1, t('AB') + PARTS['{'])}${line(4, PARTS['}'] + t('CD'))}${MORE}`);
    for (const [from, to, left] of [[2, 0, 'ABCD'], [1, 1, 'AD'], [1, 0, 'ACD'], [2, 1, 'ABD']] as const) {
      const session = await opened(bytes);
      session.deleteRange({ story: 'body', start: { paraId: '1A2B3C01', offset: from }, end: { paraId: '1A2B3C04', offset: to } });
      const [saved] = lines(await documentOf(session));
      expect(saved).toBe(left);
    }
  });

  it('goes with the insertion that holds more, and with the letters once it is accepted', async () => {
    const insertion = (inner: string) => tracked(INS, inner), field = code(t('12'));
    const bytes = docx(`<w:p w14:paraId="1A2B3C01">${t('A')}${insertion(`${field}${t('BC')}`)}</w:p><w:p w14:paraId="1A2B3C03">${t('Next')}</w:p>${MORE}`);
    const at = (inner: string) => shape(`<w:p >${inner}</w:p>`);
    const entered = await opened(bytes);
    entered.splitParagraph(lineAt(1));
    expect(lines(await documentOf(entered)).slice(0, 2)).toEqual(['A', at(insertion(`${field}${t('BC')}`))]);
    const accepted = await opened(bytes);
    accepted.acceptChange({ revisionId: accepted.listRevisions()[0]!.revisionId });
    remove(accepted, 1, 2);
    accepted.insertText(lineAt(1), 'X');
    expect(lines(await documentOf(accepted))[0]).toBe(at(`${t('A')}${field}${t('XC')}`));
  });

  it('keeps no half of a field in a new line of a document without the namespace of paragraph IDs', async () => {
    const line = `${PARTS['{']}${t('xy')}${PARTS['}']}`;
    const bare = documentXml(`<w:p>${line}</w:p>${MORE}`).replace(/ w14:paraId="[^"]*"/g, '').replace(/ xmlns:w14="[^"]*"/, '');
    const session = await opened(docxOf(bare));
    session.splitParagraph({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 1 });
    const xml = await documentOf(session);
    expect(count(xml, /w:fldCharType="begin"/g)).toBe(count(xml, /w:fldCharType="end"/g));
    expect(xml).toMatch(/>x<.*<w:p\b.*>y</s);
  });

  it('does not bring back the old line of a control that got a value, nor one deleted with its table', async () => {
    const inner = HELD['a link around an insertion'];
    const control = `<w:sdt><w:sdtPr><w:id w:val="42"/><w:dropDownList><w:listItem w:displayText="Alpha" w:value="Alpha"/></w:dropDownList></w:sdtPr><w:sdtContent><w:p w14:paraId="1A2B3C01">${t('Alpha')}${inner}</w:p></w:sdtContent></w:sdt>`;
    const chosen = await opened(docx(`${control}<w:p w14:paraId="1A2B3C03">${t('Next')}</w:p>${MORE}`));
    chosen.setContentControlValue('42', { kind: 'dropdown', value: 'Alpha' });
    expect(lines(await documentOf(chosen))[0]).toBe('Alpha');

    const two = control.replace('</w:sdtContent>', `<w:p w14:paraId="1A2B3C04">${t('Beta')}</w:p></w:sdtContent>`).replace('</w:dropDownList>', '<w:listItem w:displayText="Bravo" w:value="Bravo"/></w:dropDownList>');
    const edited = await opened(docx(`${two}<w:p w14:paraId="1A2B3C03">${t('Next')}</w:p>${MORE}`));
    const { story } = edited.storyIds().flatMap(story => edited.paragraphs(story).map(({ paraId }) => ({ story, paraId }))).find(({ paraId }) => paraId === '1A2B3C01')!;
    // As many letters as the value has, so that only the control tells its old line.
    edited.deleteRange({ story, start: { paraId: '1A2B3C01', offset: 0 }, end: { paraId: '1A2B3C01', offset: 1 } });
    edited.insertText({ story, paraId: '1A2B3C01', offset: 0 }, 'X');
    edited.setContentControlValue('42', { kind: 'dropdown', value: 'Bravo' });
    const bravo = await documentOf(edited);
    expect(bravo).toMatch(/<w:t(?: [^>]*)?>Bravo<\/w:t>/);
    expect(bravo).not.toMatch(/<w:ins\b|<w:hyperlink\b/);

    const twice = `<w:p w14:paraId="1A2B3C02">${t('Cell')}</w:p>`;
    const deleted = await opened(docx(`${TABLE.replace(t('Cell'), `${t('Cell')}${inner}`)}${twice}${MORE}`));
    deleted.deleteTable(COLUMN);
    const { paraId } = deleted.paragraphs('body')[0]!;
    deleted.formatRange({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 4 } }, { bold: true });
    const xml = await documentOf(deleted);
    expect(lines(xml)[0]).toBe('Cell');
    expect(xml).toMatch(/<w:b\/>.{0,80}Cell/);
  });

  it('goes with the letters around it inside a link, a change of several authors and one that holds more', async () => {
    const parted = link(`${t('a')}${PARTS['{']}${t('x')}${PARTS['}']}${t('b')}`);
    const quoted = tracked({ ...DEL, author: "O'Neil" } as unknown as Change, `${run('<w:delText xml:space="preserve">A </w:delText>')}${code(run('<w:delText>12</w:delText>'), 'delInstrText')}${run('<w:delText xml:space="preserve"> B</w:delText>')}`);
    const more = `${t('A')}${tracked(INS, `${code(t('12'))}${t('B')}`)}`;
    const typed = (session: YrsSession) => session.insertText(lineAt(0), 'X');
    for (const [name, line, edit, expected] of [
      ['two changes in a link', parted, typed, `X${shape(`<w:p >${parted}</w:p>`)}`],
      ['two changes in a link, the first deleted with what they show', parted, (session: YrsSession) => remove(session, 0, 2), shape(`<w:p >${link(t('b'))}</w:p>`)],
      ['an author with an apostrophe', `${t('Head ')}${quoted}`, typed, `XHead ${shape(`<w:p >${quoted}</w:p>`)}`],
      ['an insertion that shows more', more, typed, `X${shape(`<w:p >${more}</w:p>`)}`],
    ] as const) {
      const bytes = docx(`<w:p w14:paraId="1A2B3C01">${line}</w:p><w:p w14:paraId="1A2B3C03">${t('Next')}</w:p>${MORE}`);
      const session = await opened(bytes);
      edit(session);
      const xml = await documentOf(session);
      expect(lines(xml)[0], name).toBe(expected);
      if (line === more) expect(count(xml, /<w:ins\b/g), name).toBe(1);
    }
  });

  for (const decision of ['accept', 'reject'] as const) {
    it(`stays in a table whose other changes are decided, ${decision}`, async () => {
      for (const [name, inner] of Object.entries(HELD)) {
        const row = (mark: string, line: string) => `<w:tr>${mark}<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${line}</w:tc></w:tr>`;
        const mark = `<w:trPr>${open(INS).replace(/>$/, '/>')}</w:trPr>`;
        const rows = row('', `<w:p w14:paraId="1A2B3C07">${inner}</w:p>`) + row('', `<w:p w14:paraId="1A2B3C08">${t('Old')}${tracked(INS, t('new'))}</w:p>`) +
          row(mark, `<w:p w14:paraId="1A2B3C09">${tracked(INS, t('Row'))}</w:p>`);
        const session = await opened(docx(`${TABLE.replace(/<w:tr>.*<\/w:tr>/, rows)}<w:p w14:paraId="1A2B3C03">${t('Next')}</w:p>${MORE}`));
        for (const { revisionId } of session.listRevisions()) {
          if (session.listRevisions().some(left => left.revisionId === revisionId)) session[`${decision}Change`]({ revisionId });
        }
        const decided = decision === 'accept' ? ['Oldnew', 'Row'] : ['Old'];
        expect(lines(await documentOf(session)), name).toEqual([shape(`<w:p >${inner}</w:p>`), ...decided, 'Next', 'More', 'More', 'More']);
      }
    });
  }

  it('goes with the letters around it in a document without paragraph IDs', async () => {
    for (const inner of Object.values(HELD)) {
      const xml = `<w:p>${t('First')}</w:p><w:p>${t('Head ')}${inner}${t(' tail')}</w:p>${MORE.replace(/ w14:paraId="[^"]*"/g, '')}`;
      for (const [line, text] of [[1, 'XHead _ tail'], [0, 'Head _ tail']] as const) {
        const session = await opened(docx(xml));
        session.insertText({ story: 'body', paraId: session.paragraphs('body')[line]!.paraId, offset: 0 }, 'X');
        const written = [...(await documentOf(session)).matchAll(/<w:p(?=[ >]).*?<\/w:p>/g)].map(([paragraph]) => shape(paragraph.replace(/^<w:p>/, '<w:p >')));
        expect(written[1]).toBe(text.replace('_', shape(`<w:p >${inner}</w:p>`)));
      }
    }
  });

  for (const decision of ['accept', 'reject'] as const) {
    it(`stays where every other change of a long document is decided, ${decision}, after a colleague typed one letter, and the file is saved twice`, async () => {
      const kinds = Object.values(HELD), count = 90;
      const line = (at: number, id: string, before: string, after: string) => `<w:p w14:paraId="${id}">${t(`Line ${at} `)}${before}${kinds[at % kinds.length]}${after}${t(' end')}</w:p>`;
      const id = (at: number) => `1A2C${(0x1000 + at).toString(16).toUpperCase()}`;
      const change = (tag: Change, inner: string, at: number) => tracked({ ...tag, id: `${1000 + at}` } as unknown as Change, inner);
      const struck = (text: string) => run(`<w:delText xml:space="preserve">${text}</w:delText>`);
      const source = Array.from({ length: count }, (_, at) => line(at, id(at), change(INS, t('new'), 2 * at), change(DEL, struck('old'), 2 * at + 1)));
      const bytes = docx(source.join(''));
      const session = await opened(bytes);
      const colleague = await createYrsSession({ clientId: (clientId += 1) });
      sessions.push(colleague);
      colleague.openDocx(bytes, false);
      colleague.loadState(session.encodeState());
      colleague.insertText({ story: 'body', paraId: id(0), offset: 0 }, 'Z');
      session.applyUpdate(colleague.encodeStateAsUpdate(session.encodeStateVector()));
      for (const revisionId of new Set(session.listRevisions().map(entry => entry.revisionId))) session[`${decision}Change`]({ revisionId });
      const whole = Array.from({ length: count }, (_, at) => lines(decision === 'accept' ? line(at, id(at), t('new'), '') : line(at, id(at), '', t('old')))[0]);
      whole[0] = `Z${whole[0]}`;
      for (const time of ['first', 'second']) expect(lines(await documentOf(session)), time).toEqual(whole);
    });
  }

  it('stays in the last line of a section where a save has no plan by lines', async () => {
    const outer = TABLE.replace('</w:tc>', `${TABLE.replace('1A2B3C02', '1A2B3C05')}<w:p w14:paraId="1A2B3C06"/></w:tc>`);
    const section = '<w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:pPr>';
    for (const [name, inner] of Object.entries(HELD)) {
      for (const typed of ['', 'X']) {
        const session = await opened(docx(`<w:p w14:paraId="1A2B3C01">${section}${t('Head ')}${inner}${t(' tail')}</w:p>${MORE}${outer}<w:p w14:paraId="1A2B3C03">${t('Next')}</w:p>`));
        if (typed) session.insertText(lineAt(0), typed);
        center(session);
        const xml = await documentOf(session);
        expect(lines(xml)[0], `${name}: ${typed}`).toBe(`${typed}Head ${shape(`<w:p >${inner}</w:p>`)} tail`);
        expect(count(xml, /<w:pgMar w:top="1440"/g)).toBe(1);
      }
    }
  });

  /** Table commands, of which some have the whole document written and some only its lines. */
  const WAYS = [
    {
      way: 'beside a new table', outer: '',
      act: (session: YrsSession) => {
        const { paraId } = session.paragraphs('body').at(-1)!;
        session.insertTable({ story: 'body', paraId, offset: 'Next'.length }, 1, 1);
      },
    },
    {
      way: 'beside a table that changed', act: center,
      outer: TABLE.replace('</w:tc>', `${TABLE.replace('1A2B3C02', '1A2B3C05')}<w:p w14:paraId="1A2B3C06"/></w:tc>`),
    },
  ];
  type Plan = { splicedParts?: Array<{ part: string }>; touchedParts?: Array<{ unedited?: unknown[] }> };
  const byLines = (session: YrsSession) =>
    (session.paragraphSavePlan() as Plan).splicedParts?.some(({ part }) => part.endsWith('document.xml')) ?? false;

  it('has one of these commands write the whole document', async () => {
    const planned: boolean[] = [];
    for (const { outer, act } of WAYS) {
      const session = await opened(docx(`${paragraph(LINES['a field in an insertion'])}${MORE}${outer}<w:p w14:paraId="1A2B3C03">${t('Next')}</w:p>`));
      act(session);
      planned.push(byLines(session));
    }
    expect(planned).toContain(false);
  });

  for (const { way, outer, act } of WAYS) {
    it(`goes with the letters around it ${way}`, async () => {
      for (const [name, inner] of Object.entries(HELD)) {
        for (const [edit, change, expected] of [
          ['a letter typed', (session: YrsSession) => session.insertText(lineAt(0), 'X'), ['XHead _ tail']],
          ['both letters deleted', (session: YrsSession) => remove(session, 4, 6), ['Headtail']],
          ['Enter in front of it', (session: YrsSession) => session.splitParagraph(lineAt(2)), ['He', 'ad _ tail']],
        ] as const) {
          const session = await opened(docx(`<w:p w14:paraId="1A2B3C01">${t('Head ')}${inner}${t(' tail')}</w:p>${MORE}${outer}<w:p w14:paraId="1A2B3C03">${t('Next')}</w:p>`));
          change(session);
          act(session);
          const whole = expected.map(text => text.replace('_', shape(`<w:p >${inner}</w:p>`)));
          expect(lines(await documentOf(session)).slice(0, whole.length), `${name}: ${edit}`).toEqual(whole);
        }
      }
    });

    for (const named of [true, false]) {
      it(`${named ? 'stays in the file' : 'leaves the edits in the file'} ${way}, and beside a line somebody made bold, ${named ? 'with' : 'without'} paragraph IDs`, async () => {
        const line = LINES['a field in an insertion'];
        const xml = `${paragraph(line)}<w:p w14:paraId="1A2B3C04">${t('Bold')}${line}</w:p>${outer}<w:p w14:paraId="1A2B3C03">${t('Next')}</w:p>`;
        const session = await opened(docx(named ? xml : xml.replace(/ w14:(?:paraId|textId)="[^"]*"/g, '')));
        const { paraId } = session.paragraphs('body')[1]!;
        session.formatRange({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 4 } }, { bold: true });
        act(session);
        const plan = session.paragraphSavePlan() as Plan;
        expect(plan.touchedParts?.[0]?.unedited?.length ?? 0).toBe(named ? 1 : 0);
        const saved = await documentOf(session);
        if (named || byLines(session)) expect(saved).toContain(`${t('Head')}${line}${t(' tail')}`);
        expect(saved).toMatch(/<w:b\/>.{0,80}Bold/);
        if (outer) expect(saved).toMatch(/<w:jc w:val="center"\/>/);
        else expect(count(saved, /<w:tbl>/g)).toBe(1);
      });
    }
  }

  it('stays deleted with the line somebody deleted', async () => {
    const session = await opened(withTable(LINES['a field in an insertion']));
    const { paraId } = session.paragraphs('body')[0]!;
    session.deleteRange({ story: 'body', start: { paraId, offset: 0 }, end: { paraId: '1A2B3C01', offset: 'Headsee  there tail'.length } });
    center(session);
    const xml = await documentOf(session);
    expect(xml).not.toContain('PAGEREF');
    expect(xml).not.toContain('Head');
  });

  it('does not bring back a field somebody deleted', async () => {
    const session = await opened(withTable(`${code(t('7'))}${LINES['a field in an insertion']}`));
    const { paraId } = session.paragraphs('body')[0]!;
    session.deleteRange({ story: 'body', start: { paraId, offset: 4 }, end: { paraId, offset: 5 } });
    center(session);
    expect(count(await documentOf(session), / PAGEREF top /g)).toBeLessThan(2);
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

  it('a formatting edit is saved and keeps an equation inside a tracked insertion, as beside plain deleted text', async () => {
    for (const deleted of [dt('gone'), link(DEL)]) {
      const session = await opened(docx(paragraph(`${tracked(DEL, deleted)}${tracked(INS, `${t('in')}${MATH}`)}`)));
      const { paraId } = session.paragraphs('body')[0]!;
      session.toggleMark({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 4 } }, { type: 'bold' });
      const xml = part(await save(session), 'word/document.xml');
      expect(xml).toMatch(/<w:b\/><\/w:rPr><w:t\b[^>]*>Head<\/w:t>/);
      expect(trackedContent(xml, DEL).content).toBe(deleted === link(DEL) ? 'link' : 'gone');
      expect(trackedContent(xml, INS).raw).toMatch(/<m:oMath\b/);
      expect(count(xml, /<m:oMath\b/g)).toBe(1);
    }
  });

  it('saves the source document part unchanged without an edit', async () => {
    const bytes = docx(around(DEL));
    expect(part(await save(await opened(bytes)), 'word/document.xml')).toBe(part(bytes, 'word/document.xml'));
  });
});

const OPENED_BY: Array<[string, boolean]> = [['others can have open', false], ...(readFieldsInChanges ? [['one person has open', true] as [string, boolean]] : [])];
for (const [who, alone] of OPENED_BY) describe(`nested deletion in another author’s insertion, in a document ${who}`, () => {
  beforeEach(() => readFieldsInChanges?.(alone));
  afterEach(() => readFieldsInChanges?.(false));
  /** A case that needs the nested change in the session: one that others can join leaves it in the source. */
  const whenHeld = (name: string, run: () => Promise<void>): void => {
    if (alone) it(name, run);
  };
  const heading = `<w:p w14:paraId="10000001"><w:bookmarkStart w:id="1" w:name="_Toc1"/>${t('First heading')}<w:bookmarkEnd w:id="1"/></w:p>`;
  const nested = `<w:ins w:id="12" w:author="Alice"><w:del w:id="13" w:author="Bob">${dt('struck')}</w:del></w:ins>`;
  const source = () => docx(heading + paragraph(tracked(INS, t('added text')) + nested));

  whenHeld('keeps both authors with either seeder', async () => {
    for (const session of await seededBoth(source())) {
      const segment = session.storySegments('body').find(item => item.kind === 'text' && item.text === 'struck');
      expect(segment?.attributes).toMatchObject({ ins: { author: 'Alice' }, del: { author: 'Bob' } });
    }
  });

  /** The document part once the change of `author` is resolved. */
  const resolved = async (bytes: Uint8Array, resolution: 'accept' | 'reject' = 'accept', author = 'Bob'): Promise<string> => {
    const session = await opened(bytes);
    const change = session.listRevisions().find(r => r.author === author);
    expect(change).toBeDefined();
    session[`${resolution}Change`]({ revisionId: change!.revisionId });
    return part(await save(session), 'word/document.xml');
  };
  const nestedBreak = (words = '', breakType = 'page') =>
    nested.replace(dt('struck'), `${words && dt(words)}${run(`<w:br w:type="${breakType}"/>`)}`);
  const wrapped = (words = '', breakType = 'page') => new RegExp(
    `<w:ins w:id="12" w:author="Alice"[^>]*><w:del w:id="13" w:author="Bob"[^>]*>${words && `<w:r[^>]*><w:delText[^>]*>${words}</w:delText></w:r>`}` +
      `<w:r[^>]*>(?:<w:lastRenderedPageBreak/>)?<w:br w:type="${breakType}"/></w:r></w:del></w:ins>`
  );
  const lines = (xml: string) => xml.match(/<w:p\b[\s\S]*?<\/w:p>/g) ?? [];

  for (const breakType of ['page', 'column']) for (const words of ['', 'gone']) for (const typed of ['X', 'A']) {
    whenHeld(`keeps a nested deleted ${breakType} break ${words ? 'behind its text' : 'alone in it'} on typing ${typed} and removes it when accepted`, async () => {
      const bytes = docx(
        `<w:p w14:paraId="1A2B3C02">${t('A')}${nestedBreak(words, breakType)}</w:p>` +
        `<w:p w14:paraId="1A2B3C03">${t('B')}</w:p>`
      );
      const edited = await typedAndSaved(bytes, typed);
      const xml = part(edited, 'word/document.xml');
      expect(count(xml, /<w:br\b/g)).toBe(1);
      expect(count(xml, /<w:del\b/g)).toBe(1);
      expect(count(xml, EMPTY_RUN)).toBe(0);
      expect(lines(xml)).toHaveLength(2);
      expect(lines(xml)[0]).toMatch(wrapped(words, breakType));
      expect(render(body(xml))).toBe(`${typed}A${words}[br]B`);
      if (!words) return;
      for (const [source, text] of [[edited, `${typed}AB`], [bytes, 'AB']] as const) {
        const accepted = await resolved(source);
        expect(count(accepted, /<w:del\b/g)).toBe(0);
        expect(render(body(accepted))).toBe(text);
      }
    });
  }

  for (const words of ['', 'gone']) {
    whenHeld(`keeps a leading nested deleted page break ${words ? 'behind its text' : 'alone in it'} on edit`, async () => {
      const edited = await typedAndSaved(docx(`<w:p w14:paraId="1A2B3C03">${nestedBreak(words)}${t('B')}</w:p>`), 'X');
      const xml = part(edited, 'word/document.xml');
      expect(count(xml, /<w:br\b/g)).toBe(1);
      expect(count(xml, EMPTY_RUN)).toBe(0);
      expect(xml).toMatch(wrapped(words));
      expect(render(body(xml))).toBe(words ? `X${words}[br]B` : '[br]XB');
      if (words) expect(render(body(await resolved(edited)))).toBe('XB');
    });
  }

  whenHeld('takes a nested deleted page break along when the insertion around it is rejected', async () => {
    const bytes = docx(`<w:p>${t('A')}${nestedBreak('gone')}</w:p><w:p>${t('B')}</w:p>`);
    expect(render(body(await resolved(bytes, 'reject', 'Alice')))).toBe('AB');
  });

  whenHeld('keeps a nested deleted page break surrounded by deleted text and resolves accept/reject cleanly', async () => {
    const inner = `${dt('left')}<w:r><w:br w:type="page"/></w:r>${dt('right')}`;
    const bytes = docx(paragraph(`<w:ins w:id="12" w:author="Alice"><w:del w:id="13" w:author="Bob">${inner}</w:del></w:ins>`));
    const edited = await typedAndSaved(bytes, 'X');
    const editedXml = part(edited, 'word/document.xml');
    expect(count(editedXml, /<w:br\b[^>]*w:type="page"[^>]*\/>/g)).toBe(1);
    expect(count(editedXml, /<w:del\b/g)).toBe(1);
    expect(editedXml).toMatch(/<w:ins w:id="12" w:author="Alice"[^>]*><w:del w:id="13" w:author="Bob"[^>]*><w:r[^>]*><w:delText[^>]*>left<\/w:delText><\/w:r><w:r[^>]*><w:br w:type="page"\/><\/w:r><w:r[^>]*><w:delText[^>]*>right<\/w:delText><\/w:r><\/w:del><\/w:ins>/);

    const acceptedXml = await resolved(edited);
    expect(count(acceptedXml, /<w:br\b/g)).toBe(0);
    expect(count(acceptedXml, /<w:del\b/g)).toBe(0);
    expect(render(body(acceptedXml))).toBe('XHead tail');

    const rejectedXml = await resolved(edited, 'reject');
    expect(count(rejectedXml, /<w:br\b[^>]*w:type="page"[^>]*\/>/g)).toBe(1);
    expect(count(rejectedXml, /<w:del\b/g)).toBe(0);
    expect(rejectedXml).toMatch(/<w:ins w:id="12" w:author="Alice"[^>]*><w:r[^>]*><w:t[^>]*>left<\/w:t><\/w:r><w:r[^>]*><w:br w:type="page"\/><\/w:r><w:r[^>]*><w:t[^>]*>right<\/w:t><\/w:r><\/w:ins>/);
  });

  for (const order of ['ordinary-first', 'deleted-first'] as const) {
    whenHeld(`preserves an ordinary page break beside a nested deleted page break (${order}) on edit and acceptance`, async () => {
      const ordinary = run('<w:br w:type="page"/>');
      const inner = (words: string) => order === 'ordinary-first'
        ? `${t('A')}${ordinary}${t('B')}${nestedBreak(words)}`
        : `${t('A')}${nestedBreak(words)}${t('B')}${ordinary}${t('C')}`;
      for (const words of ['', 'gone']) {
        const edited = await typedAndSaved(docx(`<w:p>${inner(words)}</w:p><w:p>${t('End')}</w:p>`), 'X');
        const xml = part(edited, 'word/document.xml');
        expect(count(xml, /<w:br\b/g)).toBe(2);
        expect(count(xml, /<w:del\b/g)).toBe(1);
        expect(xml).toMatch(wrapped(words));
        expect(lines(xml).map(render)).toEqual([order === 'ordinary-first' ? `XA[br]B${words}[br]` : `XA${words}[br]B[br]C`, 'End']);
        if (!words) continue;
        const accepted = await resolved(edited);
        expect(count(accepted, /<w:del\b/g)).toBe(0);
        expect(lines(accepted).map(render)).toEqual([order === 'ordinary-first' ? 'XA[br]B' : 'XAB[br]C', 'End']);
      }
    });
  }

  for (const words of ['', 'gone']) {
    whenHeld(`keeps an ordinary page break in place and a nested deleted one ${words ? 'behind its text' : 'alone in it'} inside a control`, async () => {
      const held = `<w:sdt><w:sdtPr><w:id w:val="16"/></w:sdtPr><w:sdtContent>${t('In')}${nestedBreak(words)}${t('Sdt')}</w:sdtContent></w:sdt>`;
      const edited = await typedAndSaved(docx(
        `<w:p w14:paraId="1A2B3C02">${t('A')}${run('<w:br w:type="page"/>')}${t('B')}${held}</w:p>` +
        `<w:p w14:paraId="1A2B3C03">${t('End')}</w:p>`
      ), 'X');
      const xml = part(edited, 'word/document.xml');
      expect(count(xml, EMPTY_RUN)).toBe(0);
      expect(xml.match(/<w:sdtContent>[\s\S]*<\/w:sdtContent>/)![0]).toMatch(wrapped(words));
      expect(lines(xml).map(render)).toEqual([`XA[br]BIn${words}[br]Sdt`, 'End']);
      if (!words) return;
      const accepted = await resolved(edited);
      expect(count(accepted, /<w:del\b/g)).toBe(0);
      expect(lines(accepted).map(render)).toEqual(['XA[br]BInSdt', 'End']);
    });
  }

  for (const tag of ['tab', 'br']) {
    whenHeld(`keeps a deleted ${tag} with its text until acceptance after reopening`, async () => {
      const inner = dt('left') + run(`<w:${tag}/>`) + dt('right');
      const saved = await typedAndSaved(docx(paragraph(nested.replace(dt('struck'), inner))), 'X');
      const xml = part(saved, 'word/document.xml');
      expect(count(xml, /<w:del\b/g)).toBe(1);
      expect(xml).toContain(`</w:delText></w:r><w:r><w:${tag}/></w:r><w:r><w:delText`);
      const reopened = await opened(saved);
      const deletion = reopened.listRevisions().find(r => r.kind === 'deletion' && r.author === 'Bob');
      expect(deletion).toBeDefined();
      reopened.acceptChange({ revisionId: deletion!.revisionId });
      const accepted = part(await save(reopened), 'word/document.xml');
      expect(accepted).not.toContain(`<w:${tag}`);
      expect(render(body(accepted))).toBe('XHead tail');
    });
  }

  it('keeps the other paragraphs as written when a page break is inserted', async () => {
    const mark = `<w:pPr><w:rPr><w:sz w:val="24"/><w:rPrChange w:id="14" w:author="Alice"><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrChange></w:rPr></w:pPr>`;
    const untouched = `<w:p w14:paraId="1A2B3C03">${mark}${t('Marked')}</w:p>`;
    const session = await opened(docx(`<w:p w14:paraId="1A2B3C02">${t('Head tail')}</w:p>${untouched}`));
    session.insertPageBreak({ story: 'body', paraId: '1A2B3C02', offset: 4 });
    const xml = part(await save(session), 'word/document.xml');
    expect(render(body(xml))).toBe('Head[br] tailMarked');
    expect(xml).toContain(untouched);
  });

  it('keeps its text when the deletion of the inserted row around it is rejected', async () => {
    const row = (marks: string, content: string) => `<w:tr>${marks}<w:tc><w:p>${content}</w:p></w:tc></w:tr>`;
    const marks = '<w:trPr><w:ins w:id="14" w:author="Alice"/><w:del w:id="15" w:author="Bob"/></w:trPr>';
    const session = await opened(docx(
      `<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>${row('', t('plain'))}${row(marks, nested)}</w:tbl>${paragraph('')}`
    ));
    session.rejectChange({ revisionId: '15' });
    const xml = part(await save(session), 'word/document.xml');
    expect(xml).toMatch(/<w:trPr><w:ins w:id="14" w:author="Alice"\/><\/w:trPr>/);
    expect(xml).toMatch(/<w:ins w:id="12" w:author="Alice"[^>]*><w:del w:id="13" w:author="Bob"[^>]*><w:r[^>]*><w:delText[^>]*>struck<\/w:delText><\/w:r><\/w:del><\/w:ins>/);
  });

  it('keeps the other paragraphs as written when a bookmarked heading is split', async () => {
    const mark = '<w:pPr><w:rPr><w:sz w:val="24"/><w:rPrChange w:id="14" w:author="Alice"><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrChange></w:rPr></w:pPr>';
    const untouched = `<w:p w14:paraId="1A2B3C03">${mark}${t('Marked')}</w:p>` +
      `<w:p w14:paraId="1A2B3C04">${t('Noted')}<w:commentRangeStart w:id="5"/><w:commentRangeEnd w:id="5"/>${COMMENT_REFERENCE}</w:p>`;
    const session = await opened(docx(heading + paragraph(nested) + untouched));
    session.splitParagraph({ story: 'body', paraId: '10000001', offset: 5 });
    const xml = part(await save(session), 'word/document.xml');
    expect(xml).toContain(paragraph(nested) + untouched);
    expect(xml).toMatch(/<w:p\b(?:(?!<\/w:p>).)*<w:bookmarkStart\b(?:(?!<\/w:p>).)*First<\/w:t><\/w:r><\/w:p><w:p\b(?:(?!<\/w:p>).)* heading<\/w:t><\/w:r><w:bookmarkEnd\b/);
    expect(count(xml, /<w:bookmark(?:Start|End)\b/g)).toBe(2);
  });

  const EMBEDS = { image: IMAGE, 'footnote reference': FOOTNOTE_REFERENCE, 'comment reference': COMMENT_REFERENCE };
  const acceptAll = (session: YrsSession) => {
    for (const id of new Set(session.listRevisions().map((r) => r.revisionId))) {
      if (session.listRevisions().some((r) => r.revisionId === id)) session.acceptChange({ revisionId: id });
    }
  };
  const typedInto = async (bytes: Uint8Array, typed: string, paraId: string) => {
    const session = await opened(bytes);
    session.insertText({ story: 'body', paraId, offset: 0 }, typed);
    return save(session);
  };
  const embeds = (xml: string) => count(xml, /<w:(?:drawing|footnoteReference|commentReference)\b/g);

  for (const [name, embed] of Object.entries(EMBEDS)) {
    it(`keeps a deleted ${name} as written when another paragraph is edited`, async () => {
      const kept = paragraph(nested.replace(dt('struck'), dt('a') + embed + dt('b')));
      const saved = await typedInto(docx(heading + kept), 'X', '10000001');
      expect(part(saved, 'word/document.xml')).toContain(kept);
    });

    whenHeld(`writes a deleted ${name} inside its deletion when its paragraph is edited`, async () => {
      const saved = await typedAndSaved(docx(paragraph(nested.replace(dt('struck'), dt('a') + embed + dt('b')))), 'X');
      const xml = part(saved, 'word/document.xml');
      expect(embeds(xml)).toBe(1);
      expect(count(xml, /<w:del\b/g)).toBe(1);
      expect(embeds(xml.match(/<w:del\b[\s\S]*?<\/w:del>/)![0])).toBe(1);
      const reopened = await opened(saved);
      acceptAll(reopened);
      expect(embeds(part(await save(reopened), 'word/document.xml'))).toBe(0);
    });

    it(`writes a suggested deletion of an inserted ${name}`, async () => {
      const session = await opened(docx(paragraph(tracked(INS, t('a') + embed + t('b')))));
      const paraId = '1A2B3C01';
      session.deleteRange({ story: 'body', start: { paraId, offset: 4 }, end: { paraId, offset: 7 } }, SUGGESTER);
      const saved = await save(session);
      expect(trackedContent(part(saved, 'word/document.xml'), INS).raw).toMatch(/^<w:del [^>]*w:author="Ada"/);
      if (!alone) return;
      const reopened = await opened(saved);
      acceptAll(reopened);
      const accepted = part(await save(reopened), 'word/document.xml');
      expect(embeds(accepted)).toBe(0);
      expect(render(body(accepted))).toBe('Head tail');
    });
  }

  const PAGE = run('<w:br w:type="page"/>');
  const COLUMN = run('<w:br w:type="column"/>');
  const numbered = (id: number, inner: string) => `<w:p w14:paraId="1000000${id}">${inner}</w:p>`;
  const MARKED = `<w:p w14:paraId="1A2B3C03"><w:pPr><w:rPr><w:sz w:val="24"/><w:rPrChange w:id="14" w:author="Alice"><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrChange></w:rPr></w:pPr>${t('Marked')}</w:p>`;
  const at = (id: number, offset: number) => ({ paraId: `1000000${id}`, offset });
  const saveDeleting = async (inner: string[], start: ReturnType<typeof at>, end: ReturnType<typeof at>) => {
    const session = await opened(docx(inner.map((text, index) => numbered(index + 1, text)).join('') + MARKED));
    session.deleteRange({ story: 'body', start, end });
    return part(await save(session), 'word/document.xml');
  };
  const DELETIONS = [
    ['a paragraph up to its page break', [t('One'), t('Two') + PAGE, t('Three')], at(2, 0), at(3, 0), 'One[br]Three'],
    ['a paragraph with its page break', [t('One'), t('Two') + PAGE, t('Three')], at(2, 0), at(3, 1), 'OneThree'],
    ['a page break alone', [t('One'), t('Two') + PAGE, t('Three')], at(3, 0), at(3, 1), 'OneTwoThree'],
    ['the end of a paragraph across its page break', [t('One'), t('Two') + PAGE, t('Three')], at(2, 3), at(3, 1), 'OneTwoThree'],
    ['a paragraph that holds only a page break', [t('One'), PAGE, t('Three')], at(2, 0), at(3, 1), 'OneThree'],
    ['the paragraph before a column break', [t('One'), t('Two'), COLUMN + t('Three')], at(2, 0), at(3, 0), 'One[br]Three'],
    ['the end of a paragraph and all text before its page break', [t('One'), t('Two') + PAGE, t('Three')], at(1, 3), at(2, 3), 'One[br]Three'],
  ] as const;
  for (const [name, inner, start, end, text] of DELETIONS) {
    it(`keeps the other paragraphs as written after deleting ${name}`, async () => {
      const xml = await saveDeleting([...inner], start, end);
      expect(render(body(xml))).toBe(`${text}Marked`);
      expect(xml).toContain(MARKED);
    });
  }

  const struckBreak = nested.replace(dt('struck'), PAGE);
  for (const [name, inner] of Object.entries({
    'after a tab': t('One') + run('<w:tab/>') + struckBreak + t('end'),
    'after a line break': t('One') + BREAK + struckBreak + t('end'),
    'after a footnote reference': t('One') + FOOTNOTE_REFERENCE + struckBreak + t('end'),
    'after an image': t('One') + IMAGE + struckBreak + t('end'),
    'beside an image in the deletion': t('One') + nested.replace(dt('struck'), dt('a') + PAGE + IMAGE + dt('b')) + t('end'),
  })) {
    it(`does not copy a nested deleted page break ${name} into the next paragraph`, async () => {
      const first = numbered(1, inner);
      const once = await typedInto(docx(first + numbered(2, t('Two'))), 'x', '10000002');
      const twice = await typedInto(once, 'y', '10000002');
      for (const saved of [once, twice]) {
        const xml = part(saved, 'word/document.xml');
        expect(xml).toContain(first);
        expect(count(xml, /<w:br\b[^>]*w:type="page"/g)).toBe(1);
      }
    });

    whenHeld(`keeps a nested deleted page break ${name} when its paragraph is edited`, async () => {
      const saved = await typedInto(docx(numbered(1, inner) + numbered(2, t('Two'))), 'X', '10000001');
      const xml = part(saved, 'word/document.xml');
      expect(count(xml, /<w:br\b[^>]*w:type="page"/g)).toBe(1);
      expect(xml).toMatch(/<w:del\b(?:(?!<\/w:del>).)*<w:br\b[^>]*w:type="page"/);
    });
  }

  for (const [name, mark] of [['page', PAGE], ['column', COLUMN]] as const) {
    for (const [where, inner, start, end] of [
      ['between text', t('A') + mark + t('B'), at(2, 0), at(2, 1)],
      ['at the end', t('A') + mark, at(2, 0), at(2, 1)],
      ['beside another break', t('A') + mark + t('M') + mark + t('B'), at(2, 0), at(2, 1)],
      ['with the end of its paragraph', t('A') + mark + t('BD'), at(1, 2), at(2, 1)],
    ] as const) {
      it(`keeps the place of a ${name} break ${where} when its deletion is suggested`, async () => {
        const original = docx(numbered(1, inner) + numbered(2, t('C')));
        const session = await opened(original);
        session.deleteRange({ story: 'body', start, end }, SUGGESTER);
        const saved = await save(session);
        const xml = part(saved, 'word/document.xml');
        expect(render(body(xml))).toBe(render(body(part(original, 'word/document.xml'))));
        const [first, next] = xml.match(/<w:p\b[\s\S]*?<\/w:p>/g)!;
        expect(first).toMatch(
          new RegExp(`<w:del [^>]*w:author="Ada"(?:(?!</w:del>).)*<w:br w:type="${name}"/>`)
        );
        expect(next).not.toContain('<w:br');

        session.rejectChange({ revisionId: session.listRevisions()[0]!.revisionId });
        const [rejected, after] = lines(part(await save(session), 'word/document.xml'));
        expect(rejected).not.toContain('<w:del');
        expect(render(rejected!)).toBe(render(numbered(1, inner)));
        expect(render(after!)).toBe('C');
      });
    }
  }

  const control = (inner: string) => `<w:sdt><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
  const inserted = (inner: string) => `<w:ins w:id="12" w:author="Alice">${inner}</w:ins>`;
  for (const [name, inner] of Object.entries({
    'in an inserted control': inserted(control(PAGE)),
    'between text of an inserted control': inserted(control(t('a') + PAGE + t('b'))),
    'inserted in a control': control(inserted(PAGE)),
    'with a nested deletion in a control': control(t('a') + struckBreak + t('b')),
  })) {
    for (const [edited, paraId] of [['its', '10000001'], ['the next', '10000002'], ['another', '10000003']] as const) {
      (inner.includes(struckBreak) && edited === 'its' ? whenHeld : it)(`keeps a page break ${name} once when ${edited} paragraph is edited`, async () => {
        const source = docx(
          numbered(1, t('One') + inner + t('end')) + numbered(2, t('Two')) + numbered(3, t('Three'))
        );
        const xml = part(await typedInto(source, 'x', paraId), 'word/document.xml');
        expect(count(xml, /<w:br\b[^>]*w:type="page"/g)).toBe(1);
        expect(xml.match(/<w:sdtContent>[\s\S]*<\/w:sdtContent>/)![0]).toContain('w:type="page"');
      });
    }
  }

  for (const [name, wrap] of Object.entries({
    'an inserted': inserted,
    'a deleted': (inner: string) => tracked(DEL, inner),
    'a nested deleted': (inner: string) => inserted(tracked(DEL, inner)),
  })) {
    it(`keeps ${name} page break after a control with its own when another paragraph is edited`, async () => {
      const first = numbered(1, t('One') + control(t('a') + PAGE + t('b')) + wrap(PAGE) + t('end'));
      const source = docx(first + numbered(2, t('Two')) + numbered(3, t('Three')));
      const xml = part(await typedInto(source, 'x', '10000003'), 'word/document.xml');
      expect(xml).toContain(first + numbered(2, t('Two')));
    });

    (name === 'a nested deleted' ? whenHeld : it)(`keeps the place of ${name} column break when the page break before it is removed`, async () => {
      const xml = await saveDeleting([t('One') + wrap(PAGE + COLUMN), t('Two')], at(1, 1), at(2, 1));
      expect(render(body(xml))).toBe('O[br]TwoMarked');
      expect(xml).not.toContain('w:type="page"');
    });

    (name === 'a nested deleted' ? whenHeld : it)(`keeps ${name} page and column break in place when their paragraph is split`, async () => {
      const session = await opened(docx(
        numbered(1, t('One') + wrap(PAGE + COLUMN) + t('end')) + numbered(2, t('Two'))
      ));
      session.splitParagraph({ story: 'body', ...at(1, 1) });
      const paragraphs = part(await save(session), 'word/document.xml').match(/<w:p\b[\s\S]*?<\/w:p>/g)!;
      expect(paragraphs.map(render)).toEqual(['O', 'ne[br][br]end', 'Two']);
    });
  }

  it('keeps a page break in its control when its deletion is suggested', async () => {
    const session = await opened(docx(
      numbered(1, t('One') + control(t('a') + PAGE + t('b')) + t('end')) + numbered(2, t('Two'))
    ));
    session.deleteRange({ story: 'body', start: at(2, 0), end: at(2, 1) }, SUGGESTER);
    const xml = part(await save(session), 'word/document.xml');
    expect(render(body(xml))).toBe('Onea[br]bendTwo');
    expect(xml.match(/<w:sdtContent>[\s\S]*<\/w:sdtContent>/)![0])
      .toMatch(/<w:del [^>]*w:author="Ada"(?:(?!<\/w:del>).)*<w:br w:type="page"\/>/);
  });

  for (const [resolution, text] of [['accept', 'OneInSdtendTwo'], ['reject', 'OneIngone[br]SdtendTwo']] as const) {
    it(`takes a page break in a control along with its deletion on ${resolution}`, async () => {
      const inner = t('In') + tracked(DEL, dt('gone') + PAGE) + t('Sdt');
      const xml = await resolved(docx(numbered(1, t('One') + control(inner) + t('end')) + numbered(2, t('Two'))), resolution, 'Grace');
      expect(render(body(xml))).toBe(text);
    });
  }

  it('keeps the formatting of a control that holds a page break', async () => {
    const formatted = `<w:r><w:rPr><w:b/></w:rPr><w:t>b</w:t></w:r>`;
    const source = numbered(1, t('One') + inserted(control(t('a') + PAGE + formatted))) + numbered(2, t('Two'));
    const xml = part(await typedInto(docx(source), 'x', '10000001'), 'word/document.xml');
    expect(count(xml, /<w:b\/>/g)).toBe(1);
    expect(count(xml, /<w:br\b[^>]*w:type="page"/g)).toBe(1);
  });

  const MOVE = 'w:author="Mia" w:date="2025-03-04T05:06:07Z"';
  const moved = (inner: string) =>
    numbered(1, `${t('Head')}<w:moveToRangeStart w:id="47" w:name="move1" ${MOVE}/><w:moveTo w:id="48" ${MOVE}>${inner}</w:moveTo>` +
      `<w:moveToRangeEnd w:id="47"/>${t(' tail')}`) +
    numbered(2, `<w:moveFromRangeStart w:id="45" w:name="move1" ${MOVE}/><w:moveFrom w:id="46" ${MOVE}>${dt('PQ')}</w:moveFrom>` +
      `<w:moveFromRangeEnd w:id="45"/>${t('End')}`);

  whenHeld('keeps another author’s deletion inside moved text', async () => {
    const bytes = docx(moved(t('P') + tracked(DEL, dt('gone')) + t('Q')));
    const [engine, projected] = await seededBoth(bytes);
    expect(projected.storySegments('body')).toEqual(engine.storySegments('body'));
    const saved = await typedInto(bytes, 'X', '10000001');
    const xml = part(saved, 'word/document.xml');
    expect(render(body(xml))).toBe('XHeadPgoneQ tailPQEnd');
    expect(xml).toMatch(/<w:moveTo w:id="48"[^>]*>(?:(?!<\/w:moveTo>).)*<w:del w:id="42" w:author="Grace"[^>]*>(?:(?!<\/w:del>).)*gone(?:(?!<\/w:moveTo>).)*<\/w:del>(?:(?!<\/w:moveTo>).)*Q/);
    expect(count(xml, /<w:move(?:To|From)Range(?:Start|End)\b/g)).toBe(4);
    for (const [resolution, text] of [['accept', 'XHeadPQ tailPQEnd'], ['reject', 'XHeadPgoneQ tailPQEnd']] as const) {
      const resolved = part(await resolvedAndSaved(saved, DEL, resolution), 'word/document.xml');
      expect(render(body(resolved))).toBe(text);
      expect(count(resolved, /<w:del\b/g)).toBe(0);
    }
  });

  it('keeps another author’s deletion inside text moved away', async () => {
    const xml = part(await typedAndSaved(docx(paragraph(tracked(MOVE_FROM, dt('P') + tracked(INS, tracked(DEL, dt('gone'))) + dt('Q')))), 'X'), 'word/document.xml');
    expect(render(body(xml))).toBe('XHeadPgoneQ tail');
    expect(xml).toMatch(/<w:ins w:id="41"[^>]*>(?:(?!<\/w:ins>).)*<w:del w:id="42"[^>]*>(?:(?!<\/w:del>).)*gone/);
  });

  it('writes a suggested deletion of moved text inside the move', async () => {
    const session = await opened(docx(moved(t('PQ'))));
    session.deleteRange({ story: 'body', start: at(1, 4), end: at(1, 5) }, SUGGESTER);
    const xml = part(await save(session), 'word/document.xml');
    expect(render(body(xml))).toBe('HeadPQ tailPQEnd');
    expect(xml).toMatch(/<w:moveTo w:id="48"[^>]*><w:del [^>]*w:author="Ada"[^>]*>(?:(?!<\/w:del>).)*P<\/w:delText>/);
  });

  whenHeld('keeps a nested deleted page break inside moved text', async () => {
    const xml = part(await typedInto(docx(moved(t('P') + tracked(DEL, PAGE) + t('Q'))), 'X', '10000001'), 'word/document.xml');
    expect(render(body(xml))).toBe('XHeadP[br]Q tailPQEnd');
    expect(xml).toMatch(/<w:moveTo w:id="48"[^>]*>(?:(?!<\/w:moveTo>).)*<w:del w:id="42"[^>]*><w:r><w:br w:type="page"\/><\/w:r><\/w:del>/);
  });

  const markChange = '<w:rPrChange w:id="14" w:author="Alice"><w:rPr><w:sz w:val="20"/></w:rPr></w:rPrChange>';
  for (const [name, properties] of Object.entries({
    'its formatting': `<w:pPr><w:rPr><w:sz w:val="24"/>${markChange}</w:rPr></w:pPr>`,
    'no other formatting': `<w:pPr><w:jc w:val="center"/><w:rPr>${markChange}</w:rPr></w:pPr>`,
  })) {
    for (const edit of ['type', 'bold', 'split', 'remove break'] as const) {
      it(`keeps the tracked formatting of a paragraph mark with ${name} on ${edit}`, async () => {
        const session = await opened(docx(
          numbered(1, properties + t('Head') + nested + (edit === 'remove break' ? PAGE : '')) + numbered(2, t('Two'))
        ));
        if (edit === 'type') session.insertText({ story: 'body', ...at(1, 0) }, 'X');
        else if (edit === 'bold') session.toggleMark({ story: 'body', start: at(1, 0), end: at(1, 4) }, { type: 'bold' });
        else if (edit === 'split') session.splitParagraph({ story: 'body', ...at(1, 2) });
        else session.deleteRange({ story: 'body', start: at(1, 3), end: at(2, 1) });
        const xml = part(await save(session), 'word/document.xml');
        expect(xml.split(markChange)).toHaveLength(2);
        expect(xml).toMatch(/<\/w:rPrChange><\/w:rPr>(?:<w:pPrChange|<\/w:pPr>)/);
        if (edit === 'bold') expect(xml).toContain('<w:b/>');
      });
    }
  }

  const marked = numbered(3, `<w:pPr><w:rPr><w:sz w:val="24"/>${markChange}</w:rPr></w:pPr>${t('Marked')}`);
  for (const [name, wrap] of Object.entries({
    'a plain': (inner: string) => inner,
    'an inserted': inserted,
    'a deleted': (inner: string) => tracked(DEL, inner),
    'a nested deleted': (inner: string) => inserted(tracked(DEL, inner)),
  })) {
    for (const breaks of [PAGE, COLUMN, PAGE + COLUMN]) {
      const last = numbered(4, t('Four') + wrap(breaks));
      const source = () => docx(numbered(1, t('One')) + numbered(2, t('Two')) + marked + last);
      const kind = breaks === PAGE ? 'page' : breaks === COLUMN ? 'column' : 'page and column';
      const shown = '[br]'.repeat(count(breaks, /<w:br\b/g));

      it(`keeps the other paragraphs on Enter when the last one ends with ${name} ${kind} break`, async () => {
        const session = await opened(source());
        session.splitParagraph({ story: 'body', ...at(1, 1) });
        const { bytes, structureDropped } = await saveYrsDocx(session, { updateModifiedDate: false });
        const xml = part(bytes, 'word/document.xml');
        expect(xml).toContain(markChange);
        expect(lines(xml).map(render)).toEqual(['O', 'ne', 'Two', 'Marked', `Four${shown}`]);
        expect(lines(xml)[4]).toContain(wrap(breaks));
        expect(structureDropped ?? []).toEqual([]);
      });

      (name === 'a nested deleted' ? whenHeld : it)(`keeps ${name} ${kind} break at the end of the last paragraph when that one is split`, async () => {
        const session = await opened(source());
        session.splitParagraph({ story: 'body', ...at(4, 2) });
        const xml = part(await save(session), 'word/document.xml');
        expect(xml).toContain(markChange);
        expect(lines(xml).map(render)).toEqual(['One', 'Two', 'Marked', 'Fo', `ur${shown}`]);
        expect(lines(xml)[4]).toContain(wrap(breaks));
      });
    }
  }

  for (const resolution of ['accept', 'reject'] as const) {
    it(`keeps the other paragraphs on ${resolution} of the deleted break ending the last one`, async () => {
      const others = numbered(1, t('One')) + numbered(2, t('Two')) + marked;
      const xml = await resolved(docx(others + numbered(4, t('Four') + tracked(DEL, dt('gone') + PAGE))), resolution, 'Grace');
      expect(xml).toContain(markChange);
      expect(render(body(xml))).toBe(`OneTwoMarkedFour${resolution === 'reject' ? 'gone[br]' : alone ? '' : '[br]'}`);
      expect(count(xml, /<w:del\b/g)).toBe(0);
    });
  }

  it('keeps the other paragraphs when a paragraph with a control behind a page break is edited', async () => {
    const [first, edited, last] = [
      numbered(1, t('One') + PAGE), numbered(2, t('Two') + control(t('in'))), numbered(4, t('Fo') + t('ur')),
    ];
    const session = await opened(docx(first + edited + marked + last));
    session.insertText({ story: 'body', ...at(2, 0) }, 'X');
    const xml = part(await save(session), 'word/document.xml');
    expect(xml).toContain(markChange);
    expect(lines(xml).map(render)).toEqual(['One[br]', 'XTwoin', 'Marked', 'Four']);
  });

  for (const ending of ['', tracked(DEL, PAGE)]) {
    it(`keeps a page break in a control of a split paragraph when the last one ends with ${ending ? 'a' : 'no'} deleted break`, async () => {
      const last = numbered(4, t('Four') + ending);
      const session = await opened(docx(numbered(1, t('One') + control(t('in') + PAGE + t('side'))) + numbered(2, t('Two')) + marked + last));
      session.splitParagraph({ story: 'body', ...at(1, 1) });
      const xml = part(await save(session), 'word/document.xml');
      expect(xml).toContain(ending ? markChange : marked + last);
      expect(lines(xml).map(render)).toEqual(['O', 'nein[br]side', 'Two', 'Marked', `Four${ending && '[br]'}`]);
    });
  }

  const link = (inner: string) => `<w:hyperlink w:anchor="top">${inner}</w:hyperlink>`;
  const linkText = (xml: string) => (xml.match(/<w:hyperlink\b[\s\S]*?<\/w:hyperlink>/g) ?? []).map(render);
  for (const [name, inner, expected] of [
    ['between its text', t('P') + PAGE + t('Q'), 'P[br]Q'],
    ['before its text', PAGE + t('PQ'), '[br]PQ'],
    ['after its text', t('PQ') + PAGE, 'PQ[br]'],
    ['twice', t('P') + PAGE + COLUMN + t('Q'), 'P[br][br]Q'],
  ] as const) {
    for (const [edited, paraId] of [['its', '10000001'], ['the next', '10000002'], ['another', '10000003']] as const) {
      it(`keeps a page break ${name} in a hyperlink when ${edited} paragraph is edited`, async () => {
        const first = numbered(1, t('Head') + link(inner) + nested + t('end'));
        const bytes = docx(first + numbered(2, t('Two')) + numbered(3, t('Three')));
        const xml = part(await typedInto(bytes, 'x', paraId), 'word/document.xml');
        expect(linkText(xml).join('')).toBe(expected);
        // A deletion the session does not hold goes back behind the letters in front of it, before their break.
        const behind = !alone && edited === 'its' && name === 'after its text';
        expect(render(body(xml)).replace('x', '')).toBe(behind ? 'HeadPQstruck[br]endTwoThree' : `Head${expected}struckendTwoThree`);
        if (paraId !== '10000001') expect(xml).toContain(first);
      });
    }
  }

  it('keeps a page break in a hyperlink inside a tracked insertion', async () => {
    const source = docx(numbered(1, t('Head') + inserted(t('a') + link(t('P') + PAGE + t('Q')) + t('b')) + t('end')) + numbered(2, t('Two')));
    const xml = part(await typedInto(source, 'x', '10000001'), 'word/document.xml');
    expect(linkText(xml).join('')).toBe('P[br]Q');
    expect(render(body(xml))).toBe('xHeadaP[br]QbendTwo');
    expect(xml).toMatch(/<w:ins w:id="12"[^>]*>(?:(?!<\/w:ins>).)*<w:hyperlink\b(?:(?!<\/w:ins>).)*<w:br w:type="page"\/>/);
  });

  whenHeld('writes a break in a control inside one insertion after its deletion is rejected', async () => {
    const source = numbered(1, t('One') + control(inserted(t('L') + tracked(DEL, dt('gone') + PAGE) + t('R')))) + numbered(2, t('Two'));
    const xml = await resolved(docx(source), 'reject', 'Grace');
    const inside = xml.match(/<w:sdtContent>[\s\S]*<\/w:sdtContent>/)![0];
    expect(render(inside)).toBe('Lgone[br]R');
    expect(count(inside, /<w:ins\b/g)).toBe(1);
    expect(count(inside, /<w:del\b/g)).toBe(0);
  });

  for (const edit of ['split heading', 'suggest deletion']) {
    it(edit, async () => {
      const session = await opened(source());
      if (edit === 'split heading') {
        session.splitParagraph({ story: 'body', paraId: '10000001', offset: 5 });
      } else {
        const paraId = '1A2B3C01';
        session.deleteRange({ story: 'body', start: { paraId, offset: 4 }, end: { paraId, offset: 9 } }, SUGGESTER);
      }
      const saved = await save(session);
      const xml = part(saved, 'word/document.xml');
      expect(count(xml, /<w:del\b/g)).toBe(edit === 'split heading' ? 1 : 2);
      expect(trackedContent(xml, INS).content).toBe('added text');
      if (edit === 'suggest deletion') {
        expect(trackedContent(xml, INS).raw).toMatch(/<w:del [^>]*w:author="Ada"[^>]*><w:r[^>]*><w:delText[^>]*>added<\/w:delText><\/w:r><\/w:del>/);
      }
      expect(xml).toMatch(/<w:ins w:id="12" w:author="Alice"[^>]*><w:del w:id="13" w:author="Bob"[^>]*><w:r[^>]*><w:delText[^>]*>struck<\/w:delText><\/w:r><\/w:del><\/w:ins>/);
      if (!alone) return;
      const reopened = await opened(saved);
      expect(reopened.listRevisions().filter(r => r.kind === 'deletion').map(r => r.author).sort())
        .toEqual(edit === 'split heading' ? ['Bob'] : ['Ada', 'Bob']);
    });
  }
});
