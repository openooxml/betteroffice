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
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/footnotes.xml" ContentType="${OFFICE_DOC}.wordprocessingml.footnotes+xml"/><Override PartName="/word/document.xml" ContentType="${OFFICE_DOC}.wordprocessingml.document.main+xml"/><Override PartName="/word/comments.xml" ContentType="${OFFICE_DOC}.wordprocessingml.comments+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdComments" Type="${R}/comments" Target="comments.xml"/><Relationship Id="rIdFootnotes" Type="${R}/footnotes" Target="footnotes.xml"/><Relationship Id="rIdImage" Type="${R}/image" Target="media/image1.png"/></Relationships>`)],
    ['word/footnotes.xml', toBytes(`<w:footnotes xmlns:w="${W}"><w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>footnote</w:t></w:r></w:p></w:footnote></w:footnotes>`)],
    ['word/media/image1.png', PNG],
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

async function seededBoth(bytes: Uint8Array): Promise<[YrsSession, YrsSession]> {
  const engine = await opened(bytes);
  const projected = await createYrsSession({ clientId: (clientId += 1) });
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
        expect(raw).toMatch(/left(?:(?!<m:oMath|right)[\s\S])*<m:oMath>[\s\S]*<\/m:oMath>(?:(?!right)[\s\S])*right/);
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

  it('a formatting edit is saved and keeps an equation inside a tracked insertion, as beside plain deleted text', async () => {
    for (const deleted of [dt('gone'), link(DEL)]) {
      const session = await opened(docx(paragraph(`${tracked(DEL, deleted)}${tracked(INS, `${t('in')}${MATH}`)}`)));
      const { paraId } = session.paragraphs('body')[0]!;
      session.toggleMark({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 4 } }, { type: 'bold' });
      const xml = part(await save(session), 'word/document.xml');
      expect(xml).toMatch(/<w:b\/><\/w:rPr><w:t\b[^>]*>Head<\/w:t>/);
      expect(trackedContent(xml, DEL).content).toBe(deleted === link(DEL) ? 'link' : 'gone');
      expect(trackedContent(xml, INS).raw).toContain('<m:oMath>');
      expect(count(xml, /<m:oMath\b/g)).toBe(1);
    }
  });

  it('saves the source document part unchanged without an edit', async () => {
    const bytes = docx(around(DEL));
    expect(part(await save(await opened(bytes)), 'word/document.xml')).toBe(part(bytes, 'word/document.xml'));
  });
});

describe('nested deletion in another author’s insertion', () => {
  const heading = `<w:p w14:paraId="10000001"><w:bookmarkStart w:id="1" w:name="_Toc1"/>${t('First heading')}<w:bookmarkEnd w:id="1"/></w:p>`;
  const nested = `<w:ins w:id="12" w:author="Alice"><w:del w:id="13" w:author="Bob">${dt('struck')}</w:del></w:ins>`;
  const source = () => docx(heading + paragraph(tracked(INS, t('added text')) + nested));

  it('keeps both authors with either seeder', async () => {
    const bytes = source();
    const engine = await opened(bytes);
    const projected = await createYrsSession({ clientId: (clientId += 1) });
    sessions.push(projected);
    documentToYrs(projected, await parseDocx(bytes.buffer as ArrayBuffer, { preloadFonts: false }));
    for (const session of [engine, projected]) {
      const segment = session.storySegments('body').find(item => item.kind === 'text' && item.text === 'struck');
      expect(segment?.attributes).toMatchObject({ ins: { author: 'Alice' }, del: { author: 'Bob' } });
    }
  });

  /** The document part once the change of `author` is resolved by the only person who has it open. */
  const resolved = async (bytes: Uint8Array, resolution: 'accept' | 'reject' = 'accept', author = 'Bob'): Promise<string> => {
    readFieldsInChanges?.(true);
    try {
      const session = await opened(bytes);
      const change = session.listRevisions().find(r => r.author === author);
      expect(change).toBeDefined();
      session[`${resolution}Change`]({ revisionId: change!.revisionId });
      return part(await save(session), 'word/document.xml');
    } finally {
      readFieldsInChanges?.(false);
    }
  };
  const nestedBreak = (words = '', breakType = 'page') =>
    nested.replace(dt('struck'), `${words && dt(words)}${run(`<w:br w:type="${breakType}"/>`)}`);
  const wrapped = (words = '', breakType = 'page') => new RegExp(
    `<w:ins w:id="12" w:author="Alice"[^>]*><w:del w:id="13" w:author="Bob"[^>]*>${words && `<w:r[^>]*><w:delText[^>]*>${words}</w:delText></w:r>`}` +
      `<w:r[^>]*>(?:<w:lastRenderedPageBreak/>)?<w:br w:type="${breakType}"/></w:r></w:del></w:ins>`
  );
  const lines = (xml: string) => xml.match(/<w:p\b[\s\S]*?<\/w:p>/g) ?? [];
  const removesBreaks = readFieldsInChanges !== undefined;

  for (const breakType of ['page', 'column']) for (const words of ['', 'gone']) for (const typed of ['X', 'A']) {
    it(`keeps a nested deleted ${breakType} break ${words ? 'behind its text' : 'alone in it'} on typing ${typed} and removes it when accepted`, async () => {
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
      if (!words || !removesBreaks) return;
      for (const [source, text] of [[edited, `${typed}AB`], [bytes, 'AB']] as const) {
        const accepted = await resolved(source);
        expect(count(accepted, /<w:del\b/g)).toBe(0);
        expect(render(body(accepted))).toBe(text);
      }
    });
  }

  for (const words of ['', 'gone']) {
    it(`keeps a leading nested deleted page break ${words ? 'behind its text' : 'alone in it'} on edit`, async () => {
      const edited = await typedAndSaved(docx(`<w:p w14:paraId="1A2B3C03">${nestedBreak(words)}${t('B')}</w:p>`), 'X');
      const xml = part(edited, 'word/document.xml');
      expect(count(xml, /<w:br\b/g)).toBe(1);
      expect(count(xml, EMPTY_RUN)).toBe(0);
      expect(xml).toMatch(wrapped(words));
      expect(render(body(xml))).toBe(words ? `X${words}[br]B` : '[br]XB');
      if (words && removesBreaks) expect(render(body(await resolved(edited)))).toBe('XB');
    });
  }

  if (removesBreaks) it('takes a nested deleted page break along when the insertion around it is rejected', async () => {
    const bytes = docx(`<w:p>${t('A')}${nestedBreak('gone')}</w:p><w:p>${t('B')}</w:p>`);
    expect(render(body(await resolved(bytes, 'reject', 'Alice')))).toBe('AB');
  });

  it('keeps a nested deleted page break surrounded by deleted text and resolves accept/reject cleanly', async () => {
    const inner = `${dt('left')}<w:r><w:br w:type="page"/></w:r>${dt('right')}`;
    const bytes = docx(paragraph(`<w:ins w:id="12" w:author="Alice"><w:del w:id="13" w:author="Bob">${inner}</w:del></w:ins>`));
    const edited = await typedAndSaved(bytes, 'X');
    const editedXml = part(edited, 'word/document.xml');
    expect(count(editedXml, /<w:br\b[^>]*w:type="page"[^>]*\/>/g)).toBe(1);
    expect(count(editedXml, /<w:del\b/g)).toBe(1);
    expect(editedXml).toMatch(/<w:ins w:id="12" w:author="Alice"[^>]*><w:del w:id="13" w:author="Bob"[^>]*><w:r[^>]*><w:delText[^>]*>left<\/w:delText><\/w:r><w:r[^>]*><w:br w:type="page"\/><\/w:r><w:r[^>]*><w:delText[^>]*>right<\/w:delText><\/w:r><\/w:del><\/w:ins>/);

    if (!removesBreaks) return;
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
    it(`preserves an ordinary page break beside a nested deleted page break (${order}) on edit and acceptance`, async () => {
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
        if (!words || !removesBreaks) continue;
        const accepted = await resolved(edited);
        expect(count(accepted, /<w:del\b/g)).toBe(0);
        expect(lines(accepted).map(render)).toEqual([order === 'ordinary-first' ? 'XA[br]B' : 'XAB[br]C', 'End']);
      }
    });
  }

  for (const words of ['', 'gone']) {
    it(`keeps an ordinary page break in place and a nested deleted one ${words ? 'behind its text' : 'alone in it'} inside a control`, async () => {
      const held = `<w:sdt><w:sdtPr><w:id w:val="16"/></w:sdtPr><w:sdtContent>${t('In')}${nestedBreak(words)}${t('Sdt')}</w:sdtContent></w:sdt>`;
      const edited = await typedAndSaved(docx(
        `<w:p w14:paraId="1A2B3C02">${t('A')}${run('<w:br w:type="page"/>')}${t('B')}${held}</w:p>` +
        `<w:p w14:paraId="1A2B3C03">${t('End')}</w:p>`
      ), 'X');
      const xml = part(edited, 'word/document.xml');
      expect(count(xml, EMPTY_RUN)).toBe(0);
      expect(xml.match(/<w:sdtContent>[\s\S]*<\/w:sdtContent>/)![0]).toMatch(wrapped(words));
      expect(lines(xml).map(render)).toEqual([`XA[br]BIn${words}[br]Sdt`, 'End']);
      if (!words || !removesBreaks) return;
      const accepted = await resolved(edited);
      expect(count(accepted, /<w:del\b/g)).toBe(0);
      expect(lines(accepted).map(render)).toEqual(['XA[br]BInSdt', 'End']);
    });
  }

  for (const tag of ['tab', 'br']) {
    it(`keeps a deleted ${tag} with its text until acceptance after reopening`, async () => {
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

    it(`writes a deleted ${name} inside its deletion when its paragraph is edited`, async () => {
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

    it(`keeps a nested deleted page break ${name} when its paragraph is edited`, async () => {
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
      it(`keeps a page break ${name} once when ${edited} paragraph is edited`, async () => {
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

    it(`keeps the place of ${name} column break when the page break before it is removed`, async () => {
      const xml = await saveDeleting([t('One') + wrap(PAGE + COLUMN), t('Two')], at(1, 1), at(2, 1));
      expect(render(body(xml))).toBe('O[br]TwoMarked');
      expect(xml).not.toContain('w:type="page"');
    });

    it(`keeps ${name} page and column break in place when their paragraph is split`, async () => {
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

  it('keeps another author’s deletion inside moved text', async () => {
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

  it('keeps a nested deleted page break inside moved text', async () => {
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
        expect(structureDropped ?? []).toEqual([]);
      });

      it(`keeps ${name} ${kind} break at the end of the last paragraph when that one is split`, async () => {
        const session = await opened(source());
        session.splitParagraph({ story: 'body', ...at(4, 2) });
        const xml = part(await save(session), 'word/document.xml');
        expect(xml).toContain(markChange);
        expect(xml.match(/<w:p\b[\s\S]*?<\/w:p>/g)!.map(render)).toEqual(['One', 'Two', 'Marked', 'Fo', `ur${shown}`]);
      });
    }
  }

  for (const resolution of ['accept', 'reject'] as const) {
    it(`keeps the other paragraphs on ${resolution} of the deleted break ending the last one`, async () => {
      const others = numbered(1, t('One')) + numbered(2, t('Two')) + marked;
      const xml = await resolved(docx(others + numbered(4, t('Four') + tracked(DEL, dt('gone') + PAGE))), resolution, 'Grace');
      expect(xml).toContain(markChange);
      expect(render(body(xml))).toBe(`OneTwoMarkedFour${resolution === 'reject' ? 'gone[br]' : removesBreaks ? '' : '[br]'}`);
      expect(count(xml, /<w:del\b/g)).toBe(0);
    });
  }

  it('keeps the other paragraphs as written when a paragraph with a control behind a page break is edited', async () => {
    const [first, edited, last] = [
      numbered(1, t('One') + PAGE), numbered(2, t('Two') + control(t('in'))), numbered(4, t('Fo') + t('ur')),
    ];
    const session = await opened(docx(first + edited + marked + last));
    session.insertText({ story: 'body', ...at(2, 0) }, 'X');
    const xml = part(await save(session), 'word/document.xml');
    expect(xml).toContain(first);
    expect(xml).toContain(marked + last);
    expect(render(body(xml))).toBe('One[br]XTwoinMarkedFour');
  });

  for (const ending of ['', tracked(DEL, PAGE)]) {
    it(`keeps a page break in a control of a split paragraph when the last one ends with ${ending ? 'a' : 'no'} deleted break`, async () => {
      const last = numbered(4, t('Four') + ending);
      const session = await opened(docx(numbered(1, t('One') + control(t('in') + PAGE + t('side'))) + numbered(2, t('Two')) + marked + last));
      session.splitParagraph({ story: 'body', ...at(1, 1) });
      const xml = part(await save(session), 'word/document.xml');
      expect(xml).toContain(ending ? markChange : marked + last);
      expect(render(body(xml))).toMatch(/^One(?:in\[br\]side|inside\[br\])TwoMarkedFour/);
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
        expect(linkText(xml)).toEqual([expected]);
        expect(render(body(xml)).replace('x', '')).toBe(`Head${expected}struckendTwoThree`);
        if (paraId !== '10000001') expect(xml).toContain(first);
      });
    }
  }

  it('keeps a page break in a hyperlink inside a tracked insertion', async () => {
    const source = docx(numbered(1, t('Head') + inserted(t('a') + link(t('P') + PAGE + t('Q')) + t('b')) + t('end')) + numbered(2, t('Two')));
    const xml = part(await typedInto(source, 'x', '10000001'), 'word/document.xml');
    expect(linkText(xml)).toEqual(['P[br]Q']);
    expect(render(body(xml))).toBe('xHeadaP[br]QbendTwo');
    expect(xml).toMatch(/<w:ins w:id="12"[^>]*>(?:(?!<\/w:ins>).)*<w:hyperlink\b(?:(?!<\/w:ins>).)*<w:br w:type="page"\/>/);
  });

  it('writes a break in a control inside one insertion after its deletion is rejected', async () => {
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
      const reopened = await opened(saved);
      expect(reopened.listRevisions().filter(r => r.kind === 'deletion').map(r => r.author).sort())
        .toEqual(edit === 'split heading' ? ['Bob'] : ['Ada', 'Bob']);
    });
  }
});
