import { afterEach, beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseDocx } from '../docx';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { documentToYrs } from './documentToYrs';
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
const SIMPLE_FIELD = `<w:fldSimple w:instr=" PAGE ">${t('1')}</w:fldSimple>`;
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
  const session = await createYrsSession({ clientId: (clientId += 1) });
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

  it('a field and an equation inside a tracked insertion are not yet kept after typing elsewhere in the paragraph', async () => {
    const source = paragraph(tracked(INS, `${t('left')}${SIMPLE_FIELD}${MATH}${t('right')}`));
    const xml = part(await typedAndSaved(docx(source), 'X'), 'word/document.xml');
    expect(render(body(xml))).toBe('XHeadleftright tail');
    expect(trackedContent(xml, INS).content).toBe('leftright');
    expect(count(xml, /<w:fldSimple\b/g)).toBe(0);
    expect(count(xml, /<m:oMath\b/g)).toBe(0);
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

  it('tracks a nested deleted page break with either seeder', async () => {
    const nestedBreak = '<w:ins w:id="12" w:author="Alice"><w:del w:id="13" w:author="Bob"><w:r><w:br w:type="page"/></w:r></w:del></w:ins>';
    const bytes = docx(
      `<w:p w14:paraId="1A2B3C02">${t('A')}${nestedBreak}</w:p>` +
      `<w:p w14:paraId="1A2B3C03">${nestedBreak}${t('B')}</w:p>`
    );
    const engine = await opened(bytes);
    const projected = await createYrsSession({ clientId: (clientId += 1) });
    sessions.push(projected);
    documentToYrs(projected, await parseDocx(bytes.buffer as ArrayBuffer, { preloadFonts: false }));
    for (const session of [engine, projected]) {
      const segments = session.storySegments('body');
      const breaks = segments.filter(item => item.kind === 'embed' && item.embedKind === 'pageBreak');
      expect(breaks).toHaveLength(2);
      for (const entry of breaks) {
        expect(entry.attributes).toMatchObject({ ins: { author: 'Alice' }, del: { author: 'Bob' } });
      }
      const secondPilcrow = segments.find(
        item => item.kind === 'pilcrow' && item.paraId === '1A2B3C03'
      );
      expect(secondPilcrow?.kind === 'pilcrow' && secondPilcrow.properties.pageBreakBeforeRun).toBeUndefined();
    }
  });

  for (const breakType of ['page', 'column'] as const) {
    it(`keeps a nested deleted ${breakType} break inside its deletion on edit and removes it when accepted`, async () => {
      const nestedBreak = `<w:ins w:id="12" w:author="Alice"><w:del w:id="13" w:author="Bob"><w:r><w:br w:type="${breakType}"/></w:r></w:del></w:ins>`;
      const pattern = new RegExp(`<w:br\\b[^>]*w:type="${breakType}"[^>]*\\/>`, 'g');
      const wrappedPattern = new RegExp(
        `<w:ins w:id="12" w:author="Alice"[^>]*><w:del w:id="13" w:author="Bob"[^>]*><w:r[^>]*><w:br w:type="${breakType}"\\/><\\/w:r><\\/w:del><\\/w:ins>`
      );
      const bytes = docx(
        `<w:p w14:paraId="1A2B3C02">${t('A')}${nestedBreak}</w:p>` +
        `<w:p w14:paraId="1A2B3C03">${t('B')}</w:p>`
      );

      const edited = await typedAndSaved(bytes, 'X');
      const editedXml = part(edited, 'word/document.xml');
      expect(count(editedXml, pattern)).toBe(1);
      expect(count(editedXml, /<w:del\b/g)).toBe(1);
      expect(editedXml).toMatch(wrappedPattern);
      const paragraphs = editedXml.match(/<w:p\b[\s\S]*?<\/w:p>/g) ?? [];
      expect(paragraphs).toHaveLength(2);
      expect(paragraphs[0]).toMatch(wrappedPattern);
      expect(paragraphs[1]).not.toMatch(/<w:br\b/);
      expect(render(body(editedXml))).toBe('XA[br]B');

      const reopened = await opened(edited);
      const deletion = reopened.listRevisions().find(r => r.kind === 'deletion' && r.author === 'Bob');
      expect(deletion).toBeDefined();
      reopened.acceptChange({ revisionId: deletion!.revisionId });
      const acceptedAfterEdit = part(await save(reopened), 'word/document.xml');
      expect(count(acceptedAfterEdit, /<w:br\b/g)).toBe(0);
      expect(count(acceptedAfterEdit, /<w:del\b/g)).toBe(0);
      expect(render(body(acceptedAfterEdit))).toBe('XAB');

      const direct = await opened(bytes);
      const directDel = direct.listRevisions().find(r => r.kind === 'deletion' && r.author === 'Bob');
      expect(directDel).toBeDefined();
      direct.acceptChange({ revisionId: directDel!.revisionId });
      const acceptedDirect = part(await save(direct), 'word/document.xml');
      expect(count(acceptedDirect, /<w:br\b/g)).toBe(0);
      expect(count(acceptedDirect, /<w:del\b/g)).toBe(0);
      expect(render(body(acceptedDirect))).toBe('AB');
    });
  }

  it('keeps a leading nested deleted page break inside its deletion on edit and removes it when accepted', async () => {
    const nestedBreak = '<w:ins w:id="12" w:author="Alice"><w:del w:id="13" w:author="Bob"><w:r><w:br w:type="page"/></w:r></w:del></w:ins>';
    const bytes = docx(`<w:p w14:paraId="1A2B3C03">${nestedBreak}${t('B')}</w:p>`);
    const edited = await typedAndSaved(bytes, 'X');
    const editedXml = part(edited, 'word/document.xml');
    expect(count(editedXml, /<w:br\b[^>]*w:type="page"[^>]*\/>/g)).toBe(1);
    expect(count(editedXml, EMPTY_RUN)).toBe(0);
    expect(editedXml).toMatch(/<w:ins w:id="12" w:author="Alice"[^>]*><w:del w:id="13" w:author="Bob"[^>]*><w:r[^>]*>(?:<w:lastRenderedPageBreak\/>)?<w:br w:type="page"\/><\/w:r><\/w:del><\/w:ins>/);
    expect(render(body(editedXml))).toBe('[br]XB');

    const reopened = await opened(edited);
    const deletion = reopened.listRevisions().find(r => r.kind === 'deletion' && r.author === 'Bob');
    expect(deletion).toBeDefined();
    reopened.acceptChange({ revisionId: deletion!.revisionId });
    const accepted = part(await save(reopened), 'word/document.xml');
    expect(count(accepted, /<w:br\b/g)).toBe(0);
    expect(count(accepted, /<w:del\b/g)).toBe(0);
    expect(render(body(accepted))).toBe('XB');
  });

  it('keeps a nested deleted page break surrounded by deleted text and resolves accept/reject cleanly', async () => {
    const inner = `${dt('left')}<w:r><w:br w:type="page"/></w:r>${dt('right')}`;
    const bytes = docx(paragraph(`<w:ins w:id="12" w:author="Alice"><w:del w:id="13" w:author="Bob">${inner}</w:del></w:ins>`));
    const edited = await typedAndSaved(bytes, 'X');
    const editedXml = part(edited, 'word/document.xml');
    expect(count(editedXml, /<w:br\b[^>]*w:type="page"[^>]*\/>/g)).toBe(1);
    expect(count(editedXml, /<w:del\b/g)).toBe(1);
    expect(editedXml).toMatch(/<w:ins w:id="12" w:author="Alice"[^>]*><w:del w:id="13" w:author="Bob"[^>]*><w:r[^>]*><w:delText[^>]*>left<\/w:delText><\/w:r><w:r[^>]*><w:br w:type="page"\/><\/w:r><w:r[^>]*><w:delText[^>]*>right<\/w:delText><\/w:r><\/w:del><\/w:ins>/);

    const forAccept = await opened(edited);
    forAccept.acceptChange({ revisionId: forAccept.listRevisions().find(r => r.kind === 'deletion' && r.author === 'Bob')!.revisionId });
    const acceptedXml = part(await save(forAccept), 'word/document.xml');
    expect(count(acceptedXml, /<w:br\b/g)).toBe(0);
    expect(count(acceptedXml, /<w:del\b/g)).toBe(0);
    expect(render(body(acceptedXml))).toBe('XHead tail');

    const forReject = await opened(edited);
    forReject.rejectChange({ revisionId: forReject.listRevisions().find(r => r.kind === 'deletion' && r.author === 'Bob')!.revisionId });
    const rejectedXml = part(await save(forReject), 'word/document.xml');
    expect(count(rejectedXml, /<w:br\b[^>]*w:type="page"[^>]*\/>/g)).toBe(1);
    expect(count(rejectedXml, /<w:del\b/g)).toBe(0);
    expect(rejectedXml).toMatch(/<w:ins w:id="12" w:author="Alice"[^>]*><w:r[^>]*><w:t[^>]*>left<\/w:t><\/w:r><w:r[^>]*><w:br w:type="page"\/><\/w:r><w:r[^>]*><w:t[^>]*>right<\/w:t><\/w:r><\/w:ins>/);
  });

  for (const order of ['ordinary-first', 'deleted-first'] as const) {
    it(`preserves an ordinary page break beside a nested deleted page break (${order}) on edit and acceptance`, async () => {
      const ordinary = '<w:r><w:br w:type="page"/></w:r>';
      const nestedBreak = '<w:ins w:id="12" w:author="Alice"><w:del w:id="13" w:author="Bob"><w:r><w:br w:type="page"/></w:r></w:del></w:ins>';
      const bodyContent = order === 'ordinary-first'
        ? `${t('A')}${ordinary}${t('B')}${nestedBreak}`
        : `${t('A')}${nestedBreak}${t('B')}${ordinary}${t('C')}`;
      const bytes = docx(
        `<w:p w14:paraId="1A2B3C02">${bodyContent}</w:p>` +
        `<w:p w14:paraId="1A2B3C03">${t('End')}</w:p>`
      );

      const edited = await typedAndSaved(bytes, 'X');
      const editedXml = part(edited, 'word/document.xml');
      expect(count(editedXml, /<w:br\b[^>]*w:type="page"[^>]*\/>/g)).toBe(2);
      expect(count(editedXml, /<w:del\b/g)).toBe(1);
      expect(editedXml).toMatch(/<w:ins w:id="12" w:author="Alice"[^>]*><w:del w:id="13" w:author="Bob"[^>]*><w:r[^>]*><w:br w:type="page"\/><\/w:r><\/w:del><\/w:ins>/);
      const editedParagraphs = editedXml.match(/<w:p\b[\s\S]*?<\/w:p>/g) ?? [];
      expect(editedParagraphs[1]).not.toMatch(/<w:br\b/);
      expect(render(editedParagraphs[0]!)).toBe(order === 'ordinary-first' ? 'XA[br]B[br]' : 'XA[br]B[br]C');

      const reopened = await opened(edited);
      const deletion = reopened.listRevisions().find(r => r.kind === 'deletion' && r.author === 'Bob');
      expect(deletion).toBeDefined();
      reopened.acceptChange({ revisionId: deletion!.revisionId });
      const acceptedXml = part(await save(reopened), 'word/document.xml');
      expect(count(acceptedXml, /<w:br\b[^>]*w:type="page"[^>]*\/>/g)).toBe(1);
      expect(count(acceptedXml, /<w:del\b/g)).toBe(0);
      const acceptedParagraphs = acceptedXml.match(/<w:p\b[\s\S]*?<\/w:p>/g) ?? [];
      expect(acceptedParagraphs[1]).not.toMatch(/<w:br\b/);
      expect(render(acceptedParagraphs[0]!)).toBe(order === 'ordinary-first' ? 'XA[br]B' : 'XAB[br]C');
    });
  }

  it('keeps an ordinary page break in place and keeps a nested deleted page break inside an inlineSdt wrapped until accepted', async () => {
    const nestedBreak = '<w:ins w:id="12" w:author="Alice"><w:del w:id="13" w:author="Bob"><w:r><w:br w:type="page"/></w:r></w:del></w:ins>';
    const control = `<w:sdt><w:sdtPr><w:id w:val="16"/></w:sdtPr><w:sdtContent>${t('In')}${nestedBreak}${t('Sdt')}</w:sdtContent></w:sdt>`;
    const bytes = docx(
      `<w:p w14:paraId="1A2B3C02">${t('A')}<w:r><w:br w:type="page"/></w:r>${t('B')}${control}</w:p>` +
      `<w:p w14:paraId="1A2B3C03">${t('End')}</w:p>`
    );
    const edited = await typedAndSaved(bytes, 'X');
    const editedXml = part(edited, 'word/document.xml');
    expect(count(editedXml, /<w:br\b[^>]*w:type="page"[^>]*\/>/g)).toBe(2);
    expect(count(editedXml, EMPTY_RUN)).toBe(0);
    expect(editedXml).toMatch(/<w:ins w:id="12" w:author="Alice"[^>]*><w:del w:id="13" w:author="Bob"[^>]*><w:r[^>]*><w:br w:type="page"\/><\/w:r><\/w:del><\/w:ins>/);
    const paragraphs = editedXml.match(/<w:p\b[\s\S]*?<\/w:p>/g) ?? [];
    expect(render(paragraphs[0]!)).toBe('XA[br]BIn[br]Sdt');

    const reopened = await opened(edited);
    const deletion = reopened.listRevisions().find(r => r.kind === 'deletion' && r.author === 'Bob');
    expect(deletion).toBeDefined();
    reopened.acceptChange({ revisionId: deletion!.revisionId });
    const acceptedXml = part(await save(reopened), 'word/document.xml');
    expect(count(acceptedXml, /<w:br\b[^>]*w:type="page"[^>]*\/>/g)).toBe(1);
    expect(count(acceptedXml, /<w:del\b/g)).toBe(0);
    const acceptedParagraphs = acceptedXml.match(/<w:p\b[\s\S]*?<\/w:p>/g) ?? [];
    expect(render(acceptedParagraphs[0]!)).toBe('XA[br]BInSdt');
    expect(acceptedParagraphs[1]).not.toMatch(/<w:br\b/);
  });

  it('keeps a nested deleted page break wrapped even when an ambiguous edit falls back to the break embed', async () => {
    const nestedBreak = '<w:ins w:id="12" w:author="Alice"><w:del w:id="13" w:author="Bob"><w:r><w:br w:type="page"/></w:r></w:del></w:ins>';
    const bytes = docx(
      `<w:p w14:paraId="1A2B3C02">${t('A')}${nestedBreak}</w:p>` +
      `<w:p w14:paraId="1A2B3C03">${t('B')}</w:p>`
    );
    const edited = await typedAndSaved(bytes, 'A');
    const editedXml = part(edited, 'word/document.xml');
    expect(count(editedXml, /<w:br\b[^>]*w:type="page"[^>]*\/>/g)).toBe(1);
    expect(count(editedXml, /<w:del\b/g)).toBe(1);
    expect(count(editedXml, EMPTY_RUN)).toBe(0);
    expect(editedXml).toMatch(/<w:ins w:id="12" w:author="Alice"[^>]*><w:del w:id="13" w:author="Bob"[^>]*><w:r[^>]*><w:br w:type="page"\/><\/w:r><\/w:del><\/w:ins>/);

    const reopened = await opened(edited);
    const deletion = reopened.listRevisions().find(r => r.kind === 'deletion' && r.author === 'Bob');
    expect(deletion).toBeDefined();
    reopened.acceptChange({ revisionId: deletion!.revisionId });
    const acceptedXml = part(await save(reopened), 'word/document.xml');
    expect(count(acceptedXml, /<w:br\b/g)).toBe(0);
    expect(count(acceptedXml, /<w:del\b/g)).toBe(0);
    expect(render(body(acceptedXml))).toBe('AAB');
  });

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

        const reopened = await opened(saved);
        for (const { revisionId } of reopened.listRevisions()) {
          if (reopened.listRevisions().some((r) => r.revisionId === revisionId)) {
            reopened.rejectChange({ revisionId });
          }
        }
        const [rejected, after] = part(await save(reopened), 'word/document.xml')
          .match(/<w:p\b[\s\S]*?<\/w:p>/g)!;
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
