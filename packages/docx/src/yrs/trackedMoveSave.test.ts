import { afterEach, beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseDocx } from '../docx';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { documentToYrs } from './documentToYrs';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const OFFICE_DOC = 'application/vnd.openxmlformats-officedocument';
const STAMP = 'w:author="Alice Editor" w:date="2026-06-01T09:30:00Z"';
const MOVED = 'The indemnity clause relocated by tracked move.';

const MOVE_FROM_START = `<w:moveFromRangeStart w:id="61" ${STAMP} w:name="move1"/>`;
const MOVE_FROM_END = '<w:moveFromRangeEnd w:id="61"/>';
const moveFrom = (id: number, text: string, tag = 't') => `<w:moveFrom w:id="${id}" ${STAMP}><w:r><w:${tag}>${text}</w:${tag}></w:r></w:moveFrom>`;
const MOVE_FROM = `<w:p>${MOVE_FROM_START}${moveFrom(62, MOVED)}${MOVE_FROM_END}</w:p>`;
const BETWEEN = '<w:p><w:r><w:t>Paragraph between the move ends.</w:t></w:r></w:p>';
const MOVE_TO = `<w:p><w:moveToRangeStart w:id="63" ${STAMP} w:name="move1"/><w:moveTo w:id="64" ${STAMP}><w:r><w:t>${MOVED}</w:t></w:r></w:moveTo><w:moveToRangeEnd w:id="63"/></w:p>`;
const EDITED = '<w:p><w:r><w:t>The annual fee covers support.</w:t></w:r></w:p>';
const SECTION = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>';
const EMPTY_MOVE_FROM = `<w:moveFromRangeStart w:id="65" ${STAMP} w:name="empty"/><w:moveFromRangeEnd w:id="65"/>`;

function docx(body: string): Uint8Array {
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${OFFICE_DOC}.wordprocessingml.document.main+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}${SECTION}</w:body></w:document>`)],
  ])));
}

const documentPart = (bytes: Uint8Array) => new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
const count = (xml: string, pattern: RegExp) => xml.match(pattern)?.length ?? 0;

const sessions: YrsSession[] = [];
let clientId = 28940;

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);
afterEach(() => { sessions.splice(0).forEach(session => session.destroy()); });

async function newSession(): Promise<YrsSession> {
  const session = await createYrsSession({ clientId: (clientId += 1) });
  sessions.push(session);
  return session;
}

async function replacedAndSaved(session: YrsSession, text: string, replacement: string): Promise<Uint8Array> {
  const found = session.findText({ text, within: { kind: 'story', story: 'body' }, view: 'accepted' });
  if (!found.ok) throw new Error('search failed');
  expect(found.matches).toHaveLength(1);
  session.applyEdits({
    expectVersion: found.version,
    steps: [{ op: 'replaceText', target: { kind: 'range', ...found.matches[0]!.range }, text: replacement }],
  });
  return (await saveYrsDocx(session, { updateModifiedDate: false })).bytes;
}

function expectMove(bytes: Uint8Array, edited: string): void {
  const xml = documentPart(bytes);
  expect(xml).toContain(edited);
  expect(xml).toContain(MOVE_FROM);
  expect(xml).toContain(BETWEEN);
  expect(xml).toContain(MOVE_TO);
  expect(count(xml, /<w:(ins|del)\b/g)).toBe(0);
}

const REWRITES: Array<[string, string]> = [
  ['when the paragraphs around it are spliced from source', ''],
  ['when the body is rewritten for an XML comment', '<!-- no--te -->'],
  ['when the body is rewritten for a bare ampersand', '<w:p><w:r><w:t>Terms & fees.</w:t></w:r></w:p>'],
  ['beside a paragraph with unpreserved leading space', '<w:p><w:r><w:t> Unpreserved.</w:t></w:r></w:p>'],
];

describe('a tracked move', () => {
  for (const [name, extra] of REWRITES) {
    it(`keeps its move markup and range markers after an edit in another paragraph ${name}`, async () => {
      const session = await newSession();
      session.openDocx(docx(`${EDITED}${extra}${MOVE_FROM}${BETWEEN}${MOVE_TO}`), true);
      const saved = await replacedAndSaved(
        session,
        'The annual fee covers support.',
        'The annual fee covers support and hosting.',
      );
      expectMove(saved, 'The annual fee covers support and hosting.');
    });
  }

  it('keeps its move markup and range markers after reopening, editing and saving again', async () => {
    const firstEdit = 'The annual fee covers support and hosting.';
    const secondEdit = 'The annual fee covers support, hosting and backups.';
    const session = await newSession();
    session.openDocx(docx(`${EDITED}<!-- no--te -->${MOVE_FROM}${BETWEEN}${MOVE_TO}`), true);
    const saved = await replacedAndSaved(session, 'The annual fee covers support.', firstEdit);
    expectMove(saved, firstEdit);

    const reopened = await newSession();
    reopened.openDocx(saved, true);
    const projected = await newSession();
    documentToYrs(projected, await parseDocx(saved.buffer as ArrayBuffer, { preloadFonts: false }));
    const rangeMarks = reopened.resolveRawMarks();
    expect(rangeMarks).toHaveLength(4);
    expect(projected.resolveRawMarks()).toEqual(rangeMarks);
    expectMove(await replacedAndSaved(reopened, firstEdit, secondEdit), secondEdit);
  });

  for (const tag of ['t', 'delText']) {
    it(`writes moved text as w:t after an edit in its paragraph when the source has w:${tag}`, async () => {
      const deleted = `<w:del w:id="66" ${STAMP}><w:r><w:delText>Deleted.</w:delText></w:r></w:del>`;
      const source = `<w:p><w:r><w:t>Start</w:t></w:r>${MOVE_FROM_START}${moveFrom(62, MOVED, tag)}${MOVE_FROM_END}${deleted}</w:p>`;
      const session = await newSession();
      session.openDocx(docx(`${source}${MOVE_TO}`), true);
      const { paraId } = session.paragraphs('body')[0]!;
      session.insertText({ story: 'body', paraId, offset: 2 }, 'X');
      const saved = await saveYrsDocx(session, { updateModifiedDate: false });
      const xml = documentPart(saved.bytes);
      expect(xml).toContain('<w:t>StXart</w:t>');
      expect(xml).toContain(`${MOVE_FROM_START}${moveFrom(62, MOVED)}${MOVE_FROM_END}`);
      expect(xml).toContain(deleted);
      expect(xml).toContain(MOVE_TO);
    });
  }

  for (const seeder of ['Rust', 'TypeScript']) {
    it(`keeps an empty move range in order after typing at its offset (${seeder} seeder)`, async () => {
      const bytes = docx(`<w:p>${EMPTY_MOVE_FROM}</w:p>`);
      const session = await newSession();
      session.openDocx(bytes, seeder === 'Rust');
      if (seeder === 'TypeScript') {
        documentToYrs(session, await parseDocx(bytes.buffer as ArrayBuffer, { preloadFonts: false }));
      }
      const { paraId } = session.paragraphs('body')[0]!;
      session.insertText({ story: 'body', paraId, offset: 0 }, 'Typed into the empty paragraph.');
      expect(session.resolveRawMarks().map(mark => mark.xml).join('')).toBe(EMPTY_MOVE_FROM);
      const xml = documentPart((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
      expect(xml).toContain('Typed into the empty paragraph.');
      expect(xml).toContain(EMPTY_MOVE_FROM);
    });
  }

  for (const [tag, moveId] of [['ins', '64'], ['del', '62']] as const) {
    it(`gives a same-author w:${tag} adjacent to a move its own id and plain stamp`, async () => {
      const session = await newSession();
      const source = tag === 'ins' ? MOVE_TO : MOVE_FROM.replace('<w:p>', '<w:p><w:r><w:t>X</w:t></w:r>');
      session.openDocx(docx(source), true);
      const { paraId } = session.paragraphs('body')[0]!;
      const author = { name: 'Alice Editor', date: '2026-06-01T09:30:00Z' };
      const start = { paraId, offset: 0 };
      const receipt = tag === 'ins'
        ? session.insertText({ story: 'body', ...start }, 'X', author)
        : session.deleteRange({ story: 'body', start, end: { paraId, offset: 1 } }, author);
      expect(receipt.revisionId).not.toBeNull();
      expect(receipt.revisionId).not.toBe(moveId);
      const edited = session.storySegments('body').find(segment => segment.kind === 'text' && segment.text === 'X');
      expect(edited?.attributes[tag]).toMatchObject({ id: receipt.revisionId, author: author.name });
      expect(edited?.attributes[tag]).not.toHaveProperty('isMovePair');
      const xml = documentPart((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
      const savedId = xml.match(new RegExp(`<w:${tag}\\b[^>]*w:id="([^"]+)"`))?.[1];
      expect(savedId).toBeDefined();
      expect(savedId).not.toBe(moveId);
      expect(xml).toContain(`<w:${tag === 'ins' ? 'moveTo' : 'moveFrom'} w:id="${moveId}"`);
    });
  }

  for (const resolution of ['acceptChange', 'rejectChange'] as const) {
    it(`removes both move ranges on ${resolution} and restores them on undo`, async () => {
      const session = await newSession();
      session.openDocx(docx(`${MOVE_FROM}${BETWEEN}${MOVE_TO}<w:p>${EMPTY_MOVE_FROM}</w:p>`), true);
      session.beginUndoCapture();
      const paragraphs = session.paragraphs('body');
      const range = {
        story: 'body',
        start: { paraId: paragraphs[0]!.paraId, offset: 0 },
        end: { paraId: paragraphs[2]!.paraId, offset: MOVED.length },
      };
      expect(session[resolution](range).revisionIds.sort()).toEqual(['62', '64']);
      const xml = documentPart((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
      expect(xml).not.toMatch(/<w:move(?:From|To)(?:Range(?:Start|End))?\b[^>]*w:id="6[1-4]"/);
      expect(xml).toContain(EMPTY_MOVE_FROM);
      expect(xml.split(MOVED)).toHaveLength(2);
      expect(xml.indexOf(MOVED) > xml.indexOf(BETWEEN)).toBe(resolution === 'acceptChange');
      expect(session.undo()).toBe(true);
      const undoneXml = documentPart((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
      expect(undoneXml.match(/<w:moveFrom\b[^>]*>([\s\S]*?)<\/w:moveFrom>/)?.[1]).toContain(MOVED);
      expect(undoneXml.match(/<w:moveTo\b[^>]*>([\s\S]*?)<\/w:moveTo>/)?.[1]).toContain(MOVED);
      expect(undoneXml).toMatch(/<w:move(?:From|To)Range(?:Start|End)\b[^>]*w:id="6[13]"/);
    });
  }

  it('keeps a partly resolved range until its remaining move content is accepted by id', async () => {
    const session = await newSession();
    session.openDocx(docx(`${MOVE_FROM}${MOVE_TO}`), true);
    const { paraId } = session.paragraphs('body')[0]!;
    session.acceptChange({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 1 } });
    expect(session.resolveRawMarks()).toHaveLength(4);
    session.acceptChange({ revisionId: '62' });
    const xml = documentPart((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
    expect(xml).not.toMatch(/<w:moveFromRange(?:Start|End)\b/);
    expect(xml).toContain(MOVE_TO);
  });

  it('removes the moveFrom range on accept by id and keeps the moveFrom inside an inline content control (pinned)', async () => {
    const session = await newSession();
    const control = `<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>${moveFrom(68, 'B')}</w:sdtContent></w:sdt>`;
    const from = `<w:p>${MOVE_FROM_START}${moveFrom(62, 'A')}${control}${MOVE_FROM_END}</w:p>`;
    session.openDocx(docx(`${from}${MOVE_TO.replace(MOVED, 'AB')}`), true);
    session.acceptChange({ revisionId: '62' });

    const xml = documentPart((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
    expect(xml).not.toMatch(/<w:moveFromRange(?:Start|End)\b/);
    const contentXml = xml.match(/<w:sdtContent\b[^>]*>([\s\S]*?)<\/w:sdtContent>/)?.[1];
    expect(contentXml).toMatch(/<w:moveFrom\b[^>]*>[\s\S]*?<w:t\b[^>]*>B<\/w:t>[\s\S]*?<\/w:moveFrom>/);
  });
});
