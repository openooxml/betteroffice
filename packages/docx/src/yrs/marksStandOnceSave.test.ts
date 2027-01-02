import { afterEach, beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { closeCommandEngines, openCommandEngine, TIMEOUT } from './residentCommandTestSupport';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';

let start: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  await openCommandEngine();
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
  start = await residentWorkerFactory({ transferBuffers: true });
}, 30_000);
afterEach(closeCommandEngines);

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const NAMES = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const line = (content: string) => `<w:p>${content}</w:p>`;
const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const START = '<w:commentRangeStart w:id="5"/>', END = '<w:commentRangeEnd w:id="5"/>', MARK = '<w:r><w:commentReference w:id="5"/></w:r>';
const HIDDEN = line(run('hidden') + END + MARK);

/** A comment from the first line to a cell that lies under a merged one, behind `front`. */
function commented(front = ''): Uint8Array {
  const cell = (content: string, merge = '') => `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/>${merge}</w:tcPr>${content}</w:tc>`;
  const rows = [[cell(line(run('above')), '<w:vMerge w:val="restart"/>'), cell(line(run('a')))], [cell(HIDDEN, '<w:vMerge/>'), cell(line(run('b')))]];
  const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>${rows.map((cells) => `<w:tr>${cells.join('')}</w:tr>`).join('')}</w:tbl>`;
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${TYPE}.document.main+xml"/><Override PartName="/word/comments.xml" ContentType="${TYPE}.comments+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="r1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="r1" Type="${REL}/comments" Target="comments.xml"/></Relationships>`)],
    ['word/comments.xml', toBytes(`<w:comments ${NAMES}><w:comment w:id="5" w:author="Ann" w:date="2026-01-01T00:00:00Z">${line(run('said'))}</w:comment></w:comments>`)],
    ['word/document.xml', toBytes(`<w:document ${NAMES}><w:body>${line(front + START + run('first'))}${table}${line(run('last'))}</w:body></w:document>`)],
  ])));
}

type Session = Pick<YrsSession, 'paragraphs' | 'insertText'>;
const WAYS: Record<string, (bytes: Uint8Array, edit: (session: Session) => void) => Promise<Uint8Array>> = {
  'the library': async (bytes, edit) => {
    const session = await createYrsSession();
    try {
      session.openDocx(bytes.slice(), true);
      edit(session);
      return (await saveYrsDocx(session)).bytes;
    } finally { session.destroy(); }
  },
  'the worker': async (bytes, edit) => {
    const worker = start(9701), client = new DocxSourceWorkerClient(worker);
    try {
      await client.openSource({ bytes: bytes.slice(), collaboration: { clientId: 9701 } });
      const engine = worker.sessions[0]!, comments = structuredClone(engine.partDocument().package.document.comments ?? []);
      expect(comments).toHaveLength(1);
      edit(engine);
      return new Uint8Array((await client.save({ comments })).bytes);
    } finally { client.destroy(); }
  },
};

const at = (session: Session, text: string, story = 'body') => ({ story, paraId: session.paragraphs(story).find((paragraph) => paragraph.text === text)!.paraId });
const type = (text: string, offset = 1) => (session: Session) => void session.insertText({ ...at(session, text), offset }, 'x');
const documentXml = (bytes: Uint8Array) => new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
const marks = (bytes: Uint8Array) => ['RangeStart', 'RangeEnd', 'Reference'].map((name) => documentXml(bytes).split(`<w:comment${name} w:id="5"/>`).length - 1);

describe.each(Object.keys(WAYS))('a comment saved by %s', (way) => {
  test('keeps its one mark, at its end, when its first line is edited', async () => {
    const saved = await WAYS[way]!(commented(), type('first'));
    expect(marks(saved)).toEqual([1, 1, 1]);
    expect(documentXml(saved)).toContain(HIDDEN);
    expect(documentXml(saved)).toContain('fxirst');
    const again = await WAYS[way]!(saved, type('fxirst'));
    expect(marks(again)).toEqual([1, 1, 1]);
    expect(documentXml(again)).toContain(HIDDEN);
  }, TIMEOUT);

  test('has one mark when the whole text is written anew', async () => {
    const saved = await WAYS[way]!(commented('<!-- a note -->'), type('last', 0));
    expect(marks(saved)).toEqual([1, 1, 1]);
    expect(documentXml(saved)).toContain('xlast');
    expect(documentXml(saved).split(START)[1]!.split(END)[0]).toContain('first');
  }, TIMEOUT);
});

test('a comment on two places has one mark and both ranges, also when a line is edited and saved again', async () => {
  const session = await createYrsSession();
  session.openDocx(commented(), true);
  const cell = session.storyIds().find((story) => story !== 'body' && session.paragraphs(story)[0]?.text === 'a')!;
  const range = (story: string, text: string) => {
    const { paraId } = at(session, text, story);
    return { story, start: { paraId, offset: 0 }, end: { paraId, offset: text.length } };
  };
  session.setCommentRanges('5', [range('body', 'last'), range(cell, 'a')]);
  const places = session.resolveComment('5').map(({ story }) => story);
  const saved = (await saveYrsDocx(session)).bytes;
  session.destroy();
  expect(places.sort()).toEqual(['body', cell].sort());
  const visible = (bytes: Uint8Array) => documentXml(bytes).replace(HIDDEN, '');
  const count = (bytes: Uint8Array) => [START, END].map((mark) => visible(bytes).split(mark).length - 1);
  expect([marks(saved)[2], count(saved)]).toEqual([1, [2, 2]]);
  expect(documentXml(saved)).toContain(run('hidden'));
  const again = await WAYS['the library']!(saved, type('last'));
  expect([marks(again)[2], count(again)]).toEqual([1, [2, 2]]);
}, TIMEOUT);

test('a comment added in the same save has its mark beside the one that was there', async () => {
  const saved = await WAYS['the library']!(commented(), (engine) => {
    type('first')(engine);
    const session = engine as YrsSession, { paraId } = at(session, 'last');
    session.addComment([{ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 4 } }], 'Ben', '2026-01-02T00:00:00Z', [{ type: 'paragraph', content: [{ type: 'run', content: [{ type: 'text', text: 'new' }] }] }]);
  });
  const ids = (xml: string, name: string) => [...xml.matchAll(new RegExp(`<w:${name} [^>]*?w:id="(\\d+)"`, 'g'))].map(([, id]) => id!).sort();
  const comments = new TextDecoder().decode(unzipContainer(saved)['word/comments.xml']);
  expect([ids(documentXml(saved), 'commentReference'), ids(comments, 'comment')]).toEqual([['5', '6'], ['5', '6']]);
}, TIMEOUT);
