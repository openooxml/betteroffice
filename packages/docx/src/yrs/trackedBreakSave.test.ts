import { afterEach, beforeAll, beforeEach, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { openedAsSet, readFieldsInChanges } from './fieldsInChanges.support';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const OFFICE_DOC = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const AUTHOR = 'w:author="Grace" w:date="2025-03-04T05:06:07Z"';

const run = (inner: string) => `<w:r>${inner}</w:r>`;
const t = (text: string) => run(`<w:t xml:space="preserve">${text}</w:t>`);
const dt = (text: string) => run(`<w:delText xml:space="preserve">${text}</w:delText>`);
const reference = (id: number) => run(`<w:commentReference w:id="${id}"/>`);
const ins = (inner: string, id = 41) => `<w:ins w:id="${id}" ${AUTHOR}>${inner}</w:ins>`;
const del = (inner: string, id = 42) => `<w:del w:id="${id}" ${AUTHOR}>${inner}</w:del>`;
const PAGE = run('<w:br w:type="page"/>');
const line = (id: string, inner: string, mark?: 'ins' | 'del') =>
  `<w:p w14:paraId="${id}" w14:textId="77777777">${mark ? `<w:pPr><w:rPr><w:${mark} w:id="40" ${AUTHOR}/></w:rPr></w:pPr>` : ''}${inner}</w:p>`;

const FIRST = '1A2B3C01';
const OWN = '1A2B3C02';
const NEXT = '1A2B3C03';

function docx(own: string, mark?: 'ins' | 'del', rest = line(NEXT, t('Next'))): Uint8Array {
  const body = line(FIRST, `<w:commentRangeStart w:id="5"/>${t('First')}<w:commentRangeEnd w:id="5"/><w:commentRangeStart w:id="6"/>`) +
    line(OWN, own, mark) + rest;
  const comment = (id: number) =>
    `<w:comment w:id="${id}" ${AUTHOR} w:initials="G"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:comment>`;
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${OFFICE_DOC}.document.main+xml"/><Override PartName="/word/comments.xml" ContentType="${OFFICE_DOC}.comments+xml"/></Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/comments" Target="comments.xml"/></Relationships>`)],
    ['word/comments.xml', toBytes(`<w:comments xmlns:w="${W}">${comment(5)}${comment(6)}</w:comments>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`)],
  ])));
}

const sessions: YrsSession[] = [];
let clientId = 78400;

async function opened(bytes: Uint8Array): Promise<YrsSession> {
  const session = await createYrsSession({ clientId: (clientId += 1) });
  sessions.push(session);
  session.openDocx(bytes, true);
  return session;
}

/** Someone who joins the document `host` has open. */
async function joined(bytes: Uint8Array, host: YrsSession): Promise<YrsSession> {
  const session = await createYrsSession({ clientId: (clientId += 1) });
  sessions.push(session);
  const parts = session.openDocx(bytes, false);
  session.bootstrapPeerWithProvenance(
    host.encodeState(), host.encodePeerMetadata(), bytes, parts,
    host.encodeEditProvenanceForTransfer(host.encodeState())
  );
  return session;
}

const documentXml = (bytes: Uint8Array): string => new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);

async function savedXml(session: YrsSession): Promise<string> {
  return documentXml((await saveYrsDocx(session, { updateModifiedDate: false })).bytes);
}

/** Every saved line in short: `#` a page break, `i( )` and `d( )` its changes, `@` a comment reference. */
const saved = async (session: YrsSession): Promise<string[]> => lines(await savedXml(session));

function lines(xml: string): string[] {
  return [...xml.matchAll(/<w:p [^>]*>([\s\S]*?)<\/w:p>/g)].map(([, inner]) =>
    [...inner!.replace(/<w:(pPr|rPr)>[\s\S]*?<\/w:\1>/g, '').matchAll(
      /<w:(?:t|delText)\b[^>]*>([^<]*)<|<(w:ins|w:del) |<\/w:(?:ins|del)>|<w:br w:type="page"\/>|<w:commentReference/g
    )].map(([tag, text, opens]) =>
      text ?? (opens ? `${opens.charAt(2)}(` : tag.startsWith('</') ? ')' : tag.startsWith('<w:br') ? '#' : '@')
    ).join(''));
}

const type = (session: YrsSession, paraId: string, text: string, offset = 0) =>
  session.insertText({ story: 'body', paraId, offset }, text);

function resolveAll(session: YrsSession, how: 'acceptChange' | 'rejectChange'): void {
  for (let [next] = session.listRevisions(); next; [next] = session.listRevisions()) {
    session[how]({ revisionId: next.revisionId });
  }
}

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);
afterEach(() => { sessions.splice(0).forEach(session => session.destroy()); });

const NOTED = `<w:commentRangeEnd w:id="6"/>${reference(6)}${PAGE}`;

const LINES: Array<[string, string, 'ins' | 'del' | undefined, string]> = [
  ['a comment reference and a break inserted together', ins(NOTED), 'ins', 'i(@#)'],
  ['a comment reference and a break struck together', del(NOTED), 'del', 'd(@#)'],
  ['a break inserted in front of words', ins(PAGE + t('Own')), 'ins', 'i(#Own)'],
  ['a break struck in front of words', del(PAGE + dt('Own')), undefined, 'd(#Own)'],
  ['a break inserted between words', ins(t('Ow') + PAGE + t('n')), undefined, 'i(Ow#n)'],
];

describe('a page break inside a tracked change', () => {
  for (const [name, own, mark, expected] of LINES) {
    it(`keeps ${name} when another line is edited`, async () => {
      const session = await opened(docx(own, mark));
      type(session, FIRST, 'x');
      const lines = await saved(session);
      expect(lines[1]).toBe(expected);
      expect(lines[2]).toBe('Next');
    });

    it(`does not write ${name} a second time in the next line`, async () => {
      const session = await opened(docx(own, mark));
      type(session, NEXT, 'x');
      const lines = await saved(session);
      expect(lines.join('|').split('#')).toHaveLength(2);
      expect(lines[2]).toBe('xNext');
    });
  }

  it('stays in its change when its own line is edited', async () => {
    const session = await opened(docx(ins(PAGE + t('Own')), 'ins'));
    type(session, OWN, 'x', 3);
    expect((await saved(session))[1]).toBe('i(#Own)x');
  });

  it('stays in its change for someone who joined', async () => {
    const bytes = docx(ins(PAGE + t('Own')), 'ins');
    const session = await joined(bytes, await opened(bytes));
    type(session, OWN, 'x', 3);
    expect((await saved(session))[1]).toBe('i(#Own)x');
  });

  for (const [name, own, how, expected] of [
    ['an insertion that ends with it is accepted', t('Before ') + ins(t('words ') + PAGE) + t('after'), 'acceptChange', 'Before words #after'],
    ['an insertion that begins with it is accepted', t('Before ') + ins(PAGE + t('words ')) + t('after'), 'acceptChange', 'Before #words after'],
    ['a deletion that ends with it is rejected', t('Before ') + del(dt('words ') + PAGE) + t('after'), 'rejectChange', 'Before words #after'],
    ['a deletion that begins with it is rejected', t('Before ') + del(PAGE + dt('words ')) + t('after'), 'rejectChange', 'Before #words after'],
  ] as const) {
    it(`is an ordinary break in its place when ${name}`, async () => {
      const session = await opened(docx(own));
      resolveAll(session, how);
      expect((await saved(session)).slice(1)).toEqual([expected, 'Next']);
      type(session, NEXT, 'x', 5);
      expect((await saved(session)).slice(1)).toEqual([expected, 'Nextx']);
    });
  }

  it('is back in its change after an undo of accepting it', async () => {
    const session = await opened(docx(ins(PAGE + t('Own'))));
    session.beginUndoCapture();
    session.addUndoBoundary();
    resolveAll(session, 'acceptChange');
    expect((await saved(session))[1]).toBe('#Own');
    while (session.canUndo()) session.undo();
    type(session, OWN, 'x', 3);
    expect((await saved(session))[1]).toBe('i(#Own)x');
  });

  it('is not written once its insertion is rejected or its deletion accepted', async () => {
    const inserted = await opened(docx(ins(PAGE + t('Own')) + t(' kept')));
    resolveAll(inserted, 'rejectChange');
    expect((await saved(inserted))[1]).toBe(' kept');
    const struck = await opened(docx(del(PAGE + dt('Own')) + t(' kept')));
    resolveAll(struck, 'acceptChange');
    expect((await saved(struck))[1]).toBe(' kept');
  });

  it('is not taken for one in equal words beside its change', async () => {
    const beside = (first: string) => docx(del(PAGE + dt('ha')) + first + del(dt(' '), 44) + t('ha') + del(dt('!'), 45));
    const kept = await opened(beside(t('ha')));
    resolveAll(kept, 'acceptChange');
    expect((await saved(kept))[1]).toBe('haha');
    const pending = await opened(beside(del(dt('ha'), 43)));
    for (const { revisionId } of pending.listRevisions()) {
      if (revisionId !== '43') pending.acceptChange({ revisionId });
    }
    expect((await saved(pending))[1]).toBe('d(ha)ha');
  });

  it('does not take a page break typed in its place', async () => {
    const session = await opened(docx(ins(t('Ow') + PAGE + t('n'))));
    const at = { paraId: NEXT, offset: 0 };
    session.deleteRange({ story: 'body', start: at, end: { paraId: NEXT, offset: 1 } });
    session.insertPageBreak({ story: 'body', ...at });
    type(session, OWN, 'x', 3);
    type(session, NEXT, 'x', 5);
    expect((await saved(session)).slice(1)).toEqual(['i(Own)x', '#Nextx']);
  });

  it('does not take a page break typed in place of another one in its line', async () => {
    const session = await opened(docx(ins(PAGE + t('Ow')) + t('n') + PAGE + t('er')));
    const at = { paraId: NEXT, offset: 0 };
    session.deleteRange({ story: 'body', start: at, end: { paraId: NEXT, offset: 1 } });
    session.insertPageBreak({ story: 'body', ...at });
    type(session, OWN, 'x', 5);
    type(session, NEXT, 'x', 5);
    expect((await saved(session))[2]).toBe('#Nextx');
  });

  it('does not come back alone when its change was rejected beside it', async () => {
    const session = await opened(docx(ins(PAGE) + t('kept ') + ins(t('Own')), 'ins'));
    for (const { revisionId } of session.listRevisions()) if (revisionId === '41') session.rejectChange({ revisionId });
    expect((await saved(session))[1]).not.toContain('#');
  });

  it('stays between its own letters when words are typed at both ends', async () => {
    const session = await opened(docx(ins(t('A') + PAGE + t('B'))));
    type(session, OWN, 'Apple ');
    type(session, OWN, '.', 8);
    expect((await saved(session)).slice(1)).toEqual(['Apple i(A#B).', 'Next']);
  });

  for (const [name, own, expected] of [
    ['inserted', ins(t('Own') + PAGE), 'i(Own) morei(#)'],
    ['struck', del(dt('Own') + PAGE), 'd(Own) mored(#)'],
  ] as const) {
    it(`stays behind words typed at the end of a line that closes with it, ${name}`, async () => {
      const session = await opened(docx(own));
      type(session, OWN, ' more', 3);
      expect((await saved(session)).slice(1)).toEqual([expected, 'Next']);
    });
  }

  it('stays in front of words typed at the start of a line that opens with it', async () => {
    const session = await opened(docx(ins(PAGE + t('Own'))));
    type(session, OWN, 'More ');
    expect((await saved(session)).slice(1)).toEqual(['i(#)More i(Own)', 'Next']);
  });

  it('is an ordinary break behind its own letter when words are typed between the two', async () => {
    const session = await opened(docx(t('Before ') + ins(t('new') + PAGE) + t(' after')));
    type(session, OWN, 'x', 10);
    expect((await saved(session))[1]).toBe('Before i(new)#x after');
  });

  it('is not struck again between letters whose deletion was rejected', async () => {
    const session = await opened(docx(del(dt('A') + PAGE + dt('BC'))));
    session.rejectChange({ story: 'body', start: { paraId: OWN, offset: 0 }, end: { paraId: OWN, offset: 2 } });
    expect((await saved(session)).slice(1)).toEqual(['A#Bd(C)', 'Next']);
  });

  it('goes alone when its paragraph is joined to one that closes with a break', async () => {
    const session = await opened(docx(ins(t('One') + PAGE + t(' One One')), undefined,
      line(NEXT, t('OK') + PAGE) + line('1A2B3C04', t('Last'))));
    session.deleteRange({ story: 'body', start: { paraId: OWN, offset: 11 }, end: { paraId: NEXT, offset: 1 } });
    type(session, '1A2B3C04', 'x', 5);
    expect((await saved(session)).slice(1)).toEqual(['i(One One One)OK#', 'Lastx']);
  });

  it('stands in front of the next line, which keeps its own, when its own line is deleted', async () => {
    const session = await opened(docx(ins(t('Own') + PAGE), undefined,
      line(NEXT, ins(t('Own')) + PAGE) + line('1A2B3C04', t('Last'))));
    session.deleteRange({ story: 'body', start: { paraId: OWN, offset: 0 }, end: { paraId: NEXT, offset: 0 } });
    type(session, '1A2B3C04', 'x', 5);
    expect((await saved(session)).slice(1)).toEqual(['#i(Own)#', 'Lastx']);
  });

  it('is not struck again behind a symbol when the deletion around it was rejected', async () => {
    const symbol = run('<w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/></w:rPr><w:t>\uf0b7</w:t>');
    const session = await opened(docx(symbol + del(dt('ABCD') + PAGE + dt('E'))));
    session.rejectChange({ story: 'body', start: { paraId: OWN, offset: 4 }, end: { paraId: OWN, offset: 6 } });
    type(session, NEXT, 'x', 5);
    expect((await saved(session)).slice(1)).toEqual(['d(ABC)D#E', 'Nextx']);
  });

  it('does not leave a move without its text', async () => {
    const session = await opened(docx(`<w:moveTo w:id="43" ${AUTHOR}>${PAGE}${t('Own')}</w:moveTo>`));
    type(session, OWN, 'x');
    expect((await savedXml(session)).match(/<w:moveTo /g)).toHaveLength(1);
  });

  it('does not take the place of a page break typed behind it', async () => {
    const session = await opened(docx(ins(t('Ow') + PAGE + t('n'))));
    session.insertPageBreak({ story: 'body', paraId: OWN, offset: 3 });
    const lines = await saved(session);
    expect(lines[1]).toBe('i(Ow#n)');
    expect(lines[2]).toBe('#');
    type(session, FIRST, 'x');
    expect((await saved(session)).join('|').split('#')).toHaveLength(3);
  });
});

(readFieldsInChanges ? describe : describe.skip)('a page break inside a tracked change that holds a field', () => {
  beforeEach(() => readFieldsInChanges!(true));
  afterEach(() => readFieldsInChanges!(false));
  const field = `<w:fldSimple w:instr=" PAGE ">${t('7')}</w:fldSimple>`;

  for (const [own, expected] of [
    [ins(t('Own') + field + PAGE), 'i(Own7#)'], [ins(field + PAGE + t('Own')), 'i(7#Own)'], [ins(t('Own') + PAGE + field), 'i(Own#7)'],
  ] as const) {
    it(`stays in ${expected} when another line is edited`, async () => {
      const session = openedAsSet(await opened(docx(own)));
      type(session, FIRST, 'x');
      expect((await saved(session)).slice(1)).toEqual([expected, 'Next']);
    });
  }

  it('does not take a break of the line in front', async () => {
    const session = openedAsSet(await opened(docx(ins(t('Own') + field + PAGE), undefined, line(NEXT, ins(t('Next') + PAGE)) + line('1A2B3C04', t('Last')))));
    type(session, '1A2B3C04', 'x', 5);
    expect((await saved(session)).slice(1)).toEqual(['i(Own7#)', 'i(Next#)', 'Lastx']);
  });
});

describe('a page break inside a tracked change over several saves of one editor', () => {
  async function inEditor(own: string) {
    const worker = (await residentWorkerFactory({ transferBuffers: true }))(7);
    const client = new DocxSourceWorkerClient(worker);
    await client.openSource({ bytes: docx(own) });
    const engine = worker.sessions.at(-1)!;
    engine.beginUndoCapture();
    engine.addUndoBoundary();
    return {
      client, engine,
      save: async () => lines(documentXml(new Uint8Array((await client.save({ comments: [] })).bytes))),
      resolve(how: 'acceptChange' | 'rejectChange') {
        for (const { revisionId } of engine.geometryReader.listRevisions()) engine[how]({ revisionId });
      },
      undo() { while (engine.canUndo()) engine.undo(); },
    };
  }

  it('does not come back when its insertion is rejected after an accept that was saved and undone', async () => {
    const { client, resolve, save, undo } = await inEditor(ins(t('new') + PAGE) + t(' kept'));
    try {
      resolve('acceptChange');
      expect((await save()).slice(1)).toEqual(['new# kept', 'Next']);
      undo();
      resolve('rejectChange');
      expect((await save()).slice(1)).toEqual([' kept', 'Next']);
    } finally { client.destroy(); }
  });

  it('is in its change again when words typed at its line are saved and undone', async () => {
    const { client, engine, save, undo } = await inEditor(ins(t('Own') + PAGE));
    try {
      engine.insertText({ story: 'body', paraId: OWN, offset: 3 }, ' more');
      expect((await save()).slice(1)).toEqual(['i(Own) morei(#)', 'Next']);
      undo();
      engine.insertText({ story: 'body', paraId: FIRST, offset: 0 }, 'x');
      expect((await save()).slice(1)).toEqual(['i(Own#)', 'Next']);
    } finally { client.destroy(); }
  });
});
