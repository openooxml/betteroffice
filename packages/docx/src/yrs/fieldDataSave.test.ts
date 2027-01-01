import { afterEach, describe, expect, test } from 'bun:test';
import { SAVE_PATHS, W, W14, documentXml, setupStructuralPackageSaves, structuralFixture } from './structuralSaveTestSupport';
import { attemptSelectiveSave, parseDocx } from '../docx';
import { repackDocxWithWarnings } from '../docx/rezip';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { writeDocumentWithRust } from '../docx/rustSaveFacade';
import { unzipContainer } from '../wasm/opc';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { DirtyProjectionStories, editorSaveStructureDropped, hostSaveMetadata, mergeDocxHostMetadata, saveEditorDocument } from './editorSave';
import { captureSessionSave, createYrsSession, decodeDocxHostJson, saveYrsDocx, writeSessionSave, type YrsSession } from './index';
import { ResidentEngineWorkerClient } from './residentEngineWorkerClient';
import { yrsToDocument } from './yrsToDocument';

const save = setupStructuralPackageSaves();
const owned: YrsSession[] = [];
afterEach(() => {
  for (const session of owned.splice(0)) session.destroy();
});

const run = (xml: string) => `<w:r>${xml}</w:r>`;
const text = (value: string) => run(`<w:t xml:space="preserve">${value}</w:t>`);
const mark = (kind: string, data = '') =>
  run(data ? `<w:fldChar w:fldCharType="${kind}">${data}</w:fldChar>` : `<w:fldChar w:fldCharType="${kind}"/>`);
const code = (value: string) => run(`<w:instrText xml:space="preserve"> ${value} </w:instrText>`);
const data = (first: string, end = '\r\n') =>
  `<w:fldData xml:space="preserve">${btoa(first)}${end}QkJCQkJC${end}</w:fldData>`;
const citation = (shown: string, held: string) =>
  mark('begin', held) + code('ADDIN EN.CITE') + mark('begin', held) + code('ADDIN EN.CITE.DATA') + mark('end') +
  mark('separate') + text(shown) + mark('end');

const root = `<w:document xmlns:w="${W}" xmlns:w14="${W14}">`;

function documentOf(ids: boolean, ...paragraphs: string[]): Uint8Array {
  const parts = unzipContainer(structuralFixture(root));
  const id = (index: number) => ids ? ` w14:paraId="0000000${index + 1}"` : '';
  parts['word/document.xml'] = toBytes(
    `${root}<w:body>${paragraphs.map((content, index) => `<w:p${id(index)}>${content}</w:p>`).join('')}</w:body></w:document>`
  );
  return new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(parts))));
}

const held = (xml: string) => [...xml.matchAll(/<w:fldData[^>]*>([^<]*)</g)].map((match) => match[1]!);
const read = (field: string) => held(field).map((value) => value.replaceAll('\r\n', '\n'));
const [DOE, ROE, POE] = [data('doe'), data('roe'), data('poe')];

async function open(source: Uint8Array): Promise<YrsSession> {
  const session = await createYrsSession();
  owned.push(session);
  session.openDocx(source, true);
  return session;
}

const typeIn = (start: string, letter = 'X') => (engine: unknown) => {
  const session = engine as YrsSession;
  const { paraId } = session.paragraphs('body').find((paragraph) => paragraph.text.startsWith(start))!;
  session.insertText({ story: 'body', paraId, offset: 1 }, letter);
};

/** What an editor hands over when it saves `session`. */
function projected(session: YrsSession) {
  const dirty = new DirtyProjectionStories(), base = session.materializeDocx()!;
  for (const story of session.storyIds()) dirty.add(story);
  return yrsToDocument(session, mergeDocxHostMetadata(base, base), dirty.projectionOptions());
}

const named = (dropped: ReturnType<typeof editorSaveStructureDropped>) =>
  (dropped ?? []).filter((part) => part.dropped.includes('w:fldData')).map(({ part }) => part);

for (const ids of [true, false]) {
  describe(`field data of citations in a document ${ids ? 'with' : 'without'} paragraph IDs`, () => {
    const source = documentOf(
      ids,
      text('Plain paragraph.'),
      text('Another one.'),
      text('One ') + citation('(Doe, 2020)', DOE) + text(' and ') + citation('(Roe, 2021)', ROE) + text('.'),
      text('Two ') + citation('(Poe, 2022)', POE),
      text('Last paragraph.')
    );
    const all = [DOE, DOE, ROE, ROE, POE, POE].flatMap(read);

    for (const path of SAVE_PATHS) {
      test(`stays when a letter is typed in another paragraph, ${path}`, async () => {
        const saved = documentXml(await save(path, source, typeIn('Plain')));
        expect(saved).toContain('PXlain');
        expect(held(saved)).toEqual(all);
      });
    }

    test('stays when only the page margins change', async () => {
      const session = await open(source);
      session.setSectionProperties('final', { margins: { left: 1800 } });
      const saved = documentXml((await saveYrsDocx(session)).bytes);
      expect(saved).toContain('w:left="1800"');
      expect(read(saved)).toEqual(all);
    });

    test('stays with an edit of its own paragraph', async () => {
      const session = await open(source);
      typeIn('One')(session);
      const { bytes, structureDropped } = await saveYrsDocx(session);
      expect(read(documentXml(bytes))).toEqual(all);
      expect(structureDropped?.some(({ dropped }) => dropped.includes('w:fldData')) ?? false).toBe(false);
    });

    test('stays through further saves of the same session, and after an undo', async () => {
      const session = await open(source);
      typeIn('Plain')(session);
      expect(held(documentXml((await saveYrsDocx(session)).bytes))).toEqual(all);
      typeIn('Another')(session);
      expect(held(documentXml((await saveYrsDocx(session)).bytes))).toEqual(all);
      // Without any edit left the opened file is saved as it was, line ends included.
      expect(session.undo()).toBe(true);
      expect(read(documentXml((await saveYrsDocx(session)).bytes))).toEqual(all);
    });

    test('no longer makes the next save write every paragraph', async () => {
      const session = await open(source);
      typeIn('Plain')(session);
      const once = await saveYrsDocx(session);
      const again = await open(once.bytes);
      typeIn('Last', 'Y')(again);
      const twice = documentXml((await saveYrsDocx(again)).bytes);
      expect(twice.replace('LYast', 'Last')).toBe(documentXml(once.bytes));
    });

    test('stays for the one who opened the file, and is alike for everyone who joined', async () => {
      const opener = await open(source);
      const join = async () => {
        const session = await createYrsSession();
        owned.push(session);
        session.openDocx(source, false);
        session.loadState(opener.encodeStateAsUpdate());
        return session;
      };
      const early = await join();
      typeIn('One')(early);
      typeIn('Last')(early);
      opener.applyUpdate(early.encodeStateAsUpdate(opener.encodeStateVector()));
      const [first, ...others] = await Promise.all([opener, early, await join()].map((session) => saveYrsDocx(session)));
      expect(read(documentXml(first!.bytes))).toEqual(all);
      for (const other of others) {
        expect(documentXml(other.bytes)).toBe(documentXml(others[0]!.bytes));
        expect(held(documentXml(other.bytes))).toEqual([POE, POE].flatMap(read));
        expect(JSON.stringify(other.structureDropped)).toContain('w:fldData');
      }
    });

    test('is not named when somebody deletes the citation', async () => {
      const session = await open(source);
      const { paraId } = session.paragraphs('body').find((paragraph) => paragraph.text.startsWith('Two'))!;
      session.deleteRange({ story: 'body', start: { paraId, offset: 4 }, end: { paraId, offset: 5 } });
      const { bytes, structureDropped } = await saveYrsDocx(session);
      expect(held(documentXml(bytes))).toEqual([DOE, DOE, ROE, ROE].flatMap(read));
      expect(structureDropped?.some(({ dropped }) => dropped.includes('w:fldData')) ?? false).toBe(false);
    });
  });
}

describe('field data through the saves of one editor, each over the file it wrote before', () => {
  const [lines, header] = [
    [
      text('Plain paragraph.'), text('Above.'), text('One ') + citation('(1)', DOE),
      text('Between.'), text('Two ') + citation('(2)', ROE), text('Last.'),
    ],
    `<w:hdr xmlns:w="${W}" xmlns:w14="${W14}"><w:p w14:paraId="00000021">${citation('(3)', POE)}</w:p></w:hdr>`,
  ];
  function source(ids = true): Uint8Array {
    const parts = unzipContainer(documentOf(ids, ...lines)), names = 'http://schemas.openxmlformats.org';
    const add = (path: string, end: string, xml: string) =>
      (parts[path] = toBytes(new TextDecoder().decode(parts[path]).replace(end, `${xml}${end}`)));
    add('[Content_Types].xml', '</Types>', '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>');
    add('word/document.xml', '</w:body>', '<w:sectPr><w:headerReference w:type="default" r:id="h"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>');
    parts['word/document.xml'] = toBytes(new TextDecoder().decode(parts['word/document.xml']).replace('<w:document ', `<w:document xmlns:r="${names}/officeDocument/2006/relationships" `));
    parts['word/_rels/document.xml.rels'] = toBytes(`<Relationships xmlns="${names}/package/2006/relationships"><Relationship Id="h" Type="${names}/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>`);
    parts['word/header1.xml'] = toBytes(header!);
    return new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(parts))));
  }

  /** Saves `session` as an editor does, and reads the data in the text and in the header. */
  function editorOf(session: YrsSession) {
    let last: ArrayBuffer | undefined;
    return async (change = (file: ArrayBuffer) => file) => {
      const document = projected(session);
      last = await saveEditorDocument(session, last ? { ...document, originalBuffer: change(last) } : document, []);
      return { data: dataIn(last), lost: named(editorSaveStructureDropped(session)) };
    };
  }
  const dataIn = (file: ArrayBuffer) => {
    const parts = unzipContainer(new Uint8Array(file));
    return ['word/document.xml', 'word/header1.xml'].map((part) => read(new TextDecoder().decode(parts[part])));
  };
  const margin = (session: YrsSession, left: number) => session.setSectionProperties('final', { margins: { left } });
  const [doe, roe, poe] = [DOE, ROE, POE].map((data) => [data, data].flatMap(read));

  test('stays with a letter, then new margins, then the old ones', async () => {
    const session = await open(source()), save = editorOf(session);
    typeIn('Plain')(session);
    expect(await save()).toEqual({ data: [[...doe!, ...roe!], poe!], lost: [] });
    for (const left of [1800, 1440, 1800]) {
      margin(session, left);
      expect(await save()).toEqual({ data: [[...doe!, ...roe!], poe!], lost: [] });
    }
  });

  test('stays in its own paragraph when the paragraphs have moved in the file', async () => {
    const session = await open(source()), save = editorOf(session);
    const { paraId } = session.paragraphs('body')[0]!;
    session.splitParagraph({ story: 'body', paraId, offset: 5 });
    session.splitParagraph({ story: 'body', paraId, offset: 2 });
    margin(session, 1800);
    await save();
    margin(session, 1440);
    expect(await save()).toEqual({ data: [[...doe!, ...roe!], poe!], lost: [] });
    // Its place in the source is that of the first citation in the file written now.
    typeIn('Two')(session);
    expect(await save()).toEqual({ data: [[...doe!, ...roe!], poe!], lost: [] });
  });

  test('stays through the saves of the document worker', async () => {
    const bytes = source(), worker = (await residentWorkerFactory())(412), client = new ResidentEngineWorkerClient(worker);
    try {
      const { hostJson } = await client.open(bytes);
      const host = hostSaveMetadata(decodeDocxHostJson(hostJson, bytes).document), resident = worker.sessions[0]!;
      const edit = async (change: (session: YrsSession) => void) => {
        const peer = await createYrsSession();
        owned.push(peer);
        peer.openDocx(bytes.slice(), false);
        peer.loadState(resident.encodeStateAsUpdate());
        change(peer);
        resident.applyUpdate(peer.encodeStateAsUpdate());
        return dataIn((await client.save({ comments: [], host })).bytes);
      };
      expect(await edit(typeIn('Plain'))).toEqual([[...doe!, ...roe!], poe!]);
      for (const left of [1800, 1440, 1800, 1440]) {
        expect(await edit((session) => margin(session, left))).toEqual([[...doe!, ...roe!], poe!]);
      }
    } finally {
      client.destroy();
    }
  });

  test('stays when the file it wrote comes back as a copy, or another one does', async () => {
    const other = unzipContainer(source());
    other['word/document.xml'] = toBytes(new TextDecoder().decode(other['word/document.xml']).replaceAll(DOE, POE));
    const foreign = rezipPartsToArrayBuffer(new Map(Object.entries(other)));
    for (const change of [(file: ArrayBuffer) => file.slice(0), () => foreign]) {
      const session = await open(source()), save = editorOf(session);
      margin(session, 1800);
      await save();
      margin(session, 1440);
      const { data } = await save(change);
      expect(data[0]!.slice(0, 2)).toEqual([...doe!]);
    }
  });

  test('stays in an edited paragraph with an ID in single quotes', async () => {
    const parts = unzipContainer(source());
    parts['word/document.xml'] = toBytes(new TextDecoder().decode(parts['word/document.xml']).replace(/w14:paraId="(\w+)"/g, "w14:paraId='$1'"));
    const session = await open(new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(parts))))), save = editorOf(session);
    session.splitParagraph({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 5 });
    margin(session, 1800);
    await save();
    margin(session, 1440);
    const { paraId } = session.paragraphs('body').find((paragraph) => paragraph.text.startsWith('One'))!;
    session.insertLineBreak({ story: 'body', paraId, offset: 4 });
    expect(await save()).toEqual({ data: [[...doe!, ...roe!], poe!], lost: [] });
  });

  test('stays when the file it wrote has no paragraph IDs to find it by, and is named all the same', async () => {
    const session = await open(source(false)), save = editorOf(session);
    margin(session, 1800);
    expect((await save()).data[0]).toEqual([...doe!, ...roe!]);
    margin(session, 1440);
    expect(await save()).toEqual({ data: [[...doe!, ...roe!], poe!], lost: ['word/document.xml'] });
  });
});

describe('a save that does not know what was edited', () => {
  const lines = (first: string, held: string) => [
    text(first), text('Between.'), text('One ') + citation('(1)', held), text('Last paragraph.'),
  ];
  const source = documentOf(true, ...lines('Plain paragraph.', DOE)).slice().buffer;

  /** The document with two lines of another one, whose citation shows the same and is not the same. */
  async function replaced() {
    const [document, other] = await Promise.all(
      [source, documentOf(true, ...lines('Another paragraph.', ROE)).slice().buffer].map((bytes) => parseDocx(bytes, { preloadFonts: false }))
    );
    document!.package.document.content.splice(0, 3, ...other!.package.document.content.slice(0, 3));
    return document!;
  }

  test('puts no data back when its plan names nothing', async () => {
    const plan = { assignments: [], patchedParts: [] };
    const { buffer } = await writeDocumentWithRust(
      await replaced(), source, { updateModifiedDate: false }, undefined, undefined, plan
    );
    expect(documentXml(new Uint8Array(buffer))).toContain('(1)');
    expect(held(documentXml(new Uint8Array(buffer)))).toEqual([]);
  });

  test('puts its own data, not that of the file an editor saves it over', async () => {
    const session = await open(new Uint8Array(source));
    typeIn('Plain')(session);
    const document = projected(session);
    const other = documentOf(true, ...lines('Plain paragraph.', ROE)).slice().buffer;
    const saved = documentXml(new Uint8Array(await saveEditorDocument(session, { ...document, originalBuffer: other }, [])));
    expect(saved).toContain('PXlain');
    expect(held(saved)).toEqual([DOE, DOE].flatMap(read));
    expect(named(editorSaveStructureDropped(session))).toEqual([]);
    const direct = await writeSessionSave(session, document, captureSessionSave(session), other, {}, () => false);
    expect(documentXml(direct.bytes)).toContain('PXlain');
    expect(held(documentXml(direct.bytes))).toEqual([DOE, DOE].flatMap(read));
    expect(named(direct.structureDropped)).toEqual([]);
  });

  test('says nothing about the data of a comment, which an application hands over', async () => {
    const parts = unzipContainer(new Uint8Array(source)), names = 'http://schemas.openxmlformats.org';
    const part = 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml';
    const add = (path: string, end: string, xml: string) =>
      (parts[path] = toBytes(new TextDecoder().decode(parts[path]).replace(end, `${xml}${end}`)));
    add('[Content_Types].xml', '</Types>', `<Override PartName="/word/comments.xml" ContentType="${part}"/>`);
    add('word/document.xml', '</w:body>', `<w:p w14:paraId="00000009"><w:commentRangeStart w:id="5"/>${text('Marked')}<w:commentRangeEnd w:id="5"/>${run('<w:commentReference w:id="5"/>')}</w:p>`);
    parts['word/_rels/document.xml.rels'] = toBytes(`<Relationships xmlns="${names}/package/2006/relationships"><Relationship Id="c" Type="${names}/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>`);
    parts['word/comments.xml'] = toBytes(`<w:comments xmlns:w="${W}" xmlns:w14="${W14}"><w:comment w:id="5" w:author="Lin" w:date="2025-03-04T05:06:07Z"><w:p w14:paraId="00000021">${citation('(1)', DOE)}</w:p><w:p w14:paraId="00000022">${text('More.')}</w:p></w:comment></w:comments>`);
    const session = await open(new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(parts)))));
    const document = projected(session), comments = structuredClone(document.package.document.comments!);
    comments[0]!.content.pop();
    await saveEditorDocument(session, document, comments);
    expect(named(editorSaveStructureDropped(session))).toEqual([]);
  });

  test('puts no data back when it is told which paragraph changed', async () => {
    const saved = await attemptSelectiveSave(await replaced(), source, {
      changedParaIds: new Set(['00000001', '00000003']), structuralChange: false, hasUntrackedChanges: false,
    });
    expect(documentXml(new Uint8Array(saved!))).toContain('(1)');
    expect(held(documentXml(new Uint8Array(saved!)))).toEqual([]);
  });

  test('puts no data back when it writes the model of an application', async () => {
    const saves = [
      await repackDocxWithWarnings(await replaced(), { updateModifiedDate: false }),
      await writeDocumentWithRust(await replaced(), source, { updateModifiedDate: false }),
    ];
    for (const { buffer } of saves) {
      expect(documentXml(new Uint8Array(buffer))).toContain('(1)');
      expect(held(documentXml(new Uint8Array(buffer)))).toEqual([]);
    }
  });
});

// Every line that can stay is kept as written: with Windows line ends the text is written whole.
describe('two citations that read the same and hold other data', () => {
  const [DOE, ROE, POE] = [data('doe', '\n'), data('roe', '\n'), data('poe', '\n')];
  const simple = (shown: string, held: string) => `<w:fldSimple w:instr=" ADDIN EN.CITE ">${held}${text(shown)}</w:fldSimple>`;
  const complex = (shown: string, held: string) =>
    mark('begin', held) + code('ADDIN EN.CITE') + mark('separate') + text(shown) + mark('end');
  const at = (session: YrsSession, index: number) => ({ paraId: session.paragraphs('body').at(index)!.paraId, offset: 0 });
  for (const [form, cite] of Object.entries({ simple, complex })) for (const ids of [true, false]) for (const suggested of [false, true]) for (const typed of [false, true]) {
    if (form === 'complex' && !typed) continue;
    test(`the ${form} one left ${suggested ? 'keeps its data, the deletion of the other accepted' : 'does not get the data of the one deleted by hand'}, ${typed ? 'a letter typed elsewhere, ' : ''}${ids ? 'with' : 'without'} paragraph IDs`, async () => {
      const session = await open(documentOf(ids, text('First'), cite('(1)', DOE), cite('(1)', ROE), text('Last')));
      const range = { story: 'body', start: at(session, 1), end: at(session, 2) };
      session.deleteRange(range, suggested ? { name: 'Bo', date: '2026-02-02T00:00:00Z' } : undefined);
      for (let [change] = session.listRevisions(); change; [change] = session.listRevisions()) session.acceptChange({ revisionId: change.revisionId });
      if (typed) typeIn('Last')(session);
      const saved = await saveYrsDocx(session, { updateModifiedDate: false });
      const xml = documentXml(new Uint8Array(saved.bytes));
      expect(xml.split('>(1)<')).toHaveLength(2);
      expect(read(DOE)).toHaveLength(1);
      expect(held(xml).map((value) => value.replaceAll('\r\n', '\n'))).not.toContain(read(DOE)[0]);
      // An accepted suggestion leaves the second line as it was. By hand its words go to the first.
      if (suggested) expect(read(xml)).toEqual(read(ROE));
      else if (!held(xml).length) expect(JSON.stringify(saved.structureDropped)).toContain('w:fldData');
      expect(xml.replace(/<[^>]*>/g, '')).toMatch(typed ? /First.*LXast/s : /First.*Last/s);
    });
  }
  for (const [form, cite] of Object.entries({ simple, complex })) for (const typed of [false, true]) {
    if (form === 'complex' && !typed) continue;
    test(`the first ${form} one does not get the data of the second, whose line was joined to it by a suggestion${typed ? ', a letter typed elsewhere' : ''}`, async () => {
      const session = await open(documentOf(true, text('First'), cite('(1)', DOE), cite('(1)', ROE), text('Last')));
      const [first, second] = session.paragraphSpans('body').slice(1, 3).map(({ paraId, length }) => ({ paraId, offset: length }));
      session.deleteRange({ story: 'body', start: first!, end: second! }, { name: 'Bo', date: '2026-02-02T00:00:00Z' });
      for (let [change] = session.listRevisions(); change; [change] = session.listRevisions()) session.acceptChange({ revisionId: change.revisionId });
      if (typed) typeIn('Last')(session);
      const saved = await saveYrsDocx(session, { updateModifiedDate: false });
      const xml = documentXml(new Uint8Array(saved.bytes));
      expect(xml.split('>(1)<')).toHaveLength(2);
      expect(held(xml).map((value) => value.replaceAll('\r\n', '\n'))).not.toContain(read(ROE)[0]);
      if (!held(xml).length) expect(JSON.stringify(saved.structureDropped)).toContain('w:fldData');
    });
  }
  for (const [form, cite] of Object.entries({ simple, complex })) for (const ids of [true, false]) for (const typed of [false, true]) {
    if (form === 'complex' && !typed) continue;
    test(`the first ${form} one keeps its data when the second goes with the line end before it${typed ? ', a letter typed elsewhere' : ''}, ${ids ? 'with' : 'without'} IDs`, async () => {
      const session = await open(documentOf(ids, text('First'), cite('(1)', DOE), cite('(1)', ROE), text('Last')));
      const [first, second] = session.paragraphSpans('body').slice(1, 3).map(({ paraId, length }) => ({ paraId, offset: length }));
      session.deleteRange({ story: 'body', start: first!, end: second! });
      if (typed) typeIn('Last')(session);
      const xml = documentXml(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
      expect(xml.split('>(1)<')).toHaveLength(2);
      expect(read(xml)).toEqual(read(DOE));
    });
  }
  const words = (session: YrsSession, start: string) => session.paragraphs('body').find((paragraph) => paragraph.text.startsWith(start))!.paraId;
  const typing: Record<string, (session: YrsSession) => void> = {
    'a letter at its start': (session) => session.insertText({ story: 'body', paraId: words(session, 'Also'), offset: 0 }, 'X'),
    'a letter in its middle': (session) => session.insertText({ story: 'body', paraId: words(session, 'Also'), offset: 2 }, 'X'),
    'a letter at its end': (session) => session.insertText({ story: 'body', paraId: words(session, 'Also'), offset: 14 }, 'X'),
    'a letter deleted and undone': (session) => {
      const paraId = words(session, 'Also');
      session.addUndoBoundary();
      session.deleteRange({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 1 } });
      session.addUndoBoundary();
      session.undo();
    },
  };
  for (const [form, cite] of Object.entries({ simple, complex })) for (const [what, type] of Object.entries(typing)) for (const first of [true, false]) {
    if (form === 'complex' && what.includes('undone')) continue;
    test(`the line that stays keeps the data of its ${form} one with ${what}, ${first ? 'then' : 'after'} the like one before it ${first ? 'goes' : 'went'}`, async () => {
      const session = await open(documentOf(true, text('Shown by ') + cite('(1)', DOE), text('Also in ') + cite('(1)', ROE) + text(' too.'), text('Last')));
      if (first) type(session);
      // An accepted suggestion leaves the second line its ID.
      const stays = words(session, first && what === 'a letter at its start' ? 'XAlso' : 'A');
      session.deleteRange({ story: 'body', start: at(session, 0), end: at(session, 1) }, { name: 'Bo', date: '2026-02-02T00:00:00Z' });
      for (let [change] = session.listRevisions(); change; [change] = session.listRevisions()) session.acceptChange({ revisionId: change.revisionId });
      expect(session.paragraphs('body')[0]!.paraId).toBe(stays);
      if (!first) type(session);
      const xml = documentXml(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
      expect(read(xml)).toEqual(read(ROE));
    });
  }
  // The first place of a line behind a table is the table.
  const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p>${text('Cell')}</w:p></w:tc></w:tr></w:tbl>`;
  for (const [form, cite] of Object.entries({ simple, complex })) for (const upper of [true, false]) {
    if (upper && form === 'simple') continue;
    test(`behind a table the ${form} one left keeps its own data when the one ${upper ? 'before' : 'behind'} it goes`, async () => {
      const parts = unzipContainer(documentOf(true, text('Shown by ') + cite('(1)', DOE), text('Also in ') + cite('(1)', ROE), text('Last')));
      parts['word/document.xml'] = toBytes(new TextDecoder().decode(parts['word/document.xml']!).replace('<w:body>', `<w:body>${table}`));
      const session = await open(new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(parts)))));
      const [first, second] = session.paragraphs('body');
      const [firstEnd, secondEnd] = session.paragraphSpans('body').map(({ length }) => length);
      session.deleteRange(upper
        ? { story: 'body', start: { paraId: first!.paraId, offset: 1 }, end: { paraId: second!.paraId, offset: 0 } }
        : { story: 'body', start: { paraId: first!.paraId, offset: firstEnd! }, end: { paraId: second!.paraId, offset: secondEnd! } });
      typeIn('Last')(session);
      const xml = documentXml(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
      expect(xml.split('>(1)<')).toHaveLength(2);
      expect(read(xml)).toEqual(read(upper ? ROE : DOE));
    });
    test(`a guest who comes late saves the ${form} one left ${upper ? 'without the data of the one deleted before it' : 'with its data when the one behind it is gone'}`, async () => {
      const source = documentOf(true, text('Shown by ') + cite('(1)', DOE), text('Also in ') + cite('(1)', ROE), text('Last'));
      const opener = await open(source);
      const [first, second] = opener.paragraphs('body');
      const [firstEnd, secondEnd] = opener.paragraphSpans('body').map(({ length }) => length);
      opener.deleteRange(upper
        ? { story: 'body', start: { paraId: first!.paraId, offset: 0 }, end: { paraId: second!.paraId, offset: 0 } }
        : { story: 'body', start: { paraId: first!.paraId, offset: firstEnd! }, end: { paraId: second!.paraId, offset: secondEnd! } });
      const guest = await createYrsSession();
      owned.push(guest);
      guest.openDocx(source.slice(), false);
      guest.loadState(opener.encodeStateAsUpdate());
      typeIn('Last')(guest);
      const xml = documentXml(new Uint8Array((await saveYrsDocx(guest, { updateModifiedDate: false })).bytes));
      expect(xml.split('>(1)<')).toHaveLength(2);
      if (upper) expect(read(xml)).toEqual([]);
      else expect(read(xml)).toEqual(read(DOE));
    });
  }
  // A copied line shows its first data at its first like citation, whoever stands there now.
  type Cite = (shown: string, held: string) => string;
  const linked = (shown: string, held: string) => complex('LINK', held).replace(text('LINK'), text('[') + `<w:hyperlink w:anchor="_ENREF_${shown}">${text(shown)}</w:hyperlink>` + text(']'));
  const control = `<w:sdt><w:sdtPr><w:text/></w:sdtPr><w:sdtContent><w:fldSimple w:instr=" PAGE ">${text('1')}</w:fldSimple></w:sdtContent></w:sdt>`;
  const moved: Array<[string, (cite: Cite) => string[], Array<[number, number, number, number]>, string[]]> = [
    ['one that moved up beside one that came keeps its data, not that of the one that went', (cite) => [cite('(1)', DOE) + cite('(1)', ROE), cite('(1)', POE)], [[0, 0, 0, 1], [0, 1, 1, 0]], [ROE, POE]],
    ['beside a control none gets the data of another', (cite) => [cite('(1)', ROE) + text(' ') + cite('(1)', DOE), control + cite('(1)', ROE), text(' ') + cite('(1)', DOE)], [[0, 0, 1, 1], [0, 1, 1, 0]], [ROE, DOE]],
    ['beside one of another kind both keep their data', () => [simple('(1)', '') + complex('(1)', DOE) + complex('(1)', ROE), complex('(1)', ROE)], [[0, 2, 1, 0]], [DOE, ROE]],
    ['beside one of another kind it keeps its data, not that of the one that went', () => [simple('(1)', '') + complex('(1)', DOE), complex('(1)', ROE)], [[0, 1, 1, 0]], [ROE]],
    ['linked to the bibliography each keeps its data', () => [linked('1', POE) + text(' ') + linked('2', DOE) + text(' ') + linked('2', ROE), linked('1', POE) + text(' ') + linked('2', POE) + text(' ') + linked('2', ROE)], [[0, 5, 1, 5]], [POE, DOE, ROE]],
    ['two lines apart keep their data, not that of one that went', (cite) => [cite('(1)', DOE), cite('(1)', ROE), text('Between'), cite('(1)', DOE) + cite('(1)', ROE), cite('(1)', POE)], [[0, 0, 1, 0], [2, 0, 2, 1], [2, 1, 3, 0]], [ROE, ROE, POE]],
  ];
  for (const [form, cite] of Object.entries({ simple, complex })) for (const [what, lines, cuts, kept] of moved) for (const typed of [true, false]) {
    test(`${form}: ${what}${typed ? ', a letter typed elsewhere' : ''}`, async () => {
      const session = await open(documentOf(true, ...lines(cite), text('Last')));
      for (const [first, from, last, to] of cuts) {
        const all = session.paragraphs('body');
        session.deleteRange({ story: 'body', start: { paraId: all[first]!.paraId, offset: from }, end: { paraId: all[last]!.paraId, offset: to } });
      }
      if (typed) typeIn('Last')(session);
      const { bytes, structureDropped } = await saveYrsDocx(session, { updateModifiedDate: false });
      const left = read(documentXml(new Uint8Array(bytes))), all = kept.flatMap(read);
      if (what.startsWith('beside a control')) expect(all.filter((each) => left.includes(each))).toEqual(left);
      else expect(left).toEqual(all);
      expect(JSON.stringify(structureDropped ?? []).includes('w:fldData')).toBe(left.length < all.length);
    });
  }
  // Where nothing else is edited, a line that is told does not change how the others are written.
  for (const [form, cite] of Object.entries({ simple, complex })) {
    test(`${form}: one behind a control does not get the data of another beside one that is told`, async () => {
      const session = await open(documentOf(true, cite('(1)', DOE), cite('(1)', ROE), text('Between'), control + cite('(1)', DOE), control + cite('(1)', ROE), text('Last')));
      for (const [first, last] of [[0, 1], [2, 3]] as const) {
        const all = session.paragraphs('body');
        session.deleteRange({ story: 'body', start: { paraId: all[first]!.paraId, offset: 0 }, end: { paraId: all[last]!.paraId, offset: 0 } });
      }
      const { bytes, structureDropped } = await saveYrsDocx(session, { updateModifiedDate: false });
      const left = read(documentXml(new Uint8Array(bytes)));
      expect([ROE, ROE].flatMap(read).slice(0, left.length)).toEqual(left);
      expect(left.length > 1 || JSON.stringify(structureDropped).includes('w:fldData')).toBe(true);
    });
    // In the short form the others are copied, and the break that stood behind the line goes.
    if (form === 'complex') test(`${form}: a page break behind the line that is told stays`, async () => {
      const page = '<w:r><w:br w:type="page"/></w:r>';
      const session = await open(documentOf(true, cite('(1)', DOE), cite('(1)', ROE) + page, page + cite('(2)', POE), text('Last')));
      const [first, second] = session.paragraphs('body');
      session.deleteRange({ story: 'body', start: { paraId: first!.paraId, offset: 0 }, end: { paraId: second!.paraId, offset: 0 } });
      const xml = documentXml(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
      expect(xml.split('w:type="page"')).toHaveLength(3);
      expect(read(xml)).toEqual([ROE, POE].flatMap(read));
    });
  }
  // The break stands behind the first line in the file and before the second in the document.
  for (const more of ['', 'and more']) for (const typed of [false, true]) {
    test(`a page break deleted with the line behind it does not come back${more ? ' before words' : ''}${typed ? ', a letter typed elsewhere' : ''}`, async () => {
      const page = '<w:r><w:br w:type="page"/></w:r>' + (more && text(more));
      const session = await open(documentOf(true, complex('(1)', DOE) + page, complex('(1)', ROE), complex('(1)', POE), text('Last')));
      const [, second, third] = session.paragraphs('body');
      session.deleteRange({ story: 'body', start: { paraId: second!.paraId, offset: 0 }, end: { paraId: third!.paraId, offset: 0 } });
      if (typed) typeIn('Last')(session);
      const xml = documentXml(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
      expect(xml).not.toContain('w:type="page"');
      expect(xml.split('>(1)<')).toHaveLength(3);
      expect(xml.includes('>and more<')).toBe(more !== '');
    });
  }
  // The document has the break in front of the line behind it, and the file behind this one.
  const pageBreak = '<w:r><w:br w:type="page"/></w:r>', titles = {
    'two lines of words': run('<w:t>Title</w:t><w:br/><w:t>Sub</w:t>'),
    'a link in a field': mark('begin') + code('REF Title') + mark('separate') + `<w:hyperlink w:anchor="Title">${text('Title')}</w:hyperlink>` + mark('end'),
    words: text('Title'),
  };
  for (const [form, cite] of Object.entries({ simple, complex })) for (const [what, title] of Object.entries(titles)) for (const typed of [false, true]) {
    test(`${form}: a page break behind ${what} stays the only one in front of a line that goes${typed ? ', a letter typed elsewhere' : ''}`, async () => {
      const session = await open(documentOf(true, title + pageBreak, cite('(1)', DOE), cite('(1)', ROE), text('Last')));
      const [, second, third] = session.paragraphs('body');
      session.deleteRange({ story: 'body', start: { paraId: second!.paraId, offset: 1 }, end: { paraId: third!.paraId, offset: 0 } });
      if (typed) typeIn('Last')(session);
      const xml = documentXml(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
      expect(xml.split('w:type="page"')).toHaveLength(2);
      expect(xml.split('>(1)<')).toHaveLength(2);
    });
  }
  // With a long citation and nothing else edited, the whole text is written from the model.
  for (const [form, cite] of Object.entries({ simple, complex })) for (const typed of [false, true]) {
    if (form === 'complex' && !typed) continue;
    test(`${form}: at a page break the lines nobody touched stay as they were written${typed ? ', a letter typed elsewhere' : ''}`, async () => {
      const kept = [text('Kept ') + `<w:smartTag w:uri="urn:x" w:element="place">${text('Paris')}</w:smartTag>`, titles['two lines of words'] + pageBreak];
      const session = await open(documentOf(true, ...kept, cite('(1)', DOE), cite('(1)', ROE), text('Last')));
      const [, , third, fourth] = session.paragraphs('body');
      session.deleteRange({ story: 'body', start: { paraId: third!.paraId, offset: 1 }, end: { paraId: fourth!.paraId, offset: 0 } });
      if (typed) typeIn('Last')(session);
      const xml = documentXml(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
      for (const line of kept) expect(xml).toContain(line);
      expect(xml.split('w:type="page"')).toHaveLength(2);
      expect(xml.split('>(1)<')).toHaveLength(2);
    });
  }
  for (const [form, cite] of Object.entries({ simple, complex })) for (const typed of [false, true]) {
    test(`${form}: a word set bold stays bold in a line that took over a citation${typed ? ', a letter typed elsewhere' : ''}`, async () => {
      const place = `<w:smartTag w:uri="urn:x" w:element="place">${text('Paris ')}</w:smartTag>`;
      const session = await open(documentOf(true, place + cite('(1)', DOE), place + cite('(1)', ROE), text('Last')));
      session.deleteRange({ story: 'body', start: at(session, 0), end: at(session, 1) });
      session.formatRange({ story: 'body', start: at(session, 0), end: { ...at(session, 0), offset: 5 } }, { bold: true });
      if (typed) typeIn('Last')(session);
      const xml = documentXml(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
      expect(xml).toContain('<w:b/>');
      expect(xml.split('>(1)<')).toHaveLength(2);
    });
  }
  // What is deleted and undone leaves the plan of a save as it was, whoever does it and whoever saves.
  for (const [form, cite] of Object.entries({ simple, complex })) for (const who of ['one person', 'a guest']) for (const typed of [false, true]) {
    test(`${form}: two in a line are saved by the opener after ${who} deleted and undid${typed ? ', a letter typed elsewhere' : ''}`, async () => {
      const source = documentOf(true, cite('(1)', DOE) + text(' and ') + cite('(1)', ROE), cite('(1)', POE), text('Last'));
      const opener = await open(source);
      let actor = opener;
      if (who === 'a guest') {
        actor = await createYrsSession({ clientId: 97 });
        owned.push(actor);
        actor.openDocx(source.slice(), false);
        actor.loadState(opener.encodeStateAsUpdate());
      }
      const share = () => { if (actor !== opener) opener.applyUpdate(actor.encodeStateAsUpdate(opener.encodeStateVector())); };
      const [first, second] = actor.paragraphs('body').map(({ paraId }) => paraId);
      for (const end of [{ paraId: first!, offset: 1 }, { paraId: second!, offset: 0 }]) {
        actor.addUndoBoundary();
        actor.deleteRange({ story: 'body', start: { paraId: first!, offset: 0 }, end });
        share();
        await saveYrsDocx(opener, { updateModifiedDate: false });
        actor.addUndoBoundary();
        expect(actor.undo()).toBe(true);
        share();
      }
      if (typed) typeIn('Last')(opener);
      const { bytes, structureDropped } = await saveYrsDocx(opener, { updateModifiedDate: false });
      expect(read(documentXml(new Uint8Array(bytes)))).toEqual([DOE, ROE, POE].flatMap(read));
      expect(JSON.stringify(structureDropped ?? [])).not.toContain('w:fldData');
    });
  }
  // Another line that is gone, and another field of the same one, say nothing about a citation.
  for (const [form, cite] of Object.entries({ simple, complex })) {
    test(`two ${form} ones keep their data when one of them comes from a line with a like one of other data`, async () => {
      const line = (start: string, held: string) => text(start) + cite('(1)', held) + text(' and ') + cite('(2)', POE) + text('.');
      const session = await open(documentOf(true, line('As shown ', DOE), line('As shown ', ROE), text('Last')));
      const [first, second] = session.paragraphs('body');
      session.deleteRange({ story: 'body', start: { paraId: first!.paraId, offset: 15 }, end: { paraId: second!.paraId, offset: 15 } });
      typeIn('Last')(session);
      const xml = documentXml(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
      expect(xml.split('>(1)<')).toHaveLength(2);
      expect(read(xml)).toEqual([...read(DOE), ...read(POE)]);
    });
  }
  for (const [form, cite] of Object.entries({ simple, complex })) for (const [name, instruction] of [['page number', 'PAGE'], ['date', 'DATE']] as const) {
    test(`a ${form} one nobody touched keeps its data when a ${name} comes from a line with a like one`, async () => {
      const shared = mark('begin') + code(instruction) + mark('separate') + text('7') + mark('end');
      const line = (held: string) => cite('(1)', held) + text(' on ') + shared;
      const session = await open(documentOf(true, line(DOE), line(ROE), text('Last')));
      const [first, second] = session.paragraphs('body');
      session.deleteRange({ story: 'body', start: { paraId: first!.paraId, offset: 1 }, end: { paraId: second!.paraId, offset: 1 } });
      typeIn('Last')(session);
      const xml = documentXml(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
      expect(xml.split('>(1)<')).toHaveLength(2);
      expect(read(xml)).toEqual(read(DOE));
    });
  }
  // Copied raw, a line shows the data of its first like citation at the first, of its second at the second.
  for (const [form, cite] of Object.entries({ simple, complex })) for (const [what, next, kept] of [['the same two', [DOE, ROE], [DOE, ROE]], ['one without data second', [DOE, ''], [DOE, ROE]]] as const) {
    test(`two like ${form} ones in a line keep what the next line brings: ${what}`, async () => {
      const line = (first: string, second: string) => cite('(1)', first) + text(' and ') + cite('(1)', second);
      const session = await open(documentOf(true, line(DOE, next[1]), line(DOE, ROE), text('Last')));
      const [first, second] = session.paragraphs('body');
      const range = { story: 'body', start: { paraId: first!.paraId, offset: 0 }, end: { paraId: second!.paraId, offset: 0 } };
      session.deleteRange(range);
      typeIn('Last')(session);
      const xml = documentXml(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
      expect(xml.split('>(1)<')).toHaveLength(3);
      expect(read(xml)).toEqual(kept.flatMap(read));
    });
  }
  const edit = (session: YrsSession, step: Record<string, unknown>) =>
    expect(session.applyEdits({ expectVersion: session.version(), steps: [step] } as never)).toMatchObject({ ok: true });
  // Three lines of one width, so that a place counted from another last line is that of a neighbour.
  for (const [form, cite] of Object.entries({ simple })) {
    test(`the last line gone, a ${form} one does not get the data of the one whose line was joined to it`, async () => {
      const session = await open(documentOf(true, cite('(1)', DOE), cite('(1)', ROE), text('x')));
      const [first, second] = session.paragraphSpans('body').map(({ paraId, length }) => ({ paraId, offset: length }));
      session.deleteRange({ story: 'body', start: first!, end: second! }, { name: 'Bo', date: '2026-02-02T00:00:00Z' });
      for (let [change] = session.listRevisions(); change; [change] = session.listRevisions()) session.acceptChange({ revisionId: change.revisionId });
      const paraId = words(session, 'x');
      edit(session, { op: 'deleteParagraphs', story: 'body', firstParaId: paraId, lastParaId: paraId });
      const xml = documentXml(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
      expect(xml.split('>(1)<')).toHaveLength(2);
      expect(read(xml)).not.toContain(read(ROE)[0]!);
    });
    test(`a line added at the end, a ${form} one does not get the data of the one deleted before it`, async () => {
      const session = await open(documentOf(true, cite('(1)', DOE), cite('(1)', ROE), text('x')));
      session.deleteRange({ story: 'body', start: at(session, 0), end: at(session, 1) });
      edit(session, { op: 'insertParagraphs', target: { story: 'body', paraId: words(session, 'x') }, at: 'end', paragraphs: [{ text: 'y' }] });
      const xml = documentXml(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
      expect(xml.split('>(1)<')).toHaveLength(2);
      expect(read(xml)).not.toContain(read(DOE)[0]!);
    });
  }
  for (const [form, cite] of Object.entries({ simple, complex })) {
    test(`a ${form} one that held no data does not get that of the one deleted before it`, async () => {
      const session = await open(documentOf(true, text('First'), cite('(1)', DOE), cite('(1)', ''), text('Last')));
      session.deleteRange({ story: 'body', start: at(session, 1), end: at(session, 2) });
      const xml = documentXml(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
      expect(xml.split('>(1)<')).toHaveLength(2);
      expect(held(xml)).toEqual([]);
    });
    if (form === 'simple') test(`the text around a deleted ${form} one stays as written where the one left holds the same data`, async () => {
      const place = `${text('Near ')}<w:smartTag w:uri="urn:x" w:element="place">${text('Place')}</w:smartTag>`;
      const session = await open(documentOf(true, place, cite('(1)', DOE), cite('(1)', DOE), text('Last')));
      session.deleteRange({ story: 'body', start: at(session, 1), end: at(session, 2) });
      const xml = documentXml(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
      expect(xml.split('>(1)<')).toHaveLength(2);
      expect(xml).toContain(place);
      expect(read(xml)).toEqual(read(DOE));
    });
  }
});
