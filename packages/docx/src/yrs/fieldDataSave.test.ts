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

    test('is named when it is lost with an edit of its own paragraph', async () => {
      const session = await open(source);
      typeIn('One')(session);
      const { bytes, structureDropped } = await saveYrsDocx(session);
      expect(held(documentXml(bytes))).toEqual([POE, POE].flatMap(read));
      const lost = structureDropped?.filter(({ dropped }) => dropped.includes('w:fldData'));
      expect(lost?.map(({ part, paragraphs }) => [part, paragraphs.map(({ ordinal }) => ordinal)])).toEqual([
        ['word/document.xml', [2]],
      ]);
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

    test('stays alike for everyone who shares the document', async () => {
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
      expect(held(documentXml(first!.bytes))).toEqual([POE, POE].flatMap(read));
      for (const other of others) {
        expect(documentXml(other.bytes)).toBe(documentXml(first!.bytes));
        expect(other.structureDropped).toEqual(first!.structureDropped);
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
    expect(await save()).toEqual({ data: [doe!, poe!], lost: ['word/document.xml'] });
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

  test('stays when the file it wrote comes back as a copy, and only then', async () => {
    const other = unzipContainer(source());
    other['word/document.xml'] = toBytes(new TextDecoder().decode(other['word/document.xml']).replaceAll(DOE, POE));
    const foreign = rezipPartsToArrayBuffer(new Map(Object.entries(other)));
    for (const [change, kept] of [[(file: ArrayBuffer) => file.slice(0), doe!], [() => foreign, []]] as const) {
      const session = await open(source()), save = editorOf(session);
      margin(session, 1800);
      await save();
      margin(session, 1440);
      const { data } = await save(change);
      expect(data[0]!.slice(0, 2)).toEqual([...kept]);
    }
  });

  test('knows an edited paragraph by an ID in single quotes', async () => {
    const parts = unzipContainer(source());
    parts['word/document.xml'] = toBytes(new TextDecoder().decode(parts['word/document.xml']).replace(/w14:paraId="(\w+)"/g, "w14:paraId='$1'"));
    const session = await open(new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(parts))))), save = editorOf(session);
    session.splitParagraph({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 5 });
    margin(session, 1800);
    await save();
    margin(session, 1440);
    const { paraId } = session.paragraphs('body').find((paragraph) => paragraph.text.startsWith('One'))!;
    session.insertLineBreak({ story: 'body', paraId, offset: 4 });
    expect(await save()).toEqual({ data: [roe!, poe!], lost: ['word/document.xml'] });
  });

  test('is named when the file it wrote has no paragraph IDs to find it by', async () => {
    const session = await open(source(false)), save = editorOf(session);
    margin(session, 1800);
    expect((await save()).data[0]).toEqual([...doe!, ...roe!]);
    margin(session, 1440);
    expect(await save()).toEqual({ data: [[], poe!], lost: ['word/document.xml'] });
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

  test('puts no data of another file into the document an editor saves over it', async () => {
    const session = await open(new Uint8Array(source));
    typeIn('Plain')(session);
    const document = projected(session);
    const other = documentOf(true, ...lines('Plain paragraph.', ROE)).slice().buffer;
    const saved = documentXml(new Uint8Array(await saveEditorDocument(session, { ...document, originalBuffer: other }, [])));
    expect(saved).toContain('PXlain');
    expect(held(saved)).toEqual([]);
    expect(named(editorSaveStructureDropped(session))).toEqual([]);
    const direct = await writeSessionSave(session, document, captureSessionSave(session), other, {}, () => false);
    expect(documentXml(direct.bytes)).toContain('PXlain');
    expect(held(documentXml(direct.bytes))).toEqual([]);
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
