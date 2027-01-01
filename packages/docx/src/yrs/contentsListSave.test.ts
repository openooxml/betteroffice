import { afterEach, describe, expect, test } from 'bun:test';
import { unzipContainer } from '../wasm/opc';
import { makeDocx } from './__fixtures__/structureKeptDocx';
import { DirtyProjectionStories, mergeDocxHostMetadata, saveEditorDocument } from './editorSave';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { yrsToDocument } from './yrsToDocument';

const sessions: YrsSession[] = [];
afterEach(() => {
  for (const session of sessions.splice(0)) session.destroy();
});

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const mark = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
const open = (code: string) => `${mark('begin')}<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>${mark('separate')}`;
const NAMES = ['First', 'Second', 'Third'];
const entry = (name: string) =>
  `<w:hyperlink w:anchor="${name}">${run(name)}<w:r><w:tab/></w:r>${open(`PAGEREF ${name} \\h`)}${run('1')}${mark('end')}</w:hyperlink>`;
/** A list as Word writes it: the field begins in the first entry and ends in a line of its own behind the last. */
const listOf = (names: string[], before = '', last = '') =>
  `${names.map((name, at) => `<w:p>${at === 0 ? before + open('TOC \\o "1-3" \\h') : ''}${entry(name)}</w:p>`).join('')}<w:p>${last}${mark('end')}</w:p>`;
const LIST = listOf(NAMES);
const DATA = '<w:fldData xml:space="preserve">PEVuZE5vdGU+</w:fldData>';
const CITED = `<w:r><w:fldChar w:fldCharType="begin">${DATA}</w:fldChar></w:r>${open('ADDIN EN.CITE').slice(mark('begin').length)}${run('(1)')}${mark('end')}`;
const headings = (names: string[]) => names.map((name, at) =>
  `<w:p><w:bookmarkStart w:id="${at}" w:name="${name}"/>${run(name)}<w:bookmarkEnd w:id="${at}"/></w:p>`).join('');

async function opened(seed = true, body = LIST + headings(NAMES)): Promise<YrsSession> {
  const session = await createYrsSession();
  sessions.push(session);
  session.openDocx(makeDocx(body), seed);
  return session;
}

async function savedXml(session: YrsSession): Promise<string> {
  const saved = await saveYrsDocx(session, { updateModifiedDate: false });
  return new TextDecoder().decode(unzipContainer(saved.bytes)['word/document.xml']);
}

/** Saves as the editor does; from a new page setting on, each time over the file it saved last. */
function editorOf(session: YrsSession): (page?: boolean) => Promise<string> {
  let last: ArrayBuffer | undefined;
  return async (page = false) => {
    const dirty = new DirtyProjectionStories(), base = session.materializeDocx()!;
    for (const story of session.storyIds()) dirty.add(story);
    const document = yrsToDocument(session, mergeDocxHostMetadata(base, base), dirty.projectionOptions());
    const body = document.package.document;
    if (page) body.finalSectionProperties = { ...body.finalSectionProperties, titlePg: true };
    last = await saveEditorDocument(session, last ? { ...document, originalBuffer: last } : document, []);
    return new TextDecoder().decode(unzipContainer(new Uint8Array(last))['word/document.xml']);
  };
}

/** The entries of each list, those outside any, and how many fields stay open. */
function lists(xml: string): { lists: string[][]; outside: string[]; open: number } {
  const fields: { code: string; entries: string[] }[] = [], found = { lists: [] as string[][], outside: [] as string[], open: 0 };
  for (const [, kind, code] of xml.matchAll(/w:fldCharType="(\w+)"|<w:instrText[^>]*>([^<]*)/g)) {
    if (kind === 'begin') fields.push({ code: '', entries: [] });
    else if (kind === 'end') {
      const field = fields.pop();
      if (field?.code.includes(' TOC ')) found.lists.push(field.entries);
    } else if (code !== undefined) {
      fields.at(-1)!.code += code;
      const name = / PAGEREF (\w+) /.exec(code)?.[1];
      if (name) (fields.find((field) => field.code.includes(' TOC '))?.entries ?? found.outside).push(name);
    }
  }
  return { ...found, open: fields.length };
}

const WHOLE = { lists: [NAMES], outside: [], open: 0 };
const MORE = ['Fourth', 'Fifth'];
type Act = (session: YrsSession, line: { paraId: string; end: number }) => void;
const ACTS: Record<string, Act> = {
  'Enter at the start': (session, { paraId }) => void session.splitParagraph({ story: 'body', paraId, offset: 0 }),
  'Enter at the end': (session, { paraId, end }) => void session.splitParagraph({ story: 'body', paraId, offset: end }),
  'a suggested Enter at the start': (session, { paraId }) =>
    void session.splitParagraph({ story: 'body', paraId, offset: 0 }, { name: 'Ada', date: '2026-01-05T10:00:00Z' }),
  'two Enters at the start': (session, { paraId }) => {
    for (let at = 0; at < 2; at += 1) session.splitParagraph({ story: 'body', paraId, offset: 0 });
  },
  'a table at the start': (session, { paraId }) => void session.insertTable({ story: 'body', paraId, offset: 0 }, 2, 2),
  'a table at the end': (session, { paraId, end }) => void session.insertTable({ story: 'body', paraId, offset: end }, 2, 2),
};
/** Puts a table whose cell reads `MINE` in at the front of a line. */
const ownTable: Act = (session, { paraId }) => {
  const before = new Set(session.storyIds());
  session.insertTable({ story: 'body', paraId, offset: 0 }, 1, 1);
  const cell = session.storyIds().find((story) => !before.has(story))!;
  session.insertText({ story: cell, paraId: session.paragraphs(cell)[0]!.paraId, offset: 0 }, 'MINE');
};
const below = (session: YrsSession, paraId: string) => {
  const lines = session.paragraphs('body');
  return lines[lines.findIndex((line) => line.paraId === paraId) + 1]!.paraId;
};
/** What a person does in the empty line under a list, which holds the end of its field. */
const UNDER: Record<string, Act> = {
  'text': (session, { paraId }) => void session.insertText({ story: 'body', paraId, offset: 0 }, 'MINE'),
  'Enter and text': (session, { paraId }) => {
    session.splitParagraph({ story: 'body', paraId, offset: 0 });
    session.insertText({ story: 'body', paraId: below(session, paraId), offset: 0 }, 'MINE');
  },
  'a page break and text': (session, { paraId }) => {
    session.insertPageBreak({ story: 'body', paraId, offset: 0 });
    session.insertText({ story: 'body', paraId, offset: 1 }, 'MINE');
  },
  'a table': ownTable,
  'two tables': (session, line) => {
    ownTable(session, line);
    session.insertTable({ story: 'body', paraId: line.paraId, offset: 0 }, 1, 1);
  },
  'Enter and a table': (session, line) => {
    session.splitParagraph({ story: 'body', paraId: line.paraId, offset: 0 });
    ownTable(session, { paraId: below(session, line.paraId), end: 0 });
  },
  'Enter and text, with a table at the end of the text': (session, { paraId }) => {
    session.splitParagraph({ story: 'body', paraId, offset: 0 });
    session.insertText({ story: 'body', paraId: below(session, paraId), offset: 0 }, 'MINE');
    session.insertTable({ story: 'body', paraId: session.paragraphs('body').at(-1)!.paraId, offset: 0 }, 1, 1);
  },
};
/** Gives each paragraph the ID Word writes. */
const withIds = (body: string) => {
  let id = 0x1000;
  return body.replace(/<w:p(?=[ >])/g, () => `<w:p w14:paraId="0000${(id += 1).toString(16).toUpperCase()}"`);
};
/** Whether `MINE` stands in a field that is open there. */
function inField(xml: string): boolean {
  const marks = [...xml.slice(0, xml.indexOf('MINE')).matchAll(/w:fldCharType="(begin|end)"/g)].map(([, kind]) => kind);
  return marks.filter((kind) => kind === 'begin').length > marks.filter((kind) => kind === 'end').length;
}
const lineAt = (session: YrsSession, at: number) =>
  ({ paraId: session.paragraphs('body')[at]!.paraId, end: session.paragraphSpans('body')[at]!.length });

describe('a contents list stays one field around its entries', () => {
  for (const [name, act] of Object.entries(ACTS)) {
    test.each([0, 1, 2, 3])(`after ${name} of line %i`, async (at) => {
      const session = await opened();
      act(session, lineAt(session, at));
      expect(lists(await savedXml(session))).toEqual(WHOLE);
    });
  }

  for (const [name, act] of Object.entries(UNDER)) {
    test.each([['without', LIST + headings(NAMES)], ['with', withIds(LIST + headings(NAMES))]])(
      `and ${name} in the empty line under it stays outside, %s line IDs`, async (_ids, body) => {
        const session = await opened(true, body), save = editorOf(session);
        act(session, lineAt(session, 3));
        for (const xml of [await savedXml(session), await save(), await save(true), await save(true)]) {
          expect(xml).toContain('MINE');
          expect(inField(xml)).toBe(false);
          expect(lists(xml)).toEqual(WHOLE);
        }
      });
  }

  const TABLES = { 'a table': ownTable, 'Enter and a table in the front line': (session, line) => {
    session.splitParagraph({ story: 'body', paraId: line.paraId, offset: 0 });
    ownTable(session, line);
  } } satisfies Record<string, Act>;
  for (const [name, act] of Object.entries(TABLES)) {
    test.each([
      ['a page break', '<w:r><w:br w:type="page"/></w:r>'],
      ['text', run('Some text')],
      ['text in the same run', ''],
      ['another list', `${open('TOC \\c "Figure"')}${entry('Fourth')}${mark('end')}`],
    ])(`and ${name} in front of its end stays outside, where %s follows the end`, async (what, behind) => {
      const line = what === 'text in the same run' ? '<w:r><w:fldChar w:fldCharType="end"/><w:t>Some text</w:t></w:r>' : mark('end') + behind;
      const body = `${LIST.slice(0, LIST.lastIndexOf('<w:p>'))}<w:p>${line}</w:p>${headings(NAMES)}`;
      for (const source of [body, withIds(body)]) {
        const session = await opened(true, source);
        act(session, lineAt(session, 3));
        const xml = await savedXml(session);
        expect(inField(xml)).toBe(false);
        expect(lists(xml).open).toBe(0);
      }
    });
  }

  const SOME = run('Some text');
  const UNSEEN: Record<string, (end: string) => string> = {
    'a comment begun in front of': (end) => `<w:commentRangeStart w:id="1"/>${end}${SOME}<w:commentRangeEnd w:id="1"/>`,
    'a comment ended in front of': (end) => `<w:commentRangeStart w:id="1"/><w:commentRangeEnd w:id="1"/>${end}${SOME}`,
    'a comment behind': (end) => `${end}<w:commentRangeStart w:id="1"/>${SOME}<w:commentRangeEnd w:id="1"/>`,
    'a bookmark in front of': (end) => `<w:bookmarkStart w:id="90" w:name="here"/><w:bookmarkEnd w:id="90"/>${end}${SOME}`,
    'a bookmark behind': (end) => `${end}<w:bookmarkStart w:id="90" w:name="here"/><w:bookmarkEnd w:id="90"/>${SOME}`,
    'a passage begun in front of': (end) => `<w:permStart w:id="5" w:edGrp="everyone"/>${end}${SOME}<w:permEnd w:id="5"/>`,
    'a passage behind': (end) => `${end}<w:permStart w:id="5" w:edGrp="everyone"/>${SOME}<w:permEnd w:id="5"/>`,
    'the mark of a page in front of': () => `<w:r><w:lastRenderedPageBreak/><w:fldChar w:fldCharType="end"/></w:r>${SOME}`,
    'the mark of a page behind': (end) => `${end}<w:r><w:lastRenderedPageBreak/><w:t>Some text</w:t></w:r>`,
    'an empty run in front of': (end) => `<w:r/>${end}${SOME}`,
  };
  for (const [name, line] of Object.entries(UNSEEN)) {
    test(`and a table or text in front of its end stays outside, with ${name} the end`, async () => {
      const body = `${LIST.slice(0, LIST.lastIndexOf('<w:p>'))}<w:p>${line(mark('end'))}</w:p>${headings(NAMES)}`;
      for (const source of [body, withIds(body)]) {
        for (const act of [...Object.values(TABLES), UNDER.text!]) {
          const session = await opened(true, source);
          act(session, lineAt(session, 3));
          const xml = await savedXml(session);
          expect(xml).toContain('MINE');
          expect(inField(xml)).toBe(false);
          expect(lists(xml).open).toBe(0);
        }
      }
    });
  }

  test('and is found under text typed there where the ID of its last line stands twice', async () => {
    const body = withIds(LIST + headings(NAMES)), ids = [...body.matchAll(/w14:paraId="(\w+)"/g)].map(([, id]) => id!);
    const session = await opened(true, body.replace(`w14:paraId="${ids[5]}"`, `w14:paraId="${ids[3]}"`));
    UNDER['Enter and text, with a table at the end of the text']!(session, lineAt(session, 3));
    const xml = await savedXml(session);
    expect(inField(xml)).toBe(false);
    expect(lists(xml)).toEqual(WHOLE);
  });

  test('and no other line is written anew after Enter in front of the text under it, where the file got its line IDs since', async () => {
    const kept = '<w:fitText w:val="900" w:id="1"/>', list = `${LIST.slice(0, LIST.lastIndexOf('<w:p>'))}<w:p>${mark('end')}${SOME}</w:p>`;
    const session = await opened(true, `${list}<w:p><w:r><w:rPr>${kept}</w:rPr><w:t>Kept</w:t></w:r></w:p>`);
    session.persistParagraphIds();
    ACTS['Enter at the start']!(session, lineAt(session, 3));
    const xml = await savedXml(session);
    expect(xml).toContain(kept);
    expect(inField(xml.replace('Some text', 'MINE'))).toBe(false);
    expect(lists(xml)).toEqual(WHOLE);
  });

  test('and keeps its last entry, without a link and with other words, where the text under it was joined and parted again', async () => {
    const plain = (name: string) => `${run(name)}<w:r><w:tab/></w:r>${open(`PAGEREF ${name} \\h`)}${run('1')}${mark('end')}`;
    const entries = NAMES.map((name, at) => `<w:p>${at ? '' : open('TOC \\o "1-3"')}${plain(name)}</w:p>`).join('');
    const session = await opened(true, `${entries}<w:p>${mark('end')}${SOME}</w:p>${headings(NAMES)}`);
    const { paraId } = lineAt(session, 2);
    session.insertText({ story: 'body', paraId, offset: 0 }, 'x');
    const { end } = lineAt(session, 2);
    session.mergeParagraphs('body', paraId);
    session.splitParagraph({ story: 'body', paraId, offset: end });
    session.insertTable({ story: 'body', paraId: session.paragraphs('body').at(-1)!.paraId, offset: 0 }, 1, 1);
    const xml = await savedXml(session);
    expect(lists(xml)).toEqual(WHOLE);
    expect(inField(xml.replace('Some text', 'MINE'))).toBe(false);
  });

  test.each([['without', false], ['with', true]])('and a table and text behind it stay outside after its last line is removed, %s line IDs', async (_ids, ids) => {
    const body = LIST + headings(NAMES), session = await opened(true, ids ? withIds(body) : body);
    const last = lineAt(session, 2);
    session.mergeParagraphs('body', last.paraId);
    session.splitParagraph({ story: 'body', paraId: last.paraId, offset: last.end });
    const text = below(session, last.paraId);
    session.insertText({ story: 'body', paraId: text, offset: 0 }, 'MINE');
    session.splitParagraph({ story: 'body', paraId: text, offset: 4 });
    session.insertTable({ story: 'body', paraId: text, offset: 0 }, 1, 1);
    const xml = await savedXml(session);
    expect(inField(xml)).toBe(false);
    expect(lists(xml).open).toBe(0);
    if (ids) expect(lists(xml)).toEqual(WHOLE);
  });

  test.each([['without', false], ['with', true]])('and a table stays outside where the text under it was joined to its last line and parted again, %s line IDs', async (_ids, ids) => {
    const body = `${LIST.slice(0, LIST.lastIndexOf('<w:p>'))}<w:p>${mark('end')}${run('Some text')}</w:p>${headings(NAMES)}`;
    const session = await opened(true, ids ? withIds(body) : body), last = lineAt(session, 2);
    session.mergeParagraphs('body', last.paraId);
    session.splitParagraph({ story: 'body', paraId: last.paraId, offset: last.end });
    ownTable(session, { paraId: below(session, last.paraId), end: 0 });
    const xml = await savedXml(session);
    expect(inField(xml)).toBe(false);
    expect(xml).toContain('Some text');
    expect(lists(xml)).toEqual(WHOLE);
  });

  test('and a line typed between it and the same list again is in neither', async () => {
    const session = await opened(true, withIds(`<w:p></w:p>${LIST}${LIST}${headings(NAMES)}`));
    ACTS['Enter at the start']!(session, lineAt(session, 5));
    session.insertText({ story: 'body', paraId: lineAt(session, 5).paraId, offset: 0 }, 'MINE');
    session.insertTable({ story: 'body', paraId: session.paragraphs('body').at(-1)!.paraId, offset: 0 }, 1, 1);
    const xml = await savedXml(session);
    expect(inField(xml)).toBe(false);
    expect(lists(xml)).toEqual({ lists: [NAMES, NAMES], outside: [], open: 0 });
  });

  test('and is closed where its first line is joined to another list whose last entry is written anew', async () => {
    const first = `<w:p>${open('TOC \\c "Figure"')}${entry('First')}</w:p><w:p>${mark('end')}</w:p>`;
    const second = `<w:p>${open('TOC \\c "Table"')}${entry('Fourth')}</w:p><w:p>${entry('Fifth')}${mark('end')}${run(' see annex')}</w:p>`;
    const session = await opened(true, `${first}${second}<w:p>${run('Text')}</w:p>`);
    const { paraId, end } = lineAt(session, 0);
    session.deleteRange({ story: 'body', start: { paraId, offset: end - 1 }, end: { paraId: lineAt(session, 2).paraId, offset: 0 } });
    const last = lineAt(session, 1);
    session.deleteRange({ story: 'body', start: { paraId: last.paraId, offset: 0 }, end: { paraId: last.paraId, offset: last.end } });
    session.insertText({ story: 'body', paraId: last.paraId, offset: 0 }, 'Tables');
    session.insertTable({ story: 'body', paraId: session.paragraphs('body').at(-1)!.paraId, offset: 0 }, 1, 1);
    expect(lists(await savedXml(session)).open).toBe(0);
  });

  for (const [name, act] of Object.entries(ACTS)) {
    test.each([0, 1, 4, 5])(`with another list behind it, after ${name} of line %i`, async (at) => {
      const session = await opened(true, LIST + listOf(MORE) + headings([...NAMES, ...MORE]));
      act(session, lineAt(session, at));
      expect(lists(await savedXml(session))).toEqual({ lists: [NAMES, MORE], outside: [], open: 0 });
    });

    test.each([0, 1])(`with a citation in front of its begin, after ${name} of line %i`, async (at) => {
      const session = await opened(true, listOf(NAMES, CITED) + headings(NAMES));
      act(session, lineAt(session, at));
      const xml = await savedXml(session);
      expect(lists(xml)).toEqual(WHOLE);
      expect(xml.split('ADDIN EN.CITE')).toHaveLength(2);
      expect(xml.split(DATA)).toHaveLength(2);
    });

    test.each([0, 2, 3])(`where its last line ends a section, after ${name} of line %i`, async (at) => {
      const section = '<w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr>';
      const session = await opened(true, listOf(NAMES, '', section) + headings(NAMES));
      act(session, lineAt(session, at));
      const xml = await savedXml(session);
      expect(lists(xml)).toEqual(WHOLE);
      expect(xml.split('<w:sectPr').length).toBeGreaterThan(1);
    });
  }

  test.each([
    ['behind its first entry', 0, true, [['First'], MORE]],
    ['its second entry', 1, false, [['First'], MORE]],
    ['its first entry', 0, false, [MORE]],
  ] as [string, number, boolean, string[][]][])('when all from %s to another list is deleted', async (_from, at, behind, left) => {
    const session = await opened(true, LIST + listOf(MORE) + headings([...NAMES, ...MORE]));
    const { paraId, end } = lineAt(session, at);
    session.deleteRange({ story: 'body', start: { paraId, offset: behind ? end : 0 }, end: { paraId: lineAt(session, 4).paraId, offset: 0 } });
    expect(lists(await savedXml(session))).toEqual({ lists: left, outside: [], open: 0 });
  });

  test('another list joined to one of its entries stays its own, and so does this one', async () => {
    const session = await opened(true, LIST + listOf(MORE) + headings([...NAMES, ...MORE]));
    const from = { paraId: lineAt(session, 1).paraId, offset: 3 };
    session.deleteRange({ story: 'body', start: from, end: { paraId: lineAt(session, 4).paraId, offset: 0 } });
    const last = lineAt(session, session.paragraphs('body').length - 1);
    session.insertTable({ story: 'body', paraId: last.paraId, offset: 0 }, 1, 1);
    const saved = lists(await savedXml(session));
    expect(saved.lists).toContainEqual(MORE);
    expect(saved.open).toBe(0);
  });

  test.each([0, 1])('after its first line is joined to the empty one in front, with %i lines added there since', async (added) => {
    const session = await opened(true, `<w:p>${run('Before')}</w:p><w:p/>${LIST}${headings(NAMES)}`);
    if (added) session.splitParagraph({ story: 'body', paraId: lineAt(session, 1).paraId, offset: 0 });
    session.mergeParagraphs('body', lineAt(session, 1 + added).paraId);
    expect(lists(await savedXml(session))).toEqual(WHOLE);
  });

  for (const [name, act] of Object.entries(ACTS).filter(([name]) => !name.includes('table'))) {
    test.each([0, 1])(`after ${name} of line %i, in each file the editor saves over its last one after a new page setting`, async (at) => {
      const session = await opened(), save = editorOf(session);
      act(session, lineAt(session, at));
      expect(lists(await save(true))).toEqual(WHOLE);
      session.insertText({ story: 'body', paraId: session.paragraphs('body').at(-1)!.paraId, offset: 0 }, 'x');
      expect(lists(await save(true))).toEqual(WHOLE);
      const first = session.paragraphs('body').findIndex(({ text }) => text.includes('First'));
      ACTS['Enter at the start']!(session, lineAt(session, first));
      expect(lists(await save(true))).toEqual(WHOLE);
    });
  }

  test('after Enter by a second person', async () => {
    const first = await opened();
    const second = await opened(false);
    second.applyUpdate(first.encodeState());
    ACTS['Enter at the start']!(second, lineAt(second, 0));
    first.applyUpdate(second.encodeState());
    expect(lists(await savedXml(first))).toEqual(WHOLE);
    expect(lists(await savedXml(second))).toEqual(WHOLE);
  });

  test('and is left as it was after Enter undone', async () => {
    const session = await opened();
    const before = await savedXml(session);
    ACTS['Enter at the start']!(session, lineAt(session, 0));
    session.undo();
    expect(await savedXml(session)).toBe(before);
  });
});
