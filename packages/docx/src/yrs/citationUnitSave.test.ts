import { afterEach, describe, expect, test } from 'bun:test';
import { W, W14, documentXml, setupStructuralPackageSaves, structuralFixture } from './structuralSaveTestSupport';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { fieldsInChangesSessions, readingFieldsInChanges } from './fieldsInChanges';
import { readFieldsInChanges } from './fieldsInChanges.support';
import { DirtyProjectionStories, mergeDocxHostMetadata, saveEditorDocument } from './editorSave';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { yrsToDocument } from './yrsToDocument';

setupStructuralPackageSaves();
const owned: YrsSession[] = [];
afterEach(() => {
  for (const session of owned.splice(0)) session.destroy();
});

const run = (xml: string) => `<w:r>${xml}</w:r>`;
const text = (value: string) => run(`<w:t xml:space="preserve">${value}</w:t>`);
const BO = { name: 'Bo', date: '2026-02-02T00:00:00Z' };

describe.each([['Unix', '\n'], ['Windows', '\r\n']])('a citation keeps its own data, %s line ends', (_, end) => {
  const data = (of: string) => `<w:fldData xml:space="preserve">${btoa(of)}${end}QkJCQkJC${end}</w:fldData>`;
  const mark = (kind: string, held = '') => run(`<w:fldChar w:fldCharType="${kind}">${held}</w:fldChar>`);
  const code = (value: string) => run(`<w:instrText xml:space="preserve"> ${value} </w:instrText>`);
  /** As EndNote writes it, with a field of its own data inside. */
  const cite = (shown: string, held = data(shown)) =>
    mark('begin', held) + code('ADDIN EN.CITE') + mark('begin', held) + code('ADDIN EN.CITE.DATA') + mark('end') +
    mark('separate') + text(shown) + mark('end');
  const lines = [
    text('First.'),
    text('One ') + cite('[1]') + text(' one.'),
    cite('[2]') + text(' two ') + cite('(3)'),
    text('Between.'),
    text('Like ') + cite('(9)', data('nine')),
    text('Like ') + cite('(9)', data('ninth')),
    text('Last.'),
  ];
  const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid><w:tr><w:tc><w:p w14:paraId="0000000A">${text('Cell')}</w:p></w:tc></w:tr></w:tbl>`;
  const sourceOf = (tables: boolean, of = lines, ids = of.map((_, index) => index)) => {
    const parts = unzipContainer(structuralFixture(`<w:document xmlns:w="${W}">`));
    const body = of.map((line, index) => `${tables ? table.replace('0A', `A${index}`) : ''}<w:p w14:paraId="0000000${ids[index]! + 1}">${line}</w:p>`).join('');
    parts['word/document.xml'] = toBytes(`<w:document xmlns:w="${W}" xmlns:w14="${W14}"><w:body>${body}</w:body></w:document>`);
    return new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(parts))));
  };
  async function open(from?: YrsSession, source = sourceOf(false)): Promise<YrsSession> {
    const session = await createYrsSession();
    owned.push(session);
    session.openDocx(source, !from);
    if (from) session.loadState(from.encodeStateAsUpdate());
    return session;
  }
  /** Each citation of a saved file, as it reads, with whose data it holds. */
  const cited = (xml: string) => [...xml.matchAll(/<w:fldChar w:fldCharType="begin".*?<w:(?:instrT|delInstrT)ext[^>]*> ADDIN EN\.CITE <.*?<w:fldChar w:fldCharType="separate".*?<w:(?:t|delText)(?: [^>]*)?>([^<]*)/gs)]
    .map(([field, shown]) => `${shown}=${[...field.matchAll(/<w:fldData[^>]*>\s*(\S+)/g)].map(([, held]) => atob(held!)).join('+') || '-'}`);
  const saved = async (session: YrsSession) => {
    const { bytes, structureDropped } = await saveYrsDocx(session, { updateModifiedDate: false });
    const named = (structureDropped ?? []).some(({ dropped }) => dropped.includes('w:fldData'));
    return { cited: cited(documentXml(new Uint8Array(bytes))), named };
  };
  const ONE = '[1]=[1]+[1]', TWO = '[2]=[2]+[2]', THREE = '(3)=(3)+(3)', NINES = ['(9)=nine+nine', '(9)=ninth+ninth'];

  test.each(['who opened the file', 'who joined'])('a letter in one line leaves the bytes of all others, the line ends in their data too: %s', async (who) => {
    const source = sourceOf(false), opener = await open(undefined, source), session = who === 'who joined' ? await open(opener, source) : opener;
    for (const typed of [1, 4]) {
      session.insertText({ story: 'body', paraId: session.paragraphs('body')[typed]!.paraId, offset: 0 }, 'X');
      const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
      const written = documentXml(new Uint8Array(bytes)).split('</w:p>'), before = documentXml(source).split('</w:p>');
      const kept = (lines: string[]) => lines.filter((_, index) => index !== 1 && (typed === 1 || index !== 4));
      expect(kept(written)).toEqual(kept(before));
      expect(cited(written.join(''))).toEqual(cited(before.join('')));
    }
  });
  const own = [ONE, TWO, THREE, ...NINES];
  const at = (session: YrsSession, start: string, offset: number) => {
    const { paraId } = session.paragraphs('body').find((paragraph) => paragraph.text.startsWith(start))!;
    return { story: 'body', paraId, offset };
  };
  const over = (session: YrsSession, start: string, from: number, to: number) => {
    const { story, paraId } = at(session, start, 0);
    return { story, start: { paraId, offset: from }, end: { paraId, offset: to } };
  };
  const second = (session: YrsSession) => session.paragraphs('body')[2]!.paraId;
  const settle = (session: YrsSession, how: 'acceptChange' | 'rejectChange') => {
    for (let [change] = session.listRevisions(); change; [change] = session.listRevisions()) session[how]({ revisionId: change.revisionId });
  };
  const margin = (session: YrsSession) => session.setSectionProperties('final', { margins: { left: 1800 } });

  /** An undo writes what it brings back anew: only this session knows that it is the same. */
  const broughtBack = (session: YrsSession, start: string, from: number, to: number) => {
    session.addUndoBoundary();
    session.deleteRange(over(session, start, from, to));
    session.addUndoBoundary();
    session.undo();
  };
  const edits: Record<string, (session: YrsSession) => void> = {
    'a letter in its line': (session) => session.insertText(at(session, 'One', 1), 'X'),
    'a letter right behind it': (session) => session.insertText(at(session, 'One', 5), 'X'),
    'Enter directly in front of it': (session) => session.splitParagraph(at(session, 'One', 4)),
    'Enter in front of one that opens its line': (session) => session.splitParagraph({ story: 'body', paraId: second(session), offset: 0 }),
    'Enter behind it': (session) => session.splitParagraph(at(session, 'One', 5)),
    'its line joined to the next one': (session) => session.mergeParagraphs('body', at(session, 'One', 0).paraId),
    'a suggested letter, accepted': (session) => { session.insertText(at(session, 'One', 1), 'X', BO); settle(session, 'acceptChange'); },
    'a suggested letter, rejected': (session) => { session.insertText(at(session, 'One', 1), 'X', BO); settle(session, 'rejectChange'); },
    'its words deleted beside it': (session) => session.deleteRange(over(session, 'One', 0, 4)),
    'a letter, undone and done again': (session) => {
      session.addUndoBoundary();
      session.insertText(at(session, 'One', 1), 'X');
      session.addUndoBoundary();
      session.undo();
      session.redo();
    },
    'the citation deleted and undone': (session) => broughtBack(session, 'One', 4, 5),
    'a letter in the lines of two that read alike': (session) => {
      const [, , , , first, next] = session.paragraphs('body');
      session.insertText({ story: 'body', paraId: first!.paraId, offset: 1 }, 'X');
      session.insertText({ story: 'body', paraId: next!.paraId, offset: 1 }, 'X');
    },
    'the lines of two that read alike joined': (session) => session.mergeParagraphs('body', at(session, 'Like', 0).paraId),
    'Enter in the line in front of two that read alike': (session) => session.splitParagraph(at(session, 'Between', 3)),
    'Enter directly in front of one that reads like another': (session) => session.splitParagraph(at(session, 'Like', 5)),
  };
  for (const [name, edit] of Object.entries(edits)) for (const whole of [false, true]) for (const tables of [false, true]) {
    test(`keeps its data with ${name}${whole ? ', and new margins' : ''}${tables ? ', each line behind a table' : ''}`, async () => {
      const session = await open(undefined, sourceOf(tables));
      edit(session);
      if (whole) margin(session);
      expect(await saved(session)).toEqual({ cited: own, named: false });
      expect((await saved(session)).cited).toEqual(own);
      // What an undo brought back only its own session knows.
      if (name !== 'the citation deleted and undone') expect(await saved(await open(session, sourceOf(tables)))).toEqual({ cited: own, named: false });
    });
  }

  /** Each citation holds its own data, or none and is named. */
  const never = ({ cited: entries, named }: Awaited<ReturnType<typeof saved>>) => {
    expect(entries.length).toBeGreaterThan(2);
    expect(entries.filter((entry) => !entry.endsWith('=-') && !own.includes(entry))).toEqual([]);
    if (entries.some((entry) => entry.endsWith('=-'))) expect(named).toBe(true);
  };
  /** What the opener saves is never worse than what a guest saves of the same text, and names no loss that is none. */
  const asGood = async (session: YrsSession, source = sourceOf(false), mine: readonly string[] = own) => {
    const here = await saved(session), guest = await saved(await open(session, source));
    expect(here.cited).toHaveLength(guest.cited.length);
    expect(here.cited.filter((entry, at) => !mine.includes(entry) && entry !== guest.cited[at])).toEqual([]);
    guest.cited.forEach((entry, at) => { if (mine.includes(entry)) expect(here.cited[at]).toBe(entry); });
    if (here.named) expect([guest.named, here.cited.some((entry) => entry.endsWith('=-'))]).toEqual([true, true]);
    return here;
  };
  const exchange = (session: YrsSession) => {
    session.replaceRange({ story: 'body', start: { paraId: second(session), offset: 0 }, end: { paraId: second(session), offset: 1 } }, '[1]', BO);
    session.replaceRange(over(session, 'One', 4, 5), '[2]', BO);
  };
  const others: Record<string, (session: YrsSession, other: YrsSession) => void> = {
    'its place taken by the same signs as plain text': (session) => session.replaceRange(over(session, 'One', 4, 5), '[2]'),
    'two exchanged as plain text': (session) => {
      session.replaceRange({ story: 'body', start: { paraId: second(session), offset: 0 }, end: { paraId: second(session), offset: 1 } }, '[1]');
      session.replaceRange(over(session, 'One', 4, 5), '[2]');
    },
    'two moved to each other as suggestions, all accepted': (session) => { exchange(session); settle(session, 'acceptChange'); },
    'two moved to each other as suggestions, all rejected': (session) => { exchange(session); settle(session, 'rejectChange'); },
    'two moved to each other as suggestions': (session) => exchange(session),
    'one deleted, the other in front of its place': (session) => {
      session.deleteRange(over(session, 'One', 4, 5));
      session.mergeParagraphs('body', at(session, 'One', 0).paraId);
    },
    'a colleague deletes one, this one types beside the other': (session, other) => {
      other.deleteRange(over(other, 'One', 4, 5));
      session.insertText({ story: 'body', paraId: second(session), offset: 2 }, 'X');
      session.applyUpdate(other.encodeStateAsUpdate());
    },
    'the citation deleted and undone, and a letter': (session) => {
      broughtBack(session, 'One', 4, 5);
      session.insertText(at(session, 'One', 1), 'X');
    },
    'the first of two that read alike deleted, a letter beside the second': (session) => {
      const [, , , , first, next] = session.paragraphs('body');
      session.deleteRange({ story: 'body', start: { paraId: first!.paraId, offset: 5 }, end: { paraId: first!.paraId, offset: 6 } });
      session.insertText({ story: 'body', paraId: next!.paraId, offset: 1 }, 'X');
    },
  };
  for (const [name, edit] of Object.entries(others)) for (const whole of [false, true]) for (const undone of [false, true]) {
    test(`never gets another one's data: ${name}${undone ? ', undone and done again' : ''}${whole ? ', and new margins' : ''}`, async () => {
      const session = await open(), other = await open(session);
      if (undone) session.addUndoBoundary();
      edit(session, other);
      if (undone) {
        session.addUndoBoundary();
        session.undo();
        session.redo();
      }
      if (whole) margin(session);
      never(await saved(session));
      never(await saved(session));
    });
  }

  /** A program makes the citation of the third line read like the first, which is gone. */
  const programs: Record<string, (session: YrsSession, at: number) => void> = {
    'with a new number': (session, index) => {
      const field = session.storySegments('body').find((segment) => JSON.stringify(segment).includes('"displayText":"[2]"'))! as
        { payload: Record<string, string> };
      const now = ['displayText', 'fieldData'].map((key) => ({ op: 'setEmbedAttr' as const, index, key, value: field.payload[key]!.replaceAll('[2]', '[1]') }));
      session.applyRawOps('body', now);
    },
    'as a new one': (session, index) => session.applyRawOps('body', [
      { op: 'delete', index, len: 1 },
      { op: 'insertEmbed', index, kind: 'field', payload: { fieldType: 'UNKNOWN', instruction: ' ADDIN EN.CITE ', displayText: '[1]', fieldKind: 'complex' } },
    ]),
  };
  for (const [name, change] of Object.entries(programs)) for (const whole of [false, true]) {
    test(`does not hand its data to one that reads like it ${name}${whole ? ', and new margins' : ''}`, async () => {
      const session = await open(), other = await open(session);
      other.deleteRange(over(other, 'One', 4, 5));
      const [first, next] = other.paragraphSpans('body');
      change(other, first!.length + 1 + next!.length + 1);
      session.insertText(at(session, 'Last', 1), 'X');
      session.applyUpdate(other.encodeStateAsUpdate());
      if (whole) margin(session);
      for (let again = 0; again < 2; again++) {
        const { cited: entries } = await saved(session);
        expect(entries.filter((entry) => entry.startsWith('[1]='))).toHaveLength(1);
        expect(entries).not.toContain(ONE);
      }
    });
  }

  describe('with a number that links to its entry, which can be typed over', () => {
    const linked = (number: string) => mark('begin', data(number)) + code('ADDIN EN.CITE') + mark('separate') + text('[') +
      `<w:hyperlink w:anchor="_ENREF_${number}">${text(number)}</w:hyperlink>` + text(']') + mark('end');
    const source = sourceOf(false, [text('First'), text('One ') + linked('1') + text(' one'), text('Two ') + linked('2') + text(' two'), text('Last')]);
    /** What the second and the third line show, with whose data. */
    const shown = async (session: YrsSession) => {
      const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
      return documentXml(new Uint8Array(bytes)).split('</w:p>').slice(1, 3).map((line) => {
        const reads = line.replace(/<w:(instrText|fldData).*?<\/w:\1>/gs, '').replace(/<[^>]*>/g, '');
        return `${reads}=${[...line.matchAll(/<w:fldData[^>]*>\s*(\S+)/g)].map(([, held]) => atob(held!)).join('+') || '-'}`;
      });
    };
    const number = (session: YrsSession, from: number, to: number) => over(session, 'Two', from, to);
    const typed: Record<string, [(session: YrsSession) => void, string]> = {
      'a letter in its line': [(session) => session.insertText(at(session, 'Two', 1), 'X'), 'TXwo [2] two=2'],
      'another number typed over it': [(session) => session.replaceRange(number(session, 4, 5), '1'), 'Two [1] two=2'],
      'another number behind it': [(session) => session.insertText(at(session, 'Two', 5), '1'), 'Two [21] two=2'],
      'another number behind it, the old one deleted': [(session) => {
        session.insertText(at(session, 'Two', 5), '1');
        session.deleteRange(number(session, 4, 5));
      }, 'Two [1] two=2'],
      'another number suggested and accepted': [(session) => { session.replaceRange(number(session, 4, 5), '1', BO); settle(session, 'acceptChange'); }, 'Two [1] two=2'],
      'another number suggested and rejected': [(session) => { session.replaceRange(number(session, 4, 5), '1', BO); settle(session, 'rejectChange'); }, 'Two [2] two=2'],
    };
    for (const [name, [edit, reads]] of Object.entries(typed)) for (const whole of [false, true]) {
      test(`${name}${whole ? ', and new margins' : ''}`, async () => {
        const session = await open(undefined, source), other = await open(session, source);
        other.deleteRange(over(other, 'One', 4, 6));
        edit(session);
        session.applyUpdate(other.encodeStateAsUpdate());
        if (whole) margin(session);
        for (let again = 0; again < 2; again++) expect(await shown(session)).toEqual(['One  one=-', reads]);
      });
    }
  });

  /** Saves as an editor does, each over the file it wrote before; `whole` as after a new first page. */
  function editorOf(session: YrsSession) {
    let last: ArrayBuffer | undefined;
    return async (whole = false) => {
      const dirty = new DirtyProjectionStories(), base = session.materializeDocx()!;
      for (const story of session.storyIds()) dirty.add(story);
      const document = yrsToDocument(session, mergeDocxHostMetadata(base, base), dirty.projectionOptions());
      const body = document.package.document;
      if (whole) body.finalSectionProperties = { ...body.finalSectionProperties, titlePg: true };
      last = await saveEditorDocument(session, last ? { ...document, originalBuffer: last } : document, []);
      return cited(new TextDecoder().decode(unzipContainer(new Uint8Array(last))['word/document.xml']));
    };
  }
  for (const [name, edit] of Object.entries(edits).filter(([name]) => !name.includes('undone'))) {
    test(`keeps its data with ${name}, saved, and with a new first page then`, async () => {
      const session = await open(), save = editorOf(session);
      edit(session);
      expect(await save()).toEqual(own);
      expect(await save(true)).toEqual(own);
      expect(await save(true)).toEqual(own);
    });
  }
  test('the first of two that read alike, deleted, saved and brought back, does not get the data of the second', async () => {
    const session = await open(), save = editorOf(session);
    const line = session.paragraphs('body')[4]!.paraId;
    session.addUndoBoundary();
    session.deleteRange({ story: 'body', start: { paraId: line, offset: 5 }, end: { paraId: line, offset: 6 } });
    session.addUndoBoundary();
    expect(await save()).toEqual([ONE, TWO, THREE, NINES[1]!]);
    session.undo();
    const entries = await save(true);
    expect(entries).toEqual(own);
  });
  test.each([false, true])('of two that read alike, deleted one by one, only one brought back: new first page %s', async (whole) => {
    const session = await open(), save = editorOf(session);
    const [, , , , first, next] = session.paragraphs('body').map(({ paraId }) => paraId);
    session.addUndoBoundary();
    for (const paraId of [first!, next!]) {
      session.deleteRange({ story: 'body', start: { paraId, offset: 5 }, end: { paraId, offset: 6 } });
      session.addUndoBoundary();
    }
    expect(await save()).toEqual([ONE, TWO, THREE]);
    session.undo();
    session.insertText({ story: 'body', paraId: next!, offset: 1 }, 'X');
    expect(await save(whole)).toEqual([ONE, TWO, THREE, NINES[1]!]);
  });
  test.each([false, true])('one that came back where another went keeps its own: the line below joined %s', async (joined) => {
    const alike = [text('First'), cite('(1)', data('a')), cite('(1)', data('b')), text('Last')];
    const session = await open(undefined, sourceOf(false, alike));
    const start = (line: number) => ({ paraId: session.paragraphs('body')[line]!.paraId, offset: 0 });
    const cut = (from: ReturnType<typeof start>, to: ReturnType<typeof start>) => {
      session.addUndoBoundary();
      session.deleteRange({ story: 'body', start: from, end: to });
      session.addUndoBoundary();
    };
    cut(start(2), { ...start(2), offset: 1 });
    session.undo();
    cut(start(1), start(2));
    if (joined) session.mergeParagraphs('body', start(1).paraId);
    expect(await saved(session)).toEqual({ cited: ['(1)=b+b'], named: false });
  });
  describe('deleted and undone by somebody else', () => {
    const away: Record<string, (other: YrsSession) => void> = {
      'a citation': (other) => other.deleteRange(over(other, 'One', 4, 5)),
      'one that reads like another': (other) => other.deleteRange(over(other, 'Like', 5, 6)),
      'the whole text': (other) => {
        const spans = other.paragraphSpans('body');
        other.deleteRange({ story: 'body', start: { paraId: spans[0]!.paraId, offset: 0 }, end: { paraId: spans.at(-1)!.paraId, offset: spans.at(-1)!.length } });
      },
    };
    for (const [name, remove] of Object.entries(away)) for (const then of ['nothing else', 'a letter elsewhere', 'a letter in its line', 'new margins']) {
      test(`${name}, ${then}: as good as what a guest saves`, async () => {
        const session = await open(), other = await open(session);
        other.addUndoBoundary();
        remove(other);
        other.addUndoBoundary();
        session.applyUpdate(other.encodeStateAsUpdate());
        other.undo();
        session.applyUpdate(other.encodeStateAsUpdate());
        if (then === 'a letter elsewhere') session.insertText(at(session, 'Last', 1), 'X');
        if (then === 'a letter in its line') session.insertText(at(session, 'One', 1), 'X');
        if (then === 'new margins') margin(session);
        const first = await asGood(session);
        expect(await saved(session)).toEqual(first);
      });
    }
  });
  const years = { 'three with the same data': ['a', 'a', 'a'], 'two with the same data and one with other data': ['a', 'a', 'b'], 'two with the same data and one without': ['a', 'a', ''] };
  for (const [name, held] of Object.entries(years)) for (const all of [false, true]) for (const whole of [false, true]) {
    test(`author and year, ${name}, ${all ? 'the whole text' : 'the first line'} deleted and undone by somebody else${whole ? ', and new margins' : ''}`, async () => {
      const line = (of: string, at: number) => text(`Line ${at} `) + cite('(Smith, 2019)', of && data(of)) + text(' too.');
      const source = sourceOf(false, [text('First'), ...held.map(line), text('Last')]);
      const session = await open(undefined, source), other = await open(session, source);
      const spans = other.paragraphSpans('body'), last = all ? spans.at(-1)! : spans[2]!;
      other.addUndoBoundary();
      other.deleteRange({ story: 'body', start: { paraId: spans[1]!.paraId, offset: 0 }, end: { paraId: last.paraId, offset: all ? last.length : 0 } });
      other.addUndoBoundary();
      session.applyUpdate(other.encodeStateAsUpdate());
      other.undo();
      session.applyUpdate(other.encodeStateAsUpdate());
      if (whole) margin(session);
      const { cited: entries } = await asGood(session, source, ['(Smith, 2019)=a+a', '(Smith, 2019)=b+b']);
      const had = held.map((of) => `(Smith, 2019)=${of ? `${of}+${of}` : '-'}`);
      expect(entries.filter((entry, at) => entry !== had[at] && !entry.endsWith('=-'))).toEqual([]);
    });
  }
  test('behind more than a thousand fields one keeps its data when the whole text is deleted and undone', async () => {
    const page = `<w:fldSimple w:instr=" PAGE ">${text('1')}</w:fldSimple>`;
    const session = await open(undefined, sourceOf(false, [page.repeat(1100), text('One ') + cite('[1]'), text('Last')]));
    const spans = session.paragraphSpans('body');
    session.addUndoBoundary();
    session.deleteRange({ story: 'body', start: { paraId: spans[0]!.paraId, offset: 0 }, end: { paraId: spans.at(-1)!.paraId, offset: spans.at(-1)!.length } });
    session.addUndoBoundary();
    session.undo();
    expect(await saved(session)).toEqual({ cited: [ONE], named: false });
    margin(session);
    expect(await saved(session)).toEqual({ cited: [ONE], named: false });
  });
  for (const [kind, brk] of Object.entries({ page: '<w:br w:type="page"/>', column: '<w:br w:type="column"/>' })) for (const behind of [false, true]) for (const act of ['the first deleted', 'a letter beside it', 'Enter beside it', 'the first deleted, and new margins']) {
    test(`at a ${kind} break ${behind ? 'behind' : 'in front of'} its line, ${act}: the file is a guest's but for the data`, async () => {
      const smart = `<w:smartTag w:uri="urn:x" w:element="place">${text('Paris')}</w:smartTag>`, line = (of: string) => `${cite('(1)', data(of))}${text(' here')}${behind ? run(brk) : ''}`;
      const source = sourceOf(false, [text('Kept ') + smart, text('Title') + run('<w:br/>') + text('Sub') + (behind ? '' : run(brk)), line('a'), line('b'), text('Last')]);
      const session = await open(undefined, source), [, , first, next] = session.paragraphs('body').map(({ paraId }) => paraId);
      const lead = behind ? 0 : 1;
      if (act.startsWith('the first')) session.deleteRange({ story: 'body', start: { paraId: first!, offset: lead }, end: { paraId: next!, offset: 0 } });
      else if (act.startsWith('Enter')) session.splitParagraph({ story: 'body', paraId: first!, offset: lead + 2 });
      else session.insertText({ story: 'body', paraId: first!, offset: lead + 2 }, 'X');
      if (act.endsWith('margins')) margin(session);
      const files = [];
      for (const each of [session, await open(session, source)]) {
        const { bytes } = await saveYrsDocx(each, { updateModifiedDate: false });
        files.push(documentXml(new Uint8Array(bytes)));
      }
      const plain = (xml: string) => xml.replace(/<w:fldData.*?<\/w:fldData>/gs, '').replace(/><\/w:fldChar>/g, '/>');
      expect(plain(files[0]!)).toBe(plain(files[1]!));
      const [here, guest] = files.map((xml) => cited(xml));
      guest!.forEach((entry, at) => { if (entry.endsWith('=-')) expect(['(1)=-', '(1)=a+a', '(1)=b+b']).toContain(here![at]!); else expect(here![at]).toBe(entry); });
    });
  }
  test('two side by side keep their own when one puts a table behind their line and another joins the next line to it', async () => {
    const source = sourceOf(false, [text('Intro'), cite('(1)', data('a')) + cite('(1)', data('b')), text('Tail')]);
    const session = await open(undefined, source), other = await open(session, source);
    const lines = session.paragraphs('body').map(({ paraId }) => paraId);
    other.insertTable({ story: 'body', paraId: lines[2]!, offset: 0 }, 1, 1);
    session.mergeParagraphs('body', lines[1]!);
    session.applyUpdate(other.encodeStateAsUpdate());
    expect(await saved(session)).toEqual({ cited: ['(1)=a+a', '(1)=b+b'], named: false });
  });
  const page = text('First') + mark('begin') + code('PAGEREF _Toc1 \\h') + mark('separate') + text('1') + mark('end');
  describe.each([
    ['words', text('First')],
    ['a page number', page],
    ['a link with a page number, as Word writes it', `<w:hyperlink w:anchor="_Toc1" w:history="1">${page}</w:hyperlink>`],
  ])('beside a table of contents, which begins in one line and ends in another, its entry %s', (_, entry) => {
    const contents = [mark('begin') + code('TOC') + mark('separate') + entry, text('Second'), text('Third'), mark('end')];
    const behind = [text('Intro'), cite('[1]'), ...contents, text('Last')], before = [text('Intro'), contents[0]!, cite('[1]'), ...contents.slice(1), text('Last')];
    const one = [text('Intro'), cite('[1]') + contents[0], ...contents.slice(1), text('Last')];
    test.each([
      ['it is joined to its line, which moves down, and the margins are new', behind, ['join', 'Enter', 'margins']],
      ['its line is joined to the first one of it', before, ['join']],
      ['it was opened in that line, with a letter there', one, ['letter']],
      ['it was opened in that line, with a letter there and new margins', one, ['letter', 'margins']],
    ] as const)('keeps its data when %s', async (_, of, steps) => {
      const session = await open(undefined, sourceOf(false, [...of]));
      const line = session.paragraphs('body')[1]!.paraId;
      for (const step of steps) {
        if (step === 'join') session.mergeParagraphs('body', line);
        else if (step === 'Enter') session.splitParagraph({ story: 'body', paraId: line, offset: 0 });
        else if (step === 'letter') session.insertText({ story: 'body', paraId: line, offset: 0 }, 'X');
        else margin(session);
      }
      expect(await saved(session)).toEqual({ cited: [ONE], named: false });
    });
    test.each([false, true])('opened in that line and moved out of it, it keeps its data: new margins %s', async (whole) => {
      const session = await open(undefined, sourceOf(false, [...one]));
      session.splitParagraph({ story: 'body', paraId: session.paragraphs('body')[1]!.paraId, offset: 1 });
      if (whole) margin(session);
      expect(await saved(session)).toEqual({ cited: [ONE], named: false });
    });
    test('its line joined to the first one of it, a letter at every save over the file saved before', async () => {
      const session = await open(undefined, sourceOf(false, [...before])), save = editorOf(session);
      const line = session.paragraphs('body')[1]!.paraId;
      session.mergeParagraphs('body', line);
      for (const whole of [false, true, false]) {
        expect(await save(whole)).toEqual([ONE]);
        session.insertText({ story: 'body', paraId: line, offset: 0 }, 'X');
      }
    });
    test('does not get the data of one in the first entry, nor that one its', async () => {
      const source = sourceOf(false, [text('Intro'), cite('[1]'), mark('begin') + code('TOC') + mark('separate') + cite('[1]', data('inner')) + entry, ...contents.slice(1), text('Last')]);
      for (const steps of [['join'], ['join', 'margins'], ['margins'], ['letter', 'margins']] as const) {
        const session = await open(undefined, source), line = session.paragraphs('body')[1]!.paraId;
        for (const step of steps) {
          if (step === 'join') session.mergeParagraphs('body', line);
          else if (step === 'letter') session.insertText({ story: 'body', paraId: line, offset: 0 }, 'X');
          else margin(session);
        }
        const { cited: [first, ...inner] } = await saved(session);
        expect(first).toBe(ONE);
        expect(inner.filter((entry) => entry !== '[1]=-' && entry !== '[1]=inner+inner')).toEqual([]);
      }
    });
  });
  describe('for somebody who did not open the file', () => {
    /** Lines that read alike, each with data of its own; with `numbers` each shows another one. */
    const six = (order: readonly number[] = [0, 1, 2, 3, 4, 5], numbers?: readonly number[]) => order.map((line, at) => text('Word ') + cite(numbers ? `(${numbers[at]})` : '(1)', data(`of ${line}`)) + text(' end'));
    const of = (...lines: number[]) => lines.map((line) => `(1)=of ${line}+of ${line}`);
    const line = (session: YrsSession, at: number, offset = 0) => ({ story: 'body', paraId: session.paragraphs('body')[at]!.paraId, offset });
    const end = (session: YrsSession, at: number) => line(session, at, session.paragraphSpans('body')[at]!.length);
    const courses: Array<[string, (opener: YrsSession, guest: YrsSession) => void, string[]]> = [
      ['the guest deletes one and types beside the next', (_, guest) => { const { paraId } = line(guest, 1); guest.deleteRange({ story: 'body', start: { paraId, offset: 0 }, end: { paraId: line(guest, 2).paraId, offset: 0 } }); guest.insertText(line(guest, 1), 'X'); }, of(0, 2, 3, 4, 5)],
      ['the opener writes at the very end, the guest in front', (opener, guest) => { opener.insertText(end(opener, 5), 'X'); guest.insertText(line(guest, 0), 'X'); }, of(0, 1, 2, 3, 4, 5)],
      ['the opener adds more lines than there were', (opener) => { for (let more = 0; more < 9; more += 1) opener.splitParagraph(line(opener, 2)); }, of(0, 1, 2, 3, 4, 5)],
      ['the guest deletes everything and undoes it', (_, guest) => { guest.addUndoBoundary(); guest.deleteRange({ story: 'body', start: line(guest, 0), end: end(guest, 5) }); guest.addUndoBoundary(); guest.undo(); guest.insertText(line(guest, 1), 'X'); }, of(0, 1, 2, 3, 4, 5)],
      ['the lines of two are joined by the guest', (_, guest) => void guest.mergeParagraphs('body', line(guest, 3).paraId), of(0, 1, 2, 3, 4, 5)],
    ];
    test.each(courses)('of six citations that read alike each keeps its own: %s', async (_, course, expected) => {
      const source = sourceOf(false, six()), opener = await open(undefined, source), guest = await open(opener, source);
      course(opener, guest);
      opener.applyUpdate(guest.encodeStateAsUpdate());
      guest.applyUpdate(opener.encodeStateAsUpdate());
      expect((await saved(guest)).cited).toEqual(expected);
    });
    test.each([['', ''], [', which ends in a page break', run('<w:br w:type="page"/>')]])('of two that read alike one is deleted into the line of the other, above the last line%s: the one left keeps its own', async (_, brk) => {
      const source = sourceOf(false, [...six([0, 1]), text('Last') + brk]), opener = await open(undefined, source);
      opener.deleteRange({ story: 'body', start: line(opener, 0, 2), end: line(opener, 1, 2) });
      expect((await saved(opener)).cited).toEqual(of(1));
      expect((await saved(await open(opener, source))).cited).toEqual(of(1));
    });
    // Somebody else worked on another version of the file: its lines changed places and were numbered anew.
    const places = [0, 1, 2, 3, 4, 5], turned = [5, 4, 3, 2, 1, 0], swapped = [1, 0, 2, 3, 4, 5];
    const versions: Array<[string, string[], number[]]> = [
      ['two lines changed places and were numbered anew', six(swapped, places), swapped],
      ['all lines changed places and were numbered anew', six(turned, places), turned],
    ];
    const edits: Array<[string, (opener: YrsSession) => void]> = [
      ['Enter at the end of the second line', (opener) => void opener.splitParagraph(end(opener, 1))],
      ['the first two lines joined', (opener) => void opener.mergeParagraphs('body', line(opener, 0).paraId)],
      ['the second line joined with the next', (opener) => void opener.mergeParagraphs('body', line(opener, 1).paraId)],
      ['a letter in every line', (opener) => places.forEach((at) => void opener.insertText(line(opener, at), 'X'))],
    ];
    for (const [version, lines, ids] of versions) test.each(edits)(`another version of the file, in which ${version}, gives no edited line the data of another: %s`, async (name, edit) => {
      const opener = await open(undefined, sourceOf(false, six(places, places)));
      edit(opener);
      const { cited: entries } = await saved(await open(opener, sourceOf(false, lines, ids)));
      expect(entries).toHaveLength(6);
      // A line nobody edited is the one of the file it is saved over.
      const near = name.startsWith('a letter') ? places : [0, 1, 2];
      for (const at of places) {
        const line = near.includes(at) ? at : ids[at];
        expect([`(${at})=-`, `(${at})=of ${line}+of ${line}`]).toContain(entries[at]!);
      }
    });
  });
  describe('in two cells', () => {
    const cells = (first: string[], next: string) => {
      const lines = (of: string[]) => `<w:tc>${of.map((line) => `<w:p>${line}</w:p>`).join('')}</w:tc>`;
      const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/><w:gridCol w:w="900"/></w:tblGrid><w:tr>${lines(first)}${lines([next])}</w:tr></w:tbl>`;
      const parts = unzipContainer(structuralFixture(`<w:document xmlns:w="${W}">`));
      parts['word/document.xml'] = toBytes(`<w:document xmlns:w="${W}" xmlns:w14="${W14}"><w:body>${table}<w:p>${text('Last.')}</w:p></w:body></w:document>`);
      return new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(parts))));
    };
    const cell = (column: number) => ({ story: 'body', tableIndex: 0, row: 0, column });
    const inCell = (session: YrsSession) => session.storyIds().find((story) => story !== 'body' && session.paragraphs(story).length > 1)!;
    test('the lines of one joined, then both merged: none gets the data of the one in the other cell, however wide it is', async () => {
      for (let width = 0; width < 24; width++) for (const shown of ['[2]', '[1]']) {
        const session = await open(undefined, cells([cite('[1]') + text('fourteen signs'), text('ab')], cite(shown, data('other')) + text('x'.repeat(width))));
        const story = inCell(session);
        session.mergeParagraphs(story, session.paragraphs(story)[0]!.paraId);
        session.mergeCells({ anchor: cell(0), head: cell(1) });
        const { cited: entries } = await saved(session);
        expect([width, entries[0]]).toEqual([width, ONE]);
        expect([`${shown}=-`, `${shown}=other+other`]).toContain(entries[1]!);
      }
    });
    test('one copied into the line where another one that reads the same was opened does not get its data', async () => {
      const session = await open(undefined, cells([cite('[1]'), text('ab')], cite('[1]', data('other'))));
      const story = inCell(session), first = session.paragraphs(story)[0]!.paraId;
      session.splitParagraph({ story, paraId: first, offset: 1 });
      session.mergeCells({ anchor: cell(0), head: cell(1) });
      const lines = session.paragraphs(story);
      session.deleteRange({ story, start: { paraId: lines[1]!.paraId, offset: 0 }, end: { paraId: lines[3]!.paraId, offset: 0 } });
      const { cited: entries } = await saved(session);
      expect(entries[0]).toBe(ONE);
      expect(['[1]=-', '[1]=other+other']).toContain(entries[1]!);
    });
    test.each(['[2]', '[1]'])('both merged and nothing else done: the one of the second cell, that reads %s, is as good as what a guest saves', async (shown) => {
      const source = cells([cite('[1]') + text(' here'), text('ab')], cite(shown, data('other')) + text(' there'));
      const session = await open(undefined, source);
      session.mergeCells({ anchor: cell(0), head: cell(1) });
      const { cited: entries } = await asGood(session, source, [ONE, `${shown}=other+other`]);
      expect(entries[0]).toBe(ONE);
      expect([`${shown}=-`, `${shown}=other+other`]).toContain(entries[1]!);
    });
    test('both merged and undone keep their own', async () => {
      const session = await open(undefined, cells([cite('[1]'), text('ab')], cite('[1]', data('other'))));
      session.addUndoBoundary();
      session.mergeCells({ anchor: cell(0), head: cell(1) });
      session.addUndoBoundary();
      session.undo();
      margin(session);
      expect(await saved(session)).toEqual({ cited: [ONE, '[1]=other+other'], named: false });
    });
  });
  test.each(['Last', 'Intro', 'its own', 'its own, Enter'])('a letter in the line %s: a suggested one and the one beside it are as good as what a guest saves, and no loss is named that is none', async (where) => {
    const line = `${text('See ')}<w:ins w:id="9" w:author="Bo" w:date="2026-02-02T00:00:00Z">${cite('(1)', data('a'))}</w:ins>${text(' and ')}${cite('(1)', data('b'))}`;
    const source = sourceOf(false, [text('Intro'), line, text('Last')]), session = await open(undefined, source);
    if (where.endsWith('Enter')) session.splitParagraph(at(session, 'See', 2));
    else session.insertText(at(session, where === 'its own' ? 'See' : where, 1), 'X');
    const { cited: entries } = await asGood(session, source, ['(1)=a+a', '(1)=b+b']);
    expect(entries.filter((entry) => !['(1)=a+a', '(1)=b+b', '(1)=-'].includes(entry))).toEqual([]);
  });
  test('one in a control does not get the data of the one behind it when a linked page number is struck', async () => {
    const page = `<w:hyperlink w:anchor="x">${mark('begin')}${code('PAGEREF x')}${mark('separate')}${text('7')}${mark('end')}</w:hyperlink>`;
    const line = `<w:sdt><w:sdtContent>${cite('(1)', data('a'))}</w:sdtContent></w:sdt>${text(' and ')}${cite('(1)', data('b'))}${text(' on ')}${page}`;
    const session = await open(undefined, sourceOf(false, [text('Intro'), line, text('Last')]));
    const { paraId, length } = session.paragraphSpans('body')[1]!;
    session.deleteRange({ story: 'body', start: { paraId, offset: length - 1 }, end: { paraId, offset: length } }, BO);
    const { cited: entries } = await saved(session);
    expect(entries.map((entry, at) => [['(1)=a+a', '(1)=b+b'][at], '(1)=-'].includes(entry))).toEqual([true, true]);
  });
  describe('in a story of two lines, one gone and another one typed below', () => {
    const alike = [cite('(1)', data('a')), cite('(1)', data('b'))];
    for (let letters = 1; letters <= 8; letters++) for (const first of [true, false]) {
      test(`${first ? 'the first' : 'the second'} gone, ${letters} letters`, async () => {
        const session = await open(undefined, sourceOf(false, alike));
        const [one, two] = session.paragraphs('body').map(({ paraId }) => ({ paraId, offset: 0 }));
        if (first) session.deleteRange({ story: 'body', start: one!, end: two! });
        else session.deleteRange({ story: 'body', start: { ...one!, offset: 1 }, end: { ...two!, offset: 1 } });
        const last = session.paragraphSpans('body').at(-1)!;
        session.splitParagraph({ story: 'body', paraId: last.paraId, offset: last.length });
        session.insertText({ story: 'body', paraId: session.paragraphs('body').at(-1)!.paraId, offset: 0 }, 'abcdefgh'.slice(0, letters));
        expect(await saved(session)).toEqual({ cited: [first ? '(1)=b+b' : '(1)=a+a'], named: false });
      });
    }
  });
  test('one beside a suggested one and a linked page number does not get the data of the suggested one', async () => {
    const page = `<w:hyperlink w:anchor="x">${mark('begin')}${code('PAGEREF x')}${mark('separate')}${text('7')}${mark('end')}</w:hyperlink>`;
    const line = `<w:ins w:id="9" w:author="Bo" w:date="2026-02-02T00:00:00Z">${cite('(1)', data('a'))}</w:ins>${text(' and ')}${cite('(1)', data('b'))}${text(' on ')}${page}`;
    const session = await open(undefined, sourceOf(false, [text('Intro'), line, text('Last')]));
    const { paraId, text: shown } = session.paragraphs('body')[1]!;
    session.splitParagraph({ story: 'body', paraId, offset: shown.indexOf('and ') + 4 });
    const { bytes, structureDropped } = await saveYrsDocx(session, { updateModifiedDate: false });
    const next = documentXml(new Uint8Array(bytes)).split('</w:p>')[2]!;
    const holds = [...next.matchAll(/<w:fldData[^>]*>\s*(\S+)/g)].map(([, value]) => atob(value!));
    expect(holds).not.toContain('a');
    if (holds.length === 0) expect((structureDropped ?? []).some(({ dropped }) => dropped.includes('w:fldData'))).toBe(true);
  });
  test.each([
    ['inserted', `<w:ins w:id="9" w:author="Bo" w:date="2026-02-02T00:00:00Z">${text(', 5')}</w:ins>`],
    ['deleted', `<w:del w:id="9" w:author="Bo" w:date="2026-02-02T00:00:00Z">${run('<w:delText>, 5</w:delText>')}</w:del>`],
    ['in a control', `<w:sdt><w:sdtContent>${text(', 5')}</w:sdtContent></w:sdt>`],
  ])('one with words %s inside does not get the data of one that reads like the rest of it', async (_, inside) => {
    const held = data('own');
    const field = mark('begin', held) + code('ADDIN EN.CITE') + mark('separate') + text('[1') + inside + text(']') + mark('end');
    const session = await open(undefined, sourceOf(false, [text('See ') + field, text('Also ') + cite('[1]'), text('Last')]));
    session.insertText(at(session, 'See', 1), 'X');
    margin(session);
    const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
    const lines = documentXml(new Uint8Array(bytes)).split('</w:p>');
    const holds = (line: string) => [...line.matchAll(/<w:fldData[^>]*>\s*(\S+)/g)].map(([, value]) => atob(value!));
    expect(lines.slice(0, 2).map(holds)).toEqual([['own'], ['[1]', '[1]']]);
  });

  const by = 'w:id="7" w:author="Bo" w:date="2026-02-02T00:00:00Z"';
  const struck = (xml: string) => xml.replaceAll('<w:t ', '<w:delText ').replaceAll('</w:t>', '</w:delText>').replaceAll('w:instrText', 'w:delInstrText');
  const suggested: Record<string, string> = { inserted: `<w:ins ${by}>${cite('[1]')}</w:ins>`, deleted: `<w:del ${by}>${struck(cite('[1]'))}</w:del>` };
  const inLine: Record<string, (one: string) => string[]> = {
    'beside another one': (one) => [`${text('One ')}${one}${text(' and ')}${cite('[2]')}`],
    'that is its whole line': (one) => [one, cite('[2]')],
    'in front of one that reads the same': (one) => [`${text('One ')}${one}${text(' and ')}${cite('[1]', data('[2]'))}`],
  };
  for (const [kind, one] of Object.entries(suggested)) for (const [where, linesOf] of Object.entries(inLine)) for (const decision of ['accept', 'reject'] as const) {
    test.skipIf(!readFieldsInChanges)(`one ${kind} as a suggestion ${where}, ${decision}ed: what stays holds its own`, async () => {
      const session = await createYrsSession();
      owned.push(session);
      readingFieldsInChanges(() => session.openDocx(sourceOf(false, [text('First'), ...linesOf(one), text('Last')]), true));
      fieldsInChangesSessions.add(session);
      settle(session, `${decision}Change`);
      expect(session.listRevisions()).toEqual([]);
      const shows = where.startsWith('in front') ? '[1]' : '[2]';
      const left = [...((kind === 'inserted') === (decision === 'accept') ? [ONE] : []), `${shows}=[2]+[2]`];
      const save = editorOf(session);
      expect(await save()).toEqual(left);
      expect(await save(true)).toEqual(left);
      const { bytes, structureDropped } = await saveYrsDocx(session, { updateModifiedDate: false });
      const xml = documentXml(new Uint8Array(bytes));
      expect(cited(xml)).toEqual(left);
      // Nothing is left in the file that the editor no longer lists, and nothing is lost.
      expect(xml).not.toMatch(/<w:(ins|del|moveFrom|moveTo|delText|delInstrText)\b/);
      expect(structureDropped?.some(({ dropped }) => dropped.includes('w:fldData')) ?? false).toBe(false);
    });
  }

  test('of three lines that read alike, the first deleted, the others keep their own', async () => {
    const source = sourceOf(false, [text('First'), ...['a', 'b', 'c'].map((held) => cite('(1)', data(held))), text('Last')]);
    for (const whole of [false, true]) {
      const session = await open(undefined, source), [, from, to] = session.paragraphs('body').map(({ paraId }) => paraId);
      session.deleteRange({ story: 'body', start: { paraId: from!, offset: 0 }, end: { paraId: to!, offset: 0 } });
      if (whole) margin(session);
      expect((await saved(session)).cited).toEqual(['(1)=b+b', '(1)=c+c']);
    }
  });

  test('a search over the text a citation shows writes nothing into it', async () => {
    const session = await open();
    const result = session.applyEdits({
      expectVersion: session.version(),
      steps: [{ op: 'replaceText', target: { kind: 'search', text: '[1]', within: { kind: 'story', story: 'body' }, view: 'accepted' }, text: '[2]' }],
    } as never);
    session.insertText(at(session, 'First', 1), 'X');
    const after = await saved(session);
    never(after);
    expect(result).toMatchObject({ ok: false });
    expect(after.cited).toEqual(own);
  });
});
