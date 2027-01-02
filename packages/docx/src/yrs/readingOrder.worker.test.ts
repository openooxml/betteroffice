import { beforeAll, describe, expect, test } from 'bun:test';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { loc, openWorker, pair, paragraph, prepareTwoPeople, spans, type Place, type Session } from './__fixtures__/twoPeople';
import { createYrsSession, saveYrsDocx, type YrsRevisionInfo, type YrsSession, type YrsStorySegment } from './index';

beforeAll(async () => {
  await prepareTwoPeople();
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);

const ADA = { name: 'Ada', date: '2026-01-01T00:00:00Z' };
const LINE = 1;
/** What somebody puts in at the start of the second line. */
const BLOCKS: Record<string, (session: YrsSession) => void> = {
  'a table': (session) => { session.insertTable(loc(session, 'body', [LINE, 0]), 1, 2); },
  'a suggested table': (session) => { session.insertTable(loc(session, 'body', [LINE, 0]), 1, 2, ADA); },
  'a page break': (session) => { session.insertPageBreak(loc(session, 'body', [LINE, 0])); },
  'a control around a line': (session) => {
    session.createStory('body:sdt9', 'Box');
    session.applyRawOps('body', [{ op: 'insertEmbed', index: spans(session, 'body')[0]!.length + 1, kind: 'blockSdt', payload: { story: 'body:sdt9', sdtType: 'richText' } } as never]);
  },
};

/** A story as it is read: its text with what is set on it, `/` for the end of a line, and what stands in a block. */
function read(session: Session, story = 'body'): string {
  const inner = (segment: YrsStorySegment): string => {
    if (segment.kind === 'pilcrow') return JSON.stringify(segment).includes('"alignment":"center"') ? '/{center}' : '/';
    if (segment.kind === 'text') {
      const marks = Object.keys(segment.attributes).filter((key) => segment.attributes[key] != null).sort().join();
      return [...segment.text].map((letter) => marks ? `${letter}{${marks}}` : letter).join('');
    }
    if (segment.kind !== 'embed') return '?';
    const { payload } = segment as { payload: { story?: string; rows?: { cells: { story: string }[] }[] } };
    const stories = [...payload.story ? [payload.story] : [], ...(payload.rows ?? []).flatMap(({ cells }) => cells.map((cell) => cell.story))];
    return `<${segment.embedKind} ${stories.map((name) => read(session, name)).join('|')}>`;
  };
  return session.storySegments(story).map(inner).join('');
}

/** What hangs on the text: the comments with the places they are at, and the suggestions. */
const notes = (session: Session): string[] => {
  const revisions = ('proposalEngine' in session ? session.proposalEngine : session).listRevisions() as YrsRevisionInfo[];
  return [...session.listComments().map(({ id, body }) => `${String(body)} at ${JSON.stringify(session.resolveComment(id))}`), ...revisions.map(({ kind, preview }) => `${kind} ${preview}`)];
};

/** `atOnce`: the letter and the block came at one moment, and the letter is stored in front. Else one after the other. */
async function open(block: keyof typeof BLOCKS, atOnce: boolean) {
  const lines = (text: string) => paragraph('Before') + paragraph(text) + paragraph('Last');
  const two = await pair(lines(atOnce ? 'Seed' : 'nSeed'));
  await two.choose('body', [[LINE, atOnce ? 0 : 1], [LINE, atOnce ? 0 : 1]]);
  if (atOnce) await two.edit('insertText', { text: 'n' });
  await two.meanwhile((colleague) => { BLOCKS[block]!(colleague); }, 'body', !atOnce);
  return { ...two, source: lines(atOnce ? 'Seed' : 'nSeed') };
}
type Two = Awaited<ReturnType<typeof open>>;

const range = (from: Place, to: Place) => (two: Two) => ({ selection: { anchor: loc(two.engine, 'body', from), focus: loc(two.engine, 'body', to) } });
const caret = (at: number) => range([LINE, at], [LINE, at]);
const act = (kind: string, where: (two: Two) => object, payload: object = {}) => async (two: Two) => (await two.edit(kind, { ...payload, ...where(two) })).status;
const nowhere = () => ({});
/** A suggestion to delete, then what is decided about it. */
const decided = (kind: string, by: object, from: Place, to: Place) => async (two: Two) => {
  const struck = await two.edit('deleteForward', { ...by, ...range(from, to)(two) });
  const revisionId = two.engine.proposalEngine.listRevisions().find((each) => each.kind === 'deletion')!.revisionId;
  return [struck.status, (await two.edit(kind, { revisionId, expectVersion: two.engine.proposalEngine.version() })).status].join();
};
/** Offsets count as everybody reads the line: the block, then `nSeed`. */
const ACTS: Record<string, (two: Two) => Promise<unknown>> = {
  'the author types on': act('insertText', nowhere, { text: 'mo' }),
  'the author deletes the letter': act('deleteBackward', nowhere),
  ...Object.fromEntries([0, 1, 2, 3, 6].map((at) => [`a letter at ${at}`, act('insertText', caret(at), { text: 'x' })])),
  ...Object.fromEntries([1, 2, 4, 6].map((at) => [`Backspace at ${at}`, act('deleteBackward', caret(at))])),
  ...Object.fromEntries([1, 2, 6].map((at) => [`Delete at ${at}`, act('deleteForward', caret(at))])),
  ...Object.fromEntries([0, 2, 3, 6].map((at) => [`Enter at ${at}`, act('paragraphBreak', caret(at))])),
  ...Object.fromEntries(([[1, 3], [2, 4], [1, 6]] as const).map(([from, to]) => [`a word over ${from} to ${to}`, act('insertText', range([LINE, from], [LINE, to]), { text: 'word' })])),
  'bold over the letter and the next': act('toggleMark', range([LINE, 1], [LINE, 3]), { mark: { type: 'bold' } }),
  'bold over the whole line': act('toggleMark', range([LINE, 1], [LINE, 6]), { mark: { type: 'bold' } }),
  'deleted as a suggestion': act('deleteForward', range([LINE, 1], [LINE, 4]), { suggesting: ADA }),
  'typed as a suggestion': act('insertText', caret(2), { text: 'x', suggesting: ADA }),
  'from the line before into it': act('deleteForward', range([0, 3], [LINE, 3])),
  'from it into the line behind': act('deleteForward', range([LINE, 2], [LINE + 1, 2])),
  'the line behind joined': act('deleteBackward', range([LINE + 1, 0], [LINE + 1, 0])),
  'the line before joined': act('deleteForward', range([0, 6], [0, 6])),
  'centered': act('setParagraphAttrs', caret(3), { attrs: { alignment: 'center' } }),
  'a picture': act('insertImage', caret(2), { image: { src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', size: { width: 228600, height: 114300 } } }),
  'another table': act('insertTable', caret(3), { rows: 1, columns: 1 }),
  'the line before struck out with its end, then accepted': decided('acceptRevision', { suggesting: ADA }, [0, 0], [LINE, 0]),
  'the line before struck out with its end, then rejected': decided('rejectRevision', { suggesting: ADA }, [0, 0], [LINE, 0]),
  'words struck out, then accepted': decided('acceptRevision', { suggesting: ADA }, [LINE, 1], [LINE, 4]),
  'words struck out over the end, then accepted': decided('acceptRevision', { suggesting: ADA }, [LINE, 2], [LINE + 1, 2]),
  'a comment on the letter and the next': async (two) => (await two.edit('addComment', { ranges: [{ story: 'body', start: loc(two.engine, 'body', [LINE, 1]), end: loc(two.engine, 'body', [LINE, 3]) }], author: 'Ada', date: ADA.date, body: 'said', expectVersion: two.engine.proposalEngine.version() })).status,
  'every e replaced': async (two) => (await two.edit('replaceMatches', { targets: [[2, 3], [3, 4]].map(([from, to]) => { const { kind: _, ...target } = two.target('body', [LINE, from! + 1], [LINE, to! + 1]); return target; }), text: 'o', expectVersion: two.engine.proposalEngine.version() })).status,
  'two lines pasted in front': act('pasteFragment', caret(0), { fragment: { paragraphs: [{ text: 'P' }] } }),
  'a word pasted over the letter': act('pasteFragment', range([LINE, 1], [LINE, 2]), { fragment: { paragraphs: [{ text: 'pasted' }] } }),
  ...Object.fromEntries([['', 'end', 0], ['new', 'end', 0], ['', 'end', LINE], ['new', 'end', LINE]].map(([text, at, line]) => [`a line of ${text ? 'text' : 'nothing'} by a program behind line ${line}`,
    async (two: Two) => (await two.steps([{ op: 'insertParagraphs', target: { story: 'body', paraId: spans(two.engine, 'body')[line as number]!.paraId }, at, paragraphs: [{ text }] }])).status])),
  'two edits by a program': async (two) => (await two.steps([{ op: 'replaceText', target: two.target('body', [LINE, 1], [LINE, 3]), text: 'pq' }, { op: 'insertText', target: two.target('body', [LINE, 4], [LINE, 5]), at: 'end', text: 'z' }])).status,
};

/** Acts that leave the text there as it is in any document: a key at the edge of a block among them. */
const DOES_NOTHING = new Set([...['a comment on the letter and the next', 'the line before struck out with its end, then rejected'].flatMap((name) => Object.keys(BLOCKS).map((block) => `${name} ${block}`)), ...Object.keys(BLOCKS).map((block) => `the line before joined ${block}`), ...['a table', 'a suggested table', 'a control around a line'].map((block) => `Backspace at 1 ${block}`)]);

/** Without the names and numbers that differ from one document to the next. */
const plain = (xml: string) => xml.replace(/ (w14:paraId|w14:textId|w:rsid\w*|w:id|w:date)="[^"]*"/g, '');
async function savedFrom(source: string, state: Uint8Array) {
  const { rezipPartsToArrayBuffer, toBytes } = await import('../docx/rezip/parts');
  const session = await createYrsSession({ clientId: 8501 });
  try {
    session.openDocx(new Uint8Array(rezipPartsToArrayBuffer(new Map([
      ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
      ['_rels/.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDoc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
      ['word/document.xml', toBytes(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${source}<w:sectPr/></w:body></w:document>`)],
    ]))), false);
    session.loadState(state);
    return new TextDecoder().decode(unzipContainer(new Uint8Array((await saveYrsDocx(session)).bytes))['word/document.xml']);
  } finally { session.destroy(); }
}

const PICTURE = { src: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', widthEmu: 381000, heightEmu: 190500 };
/** What the other one of the two does, where this one has the lower number: the letter comes from the colleague. */
const MINE: Record<string, [kind: string, payload: object]> = {
  'a table': ['insertTable', { rows: 1, columns: 2 }], 'a suggested table': ['insertTable', { rows: 1, columns: 2, suggesting: ADA }], 'a page break': ['insertPageBreak', {}],
};

/** Everybody reads the same, both files are one, and the stored state opens as a page. */
async function agree(two: Awaited<ReturnType<typeof pair>>, source: string) {
  two.colleague.applyUpdate(two.engine.encodeStateAsUpdate(two.colleague.encodeStateVector()));
  expect(read(two.colleague)).toBe(read(two.engine));
  expect(await savedFrom(source, two.colleague.encodeState())).toBe(await savedFrom(source, two.engine.encodeState()));
  const { client, engine } = await openWorker(source, 'command', { state: two.engine.encodeState(), version: 0, throughSeq: 0 } as never);
  try { expect(read(engine)).toBe(read(two.engine)); } finally { client.destroy(); }
}

test.each(Object.keys(MINE))('the colleague types the letter, and %s comes from here', async (block) => {
  const source = paragraph('Before') + paragraph('Seed') + paragraph('Last'), two = await pair(source), one = await open(block, false);
  try {
    await two.edit(MINE[block]![0], { ...MINE[block]![1], selection: { anchor: loc(two.engine, 'body', [LINE, 0]), focus: loc(two.engine, 'body', [LINE, 0]) } });
    await two.meanwhile((colleague) => { colleague.insertText(loc(colleague, 'body', [LINE, 0]), 'n'); }, 'body', false);
    expect(read(two.engine)).toBe(read(one.engine));
    await agree(two, source);
  } finally { two.destroy(); one.destroy(); }
}, 30_000);

test.each(['from here', 'from the colleague'])('a letter %s and a picture that gets a line of its own there', async (letter) => {
  const source = paragraph('Before') + paragraph('Seed') + paragraph('Last'), two = await pair(source);
  const picture = (session: YrsSession) => { session.insertImage(loc(session, 'body', [LINE, 0]), PICTURE); session.splitParagraph(loc(session, 'body', [LINE, 1])); };
  try {
    if (letter === 'from here') {
      await two.edit('insertText', { text: 'n', ...range([LINE, 0], [LINE, 0])(two as never) });
      await two.meanwhile(picture, 'body', false);
    } else {
      await two.edit('insertImage', { image: { src: PICTURE.src, size: { width: 381000, height: 190500 } }, ...range([LINE, 0], [LINE, 0])(two as never) });
      await two.edit('paragraphBreak', range([LINE, 1], [LINE, 1])(two as never));
      await two.meanwhile((colleague) => { colleague.insertText(loc(colleague, 'body', [LINE, 0]), 'n'); }, 'body', false);
    }
    expect([...read(two.engine)].filter((unit) => unit === 'n')).toHaveLength(1);
    await agree(two, source);
    expect((await two.edit('insertText', { text: 'x', ...range([LINE, 0], [LINE, 0])(two as never) })).status).toBe('applied');
  } finally { two.destroy(); }
}, 30_000);

describe.each(Object.keys(BLOCKS))('a letter and %s at the start of one line', (block) => {
  test('read alike by both, in the stored state and in every file', async () => {
    const [two, one] = [await open(block, true), await open(block, false)];
    try {
      expect(read(two.engine)).toBe(read(one.engine));
      two.colleague.applyUpdate(two.engine.encodeStateAsUpdate(two.colleague.encodeStateVector()));
      expect(read(two.colleague)).toBe(read(two.engine));
      const [mine, theirs] = [await savedFrom(two.source, two.engine.encodeState()), await savedFrom(two.source, two.colleague.encodeState())];
      expect(theirs).toBe(mine);
      expect(plain(mine)).toBe(plain(await savedFrom(one.source, one.engine.encodeState())));
      const { client, engine } = await openWorker(two.source, 'command', { state: two.engine.encodeState(), version: 0, throughSeq: 0 } as never).catch((error) => { throw new Error(`The stored state does not open: ${String(error)}`); });
      try { expect(read(engine)).toBe(read(two.engine)); } finally { client.destroy(); }
    } finally { two.destroy(); one.destroy(); }
  }, 30_000);

  test.each(Object.keys(ACTS))('%s', async (name) => {
    const [two, one] = [await open(block, true), await open(block, false)];
    try {
      two.engine.addUndoBoundary();
      const before = read(two.engine), hung = notes(two.engine).join();
      const [status, expected] = [await ACTS[name]!(two), await ACTS[name]!(one)];
      expect({ status, text: read(two.engine) }).toEqual({ status: expected, text: read(one.engine) });
      expect({ name, does: read(two.engine) !== before }).toEqual({ name, does: !DOES_NOTHING.has(`${name} ${block}`) });
      const drawn = ({ objects }: ReturnType<Two['frame']>) => objects.map(({ kind, rects }) => [kind, ...rects.map(({ pageIndex, x, y, width, height }) => [pageIndex, x, y, width, height].map(Math.round).join())]);
      expect(drawn(two.frame())).toEqual(drawn(one.frame()));
      two.colleague.applyUpdate(two.engine.encodeStateAsUpdate(two.colleague.encodeStateVector()));
      expect(read(two.colleague)).toBe(read(two.engine));
      const after = notes(two.engine), here = read(two.engine);
      expect(after).toEqual(notes(one.engine));
      if (here === before && hung === after.join() && !name.includes(', then ')) return;
      for (const [turn, wanted] of [['undo', before], ['redo', here], ['undo', before]] as const) {
        // An act of two steps is taken back in two.
        for (let steps = name.includes(', then ') ? 2 : 1; steps > 0; steps--) for (const each of [two, one]) expect((await each.edit(turn)).status).toBe('applied');
        expect({ turn, text: read(two.engine) }).toEqual({ turn, text: wanted });
        expect(notes(two.engine)).toEqual(notes(one.engine));
        two.colleague.applyUpdate(two.engine.encodeStateAsUpdate(two.colleague.encodeStateVector()));
        expect(read(two.colleague)).toBe(wanted);
      }
    } finally { two.destroy(); one.destroy(); }
  }, 30_000);

  test('both go on for long before they meet, and nothing of it is lost', async () => {
    const source = paragraph('Before') + paragraph('Seed') + paragraph('Last');
    const mine = 'one writes on and on here', next = 'and begins a line', theirs = 'another one does the same', below = 'further down';
    /** With the block, or the same course without one. */
    const course = async (put: boolean) => {
      const two = await pair(source);
      // Here: letter by letter from the start of the line, a word taken back, and a line more.
      await two.choose('body', [[LINE, 0], [LINE, 0]]);
      for (const letter of `n${mine}xyz`) expect((await two.edit('insertText', { text: letter })).status).toBe('applied');
      for (let count = 0; count < 3; count++) await two.edit('deleteBackward');
      await two.edit('paragraphBreak');
      for (const letter of next) await two.edit('insertText', { text: letter });
      // The colleague, who sees nothing of it: the block, then letters behind it, in it and in the last line.
      await two.meanwhile((colleague) => {
        if (put) BLOCKS[block]!(colleague);
        [...theirs].forEach((letter, at) => colleague.insertText(loc(colleague, 'body', [LINE, (put ? 1 : 0) + at]), letter));
        const inside = colleague.storyIds().find((story) => story.startsWith('body:'));
        if (inside) [...'within'].forEach((letter, at) => colleague.insertText(loc(colleague, inside, [0, at]), letter));
        [...below].forEach((letter, at) => colleague.insertText(loc(colleague, 'body', [LINE + 1, at]), letter));
      }, 'body', false);
      return two;
    };
    const [two, without] = [await course(true), await course(false)];
    const text = (session: Session) => read(session).replace(/<(table|blockSdt|pageBreak) [^>]*>/g, '');
    try {
      for (const part of ['Before/', `n${mine}/`, next, theirs, 'Seed/', `${below}Last/`, ...block === 'a page break' ? [] : ['within']]) expect(read(two.engine)).toContain(part);
      expect(read(two.engine).match(/<(table|blockSdt|pageBreak) /g)).toHaveLength(1);
      expect(text(two.engine)).toBe(text(without.engine));
      await agree(two, source);
      // Together again, each still writes where it would without the block.
      for (const each of [two, without]) {
        expect((await each.edit('insertText', { text: '!' })).status).toBe('applied');
        await each.meanwhile((colleague) => { colleague.insertText(loc(colleague, 'body', [0, 0]), 'again '); }, 'body');
      }
      expect(text(two.engine)).toBe(text(without.engine));
      expect(text(two.engine)).toStartWith('again Before/');
      await agree(two, source);
    } finally { two.destroy(); without.destroy(); }
  }, 60_000);

  test('taken back by either', async () => {
    const two = await open(block, true);
    try {
      const both = read(two.engine);
      await two.edit('undo');
      expect(read(two.engine)).toBe(both.replace('n', ''));
      await two.edit('redo');
      expect(read(two.engine)).toBe(both);
      // No key takes back a control that was put in by a call.
      if (block === 'a control around a line') return;
      await two.meanwhile((colleague) => { colleague.undo(); }, 'body');
      expect(read(two.engine)).toBe('Before/nSeed/Last/');
    } finally { two.destroy(); }
  }, 30_000);
});

/** Random acts of two people who see each other's only now and then. The worker goes on, and both hold one document at every meeting. */
async function course(from: number, meetings: number) {
  let seed = from;
  const pick = (below: number) => { seed = (Math.imul(seed, 1103515245) + 12345) >>> 0; return (seed >>> 8) % below; };
  const source = ['one', 'two words', '', 'four'].map(paragraph).join(''), two = await pair(source), told: string[] = [];
  /** Mostly the start of a line, where what two people do meets. */
  const at = (session: Session): Place => {
    const lines = spans(session, 'body'), line = pick(lines.length);
    return [line, pick(3) ? 0 : pick(lines[line]!.length + 1)];
  };
  const end = (session: Session, [line, offset]: Place): Place => [line, Math.min(spans(session, 'body')[line]!.length, offset + 1 + pick(3))];
  const theirs: Record<string, (colleague: YrsSession) => void> = {
    types: (c) => { c.insertText(loc(c, 'body', at(c)), 'xyz'.slice(pick(3))); },
    'puts in a table': (c) => { c.insertTable(loc(c, 'body', at(c)), 1, 1); },
    'suggests a table': (c) => { c.insertTable(loc(c, 'body', at(c)), 1, 1, ADA); },
    'puts in a page break': (c) => { c.insertPageBreak(loc(c, 'body', at(c))); },
    'ends a line': (c) => { c.splitParagraph(loc(c, 'body', at(c))); },
    deletes: (c) => { const from = at(c), to = end(c, from); if (to[1] > from[1]) c.deleteRange({ story: 'body', start: loc(c, 'body', from), end: loc(c, 'body', to) }); },
    'deletes over a line end': (c) => { const line = pick(Math.max(1, spans(c, 'body').length - 1)); if (spans(c, 'body').length > 1) c.deleteRange({ story: 'body', start: loc(c, 'body', [line, spans(c, 'body')[line]!.length]), end: loc(c, 'body', [line + 1, 0]) }); },
    undoes: (c) => { c.undo(); },
  };
  const here = () => { const place = loc(two.engine, 'body', at(two.engine)); return { anchor: place, focus: place }; };
  const mine: Record<string, () => Promise<{ status: string }>> = {
    type: () => two.edit('insertText', { text: 'nmo'.slice(pick(3)), selection: here() }),
    'put in a table': () => two.edit('insertTable', { rows: 1, columns: 1, selection: here() }),
    'end a line': () => two.edit('paragraphBreak', { selection: here() }),
    delete: () => { const from = at(two.engine); return two.edit('deleteForward', range(from, end(two.engine, from))(two as never)); },
    'delete back': () => two.edit('deleteBackward', { selection: here() }),
    undo: () => two.edit('undo'),
  };
  const one = <T,>(all: Record<string, T>): [string, T] => Object.entries(all)[pick(Object.keys(all).length)]!;
  try {
    for (let meeting = 0; meeting < meetings; meeting++) {
      for (let acts = pick(4); acts > 0; acts--) { const [name, act] = one(mine); told.push(`I ${name}: ${(await act()).status}`); }
      await two.meanwhile((colleague) => {
        for (let acts = 1 + pick(3); acts > 0; acts--) { const [name, act] = one(theirs); try { act(colleague); told.push(name); } catch (error) { told.push(`${name}: refused, ${String(error).slice(0, 50)}`); } }
      }, 'body', pick(3) === 0);
      two.colleague.applyUpdate(two.engine.encodeStateAsUpdate(two.colleague.encodeStateVector()));
      expect({ told: told.slice(-8), text: read(two.colleague) }).toEqual({ told: told.slice(-8), text: read(two.engine) });
    }
    await agree(two, source);
  } catch (error) { throw new Error(`Seed ${from}: ${told.join(', ')}\n${String((error as Error)?.message ?? error)}`, { cause: error }); } finally { two.destroy(); }
}

test('whatever two people do at one moment, both read one document and it opens again', async () => {
  const first = Number(process.env.SEED ?? 20270102), courses = Number(process.env.COURSES ?? 12);
  for (let count = 0; count < courses; count++) await course(first + count * 7919, 10);
}, 300_000);
