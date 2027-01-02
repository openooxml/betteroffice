import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadOpcWasm } from '../wasm/opc';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { createYrsSession, type YrsLoc, type YrsSession, type YrsStorySegment } from './index';
import type { DocxCommandCheckpoint, DocxCommandEnvelope } from './residentCommandProtocol';
import type { ResidentEngineSession } from './residentEngineSession';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';
import { preloadEditWasm } from './wasm/index';

const TIMEOUT = 120_000;
const file = (path: string) => new Uint8Array(readFileSync(resolve(process.cwd(), path)));
let startWorker: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  await preloadEditWasm(file('packages/docx/src/wasm/generated/edit/docx_edit_bg.wasm'));
  await preloadOpcWasm(file('packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm'));
  startWorker = await residentWorkerFactory();
}, 30_000);
const IMAGE = { id: 'colleague', src: 'data:image/png;base64,', widthEmu: 381000, heightEmu: 190500 };
const paragraph = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const LINES = paragraph('Seed') + paragraph('Next');
const BODY = LINES + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${LINES}</w:tc></w:tr></w:tbl>` +
  `<w:sdt><w:sdtPr><w:id w:val="5"/><w:tag w:val="box"/></w:sdtPr><w:sdtContent>${LINES}</w:sdtContent></w:sdt>` + paragraph('Last');
const PLACES = ['body', 'cell', 'control'] as const;

type Place = [paragraph: number, offset: number];
type Act = (colleague: YrsSession, story: string) => void;
type Session = YrsSession | ResidentEngineSession;
const spans = (session: Session, story: string) => 'paragraphSpans' in session ? session.paragraphSpans(story) : session.geometryReader.paragraphSpans(story);
const loc = (session: Session, story: string, [index, offset]: Place): YrsLoc => ({ story, paraId: spans(session, story)[index]!.paraId, offset });
const range = (session: Session, story: string, from: Place, to: Place) =>
  ({ story, start: loc(session, story, from), end: loc(session, story, to) });
const types = (place: Place, text = 'XY'): Act => (colleague, story) => { colleague.insertText(loc(colleague, story, place), text); };
const deletes = (from: Place, to: Place): Act => (colleague, story) => { colleague.deleteRange(range(colleague, story, from, to)); };
const shown = (segments: YrsStorySegment[], mark = '\0') => segments.map((segment) => segment.kind === 'pilcrow' ? '/'
  : segment.kind !== 'text' ? '#' : JSON.stringify(segment.attributes).includes(mark) ? `[${segment.text}]` : segment.text).join('').replaceAll('][', '');

const SESSION = 'range-ends';
const envelope = (seq: number, version: number, kind: string, payload: unknown, incarnation = 1): DocxCommandEnvelope =>
  ({ session: SESSION, incarnation, seq, basis: { epoch: 1, version }, kind, payload: payload as never });

/** The ways an update of somebody else comes to a worker. */
type Way = 'command' | 'chunks' | 'request';
const WAYS: Way[] = ['command', 'chunks', 'request'];

async function openWorker(bodyXml: string, way: Way = 'command', lost?: DocxCommandCheckpoint) {
  const worker = startWorker(8301);
  const client = new DocxSourceWorkerClient(worker);
  const bytes = new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
    ['_rels/.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDoc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
    ['word/document.xml', toBytes(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${bodyXml}<w:sectPr/></w:body></w:document>`)],
  ])));
  await client.openSource({ bytes, ...(lost ? { state: lost.state } : {}), ...(way === 'request' ? {} : { collaboration: { clientId: 8301 } }) });
  const engine = worker.sessions[0]!;
  await client.commandInit({
    session: SESSION, incarnation: 1, epoch: 1, readOnly: false, fonts: [file('crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf')],
    layoutInput: JSON.stringify({ bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
      measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' }, fontChains: { 'liberation sans|0|0': [0] } }, renderEnv: {} }),
    fontRegistrationSlots: true, layoutWithRegions: true, layoutRevision: 1, extras: JSON.stringify({ fontChains: { 'liberation sans|0|0': [0] } }),
    ...(lost ? { incarnation: 2, version: lost.version, throughSeq: lost.throughSeq, recoveryState: lost.recoveryState } : {}),
  });
  return { client, engine };
}

/** Two people in one document: this one through the worker, the colleague through a session of their own. */
async function pair(bodyXml = BODY, way: Way = 'command') {
  const opened = await openWorker(bodyXml, way);
  const { client, engine } = opened;
  const colleague = await createYrsSession({ clientId: 8401 });
  colleague.loadState(engine.encodeState());
  let seq = 0, version = 0;
  const ids = engine.geometryReader.storyIds();
  const cell = ids.find((id) => id.startsWith('body:t'))!;
  const control = ids.find((id) => id !== cell && id.startsWith('body:'))!;
  return {
    ...opened, colleague, stories: { body: 'body', cell, control },
    /** `afterSeq` names the command whose selection this one works on. */
    edit: async (kind: string, payload: unknown = {}, afterSeq?: number, inputTime?: number) => {
      const own = ++seq;
      const ack = await client.edit({ ...envelope(own, version, kind, payload), ...(afterSeq === undefined ? {} : { afterSeq }), ...(inputTime === undefined ? {} : { inputTime }) });
      version = ack.version;
      // Others are shown the two positions, so these say what this one has selected.
      for (const at of ack.selection ? [ack.selection.anchor, ack.selection.focus] : []) {
        if (at.sticky) expect({ kind, at: engine.resolveStickyPosition({ story: at.story, encoded: at.sticky }) }).toEqual({ kind, at: { story: at.story, paraId: at.paraId, offset: at.offset } });
      }
      return { ...ack.outcomes.find((outcome) => outcome.seq === own)!, selection: ack.selection! };
    },
    choose(story: string, [from, to]: [Place, Place], back = false) {
      const [anchor, focus] = [loc(engine, story, from), loc(engine, story, to)];
      return this.edit('select', { selection: back ? { anchor: focus, focus: anchor } : { anchor, focus } });
    },
    target: (story: string, from: Place, to: Place) => {
      const [start, end] = [loc(engine, story, from), loc(engine, story, to)];
      return { kind: 'range' as const, story, start: { paraId: start.paraId, offset: start.offset }, end: { paraId: end.paraId, offset: end.offset }, view: 'accepted' as const };
    },
    steps(steps: unknown[]) { return this.edit('applyEdits', { request: { expectVersion: engine.proposalEngine.version(), steps } }); },
    /** `seen`: whether the colleague had read what this one did before. */
    async meanwhile(act: Act, story: string, seen = true) {
      if (seen) colleague.applyUpdate(engine.encodeStateAsUpdate(colleague.encodeStateVector()));
      act(colleague, story);
      const update = colleague.encodeStateAsUpdate(engine.encodeStateVector());
      if (way === 'request') { await client.applyRemoteUpdate(update); return; }
      const merged = await client.edit(way === 'command' ? envelope(++seq, version, 'applyRemoteUpdate', { update: update.slice().buffer })
        : envelope(++seq, version, 'applyRemoteUpdateChunks', { updates: [update.slice().buffer] }));
      version = merged.version;
    },
    /** The two lines of a story, without what the body holds behind them. */
    text: (story: string, mark?: string) => shown(engine.storySegments(story), mark).replace(/#+\/?Last\/$/, ''),
    destroy: () => { colleague.destroy(); client.destroy(); },
  };
}

const WORD: [Place, Place] = [[0, 1], [0, 3]];
const ACTS: [name: string, chosen: [Place, Place], act: Act, between: string, left: string][] = [
  ['typed right behind it', WORD, types([0, 3]), 'SeeXYd/Next/', 'SXYd/Next/'],
  ['typed right in front of it', WORD, types([0, 1]), 'SXYeed/Next/', 'SXYd/Next/'],
  ['typed inside it', WORD, types([0, 2]), 'SeXYed/Next/', 'Sd/Next/'],
  ['pressed Enter behind it', WORD, (colleague, story) => { colleague.splitParagraph(loc(colleague, story, [0, 3])); }, 'See/d/Next/', 'S/d/Next/'],
  ['put a picture behind it', WORD, (colleague, story) => { colleague.insertImage(loc(colleague, story, [0, 3]), IMAGE); }, 'See#d/Next/', 'S#d/Next/'],
  ['deleted its last letter', WORD, deletes([0, 2], [0, 3]), 'Sed/Next/', 'Sd/Next/'],
  ['deleted its first letter', WORD, deletes([0, 1], [0, 2]), 'Sed/Next/', 'Sd/Next/'],
  ['typed over its last letter and the next', WORD, (colleague, story) => { colleague.replaceRange(range(colleague, story, [0, 2], [0, 4]), 'XY'); }, 'SeXY/Next/', 'SXY/Next/'],
  ['typed over its first letter and the one before', WORD, (colleague, story) => { colleague.replaceRange(range(colleague, story, [0, 0], [0, 2]), 'XY'); }, 'XYed/Next/', 'XYd/Next/'],
  ['deleted its last letter and typed there', WORD, (colleague, story) => { deletes([0, 2], [0, 3])(colleague, story); types([0, 2])(colleague, story); }, 'SeXYd/Next/', 'SXYd/Next/'],
  ['typed behind a line chosen with its end', [[0, 0], [1, 0]], types([1, 0]), 'Seed/XYNext/', 'XYNext/'],
  ['typed at the end of a line chosen to its end', [[0, 0], [0, 4]], types([0, 4]), 'SeedXY/Next/', 'XY/Next/'],
  ['joined the next line to a line chosen with its end', [[0, 0], [1, 0]], deletes([0, 4], [1, 0]), 'SeedNext/', 'Next/'],
  ['centred the line chosen with its end and typed behind it', [[0, 0], [1, 0]], (colleague, story) => {
    colleague.setParagraphAttrs(range(colleague, story, [0, 0], [0, 4]), { alignment: 'center' }); types([1, 0])(colleague, story);
  }, 'Seed/XYNext/', 'XYNext/'],
  ['typed behind a stretch over two lines', [[0, 2], [1, 2]], types([1, 2]), 'Seed/NeXYxt/', 'SeXYxt/'],
  ['typed in front of a stretch over two lines', [[0, 2], [1, 2]], types([0, 2]), 'SeXYed/Next/', 'SeXYxt/'],
  ['typed in front of a stretch from the first letter', [[0, 0], [0, 2]], types([0, 0]), 'XYSeed/Next/', 'XYed/Next/'],
];

for (const [name, chosen, act, between, left] of ACTS) test(`a colleague ${name}: Delete takes what was chosen and nothing else`, async () => {
  for (const back of [false, true]) {
    const two = await pair(BODY, back ? 'command' : 'request');
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        await two.choose(story, chosen, back);
        await two.meanwhile(act, story);
        expect({ place, back, text: two.text(story) }).toEqual({ place, back, text: between });
        expect((await two.edit(back ? 'deleteBackward' : 'deleteForward')).status).toBe('applied');
        expect({ place, back, text: two.text(story) }).toEqual({ place, back, text: left });
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('deleted letters right beside a choice change nothing', async () => {
  for (const [name, chosen, act, between, left] of ACTS.slice(0, 6)) {
    const two = await pair();
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        // Letters that came and went before, on both sides of `ee` and inside it, by either person.
        for (const offset of [1, 2, 3]) {
          await two.choose(story, [[0, offset], [0, offset]]);
          await two.edit('insertText', { text: 'zz' });
          for (let press = 0; press < 2; press++) await two.edit('deleteBackward');
          await two.meanwhile(types([0, offset], 'yy'), story);
          await two.meanwhile(deletes([0, offset], [0, offset + 2]), story);
        }
        expect({ name, text: two.text(story) }).toEqual({ name, text: 'Seed/Next/' });
        await two.choose(story, chosen);
        await two.meanwhile(act, story);
        expect({ name, place, text: two.text(story) }).toEqual({ name, place, text: between });
        await two.edit('deleteForward');
        expect({ name, place, text: two.text(story) }).toEqual({ name, place, text: left });
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('what a colleague typed behind a choice stays out of everything done to it', async () => {
  const rows: [kind: string, payload: unknown, left: string, mark?: string][] = [
    ['insertText', { text: 'N' }, 'SNXYd/Next/'],
    ['replaceSelection', { text: '' }, 'SXYd/Next/'],
    ['pasteFragment', { fragment: { paragraphs: [{ text: 'pq' }] } }, 'SpqXYd/Next/'],
    ['toggleMark', { mark: { type: 'bold' } }, 'S[ee]XYd/Next/', 'bold'],
    ['paragraphBreak', {}, 'S/XYd/Next/'],
  ];
  for (const [kind, payload, left, mark] of rows) {
    const two = await pair();
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        await two.choose(story, WORD);
        await two.meanwhile(types([0, 3]), story);
        const { status, reason } = await two.edit(kind, payload) as { status: string; reason?: string };
        expect({ kind, place, status, reason, text: two.text(story, mark) }).toEqual({ kind, place, status: 'applied', reason: undefined, text: left });
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('letters a colleague types in turn around a chosen one do not hide it', async () => {
  const two = await pair(paragraph('xPOy') + paragraph('Last'));
  const { body } = two.stories;
  try {
    await two.choose(body, [[0, 1], [0, 3]]);
    await two.meanwhile((colleague, story) => {
      deletes([0, 1], [0, 2])(colleague, story);
      types([0, 1], 'abc')(colleague, story);
      types([1, 4], 'd')(colleague, story);
      types([0, 5], 'e')(colleague, story);
    }, body);
    expect(shown(two.engine.storySegments(body))).toBe('xabcOey/Lastd/');
    await two.edit('deleteForward');
    expect(shown(two.engine.storySegments(body))).toBe('xabcey/Lastd/');
  } finally { two.destroy(); }
}, TIMEOUT);

test('what a colleague writes between a choice and what one\'s own program wrote beside it stays', async () => {
  for (const way of WAYS) for (const [at, between, left] of [['end', 'SeePXd/Next/', 'SPXd/Next/'], ['start', 'SXPeed/Next/', 'SXPd/Next/']] as const) for (const kind of ['deleteForward', 'deleteBackward']) {
    const two = await pair(BODY, way);
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        await two.choose(story, WORD);
        await two.steps([{ op: 'insertText', target: at === 'end' ? two.target(story, [0, 2], [0, 3]) : two.target(story, [0, 0], [0, 1]), at: 'end', text: 'X' }]);
        await two.meanwhile(types([0, at === 'end' ? 3 : 2], 'P'), story);
        expect({ way, at, text: two.text(story) }).toEqual({ way, at, text: between });
        await two.edit(kind);
        expect({ way, at, text: two.text(story) }).toEqual({ way, at, text: left });
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('a long text of a colleague behind a choice stays whole', async () => {
  const two = await pair();
  const { body } = two.stories;
  const long = 'abcdefghij'.repeat(400);
  try {
    await two.choose(body, WORD);
    await two.meanwhile((colleague, story) => {
      deletes([0, 2], [0, 3])(colleague, story);
      types([0, 2], long)(colleague, story);
      for (const offset of [3000, 2000, 1000]) colleague.splitParagraph(loc(colleague, story, [0, offset]));
      types([0, 2], 'XY')(colleague, story);
    }, body);
    const text = two.text(body);
    expect(text).toHaveLength(long.length + 'SeXYd/Next/'.length + 3);
    await two.edit('deleteForward');
    expect(two.text(body)).toBe(text.replace('e', ''));
  } finally { two.destroy(); }
}, TIMEOUT);

test('a link and a comment get the range that was chosen', async () => {
  const two = await pair();
  try {
    for (const place of PLACES) {
      const story = two.stories[place];
      const { selection } = await two.choose(story, WORD);
      await two.meanwhile(types([0, 3]), story);
      expect((await two.client.documentRead({ kind: 'commentSelectionRange', selection })).value).toMatchObject({ story, start: { offset: 1 }, end: { offset: 3 } });
      expect((await two.edit('setHyperlink', { selection, hyperlink: { href: 'https://example.com' }, expectVersion: two.engine.proposalEngine.version() })).status).toBe('applied');
      expect(two.text(story, 'example.com')).toBe('S[ee]XYd/Next/');
    }
  } finally { two.destroy(); }
}, TIMEOUT);

test('a choice whose text a colleague took out is a caret after one key', async () => {
  for (const kind of ['deleteForward', 'deleteBackward'] as const) for (const back of [false, true]) {
    const two = await pair();
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        await two.choose(story, WORD, back);
        await two.meanwhile(deletes(...WORD), story);
        expect(two.text(story)).toBe('Sd/Next/');
        expect((await two.edit(kind)).status).toBe('noop');
        expect(two.text(story)).toBe('Sd/Next/');
        expect((await two.edit(kind)).status).toBe('applied');
        expect(two.text(story)).toBe(kind === 'deleteForward' ? 'S/Next/' : 'd/Next/');
      }
    } finally { two.destroy(); }
  }
  const two = await pair();
  try {
    const { body, cell, control } = two.stories;
    for (const [story, kind, payload, left] of [
      [body, 'deleteForward', { count: 2 }, 'S/Next/'], [cell, 'insertText', { text: 'N' }, 'SNd/Next/'],
      [control, 'pasteFragment', { fragment: { paragraphs: [{ text: 'pq' }] } }, 'Spqd/Next/'],
    ] as const) {
      await two.choose(story, WORD);
      await two.meanwhile(deletes(...WORD), story);
      expect((await two.edit(kind, payload)).status).toBe('applied');
      expect(two.text(story)).toBe(left);
      if (kind !== 'insertText') continue;
      await two.edit('insertText', { text: 'M' });
      expect(two.text(story)).toBe('SNMd/Next/');
    }
  } finally { two.destroy(); }
}, TIMEOUT);

test('a word deleted by Control+Backspace or Control+Delete beside a choice a colleague took out stays, once', async () => {
  for (const [kind, direction, left] of [['deleteBackward', 'backward', 'd/Next/'], ['deleteForward', 'forward', 'S/Next/']] as const) {
    const two = await pair();
    try {
      for (const [index, place] of PLACES.entries()) {
        const story = two.stories[place];
        await two.choose(story, WORD);
        await two.meanwhile(deletes(...WORD), story);
        for (const time of [1, 2]) {
          const inputTime = 100 * index + time;
          const extended = await two.edit('navigate', { unit: 'word', direction, extend: true }, undefined, inputTime);
          expect((await two.edit(kind, {}, extended.seq, inputTime)).status).toBe(time === 1 ? 'noop' : 'applied');
          expect(two.text(story)).toBe(time === 1 ? 'Sd/Next/' : left);
        }
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('a key that names one\'s own deletion works on a caret, whatever a colleague typed elsewhere since', async () => {
  for (const way of WAYS) {
    const two = await pair(BODY, way);
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        await two.choose(story, WORD);
        const { seq } = await two.steps([{ op: 'deleteText', target: two.target(story, [0, 1], [0, 3]) }]);
        await two.meanwhile(types([1, 0], 'P'), story);
        expect((await two.edit('deleteForward', {}, seq)).status).toBe('applied');
        expect({ way, text: two.text(story) }).toEqual({ way, text: 'S/PNext/' });
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('an update that brings nothing makes no difference to what one\'s own program deletes', async () => {
  for (const way of WAYS) for (const named of [false, true]) {
    const two = await pair(BODY, way);
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        await two.choose(story, WORD);
        await two.meanwhile(() => {}, story);
        const { seq } = await two.steps([{ op: 'deleteText', target: two.target(story, [0, 1], [0, 3]) }]);
        expect((await two.edit('deleteForward', {}, named ? seq : undefined)).status).toBe('applied');
        expect({ way, named, text: two.text(story) }).toEqual({ way, named, text: 'S/Next/' });
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('an update that brings nothing leaves a choice to the undo of what one\'s own program did to it', async () => {
  for (const way of WAYS) for (const back of [false, true]) {
    const two = await pair(BODY, way);
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        await two.choose(story, WORD, back);
        await two.steps([{ op: 'deleteText', target: two.target(story, [0, 1], [0, 3]) }]);
        await two.meanwhile(() => {}, story);
        await two.edit('undo');
        await two.edit('deleteForward');
        expect({ way, text: two.text(story) }).toEqual({ way, text: 'Sd/Next/' });
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('a format set at the caret outlives what a colleague types in front of it', async () => {
  for (const way of WAYS) {
    const two = await pair(BODY, way);
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        await two.choose(story, [[0, 3], [0, 3]]);
        await two.edit('toggleMark', { mark: { type: 'bold' } });
        await two.meanwhile(types([0, 0], 'P'), story);
        await two.edit('insertText', { text: 'N' });
        expect({ way, text: two.text(story, 'bold') }).toEqual({ way, text: 'PSee[N]d/Next/' });
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('a caret that one\'s own program leaves between letters of a colleague is where it is said to be', async () => {
  for (const way of WAYS) for (const back of [false, true]) {
    const two = await pair(BODY, way);
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        await two.choose(story, WORD, back);
        await two.meanwhile((colleague, at) => { types([0, 3], 'X')(colleague, at); types([0, 1], 'P')(colleague, at); }, story);
        const { selection } = await two.steps([{ op: 'deleteText', target: two.target(story, [0, 2], [0, 4]) }]);
        expect([selection.anchor.offset, selection.focus.offset]).toEqual([2, 2]);
        await two.edit('deleteBackward');
        expect({ way, back, text: two.text(story) }).toEqual({ way, back, text: 'SXd/Next/' });
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('others are shown what is left of a choice when one\'s own program wrote behind a letter of a colleague', async () => {
  for (const way of WAYS) for (const back of [false, true]) {
    const two = await pair(BODY, way);
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        await two.choose(story, WORD, back);
        await two.meanwhile(types([0, 2], 'P'), story);
        const { selection } = await two.steps([{ op: 'replaceText', target: two.target(story, [0, 3], [0, 4]), text: 'X' }]);
        expect([selection.anchor.offset, selection.focus.offset]).toEqual(back ? [2, 1] : [1, 2]);
        await two.edit('deleteForward');
        expect({ way, back, text: two.text(story) }).toEqual({ way, back, text: 'SPXd/Next/' });
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('a key that names a caret which stood there before the choice works on that', async () => {
  for (const way of WAYS) for (const back of [false, true]) {
    const two = await pair(BODY, way);
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        const caret = await two.choose(story, [[0, 3], [0, 3]]);
        const { seq } = await two.choose(story, WORD, back);
        await two.meanwhile(deletes(...WORD), story);
        // The choice itself is empty, whoever names it.
        expect((await two.edit('deleteForward', {}, seq)).status).toBe('noop');
        await two.choose(story, [[0, 0], [0, 0]]);
        await two.edit('deleteForward', {}, caret.seq);
        expect({ way, text: two.text(story) }).toEqual({ way, text: 'S/Next/' });
      }
      const { body } = two.stories, caret = await two.choose(body, [[1, 3], [1, 3]]);
      await two.choose(body, [[1, 1], [1, 3]], back);
      await two.meanwhile(deletes([1, 1], [1, 3]), body);
      await two.edit('deleteForward', {}, caret.seq);
      expect({ way, text: two.text(body) }).toEqual({ way, text: 'S/N/' });
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('others are shown the caret when a colleague had written into words that one\'s own program took out', async () => {
  for (const way of WAYS) for (const back of [false, true]) {
    const two = await pair(BODY, way);
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        await two.choose(story, WORD, back);
        await two.meanwhile(() => {}, story);
        await two.steps([{ op: 'deleteText', target: two.target(story, [0, 1], [0, 3]) }]);
        await two.meanwhile(types([0, 2], 'P'), story, false);
        expect(two.text(story)).toBe('SPd/Next/');
        const { anchor, focus } = (await two.client.checkpoint()).recoveryState!.selection!;
        const shownThem = [anchor, focus].map(({ story, sticky }) => two.engine.resolveStickyPosition({ story, encoded: sticky! })!.offset);
        expect({ way, back, shownThem }).toEqual({ way, back, shownThem: [anchor.offset, anchor.offset] });
        expect(focus.offset).toBe(anchor.offset);
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('a letter typed after a lost worker goes where the choice was made to', async () => {
  for (const back of [false, true]) {
    const two = await pair();
    let next: Awaited<ReturnType<typeof openWorker>> | undefined;
    try {
      await two.choose('body', WORD, back);
      await two.meanwhile(types([0, 3], 'X'), 'body');
      const lost = await two.client.checkpoint();
      next = await openWorker(BODY, 'command', lost);
      deletes(...WORD)(two.colleague, 'body');
      const merged = await next.client.edit(envelope(lost.throughSeq + 1, lost.version, 'applyRemoteUpdate',
        { update: two.colleague.encodeStateAsUpdate(next.engine.encodeStateVector()).slice().buffer }, 2));
      await next.client.edit(envelope(lost.throughSeq + 2, merged.version, 'insertText', { text: 'N' }, 2));
      expect(shown(next.engine.storySegments('body'))).toStartWith(back ? 'SNXd/' : 'SXNd/');
    } finally { two.destroy(); next?.client.destroy(); }
  }
}, TIMEOUT);

test('others see the caret that is left of a choice a colleague took out, and not what is typed there', async () => {
  for (const back of [false, true]) {
    const two = await pair();
    const { body } = two.stories;
    try {
      await two.choose(body, WORD, back);
      await two.meanwhile(deletes(...WORD), body);
      await two.meanwhile(types([0, 1], 'text'), body);
      const selection = (await two.client.checkpoint()).recoveryState!.selection!;
      const cursor = (at: typeof selection.anchor) => two.colleague.resolveStickyPosition({ story: at.story, encoded: at.sticky! });
      expect(cursor(selection.anchor)).toEqual(cursor(selection.focus));
      expect(two.engine.selection()).toMatchObject({ anchor: { offset: 5 }, head: { offset: 5 } });
      expect((await two.edit('deleteBackward')).status).toBe('noop');
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('two places read one by one are selected with all that stands between them', async () => {
  const two = await pair();
  try {
    for (const place of PLACES) {
      const story = two.stories[place];
      await two.choose(story, WORD);
      await two.meanwhile(types([0, 3], 'XYZ'), story);
      const between = async (from: Place, to: Place) => {
        const version = two.engine.proposalEngine.version();
        const held = (await two.client.documentRead({ kind: 'stickyAnchors', locs: [loc(two.engine, story, from), loc(two.engine, story, to)], version })).value;
        const [anchor, focus] = [from, to].map((at, index) => ({ ...loc(two.engine, story, at), sticky: held[index]!.encoded }));
        await two.edit('select', { selection: { anchor: anchor!, focus: focus! } });
        const now = two.engine.selection()!;
        return [now.anchor.offset, now.head.offset];
      };
      // What the colleague wrote, then the word and that, which ends where the word was chosen to.
      expect(await between([0, 3], [0, 6])).toEqual([3, 6]);
      expect(await between([0, 1], [0, 6])).toEqual([1, 6]);
    }
  } finally { two.destroy(); }
}, TIMEOUT);

test('a word in a cell whose row a colleague deletes: the first key does nothing', async () => {
  for (const kind of ['deleteForward', 'deleteBackward']) {
    const two = await pair();
    try {
      await two.choose(two.stories.cell, WORD);
      await two.meanwhile((colleague) => { colleague.deleteTable({ story: 'body', tableIndex: 0 }); }, 'body');
      const before = shown(two.engine.storySegments('body'));
      expect((await two.edit(kind)).status).toBe('noop');
      expect(shown(two.engine.storySegments('body'))).toBe(before);
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('any other key or choice of one\'s own ends the mark of a choice a colleague took out', async () => {
  for (const [kind, payload, left] of [
    ['toggleMark', { mark: { type: 'bold' } }, 'd/Next/'], ['insertText', { text: 'N' }, 'Sd/Next/'],
    ['navigate', { unit: 'character', direction: 'forward', extend: false }, 'S/Next/'],
    ['addComment', { author: 'Ada', date: '2027-01-02', body: 'Hm' }, 'd/Next/'], ['undo', {}, 'd/Next/'], ['replaceMatches', { text: 'XT' }, 'd/XT/'],
  ] as const) {
    const two = await pair();
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        await two.choose(story, WORD);
        await two.meanwhile(deletes(...WORD), story);
        const expectVersion = two.engine.proposalEngine.version(), line = range(two.engine, story, [1, 0], [1, 4]);
        await two.edit(kind, kind === 'addComment' ? { ...payload, ranges: [line], expectVersion }
          : kind === 'replaceMatches' ? { ...payload, targets: [two.target(story, [1, 0], [1, 4])], expectVersion } : payload);
        expect((await two.edit('deleteBackward')).status).toBe('applied');
        expect({ kind, text: two.text(story) }).toEqual({ kind, text: left });
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('each kept choice knows by itself whether its text is gone', async () => {
  const two = await pair();
  const { body, cell, control } = two.stories;
  const caret: [Place, Place] = [[1, 1], [1, 1]];
  try {
    const choice = await two.choose(body, WORD);
    const later = await two.choose(body, caret);
    await two.meanwhile(deletes(...WORD), body);
    expect((await two.edit('deleteForward', {}, choice.seq)).status).toBe('noop');
    expect((await two.edit('deleteForward', {}, later.seq)).status).toBe('applied');
    expect(two.text(body)).toBe('Sd/Nxt/');

    const earlier = await two.choose(cell, caret);
    const gone = await two.choose(cell, WORD);
    await two.meanwhile(deletes(...WORD), cell);
    expect((await two.edit('deleteForward', {}, earlier.seq)).status).toBe('applied');
    expect(two.text(cell)).toBe('Sd/Nxt/');
    expect((await two.edit('deleteForward', {}, gone.seq)).status).toBe('noop');
    expect(two.text(cell)).toBe('Sd/Nxt/');

    // A caret at the very letter the choice begins with.
    const word = await two.choose(cell, [[1, 1], [1, 2]]);
    const same = await two.choose(cell, [[1, 1], [1, 1]]);
    await two.meanwhile(types([1, 2], 'PQ'), cell);
    expect(two.text(cell)).toBe('Sd/NxPQt/');
    await two.edit('insertText', { text: 'o' }, same.seq);
    await two.edit('deleteForward', {}, word.seq);
    expect(two.text(cell)).toBe('Sd/NoPQt/');

    const held = await two.choose(control, WORD);
    await two.meanwhile(deletes(...WORD), control);
    const outcomes = await Promise.all([
      two.edit('deleteForward', {}, held.seq), two.edit('insertText', { text: 'N' }, held.seq + 1), two.edit('deleteForward', {}, held.seq + 2),
    ]);
    expect(outcomes.map((outcome) => outcome.status)).toEqual(['noop', 'applied', 'applied']);
    expect(two.text(control)).toBe('SN/Next/');
  } finally { two.destroy(); }
}, TIMEOUT);

test('a colleague who types inside a chosen word and then deletes around it keeps what they wrote', async () => {
  for (const way of WAYS) {
    const two = await pair(BODY, way);
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        await two.choose(story, WORD);
        await two.meanwhile(types([0, 2]), story);
        await two.meanwhile(deletes([0, 4], [0, 5]), story);
        expect(two.text(story)).toBe('SeXYd/Next/');
        await two.edit('deleteForward');
        expect(two.text(story)).toBe('SXYd/Next/');
        await two.choose(story, [[1, 1], [1, 3]]);
        await two.meanwhile(types([1, 2], 'P'), story);
        await two.meanwhile(deletes([1, 1], [1, 2]), story);
        await two.meanwhile(deletes([1, 2], [1, 3]), story);
        await two.meanwhile(types([1, 2], 'Q'), story);
        expect(two.text(story)).toBe('SXYd/NPQt/');
        expect((await two.edit('deleteBackward')).status).toBe('noop');
        expect(two.text(story)).toBe('SXYd/NPQt/');
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('a command that names an earlier choice leaves that one chosen, wherever its letters stand by then', async () => {
  for (const [kind, payload] of [
    ['formatRange', { delta: { bold: true } }], ['formatSelection', { delta: { bold: true } }], ['toggleMark', { mark: { type: 'italic' } }],
  ] as const) {
    const two = await pair();
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        const { selection } = await two.choose(story, [[0, 1], [0, 2]]);
        await two.choose(story, [[0, 2], [0, 3]]);
        await two.steps([{ op: 'replaceText', target: two.target(story, [0, 0], [0, 1]), text: 'ZS' }]);
        expect(two.text(story)).toBe('ZSeed/Next/');
        await two.edit(kind, { ...payload, selection });
        await two.edit('insertText', { text: 'N' });
        expect({ kind, place, text: two.text(story) }).toEqual({ kind, place, text: 'ZSNed/Next/' });
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('a choice a colleague took out stays empty while one\'s own program writes between their letters', async () => {
  for (const way of WAYS) for (const key of ['deleteForward', 'deleteBackward']) {
    const two = await pair(BODY, way);
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        await two.choose(story, WORD);
        await two.meanwhile(deletes(...WORD), story);
        await two.meanwhile(types([0, 1]), story);
        await two.steps([{ op: 'replaceText', target: two.target(story, [0, 1], [0, 2]), text: 'XZ' }]);
        await two.meanwhile(types([0, 3], 'P'), story);
        expect(two.text(story)).toBe('SXZPYd/Next/');
        expect((await two.edit(key)).status).toBe('noop');
        expect(two.text(story)).toBe('SXZPYd/Next/');
        expect((await two.edit(key)).status).toBe('applied');
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('where a colleague took out more than was chosen and wrote anew, a letter goes where the caret of main would stand', async () => {
  for (const way of WAYS) for (const back of [false, true]) {
    const two = await pair(BODY, way);
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        await two.choose(story, WORD, back);
        await two.meanwhile(deletes([0, 1], [0, 4]), story);
        await two.meanwhile(types([0, 1], 'good'), story);
        await two.edit('insertText', { text: 'N' });
        expect(two.text(story)).toBe('SgoodN/Next/');
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('a word chosen from its start and then from its end is two choices, each with its own end', async () => {
  for (const back of [false, true]) {
    const two = await pair();
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        const { selection } = await two.choose(story, WORD, back);
        await two.choose(story, WORD, !back);
        await two.meanwhile(types([0, 3], 'X'), story);
        await two.meanwhile(deletes(...WORD), story);
        await two.edit('insertText', { text: 'N', selection });
        expect({ back, text: two.text(story) }).toEqual({ back, text: back ? 'SNXd/Next/' : 'SXNd/Next/' });
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('a letter goes to the same place whether it was sent before or after a colleague wrote behind the choice and took it out', async () => {
  for (const way of WAYS) for (const back of [false, true]) for (const before of [false, true]) {
    const two = await pair(BODY, way);
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        const { seq } = await two.choose(story, WORD, back);
        await two.meanwhile(types([0, 3], 'X'), story);
        await two.meanwhile(deletes(...WORD), story);
        await two.edit('insertText', { text: 'N' }, before ? seq : undefined);
        expect({ back, before, text: two.text(story) }).toEqual({ back, before, text: back ? 'SNXd/Next/' : 'SXNd/Next/' });
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('letters a colleague puts back were not chosen, and a click makes a caret of a choice that is gone', async () => {
  const two = await pair();
  const { colleague, stories: { body } } = two;
  try {
    colleague.beginUndoCapture();
    await two.choose(body, WORD);
    await two.meanwhile(deletes(...WORD), body);
    expect(two.text(body)).toBe('Sd/Next/');
    await two.meanwhile(() => { colleague.undo(); }, body);
    await two.meanwhile(types([0, 3]), body);
    expect(two.text(body)).toBe('SeeXYd/Next/');
    expect((await two.edit('deleteForward')).status).toBe('noop');
    expect(two.text(body)).toBe('SeeXYd/Next/');

    await two.choose(body, [[0, 1], [0, 3]]);
    await two.meanwhile(deletes([0, 1], [0, 3]), body);
    await two.choose(body, [[0, 1], [0, 1]]);
    expect((await two.edit('deleteForward')).status).toBe('applied');
    expect(two.text(body)).toBe('SYd/Next/');
  } finally { two.destroy(); }
}, TIMEOUT);

test('a choice that an undo brings back keeps its ends', async () => {
  for (const back of [false, true]) {
    const two = await pair();
    try {
      for (const place of PLACES) {
        const story = two.stories[place];
        await two.choose(story, WORD, back);
        await two.edit('deleteForward');
        expect(two.text(story)).toBe('Sd/Next/');
        await two.edit('undo');
        expect(two.text(story)).toBe('Seed/Next/');
        await two.choose(story, WORD, back);
        await two.meanwhile(types([0, 3]), story);
        await two.edit('deleteForward');
        expect(two.text(story)).toBe('SXYd/Next/');
      }
    } finally { two.destroy(); }
  }
}, TIMEOUT);

test('a choice keeps its ends in the worker that takes over from a lost one', async () => {
  for (const back of [false, true]) {
    const two = await pair();
    let next: Awaited<ReturnType<typeof openWorker>> | undefined;
    try {
      const { selection } = await two.choose('body', [[1, 1], [1, 3]], back);
      await two.choose('body', WORD, back);
      await two.meanwhile(types([0, 1]), 'body');
      const lost = await two.client.checkpoint();
      next = await openWorker(BODY, 'command', lost);
      two.colleague.insertText(loc(two.colleague, 'body', [0, 5]), 'PQ');
      two.colleague.insertText(loc(two.colleague, 'body', [1, 3]), 'PQ');
      const merged = await next.client.edit(envelope(lost.throughSeq + 1, lost.version, 'applyRemoteUpdate',
        { update: two.colleague.encodeStateAsUpdate(next.engine.encodeStateVector()).slice().buffer }, 2));
      expect(shown(next.engine.storySegments('body'))).toStartWith('SXYeePQd/NexPQt/');
      expect((await next.client.documentRead({ kind: 'commentSelectionRange', selection })).value).toMatchObject({ start: { offset: 1 }, end: { offset: 3 } });
      await next.client.edit(envelope(lost.throughSeq + 2, merged.version, 'deleteForward', {}, 2));
      expect(shown(next.engine.storySegments('body'))).toStartWith('SXYPQd/NexPQt/');
    } finally { two.destroy(); next?.client.destroy(); }
  }
}, TIMEOUT);

/** What one's own program or host does to the chosen `ee` and beside it, what stands there then, and what a Delete leaves. */
const OWN: [name: string, act: (two: Awaited<ReturnType<typeof pair>>, story: string) => Promise<unknown>, between: string, left: string][] = [
  ['replaces the chosen letters', (two, story) => two.steps([{ op: 'replaceText', target: two.target(story, [0, 1], [0, 3]), text: 'XYZ' }]), 'SXYZd', 'Sd'],
  ['replaces the last one and the next', (two, story) => two.steps([{ op: 'replaceText', target: two.target(story, [0, 2], [0, 4]), text: 'XYZ' }]), 'SeXYZ', 'SXYZ'],
  ['replaces the first one and the one before', (two, story) => two.steps([{ op: 'replaceText', target: two.target(story, [0, 0], [0, 2]), text: 'XYZ' }]), 'XYZed', 'd'],
  ['writes behind them', (two, story) => two.steps([{ op: 'replaceText', target: two.target(story, [0, 3], [0, 4]), text: 'XYd' }]), 'SeeXYd', 'SXYd'],
  ['deletes them', (two, story) => two.steps([{ op: 'deleteText', target: two.target(story, [0, 1], [0, 3]) }]), 'Sd', 'S'],
  ['replaces them as matches', (two, story) => two.edit('replaceMatches', { targets: [two.target(story, [0, 1], [0, 3])], text: 'XYZ', expectVersion: two.engine.proposalEngine.version() }), 'SXYZd', 'Sd'],
  ['turns them bold', (two) => two.edit('toggleMark', { mark: { type: 'bold' } }), 'Seed', 'Sd'],
  ['pastes over them and undoes it', async (two) => { await two.edit('pasteFragment', { fragment: { paragraphs: [{ text: 'pq' }] } }); await two.edit('undo'); }, 'Seed', 'See'],
  ['replaces them and undoes it', async (two, story) => { await two.steps([{ op: 'replaceText', target: two.target(story, [0, 1], [0, 3]), text: 'XYZ' }]); await two.edit('undo'); }, 'Seed', 'Sd'],
  ['deletes them and undoes it', async (two, story) => { await two.steps([{ op: 'deleteText', target: two.target(story, [0, 1], [0, 3]) }]); await two.edit('undo'); }, 'Seed', 'Sd'],
  ['deletes them while a colleague types elsewhere', async (two, story) => { await two.steps([{ op: 'deleteText', target: two.target(story, [0, 1], [0, 3]) }]); await two.meanwhile(types([0, 0], 'P'), story); }, 'PSd', 'PS'],
];
for (const [name, act, between, left] of OWN) test(`one person alone: a program ${name}`, async () => {
  const two = await pair();
  try {
    for (const place of PLACES) {
      const story = two.stories[place];
      await two.choose(story, WORD);
      await act(two, story);
      expect({ place, text: two.text(story) }).toEqual({ place, text: `${between}/Next/` });
      expect((await two.edit('deleteForward')).status).toBe('applied');
      expect({ place, text: two.text(story) }).toEqual({ place, text: `${left}/Next/` });
    }
  } finally { two.destroy(); }
}, TIMEOUT);

test('a choice a colleague took out is still empty in the worker that takes over from a lost one', async () => {
  for (const back of [false, true]) {
    const two = await pair();
    let next: Awaited<ReturnType<typeof openWorker>> | undefined;
    try {
      await two.choose('body', WORD, back);
      await two.meanwhile(deletes(...WORD), 'body');
      const lost = await two.client.checkpoint();
      next = await openWorker(BODY, 'command', lost);
      const key = (seq: number, version: number) => next!.client.edit(envelope(lost.throughSeq + seq, version, 'deleteForward', {}, 2));
      const first = await key(1, lost.version);
      expect(first.outcomes.at(-1)!.status).toBe('noop');
      expect(shown(next.engine.storySegments('body'))).toStartWith('Sd/Next/');
      await key(2, first.version);
      expect(shown(next.engine.storySegments('body'))).toStartWith('S/Next/');
    } finally { two.destroy(); next?.client.destroy(); }
  }
}, TIMEOUT);

test('one person alone, random acts of a program and undo: the selection is where its two positions are, and a key takes that', async () => {
  let seed = 20270103;
  const pick = (below: number) => { seed = (Math.imul(seed, 1103515245) + 12345) >>> 0; return (seed >>> 8) % below; };
  const two = await pair(paragraph('abcdef') + paragraph('ghijkl') + paragraph('Last'));
  const { engine } = two;
  const index = (at: YrsLoc | null) => {
    let start = 0;
    for (const { paraId, length } of spans(engine, 'body')) { if (paraId === at?.paraId) return start + at.offset; start += length + 1; }
    throw new Error('A position has no place');
  };
  let undone = 0, empty = 0;
  try {
    for (let round = 0; round < 300; round++) {
      while (spans(engine, 'body').length < 3) { await two.choose('body', [[0, 0], [0, 0]]); await two.edit('paragraphBreak'); }
      for (const line of [0, 1]) if (spans(engine, 'body')[line]!.length < 5) { await two.choose('body', [[line, 0], [line, 0]]); await two.edit('insertText', { text: 'nopqr' }); }
      const place = (): Place => { const line = pick(2); return [line, pick(spans(engine, 'body')[line]!.length + 1)]; };
      const [from, to] = [place(), place()];
      await two.choose('body', [from, to]);
      let ends = [from, to].map((at) => engine.encodeStickyPosition(loc(engine, 'body', at)));
      const now = () => ends.map((end) => index(engine.resolveStickyPosition(end)));
      let edits = 0;
      for (let steps = 1 + pick(4); steps > 0; steps--) {
        if (edits && pick(2)) {
          await two.edit('undo');
          edits--; undone++;
          const at = ends.map((end) => engine.resolveStickyPosition(end)!);
          ends = at.map((end) => engine.encodeStickyPosition(end));
        } else {
          const line = pick(2), { length } = spans(engine, 'body')[line]!;
          if (!length) continue;
          const start = pick(length), target = two.target('body', [line, start], [line, start + 1 + pick(length - start)]);
          const step = [{ op: 'deleteText', target }, { op: 'replaceText', target, text: `${round}-${steps}` }, { op: 'insertText', target, at: pick(2) ? 'start' : 'end', text: 'W' }][pick(3)];
          expect((await two.steps([step])).status).toBe('applied');
          edits++;
        }
        const { anchor, head } = engine.selection()!;
        expect(`${round}: ${[index(anchor), index(head)]}`).toBe(`${round}: ${now()}`);
      }
      const [start, end] = now().sort((a, b) => a - b) as [number, number];
      const forward = pick(2) === 0, text = shown(engine.storySegments('body'));
      await two.edit(forward ? 'deleteForward' : 'deleteBackward');
      if (start === end) empty++;
      const [cut, upTo] = start < end ? [start, end] : forward ? [start, start + 1] : [Math.max(0, start - 1), start];
      expect(`${round}: ${shown(engine.storySegments('body'))}`).toBe(`${round}: ${text.slice(0, cut)}${text.slice(upTo)}`);
    }
    expect(undone).toBeGreaterThan(50);
    expect(empty).toBeGreaterThan(20);
  } finally { two.destroy(); }
}, TIMEOUT);

for (const way of WAYS) test(`random acts of a colleague and one's own program: a key takes what the choice it works on covers, and nothing of the colleague's at its edges (by ${way})`, async () => {
  let seed = 20270101;
  const pick = (below: number) => { seed = (Math.imul(seed, 1103515245) + 12345) >>> 0; return (seed >>> 8) % below; };
  const two = await pair(paragraph('abcdefgh') + paragraph('Last'), way);
  const { engine, colleague } = two;
  const place = (session: Session, index: number): YrsLoc => {
    for (const span of spans(session, 'body')) {
      if (index <= span.length) return { story: 'body', paraId: span.paraId, offset: index };
      index -= span.length + 1;
    }
    throw new Error('Place past the story');
  };
  let fresh = 0, emptied = 0, kept = 0, typedInto = 0;
  const letters = (count: number) => Array.from({ length: count }, () => String.fromCharCode(0x4e00 + fresh++)).join('');
  interface Unit { unit: string; gone: boolean; peer: boolean }
  /** A choice as it was made: where it begins, what stood right behind it, what stood at all, and what its caret stands in front of. */
  interface Choice { seq: number; first: Unit; behind: Unit; known: Set<Unit>; emptied: boolean; caret: Unit }
  try {
    for (let round = 0; round < 400; round++) {
      // Every unit that ever stood in the story this round, in order, with the ones taken out.
      const units: Unit[] = [...shown(engine.storySegments('body'))].map((unit) => ({ unit, gone: false, peer: false }));
      const live = () => units.filter((unit) => !unit.gone);
      const text = () => live().map(({ unit }) => unit).join('');
      const made = (typed: string, peer: boolean): Unit[] => [...typed].map((unit) => ({ unit, gone: false, peer }));
      if (live().length < 12) {
        const typed = letters(8);
        await two.edit('select', { selection: { anchor: place(engine, 0), focus: place(engine, 0) } });
        await two.edit('insertText', { text: typed });
        units.unshift(...made(typed, false));
      }
      // The last line stays: the story always ends with it.
      const room = () => live().length - 5;
      /** Where new text goes: behind what was taken out at that place. */
      const spot = (near: number) => {
        let at = near === 0 ? 0 : units.indexOf(live()[near - 1]!) + 1;
        while (units[at]!.gone) at++;
        return at;
      };
      /** What a choice covers: from its first to its last unit that stands, and what one wrote oneself right beside them. */
      const covers = ({ first, behind, known }: Choice): Unit[] => {
        const between = units.slice(units.indexOf(first), units.indexOf(behind)).filter((unit) => !unit.gone);
        const came = (unit: Unit | undefined) => !!unit && unit.peer && !known.has(unit);
        const ends = (within: (unit: Unit) => boolean) => ((all) => [all.indexOf(true), all.lastIndexOf(true) + 1] as const)(between.map(within));
        let [from, to] = ends((unit) => known.has(unit));
        if (from < 0) [from, to] = ends((unit) => !came(unit));
        while (from > 0 && !came(between[from - 1])) from--;
        while (to < between.length && !came(between[to])) to++;
        return from < 0 ? [] : between.slice(from, to);
      };
      /** What stands now where `unit` stood. */
      const standing = (unit: Unit) => units.slice(units.indexOf(unit)).find((at) => !at.gone)!;
      let from = 0, to = 0;
      const choose = async (): Promise<Choice> => {
        from = pick(room()); to = from + 1 + pick(room() - from);
        const ends = [place(engine, from), place(engine, to)];
        if (pick(2)) ends.reverse();
        const { seq } = await two.edit('select', { selection: { anchor: ends[0]!, focus: ends[1]! } });
        const [first, behind] = [live()[from]!, live()[to]!];
        return { seq, first, behind, known: new Set(live()), emptied: false, caret: ends[1]!.paraId === place(engine, to).paraId && ends[1]!.offset === place(engine, to).offset ? behind : first };
      };
      const earlier = await choose();
      const last = await choose();
      const named = pick(3) === 0 ? earlier : last;
      for (let steps = 1 + pick(4); steps > 0; steps--) {
        if (pick(3) === 0 && named === last && room()) {
          // One's own program writes in front of a letter. An earlier choice is not set anew, so there the place among letters taken out would count.
          const near = Math.min(room() - 1, [from, to, pick(room())][pick(3)]!);
          const at = place(engine, near);
          if (live()[near]!.unit === '/') continue;
          const typed = letters(1);
          const target = { kind: 'range', story: 'body', start: { paraId: at.paraId, offset: at.offset }, end: { paraId: at.paraId, offset: at.offset + 1 }, view: 'accepted' };
          expect((await two.steps([{ op: 'insertText', target, at: 'start', text: typed }])).status).toBe('applied');
          units.splice(spot(near), 0, ...made(typed, false));
          continue;
        }
        const before = text();
        // An update that is known already says nothing.
        if (pick(4) === 0) await two.meanwhile(() => {}, 'body');
        await two.meanwhile(() => {
          const types = (near: number, count: number) => {
            const typed = letters(count);
            colleague.insertText(place(colleague, Math.min(room(), near)), typed);
            units.splice(spot(Math.min(room(), near)), 0, ...made(typed, true));
          };
          for (let acts = 1 + pick(3); acts > 0; acts--) {
            const near = Math.max(0, Math.min(room(), [from, to, pick(room() + 1)][pick(3)]!));
            const act = pick(5);
            if (act === 0) types(near, 1 + pick(2));
            else if (act === 4) {
              // In one go at three places: the numbers of what is typed run on, and the letters do not stand together.
              const around = live().indexOf(standing(pick(2) ? last.first : last.behind));
              if (pick(2) && around > 0 && around < room()) {
                colleague.deleteRange({ story: 'body', start: place(colleague, around - 1), end: place(colleague, around) });
                live()[around - 1]!.gone = true;
                types(around - 1, 1 + pick(6));
              } else types(around, 1 + pick(6));
              if (pick(2)) types(pick(room() + 1), 1);
              types(around + 1 + pick(8), 1 + pick(3));
            } else if (act === 1) {
              colleague.splitParagraph(place(colleague, near));
              units.splice(spot(near), 0, ...made('/', true));
            } else if (near < room()) {
              const end = near + 1 + pick(Math.min(4, room() - near));
              const taken = live().slice(near, end);
              const range = { story: 'body', start: place(colleague, near), end: place(colleague, end) };
              if (act === 3 && taken.every(({ unit }) => unit !== '/')) {
                const over = letters(1 + pick(2));
                colleague.replaceRange(range, over);
                for (const unit of taken) unit.gone = true;
                units.splice(spot(near), 0, ...made(over, true));
              } else {
                colleague.deleteRange(range);
                for (const unit of taken) unit.gone = true;
              }
            }
          }
        }, 'body');
        expect(`${round}: ${shown(engine.storySegments('body'))}`).toBe(`${round}: ${text()}`);
        if (text() === before) continue;
        // The worker sets the ends of its selection anew, on what the choice covers now; after an update that is no command only
        // where the colleague wrote at an edge or left nothing of it.
        const covered = covers(last), caret = last.emptied;
        last.emptied ||= !covered.length;
        const cut = units.slice(units.indexOf(last.first), units.indexOf(last.behind)).filter((unit) => !unit.gone).length > covered.length;
        if (last.emptied) { if (way !== 'request' || !caret) last.caret = standing(last.caret); }
        else if (way !== 'request' || cut) Object.assign(last, { first: covered[0]!, behind: live()[live().indexOf(covered.at(-1)!) + 1]! });
      }
      const goes = named.emptied ? [] : covers(named);
      const afterSeq = named === earlier ? earlier.seq : undefined;
      if (!goes.length && pick(2)) {
        // A letter goes where a caret would have gone.
        const typed = letters(1);
        await two.edit('insertText', { text: typed }, afterSeq);
        units.splice(units.indexOf(standing(named.caret)), 0, ...made(typed, false));
        expect(`${round}: typed ${shown(engine.storySegments('body'))}`).toBe(`${round}: typed ${text()}`);
        typedInto++;
        continue;
      }
      const outcome = await two.edit(pick(2) ? 'deleteForward' : 'deleteBackward', {}, afterSeq);
      for (const unit of goes) unit.gone = true;
      if (goes.length) kept++; else emptied++;
      expect(`${round}: ${outcome.status} ${shown(engine.storySegments('body'))}`).toBe(`${round}: ${goes.length ? 'applied' : 'noop'} ${text()}`);
    }
    expect(kept).toBeGreaterThan(100);
    expect(emptied).toBeGreaterThan(10);
    expect(typedInto).toBeGreaterThan(10);
  } finally { two.destroy(); }
}, TIMEOUT);
