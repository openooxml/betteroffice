import { beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes } from '@betteroffice/docx/docx/rezip/parts';
import { preloadOpcWasm } from '@betteroffice/docx/wasm/opc';
import { residentWorkerFactory } from '@betteroffice/docx/yrs/__fixtures__/residentWorker';
import { createYrsSession } from '@betteroffice/docx/yrs';
import { preloadEditWasm } from '@betteroffice/docx/yrs/wasm/index';
import { createDocxCommandConnection, createDocxWorkerEditSession, discardCommandPresentation, DocxSourceWorkerClient, type DocxCommandFrame } from '@betteroffice/docx/worker';
import { createPeerlessCommandBinding } from './commandBinding';
import { createEchoPainter, type PeerlessEchoIntent } from './echoPainter';
import { admitInputIntents, createInputAdmission } from './inputAdmission';
import { normalizeInputEvent } from './inputEvents';
import { createPeerlessShellController } from './shellController';
import { createPeerlessViewStore } from './viewStore';
import { createWorkerSearch } from './workerSearch';

const generated = resolve(import.meta.dir, '../../../../../docx/src/wasm/generated');
let startWorker: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(generated, 'edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(generated, 'opc/ooxml_opc_bg.wasm'))));
  startWorker = await residentWorkerFactory();
}, 30_000);

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
/** 'page ' and a page reference in a link, as a table of contents has them. */
const pageNumber = (shown: string) => {
  const mark = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  return `<w:hyperlink w:anchor="top">${run('page ')}${mark('begin')}<w:r><w:instrText xml:space="preserve"> PAGEREF top </w:instrText></w:r>${mark('separate')}${run(shown)}${mark('end')}</w:hyperlink>`;
};
const source = (first: string) => new Uint8Array(rezipPartsToArrayBuffer(new Map([
  ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
  ['_rels/.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
  ['word/document.xml', toBytes(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>${first}</w:p>` +
    `<w:p>${run('One ')}<w:ins w:id="7" w:author="Ada">${run('first')}</w:ins></w:p><w:p>${run('Two ')}<w:ins w:id="8" w:author="Bea">${run('second')}</w:ins></w:p><w:sectPr/></w:body></w:document>`)],
])));

/** The editor's own way to a real worker, with its own Find; `others` is what somebody else does right before the worker gets the place found. */
async function openEditor(first = run('Seed'), query = 'seed', matchWholeWord = false, pageInView = 0, selected = true) {
  const worker = startWorker(9611);
  const client = new DocxSourceWorkerClient(worker);
  await client.openSource({ bytes: source(first) });
  const engine = worker.sessions[0]!;
  const other = await createYrsSession({ clientId: 9612 });
  other.loadState(engine.encodeState());
  const at = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 0 };
  const connection = await createDocxCommandConnection(client, {
    session: 'typing-after-decision', incarnation: 1, epoch: 1, readOnly: false, selection: selected ? { anchor: at, focus: at } : null,
    fonts: [new Uint8Array(readFileSync(resolve(import.meta.dir, '../../../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf')))],
    layoutInput: JSON.stringify({ bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
      measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' }, fontChains: { 'liberation sans|0|0': [0] } }, renderEnv: {} }),
    layoutWithRegions: true, layoutRevision: 1, extras: '{}',
  });
  const { initial } = connection;
  let events = 0, frameEpoch = 0, place: unknown, drawing = !pageInView, others = (_text: typeof other, _line: (index: number) => string) => {};
  const { edit } = connection.client.call;
  connection.client.call.edit = envelope => {
    if (envelope.kind === 'select') {
      place = envelope.payload;
      other.applyUpdate(engine.encodeStateAsUpdate(other.encodeStateVector()));
      others(other, index => other.paragraphs('body')[index]!.paraId);
      engine.applyUpdate(other.encodeStateAsUpdate(engine.encodeStateVector()));
    }
    return edit(envelope);
  };
  const shown = { frameEpoch: initial.frame!.revision, layoutRevision: initial.frame!.payload.layoutRevision };
  const present = (frame: DocxCommandFrame) => {
    Object.assign(shown, { frameEpoch: frame.revision, layoutRevision: frame.payload.layoutRevision });
    discardCommandPresentation(frame); return true;
  };
  const echo = { paint() {}, drop() {}, present };
  const session = createDocxWorkerEditSession<Uint8Array, PeerlessEchoIntent>({ source: source(first), connection, echo,
    maxRecoveryAttempts: 0, recovery: { reopen: async () => { throw new Error('Unexpected reopen'); } } });
  const identity = { session: initial.session, incarnation: initial.incarnation, epoch: initial.epoch };
  const viewStore = createPeerlessViewStore({ identity, ...session.state, workerSelection: session.state.selection, anchors: null, geometry: null });
  const drawn = (coversThroughSeq: number) => viewStore.installFrameGeometry({ identity, coversThroughSeq, frameEpoch: pageInView ? shown.frameEpoch : ++frameEpoch, layoutRevision: pageInView ? shown.layoutRevision : 1, pages: [],
    caret: { x: 80, y: 100, width: 1, height: 12 }, selectionRects: [] } as never);
  const unsubscribe = session.subscribe(state => { viewStore.acceptWorkerState(identity, state); drawn(state.throughSeq); });
  drawn(0);
  const echoPainter = createEchoPainter({ canvasForPage: () => null });
  const admission = createInputAdmission({ session, viewStore, echoPainter });
  const reads = new Set<Promise<unknown>>();
  const reading = <T,>(answer: Promise<T>) => {
    const ended: Promise<unknown> = answer.then(() => {}, () => {}).finally(() => { reads.delete(ended); });
    reads.add(ended);
    return answer;
  };
  /** Waits until Find has asked all it wants to know and has the answers, however long the worker takes. */
  const settled = async () => {
    await controller.ref.flushPendingInput();
    do { await Promise.all(reads); await new Promise(turn => setTimeout(turn)); } while (reads.size);
  };
  const controller = createPeerlessShellController({ read: (request => reading(client.documentRead(request))) as typeof client.documentRead, focus() {}, zoom: 1, currentPage: () => pageInView || 1,
    // While the pages are being laid out anew, the places of the words on them cannot be read.
    readAt: ((request, version) => request.kind === 'rangeHighlights' && !drawing ? Promise.resolve({ status: 'ok', version, value: null }) : reading(client.documentReadAt(request, version))) as typeof client.documentReadAt });
  controller.attach({ session, viewStore, admission, commands: createPeerlessCommandBinding(admission), echoPainter,
    presentation: { hooks: echo, present, invalidate() {}, dispose() {} } });
  const search = createWorkerSearch(controller, () => {});
  const options = { matchCase: false, matchWholeWord };
  const acts = {
    type: (text: string) => controller.submit({ kind: 'insertText', payload: { text } }),
    enter: () => controller.submit({ kind: 'paragraphBreak', payload: {} }),
    bold: () => controller.submit({ kind: 'toggleMark', payload: { mark: { type: 'bold' } } } as never),
    size: () => controller.submit({ kind: 'formatRange', payload: { delta: { fontSize: 14 } } } as never),
    decide: (kind: 'acceptRevision' | 'rejectRevision', revisionId: string) => controller.submit({ kind, payload: { revisionId } }),
    /** A key as the page sends it. */
    key(key: string) {
      admitInputIntents(admission, normalizeInputEvent({ source: 'keydown', eventId: ++events, inputTime: events, key, code: key, shift: false, alt: false, ctrl: false, meta: false },
        { composing: false, compositionId: null, lastHandledEventId: null, trailingCompositionText: null }).intents, { source: 'selection', fence: true });
    },
    closeFind: () => search.close(query, options),
    equation: (omml: string) => controller.submit({ kind: 'insertEquation', payload: { omml } }),
    /** Opens Find, and says how often the words are there. */
    async look() { search.open(false); return (await search.find(query, options)).total; },
    findNext: () => { search.host.searchNext(); },
    send: (payload: unknown) => controller.submit({ kind: 'select', payload } as never),
    /** Which of the words found is shown once the search has run again. */
    async shown() {
      await settled();
      return search.host.getSearchState()?.current;
    },
    /** What was sent for the place last. */
    place: () => place,
    async laidOutAnew() {
      drawing = true;
      viewStore.rescaleFrameGeometry!({ ...viewStore.getSnapshot().geometry! });
      await settled();
      return search.host.getSearchState()?.current;
    },
  };
  return {
    ...acts,
    meanwhile(does: typeof others) { others = does; },
    /** Opens Find at 'Seed', and puts the caret into a line, at its end without an offset. */
    async find(line: number, offset = engine.geometryReader.paragraphSpans('body')[line]!.length) {
      search.open(false);
      expect((await search.find(query, options)).current).toBe(0);
      await this.caret(line, offset);
    },
    async caret(line: number, offset: number) {
      const caret = { story: 'body', paraId: engine.paragraphs('body')[line]!.paraId, offset };
      expect((await controller.submit({ kind: 'select', payload: { selection: { anchor: caret, focus: caret } } })).ok).toBe(true);
    },
    async lines() {
      await controller.ref.flushPendingInput();
      return engine.paragraphs('body').map(({ text }) => text);
    },
    async close() {
      search.dispose(); controller.dispose(); unsubscribe(); admission.dispose(); echoPainter.dispose(); viewStore.dispose();
      await session.dispose(); client.destroy(); other.destroy();
    },
  };
}

type Editor = Awaited<ReturnType<typeof openEditor>>;
async function after(line: number, offset: number, hands: (editor: Editor) => void, ...opened: Parameters<typeof openEditor>): Promise<string[]> {
  const editor = await openEditor(...opened);
  try {
    await editor.find(line, offset);
    hands(editor);
    return await editor.lines();
  } finally { await editor.close(); }
}
const times = (count: number, act: (editor: Editor) => void) => (editor: Editor) => { for (let n = 0; n < count; n++) act(editor); };
const quick: [name: string, letters: string, act: (editor: Editor) => void][] = [
  ['nothing', '', () => {}],
  ['a size', '', (editor) => { void editor.size(); }],
  ...['ArrowDown', 'ArrowUp'].map((key): typeof quick[number] => [key, '', (editor) => editor.key(key)]),
  ...[1, 2, 3, 4, 5].flatMap((count): typeof quick => [
    [`${count} x ArrowRight`, '', times(count, (editor) => editor.key('ArrowRight'))],
    [`${count} x bold`, '', times(count, (editor) => { void editor.bold(); })],
    [`${count} x a letter`, 'b'.repeat(count), times(count, (editor) => { void editor.type('b'); })],
  ]),
];

describe.each([
  ['in front of the words found', 0, 0, (letters: string) => [`a${letters}X`, 'One first']],
  ['right behind them', 0, 4, (letters: string) => [`Xa${letters}`, 'One first']],
  ['in another line', 1, 0, (letters: string) => ['X', `a${letters}One first`]],
] as const)('a letter %s, Find closed and typing on before the worker answers', (_where, line, offset, expected) => {
  test.each(quick)('with %s in between', async (_name, letters, act) => {
    expect((await after(line, offset, (editor) => { void editor.type('a'); act(editor); editor.closeFind(); void editor.type('X'); })).slice(0, 2)).toEqual(expected(letters));
  }, 20_000);
});

test.each([
  ['a letter', (editor: Editor) => { void editor.type('a'); }, ['SeaXed', 'One first']],
  ['a letter and a size', (editor: Editor) => { void editor.type('a'); void editor.size(); }, ['SeaXed', 'One first']],
  ['Enter', (editor: Editor) => { void editor.enter(); }, ['Se', 'Xed']],
] as const)('%s inside the words found leaves the caret there, and typing goes on', async (_name, act, expected) => {
  expect((await after(0, 2, (editor) => { act(editor); editor.closeFind(); void editor.type('X'); })).slice(0, 2)).toEqual([...expected]);
}, 20_000);

test.each([
  ['deletes them', 0, 4, '', ['', 'aXOne first']],
  ['deletes their last letter', 3, 4, '', ['See', 'aXOne first']],
  ['deletes their first letter', 0, 1, '', ['eed', 'aXOne first']],
  ['writes them in capitals', 0, 4, 'SEED', ['SEED', 'aXOne first']],
  ['types inside them', 2, 2, '-', ['Se-ed', 'aXOne first']],
  ['types right behind them', 4, 4, '!', ['X!', 'aOne first']],
  ['types right in front of them', 0, 0, '!', ['!X', 'aOne first']],
] as const)('somebody else %s meanwhile', async (_name, from, to, text, expected) => {
  expect((await after(1, 0, (editor) => {
    editor.meanwhile((other, line) => {
      const at = (offset: number) => ({ paraId: line(0), offset });
      if (to > from) other.deleteRange({ story: 'body', start: at(from), end: at(to) });
      if (text) other.insertText({ story: 'body', ...at(from) }, text);
    });
    void editor.type('a'); editor.closeFind(); void editor.type('X');
  })).slice(0, 2)).toEqual([...expected]);
}, 20_000);

test('the same words right behind them take their place when somebody else deletes them', async () => {
  const hands = (deletes: boolean) => (editor: Editor) => {
    if (deletes) editor.meanwhile((other, line) => { other.deleteRange({ story: 'body', start: { paraId: line(0), offset: 0 }, end: { paraId: line(0), offset: 4 } }); });
    void editor.type('a'); editor.closeFind(); void editor.type('X');
  };
  expect((await after(1, 0, hands(false), run('SeedSeed')))[0]).toBe('XSeed');
  expect((await after(1, 0, hands(true), run('SeedSeed')))[0]).toBe('X');
}, 20_000);

test.each([
  ['in another line', 1, ['Seed and X', 'aOne first']],
  ['in front of both', 0, ['aSeed and X', 'One first']],
] as const)('the next words found are replaced behind a letter %s, and nothing typed is lost', async (_name, line, expected) => {
  const editor = await openEditor(run('Seed and seed'));
  try {
    await editor.find(line, 0);
    editor.findNext();
    expect(await editor.shown()).toBe(1);
    void editor.type('a'); editor.closeFind(); void editor.type('X');
    expect((await editor.lines()).slice(0, 2)).toEqual([...expected]);
  } finally { await editor.close(); }
}, 20_000);

test('of the same words on two pages the ones in view are replaced, also when the pages were laid out anew after the search', async () => {
  const editor = await openEditor(`${run('Seed')}</w:p><w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p>${run('Seed')}`, 'seed', false, 2);
  try {
    await editor.find(2);
    expect(await editor.laidOutAnew()).toBe(1);
    void editor.type('a'); void editor.size(); editor.closeFind(); void editor.type('X');
    expect((await editor.lines()).filter((line) => /[a-zA-Z]/.test(line)).slice(0, 2)).toEqual(['Seed', 'Xa']);
  } finally { await editor.close(); }
}, 20_000);

test('Find stays at the words on the page in view when somebody types on another one', async () => {
  const editor = await openEditor(`${run('Seed')}</w:p><w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p>${run('Seed')}`, 'seed', false, 2);
  try {
    await editor.find(0);
    expect(await editor.laidOutAnew()).toBe(1);
    await editor.type('a');
    expect(await editor.shown()).toBe(1);
    editor.closeFind();
    await editor.type('X');
    expect((await editor.lines()).filter((line) => /[a-zA-Z]/.test(line)).slice(0, 2)).toEqual(['Seeda', 'X']);
  } finally { await editor.close(); }
}, 20_000);

test('a worker that never issued the anchor, as one that was started again, finds the words by it', async () => {
  // Not at the start of the line, where the caret stands: a place the caret had is one the worker knows.
  const line = run('My Seed'), before = await openEditor(line), again = await openEditor(line);
  try {
    await before.find(0, 0);
    before.closeFind();
    await before.lines();
    await again.caret(0, 0);
    void again.type('a');
    void again.send(before.place());
    void again.type('X');
    expect((await again.lines())[0]).toBe('aMy X');
  } finally { await before.close(); await again.close(); }
}, 20_000);

const point = (offset: number, more = {}) => ({ story: 'body', paraId: 'p', offset, ...more }), mark = { sticky: new Uint8Array([1]) };
const words = { text: 'Seed', version: 'v' };
test.each([
  ['no selection', { found: words }],
  ['no anchor', { selection: {}, found: words }],
  ['an anchor without a place', { selection: { anchor: { story: 'body', ...mark }, focus: point(4) }, found: words }],
  ['an anchor without a mark', { selection: { anchor: point(0), focus: point(4) }, found: words }],
  ['no words', { selection: { anchor: point(0, mark), focus: point(0) }, found: { text: '', version: 'v' } }],
  ['no version', { selection: { anchor: point(0, mark), focus: point(4) }, found: { text: 'Seed' } }],
  ['a mark on the end', { selection: { anchor: point(0, mark), focus: point(4, mark) }, found: words }],
  ['an end in another story', { selection: { anchor: point(0, mark), focus: point(4, { story: 'header' }) }, found: words }],
  ['an end in another paragraph', { selection: { anchor: point(0, mark), focus: point(4, { paraId: 'q' }) }, found: words }],
  ['a longer range than they are', { selection: { anchor: point(0, mark), focus: point(8) }, found: words }],
])('words found with %s are refused, and the editor goes on', async (_name, payload) => {
  const editor = await openEditor();
  try {
    await editor.find(0, 0);
    expect(await editor.send(payload)).toMatchObject({ ok: false, failure: { message: 'invalid-payload' } });
    expect((await editor.type('X')).ok).toBe(true);
    expect((await editor.lines())[0]).toBe('XSeed');
  } finally { await editor.close(); }
}, 20_000);

test.each([
  ['as whole words', run('Seed'), 'seed', true, 'aX'],
  ['behind a field', `<w:fldSimple w:instr=" REF b ">${run('F')}</w:fldSimple>${run('Seed')}`, 'seed', false, 'aX'],
  ['behind a page break', `<w:r><w:br w:type="page"/></w:r>${run('Seed')}`, 'seed', false, 'aX'],
  ['behind a soft hyphen', '<w:r><w:t>Se</w:t><w:softHyphen/><w:t>ed</w:t></w:r>', 'ED', false, 'aSeX'],
] as const)('words found %s are replaced, and nothing else', async (_name, first, query, whole, expected) => {
  const lines = await after(0, 0, (editor) => { void editor.type('a'); void editor.size(); editor.closeFind(); void editor.type('X'); }, first, query, whole);
  expect(lines.slice(0, lines.indexOf('One first')).join('').replace(/[^a-zA-Z]/g, '')).toBe(expected);
}, 20_000);

test.each([
  ['accepted', 'acceptRevision', '7', 'One first'], ['rejected', 'rejectRevision', '7', 'One '], ['refused', 'acceptRevision', '99', 'One first'],
] as const)('behind a change that is %s the words found are replaced, whatever waits in between', async (_name, kind, revisionId, second) => {
  for (const act of [() => {}, (editor: Editor) => { void editor.size(); }, (editor: Editor) => editor.key('ArrowDown'), (editor: Editor) => { void editor.type('a'); editor.key('ArrowDown'); }]) {
    const lines = await after(0, 0, (editor) => { void editor.decide(kind, revisionId); act(editor); editor.closeFind(); void editor.type('X'); });
    expect([lines[0]!.replace(/^a/, ''), lines[1]]).toEqual(['X', second]);
  }
}, 20_000);

test.each([
  ['the words found', { selection: {}, found: { text: 'Seed', version: 'v' } }, 'invalid-payload'],
  ['nothing else', { selection: {} }, 'stale-anchor'],
])('an empty place with %s behind a change and an arrow key is refused, and the editor goes on', async (_name, payload, message) => {
  const editor = await openEditor();
  try {
    await editor.find(0, 0);
    void editor.decide('acceptRevision', '7');
    editor.key('ArrowRight');
    const sent = editor.send(payload);
    expect(await sent).toMatchObject({ ok: false, failure: { message } });
    expect((await editor.type('X')).ok).toBe(true);
    expect((await editor.lines())[0]).toBe('SXeed');
  } finally { await editor.close(); }
}, 20_000);

test.each([
  ['a tab', `<w:r><w:t>Se</w:t><w:tab/><w:t>ed</w:t></w:r>${run('\u{1F600}!')}`, 'se\ted', 'aX\u{1F600}!'],
  ['an emoji', `${run('Se\u{1F600}ed')}<w:r><w:tab/><w:t>!</w:t></w:r>`, 'se\u{1F600}ed', 'aX\t!'],
])('words found with %s in them are replaced whole, and what stands behind them stays', async (_name, first, query, line) => {
  expect((await after(0, 0, (editor) => { void editor.type('a'); void editor.size(); editor.closeFind(); void editor.type('X'); }, first, query))[0]).toBe(line);
}, 20_000);

test.each([
  ['letters', run('Seed'), 'seed', true],
  ['a tab', '<w:r><w:t>Se</w:t><w:tab/><w:t>ed</w:t></w:r>', 'se\ted', true],
  ['an emoji', run('Se\u{1F600}ed'), 'se\u{1F600}ed', true],
  ['a page number in a link', pageNumber('1'), 'page 1', false],
  ['a page number in a link alone', pageNumber('1'), '1', false],
  ['a page number of two digits in a link', `${pageNumber('12')}${run('Z')}`, 'page 12', false],
  ['the words in front of a page number in a link', pageNumber('12'), 'page', true],
] as const)('Find names %s as its words only where every unit is a letter', async (_name, first, query, named) => {
  const editor = await openEditor(first, query);
  try {
    await editor.find(1, 0);
    editor.closeFind();
    await editor.lines();
    const sent = editor.place() as { selection: { anchor: object }; found?: object };
    expect(['found' in sent, 'sticky' in sent.selection.anchor]).toEqual([named, named]);
  } finally { await editor.close(); }
}, 20_000);

test.each([
  ['a line break', '<w:r><w:t>Se</w:t><w:br/><w:t>ed</w:t></w:r>'],
  ['a note mark', `${run('Se')}<w:r><w:footnoteReference w:id="1"/></w:r>${run('ed')}`],
  ['a page number outside a link', `${run('Se')}<w:fldSimple w:instr=" PAGE ">${run('1')}</w:fldSimple>${run('ed')}`],
])('Find has no words across %s', async (_name, first) => {
  for (const query of ['seed', 'se1ed', 'se\ned', 'se\uFFFCed']) {
    const editor = await openEditor(first, query);
    try { expect([query, await editor.look()]).toEqual([query, 0]); } finally { await editor.close(); }
  }
}, 20_000);

test('a letter behind a page number of two digits in a link stays when Find is closed behind another letter', async () => {
  const lines = await after(0, 0, (editor) => { void editor.type('a'); editor.closeFind(); void editor.type('X'); }, `${pageNumber('12')}${run('Z')}`, 'page 12');
  expect(lines[0]!.endsWith('Z')).toBe(true);
  expect(lines[0]).toContain('page ');
}, 20_000);

test('a range longer than the words found is refused, in their own version and in a later one', async () => {
  const editor = await openEditor(run('SeedKEEP'));
  try {
    await editor.find(0, 8);
    editor.closeFind();
    await editor.lines();
    const longer = structuredClone(editor.place()) as { selection: { focus: { offset: number } } };
    longer.selection.focus.offset = 8;
    expect(await editor.send(longer)).toMatchObject({ ok: false, failure: { message: 'invalid-payload' } });
    expect((await editor.type('X')).ok).toBe(true);
    expect(await editor.send(longer)).toMatchObject({ ok: false, failure: { message: 'invalid-payload' } });
    expect((await editor.lines())[0]).toBe('XKEEP');
  } finally { await editor.close(); }
}, 20_000);

test('nothing is replaced where the words found are gone and nobody has selected anything', async () => {
  const editor = await openEditor(run('Seed'), 'seed', false, 0, false);
  try {
    expect(await editor.look()).toBe(1);
    editor.meanwhile((other, line) => {
      const at = (offset: number) => ({ paraId: line(0), offset });
      other.deleteRange({ story: 'body', start: at(0), end: at(4) });
      other.insertText({ story: 'body', ...at(0) }, 'Weed');
    });
    editor.closeFind();
    void editor.type('X').catch(() => {});
    expect((await editor.lines())[0]).toBe('Weed');
  } finally { await editor.close(); }
}, 20_000);

test.each([
  ['taken, in another line', '<m:oMath><m:r><m:t>a</m:t></m:r></m:oMath>', 1], ['taken, in front of them', '<m:oMath><m:r><m:t>a</m:t></m:r></m:oMath>', 0],
  ['refused', '<m:oMath/>', 0],
])('right behind an equation that is %s the words found are replaced, and what is typed stays', async (_name, omml, line) => {
  for (const act of [() => {}, (editor: Editor) => editor.key('ArrowDown'), (editor: Editor) => { void editor.size(); }]) {
    const lines = await after(line, 0, (editor) => { void editor.equation(omml); act(editor); editor.closeFind(); void editor.type('X'); });
    expect([lines[0]!.endsWith('X'), lines[0]!.includes('Seed')]).toEqual([true, false]);
  }
}, 30_000);
