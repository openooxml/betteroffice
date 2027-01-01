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
import { admitDeferredPaste, createInputAdmission } from './inputAdmission';
import { createPeerlessShellController } from './shellController';
import { createPeerlessViewStore } from './viewStore';

const generated = resolve(import.meta.dir, '../../../../../docx/src/wasm/generated');
let startWorker: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(generated, 'edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(generated, 'opc/ooxml_opc_bg.wasm'))));
  startWorker = await residentWorkerFactory();
}, 30_000);

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const source = new Uint8Array(rezipPartsToArrayBuffer(new Map([
  ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
  ['_rels/.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
  ['word/document.xml', toBytes(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>${run('Seed')}</w:p>` +
    `<w:p>${run('One ')}<w:ins w:id="7" w:author="Ada">${run('first')}</w:ins></w:p><w:p>${run('Two ')}<w:ins w:id="8" w:author="Bea">${run('second')}</w:ins></w:p><w:sectPr/></w:body></w:document>`)],
])));

/** The editor's own way to a real worker, the caret behind 'Seed'. */
async function openEditor() {
  const worker = startWorker(9611);
  const client = new DocxSourceWorkerClient(worker);
  await client.openSource({ bytes: source });
  const engine = worker.sessions[0]!;
  const other = await createYrsSession({ clientId: 9612 });
  other.loadState(engine.encodeState());
  const at = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 4 };
  const connection = await createDocxCommandConnection(client, {
    session: 'typing-after-decision', incarnation: 1, epoch: 1, readOnly: false, selection: { anchor: at, focus: at },
    fonts: [new Uint8Array(readFileSync(resolve(import.meta.dir, '../../../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf')))],
    layoutInput: JSON.stringify({ bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
      measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' }, fontChains: { 'liberation sans|0|0': [0] } }, renderEnv: {} }),
    layoutWithRegions: true, layoutRevision: 1, extras: '{}',
  });
  const { initial } = connection;
  let before = () => {};
  /** What was sent to the worker, and when a decision was answered. */
  const sent: string[] = [];
  const { edit } = connection.client.call;
  connection.client.call.edit = async envelope => {
    sent.push(envelope.kind);
    if (envelope.kind === 'insertEquation') return edit(envelope).then(answer => new Promise(go => setTimeout(go, 20, answer)));
    if (envelope.kind !== 'acceptRevision' && envelope.kind !== 'rejectRevision') return edit(envelope);
    before();
    const answer = await edit(envelope);
    sent.push('answer');
    return answer;
  };
  const present = (frame: DocxCommandFrame) => { discardCommandPresentation(frame); return true; };
  const echo = { paint() {}, drop() {}, present };
  const session = createDocxWorkerEditSession<Uint8Array, PeerlessEchoIntent>({ source, connection, echo,
    maxRecoveryAttempts: 0, recovery: { reopen: async () => { throw new Error('Unexpected reopen'); } } });
  const identity = { session: initial.session, incarnation: initial.incarnation, epoch: initial.epoch };
  const viewStore = createPeerlessViewStore({ identity, ...session.state, workerSelection: session.state.selection, anchors: null, geometry: null });
  const unsubscribe = session.subscribe(state => viewStore.acceptWorkerState(identity, state));
  const echoPainter = createEchoPainter({ canvasForPage: () => null });
  const admission = createInputAdmission({ session, viewStore, echoPainter });
  const controller = createPeerlessShellController({ read: client.documentRead.bind(client), focus() {}, zoom: 1 });
  controller.attach({ session, viewStore, admission, commands: createPeerlessCommandBinding(admission), echoPainter,
    presentation: { hooks: echo, present, invalidate() {}, dispose() {} } });
  return {
    admission, sent,
    /** Somebody else types right before the worker gets the decision, which refuses it. */
    overtakeDecisions() {
      before = () => {
        other.insertText({ story: 'body', paraId: other.paragraphs('body')[2]!.paraId, offset: 0 }, 'x');
        engine.applyUpdate(other.encodeStateAsUpdate(engine.encodeStateVector()));
      };
    },
    decide: (kind: 'acceptRevision' | 'rejectRevision', revisionId: string) => controller.submit({ kind, payload: { revisionId } }),
    type: (text: string) => controller.submit({ kind: 'insertText', payload: { text } }),
    enter: () => controller.submit({ kind: 'paragraphBreak', payload: {} }),
    paste: (text: string) => { admitDeferredPaste(admission, { isCurrent: () => true, resolve: async () => [{ kind: 'insertText', payload: { text } }] }); },
    /** A click in front of a line, where it is drawn now. */
    async clickAt(line: number) {
      const { paraId } = engine.paragraphs('body')[line]!, { layoutRevision } = initial.frame!.payload, frameEpoch = initial.frame!.revision;
      const read = await client.documentRead({ kind: 'readParagraphs', request: { view: 'accepted', paraIds: [] } });
      const drawn = await client.documentRead({ kind: 'rangeHighlights', ranges: [{ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 3 } }],
        expectVersion: read.version });
      const { pageId, pageIndex, x, y, height } = drawn.value!.rects[0]![0]!;
      return () => controller.submit({ kind: 'selectPoint', payload: { page: { pageId, pageIndex }, x: x + 0.5, y: y + height / 2, layoutRevision, frameEpoch, clickCount: 1,
        modifiers: { shift: false, alt: false, ctrl: false, meta: false } } });
    },
    send: controller.submit,
    /** What is bold in the first line, and whether the line is centered. */
    firstLine: () => {
      const line = engine.paragraphSegments('body', [0])[0]!;
      return { bold: line.flatMap((part) => part.kind === 'text' && part.attributes.bold ? [part.text] : []).join(''), centered: JSON.stringify(line.at(-1)).includes('"center"') };
    },
    undo: () => controller.submit({ kind: 'undo', payload: {} }),
    /** Marks 'Seed' by the numbers it had when somebody looked for it. */
    mark: () => controller.submit({ kind: 'select', payload: { selection: { anchor: { ...at, offset: 0 }, focus: at } } }),
    texts: () => engine.paragraphs('body').map(({ text }) => text),
    /** The first line with each equation in its place. */
    withEquations: () => engine.paragraphSegments('body', [0])[0]!.map((part) =>
      part.kind === 'text' ? part.text : part.kind === 'embed' && part.embedKind === 'math' ? '[equation]' : '').join(''),
    left: () => engine.geometryReader.listRevisions().map(({ revisionId }) => revisionId),
    async close() {
      controller.dispose(); unsubscribe(); admission.dispose(); echoPainter.dispose(); viewStore.dispose();
      await session.dispose(); client.destroy(); other.destroy();
    },
  };
}
const executed = { ok: true, status: 'executed' } as const;

describe.each([['acceptRevision', 'One first'], ['rejectRevision', 'One ']] as const)('what is typed right after %s', (kind, decided) => {
  test('is written once the change is decided', async () => {
    const editor = await openEditor();
    try {
      const decision = editor.decide(kind, '7'), typed = ['a', 'b', 'c'].map(editor.type);
      expect(await decision).toEqual(executed);
      expect(await Promise.all(typed)).toEqual([executed, executed, executed]);
      expect(editor.texts()).toEqual(['Seedabc', decided, 'Two second']);
      expect(editor.left()).toEqual(['8']);
    } finally { await editor.close(); }
  }, 20_000);

  test('is written although the decision is refused', async () => {
    const editor = await openEditor();
    editor.overtakeDecisions();
    try {
      const decision = editor.decide(kind, '7'), typed = ['a', 'b', 'c'].map(editor.type);
      expect(await decision).toMatchObject({ ok: false, failure: { message: 'stale-version' } });
      expect(await Promise.all(typed)).toEqual([executed, executed, executed]);
      expect(editor.texts()).toEqual(['Seedabc', 'One first', 'xTwo second']);
    } finally { await editor.close(); }
  }, 20_000);

  test('and after a second decision is written too', async () => {
    const editor = await openEditor();
    try {
      const sent = [editor.type('a'), editor.decide(kind, '7'), editor.type('b'), editor.decide('acceptRevision', '8'), editor.type('c')];
      expect(await Promise.all(sent)).toEqual(sent.map(() => executed));
      expect(editor.texts()).toEqual(['Seedabc', decided, 'Two second']);
      expect(editor.left()).toEqual([]);
    } finally { await editor.close(); }
  }, 20_000);
});

describe.each([['taken', false], ['refused', true]] as const)('right behind a decision that is %s', (_word, refused) => {
  test.each([
    ['a format', { kind: 'toggleMark', payload: { mark: { type: 'bold' } } }, 'Seedx', { bold: 'x', centered: false }],
    ['an alignment', { kind: 'setParagraphAttrs', payload: { attrs: { alignment: 'center' } } }, 'Seedx', { bold: '', centered: true }],
    ['an arrow key', { kind: 'navigate', payload: { unit: 'character', direction: 'backward', extend: false } }, 'Seexd', { bold: '', centered: false }],
  ] as const)('%s works where the caret stands, and so does what is typed next', async (_name, intent, text, shown) => {
    const editor = await openEditor();
    if (refused) editor.overtakeDecisions();
    try {
      const [decision, sent, typed] = await Promise.all([editor.decide('acceptRevision', '7'), editor.send(intent as never), editor.type('x')]);
      expect([decision.ok, sent.ok, typed]).toEqual([!refused, true, executed]);
      expect(editor.sent).toEqual(['acceptRevision', 'answer', intent.kind, 'insertText']);
      expect(editor.texts()[0]).toBe(text);
      expect(editor.firstLine()).toEqual(shown);
    } finally { await editor.close(); }
  }, 20_000);
});

test('a place read before a decision that is refused is not used behind what waits for it, nor what is typed there', async () => {
  const editor = await openEditor();
  editor.overtakeDecisions();
  try {
    const arrow = { kind: 'navigate', payload: { unit: 'character', direction: 'backward', extend: false } } as never;
    const sent = [editor.decide('acceptRevision', '7'), editor.send(arrow), editor.mark(), editor.type('X')];
    expect((await Promise.all(sent)).map(({ ok }) => ok)).toEqual([false, true, false, false]);
    expect(editor.texts()).toEqual(['Seed', 'One first', 'xTwo second']);
  } finally { await editor.close(); }
}, 20_000);

test('Enter, an undo and what is typed around them keep their order behind a decision', async () => {
  const editor = await openEditor();
  try {
    const sent = [editor.decide('acceptRevision', '7'), editor.undo(), editor.type('a'), editor.enter(), editor.type('b')];
    expect(await Promise.all(sent)).toEqual(sent.map(() => executed));
    expect(editor.texts()).toEqual(['Seeda', 'b', 'One first', 'Two second']);
    expect(editor.left()).toEqual(['7', '8']);
  } finally { await editor.close(); }
}, 20_000);

test('a place read before the decision is not used after it, nor what is typed there', async () => {
  const editor = await openEditor();
  try {
    const sent = [editor.decide('rejectRevision', '7'), editor.mark(), editor.type('X')];
    expect(await Promise.all(sent)).toMatchObject([{ ok: true }, { ok: false }, { ok: false }]);
    const behindText = [editor.decide('rejectRevision', '8'), editor.type('a'), editor.mark(), editor.type('X')];
    expect(await Promise.all(behindText)).toMatchObject([{ ok: true }, { ok: true }, { ok: false }, { ok: false }]);
    expect(editor.texts()).toEqual(['Seeda', 'One ', 'Two ']);
  } finally { await editor.close(); }
}, 20_000);

test('composed text is written behind a decision, and a place read meanwhile is not used', async () => {
  const editor = await openEditor();
  try {
    const decision = editor.decide('acceptRevision', '7');
    const { slot, target } = editor.admission.reserveComposition();
    editor.admission.composeText(slot, 'n');
    const meanwhile = [editor.mark(), editor.type('X')];
    const composed = editor.admission.settleComposition(slot, { text: 'ne', target });
    expect(await decision).toEqual(executed);
    expect(composed.status === 'submitted' && await composed.ticket.ack).toMatchObject({ status: 'applied' });
    expect(await Promise.all(meanwhile)).toMatchObject([{ ok: false }, { ok: false }]);
    expect(editor.texts()).toEqual(['Seedne', 'One first', 'Two second']);
  } finally { await editor.close(); }
}, 20_000);

test('what hangs on a refused selection is not typed because a decision stands in between', async () => {
  const editor = await openEditor();
  try {
    const sent = [editor.type('a'), editor.mark(), editor.decide('acceptRevision', '7'), editor.type('X')];
    expect(await Promise.all(sent)).toMatchObject([{ ok: true }, { ok: false }, { ok: false }, { ok: false }]);
    expect(editor.texts()).toEqual(['Seeda', 'One first', 'Two second']);
  } finally { await editor.close(); }
}, 20_000);

test('two decisions in a row are both taken', async () => {
  const editor = await openEditor();
  try {
    expect(await Promise.all([editor.decide('acceptRevision', '7'), editor.decide('rejectRevision', '8')])).toEqual([executed, executed]);
    expect(editor.texts()).toEqual(['Seed', 'One first', 'Two ']);
    expect(editor.left()).toEqual([]);
  } finally { await editor.close(); }
}, 20_000);

describe.each([
  ['refused', '<m:oMath/>', { ok: false, failure: { code: 'invalid-arguments', message: 'invalid equation: m:oMath is empty' } }, ''],
  ['inserted', '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>', executed, '[equation]'],
] as const)('right behind an equation that is %s', (_word, omml, answer, shown) => {
  const equation = { kind: 'insertEquation', payload: { omml } } as never;

  test('what is typed is written, in order', async () => {
    const editor = await openEditor();
    try {
      const sent = [editor.type('z'), editor.send(equation), ...['a', 'b', 'c'].map(editor.type)];
      expect(await Promise.all(sent)).toEqual([executed, answer, executed, executed, executed]);
      expect(editor.withEquations()).toBe(`Seedz${shown}abc`);
    } finally { await editor.close(); }
  }, 20_000);

  test('a click, a paste and a letter that wait for it land where they were put', async () => {
    const editor = await openEditor();
    try {
      const click = await editor.clickAt(2);
      const sent = [editor.send(equation), click()];
      editor.paste('P');
      sent.push(editor.type('X'));
      expect((await Promise.all(sent)).map(({ ok }) => ok)).toEqual([answer.ok, true, true]);
      expect(editor.withEquations()).toBe(`Seed${shown}`);
      expect(editor.texts()).toEqual([expect.any(String), 'One first', 'PXTwo second']);
      expect(editor.sent).toEqual(['insertEquation', 'selectPoint', 'insertText', 'insertText']);
    } finally { await editor.close(); }
  }, 20_000);

  test('gridlines switched on do not take what is typed next along', async () => {
    const editor = await openEditor();
    try {
      const gridlines = { kind: 'setRenderEnvironment', payload: { themeColors: {}, showHiddenText: false, showTableGridlines: true } } as never;
      const sent = [editor.send(equation), editor.send(gridlines), editor.type('X')];
      expect((await Promise.all(sent)).map(({ ok }) => ok)).toEqual([answer.ok, true, true]);
      expect(editor.withEquations()).toBe(`Seed${shown}X`);
    } finally { await editor.close(); }
  }, 20_000);

  test.each([
    ['an arrow key', { kind: 'navigate', payload: { unit: 'character', direction: 'backward', extend: false } }, ''],
    ['a letter', { kind: 'insertText', payload: { text: 'a' } }, 'a'],
    ['bold as a format', { kind: 'formatRange', payload: { delta: { bold: true } } }, ''],
  ] as const)('a place read before it is not used behind %s, nor what is typed there', async (_name, intent, text) => {
    const editor = await openEditor();
    try {
      const sent = [editor.send(equation), editor.send(intent as never), editor.mark(), editor.type('X')];
      expect((await Promise.all(sent)).map(({ ok }) => ok)).toEqual([answer.ok, true, false, false]);
      expect(editor.withEquations()).toBe(`Seed${shown}${text}`);
    } finally { await editor.close(); }
  }, 20_000);

  test.each([
    ['bold', { kind: 'toggleMark', payload: { mark: { type: 'bold' } } }],
    ['bold as a format', { kind: 'formatRange', payload: { delta: { bold: true } } }],
  ] as const)('%s holds for what is typed next', async (_name, intent) => {
    const editor = await openEditor();
    try {
      const [first, format, typed] = await Promise.all([editor.send(equation), editor.send(intent as never), editor.type('x')]);
      expect([first, format.ok, typed]).toEqual([answer, true, executed]);
      expect(editor.withEquations()).toBe(`Seed${shown}x`);
      expect(editor.firstLine().bold).toBe('x');
    } finally { await editor.close(); }
  }, 20_000);
});
