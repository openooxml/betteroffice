import { afterEach, beforeAll, expect, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes, type PartsMap } from '../docx/rezip/parts';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';
import { createDocxCommandConnection } from './residentCommandConnection';
import type { DocxEngineWorkerResponse } from './residentEngineWorkerProtocol';
import { createDocxWorkerEditSession } from './createDocxWorkerEditSession';
import { mergeDocxHostMetadata, saveEditorDocument } from './editorSave';
import * as headerFooterSave from './headerFooterSave';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';
import { yrsToDocument } from './yrsToDocument';
import { closeCommandEngines, openCommandEngine, TIMEOUT } from './residentCommandTestSupport';
import { MAX_SYNC_CHUNKS_BYTES, MAX_UPDATE_BYTES } from './residentCommandActions';
import { encodeUpdate, MAX_COLLABORATION_FRAME_BYTES, stateVectorClock } from '../collaboration/protocol';
import { applyFrameDeltaOwned, decodeFrameDelta, type RetainedFrame } from '../layout/render/frameDelta';
import type { Document } from '../types/document';
import type { DocxProposalInput } from './proposals';
import * as wasm from './wasm/index';
import { CollaborationProvider } from '../collaboration/provider';
import { createAsyncCollaborationReplica } from '../collaboration/asyncReplica';
import type { CollaborationError, CollaborationTransport, CollaborationTransportEvent } from '../collaboration/types';

let start: Awaited<ReturnType<typeof residentWorkerFactory>>;
beforeAll(async () => {
  await openCommandEngine();
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(process.cwd(), 'packages/docx/src/wasm/generated/opc/ooxml_opc_bg.wasm'))));
  start = await residentWorkerFactory({ transferBuffers: true });
}, 30_000);
afterEach(closeCommandEngines);

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const SEED_BODY = '<w:p><w:r><w:t>Seed</w:t></w:r></w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Second</w:t></w:r></w:p>';

function documentBytes(header?: string, body = SEED_BODY, sectPr = '<w:sectPr/>') {
  const parts: PartsMap = new Map();
  const set = (name: string, xml: string) => parts.set(name, toBytes(xml));
  set('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    (header === undefined ? '' : '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>') + '</Types>');
  set('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`);
  if (header !== undefined) {
    set('word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdH1" Type="${REL}/header" Target="header1.xml"/></Relationships>`);
    set('word/header1.xml', `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>${header}</w:t></w:r></w:p></w:hdr>`);
  }
  set('word/document.xml', `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"${header === undefined ? '' : ` xmlns:r="${REL}"`}><w:body>${body}` +
    (header === undefined ? sectPr : '<w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/></w:sectPr>') + '</w:body></w:document>');
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

async function parsedDocument(bytes = documentBytes()): Promise<Document> {
  const parser = await createYrsSession({ clientId: 9299 });
  try {
    parser.openDocx(bytes, true);
    return parser.materializeDocx()!;
  } finally { parser.destroy(); }
}

async function openCommands(clientId: number, initialUpdate?: Uint8Array, document?: Document, bytes = documentBytes(), worker = start(clientId)) {
  const client = new DocxSourceWorkerClient(worker);
  const opened = await client.openSource({ ...(document ? { document } : { bytes }), collaboration: { clientId, initialUpdate } });
  const engine = worker.sessions[0]!;
  const at = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 4 };
  const initial = await client.commandInit({ session: `replica-${clientId}`, incarnation: 1, epoch: 1,
    readOnly: false, selection: { anchor: at, focus: at },
    fonts: [new Uint8Array(readFileSync('crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf'))],
    layoutInput: JSON.stringify({ bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
      measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' }, fontChains: { 'liberation sans|0|0': [0] } }, renderEnv: {} }),
    layoutWithRegions: true, layoutRevision: 1, extras: '{}',
  });
  return { worker, client, engine, initial, opened };
}

async function open(clientId: number, initialUpdate?: Uint8Array, document?: Document, bytes = documentBytes(), worker = start(clientId)) {
  const { client, engine, initial, opened } = await openCommands(clientId, initialUpdate, document, bytes, worker);
  const session = createDocxWorkerEditSession({ source: bytes,
    connection: await createDocxCommandConnection(client, initial),
    echo: { paint() {}, drop() {}, present() {} }, maxRecoveryAttempts: 0,
    recovery: { reopen: () => Promise.reject(new Error('Unexpected reopen')) },
  });
  return { worker, client, engine, initial, session, opened };
}

const remoteUpdate = (target: { engine: { encodeStateVector(): Uint8Array } }, source: { encodeStateAsUpdate(vector?: Uint8Array): Uint8Array }) =>
  source.encodeStateAsUpdate(target.engine.encodeStateVector()).slice().buffer;
const merge = { lane: 'collab', fence: true } as const;
const clocks = (vector: Uint8Array) => {
  let at = 0;
  const read = () => { let value = 0; for (let scale = 1; ; scale *= 128) { const byte = vector[at++]!; value += (byte & 127) * scale; if (byte < 128) return value; } };
  return Object.fromEntries(Array.from({ length: read() }, () => [read(), read()]));
};

for (const input of ['bytes', 'document'] as const) {
  test(`a ${input} source joins a room from the shared state without seeding its own stories`, async () => {
    const a = await open(9201);
    const b = await open(9202, a.engine.encodeState(), input === 'document' ? await parsedDocument() : undefined);
    const pushed: Uint8Array[] = [];
    const off = b.client.onCollabUpdates(event => pushed.push(...event.updates));
    try {
      expect(b.engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['Seed', 'Second']);
      expect(b.engine.paragraphs('body')).toEqual(a.engine.paragraphs('body'));
      expect((await b.session.submit('insertText', { text: 'B' }).ack).status).toBe('applied');
      expect(pushed.length).toBeGreaterThan(0);
      for (const update of pushed) await a.session.submit('applyRemoteUpdate', { update: update.slice().buffer }, { lane: 'collab', fence: true }).ack;
      expect(a.engine.paragraphs('body')).toEqual(b.engine.paragraphs('body'));
    } finally { off(); a.session.dispose(); b.session.dispose(); }
  }, TIMEOUT);
}

test('reserved protocol client ids are refused', async () => {
  for (const clientId of [Number.MAX_SAFE_INTEGER - 1, Number.MAX_SAFE_INTEGER]) await expect(createYrsSession({ clientId })).rejects.toThrow(RangeError);
  const session = await createYrsSession({ clientId: Number.MAX_SAFE_INTEGER - 2 });
  expect(session.clientId).toBe(Number.MAX_SAFE_INTEGER - 2);
  session.destroy();
}, TIMEOUT);

test('a pinned id opens under a fresh id when the opened state lags the clock it emitted', async () => {
  const bytes = documentBytes();
  const a = await open(9501, undefined, undefined, bytes, start());
  const before = a.engine.encodeState();
  const clocks: number[] = [];
  const off = a.client.onCollabUpdates(event => { if (event.clock !== undefined) clocks.push(event.clock); });
  try {
    expect(a.engine.clientId).toBe(9501);
    expect((await a.session.submit('insertText', { text: ' typed while pinned' }).ack).status).toBe('applied');
    const clock = clocks.at(-1)!;
    expect(clock).toBeGreaterThan(0);
    expect(clock).toBe(stateVectorClock(a.engine.encodeStateVector(), 9501));
    for (const [initialUpdate, kept] of [[before, false], [a.engine.encodeState(), true]] as const) {
      const worker = start();
      const client = new DocxSourceWorkerClient(worker);
      try {
        const opened = await client.openSource({ bytes, collaboration: { clientId: 9501, initialUpdate, clientClock: clock } });
        expect(opened.clientId === 9501).toBe(kept);
        expect(worker.sessions.map(session => session.clientId)).toEqual(kept ? [9501] : [9501, opened.clientId!]);
      } finally { client.destroy(); }
    }
  } finally { off(); a.session.dispose(); }
}, TIMEOUT);

test('a pinned id that seeds again opens under a fresh id and converges with a peer of its first seed', async () => {
  const seed = async (body: string, clientClock?: number) => {
    const worker = start();
    const client = new DocxSourceWorkerClient(worker);
    const opened = await client.openSource({ bytes: documentBytes(undefined, body), collaboration: { clientId: 9511, clientClock } });
    return { client, opened, engine: worker.sessions.at(-1)! };
  };
  const first = await seed(SEED_BODY);
  const peer = await createYrsSession({ clientId: 9512 });
  const second = await seed(`${SEED_BODY}<w:p><w:r><w:t>A longer replacement seed</w:t></w:r></w:p>`, stateVectorClock(first.opened.stateVector, 9511));
  try {
    peer.loadState(first.engine.encodeState());
    expect(second.opened.clientId).not.toBe(9511);
    expect(second.engine.clientId).toBe(second.opened.clientId!);
    peer.applyUpdate(second.engine.encodeStateAsUpdate(peer.encodeStateVector()));
    second.engine.applyUpdate(peer.encodeStateAsUpdate(second.engine.encodeStateVector()));
    expect(peer.paragraphs('body')).toEqual(second.engine.paragraphs('body'));
  } finally { first.client.destroy(); second.client.destroy(); peer.destroy(); }
}, TIMEOUT);

test('a pinned session reports its own clocks held at open and merged from a peer', async () => {
  const bytes = documentBytes();
  const a = await open(9521, undefined, undefined, bytes, start());
  const checkpoint = a.engine.encodeState();
  const held = stateVectorClock(a.engine.encodeStateVector(), 9521);
  expect((await a.session.submit('insertText', { text: ' later' }).ack).status).toBe('applied');
  const b = await open(9521, checkpoint, undefined, bytes, start());
  const clocks: number[] = [];
  const off = b.client.onCollabUpdates(event => { if (event.clock !== undefined) clocks.push(event.clock); });
  try {
    expect(held).toBeGreaterThan(0);
    expect((await b.session.submit('applyRemoteUpdate', { update: remoteUpdate(b, a.engine) }, merge).ack).status).toBe('applied');
    expect(clocks).toEqual([stateVectorClock(a.engine.encodeStateVector(), 9521)]);
    expect(clocks[0]).toBeGreaterThan(held);
    expect(b.opened.clientClock).toBe(held);
  } finally { off(); a.session.dispose(); b.session.dispose(); }
}, TIMEOUT);

test('a reload with the same client id keeps earlier comments and revision ids when new ones are added', async () => {
  const bytes = documentBytes();
  const seed = await open(9530, undefined, undefined, bytes, start());
  const a = await open(9531, seed.engine.encodeState(), undefined, bytes, start());
  const edit = async (replica: Replica, index: number, body: string, text: string) => {
    const paraId = replica.engine.paragraphs('body')[index]!.paraId;
    expect((await replica.session.submit('addComment', { ranges: [{ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 4 } }],
      author: 'Ada', date: '2026-01-01', body, expectVersion: replica.engine.proposalEngine.version() }).ack).status).toBe('applied');
    const at = { story: 'body', paraId, offset: 2 };
    expect((await replica.session.submit('insertText', { selection: { anchor: at, focus: at }, text,
      suggesting: { name: 'Ada', date: '2026-01-01' } }).ack).status).toBe('applied');
  };
  await edit(a, 0, 'First', 'one');
  const b = await open(9531, a.engine.encodeState(), undefined, bytes, start());
  try {
    expect(b.opened.clientId).toBe(9531);
    expect(b.engine.clientId).toBe(9531);
    await edit(b, 1, 'Second', 'two');
    expect(b.engine.listComments().map(comment => comment.body).sort()).toEqual(['First', 'Second']);
    expect(new Set(b.engine.listComments().map(comment => comment.id)).size).toBe(2);
    const revisionIds = b.engine.proposalEngine.listRevisions().map(({ revisionId }) => revisionId);
    expect(new Set(revisionIds).size).toBe(2);
  } finally { seed.session.dispose(); a.session.dispose(); b.session.dispose(); }
}, TIMEOUT);

test('two worker command sessions converge with reordered and duplicated updates', async () => {
  const a = await open(9201);
  const b = await open(9202, a.engine.encodeState());
  const left: ArrayBuffer[] = [], right: ArrayBuffer[] = [];
  const offA = a.client.onCollabUpdates(event => left.push(...event.updates.map(u => u.slice().buffer)));
  const offB = b.client.onCollabUpdates(event => right.push(...event.updates.map(u => u.slice().buffer)));
  try {
    await Promise.all([a.session.submit('insertText', { text: 'A' }).ack, b.session.submit('insertText', { text: 'B' }).ack]);
    await a.session.submit('insertText', { text: 'a' }).ack;
    for (const update of [...left].reverse()) await b.session.submit('applyRemoteUpdate', { update }, { lane: 'collab', fence: true }).ack;
    for (const update of [...right, ...right]) await a.session.submit('applyRemoteUpdate', { update }, { lane: 'collab', fence: true }).ack;
    for (const update of left) await b.session.submit('applyRemoteUpdate', { update }, { lane: 'collab', fence: true }).ack;
    expect(a.engine.paragraphs('body')).toEqual(b.engine.paragraphs('body'));
    expect(a.engine.paragraphs('body')[0]!.text).toContain('A');
    expect(a.engine.paragraphs('body')[0]!.text).toContain('B');
  } finally { offA(); offB(); a.session.dispose(); b.session.dispose(); }
}, TIMEOUT);

const ROOM_BODY = ['ALPHA BETA', 'GAMMA DELTA', 'EPSILON ZETA', 'ETA THETA']
  .map(text => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`).join('');

test('a worker replica survives a remote update that arrives before the update it depends on and converges once it does', async () => {
  const failures: string[] = [];
  const awaited: string[] = [];
  for (const steps of [['split', 'undo'], ['deleteAcross', 'split', 'undo'], ['section', 'split', 'undo'],
    ['section', 'deleteAcross', 'split', 'undo'], ['table', 'deleteAcross', 'split', 'undo']]) {
    const bytes = documentBytes(undefined, ROOM_BODY);
    const a = await open(9201, undefined, undefined, bytes);
    const b = await open(9202, a.engine.encodeState(), undefined, bytes);
    let sent: ArrayBuffer[] = [];
    const back: ArrayBuffer[] = [];
    const offA = a.client.onCollabUpdates(event => sent.push(...event.updates.map(u => u.slice().buffer)));
    const offB = b.client.onCollabUpdates(event => back.push(...event.updates.map(u => u.slice().buffer)));
    const point = (index: number, offset: number) => ({ story: 'body', paraId: a.engine.paragraphs('body')[index]!.paraId, offset });
    const caret = (index: number, offset: number) => ({ selection: { anchor: point(index, offset), focus: point(index, offset) } });
    const label = steps.join('+');
    try {
      const groups: ArrayBuffer[][] = [];
      for (const step of steps) {
        sent = [];
        const [kind, payload] = step === 'split' ? ['paragraphBreak', caret(0, 3)]
          : step === 'deleteAcross' ? ['deleteBackward', { selection: { anchor: point(0, 3), focus: point(1, Math.min(4, a.engine.paragraphs('body')[1]!.text.length)) } }]
            : step === 'section' ? ['insertSectionBreak', { ...caret(1, 2), type: 'continuous' }]
              : step === 'table' ? ['insertTable', { ...caret(1, 0), rows: 2, columns: 2 }] : ['undo', {}];
        const status = (await a.session.submit(kind as 'undo', payload as Record<string, never>).ack).status;
        if (status !== 'applied') failures.push(`${label}: ${step} ${status}`);
        groups.push(sent);
      }
      const late = groups.at(-2)!, early = groups.at(-1)!;
      for (const update of groups.slice(0, -2).flat()) await b.session.submit('applyRemoteUpdate', { update }, merge).ack;
      const vector = b.engine.encodeStateVector().slice();
      for (const update of [...early, ...late]) {
        const outcome = await b.session.submit('applyRemoteUpdate', { update }, merge).ack.then(ack => ack.status, (error: unknown) => String(error));
        if (outcome !== 'applied' && outcome !== 'noop') {
          const held = early.includes(update) && Buffer.compare(vector, b.engine.encodeStateVector()) === 0;
          failures.push(`${label}: ${outcome} (structs held after the early update: ${held}, failed: ${b.client.hasFailed()})`);
          break;
        }
        if (update === early.at(-1) && b.engine.hasPendingUpdate()) awaited.push(label);
      }
      if (b.client.hasFailed()) continue;
      for (const update of back) await a.session.submit('applyRemoteUpdate', { update }, merge).ack;
      expect(clocks(b.engine.encodeStateVector())).toEqual(clocks(a.engine.encodeStateVector()));
      expect(b.engine.paragraphs('body').map(p => p.text)).toEqual(a.engine.paragraphs('body').map(p => p.text));
      expect(b.engine.hasPendingUpdate()).toBe(false);
      const at = { story: 'body', paraId: b.engine.paragraphs('body')[0]!.paraId, offset: 0 };
      expect((await b.session.submit('insertText', { selection: { anchor: at, focus: at }, text: 'x' }).ack).status).toBe('applied');
    } finally { offA(); offB(); a.session.dispose(); b.session.dispose(); }
  }
  expect(failures).toEqual([]);
  expect(awaited.length).toBeGreaterThan(0);
}, TIMEOUT * 3);

test('a worker replica whose projection fails with no update pending fails loudly', async () => {
  const a = await open(9201);
  const b = await open(9202, a.engine.encodeState());
  const errors: CollaborationError[] = [];
  let receive: ((event: CollaborationTransportEvent) => void) | undefined;
  let applying: Promise<unknown> | undefined;
  const transport: CollaborationTransport = {
    connect() {}, disconnect() {}, send() { return true; },
    onEvent(listener) { receive = listener; return () => { receive = undefined; }; },
  };
  const provider = new CollaborationProvider(createAsyncCollaborationReplica({
    clientId: 9202,
    encodeStateVector: async () => b.engine.encodeStateVector(),
    encodeStateAsUpdate: async vector => b.engine.encodeStateAsUpdate(vector),
    applyUpdate: update => (applying = b.session.submit('applyRemoteUpdate', { update: update.slice().buffer }, merge).ack),
    onUpdate: listener => b.client.onCollabUpdates(event => event.updates.forEach(update => listener(update, 'local'))),
  }), transport);
  provider.onError(error => errors.push(error));
  const pending: boolean[] = [];
  spyOn(b.engine, 'layoutDocumentWithRegionsAfterEdit').mockImplementation(() => {
    pending.push(b.engine.hasPendingUpdate());
    throw new Error('story "body" contains an unsupported embed at 3');
  });
  try {
    provider.connect();
    receive!({ type: 'open' });
    expect((await a.session.submit('insertText', { text: '!' }).ack).status).toBe('applied');
    receive!({ type: 'message', data: encodeUpdate(new Uint8Array(remoteUpdate(b, a.engine))) });
    await applying?.catch(() => {});
    await new Promise(resolve => setTimeout(resolve, 0));
    expect(pending.length).toBeGreaterThan(0);
    expect(pending).not.toContain(true);
    expect(errors[0]?.message).toContain('unsupported embed at 3');
    expect(b.client.hasFailed()).toBe(true);
  } finally { provider.destroy(); a.session.dispose(); b.session.dispose(); }
}, TIMEOUT);

test('a comment that reaches a worker replica before the text it is anchored on lays out and resolves once the text arrives', async () => {
  const a = await open(9201);
  const b = await open(9202, a.engine.encodeState());
  const c = await open(9203, a.engine.encodeState());
  let fromA: ArrayBuffer[] = [];
  const fromB: ArrayBuffer[] = [];
  const offA = a.client.onCollabUpdates(event => fromA.push(...event.updates.map(u => u.slice().buffer)));
  const offB = b.client.onCollabUpdates(event => fromB.push(...event.updates.map(u => u.slice().buffer)));
  const apply = (target: typeof c, update: ArrayBuffer) =>
    target.session.submit('applyRemoteUpdate', { update }, merge).ack.then(ack => ack.status, (error: unknown) => String(error));
  try {
    expect((await b.session.submit('insertText', { text: 'B' }).ack).status).toBe('applied');
    for (const update of fromB) expect(await apply(a, update)).toBe('applied');
    fromA = [];
    const [first, second] = a.engine.paragraphs('body').map(paragraph => paragraph.paraId);
    const range = { story: 'body', start: { paraId: first!, offset: 4 }, end: { paraId: first!, offset: 5 } };
    expect((await a.session.submit('addComment', { ranges: [range], author: 'Ada', date: '2026-01-01', body: 'Note',
      expectVersion: a.engine.proposalEngine.version() }).ack).status).toBe('applied');
    const at = { story: 'body', paraId: second!, offset: 0 };
    expect((await a.session.submit('insertText', { selection: { anchor: at, focus: at }, text: 'A' }).ack).status).toBe('applied');
    expect(fromA.length).toBeGreaterThan(0);

    for (const update of fromA) expect(await apply(c, update)).toBe('applied');
    expect(c.client.hasFailed()).toBe(false);
    const id = a.engine.listComments()[0]!.id;
    expect(c.engine.listComments().map(comment => comment.id)).toEqual([id]);
    expect(await commentedText(c)).toBe('');
    expect((await c.client.save({ comments: [] })).bytes.byteLength).toBeGreaterThan(0);
    for (const update of fromB) expect(await apply(c, update)).toBe('applied');
    expect(c.engine.resolveComment(id)).toEqual(a.engine.resolveComment(id));
    const highlighted = await commentedText(a);
    expect(highlighted).not.toBe('');
    expect(await commentedText(c)).toBe(highlighted);
    expect(c.engine.paragraphs('body')).toEqual(a.engine.paragraphs('body'));
    const end = { story: 'body', paraId: first!, offset: 5 };
    expect((await c.session.submit('insertText', { selection: { anchor: end, focus: end }, text: 'C' }).ack).status).toBe('applied');
  } finally { offA(); offB(); a.session.dispose(); b.session.dispose(); c.session.dispose(); }
}, TIMEOUT);
test('update push precedes command ack and queued typing survives a merge', async () => {
  const a = await open(9201);
  const b = await open(9202, a.engine.encodeState());
  const events: string[] = [];
  a.client.onCollabUpdates(() => { throw new Error('Listener failure'); });
  const off = a.client.onCollabUpdates(() => { events.push('update'); });
  try {
    await a.session.submit('insertText', { text: 'A' }).ack.then(() => events.push('ack'));
    expect(events).toEqual(['update', 'ack']);
    await b.session.submit('insertText', { text: 'B' }).ack;
    const merge = a.session.submit('applyRemoteUpdate', { update: b.engine.encodeStateAsUpdate(a.engine.encodeStateVector()).slice().buffer }, { lane: 'collab', fence: true });
    const typing = a.session.submit('insertText', { text: '!' }, { after: merge });
    expect((await merge.ack).status).toBe('applied');
    expect((await typing.ack).status).toBe('applied');
    expect(a.engine.paragraphs('body')[0]!.text).toContain('!');
    const pending = a.session.submit('insertText', { text: 'discard' });
    a.session.dispose();
    expect((await pending.ack).status).toBe('cancelled');
  } finally { off(); a.session.dispose(); b.session.dispose(); }
}, TIMEOUT);

test('a composition types over its own text when a collaborator types at its caret between steps', async () => {
  const a = await open(9201);
  const b = await open(9202, a.engine.encodeState());
  try {
    const id = a.engine.paragraphs('body')[0]!.paraId;
    const first = a.session.submit('replaceSelection', { text: 'ㄱ' });
    expect((await first.ack).status).toBe('applied');
    expect((await b.session.submit('applyRemoteUpdate', { update: remoteUpdate(b, a.engine) }, merge).ack).status).toBe('applied');
    const at = { story: 'body', paraId: id, offset: 5 };
    expect((await b.session.submit('insertText', { selection: { anchor: at, focus: at }, text: 'X' }).ack).status).toBe('applied');
    expect((await a.session.submit('applyRemoteUpdate', { update: remoteUpdate(a, b.engine) }, merge).ack).status).toBe('applied');
    expect(a.engine.paragraphs('body')[0]!.text).toBe('SeedㄱX');
    // Each step follows the one before it, as the editor sends them.
    const second = a.session.submit('insertText', { text: '가', replaceBefore: 'ㄱ' }, { after: first });
    const third = a.session.submit('insertText', { text: '각', replaceBefore: '가' }, { after: second });
    expect((await second.ack).status).toBe('applied');
    expect((await third.ack).status).toBe('applied');
    expect(a.engine.paragraphs('body')[0]!.text).toBe('Seed각X');
    expect((await b.session.submit('applyRemoteUpdate', { update: remoteUpdate(b, a.engine) }, merge).ack).status).toBe('applied');
    expect(b.engine.paragraphs('body')[0]!.text).toBe('Seed각X');
  } finally { a.session.dispose(); b.session.dispose(); }
}, TIMEOUT);

test('cancelling preedit a collaborator already deleted lets the next command run', async () => {
  const a = await open(9201);
  const b = await open(9202, a.engine.encodeState());
  try {
    const id = a.engine.paragraphs('body')[0]!.paraId;
    const first = a.session.submit('replaceSelection', { text: 'か' }, { inputTime: 100 });
    expect((await first.ack).status).toBe('applied');
    expect((await b.session.submit('applyRemoteUpdate', { update: remoteUpdate(b, a.engine) }, merge).ack).status).toBe('applied');
    b.engine.deleteRange({ story: 'body', start: { paraId: id, offset: 4 }, end: { paraId: id, offset: 5 } });
    expect((await a.session.submit('applyRemoteUpdate', { update: remoteUpdate(a, b.engine) }, merge).ack).status).toBe('applied');
    expect(a.engine.paragraphs('body')[0]!.text).toBe('Seed');
    const cancel = a.session.submit('insertText', { text: '', replaceBefore: 'か' }, { after: first, inputTime: 100 });
    const next = a.session.submit('insertText', { text: '!' }, { after: cancel });
    expect((await cancel.ack).status).toBe('noop');
    expect((await next.ack).status).toBe('applied');
    expect(a.engine.paragraphs('body')[0]!.text).toBe('Seed!');
  } finally { a.session.dispose(); b.session.dispose(); }
}, TIMEOUT);

for (const failure of [
  { method: 'encodeStateAsUpdate', error: new WebAssembly.RuntimeError('collaboration trap'), code: 'trap' },
  { method: 'encodeStateVector', error: new Error('BetterOffice engine memory budget exceeded (16384 bytes over a 0-byte budget)'), code: 'out-of-memory' },
] as const) {
  test(`a ${failure.code} in ${failure.method} posts the failure with queued collaboration updates`, async () => {
    const { client, engine, worker } = await openCommands(9201);
    const queued: Uint8Array[] = [];
    const delivered: Uint8Array[] = [];
    const replies: DocxEngineWorkerResponse[] = [];
    const receive = worker.onmessage!;
    worker.onmessage = event => { replies.push(event.data); receive(event); };
    const offQueued = engine.onUpdate(update => queued.push(update));
    const offDelivered = client.onCollabUpdates(event => delivered.push(...event.updates));
    try {
      const paraId = engine.paragraphs('body')[0]!.paraId;
      engine.insertText({ story: 'body', paraId, offset: 0 }, 'Before the failure ');
      expect(queued.length).toBeGreaterThan(0);
      const vector = spyOn(engine, 'encodeStateVector').mockImplementation(() => { throw failure.error; });
      const diff = spyOn(engine, 'encodeStateAsUpdate');
      if (failure.method === 'encodeStateAsUpdate') diff.mockImplementation(() => { throw failure.error; });
      try {
        await expect(client.documentRead({ kind: 'collabDiff' })).rejects.toMatchObject({ code: failure.code });
        expect(vector).toHaveBeenCalledTimes(failure.method === 'encodeStateVector' ? 1 : 0);
        const failed = replies.filter(reply => !reply.ok && reply.terminal);
        expect(failed).toHaveLength(1);
        expect(failed[0]?.collabUpdates?.clock).toBeUndefined();
        expect(failed[0]?.collabUpdates?.updates.map(update => [...new Uint8Array(update)])).toEqual(queued.map(update => [...update]));
        expect(delivered).toEqual(queued);
      } finally { diff.mockRestore(); vector.mockRestore(); }
    } finally { offQueued(); offDelivered(); client.destroy(); }
  }, TIMEOUT);
}

test('presence reads are tied to the covering frame and unresolved anchors are marked', async () => {
  const a = await open(9201);
  const remote = await createYrsSession({ clientId: 9203 });
  try {
    const paragraphs = a.engine.paragraphs('body');
    const at = { story: 'body', paraId: paragraphs[1]!.paraId, offset: 3 };
    await a.session.submit('select', { selection: { anchor: at, focus: at } }).ack;
    const selected = await a.client.requestFullFrame();
    const cursor = a.engine.encodeSelection()!;
    const version = a.engine.proposalEngine.version();
    const read = { kind: 'collabPresence' as const, peers: [{ clientId: 9202, clock: 1, cursor }], pages: [1, 2] as [number, number],
      expectVersion: version, expectFrameEpoch: selected.frame!.revision, expectLayoutRevision: selected.frame!.payload.layoutRevision };
    expect((await a.client.documentRead(read)).value?.peers[0]).toMatchObject({ status: 'ok', caret: { pageIndex: 1 } });
    expect((await a.client.documentRead({ ...read, expectFrameEpoch: 999 })).value).toBeNull();
    expect((await a.client.documentRead({ ...read, peers: [{ clientId: 9202, clock: 2,
      cursor: { ...cursor, anchor: new Uint8Array([255]) } }] })).value?.peers[0]?.status).toBe('unresolved');
    remote.loadState(a.engine.encodeState());
    const table = remote.insertTable({ story: 'body', paraId: paragraphs[0]!.paraId, offset: 0 }, 1, 1);
    const story = table.createdStoryIds[0]!;
    const paraId = remote.paragraphs(story)[0]!.paraId;
    remote.insertText({ story, paraId, offset: 0 }, 'Anchor');
    await a.session.submit('applyRemoteUpdate', { update: remote.encodeStateAsUpdate(a.engine.encodeStateVector()).slice().buffer }, { lane: 'collab', fence: true }).ack;
    remote.setSelection({ story, paraId, offset: 3 });
    const deletedCursor = remote.encodeSelection()!;
    remote.deleteTable(table.table);
    await a.session.submit('applyRemoteUpdate', { update: remote.encodeStateAsUpdate(a.engine.encodeStateVector()).slice().buffer }, { lane: 'collab', fence: true }).ack;
    const frame = await a.client.requestFullFrame();
    const current = a.engine.proposalEngine.version();
    expect((await a.client.documentRead({ ...read, peers: [{ clientId: 9203, clock: 3, cursor: deletedCursor }], pages: [0, 2], expectVersion: current,
      expectFrameEpoch: frame.frame!.revision, expectLayoutRevision: frame.frame!.payload.layoutRevision })).value?.peers[0]?.status).toBe('unresolved');
  } finally { remote.destroy(); a.session.dispose(); }
}, TIMEOUT);

test('inferred remote carets rebase through a later local insert', async () => {
  const a = await open(9201);
  const remote = await createYrsSession({ clientId: 9203 });
  try {
    remote.loadState(a.engine.encodeState());
    const paraId = a.engine.paragraphs('body')[0]!.paraId;
    remote.insertText({ story: 'body', paraId, offset: 4 }, 'A');
    await a.session.submit('applyRemoteUpdate', { update: remote.encodeStateAsUpdate(a.engine.encodeStateVector()).slice().buffer }, { lane: 'collab', fence: true }).ack;
    const presence = async () => {
      const frame = (await a.client.requestFullFrame()).frame!;
      return (await a.client.documentRead({ kind: 'collabPresence', peers: [{ clientId: 9203, clock: 1,
        inferred: { story: 'body', paraId, offset: 5 } }], pages: [0, 1], expectVersion: a.engine.proposalEngine.version(),
        expectFrameEpoch: frame.revision, expectLayoutRevision: frame.payload.layoutRevision })).value?.peers[0]?.caret;
    };
    const before = await presence();
    const at = { story: 'body', paraId, offset: 0 };
    await a.session.submit('insertText', { text: 'prefix', selection: { anchor: at, focus: at } }).ack;
    const after = await presence();
    expect(before).not.toBeNull();
    expect(after!.x).toBeGreaterThan(before!.x);
  } finally { remote.destroy(); a.session.dispose(); }
}, TIMEOUT);

test('a read-only replica merges remote edits and still refuses local ones', async () => {
  const a = await open(9201);
  const remote = await createYrsSession({ clientId: 9203 });
  try {
    expect((await a.session.submit('setReadOnly', { readOnly: true }).ack).status).toBe('noop');
    expect(a.session.state.editState?.readOnly).toBe(true);
    const version = a.session.state.version;
    remote.loadState(a.engine.encodeState());
    remote.insertText({ story: 'body', paraId: a.engine.paragraphs('body')[0]!.paraId, offset: 4 }, ' remote');
    expect((await a.session.submit('applyRemoteUpdate', { update: remoteUpdate(a, remote) }, merge).ack).status).toBe('applied');
    expect(a.session.state.version).toBe(version + 1);
    expect(a.engine.paragraphs('body')[0]!.text).toBe('Seed remote');
    expect(await a.session.submit('insertText', { text: 'local' }).ack).toMatchObject({ status: 'refused', reason: 'read-only' });
    expect(a.engine.paragraphs('body')[0]!.text).toBe('Seed remote');
  } finally { remote.destroy(); a.session.dispose(); }
}, TIMEOUT);

test('a merge relayouts on the command path and its ack frame holds the merged text', async () => {
  const a = await openCommands(9201);
  const remote = await createYrsSession({ clientId: 9203 });
  try {
    remote.loadState(a.engine.encodeState());
    const paraId = a.engine.paragraphs('body')[0]!.paraId;
    remote.insertText({ story: 'body', paraId, offset: 4 }, ' merged');
    const ack = await a.client.edit({ session: a.initial.session, incarnation: 1, seq: 1,
      basis: { epoch: 1, version: 0 }, kind: 'applyRemoteUpdate', payload: { update: remoteUpdate(a, remote) } });
    expect(ack).toMatchObject({ version: 1, throughSeq: 1, outcomes: [{ seq: 1, status: 'applied' }] });
    const version = a.engine.proposalEngine.version();
    expect(ack.frame!.payload.documentVersion).toBe(version);
    const cursor = (offset: number) => {
      remote.setSelection({ story: 'body', paraId, offset });
      return remote.encodeSelection()!;
    };
    const read = await a.client.documentRead({ kind: 'collabPresence', pages: [0, 1], expectVersion: version,
      expectFrameEpoch: ack.frame!.revision, expectLayoutRevision: ack.frame!.payload.layoutRevision,
      peers: [{ clientId: 9203, clock: 1, cursor: cursor(4) }, { clientId: 9204, clock: 1, cursor: cursor(11) }] });
    const [before, after] = read.value!.peers;
    expect(before).toMatchObject({ status: 'ok', caret: { pageIndex: 0 } });
    expect(after).toMatchObject({ status: 'ok', caret: { pageIndex: 0 } });
    expect(after!.caret!.x).toBeGreaterThan(before!.caret!.x);
  } finally { remote.destroy(); a.client.destroy(); }
}, TIMEOUT);

test('host proposal mutations are refused in a collaborating command session and push nothing', async () => {
  const a = await open(9201);
  const pushed: Uint8Array[] = [];
  const off = a.client.onCollabUpdates(event => pushed.push(...event.updates));
  try {
    const before = a.engine.encodeStateVector();
    await expect(a.client.proposal({ kind: 'propose', request: { expectVersion: a.engine.proposalEngine.version(), proposals: [{
      id: 'proposal', paragraph: { kind: 'persisted', story: { kind: 'body', partUri: '/word/document.xml' }, paraId: a.engine.paragraphs('body')[0]!.paraId },
      suggest: { author: 'Host', date: '2026-10-13T00:00:00Z' }, op: 'insertText', at: 'end', text: ' proposed',
    }] } })).rejects.toThrow(/has not laid out its document|Legacy mutations are unavailable/);
    expect(pushed).toEqual([]);
    expect(a.engine.encodeStateVector()).toEqual(before);
    expect(a.engine.paragraphs('body')[0]!.text).toBe('Seed');
  } finally { off(); a.session.dispose(); }
}, TIMEOUT);

test('a collaborating session refuses the unordered remote update request', async () => {
  const a = await open(9201);
  const remote = await createYrsSession({ clientId: 9203 });
  try {
    remote.loadState(a.engine.encodeState());
    remote.insertText({ story: 'body', paraId: a.engine.paragraphs('body')[0]!.paraId, offset: 4 }, ' remote');
    await expect(a.client.applyRemoteUpdate(new Uint8Array(remoteUpdate(a, remote)))).rejects.toThrow('applyRemoteUpdate command');
    expect(a.client.hasFailed()).toBe(false);
    expect(a.engine.paragraphs('body')[0]!.text).toBe('Seed');
    expect((await a.session.submit('applyRemoteUpdate', { update: remoteUpdate(a, remote) }, merge).ack).status).toBe('applied');
    expect(a.engine.paragraphs('body')[0]!.text).toBe('Seed remote');
  } finally { remote.destroy(); a.session.dispose(); }
}, TIMEOUT);

test('a byte source saves the shared stories it joined with and leaves a plain open untouched', async () => {
  const bytes = documentBytes('HeaderSeed');
  const remote = await createYrsSession({ clientId: 9203 });
  const plain = await open(9201, undefined, undefined, bytes);
  const saveAfterTyping = async (opened: Awaited<ReturnType<typeof open>>) => {
    expect((await opened.session.submit('insertText', { text: 'B' }).ack).status).toBe('applied');
    const saved = new Uint8Array((await opened.client.save({ comments: [] })).bytes);
    const reopened = await createYrsSession({ clientId: 9298 });
    try {
      reopened.openDocx(saved.slice(), true);
      return { saved, body: reopened.paragraphs('body')[0]!.text, header: reopened.paragraphs('hf:rIdH1').map(paragraph => paragraph.text) };
    } finally { reopened.destroy(); }
  };
  try {
    const untouched = await saveAfterTyping(plain);
    expect(untouched.body).toBe('SeedB');
    expect(untouched.header).toEqual(['HeaderSeed']);
    expect(unzipContainer(untouched.saved)['word/header1.xml']).toEqual(unzipContainer(bytes)['word/header1.xml']);

    remote.openDocx(bytes.slice(), true);
    remote.insertText({ story: 'hf:rIdH1', paraId: remote.paragraphs('hf:rIdH1')[0]!.paraId, offset: 10 }, ' shared');
    const shared = await open(9202, remote.encodeState(), undefined, bytes);
    try {
      const joined = await saveAfterTyping(shared);
      expect(joined.body).toBe('SeedB');
      expect(joined.header).toEqual(['HeaderSeed shared']);
    } finally { shared.session.dispose(); }
  } finally { remote.destroy(); plain.session.dispose(); }
}, TIMEOUT);

test('worker replicas that number comments in different local orders save and reopen the same comments', async () => {
  const a = await open(9202);
  const b = await open(9201, a.engine.encodeState());
  const comment = (replica: Replica, index: number, body: string) => {
    const paraId = replica.engine.paragraphs('body')[index]!.paraId;
    return replica.session.submit('addComment', { ranges: [{ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 3 } }],
      author: 'Ada', date: '2026-01-01', body, expectVersion: replica.engine.proposalEngine.version() }).ack.then(ack => ack.status);
  };
  const exchange = (target: Replica, source: Replica) =>
    target.session.submit('applyRemoteUpdate', { update: remoteUpdate(target, source.engine) }, merge).ack.then(ack => ack.status);
  const saved = async (replica: Replica) => {
    const bytes = new Uint8Array((await replica.client.save({ comments: [] })).bytes);
    const parts = unzipContainer(bytes);
    const xml = new TextDecoder().decode(parts['word/comments.xml']!);
    const ids = Object.fromEntries([...xml.matchAll(/<w:comment w:id="(\d+)"[^>]*>([\s\S]*?)<\/w:comment>/gu)]
      .map(match => [[...match[2]!.matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/gu)].map(run => run[1]).join(''), match[1]]));
    const markers = new TextDecoder().decode(parts['word/document.xml']!).split('</w:p>').slice(0, 2)
      .map(paragraph => [...paragraph.matchAll(/<w:comment(?:RangeStart|RangeEnd|Reference) w:id="(\d+)"/gu)].map(match => match[1]));
    const reopened = await createYrsSession({ clientId: 9298 });
    try {
      reopened.openDocx(bytes.slice(), true);
      return { xml, ids, markers, reopened: reopened.listComments().map(listed => listed.id).sort() };
    } finally { reopened.destroy(); }
  };
  try {
    expect(await comment(a, 0, 'First')).toBe('applied');
    expect((await saved(a)).ids).toEqual({ First: '1' });
    expect(await comment(b, 1, 'Second')).toBe('applied');
    expect((await saved(b)).ids).toEqual({ Second: '1' });
    expect(await exchange(a, b)).toBe('applied');
    expect(await exchange(b, a)).toBe('applied');
    const left = await saved(a);
    expect(Object.values(left.ids).sort()).toEqual(['1', '2']);
    expect(left.markers).toEqual([Array(3).fill(left.ids.First), Array(3).fill(left.ids.Second)]);
    expect(left.reopened).toEqual(['1', '2']);
    expect(await saved(b)).toEqual(left);
  } finally { a.session.dispose(); b.session.dispose(); }
}, TIMEOUT);

function threadBytes(done: boolean) {
  const w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const override = (part: string, kind: string) =>
    `<Override PartName="/word/${part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  const parts: PartsMap = new Map();
  const set = (name: string, xml: string) => parts.set(name, toBytes(xml));
  set('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    override('document', 'document.main') + override('comments', 'comments') + override('commentsExtended', 'commentsExtended') + '</Types>');
  set('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`);
  set('word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdC" Type="${REL}/comments" Target="comments.xml"/>` +
    '<Relationship Id="rIdCx" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/></Relationships>');
  set('word/document.xml', `<w:document ${w}><w:body><w:p><w:commentRangeStart w:id="0"/><w:commentRangeStart w:id="1"/><w:r><w:t>Seed</w:t></w:r>` +
    '<w:commentRangeEnd w:id="0"/><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="0"/></w:r><w:r><w:commentReference w:id="1"/></w:r></w:p><w:sectPr/></w:body></w:document>');
  set('word/comments.xml', `<w:comments ${w} xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">` +
    '<w:comment w:id="0" w:author="A" w:date="2026-01-01T00:00:00Z"><w:p w14:paraId="0C000001"><w:r><w:t>Parent</w:t></w:r></w:p></w:comment>' +
    '<w:comment w:id="1" w:author="B" w:date="2026-01-02T00:00:00Z"><w:p w14:paraId="0C000002"><w:r><w:t>Reply</w:t></w:r></w:p></w:comment></w:comments>');
  set('word/commentsExtended.xml', `<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="0C000001" w15:done="${Number(done)}"/>` +
    `<w15:commentEx w15:paraId="0C000002" w15:paraIdParent="0C000001" w15:done="${Number(done)}"/></w15:commentsEx>`);
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

const threadMetadata = (replica: Replica) => replica.engine.listComments()
  .map(({ id, author, date, done, parentId }) => ({ id, author, date, done, parentId }));

test('a fresh open seeds comment metadata from the package', async () => {
  const fresh = await open(9204, undefined, undefined, threadBytes(true));
  try {
    expect(threadMetadata(fresh)).toEqual([
      { id: '0', author: 'A', date: '2026-01-01T00:00:00Z', done: true, parentId: null },
      { id: '1', author: 'B', date: '2026-01-02T00:00:00Z', done: true, parentId: '0' },
    ]);
  } finally { fresh.session.dispose(); }
}, TIMEOUT);

for (const input of ['bytes', 'document'] as const) {
  test(`a ${input} source that joins a room keeps the comment metadata a peer changed and writes none of its own`, async () => {
    const bytes = threadBytes(false);
    const a = await open(9201, undefined, undefined, bytes);
    expect((await a.session.submit('updateComment', { id: '0', patch: { done: true }, expectVersion: a.engine.proposalEngine.version() }).ack).status).toBe('applied');
    const b = await open(9202, a.engine.encodeState(), input === 'document' ? await parsedDocument(bytes) : undefined, bytes);
    try {
      expect(threadMetadata(a).map(({ done }) => done)).toEqual([true, false]);
      expect(threadMetadata(b)).toEqual(threadMetadata(a));
      expect(b.opened.clientClock).toBe(stateVectorClock(b.engine.encodeStateVector(), 9202));
      await a.session.submit('applyRemoteUpdate', { update: remoteUpdate(a, b.engine) }, merge).ack;
      expect(threadMetadata(a).map(({ done }) => done)).toEqual([true, false]);
      expect(threadMetadata(b)).toEqual(threadMetadata(a));
    } finally { a.session.dispose(); b.session.dispose(); }
  }, TIMEOUT);
}

test('a merge that deletes the story holding the local selection repairs the confirmed selection', async () => {
  const a = await open(9201);
  const remote = await createYrsSession({ clientId: 9203 });
  try {
    remote.loadState(a.engine.encodeState());
    const table = remote.insertTable({ story: 'body', paraId: a.engine.paragraphs('body')[0]!.paraId, offset: 0 }, 1, 1);
    const cell = table.createdStoryIds[0]!;
    expect((await a.session.submit('applyRemoteUpdate', { update: remoteUpdate(a, remote) }, merge).ack).status).toBe('applied');
    const inCell = { story: cell, paraId: a.engine.paragraphs(cell)[0]!.paraId, offset: 0 };
    await a.session.submit('select', { selection: { anchor: inCell, focus: inCell } }).ack;
    expect(a.session.state.selection?.focus.story).toBe(cell);
    remote.deleteTable(table.table);
    expect((await a.session.submit('applyRemoteUpdate', { update: remoteUpdate(a, remote) }, merge).ack).status).toBe('applied');
    const repaired = a.session.state.selection;
    expect(repaired?.focus.story).toBe('body');
    expect(a.engine.paragraphs('body').map(paragraph => paragraph.paraId)).toContain(repaired!.focus.paraId);
    expect((await a.session.submit('insertText', { text: 'Z' }).ack).status).toBe('applied');
    expect(a.engine.paragraphs('body').some(paragraph => paragraph.text.includes('Z'))).toBe(true);
  } finally { remote.destroy(); a.session.dispose(); }
}, TIMEOUT);

test('a merge that deletes header content repairs the local selection within the header story', async () => {
  const a = await open(9201, undefined, undefined, documentBytes('HeaderSeed'));
  const remote = await createYrsSession({ clientId: 9203 });
  try {
    remote.loadState(a.engine.encodeState());
    const story = 'hf:rIdH1';
    const paraId = a.engine.paragraphs(story)[0]!.paraId;
    const inHeader = { story, paraId, offset: 6 };
    expect((await a.session.submit('select', { selection: { anchor: inHeader, focus: inHeader } }).ack).status).toBe('noop');
    expect(a.session.state.selection?.focus).toMatchObject(inHeader);
    remote.deleteRange({ story, start: { paraId, offset: 0 }, end: { paraId, offset: 10 } });
    expect((await a.session.submit('applyRemoteUpdate', { update: remoteUpdate(a, remote) }, merge).ack).status).toBe('applied');
    expect(a.engine.paragraphs(story).map(paragraph => paragraph.text)).toEqual(['']);
    const repaired = { story, paraId, offset: 0 };
    expect(a.session.state.selection).toMatchObject({ anchor: repaired, focus: repaired });
    expect((await a.session.submit('insertText', { text: 'Z' }).ack).status).toBe('applied');
    expect(a.engine.paragraphs(story).map(paragraph => paragraph.text)).toEqual(['Z']);
    expect(a.engine.paragraphs('body').map(paragraph => paragraph.text)).toEqual(['Seed', 'Second']);
  } finally { remote.destroy(); a.session.dispose(); }
}, TIMEOUT);

test('ordinary typing behind an unacknowledged merge resolves through sticky positions', async () => {
  const a = await open(9201);
  const remote = await createYrsSession({ clientId: 9203 });
  try {
    remote.loadState(a.engine.encodeState());
    remote.insertText({ story: 'body', paraId: a.engine.paragraphs('body')[0]!.paraId, offset: 0 }, 'R');
    const merged = a.session.submit('applyRemoteUpdate', { update: remoteUpdate(a, remote) }, merge);
    const typing = a.session.submit('insertText', { text: '!' });
    expect((await merged.ack).status).toBe('applied');
    expect((await typing.ack).status).toBe('applied');
    expect(a.engine.paragraphs('body')[0]!.text).toBe('RSeed!');
  } finally { remote.destroy(); a.session.dispose(); }
}, TIMEOUT);

test('ordinary typing behind a merge that deletes its selection story is refused', async () => {
  const a = await open(9201);
  const remote = await createYrsSession({ clientId: 9203 });
  try {
    remote.loadState(a.engine.encodeState());
    const table = remote.insertTable({ story: 'body', paraId: a.engine.paragraphs('body')[0]!.paraId, offset: 0 }, 1, 1);
    await a.session.submit('applyRemoteUpdate', { update: remoteUpdate(a, remote) }, merge).ack;
    const story = table.createdStoryIds[0]!;
    const at = { story, paraId: a.engine.paragraphs(story)[0]!.paraId, offset: 0 };
    await a.session.submit('select', { selection: { anchor: at, focus: at } }).ack;
    remote.deleteTable(table.table);
    const merged = a.session.submit('applyRemoteUpdate', { update: remoteUpdate(a, remote) }, merge);
    const typing = a.session.submit('insertText', { text: 'misplaced' });
    expect((await merged.ack).status).toBe('applied');
    expect(await typing.ack).toMatchObject({ status: 'refused', reason: 'stale-anchor' });
    expect(a.engine.paragraphs('body').map(p => p.text)).toEqual(['Seed', 'Second']);
    expect((await a.session.submit('insertText', { text: 'fresh' }).ack).status).toBe('applied');
  } finally { remote.destroy(); a.session.dispose(); }
}, TIMEOUT);

test('input behind an unacknowledged local edit or expecting its version is still refused across a merge', async () => {
  const a = await open(9201);
  const remote = await createYrsSession({ clientId: 9203 });
  try {
    remote.loadState(a.engine.encodeState());
    const paraId = a.engine.paragraphs('body')[0]!.paraId;
    remote.insertText({ story: 'body', paraId, offset: 0 }, 'R');
    const local = a.session.submit('insertText', { text: 'a' });
    const merged = a.session.submit('applyRemoteUpdate', { update: remoteUpdate(a, remote) }, merge);
    const behindLocal = a.session.submit('insertText', { text: 'b' });
    expect((await local.ack).status).toBe('applied');
    expect((await merged.ack).status).toBe('applied');
    expect(await behindLocal.ack).toMatchObject({ status: 'refused', reason: 'stale-anchor' });
    remote.insertText({ story: 'body', paraId, offset: 0 }, 'Q');
    const again = a.session.submit('applyRemoteUpdate', { update: remoteUpdate(a, remote) }, merge);
    const expecting = a.session.submit('insertText', { text: 'c' }, { expectVersion: true });
    expect((await again.ack).status).toBe('applied');
    expect(await expecting.ack).toMatchObject({ status: 'refused', reason: 'stale-version' });
    expect(a.engine.paragraphs('body')[0]!.text).toBe('QRSeeda');
  } finally { remote.destroy(); a.session.dispose(); }
}, TIMEOUT);

test('a remote update past the relay frame cap applies and one past the engine cap is refused', async () => {
  const a = await open(9201);
  const remote = await createYrsSession({ clientId: 9203 });
  try {
    remote.loadState(a.engine.encodeState());
    remote.setParagraphAttr(a.engine.paragraphs('body')[0]!.paraId, 'bulk', 'x'.repeat(20 * 1024 * 1024));
    const update = remoteUpdate(a, remote);
    expect(update.byteLength).toBeGreaterThan(MAX_COLLABORATION_FRAME_BYTES);
    expect((await a.session.submit('applyRemoteUpdate', { update }, merge).ack).status).toBe('applied');
    expect(await a.session.submit('applyRemoteUpdate', { update: new ArrayBuffer(MAX_UPDATE_BYTES + 1) }, merge).ack)
      .toMatchObject({ status: 'refused', reason: 'invalid-payload' });
    expect((await a.session.submit('insertText', { text: '!' }).ack).status).toBe('applied');
    expect(a.engine.paragraphs('body')[0]!.text).toBe('Seed!');
  } finally { remote.destroy(); a.session.dispose(); }
}, TIMEOUT);

test('chunked remote updates merge as one change and malformed or oversized chunk sets are refused', async () => {
  const a = await open(9201);
  const remote = await createYrsSession({ clientId: 9203 });
  try {
    remote.loadState(a.engine.encodeState());
    const paraId = a.engine.paragraphs('body')[0]!.paraId;
    for (const word of ['one', 'two', 'three', 'four', 'five', 'six']) remote.insertText({ story: 'body', paraId, offset: 0 }, `${word} `);
    const chunks = remote.encodeStateAsUpdateChunks(a.engine.encodeStateVector(), 24).map(chunk => chunk.slice().buffer);
    expect(chunks.length).toBeGreaterThan(1);
    expect((await a.session.submit('applyRemoteUpdateChunks', { updates: chunks }, merge).ack).status).toBe('applied');
    expect(a.engine.paragraphs('body')[0]!.text).toBe('six five four three two one Seed');
    expect(a.engine.encodeStateVector()).toEqual(remote.encodeStateVector());
    const state = a.engine.encodeState();
    const large = new ArrayBuffer(MAX_UPDATE_BYTES);
    for (const updates of [[], [new ArrayBuffer(0)], [new ArrayBuffer(MAX_UPDATE_BYTES + 1)], [chunks[0]!, new ArrayBuffer(0)],
      [...Array.from({ length: MAX_SYNC_CHUNKS_BYTES / MAX_UPDATE_BYTES }, () => large), new ArrayBuffer(1)]]) {
      expect(await a.session.submit('applyRemoteUpdateChunks', { updates }, merge).ack).toMatchObject({ status: 'refused', reason: 'invalid-payload' });
    }
    expect(a.engine.encodeState()).toEqual(state);
    expect((await a.session.submit('insertText', { text: '!' }).ack).status).toBe('applied');
    expect(a.engine.paragraphs('body')[0]!.text).toBe('six five four three two one Seed!');
  } finally { remote.destroy(); a.session.dispose(); }
}, TIMEOUT);

test('provider decode rejects an oversized inbound frame and local editing still applies', async () => {
  const a = await open(9201);
  const errors: CollaborationError[] = [];
  let receive: ((event: CollaborationTransportEvent) => void) | undefined;
  const transport: CollaborationTransport = {
    connect() {}, disconnect() {}, send() { return true; },
    onEvent(listener) { receive = listener; return () => { receive = undefined; }; },
  };
  const provider = new CollaborationProvider(createAsyncCollaborationReplica({
    clientId: 9201,
    encodeStateVector: async () => a.engine.encodeStateVector(),
    encodeStateAsUpdate: async vector => a.engine.encodeStateAsUpdate(vector),
    applyUpdate: update => a.session.submit('applyRemoteUpdate', { update: update.slice().buffer }, merge).ack,
    onUpdate: listener => a.client.onCollabUpdates(event => event.updates.forEach(update => listener(update, 'local'))),
  }), transport);
  provider.onError(error => errors.push(error));
  try {
    provider.connect();
    receive!({ type: 'open' });
    const before = a.engine.encodeState();
    const edits = a.worker.requests.filter(kind => kind === 'edit').length;
    receive!({ type: 'message', data: new Uint8Array(MAX_COLLABORATION_FRAME_BYTES + 1) });
    expect(errors).toHaveLength(1);
    expect(errors[0]).toMatchObject({ code: 'protocol' });
    expect(errors[0]!.message).toContain('Frame exceeds');
    expect(a.worker.requests.filter(kind => kind === 'edit')).toHaveLength(edits);
    expect(a.engine.encodeState()).toEqual(before);
    expect((await a.session.submit('insertText', { text: '!' }).ack).status).toBe('applied');
    expect(a.engine.paragraphs('body')[0]!.text).toBe('Seed!');
  } finally { provider.destroy(); a.session.dispose(); }
}, TIMEOUT);

type Replica = Awaited<ReturnType<typeof open>>;

function relay(from: Replica, to: Replica) {
  const pending: ArrayBuffer[] = [];
  const off = from.client.onCollabUpdates(event => pending.push(...event.updates.map(update => update.slice().buffer)));
  return { off, async flush() { for (const update of pending.splice(0)) await to.session.submit('applyRemoteUpdate', { update }, merge).ack; } };
}

const pageTexts = (frame: RetainedFrame) => frame.displayList.pages.map(({ primitives }) => primitives
  .map(primitive => primitive.kind === 'glyphRun' || primitive.kind === 'text' ? primitive.text : '').join(''));

const commentedText = async (replica: Replica) => applyFrameDeltaOwned(null, decodeFrameDelta((await replica.client.requestFullFrame()).frame!.payload.frame))
  .displayList.pages.flatMap(({ primitives }) => primitives)
  .map(primitive => (primitive.kind === 'glyphRun' || primitive.kind === 'text') && primitive.commentIds?.length ? primitive.text : '').join('');

async function sectionView(replica: Replica) {
  const frame = applyFrameDeltaOwned(null, decodeFrameDelta((await replica.client.requestFullFrame()).frame!.payload.frame));
  const xml = new TextDecoder().decode(unzipContainer(new Uint8Array((await replica.client.save({ comments: [] })).bytes))['word/document.xml']!);
  return { pages: pageTexts(frame), sections: replica.engine.sectionProperties().sections.map(({ properties }) => properties.sectionStart ?? null),
    body: xml.slice(xml.indexOf('<w:body>'), xml.indexOf('</w:body>')) };
}

const projectedSections = (replica: Replica) => replica.engine.partDocument().package.document.sections?.map(section => section.properties);

const SMALL_PAGE = '<w:pgSz w:w="6000" w:h="4000"/><w:pgMar w:top="500" w:right="500" w:bottom="500" w:left="500" w:header="200" w:footer="200" w:gutter="0"/>';

test('a merged section insert lays out and saves like the local edit with a header', async () => {
  const bytes = documentBytes('HeaderSeed');
  const a = await open(9201, undefined, undefined, bytes);
  const b = await open(9202, a.engine.encodeState(), undefined, bytes);
  const toA = relay(b, a);
  try {
    const before = await sectionView(b);
    const at = { story: 'body', paraId: b.engine.paragraphs('body')[1]!.paraId, offset: 3 };
    expect((await b.session.submit('insertSectionBreak', { type: 'nextPage', selection: { anchor: at, focus: at } }).ack).status).toBe('applied');
    await toA.flush();
    const inserted = await sectionView(b);
    expect(inserted.sections).toHaveLength(before.sections.length + 1);
    expect(inserted.pages.length).toBeGreaterThan(before.pages.length);
    expect(await sectionView(a)).toEqual(inserted);
    expect(projectedSections(a)).toEqual(projectedSections(b));
  } finally { toA.off(); a.session.dispose(); b.session.dispose(); }
}, TIMEOUT);

for (const [name, upTo, kept] of [['a merged section delete', 2, false], ["a merged delete into a section's last line", 1, true]] as const) {
  test(`${name} lays out and saves like the local edit after joining`, async () => {
    const bytes = documentBytes('HeaderSeed');
    const a = await open(9201, undefined, undefined, bytes);
    let b: Replica | undefined;
    try {
      const at = { story: 'body', paraId: a.engine.paragraphs('body')[1]!.paraId, offset: 3 };
      expect((await a.session.submit('insertSectionBreak', { type: 'nextPage', selection: { anchor: at, focus: at } }).ack).status).toBe('applied');
      b = await open(9202, a.engine.encodeState(), undefined, bytes);
      const before = await sectionView(a);
      const lines = a.engine.paragraphs('body');
      const selection = { anchor: { story: 'body', paraId: lines[0]!.paraId, offset: 2 }, focus: { story: 'body', paraId: lines[upTo]!.paraId, offset: 1 } };
      expect((await a.session.submit('deleteBackward', { selection }).ack).status).toBe('applied');
      expect((await b.session.submit('applyRemoteUpdate', { update: remoteUpdate(b, a.engine) }, merge).ack).status).toBe('applied');
      const deleted = await sectionView(a);
      expect(deleted.sections).toHaveLength(before.sections.length - (kept ? 0 : 1));
      expect(deleted.body).not.toBe(before.body);
      expect(await sectionView(b)).toEqual(deleted);
      // A section that goes with its last line leaves the list of the one who deletes it alone.
      expect(Bun.deepEquals(projectedSections(b), projectedSections(a))).toBe(kept);
    } finally { a.session.dispose(); b?.session.dispose(); }
  }, TIMEOUT);
}

test("a delete into the last line of an opened document's section keeps the section for everybody", async () => {
  const bytes = documentBytes(undefined, `<w:p><w:r><w:t>Seed</w:t></w:r></w:p><w:p><w:pPr><w:sectPr><w:type w:val="nextPage"/>${SMALL_PAGE}</w:sectPr></w:pPr>` +
    '<w:r><w:t>Closing</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>');
  const a = await open(9201, undefined, undefined, bytes);
  const b = await open(9202, a.engine.encodeState(), undefined, bytes);
  const toA = relay(b, a);
  try {
    const before = await sectionView(b);
    expect(await sectionView(a)).toEqual(before);
    const [seed, closing] = b.engine.paragraphs('body');
    const selection = { anchor: { story: 'body', paraId: seed!.paraId, offset: 2 }, focus: { story: 'body', paraId: closing!.paraId, offset: 2 } };
    expect((await b.session.submit('deleteBackward', { selection }).ack).status).toBe('applied');
    await toA.flush();
    const deleted = await sectionView(b);
    expect(deleted.sections).toHaveLength(before.sections.length);
    expect(await sectionView(a)).toEqual(deleted);
  } finally { toA.off(); a.session.dispose(); b.session.dispose(); }
}, TIMEOUT);

const proposalIn = (replica: Replica): DocxProposalInput => ({ id: 'proposal', paragraph: replica.engine.paragraphIdentities().paragraphs[0]!.session!,
  suggest: { author: 'Host', date: '2026-10-13T00:00:00Z' }, op: 'replaceText', search: 'e', replaceWith: 'E', occurrence: 'all' });
const pendingRevisions = (replica: Replica) => replica.engine.proposalEngine.listRevisions().map(({ revisionId }) => revisionId);

async function proposalsOf(replica: Replica) {
  await replica.client.requestFullFrame();
  return (await replica.client.documentRead({ kind: 'reviewSnapshot' })).value!.proposals.proposals
    .map(({ id, revisionIds }) => ({ id, revisionIds: [...revisionIds] }));
}

for (const settle of ['all', 'some', 'withdraw'] as const) {
  test(`a proposal made in a room reaches the peer and ${settle === 'withdraw' ? 'its withdrawal clears both replicas' : `the peer accepting ${settle} of it narrows the card`}`, async () => {
    const bytes = documentBytes(undefined, '<w:p><w:r><w:t>Seed and seed</w:t></w:r></w:p>');
    const a = await open(9201, undefined, undefined, bytes);
    const b = await open(9202, a.engine.encodeState(), undefined, bytes);
    const toA = relay(b, a), toB = relay(a, b);
    try {
      const proposed = await a.session.submit('propose', { expectVersion: a.engine.proposalEngine.version(), proposals: [proposalIn(a)] }).ack;
      expect(proposed).toMatchObject({ status: 'applied' });
      const [card] = await proposalsOf(a);
      expect(card!.revisionIds.length).toBeGreaterThan(1);
      await toB.flush();
      expect(pendingRevisions(b)).toEqual(expect.arrayContaining(card!.revisionIds));
      if (settle === 'withdraw') {
        expect((await a.session.submit('withdrawProposals', { ids: ['proposal'], expectVersion: a.engine.proposalEngine.version() }).ack).status).toBe('applied');
        await toB.flush();
        expect(pendingRevisions(b).filter(id => card!.revisionIds.includes(id))).toEqual([]);
        expect(await proposalsOf(a)).toEqual([]);
        expect(await proposalsOf(b)).toEqual([]);
        expect(b.engine.paragraphs('body')).toEqual(a.engine.paragraphs('body'));
        return;
      }
      for (const revisionId of settle === 'all' ? card!.revisionIds : card!.revisionIds.slice(0, 1)) {
        if (!pendingRevisions(b).includes(revisionId)) continue;
        expect((await b.session.submit('acceptRevision', { revisionId, expectVersion: b.engine.proposalEngine.version() }).ack).status).toBe('applied');
      }
      await toA.flush();
      const remaining = card!.revisionIds.filter(id => pendingRevisions(a).includes(id));
      if (settle === 'all') expect(remaining).toEqual([]);
      else expect(remaining.length).toBeGreaterThan(0);
      expect(remaining.length).toBeLessThan(card!.revisionIds.length);
      expect(await proposalsOf(a)).toEqual(remaining.length ? [{ id: 'proposal', revisionIds: remaining }] : []);
      expect(await proposalsOf(b)).toEqual([]);
      if (settle === 'all') {
        const accepted = a.engine.paragraphs('body');
        expect((await a.session.submit('withdrawProposals', { ids: ['proposal'], expectVersion: a.engine.proposalEngine.version() }).ack).status).toBe('noop');
        await toB.flush();
        expect(a.engine.paragraphs('body')).toEqual(accepted);
        expect(b.engine.paragraphs('body')).toEqual(accepted);
        expect(await proposalsOf(a)).toEqual([]);
        expect(await proposalsOf(b)).toEqual([]);
      }
    } finally { toA.off(); toB.off(); a.session.dispose(); b.session.dispose(); }
  }, TIMEOUT);
}

test('a merge deleting proposed text removes the proposal card on both replicas', async () => {
  const a = await open(9201);
  const b = await open(9202, a.engine.encodeState());
  const remote = await createYrsSession({ clientId: 9203 });
  const toA = relay(b, a), toB = relay(a, b);
  try {
    const second = b.engine.paragraphIdentities().paragraphs[1]!.session!;
    for (const [replica, paragraph] of [[a, proposalIn(a).paragraph], [b, second]] as const) {
      expect((await replica.session.submit('propose', { expectVersion: replica.engine.proposalEngine.version(),
        proposals: [{ ...proposalIn(replica), paragraph }] }).ack).status).toBe('applied');
    }
    await toB.flush();
    await toA.flush();
    for (const replica of [a, b]) {
      const [card] = await proposalsOf(replica);
      expect(card!.revisionIds.length).toBeGreaterThan(0);
    }
    remote.loadState(a.engine.encodeState());
    const first = remote.paragraphs('body')[0]!;
    const last = remote.paragraphs('body').at(-1)!;
    remote.deleteRange({ story: 'body', start: { paraId: first.paraId, offset: 0 }, end: { paraId: last.paraId, offset: last.text.length } });
    for (const replica of [a, b]) {
      expect((await replica.session.submit('applyRemoteUpdate', { update: remoteUpdate(replica, remote) }, merge).ack).status).toBe('applied');
      expect(await proposalsOf(replica)).toEqual([]);
      expect(pendingRevisions(replica)).toEqual([]);
    }
    expect(a.engine.paragraphs('body')).toEqual(b.engine.paragraphs('body'));
  } finally { toA.off(); toB.off(); remote.destroy(); a.session.dispose(); b.session.dispose(); }
}, TIMEOUT);

test('two opens that both seed from one source merge by story last-writer-wins like the in-thread route', async () => {
  const a = await open(9201);
  const b = await open(9202);
  const left = await createYrsSession({ clientId: 9201 });
  const right = await createYrsSession({ clientId: 9202 });
  const texts = (session: { paragraphs(story: string): readonly { text: string }[] }) => session.paragraphs('body').map(paragraph => paragraph.text);
  try {
    left.openDocx(documentBytes(), true);
    right.openDocx(documentBytes(), true);
    left.insertText({ story: 'body', paraId: left.paragraphs('body')[0]!.paraId, offset: 4 }, 'A');
    right.insertText({ story: 'body', paraId: right.paragraphs('body')[0]!.paraId, offset: 4 }, 'B');
    const [toLeft, toRight] = [right.encodeStateAsUpdate(left.encodeStateVector()), left.encodeStateAsUpdate(right.encodeStateVector())];
    left.applyUpdate(toLeft);
    right.applyUpdate(toRight);
    expect(texts(left)).toEqual(texts(right));
    expect([['SeedA', 'Second'], ['SeedB', 'Second']]).toContainEqual(texts(left));

    expect((await a.session.submit('insertText', { text: 'A' }).ack).status).toBe('applied');
    expect((await b.session.submit('insertText', { text: 'B' }).ack).status).toBe('applied');
    const [toA, toB] = [remoteUpdate(a, b.engine), remoteUpdate(b, a.engine)];
    await a.session.submit('applyRemoteUpdate', { update: toA }, merge).ack;
    await b.session.submit('applyRemoteUpdate', { update: toB }, merge).ack;
    expect(texts(a.engine)).toEqual(texts(b.engine));
    expect(texts(a.engine)).toEqual(texts(left));
  } finally { left.destroy(); right.destroy(); a.session.dispose(); b.session.dispose(); }
}, TIMEOUT);

const presenceRead = (replica: Replica, expectVersion = replica.engine.proposalEngine.version()) => replica.client.documentRead({ kind: 'collabPresence', pages: [0, 1], expectVersion,
  expectFrameEpoch: replica.initial.frame!.revision, expectLayoutRevision: replica.initial.frame!.payload.layoutRevision, peers: [] });
const die = (replica: Replica) => replica.worker.onerror?.({ message: 'injected worker death' } as ErrorEvent);
const outcomes = async (pending: Promise<unknown>[]) => (await Promise.allSettled(pending))
  .map(result => result.status === 'rejected' ? 'rejected' : [(result.value as { status?: string }).status ?? 'fulfilled', (result.value as { reason?: string }).reason].filter(Boolean).join(':'));

test('worker death during a collaboration read settles the read and every pending ticket with a failure', async () => {
  const a = await open(9201);
  try {
    const before = a.engine.encodeState();
    const version = a.engine.proposalEngine.version();
    let atDeath: Uint8Array | undefined;
    const destroy = a.engine.destroy;
    a.engine.destroy = () => { atDeath ??= a.engine.encodeState(); destroy(); };
    const pending = [presenceRead(a), a.session.submit('insertText', { text: '!' }).ack];
    die(a);
    expect(await outcomes(pending)).toEqual(['rejected', 'rejected']);
    expect(atDeath).toEqual(before);
    expect(await outcomes([presenceRead(a, version), a.client.documentRead({ kind: 'collabStateVector' })])).toEqual(['rejected', 'rejected']);
  } finally { a.session.dispose(); }
}, TIMEOUT);

for (const failure of ['a thrown merge', 'worker death in a merge'] as const) {
  test(`${failure} settles every pending ticket and later collaboration read with a failure`, async () => {
    const create = wasm.createEditSession;
    let raw: ReturnType<typeof create> | undefined;
    const capture = spyOn(wasm, 'createEditSession').mockImplementation(clientId => {
      const session = create(clientId);
      if (clientId === 9201) raw = session;
      return session;
    });
    let a: Replica;
    try { a = await open(9201); } finally { capture.mockRestore(); }
    try {
      const version = a.engine.proposalEngine.version();
      const before = a.engine.encodeState();
      let stateAtFailure: Uint8Array | undefined;
      const destroy = a.engine.destroy;
      a.engine.destroy = () => {
        stateAtFailure ??= a.engine.encodeState();
        destroy();
      };
      const payloadText = 'PRIVATE-UPDATE-CONTENT';
      const payload = new TextEncoder().encode(payloadText);
      const apply = raw!.apply_update_with_inference.bind(raw!);
      let entered = false;
      raw!.apply_update_with_inference = update => {
        entered = true;
        try { return apply(update); }
        catch {
          if (failure === 'worker death in a merge') die(a);
          throw new WebAssembly.RuntimeError(payloadText);
        }
      };
      const pending = [a.session.submit('applyRemoteUpdate', { update: payload.buffer }, merge).ack,
        a.session.submit('insertText', { text: '!' }).ack];
      const settled = await Promise.allSettled(pending);
      expect(await outcomes(pending)).toEqual([
          failure === 'a thrown merge' ? 'refused:unknown-outcome' : 'rejected', 'rejected',
        ]);
      expect(entered).toBe(true);
      const messages = settled.map(result => result.status === 'rejected' ? String(result.reason) : JSON.stringify(result.value)).join('\n');
      expect(messages).not.toContain(payloadText);
      expect(messages).not.toContain([...payload].join(','));
      expect(stateAtFailure ?? a.engine.encodeState()).toEqual(before);
      expect(await outcomes([presenceRead(a, version)])).toEqual(['rejected']);
      expect(await outcomes([a.session.submit('insertText', { text: 'later' }).ack])).toEqual(['rejected']);
      expect(await outcomes([a.session.submit('insertText', { text: 'again' }).ack])).toEqual(['rejected']);
    } finally { a.session.dispose(); }
  }, TIMEOUT);
}

async function openServer(bytes: Uint8Array): Promise<YrsSession> {
  const server = await createYrsSession({ clientId: 9290 });
  server.openDocx(bytes.slice(), true);
  return server;
}

const savedParts = async (server: YrsSession) => {
  const files = unzipContainer((await saveYrsDocx(server)).bytes);
  return (path: string) => files[path] ? new TextDecoder().decode(files[path]) : '';
};

test('page_setup_leaves_what_was_typed_into_an_existing_header_in_the_server_file', async () => {
  const bytes = documentBytes('Header');
  const server = await openServer(bytes), program = await createYrsSession({ clientId: 9291 });
  try {
    program.openDocx(bytes.slice(), false);
    program.loadState(server.encodeState().slice());
    program.insertText({ story: 'hf:rIdH1', paraId: program.paragraphs('hf:rIdH1')[0]!.paraId, offset: 0 }, 'Typed ');
    expect(program.applyEdits({ expectVersion: program.version(),
      steps: [{ op: 'setSectionProperties', section: 'final', properties: { pageWidth: 15000 } }] }).ok).toBe(true);
    server.applyUpdate(program.encodeStateAsUpdate(server.encodeStateVector()).slice());
    const read = await savedParts(server);
    expect(read('word/header1.xml').replace(/<[^>]*>/g, '')).toBe('Typed Header');
    expect(read('word/document.xml')).toContain('r:id="rIdH1"');
    expect(read('word/document.xml')).toContain('w:w="15000"');
  } finally { program.destroy(); server.destroy(); }
}, TIMEOUT);

for (const kind of ['header', 'footer'] as const) test(`a_${kind}_added_in_the_page_is_in_the_server_file`, async () => {
  const bytes = documentBytes();
  const server = await openServer(bytes);
  const page = await open(9292, server.encodeState().slice(), undefined, bytes);
  try {
    const added = await page.session.submit('ensurePart' as 'insertText',
      { kind, section: 'final', page: 0, expectVersion: page.engine.proposalEngine.version() } as never).ack;
    expect(added.status).toBe('applied');
    expect((await page.session.submit('insertText', { text: 'Written here' }).ack).status).toBe('applied');
    server.applyUpdate(page.engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
    const read = await savedParts(server);
    const id = new RegExp(`<w:${kind}Reference[^>]*r:id="([^"]*)"`).exec(read('word/document.xml'))?.[1];
    expect(id).toBeString();
    const target = new RegExp(`<Relationship[^>]*Id="${id}"[^>]*Target="([^"]*)"|<Relationship[^>]*Target="([^"]*)"[^>]*Id="${id}"`).exec(read('word/_rels/document.xml.rels'));
    const path = `word/${target?.[1] ?? target?.[2]}`;
    expect(read(path)).toContain('Written here');
    expect(read('[Content_Types].xml')).toContain(`PartName="/${path}"`);
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

for (const kind of ['header', 'footer'] as const) test(`a_${kind}_added_to_an_earlier_section_in_the_page_is_in_that_section_of_the_server_file`, async () => {
  const bytes = documentBytes(undefined, `${['Section one', 'Section two'].map(text => `<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`).join('')}<w:p><w:r><w:t>Tail</w:t></w:r></w:p>`);
  const server = await openServer(bytes);
  const page = await open(9292, server.encodeState().slice(), undefined, bytes);
  try {
    const section = page.engine.paragraphs('body')[1]!.paraId;
    expect((await page.session.submit('ensurePart' as 'insertText',
      { kind, section, page: 0, expectVersion: page.engine.proposalEngine.version() } as never).ack).status).toBe('applied');
    expect((await page.session.submit('insertText', { text: 'Written here' }).ack).status).toBe('applied');
    server.applyUpdate(page.engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
    const read = await savedParts(server);
    const marks = read('word/document.xml').match(/<w:sectPr\b(?:[^>]*\/>|[\s\S]*?<\/w:sectPr>)/g)!;
    expect(marks.map(mark => mark.split(`<w:${kind}Reference`).length - 1)).toEqual([0, 1, 0]);
    const id = /r:id="([^"]*)"/.exec(marks[1]!)![1];
    const target = new RegExp(`<Relationship[^>]*Id="${id}"[^>]*>`).exec(read('word/_rels/document.xml.rels'))?.[0].match(/Target="([^"]*)"/)?.[1];
    expect(read(`word/${target}`)).toContain('Written here');
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

for (const twice of [false, true]) test(`a_header_removed_in_the_page_is_gone_from_the_server_file${twice ? '_when_two_sections_name_it' : ''}`, async () => {
  const reference = '<w:headerReference w:type="default" r:id="rIdH1"/>';
  const files = unzipContainer(documentBytes('Header', `<w:p><w:pPr><w:sectPr>${reference}</w:sectPr></w:pPr><w:r><w:t>Section one</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>`));
  const xml = new TextDecoder().decode(files['word/document.xml']);
  const bytes = new Uint8Array(rezipPartsToArrayBuffer(new Map([...Object.entries(files),
    ['word/document.xml', toBytes(twice ? xml : xml.replace(`<w:sectPr>${reference}</w:sectPr></w:body>`, '<w:sectPr/></w:body>'))]])));
  const server = await openServer(bytes);
  const page = await open(9292, server.encodeState().slice(), undefined, bytes);
  try {
    const named = (await savedParts(server))('word/document.xml').split('w:headerReference').length - 1;
    expect(named).toBe(twice ? 2 : 1);
    expect((await page.session.submit('removePart' as 'insertText',
      { kind: 'header', section: page.engine.paragraphs('body')[0]!.paraId, page: 0, expectVersion: page.engine.proposalEngine.version() } as never).ack).status).toBe('applied');
    server.applyUpdate(page.engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
    const read = await savedParts(server);
    expect(read('word/document.xml').match(/<w:sectPr\b(?:[^>]*\/>|[\s\S]*?<\/w:sectPr>)/g)!.map(mark => mark.includes('rIdH1'))).toEqual([false, false]);
    expect(read('word/header1.xml')).toBe('');
    expect(read('word/_rels/document.xml.rels')).not.toContain('rIdH1');
    expect(read('[Content_Types].xml')).not.toContain('header1.xml');
    expect(read('word/document.xml')).toContain('Section one');
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

const closingParagraphs = (xml: string) => Array.from(xml.matchAll(/<w:p\b(?:(?!<\/w:p>)[\s\S])*?<w:sectPr\b(?:(?!<\/w:p>)[\s\S])*<\/w:p>/g), ([paragraph]) => ({
  text: Array.from(paragraph.matchAll(/<w:t\b[^>]*>([^<]*)/g), match => match[1]).join(''), ids: Array.from(paragraph.matchAll(/<w:headerReference\b[^>]*r:id="([^"]*)"/g), match => match[1]!) }));

for (const saver of ['server', 'page'] as const) for (const act of ['removed', 'added'] as const) test(`a_header_${act}_before_a_section_in_a_content_control_leaves_that_section_its_own_in_the_${saver}_file`, async () => {
  const reference = '<w:headerReference w:type="default" r:id="rIdH1"/>';
  const closing = (text: string, inner = reference) => `<w:p><w:pPr><w:sectPr>${inner}</w:sectPr></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const files = unzipContainer(documentBytes('Header', `${closing('Section one', act === 'removed' ? reference : '')}<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>${closing('Section two')}</w:sdtContent></w:sdt><w:p><w:r><w:t>Tail</w:t></w:r></w:p>`));
  const xml = new TextDecoder().decode(files['word/document.xml']);
  const bytes = new Uint8Array(rezipPartsToArrayBuffer(new Map([...Object.entries(files), ['word/document.xml', toBytes(xml.replace(`<w:sectPr>${reference}</w:sectPr></w:body>`, '<w:sectPr/></w:body>'))]])));
  const server = await openServer(bytes);
  const page = await open(9292, server.encodeState().slice(), undefined, bytes);
  try {
    expect((await page.session.submit((act === 'removed' ? 'removePart' : 'ensurePart') as 'insertText',
      { kind: 'header', section: page.engine.paragraphs('body')[0]!.paraId, page: 0, expectVersion: page.engine.proposalEngine.version() } as never).ack).status).toBe('applied');
    server.applyUpdate(page.engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
    const saved = unzipContainer(saver === 'server' ? (await saveYrsDocx(server)).bytes : new Uint8Array((await page.client.save({ comments: [] })).bytes));
    const read = (name: string) => new TextDecoder().decode(saved[name]);
    const [one, two, ...rest] = closingParagraphs(read('word/document.xml'));
    expect([one!.text, one!.ids.length, one!.ids.includes('rIdH1')]).toEqual(['Section one', act === 'removed' ? 0 : 1, false]);
    expect([two, rest]).toEqual([{ text: 'Section two', ids: ['rIdH1'] }, []]);
    expect(read('word/header1.xml')).toContain('Header');
    for (const id of [...one!.ids, 'rIdH1']) expect(read('word/_rels/document.xml.rels')).toContain(`"${id}"`);
    expect(read('[Content_Types].xml')).toContain('/word/header1.xml');
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

test('a_section_with_a_new_header_that_comes_while_the_server_saves_names_no_header_without_a_part', async () => {
  const bytes = documentBytes('Header', '<w:p><w:r><w:t>Intro text</w:t></w:r></w:p><w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>Section one</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>');
  const server = await openServer(bytes);
  const page = await open(9292, server.encodeState().slice(), undefined, bytes);
  try {
    const engine = page.engine, [intro, one] = engine.paragraphs('body').map(({ paraId }) => paraId);
    const baseline = { bytes: (await saveYrsDocx(server)).bytes, comments: [] };
    expect((await page.session.submit('ensurePart' as 'insertText',
      { kind: 'header', section: one, page: 0, expectVersion: engine.proposalEngine.version() } as never).ack).status).toBe('applied');
    engine.insertSectionBreak({ story: 'body', paraId: intro!, offset: 5 }, 'nextPage');
    const update = engine.encodeStateAsUpdate(server.encodeStateVector()).slice();
    const pending = saveYrsDocx(server, { commentBaseline: baseline });
    server.applyUpdate(update);
    for (const [turn, saved] of [(await pending).bytes, (await saveYrsDocx(server)).bytes].entries()) {
      const files = unzipContainer(saved), read = (name: string) => new TextDecoder().decode(files[name]);
      const ids = closingParagraphs(read('word/document.xml')).flatMap(section => section.ids);
      expect([turn, ids.filter(id => !read('word/_rels/document.xml.rels').includes(`"${id}"`))]).toEqual([turn, []]);
      if (turn) expect(ids).toHaveLength(1);
    }
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

for (const change of ['a_section_changes_place', 'a_footnote_is_added'] as const) test(`${change}_while_the_server_saves_and_every_section_keeps_its_header`, async () => {
  const bytes = documentBytes('Header', '<w:p><w:r><w:t>Intro text</w:t></w:r></w:p><w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>Section one</w:t></w:r></w:p><w:p><w:r><w:t>Middle</w:t></w:r></w:p>' +
    '<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/></w:sectPr></w:pPr><w:r><w:t>Section two</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>');
  const server = await openServer(bytes);
  const page = await open(9292, server.encodeState().slice(), undefined, bytes);
  try {
    const engine = page.engine, [intro, one, middle, , tail] = engine.paragraphs('body').map(({ paraId }) => paraId);
    expect((await page.session.submit('ensurePart' as 'insertText',
      { kind: 'header', section: one, page: 0, expectVersion: engine.proposalEngine.version() } as never).ack).status).toBe('applied');
    server.applyUpdate(engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
    const baseline = change === 'a_footnote_is_added' ? { commentBaseline: { bytes: (await saveYrsDocx(server)).bytes, comments: [] } } : {};
    const document = engine.partDocument();
    if (change === 'a_footnote_is_added') engine.setPartDocument({ ...document, package: { ...document.package, footnotes: [{ type: 'footnote', id: 1, noteType: 'normal', content: [] }] } });
    const update = engine.encodeStateAsUpdate(server.encodeStateVector()).slice();
    const pending = saveYrsDocx(server, baseline);
    if (change === 'a_footnote_is_added') server.applyUpdate(update);
    else {
      // As many sections as before: a new one in front, and the second gone.
      server.insertSectionBreak({ story: 'body', paraId: intro!, offset: 5 }, 'nextPage');
      server.deleteRange({ story: 'body', start: { paraId: middle!, offset: 6 }, end: { paraId: tail!, offset: 0 } });
      expect(server.listSections()).toHaveLength(3);
    }
    const closing = closingParagraphs(new TextDecoder().decode(unzipContainer((await pending).bytes)['word/document.xml']));
    expect(closing.map(({ text, ids }) => [text, ids.map(id => id === 'rIdH1' ? 'its own' : 'new')])).toEqual([['Section one', ['new']], ['Section two', ['its own']]]);
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

test('the field data of a citation stays in every save after an earlier section got a header', async () => {
  const run = (xml: string) => `<w:r>${xml}</w:r>`, mark = (kind: string, data = '') => run(`<w:fldChar w:fldCharType="${kind}">${data}</w:fldChar>`), text = (value: string) => run(`<w:t xml:space="preserve">${value}</w:t>`);
  const cited = mark('begin', '<w:fldData xml:space="preserve">QUFB</w:fldData>') + run('<w:instrText xml:space="preserve"> ADDIN EN.CITE </w:instrText>') + mark('separate') + text('(Doe, 2020)') + mark('end');
  const files = unzipContainer(documentBytes(undefined, ['<w:pPr><w:sectPr/></w:pPr>' + text('Section one'), text('Cited ') + cited, text('Tail')].map((content, index) => `<w:p w14:paraId="0000000${index + 1}">${content}</w:p>`).join('')));
  const xml = new TextDecoder().decode(files['word/document.xml']).replace('<w:document ', '<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ');
  const bytes = new Uint8Array(rezipPartsToArrayBuffer(new Map([...Object.entries(files), ['word/document.xml', toBytes(xml)]])));
  const read = (file: Uint8Array) => { const saved = new TextDecoder().decode(unzipContainer(file)['word/document.xml']); return [saved.match(/<w:headerReference /g)?.length, ...[...saved.matchAll(/<w:fldData[^>]*>([^<]*)</g)].map(match => match[1]!.trim())]; };
  const page = await open(9292, undefined, undefined, bytes), server = await createYrsSession({ clientId: 9293 });
  try {
    const [one, , tail] = page.engine.paragraphs('body').map(({ paraId }) => paraId);
    expect((await page.session.submit('ensurePart' as 'insertText', { kind: 'header', section: one, page: 0, expectVersion: page.engine.proposalEngine.version() } as never).ack).status).toBe('applied');
    const save = async () => read(new Uint8Array((await page.client.save({ comments: [] })).bytes));
    expect(await save()).toEqual([1, 'QUFB']);
    page.engine.insertText({ story: 'body', paraId: tail!, offset: 1 }, 'x');
    expect(await save()).toEqual([1, 'QUFB']);
    server.openDocx(bytes.slice(), false); server.loadState(page.engine.encodeState().slice());
    const saved = (await saveYrsDocx(server)).bytes;
    expect(read(saved)).toEqual([1, 'QUFB']);
    const base = server.materializeDocx()!;
    const over = await saveEditorDocument(server, { ...yrsToDocument(server, mergeDocxHostMetadata(base, base)), originalBuffer: Uint8Array.from(saved).buffer }, []);
    expect(read(new Uint8Array(over)).slice(1)).toEqual(['QUFB']);
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

test('a first page header that is there already and a page width a colleague sets at the same time both stay', async () => {
  const files = unzipContainer(documentBytes('Header')), xml = new TextDecoder().decode(files['word/document.xml']).replace(/<w:sectPr>(?:(?!<\/w:sectPr>).)*<\/w:sectPr><\/w:body>/, '<w:sectPr><w:headerReference w:type="first" r:id="rIdH1"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body>');
  const bytes = new Uint8Array(rezipPartsToArrayBuffer(new Map([...Object.entries(files), ['word/document.xml', toBytes(xml)]])));
  for (const wins of ['header', 'width'] as const) {
    const [low, high] = [9292, 9293], a = await open(wins === 'header' ? high : low, undefined, undefined, bytes), b = await open(wins === 'header' ? low : high, a.engine.encodeState().slice(), undefined, bytes);
    try {
      const submit = (page: typeof a, command: string, payload: object) => page.session.submit(command as 'insertText', { ...payload, section: 'final', expectVersion: page.engine.proposalEngine.version() } as never).ack;
      const [width] = await Promise.all([submit(b, 'setSectionProperties', { patch: { pageWidth: 10000 } }), submit(a, 'ensurePart', { kind: 'header', variant: 'first' })]);
      expect(width.status).toBe('applied');
      b.engine.applyUpdate(a.engine.encodeStateAsUpdate(b.engine.encodeStateVector()).slice()); a.engine.applyUpdate(b.engine.encodeStateAsUpdate(a.engine.encodeStateVector()).slice());
      for (const { engine } of [a, b]) expect([wins, engine.sectionProperties().sections.at(-1)!.properties.pageWidth]).toEqual([wins, 10000]);
    } finally { a.session.dispose(); b.session.dispose(); }
  }
}, TIMEOUT);

test('in a shared document that ends in a section break the last marked section takes no first header once its margins changed', async () => {
  const bytes = documentBytes(undefined, ['Section one', 'Section two'].map(text => `<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`).join(''));
  const page = await open(9292, undefined, undefined, bytes);
  try {
    const second = page.engine.paragraphs('body')[1]!.paraId;
    const submit = (command: string, payload: object) => page.session.submit(command as 'insertText', { ...payload, section: second, expectVersion: page.engine.proposalEngine.version() } as never).ack;
    expect((await submit('setSectionProperties', { patch: { pageWidth: 10000 } })).status).toBe('applied');
    expect((await submit('setSectionMargins', { margins: { marginLeft: 2880 } })).status).toBe('applied');
    for (const [target, reason] of [[{ page: 0 }, 'unknown-part'], [{}, 'unsupported-part']] as const) expect(await submit('ensurePart', { kind: 'header', ...target })).toMatchObject({ status: 'refused', reason });
  } finally { page.session.dispose(); }
}, TIMEOUT);

for (const target of ['final', 'Section one', 'Intro'] as const) for (const variant of ['default', 'first'] as const) for (const titled of [false, true]) test(`who joins after a section was put in front adds a ${variant} header without a page, and every file has it in that section alone: ${target}${titled ? ', the end has a first page of its own' : ''}`, async () => {
  const bytes = documentBytes(undefined, ['Intro text', 'Section one', 'Tail'].map(text => `<w:p>${text === 'Section one' ? '<w:pPr><w:sectPr/></w:pPr>' : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`).join(''), titled ? '<w:sectPr><w:titlePg/></w:sectPr>' : undefined);
  const server = await openServer(bytes), early = await open(9291, server.encodeState().slice(), undefined, bytes);
  early.engine.insertSectionBreak({ story: 'body', paraId: early.engine.paragraphs('body')[0]!.paraId, offset: 5 }, 'nextPage');
  server.applyUpdate(early.engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
  const page = await open(9292, server.encodeState().slice(), undefined, bytes);
  try {
    const { engine } = page, find = (start: string) => engine.paragraphs('body').find(({ text }) => text === start)!.paraId;
    const run = async (command: string, payload: object) => (await page.session.submit(command as 'insertText', { ...payload, expectVersion: engine.proposalEngine.version() } as never).ack).status;
    if (titled) expect(await run('setSectionMargins', { section: find('Section one'), margins: { marginLeft: 2880 } })).toBe('applied');
    // Beside others a section whose margins changed takes no first header.
    if (titled && target === 'Section one') return expect(await run('ensurePart', { kind: 'header', section: find(target), variant })).toBe('refused');
    expect(await run('ensurePart', { kind: 'header', section: target === 'final' ? target : find(target), variant })).toBe('applied');
    for (const other of [server, early.engine]) other.applyUpdate(engine.encodeStateAsUpdate(other.encodeStateVector()).slice());
    for (const file of [...await Promise.all([page, early].map(async ({ client }) => new Uint8Array((await client.save({ comments: [] })).bytes))), (await saveYrsDocx(server)).bytes]) {
      const xml = new TextDecoder().decode(unzipContainer(file)['word/document.xml']), end = xml.lastIndexOf('</w:p>');
      expect(closingParagraphs(xml).map(({ text, ids }) => [text, ids.length])).toEqual(['Intro', 'Section one'].map(text => [text, text === target ? 1 : 0]));
      expect(xml.slice(end).split('<w:headerReference ').length - 1).toBe(target === 'final' ? 1 : 0);
      expect([...xml.matchAll(/<w:titlePg/g)].map(({ index }) => index > end)).toEqual(titled || target === 'final' && variant === 'first' ? [true] : []);
    }
  } finally { page.session.dispose(); early.session.dispose(); server.destroy(); }
}, TIMEOUT);

test('who joins a text whose file ends in a section break saves as a server, also when as many sections close as in an ordinary one', async () => {
  const bytes = documentBytes(undefined, ['Section one', 'Section two'].map(text => `<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`).join(''));
  const server = await openServer(bytes), [one, two] = server.paragraphs('body').map(({ paraId }) => paraId);
  server.splitParagraph({ story: 'body', paraId: two!, offset: 11 });
  server.deleteRange({ story: 'body', start: { paraId: one!, offset: 0 }, end: { paraId: two!, offset: 0 } });
  const page = await open(9292, server.encodeState().slice(), undefined, bytes);
  try {
    const { engine } = page, closing = engine.paragraphs('body').find(({ properties }) => properties.sectPr ?? properties._sectionProperties)!.paraId;
    for (const section of [closing, 'final']) {
      expect((await page.session.submit('ensurePart' as 'insertText', { kind: 'header', section, page: 0, expectVersion: engine.proposalEngine.version() } as never).ack).status).toBe('applied');
    }
    server.applyUpdate(engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
    const [mine, theirs] = [new Uint8Array((await page.client.save({ comments: [] })).bytes), (await saveYrsDocx(server)).bytes].map(file => {
      const xml = new TextDecoder().decode(unzipContainer(file)['word/document.xml']);
      return [closingParagraphs(xml), xml.slice(xml.lastIndexOf('</w:p>')).match(/r:id="[^"]*"/g)];
    });
    expect(mine).toEqual(theirs!);
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

test('who joins an ordinary text that a colleague left ending in a section break adds a first header to its end, and no other section has it', async () => {
  const bytes = documentBytes(undefined, ['Section one', 'Tail'].map(text => `<w:p>${text === 'Section one' ? '<w:pPr><w:sectPr/></w:pPr>' : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`).join(''));
  const server = await openServer(bytes), tail = server.paragraphs('body')[1]!.paraId;
  server.insertSectionBreak({ story: 'body', paraId: tail, offset: 4 }, 'nextPage');
  const last = server.paragraphs('body').at(-1)!;
  if (last.paraId !== tail && !last.text) server.deleteRange({ story: 'body', start: { paraId: tail, offset: 4 }, end: { paraId: last.paraId, offset: 0 } });
  const page = await open(9292, server.encodeState().slice(), undefined, bytes);
  try {
    const { engine } = page;
    for (const variant of ['default', 'first']) {
      expect((await page.session.submit('ensurePart' as 'insertText', { kind: 'header', section: 'final', variant, expectVersion: engine.proposalEngine.version() } as never).ack).status).toBe('applied');
      server.applyUpdate(engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
      for (const file of [new Uint8Array((await page.client.save({ comments: [] })).bytes), (await saveYrsDocx(server)).bytes]) {
        const xml = new TextDecoder().decode(unzipContainer(file)['word/document.xml']), end = xml.lastIndexOf('</w:p>');
        expect([variant, closingParagraphs(xml).flatMap(({ ids }) => ids), [...xml.matchAll(/<w:titlePg/g)].map(({ index }) => index > end)]).toEqual([variant, [], variant === 'first' ? [true] : []]);
        const files = unzipContainer(file), related = new TextDecoder().decode(files['word/_rels/document.xml.rels']);
        const named = [...xml.slice(end).matchAll(/<w:headerReference\b[^>]*>/g)].map(([tag]) => [/w:type="(\w+)"/.exec(tag)![1]!, /r:id="([^"]*)"/.exec(tag)![1]!] as const);
        expect([variant, named.map(([type]) => type).sort()]).toEqual([variant, variant === 'first' ? ['default', 'first'] : ['default']]);
        for (const [, id] of named) expect(files[`word/${new RegExp(`<Relationship\\b[^>]*Id="${id}"[^>]*>`).exec(related)![0].match(/Target="([^"]*)"/)![1]}`]).toBeDefined();
      }
    }
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

for (const joins of [false, true]) test(`a section that an app gave a name takes a header by that name, for who ${joins ? 'joins' : 'opens'}`, async () => {
  const bytes = documentBytes(undefined, ['Section one', 'Tail'].map(text => `<w:p>${text === 'Section one' ? '<w:pPr><w:sectPr/></w:pPr>' : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`).join(''));
  const parsed = await parsedDocument(bytes), { document } = parsed.package;
  const named = { ...parsed, package: { ...parsed.package, document: { ...document, sections: document.sections!.map((section, index) => index ? section : { ...section, id: 'intro' }) } } };
  const server = await openServer(bytes), page = await open(9292, joins ? server.encodeState().slice() : undefined, named, bytes);
  try {
    const { engine } = page;
    expect((await page.session.submit('ensurePart' as 'insertText', { kind: 'header', section: 'intro', page: 0, expectVersion: engine.proposalEngine.version() } as never).ack).status).toBe('applied');
    expect(engine.partDocument().package.document.sections!.map(({ id, properties }) => [id, properties.headerReferences?.length ?? 0])[0]).toEqual(['intro', 1]);
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

test('a new header of an earlier section and a new footnote are saved together and go together, in the page as on a server', async () => {
  const bytes = documentBytes(undefined, ['Section one', 'Tail'].map(text => `<w:p>${text === 'Section one' ? '<w:pPr><w:sectPr/></w:pPr>' : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`).join(''));
  const server = await openServer(bytes), page = await open(9292, server.encodeState().slice(), undefined, bytes);
  try {
    const { engine } = page, one = engine.paragraphs('body')[0]!.paraId;
    const act = async (kind: string, payload: object) => {
      expect([kind, (await page.session.submit(kind as 'insertText', payload as never).ack).status]).toEqual([kind, 'applied']);
      server.applyUpdate(engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
    };
    const at = (story: string, paraId: string, offset: number) => ({ selection: { anchor: { story, paraId, offset }, focus: { story, paraId, offset } } });
    const part = () => ({ kind: 'header', section: one, page: 0, expectVersion: engine.proposalEngine.version() });
    const saved = async () => Promise.all([new Uint8Array((await page.client.save({ comments: [] })).bytes), (await saveYrsDocx(server)).bytes].map(async file => {
      const files = unzipContainer(await file), read = (name: string) => new TextDecoder().decode(files[name]), xml = read('word/document.xml');
      return [closingParagraphs(xml).map(({ text, ids }) => [text, ids.length]), xml.split('<w:footnoteReference ').length - 1, Object.keys(files).filter(name => /^word\/header[^/]*\.xml$/.test(name)).length,
        Array.from(read('word/footnotes.xml').matchAll(/<w:footnote\s[^>]*w:id="([1-9]\d*)"/g)).length];
    }));
    await act('ensurePart', part());
    await act('insertFootnote', at('body', one, 7));
    expect(await saved()).toEqual(Array(2).fill([[['Section one', 1]], 1, 1, 1]));
    await act('removePart', part());
    expect(await saved()).toEqual(Array(2).fill([[['Section one', 0]], 1, 0, 1]));
    await act('ensurePart', part());
    const note = engine.geometryReader.storyIds().find(story => story.startsWith('fn:'))!;
    await act('deleteFootnote', at(note, engine.paragraphs(note)[0]!.paraId, 0));
    expect(await saved()).toEqual(Array(2).fill([[['Section one', 1]], 0, 1, 0]));
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

for (const joins of [false, true]) test(`a header of an earlier section is in every file after a program set the page of the last one, for who ${joins ? 'joins' : 'opens'}`, async () => {
  const bytes = documentBytes(undefined, ['Section one', 'Tail'].map(text => `<w:p>${text === 'Section one' ? '<w:pPr><w:sectPr/></w:pPr>' : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`).join(''));
  const server = joins ? await openServer(bytes) : await createYrsSession({ clientId: 9293 }), page = await open(9292, joins ? server.encodeState().slice() : undefined, undefined, bytes);
  if (!joins) {
    server.openDocx(bytes.slice(), false);
    server.loadState(page.engine.encodeState().slice());
  }
  try {
    const { engine } = page, version = () => engine.proposalEngine.version(), one = engine.paragraphs('body')[0]!.paraId;
    const act = async (kind: string, payload: object) => {
      expect([kind, (await page.session.submit(kind as 'insertText', payload as never).ack).status]).toEqual([kind, 'applied']);
      server.applyUpdate(engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
    };
    const saved = async () => Promise.all([(await page.client.save({ comments: [] })).bytes, (await saveYrsDocx(server)).bytes].map(async file => {
      const files = unzipContainer(new Uint8Array(file)), xml = new TextDecoder().decode(files['word/document.xml']);
      return [closingParagraphs(xml).map(({ text, ids }) => [text, ids.length]), xml.lastIndexOf('w:w="15000"') > xml.lastIndexOf('</w:p>'), Object.keys(files).filter(name => /^word\/header[^/]*\.xml$/.test(name)).length];
    }));
    await act('applyEdits', { request: { expectVersion: version(), steps: [{ op: 'setSectionProperties', section: 'final', properties: { pageWidth: 15000 } }] } });
    expect(await saved()).toEqual(Array(2).fill([[['Section one', 0]], true, 0]));
    await act('ensurePart', { kind: 'header', section: one, page: 0, expectVersion: version() });
    expect(await saved()).toEqual(Array(2).fill([[['Section one', 1]], true, 1]));
    await act('removePart', { kind: 'header', section: one, page: 0, expectVersion: version() });
    expect(await saved()).toEqual(Array(2).fill([[['Section one', 0]], true, 0]));
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

for (const [removes, sets] of [[9291, 9292], [9292, 9291]] as const) test(`a header that somebody removes while a program sets the page is in no file: ${removes < sets ? 'the page setup' : 'the removal'} goes last`, async () => {
  const bytes = documentBytes('Header'), opener = await open(9294, undefined, undefined, bytes), state = opener.engine.encodeState().slice();
  opener.session.dispose();
  const person = await open(removes, state, undefined, bytes), program = await open(sets, state, undefined, bytes), server = await createYrsSession({ clientId: 9293 });
  try {
    server.openDocx(bytes.slice(), false);
    server.loadState(state.slice());
    const version = ({ engine }: typeof person) => engine.proposalEngine.version(), story = person.engine.partStory('rIdH1');
    expect((await person.session.submit('removePart' as 'insertText', { kind: 'header', section: 'final', page: 0, expectVersion: version(person) } as never).ack).status).toBe('applied');
    expect((await program.session.submit('applyEdits' as 'insertText', { request: { expectVersion: version(program), steps: [{ op: 'setSectionProperties', section: 'final', properties: { pageWidth: 15000 } }] } } as never).ack).status).toBe('applied');
    for (const [to, from] of [[person, program], [program, person]] as const) to.engine.applyUpdate(from.engine.encodeStateAsUpdate(to.engine.encodeStateVector()).slice());
    server.applyUpdate(person.engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
    expect([person, program].map(({ engine }) => engine.geometryReader.hasStory(story))).toEqual([false, false]);
    for (const file of [(await person.client.save({ comments: [] })).bytes, (await program.client.save({ comments: [] })).bytes, (await saveYrsDocx(server)).bytes]) {
      const files = unzipContainer(new Uint8Array(file)), xml = new TextDecoder().decode(files['word/document.xml']);
      expect([xml.includes('<w:headerReference'), Object.keys(files).filter(name => /^word\/header/.test(name)), /\/header"/.test(new TextDecoder().decode(files['word/_rels/document.xml.rels']))]).toEqual([false, [], false]);
    }
  } finally { person.session.dispose(); program.session.dispose(); server.destroy(); }
}, TIMEOUT);

test('a new header that goes while the server saves takes its part along', async () => {
  const bytes = documentBytes(undefined, ['Section one', 'Tail'].map(text => `<w:p>${text === 'Section one' ? '<w:pPr><w:sectPr/></w:pPr>' : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`).join(''));
  const server = await openServer(bytes), page = await open(9292, server.encodeState().slice(), undefined, bytes);
  try {
    const { engine } = page, part = { kind: 'header', section: engine.paragraphs('body')[0]!.paraId, page: 0 };
    const baseline = { bytes: (await saveYrsDocx(server)).bytes, comments: [] };
    const act = async (kind: string) => {
      expect((await page.session.submit(kind as 'insertText', { ...part, expectVersion: engine.proposalEngine.version() } as never).ack).status).toBe('applied');
      return engine.encodeStateAsUpdate(server.encodeStateVector()).slice();
    };
    server.applyUpdate(await act('ensurePart'));
    const gone = await act('removePart'), pending = saveYrsDocx(server, { commentBaseline: baseline });
    server.applyUpdate(gone);
    for (const [turn, saved] of [(await pending).bytes, (await saveYrsDocx(server)).bytes].entries()) {
      const files = unzipContainer(saved), read = (name: string) => new TextDecoder().decode(files[name]);
      expect([turn, closingParagraphs(read('word/document.xml')).flatMap(({ ids }) => ids), Object.keys(files).filter(name => /^word\/header/.test(name)), /\/header"/.test(read('word/_rels/document.xml.rels'))]).toEqual([turn, [], [], false]);
    }
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

test('a bookmark behind the last section break is text of its own, for the page as for a server', async () => {
  const bytes = documentBytes(undefined, '<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>Section one</w:t></w:r></w:p><w:bookmarkStart w:id="1" w:name="mark"/><w:bookmarkEnd w:id="1"/>');
  const server = await createYrsSession({ clientId: 9293 }), page = await open(9292, undefined, undefined, bytes);
  try {
    expect((await page.session.submit('ensurePart' as 'insertText', { kind: 'header', section: page.engine.paragraphs('body')[0]!.paraId, page: 0, expectVersion: page.engine.proposalEngine.version() } as never).ack).status).toBe('applied');
    server.openDocx(bytes.slice(), false);
    server.loadState(page.engine.encodeState().slice());
    for (const file of [new Uint8Array((await page.client.save({ comments: [] })).bytes), (await saveYrsDocx(server)).bytes]) {
      expect(closingParagraphs(new TextDecoder().decode(unzipContainer(file)['word/document.xml'])).map(({ ids }) => ids.length)).toEqual([1]);
    }
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

test('who joins after a section was put in saves all the same when the file cannot be asked how its text ends', async () => {
  const bytes = documentBytes(undefined, ['Intro text', 'Section one', 'Tail'].map(text => `<w:p>${text === 'Section one' ? '<w:pPr><w:sectPr/></w:pPr>' : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`).join(''));
  const server = await openServer(bytes);
  server.insertSectionBreak({ story: 'body', paraId: server.paragraphs('body')[0]!.paraId, offset: 5 }, 'nextPage');
  const question = spyOn(headerFooterSave, 'endsInSectionBreak').mockImplementation(() => { throw new Error('No file'); });
  try {
    const page = await open(9292, server.encodeState().slice(), undefined, bytes);
    try {
      const add = (at = {}) => page.session.submit('ensurePart' as 'insertText', { kind: 'header', section: 'final', ...at, expectVersion: page.engine.proposalEngine.version() } as never).ack;
      expect(await add()).toMatchObject({ status: 'refused', reason: 'unsupported-part' });
      expect((await add({ page: 0 })).status).toBe('applied');
      const xml = new TextDecoder().decode(unzipContainer(new Uint8Array((await page.client.save({ comments: [] })).bytes))['word/document.xml']);
      expect(question).toHaveBeenCalled();
      expect([closingParagraphs(xml).map(({ ids }) => ids), xml.split('<w:headerReference ').length - 1]).toEqual([[[], []], 1]);
    } finally { page.session.dispose(); }
  } finally { question.mockRestore(); server.destroy(); }
}, TIMEOUT);

for (const variant of ['default', 'first'] as const) for (const writes of ['nobody writes', 'the same person writes', 'somebody wrote before the other joined']) test(`a ${variant} header at the end of a text that ended in a section break stays there: ${writes} behind it`, async () => {
  const bytes = documentBytes(undefined, ['Section one', 'Section two'].map(text => `<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`).join(''));
  const server = await openServer(bytes), end = { story: 'body', paraId: server.paragraphs('body')[1]!.paraId, offset: 11 };
  if (writes.startsWith('somebody')) server.splitParagraph(end);
  const page = await open(9292, server.encodeState().slice(), undefined, bytes);
  try {
    const { engine } = page;
    if (writes.startsWith('the same')) engine.splitParagraph(end);
    const add = (at = {}) => page.session.submit('ensurePart' as 'insertText', { kind: 'header', section: 'final', variant, ...at, expectVersion: engine.proposalEngine.version() } as never).ack;
    expect(await add()).toMatchObject({ status: 'refused', reason: 'unsupported-part' });
    expect((await add({ page: 0 })).status).toBe('applied');
    server.applyUpdate(engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
    for (const file of [new Uint8Array((await page.client.save({ comments: [] })).bytes), (await saveYrsDocx(server)).bytes]) {
      const xml = new TextDecoder().decode(unzipContainer(file)['word/document.xml']);
      expect(closingParagraphs(xml).map(({ ids }) => ids)).toEqual([[], []]);
      expect([xml.split('<w:headerReference ').length - 1, xml.includes('<w:titlePg')]).toEqual([1, false]);
    }
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

test('in a document that ends in a section break a first page header and a page width a colleague sets at the same time both stay', async () => {
  const bytes = documentBytes(undefined, ['Section one', 'Section two'].map(text => `<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`).join(''));
  for (const [first, second] of [[9292, 9293], [9293, 9292]] as const) {
    const a = await open(first, undefined, undefined, bytes), b = await open(second, a.engine.encodeState().slice(), undefined, bytes);
    try {
      const submit = (page: typeof a, command: string, payload: object) => page.session.submit(command as 'insertText', { ...payload, expectVersion: page.engine.proposalEngine.version() } as never).ack;
      const receipts = await Promise.all([submit(a, 'ensurePart', { kind: 'header', section: 'final', variant: 'first', page: 0 }),
        submit(b, 'setSectionProperties', { section: b.engine.paragraphs('body')[1]!.paraId, patch: { pageWidth: 10000 } })]);
      expect(receipts.map(({ status }) => status)).toEqual(['applied', 'applied']);
      b.engine.applyUpdate(a.engine.encodeStateAsUpdate(b.engine.encodeStateVector()).slice()); a.engine.applyUpdate(b.engine.encodeStateAsUpdate(a.engine.encodeStateVector()).slice());
      for (const { engine } of [a, b]) expect([first, engine.sectionProperties().sections[1]!.properties.pageWidth]).toEqual([first, 10000]);
    } finally { a.session.dispose(); b.session.dispose(); }
  }
}, TIMEOUT);

for (const late of [false, true]) test(`a first page header${late ? ' added again' : ''} and a page width a colleague sets at the same time both stay`, async () => {
  const bytes = documentBytes(undefined, `<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr><w:r><w:t>Section one</w:t></w:r></w:p><w:p><w:r><w:t>Tail</w:t></w:r></w:p>`);
  const a = await open(9293, undefined, undefined, bytes), b = await open(9292, a.engine.encodeState().slice(), undefined, bytes);
  try {
    const first = a.engine.paragraphs('body')[0]!.paraId;
    const submit = (page: typeof a, command: string, payload: object) => page.session.submit(command as 'insertText', { ...payload, expectVersion: page.engine.proposalEngine.version() } as never).ack;
    const exchange = () => { b.engine.applyUpdate(a.engine.encodeStateAsUpdate(b.engine.encodeStateVector()).slice()); a.engine.applyUpdate(b.engine.encodeStateAsUpdate(a.engine.encodeStateVector()).slice()); };
    const add = () => submit(a, 'ensurePart', { kind: 'header', section: first, variant: 'first' });
    if (late) { expect((await add()).status).toBe('applied'); exchange(); }
    const [width, header] = [submit(b, 'setSectionProperties', { section: first, patch: { pageWidth: 10000 } }), add()];
    expect([(await width).status, ['applied', 'noop'].includes((await header).status)]).toEqual(['applied', true]);
    exchange();
    for (const { engine } of [a, b]) expect([engine.sectionProperties().sections[0]!.properties.pageWidth, engine.sectionProperties().sections[0]!.properties.headerReferences?.map(({ type }) => type)]).toEqual([10000, ['first']]);
  } finally { a.session.dispose(); b.session.dispose(); }
}, TIMEOUT);

for (const [name, change] of [
  ['one of two sections with a header has gone', (engine, mid, two) => { engine.deleteRange({ story: 'body', start: { paraId: mid, offset: 6 }, end: { paraId: two, offset: 11 } }); }],
  ['a section with a header was split', (engine, _mid, two) => { engine.insertSectionBreak({ story: 'body', paraId: two, offset: 7 }, 'nextPage'); }],
] as [string, (engine: Awaited<ReturnType<typeof open>>['engine'], mid: string, two: string) => void][]) test(`who joins after ${name} saves a removed header as the others do`, async () => {
  const closing = (text: string) => `<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/></w:sectPr></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const bytes = documentBytes('Header', `${closing('Section one')}<w:p><w:r><w:t>Middle</w:t></w:r></w:p>${closing('Section two')}<w:p><w:r><w:t>Tail text</w:t></w:r></w:p>`);
  const first = await open(9292, undefined, undefined, bytes), pages = [first];
  try {
    const [one, mid, two] = first.engine.paragraphs('body').map(({ paraId }) => paraId);
    change(first.engine, mid!, two!);
    expect((await first.session.submit('removePart' as 'insertText', { kind: 'header', section: one, page: 0, expectVersion: first.engine.proposalEngine.version() } as never).ack).status).toBe('applied');
    pages.push(await open(9293, first.engine.encodeState().slice(), undefined, bytes));
    const [there, later] = await Promise.all(pages.map(async page => unzipContainer(new Uint8Array((await page.client.save({ comments: [] })).bytes))));
    expect(Object.keys(later!).sort()).toEqual(Object.keys(there!).sort());
    expect(new TextDecoder().decode(later!['word/document.xml'])).toBe(new TextDecoder().decode(there!['word/document.xml']));
  } finally { for (const { session } of pages) session.dispose(); }
}, TIMEOUT);

test('in a shared document an earlier section whose margins changed takes no first header', async () => {
  const bytes = documentBytes(undefined, `${['Section one', 'Section two'].map(text => `<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`).join('')}<w:p><w:r><w:t>Tail</w:t></w:r></w:p>`);
  const page = await open(9292, undefined, undefined, bytes);
  try {
    const [first, second] = page.engine.paragraphs('body').map(({ paraId }) => paraId);
    const submit = (command: string, payload: object) => page.session.submit(command as 'insertText', { ...payload, expectVersion: page.engine.proposalEngine.version() } as never).ack;
    expect((await submit('setSectionProperties', { section: first, patch: { pageWidth: 10000 } })).status).toBe('applied');
    expect((await submit('setSectionMargins', { section: first, margins: { marginLeft: 2880 } })).status).toBe('applied');
    const before = page.engine.proposalEngine.version();
    expect(await submit('ensurePart', { kind: 'header', section: first, page: 0 })).toMatchObject({ status: 'refused', reason: 'unknown-part' });
    expect(page.engine.proposalEngine.version()).toBe(before);
    expect((await page.session.submit('undo' as 'insertText', {} as never).ack).status).toBe('applied');
    expect((await submit('ensurePart', { kind: 'footer', section: first, page: 0 })).status).toBe('applied');
    expect((await submit('ensurePart', { kind: 'header', section: second, page: 0 })).status).toBe('applied');
    expect((await submit('ensurePart', { kind: 'header', section: 'final', page: 0 })).status).toBe('applied');
  } finally { page.session.dispose(); }
}, TIMEOUT);

test('page_setup_leaves_a_header_whose_id_is_written_with_a_character_reference_in_the_server_file', async () => {
  const files = unzipContainer(documentBytes('Header'));
  const xml = new TextDecoder().decode(files['word/document.xml']).replace('r:id="rIdH1"', 'r:id="rIdH&#49;"');
  const server = await openServer(new Uint8Array(rezipPartsToArrayBuffer(new Map([...Object.entries(files), ['word/document.xml', toBytes(xml)]]))));
  try {
    server.setSectionProperties('final', { pageWidth: 15000 });
    const read = await savedParts(server);
    expect(read('word/document.xml')).toContain('w:w="15000"');
    expect(read('word/document.xml')).toMatch(/<w:headerReference[^>]*r:id="rIdH(1|&#49;)"/);
  } finally { server.destroy(); }
}, TIMEOUT);

const PIXEL = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const editedBytes = (bytes: Uint8Array, change: (parts: Record<string, Uint8Array>, read: (path: string) => string) => void) => {
  const files = unzipContainer(bytes);
  change(files, path => new TextDecoder().decode(files[path]));
  return new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(files))));
};
/** The headers and footers the document names without having them. */
const danglingHeaders = (read: (path: string) => string) => {
  const targets = new Map((read('word/_rels/document.xml.rels').match(/<Relationship\b[^>]*>/g) ?? [])
    .map(tag => [/\bId="([^"]*)"/.exec(tag)![1]!, /\bTarget="([^"]*)"/.exec(tag)![1]!]));
  return Array.from(read('word/document.xml').matchAll(/<w:(?:header|footer)Reference[^>]*r:id="([^"]*)"/g), match => match[1]!)
    .filter(id => !targets.has(id) || !read(`word/${targets.get(id)}`));
};
const pageSetupByProgram = (page: Awaited<ReturnType<typeof open>>) => page.session.submit('applyEdits', { request: {
  expectVersion: page.engine.proposalEngine.version(),
  steps: [{ op: 'setSectionProperties', section: 'final', properties: { pageWidth: 15000 } }] } }).ack;
const markDraft = (page: Awaited<ReturnType<typeof open>>) => page.session.submit('setWatermark' as 'insertText', {
  watermark: { kind: 'text', text: 'DRAFT', font: 'Calibri', color: '#C0C0C0', semitransparent: true, layout: 'diagonal' },
  expectVersion: page.engine.proposalEngine.version() } as never).ack;

test('a_watermark_after_page_setup_by_a_program_leaves_the_typed_header_in_the_server_file', async () => {
  const bytes = editedBytes(documentBytes('Header'), (parts, read) => {
    parts['word/document.xml'] = toBytes(read('word/document.xml').replace('</w:sectPr>', '<w:titlePg/></w:sectPr>'));
  });
  const server = await openServer(bytes), page = await open(9294, server.encodeState().slice(), undefined, bytes);
  try {
    const at = { story: 'hf:rIdH1', paraId: page.engine.paragraphs('hf:rIdH1')[0]!.paraId, offset: 0 };
    expect((await page.session.submit('insertText', { text: 'Typed ', selection: { anchor: at, focus: at } }).ack).status).toBe('applied');
    expect((await pageSetupByProgram(page)).status).toBe('applied');
    expect((await markDraft(page)).status).toBe('applied');
    server.applyUpdate(page.engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
    const read = await savedParts(server);
    expect(read('word/header1.xml').replace(/<[^>]*>/g, '')).toBe('Typed Header');
    expect(danglingHeaders(read)).toEqual([]);
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

test('a_new_header_does_not_take_the_id_of_a_picture_in_the_server_file', async () => {
  const bytes = editedBytes(documentBytes('Header'), (parts, read) => {
    parts['word/media/image1.png'] = Uint8Array.from(atob(PIXEL), character => character.charCodeAt(0));
    parts['word/_rels/document.xml.rels'] = toBytes(read('word/_rels/document.xml.rels').replace('</Relationships>',
      `<Relationship Id="rIdWmHdrFirst" Type="${REL}/image" Target="media/image1.png"/></Relationships>`));
    parts['word/document.xml'] = toBytes(read('word/document.xml').replace('</w:sectPr>', '<w:titlePg/></w:sectPr>'));
    parts['[Content_Types].xml'] = toBytes(read('[Content_Types].xml').replace('<Default ', '<Default Extension="png" ContentType="image/png"/><Default '));
  });
  const server = await openServer(bytes), page = await open(9295, server.encodeState().slice(), undefined, bytes);
  try {
    expect((await pageSetupByProgram(page)).status).toBe('applied');
    expect((await markDraft(page)).status).toBe('applied');
    server.applyUpdate(page.engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
    const read = await savedParts(server);
    expect(read('word/_rels/document.xml.rels').match(/Id="rIdWmHdrFirst"/g)).toHaveLength(1);
    expect(read('word/_rels/document.xml.rels')).toMatch(/<Relationship[^>]*(?=[^>]*Id="rIdWmHdrFirst")[^>]*Target="media\/image1.png"/);
    expect(read('word/header1.xml').replace(/<[^>]*>/g, '')).toBe('Header');
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

test('a_comment_save_after_an_added_header_was_removed_names_no_missing_header_in_the_server_file', async () => {
  const bytes = documentBytes(), server = await openServer(bytes), page = await open(9296, server.encodeState().slice(), undefined, bytes);
  const part = (kind: 'ensurePart' | 'removePart') => page.session.submit(kind as 'insertText',
    { kind: 'header', section: 'final', page: 0, expectVersion: page.engine.proposalEngine.version() } as never).ack;
  const sync = () => server.applyUpdate(page.engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
  try {
    expect((await part('ensurePart')).status).toBe('applied');
    expect((await page.session.submit('insertText', { text: 'Written here' }).ack).status).toBe('applied');
    sync();
    const comments = server.listComments(), first = (await saveYrsDocx(server)).bytes;
    const kept = unzipContainer((await saveYrsDocx(server, { commentBaseline: { bytes: first, comments } })).bytes);
    expect(Object.entries(kept).some(([path, xml]) => path.startsWith('word/header') && new TextDecoder().decode(xml).includes('Written here'))).toBe(true);
    const readKept = (path: string) => kept[path] ? new TextDecoder().decode(kept[path]) : '';
    expect(danglingHeaders(readKept)).toEqual([]);
    expect(readKept('word/_rels/document.xml.rels').match(/\/header"/g)).toHaveLength(1);
    expect(readKept('[Content_Types].xml').match(/PartName="\/word\/header/g)).toHaveLength(1);
    expect((await part('removePart')).status).toBe('applied');
    sync();
    const files = unzipContainer((await saveYrsDocx(server, { commentBaseline: { bytes: first, comments } })).bytes);
    const read = (path: string) => new TextDecoder().decode(files[path]);
    expect(Object.keys(files).filter(path => path.startsWith('word/header'))).toEqual([]);
    expect(read('[Content_Types].xml')).not.toContain('word/header');
    expect(read('word/_rels/document.xml.rels')).not.toContain('/header"');
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

test('a_picture_put_into_a_table_cell_is_in_every_server_file_of_one_session', async () => {
  const server = await openServer(documentBytes(undefined, '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>'));
  try {
    const story = server.storyIds().find(id => server.paragraphs(id)[0]?.text === 'Cell')!;
    server.insertImage({ story, paraId: server.paragraphs(story)[0]!.paraId, offset: 0 }, { width: 20, height: 20,
      src: `data:image/png;base64,${PIXEL}` });
    for (let save = 0; save < 3; save += 1) {
      const files = unzipContainer((await saveYrsDocx(server)).bytes), read = (path: string) => new TextDecoder().decode(files[path]!);
      const id = /r:embed="([^"]*)"/.exec(read('word/document.xml'))?.[1];
      const tag = read('word/_rels/document.xml.rels').match(/<Relationship\b[^>]*>/g)?.find(entry => entry.includes(`Id="${id}"`));
      expect(Object.keys(files)).toContain(`word/${/Target="([^"]*)"/.exec(tag ?? '')?.[1]}`);
    }
  } finally { server.destroy(); }
}, TIMEOUT);

test('a document saves with a picture however its address is written, and without one that has no bytes', async () => {
  const unpadded = PIXEL.replace(/=+$/, '');
  for (const [src, pictures] of [
    [`data:image/png;BASE64,${PIXEL}`, 2], [`DATA:IMAGE/PNG;base64,${PIXEL}`, 2], [`data:image/png;base64,${unpadded}`, 2],
    [`data:image/png;name=a.png;base64,${encodeURIComponent(PIXEL)}`, 2], [` data:image/png;base64,${PIXEL}`, 2], [`data:image/png;base64,${unpadded}=`, 2], [`data:image/png;base64,${unpadded.slice(0, 5)}`, 1], ['data:image/png;base64,', 1],
  ] as const) {
    const server = await openServer(documentBytes());
    try {
      const at = { story: 'body', paraId: server.paragraphs('body')[0]!.paraId, offset: 0 };
      for (const each of [`data:image/png;base64,${PIXEL}`, src]) server.insertImage(at, { src: each, width: 20, height: 20 });
      for (let save = 0; save < 2; save += 1) {
        const files = unzipContainer((await saveYrsDocx(server)).bytes), read = (path: string) => new TextDecoder().decode(files[path]!);
        const ids = [...read('word/document.xml').matchAll(/r:embed="([^"]*)"/g)].map(([, id]) => id);
        expect(ids, src).toHaveLength(pictures);
        for (const id of ids) {
          const tag = read('word/_rels/document.xml.rels').match(/<Relationship\b[^>]*>/g)?.find((entry) => entry.includes(`Id="${id}"`));
          expect(files[`word/${/Target="([^"]*)"/.exec(tag ?? '')?.[1]}`], src).toEqual(Uint8Array.from(atob(PIXEL), (letter) => letter.charCodeAt(0)));
        }
      }
    } finally { server.destroy(); }
  }
}, TIMEOUT);

/** The bytes each picture of the story parts leads to. */
const pictureFiles = (bytes: Uint8Array) => {
  const files = unzipContainer(bytes), read = (path: string) => files[path] ? new TextDecoder().decode(files[path]) : '';
  return Object.keys(files).filter((path) => /^\w+\/\w+\.xml$/.test(path)).flatMap((path) => {
    const folder = path.slice(0, path.lastIndexOf('/') + 1), links = read(`${folder}_rels/${path.slice(folder.length)}.rels`).match(/<(?:\w+:)?Relationship\b[^>]*>/g);
    return Array.from(read(path).matchAll(/<a:blip\b[^>]*>/g), ([blip]) => {
      const id = /r:embed="([^"]*)"/.exec(blip)?.[1], target = /Target="([^"]*)"/.exec(links?.find((tag) => tag.includes(`Id="${id}"`)) ?? '')?.[1];
      return target && files[target.startsWith('/') ? target.slice(1) : folder + target];
    });
  });
};
const pixel = Uint8Array.from(atob(PIXEL), (letter) => letter.charCodeAt(0));
const shownPictures = (session: YrsSession) => session.storyIds().flatMap((id) => session.storySegments(id)).filter((segment) => segment.kind === 'embed' && segment.embedKind === 'image').length;
const INSIDE = '<w:p><w:r><w:t>Inside</w:t></w:r></w:p>';
const CELL = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
const mainPartAt = (path: string) => editedBytes(documentBytes(undefined, CELL + control(INSIDE) + SEED_BODY), (parts, read) => {
  parts['[Content_Types].xml'] = toBytes(read('[Content_Types].xml').replace('/word/document.xml', `/${path}`));
  parts['_rels/.rels'] = toBytes(read('_rels/.rels').replace('word/document.xml', path));
  parts[path] = parts['word/document.xml']!;
  delete parts['word/document.xml'];
});
for (const [name, source] of [
  ['with_prefixed_relationships', () => editedBytes(documentBytes(undefined, CELL + control(INSIDE) + SEED_BODY), (parts) => {
    parts['word/_rels/document.xml.rels'] = toBytes(`<p:Relationships xmlns:p="http://schemas.openxmlformats.org/package/2006/relationships"><p:Relationship Id="rId1" Type="${REL}/hyperlink" Target="https://example.com" TargetMode="External"/></p:Relationships>`);
  })],
  ['with_prefixed_relationships_and_content_types', () => editedBytes(documentBytes(undefined, CELL + control(INSIDE) + SEED_BODY), (parts, read) => {
    parts['word/_rels/document.xml.rels'] = toBytes('<ns0:Relationships xmlns:ns0="http://schemas.openxmlformats.org/package/2006/relationships"></ns0:Relationships>');
    parts['[Content_Types].xml'] = toBytes(read('[Content_Types].xml').replace(/<(\/?)(?=\w)/g, '<$1ns0:').replace('xmlns=', 'xmlns:ns0='));
  })],
  ['with_its_main_part_in_another_folder', () => mainPartAt('docs/main.xml')],
  ['with_another_name_of_its_main_part', () => mainPartAt('word/document2.xml')],
] as const) test(`new_pictures_in_the_text_a_cell_and_a_control_are_in_every_server_file_of_a_file_${name}`, async () => {
  const server = await openServer(source());
  try {
    for (const word of ['Seed', 'Cell', 'Inside']) {
      const story = server.storyIds().find(id => server.paragraphs(id).some(({ text }) => text === word))!;
      server.insertImage({ story, paraId: server.paragraphs(story).find(({ text }) => text === word)!.paraId, offset: 0 }, { src: `data:image/png;base64,${PIXEL}`, width: 20, height: 20 });
    }
    for (let save = 0; save < 2; save += 1) {
      const { bytes, structureDropped } = await saveYrsDocx(server);
      expect(pictureFiles(bytes)).toEqual([pixel, pixel, pixel]);
      expect(new TextDecoder().decode(unzipContainer(bytes)['[Content_Types].xml']).match(/<(?:ns0:)?Default Extension="png" ContentType="image\/png"\/>/g)).toHaveLength(1);
      expect(structureDropped ?? []).toEqual([]);
      const again = await openServer(bytes);
      try { expect(shownPictures(again)).toBe(3); } finally { again.destroy(); }
    }
  } finally { server.destroy(); }
}, TIMEOUT);

for (const [place, source] of [
  ['the_text', () => documentBytes(undefined, INSIDE + SEED_BODY)],
  ['a_cell', () => documentBytes(undefined, CELL.replace('Cell', 'Inside') + SEED_BODY)],
  ['a_control', () => documentBytes(undefined, control(INSIDE) + SEED_BODY)],
  ['a_header', () => documentBytes('Inside')],
] as const) for (const [what, from, to] of [['alone', 3, 4], ['with_the_words_around_it', 0, 7]] as const)
  test(`a_new_picture_in_${place}_that_is_made_a_link_${what}_is_in_every_server_file`, async () => {
    const server = await openServer(source());
    try {
      const story = server.storyIds().find(id => server.paragraphs(id)[0]?.text === 'Inside')!, { paraId } = server.paragraphs(story)[0]!;
      server.insertImage({ story, paraId, offset: 3 }, { src: `data:image/png;base64,${PIXEL}`, width: 20, height: 20 });
      server.setHyperlink({ story, start: { paraId, offset: from }, end: { paraId, offset: to } }, { href: 'https://example.com/' });
      for (let save = 0; save < 2; save += 1) {
        const { bytes } = await saveYrsDocx(server), files = unzipContainer(bytes);
        expect(pictureFiles(bytes)).toEqual([pixel]);
        expect(new TextDecoder().decode(files[place === 'a_header' ? 'word/header1.xml' : 'word/document.xml'])).toMatch(/<w:hyperlink\b(?:(?!<\/w:hyperlink>).)*<w:drawing/s);
        const again = await openServer(bytes);
        try { expect(shownPictures(again)).toBe(1); } finally { again.destroy(); }
      }
    } finally { server.destroy(); }
  }, TIMEOUT);

const noteBytes = () => editedBytes(documentBytes(undefined, '<w:p><w:r><w:t>Seed</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p><w:p><w:r><w:t>Second</w:t></w:r></w:p>'), (parts, read) => {
  parts['word/footnotes.xml'] = toBytes('<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:type="separator" w:id="-1"><w:p/></w:footnote><w:footnote w:id="1"><w:p><w:r><w:t>Old note</w:t></w:r></w:p></w:footnote></w:footnotes>');
  parts['word/_rels/document.xml.rels'] = toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdN" Type="${REL}/footnotes" Target="footnotes.xml"/></Relationships>`);
  parts['[Content_Types].xml'] = toBytes(read('[Content_Types].xml').replace('</Types>', '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>'));
});
function control(content: string): string { return `<w:sdt><w:sdtPr/><w:sdtContent>${content}</w:sdtContent></w:sdt>`; }
const partOf = (bytes: Uint8Array, path: string, from: string, to: string) => editedBytes(bytes, (parts, read) => {
  expect(read(path)).toContain(from);
  parts[path] = toBytes(read(path).replace(from, to));
});
for (const [place, source] of [
  ['the_text', () => documentBytes(undefined, control(INSIDE) + SEED_BODY)],
  ['a_cell', () => documentBytes(undefined, CELL.replace(/<w:p>.*<\/w:p>/, `${control(INSIDE)}<w:p/>`) + SEED_BODY)],
  ['a_control', () => documentBytes(undefined, control(control(INSIDE)) + SEED_BODY)],
  ['the_text_around_a_table', () => documentBytes(undefined, control(CELL.replace(/<w:p>.*<\/w:p>/, INSIDE)) + SEED_BODY)],
  ['a_header', () => partOf(documentBytes('Header'), 'word/header1.xml', '<w:p><w:r><w:t>Header</w:t></w:r></w:p>', control(INSIDE) + '<w:p/>')],
  ['a_footnote', () => partOf(noteBytes(), 'word/footnotes.xml', '<w:p><w:r><w:t>Old note</w:t></w:r></w:p>', control(INSIDE))],
  ['the_text_of_a_file_with_styles', () => editedBytes(documentBytes(undefined, control(INSIDE) + SEED_BODY), (parts, read) => {
    parts['word/styles.xml'] = toBytes('<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>');
    parts['word/_rels/document.xml.rels'] = toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/></Relationships>`);
    parts['[Content_Types].xml'] = toBytes(read('[Content_Types].xml').replace('</Types>', '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>'));
  })],
] as const) test(`pictures_put_into_a_content_control_in_${place}_are_in_every_server_file`, async () => {
  const server = await openServer(source());
  try {
    for (const word of ['Inside', 'Inside', 'Seed']) {
      const story = server.storyIds().find((id) => server.paragraphs(id).some(({ text }) => text.includes(word.slice(1))))!;
      const { paraId } = server.paragraphs(story).find(({ text }) => text.includes(word.slice(1)))!;
      server.insertImage({ story, paraId, offset: 0 }, { src: `data:image/png;base64,${PIXEL}`, width: 20, height: 20 });
    }
    for (let save = 0; save < 2; save += 1) {
      const { bytes } = await saveYrsDocx(server);
      expect(pictureFiles(bytes)).toEqual([pixel, pixel, pixel]);
      const again = await openServer(bytes);
      try { expect(shownPictures(again)).toBe(3); } finally { again.destroy(); }
    }
  } finally { server.destroy(); }
}, TIMEOUT);

const A = 'http://schemas.openxmlformats.org/drawingml/2006';
const LOST = `<w:p w14:paraId="00000001" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:r><w:t>Inside</w:t></w:r><w:r><w:drawing><wp:inline xmlns:wp="${A}/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1143000" cy="571500"/><wp:docPr id="1" name="Picture 1"/><a:graphic xmlns:a="${A}/main"><a:graphicData uri="${A}/picture"><pic:pic xmlns:pic="${A}/picture"><pic:nvPicPr><pic:cNvPr id="1" name="image1"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip xmlns:r="${REL}" r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1143000" cy="571500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
for (const [target, source] of [
  ['the_styles', () => editedBytes(documentBytes(undefined, LOST + SEED_BODY), (parts) => {
    parts['word/styles.xml'] = toBytes('<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>');
    parts['word/_rels/document.xml.rels'] = toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/></Relationships>`);
  })],
  ['the_styles_by_a_prefixed_relationship', () => editedBytes(documentBytes(undefined, LOST + SEED_BODY), (parts) => {
    parts['word/styles.xml'] = toBytes('<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>');
    parts['word/_rels/document.xml.rels'] = toBytes(`<p:Relationships xmlns:p='http://schemas.openxmlformats.org/package/2006/relationships'><p:Relationship Id='rId1' Type='${REL}/styles' Target='styles.xml'/></p:Relationships>`);
  })],
  ['nothing', () => documentBytes(undefined, LOST + SEED_BODY)],
] as const) test(`a_picture_whose_link_leads_to_${target}_stays_as_it_is_until_its_paragraph_is_written`, async () => {
  const bytes = source(), saved = async (edit: (server: YrsSession, at: (word: string) => { story: string; paraId: string; offset: number }) => void) => {
    const server = await openServer(bytes);
    try {
      edit(server, (word) => ({ story: 'body', paraId: server.paragraphs('body').find(({ text }) => text.includes(word))!.paraId, offset: 0 }));
      const result = await saveYrsDocx(server), files = unzipContainer(result.bytes), read = (path: string) => files[path] ? new TextDecoder().decode(files[path]) : '';
      const links = new Map((read('word/_rels/document.xml.rels').match(/<(?:\w+:)?Relationship\b[^>]*>/g) ?? []).map((tag) => [/\bId=["']([^"']*)/.exec(tag)?.[1], /Target=["']([^"']*)/.exec(tag)?.[1]]));
      return { xml: read('word/document.xml'), dropped: result.structureDropped ?? [], targets: Array.from(read('word/document.xml').matchAll(/r:embed="([^"]*)"/g), ([, id]) => links.get(id) ?? 'nothing') };
    } finally { server.destroy(); }
  };
  const picture = { src: `data:image/png;base64,${PIXEL}`, width: 20, height: 20 };
  expect((await saved(() => {})).xml).toBe(new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']));
  const beside = await saved((server, at) => server.insertText(at('Seed'), 'x'));
  expect(beside.xml).toContain(LOST);
  expect(beside.dropped).toEqual([]);
  const other = await saved((server, at) => server.insertImage(at('Seed'), picture));
  expect(other.xml).toContain(LOST);
  expect(other.targets).toEqual([target === 'nothing' ? 'nothing' : 'styles.xml', 'media/image1.png']);
  expect(other.dropped).toEqual([]);
  const typed = await saved((server, at) => server.insertText(at('Inside'), 'x'));
  expect(typed.xml).toContain(LOST.slice(LOST.indexOf('<w:drawing>'), LOST.indexOf('</w:drawing>')));
  expect(typed.targets).toEqual([target === 'nothing' ? 'nothing' : 'styles.xml']);
  expect(typed.dropped).toEqual([]);
  const own = await saved((server, at) => server.insertImage(at('Inside'), picture));
  expect(own.xml.match(/<w:drawing/g)).toHaveLength(2);
  expect(own.targets).toEqual(target === 'nothing' ? ['media/image1.png', 'nothing'] : ['media/image1.png']);
  expect(own.dropped.map(({ part, dropped }) => [part, dropped])).toEqual(target === 'nothing' ? [] : [['word/document.xml', ['w:drawing']]]);
}, TIMEOUT);

const plain = (xml = '') => xml.replace(/<[^>]*>/g, '').trim();
/** The text of the note each reference of the file leads to, in the order of the text. */
const notesOf = (bytes: Uint8Array) => {
  const files = unzipContainer(bytes), read = (path: string) => files[path] ? new TextDecoder().decode(files[path]) : '';
  const notes = new Map(Array.from(read('word/footnotes.xml').matchAll(/<w:footnote [^>]*w:id="(-?\d+)"[^>]*>(.*?)<\/w:footnote>/gs), ([, id, xml]) => [id, plain(xml)]));
  const references = Array.from(read('word/document.xml').matchAll(/<w:footnoteReference[^>]*w:id="(\d+)"/g), ([, id]) => id);
  const styled = Array.from(read('word/document.xml').matchAll(/<w:rStyle w:val="FootnoteReference"\/><\/w:rPr>(?:<w:lastRenderedPageBreak\/>)?<w:footnoteReference[^>]*w:id="(\d+)"/g), ([, id]) => notes.get(id));
  return { texts: references.map((id) => notes.get(id)), notes: [...notes.values()].filter(Boolean).sort(), ids: references, styled };
};

for (const [file, source, old] of [['without_a_note', documentBytes, []], ['with_a_note', noteBytes, ['Old note']]] as const)
  test(`two_footnotes_added_at_the_same_moment_in_a_file_${file}_are_both_kept_in_every_file`, async () => {
    const bytes = source(), server = await openServer(bytes);
    const a = await open(9297, server.encodeState().slice(), undefined, bytes), b = await open(9298, server.encodeState().slice(), undefined, bytes);
    const files = async () => [new Uint8Array((await a.client.save({ comments: [] })).bytes), new Uint8Array((await b.client.save({ comments: [] })).bytes), (await saveYrsDocx(server)).bytes].map(notesOf);
    const ab = relay(a, b), ba = relay(b, a);
    const exchange = async () => {
      await ab.flush(); await ba.flush();
      server.applyUpdate(a.engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
      server.applyUpdate(b.engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
    };
    try {
      for (const [page, name, paragraph] of [[a, 'Anna', 0], [b, 'Ben', 1]] as const) {
        const at = { story: 'body', paraId: page.engine.paragraphs('body')[paragraph]!.paraId, offset: 2 };
        expect((await page.session.submit('insertFootnote' as 'insertText', { selection: { anchor: at, focus: at } } as never).ack).status).toBe('applied');
        expect((await page.session.submit('insertText', { text: name }).ack).status).toBe('applied');
      }
      await exchange();
      for (const { texts, notes, ids, styled } of await files()) {
        expect(texts).toEqual(['Anna', ...old, 'Ben']);
        expect(styled).toEqual(['Anna', 'Ben']);
        expect(notes).toEqual(['Anna', 'Ben', ...old]);
        expect(new Set(ids).size).toBe(ids.length);
      }
      for (let step = 0; step < 2; step++) await a.session.submit('undo', {} as never).ack;
      await exchange();
      for (const { texts, notes } of await files()) {
        expect(texts).toEqual([...old, 'Ben']);
        expect(notes).toEqual(['Ben', ...old]);
      }
      const c = await open(9299, server.encodeState().slice(), undefined, bytes);
      try {
        expect(notesOf(new Uint8Array((await c.client.save({ comments: [] })).bytes)).texts).toEqual([...old, 'Ben']);
      } finally { c.session.dispose(); }
      for (let step = 0; step < 2; step++) await a.session.submit('redo', {} as never).ack;
      await exchange();
      for (const { texts } of await files()) expect(texts).toEqual(['Anna', ...old, 'Ben']);
    } finally { ab.off(); ba.off(); a.session.dispose(); b.session.dispose(); server.destroy(); }
  }, TIMEOUT);

test('the_first_footnote_of_a_file_undone_after_a_server_save_leaves_a_whole_package_without_it', async () => {
  const bytes = documentBytes(undefined, '<w:p><w:r><w:t>Hello</w:t></w:r></w:p>'), server = await openServer(bytes), page = await open(9301, server.encodeState().slice(), undefined, bytes);
  const sync = () => server.applyUpdate(page.engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
  try {
    const at = { story: 'body', paraId: page.engine.paragraphs('body')[0]!.paraId, offset: 2 };
    expect((await page.session.submit('insertFootnote' as 'insertText', { selection: { anchor: at, focus: at } } as never).ack).status).toBe('applied');
    expect((await page.session.submit('insertText', { text: 'Secret' }).ack).status).toBe('applied');
    sync();
    const comments = server.listComments(), first = (await saveYrsDocx(server)).bytes;
    const later = async () => {
      const saved = (await saveYrsDocx(server, { commentBaseline: { bytes: first, comments } })).bytes, files = unzipContainer(saved), read = (path: string) => new TextDecoder().decode(files[path]);
      const parts = Array.from(read('[Content_Types].xml').matchAll(/PartName="\/([^"]*)"/g), ([, path]) => path!)
        .concat(Array.from(read('word/_rels/document.xml.rels').matchAll(/Target="([^":]*)"/g), ([, target]) => `word/${target}`));
      expect(parts.filter(path => !(path in files))).toEqual([]);
      return { ...notesOf(saved), named: [read('[Content_Types].xml').match(/PartName="\/word\/footnotes\.xml"/g)?.length ?? 0, read('word/_rels/document.xml.rels').match(/Target="footnotes\.xml"/g)?.length ?? 0, 'word/footnotes.xml' in files ? 1 : 0] };
    };
    expect(notesOf(first).texts).toEqual(['Secret']);
    expect(await later()).toMatchObject({ texts: ['Secret'], notes: ['Secret'], named: [1, 1, 1] });
    for (let step = 0; step < 2; step++) await page.session.submit('undo', {} as never).ack;
    sync();
    expect(await later()).toMatchObject({ texts: [], notes: [], named: [0, 0, 0] });
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);

test('a_footnote_whose_reference_was_deleted_again_is_not_in_the_server_file', async () => {
  const bytes = noteBytes(), server = await openServer(bytes), page = await open(9300, server.encodeState().slice(), undefined, bytes);
  try {
    const at = { story: 'body', paraId: page.engine.paragraphs('body')[1]!.paraId, offset: 2 };
    expect((await page.session.submit('insertFootnote' as 'insertText', { selection: { anchor: at, focus: at } } as never).ack).status).toBe('applied');
    expect((await page.session.submit('insertText', { text: 'Secret' }).ack).status).toBe('applied');
    expect((await page.session.submit('deleteFootnote' as 'insertText', {} as never).ack).status).toBe('applied');
    server.applyUpdate(page.engine.encodeStateAsUpdate(server.encodeStateVector()).slice());
    const saved = await saveYrsDocx(server);
    expect(notesOf(saved.bytes)).toMatchObject({ texts: ['Old note'], notes: ['Old note'] });
    expect(Object.values(unzipContainer(saved.bytes)).some((part) => new TextDecoder().decode(part).includes('Secret'))).toBe(false);
  } finally { page.session.dispose(); server.destroy(); }
}, TIMEOUT);
