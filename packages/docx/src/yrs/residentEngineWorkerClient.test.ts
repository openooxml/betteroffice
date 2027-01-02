import { afterEach, beforeEach, describe, expect, spyOn, test } from 'bun:test';
import * as wasm from './wasm/index';
import type { YrsResidentWorkerSnapshot, YrsSelection } from './index';
import {
  RESIDENT_WORKER_SILENCE_MS,
  ResidentEngineWorkerClient,
  ResidentWorkerFailureError,
  DocxWorkerSaveUnavailableError,
  preloadResidentEngineWorker,
  retainPreloadedResidentEngineWorker,
  takePreloadedResidentEngineWorker,
  ResidentWorkerOutOfMemoryError,
  type ResidentEngineWorkerPort,
} from './residentEngineWorkerClient';
import type {
  DocxEngineWorkerHostModule,
  DocxEngineWorkerRequest,
  DocxEngineWorkerResponse,
} from './residentEngineWorkerProtocol';
import type { DocxCommandFrame, DocxCommandInitReply } from './residentCommandProtocol';
import { DocxSourceWorkerClient } from './residentSourceWorkerClient';
import { extractEmbeddedFontFaces, type EmbeddedFontFace } from '../utils/embeddedFonts';
import type { Document } from '../types/document';
import { wasmModuleMemories } from '../wasm/loadWasmAsset';
import { preloadDocxEngine } from './preloadDocxEngine';
import { engineKind } from '../wasm/engineEdit';
import { ENGINE_SILENCE_MS } from '@betteroffice/shared/office-session/engineLoad';

class FakeWorker implements ResidentEngineWorkerPort {
  static instances: FakeWorker[] = [];
  onmessage: ResidentEngineWorkerPort['onmessage'] = null;
  onerror: ResidentEngineWorkerPort['onerror'] = null;
  onmessageerror: ResidentEngineWorkerPort['onmessageerror'] = null;
  readonly posted: (DocxEngineWorkerRequest | DocxEngineWorkerHostModule)[] = [];
  readonly transfers: Transferable[][] = [];
  terminated = false;

  constructor(readonly url?: string | URL, readonly options?: WorkerOptions) {
    FakeWorker.instances.push(this);
  }

  postMessage(
    message: DocxEngineWorkerRequest | DocxEngineWorkerHostModule,
    transfer: Transferable[] = []
  ): void {
    this.posted.push(message);
    this.transfers.push(transfer);
  }

  terminate(): void {
    this.terminated = true;
  }

  reply(response: DocxEngineWorkerResponse): void {
    this.onmessage?.({ data: response } as MessageEvent<DocxEngineWorkerResponse>);
  }

  requestAt(index: number): DocxEngineWorkerRequest {
    const message = this.posted.at(index)!;
    if (!('id' in message)) throw new Error('Expected a worker request');
    return message;
  }

  lastId(): number {
    const requests = this.posted.filter((message): message is DocxEngineWorkerRequest =>
      'id' in message
    );
    return requests.at(-1)!.id;
  }
}

test('a custom port without addEventListener gets its font pack requests answered once', async () => {
  const port = new FakeWorker();
  let resolveReply!: () => void;
  const replied = new Promise<void>((resolve) => { resolveReply = resolve; });
  const post = spyOn(port, 'postMessage').mockImplementation(() => { resolveReply(); });
  const client = new ResidentEngineWorkerClient(port);
  try {
    const message = { protocol: 1, kind: 'font-pack-request', id: 'pack', pack: 'intl' };
    port.onmessage!({ data: message } as unknown as MessageEvent<DocxEngineWorkerResponse>);
    await replied;
    expect(post).toHaveBeenCalledTimes(1);
    expect(post).toHaveBeenCalledWith(expect.objectContaining({ kind: 'font-pack-reply', id: 'pack' }));
  } finally {
    client.destroy();
  }
});

test('font decoder RPC transfers exact copies and returns font and payload before open', async () => {
  const port = new FakeWorker();
  const client = new ResidentEngineWorkerClient(port);
  const source = new Uint8Array([99, 1, 2, 3, 99]);
  const result = client.fontRuntime.decoder(source.subarray(1, 4), {
    codec: 'woff2t+zstd', dict: source.subarray(2, 4), maxOutput: 1024,
  });
  const request = port.requestAt(0);
  expect(request.type).toBe('decodeFontFace');
  if (request.type !== 'decodeFontFace') throw new Error('Expected decode request');
  expect(new Uint8Array(request.bytes)).toEqual(new Uint8Array([1, 2, 3]));
  expect(new Uint8Array(request.dict!)).toEqual(new Uint8Array([2, 3]));
  expect(request.codec).toBe('woff2t+zstd');
  expect(request.maxOutput).toBe(1024);
  structuredClone(request, { transfer: port.transfers[0]! });
  expect(source.byteLength).toBe(5);
  const face = { font: new Uint8Array([0, 1, 0, 0]).buffer, payload: new Uint8Array([5, 6]).buffer };
  port.reply({ id: request.id, ok: true, decodedFontFace: face });
  expect(await result).toEqual(face);
  client.destroy();
});

test('font decoder RPC preserves worker error messages without retrying', async () => {
  const port = new FakeWorker();
  const client = new ResidentEngineWorkerClient(port);
  const result = client.decodeFontFace(new Uint8Array([1]), { codec: 'zstd' });
  const message = 'Font face is corrupt or uses a wrong dictionary';
  port.reply({ id: port.lastId(), ok: false, error: message, commandError: { name: 'Error', message } });
  await expect(result).rejects.toThrow(message);
  expect(port.posted).toHaveLength(1);
  client.destroy();
});

type Timer = { callback: () => void; ms: number };
const timers = new Map<number, Timer>();
let nextTimer = 1;
const realSetTimeout = globalThis.setTimeout;
const realClearTimeout = globalThis.clearTimeout;
const originalWorker = globalThis.Worker;
const editModule = new WebAssembly.Module(
  new Uint8Array([0x00, 0x61, 0x73, 0x6d, 0x01, 0x00, 0x00, 0x00])
);
let compileModule: ReturnType<typeof spyOn<typeof wasm, 'editWasmModule'>>;

beforeEach(() => {
  compileModule = spyOn(wasm, 'editWasmModule').mockResolvedValue(editModule);
  timers.clear();
  FakeWorker.instances = [];
  globalThis.setTimeout = ((callback: () => void, ms: number) => {
    const id = nextTimer++;
    timers.set(id, { callback, ms });
    return id;
  }) as unknown as typeof setTimeout;
  globalThis.clearTimeout = ((id: number) => {
    timers.delete(id);
  }) as unknown as typeof clearTimeout;
});

afterEach(() => {
  takePreloadedResidentEngineWorker()?.destroy();
  compileModule.mockRestore();
  globalThis.Worker = originalWorker;
  globalThis.setTimeout = realSetTimeout;
  globalThis.clearTimeout = realClearTimeout;
});

function expireTimers(): void {
  const armed = [...timers.values()];
  timers.clear();
  for (const { callback } of armed) callback();
}

function armedBudgets(): number[] {
  return [...timers.values()].map((timer) => timer.ms);
}

function advanceTimers(ms: number): void {
  for (const [id, timer] of [...timers]) {
    timer.ms -= ms;
    if (timer.ms <= 0) {
      timers.delete(id);
      timer.callback();
    }
  }
}

const snapshot: YrsResidentWorkerSnapshot = {
  clientId: 1,
  state: new Uint8Array([1]),
  selection: null,
  fonts: [],
  fontsRevision: 0,
  renderInputs: [],
  measureInputs: [],
  layoutInput: '',
  layoutWithRegions: false,
  layoutRevision: 1,
};

const selection: YrsSelection = {
  anchor: { story: 'body', paraId: 'p1', offset: 0 },
  head: { story: 'body', paraId: 'p1', offset: 0 },
};

function frameReply(id: number): Extract<DocxEngineWorkerResponse, { ok: true }> {
  return {
    id,
    ok: true,
    frame: new ArrayBuffer(0),
    caret: { frameEpoch: 0, caretRect: null },
    selection: null,
    layoutRevision: 1,
  };
}

function errorMessage(error: Error): string {
  return error.message;
}

function setup() {
  const worker = new FakeWorker();
  const client = new ResidentEngineWorkerClient(worker);
  return { worker, client };
}

test('font environment commands leave the caller\'s face bytes attached', async () => {
  const { worker, client } = setup();
  const data = new Uint8Array([1, 2, 3]);
  const pending = client.edit({ session: 'room', incarnation: 1, seq: 1, basis: { epoch: 1, version: 0 },
    kind: 'setFontEnvironment', payload: { faces: [{ family: 'Calibri', data }], chains: {}, families: ['Calibri'] } });
  const request = worker.requestAt(0);
  structuredClone(request, { transfer: worker.transfers[0]! });
  worker.reply({ id: request.id, ok: false, error: 'test complete' });
  await expect(pending).rejects.toThrow('test complete');
  expect(worker.transfers[0]).toEqual([]);
  expect(data).toEqual(new Uint8Array([1, 2, 3]));
});

test('remote command updates transfer an owned buffer and preserve caller bytes', async () => {
  const { worker, client } = setup();
  const update = new Uint8Array([1, 2, 3]).buffer;
  const pending = client.edit({ session: 'room', incarnation: 1, seq: 1, basis: { epoch: 1, version: 0 },
    kind: 'applyRemoteUpdate', payload: { update } });
  const request = worker.requestAt(0);
  expect(request.type).toBe('edit');
  if (request.type !== 'edit' || request.command.kind !== 'applyRemoteUpdate' || !('update' in request.command.payload)) throw new Error('Expected remote edit');
  const owned = request.command.payload.update;
  const transfers = worker.transfers[0]!;
  const received = structuredClone(request, { transfer: transfers });
  worker.reply({ id: request.id, ok: false, error: 'test complete' });
  await expect(pending).rejects.toThrow('test complete');
  expect(transfers).toEqual([owned]);
  expect(owned.byteLength).toBe(0);
  expect(new Uint8Array(update)).toEqual(new Uint8Array([1, 2, 3]));
  expect(received).toMatchObject({ command: { payload: { update } } });
  client.destroy();
});

for (const input of ['view', 'buffer', 'shared'] as const) {
  test(`source joins transfer an owned initial update without detaching a caller ${input}`, async () => {
    const worker = new FakeWorker();
    const client = new DocxSourceWorkerClient(worker);
    const bytes = new Uint8Array([1, 2]);
    const backing = input === 'buffer' ? Buffer.from([9, 3, 4, 9]) : input === 'shared'
      ? new Uint8Array(new SharedArrayBuffer(4)) : new Uint8Array(4);
    backing.set([9, 3, 4, 9]);
    const initialUpdate = backing.subarray(1, 3);
    const pending = client.openSource({ bytes, collaboration: { clientId: 1, initialUpdate } });
    const request = worker.requestAt(0);
    if (request.type !== 'openSource') throw new Error('Expected source open');
    const owned = request.source.collaboration!.initialUpdate!;
    const transfers = worker.transfers[0]!;
    const received = structuredClone(request, { transfer: transfers });
    worker.reply({ id: request.id, ok: false, error: 'test complete' });
    await expect(pending).rejects.toThrow('test complete');
    expect(transfers).toContain(owned.buffer);
    expect(owned.byteLength).toBe(0);
    expect([...backing]).toEqual([9, 3, 4, 9]);
    expect(bytes).toEqual(new Uint8Array([1, 2]));
    expect(received).toMatchObject({ source: { collaboration: { initialUpdate: new Uint8Array([3, 4]) } } });
    client.destroy();
  });
}

test.each(['whole', 'cut'] as const)('retains worker embedded faces after a %s open without loading host wasm', async kind => {
  const worker = new FakeWorker();
  const client = new DocxSourceWorkerClient(worker);
  const document: Document = { package: { document: { content: [] }, fontTable: { fonts: [{
    name: 'Embedded Serif', embedRegular: { relId: 'face' },
  }] } } };
  const faces: EmbeddedFontFace[] = [{ family: 'Embedded Serif', weight: 'normal', style: 'normal',
    data: Uint8Array.of(1, 2, 3).buffer, subsetted: true }];
  const memories = wasmModuleMemories();
  try {
    const pending = kind === 'cut'
      ? client.openSourceCut({ bytes: Uint8Array.of(1), cut: { blocks: 1 } })
      : client.openSource({ bytes: Uint8Array.of(1) });
    worker.reply({ id: worker.lastId(), ok: true, sourceDocument: document, embeddedFontFaces: faces,
      stateVector: new ArrayBuffer(0) });
    const opened = await pending;
    const metadata = opened && 'document' in opened ? opened.document : opened;
    expect(metadata).toBeDefined();
    expect(await extractEmbeddedFontFaces(metadata!)).toEqual(faces);
    expect(await extractEmbeddedFontFaces(metadata!)).toEqual(faces);
    expect(wasmModuleMemories()).toEqual(memories);
  } finally {
    client.destroy();
  }
});

function stagedFrame(revision: number, closed: string[]): DocxCommandFrame {
  const bitmap = { close() { closed.push('page'); } } as ImageBitmap;
  const background = { close() { closed.push('background'); } } as ImageBitmap;
  return { revision, coversThroughSeq: 0, payload: {
    frame: new ArrayBuffer(0), layoutRevision: 1, caret: { frameEpoch: revision, caretRect: null },
    stagedPresentation: { frameEpoch: revision, pages: [{ page: { pageId: '1', pageIndex: 0 },
      frameEpoch: revision, bitmap, backgrounds: [
        { id: 'page', rect: { x: 0, y: 0, width: 1, height: 1 }, bitmap },
        { id: 'background', rect: { x: 0, y: 0, width: 1, height: 1 }, bitmap: background },
      ] }] },
  } };
}

test.each(['session', 'incarnation', 'epoch', 'fenced', 'replaced'] as const)(
  'delayed command frames from a %s generation do not change client state', async (kind) => {
    const { worker, client } = setup();
    const identity = { session: 'delayed-frame', incarnation: 1, epoch: 7 };
    const initial: DocxCommandInitReply = {
      ...identity, version: 0, throughSeq: 0, outcomes: [], selection: null,
      editState: {
        readOnly: false, toolbar: null, effectiveFormatting: null, storedMarks: null,
        canUndo: false, canRedo: false, hyperlink: null, tableContext: null,
      },
      frame: {
        coversThroughSeq: 0, revision: 1,
        payload: { frame: new ArrayBuffer(0), caret: { frameEpoch: 1, caretRect: null }, layoutRevision: 1 },
      },
    };
    const frames: DocxCommandFrame[] = [];
    client.onFrame((frame) => { frames.push(frame); });
    try {
      const initialized = client.commandInit({
        ...identity, readOnly: false, fonts: [], layoutInput: '', layoutWithRegions: false,
        layoutRevision: 1, extras: '{}',
      });
      worker.reply({ id: worker.lastId(), ok: true, commandInitial: initial });
      await initialized;
      const built = client.buildPages([1], 1);
      const settled = built.then(() => undefined, (error: unknown) => error);
      const id = worker.lastId();
      let replacement: ReturnType<typeof client.bootstrap> | undefined;
      if (kind === 'fenced' || kind === 'replaced') {
        replacement = client.bootstrap(snapshot, '{}');
        expect(await settled).toMatchObject({ code: 'disposed' });
        if (kind === 'replaced') {
          worker.reply({ ...frameReply(worker.lastId()), caret: { frameEpoch: 2, caretRect: null },
            layoutRevision: 2, commandInitial: { ...initial, epoch: 8,
              frame: { ...initial.frame, revision: 2, payload: { ...initial.frame.payload,
                caret: { frameEpoch: 2, caretRect: null }, layoutRevision: 2 } } } });
          await replacement;
        }
      }
      const before = {
        frame: client.answeredFrame(), layout: client.layoutRevision(), memory: client.memory(),
        vector: client.remoteStateVector(), ready: client.isReady(), sequence: client.stateSequence(),
      };
      const closed: string[] = [];
      const staged = stagedFrame(99, closed);
      const frame: DocxCommandFrame = {
        ...staged,
        coversThroughSeq: 0, revision: 99, baseRevision: 1,
        payload: { ...staged.payload, frame: new ArrayBuffer(8), layoutRevision: 99 },
      };
      await Promise.resolve();
      worker.reply({ ...frameReply(id), ...frame.payload, selection,
        memory: [{ label: 'rejected', bufferBytes: 1, liveBytes: 1, peakBytes: 1, failedAllocationBytes: 0 }],
        stateVector: new Uint8Array([99]).buffer,
        commandFrame: { ...identity,
          ...(kind === 'session' ? { session: 'other' } : {}),
          ...(kind === 'incarnation' ? { incarnation: 2 } : {}),
          ...(kind === 'epoch' ? { epoch: 6 } : {}), frame },
      });
      expect(await settled).toMatchObject({ code: 'disposed' });
      expect(frames).toEqual([]);
      expect(closed).toEqual(['page', 'background']);
      expect({
        frame: client.answeredFrame(), layout: client.layoutRevision(), memory: client.memory(),
        vector: client.remoteStateVector(), ready: client.isReady(), sequence: client.stateSequence(),
      }).toEqual(before);
      expect(client.hasFailed()).toBe(false);
      if (kind === 'fenced') {
        worker.reply({ ...frameReply(worker.lastId()), commandInitial: { ...initial, epoch: 8 } });
        await replacement;
      }
    } finally {
      client.destroy();
    }
  }
);

test.each(['malformed-frame', 'malformed-initial', 'malformed-ack', 'orphan-initial', 'orphan-ack',
  'unobserved-frame', 'terminal-frame', 'superseded-initial'] as const)(
  'd2c_client_discards_staged_bitmaps_on_%s', async (kind) => {
    const { worker, client } = setup();
    const identity = { session: 'discard', incarnation: 1, epoch: 7 };
    const init = { ...identity, readOnly: false, fonts: [], layoutInput: '', layoutWithRegions: false,
      layoutRevision: 1, extras: '{}' };
    const initial: DocxCommandInitReply = {
      ...identity, version: 0, throughSeq: 0, outcomes: [], selection: null,
      editState: { readOnly: false, toolbar: null, effectiveFormatting: null, storedMarks: null,
        canUndo: false, canRedo: false, hyperlink: null, tableContext: null },
      frame: { revision: 1, coversThroughSeq: 0, payload: {
        frame: new ArrayBuffer(0), layoutRevision: 1, caret: { frameEpoch: 1, caretRect: null },
      } },
    };
    const closed: string[] = [];
    const frame = stagedFrame(kind === 'malformed-frame' ? NaN : 2, closed);
    try {
      const opened = client.commandInit(init);
      worker.reply({ id: worker.lastId(), ok: true, commandInitial: initial });
      await opened;
      if (kind === 'superseded-initial') {
        const pending = client.commandInit(init);
        const settled = pending.then(() => undefined, (error: unknown) => error);
        worker.reply({ id: worker.lastId(), ok: true, commandInitial: { ...initial, frame } });
        const replacement = client.bootstrap(snapshot, '{}');
        worker.reply({ ...frameReply(worker.lastId()), commandInitial: { ...initial, epoch: 8 } });
        expect(await settled).toMatchObject({ code: 'disposed' });
        await replacement;
      } else if (kind === 'malformed-initial' || kind === 'malformed-ack' || kind === 'malformed-frame') {
        const pending = kind === 'malformed-initial' ? client.commandInit(init)
          : kind === 'malformed-ack' ? client.requestFullFrame() : client.buildPages([0], 1);
        const settled = pending.then(() => undefined, (error: unknown) => error);
        worker.reply({ id: worker.lastId(), ok: true,
          ...(kind === 'malformed-frame' ? { commandFrame: { ...identity, frame } }
            : kind === 'malformed-initial' ? { commandInitial: { ...initial, version: NaN, frame } }
            : { commandAck: { ...initial, version: NaN, frame } }),
        });
        expect(await settled).toBeInstanceOf(Error);
      } else {
        if (kind === 'terminal-frame') client.destroy();
        worker.reply({ id: 999, ok: true,
          ...(kind === 'orphan-initial' ? { commandInitial: { ...initial, frame } }
            : kind === 'orphan-ack' ? { commandAck: { ...initial, frame } }
            : { commandFrame: { ...identity, frame } }),
        });
      }
      expect(closed).toEqual(['page', 'background']);
    } finally {
      client.destroy();
    }
  }
);

test.each(['initial', 'ack', 'frame'] as const)('d2c_client_retains_delivered_%s_bitmaps', async (kind) => {
  const { worker, client } = setup();
  const identity = { session: 'retained', incarnation: 1, epoch: 7 };
  const closed: string[] = [];
  const initial: DocxCommandInitReply = { ...identity, version: 0, throughSeq: 0, outcomes: [],
    selection: null, editState: { readOnly: false, toolbar: null, effectiveFormatting: null,
      storedMarks: null, canUndo: false, canRedo: false, hyperlink: null, tableContext: null },
    frame: stagedFrame(1, kind === 'initial' ? closed : []),
  };
  try {
    const initialized = client.commandInit({ ...identity, readOnly: false, fonts: [], layoutInput: '',
      layoutWithRegions: false, layoutRevision: 1, extras: '{}' });
    worker.reply({ id: worker.lastId(), ok: true, commandInitial: initial });
    expect(await initialized).toBe(initial);
    if (kind === 'ack') {
      const pending = client.requestFullFrame();
      const frame = stagedFrame(2, closed);
      worker.reply({ id: worker.lastId(), ok: true, commandAck: { ...initial, frame } });
      expect((await pending).frame).toBe(frame);
    }
    if (kind === 'frame') {
      const frames: DocxCommandFrame[] = [];
      client.onFrame((frame) => { frames.push(frame); });
      const frame = stagedFrame(2, closed);
      worker.reply({ id: 999, ok: true, commandFrame: { ...identity, frame } });
      expect(frames).toEqual([frame]);
    }
    expect(closed).toEqual([]);
  } finally {
    client.destroy();
  }
});

async function peerResponse<T>(promise: Promise<T>): Promise<T> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  try {
    return await Promise.race([
      promise,
      new Promise<never>((_, reject) => {
        timer = realSetTimeout(() => reject(new Error('No peer snapshot response')), 1000);
      }),
    ]);
  } finally {
    realClearTimeout(timer);
  }
}

test.each(['snapshot', 'handover'] as const)('the client carries peer metadata in a single %s request', async (kind) => {
  const { worker, client } = setup();
  const pending = kind === 'snapshot' ? client.encodeVersionedState(true) : client.handOver(true);
  expect(worker.requestAt(0)).toEqual({ id: worker.lastId(), type: 'encodeState', peerMetadata: true });
  const state = new Uint8Array([7]).buffer;
  const metadata = new Uint8Array([8]).buffer;
  const proposals = { previewVersion: 0, entries: [] };
  worker.reply({ id: worker.lastId(), ok: true, state, peerMetadata: metadata, version: 'v7', proposals });
  expect(await peerResponse(pending)).toEqual({
    state: new Uint8Array(state), metadata: new Uint8Array(metadata), metadataReason: undefined,
    version: 'v7', ...(kind === 'handover' ? { proposals } : {}),
  });
  expect(client.hasFailed()).toBe(false);
});

test.each([undefined, 'unopened: No peer source'])('a legacy or rejecting worker returns state with metadata absent (%s)', async (reason) => {
  const { worker, client } = setup();
  const pending = client.encodeVersionedState(true);
  worker.reply({
    id: worker.lastId(), ok: true, state: new Uint8Array([7]).buffer,
    version: 'v7', peerMetadataReason: reason,
  });
  expect(await peerResponse(pending)).toEqual({
    state: new Uint8Array([7]), version: 'v7', metadata: undefined,
    metadataReason: reason ?? 'missing-capability: Worker omitted peer metadata',
  });
  expect(client.hasFailed()).toBe(false);
});

test.each(['state', 'versioned', 'handover'] as const)('state-only %s callers retain their request and return shape', async (kind) => {
  const { worker, client } = setup();
  const pending = kind === 'state' ? client.encodeState()
    : kind === 'versioned' ? client.encodeVersionedState() : client.handOver();
  expect(worker.requestAt(0)).toEqual({ id: worker.lastId(), type: 'encodeState' });
  const state = new Uint8Array([7]).buffer;
  const proposals = { previewVersion: 0, entries: [] };
  worker.reply({ id: worker.lastId(), ok: true, state, version: 'v7', proposals });
  expect(await peerResponse<unknown>(pending)).toEqual(kind === 'state' ? new Uint8Array(state) : {
    state: new Uint8Array(state), version: 'v7', ...(kind === 'handover' ? { proposals } : {}),
  });
});

test('save posts comments and optional host metadata and returns the saved buffer and its updates', async () => {
  const { worker, client } = setup();
  const host = { package: { document: { content: [] } } };
  const pending = client.save({ comments: [], host });
  expect(worker.requestAt(0)).toEqual({ id: worker.lastId(), type: 'save', comments: [], host });
  expect(worker.transfers[0]).toEqual([]);
  const saved = new ArrayBuffer(4);
  const stateVector = new Uint8Array([3, 1]).buffer;
  worker.reply({
    id: worker.lastId(), ok: true, saved, updates: [new Uint8Array([9]).buffer], stateVector,
    version: 'saved',
  });
  const result = await pending;
  expect(result.bytes).toBe(saved);
  expect(result.updates.map((update) => [...update])).toEqual([[9]]);
  expect(result.version).toBe('saved');
  expect([...client.remoteStateVector()!]).toEqual([3, 1]);
  const withoutHost = client.save({ comments: [] });
  expect(worker.requestAt(1)).toEqual({ id: worker.lastId(), type: 'save', comments: [] });
  worker.reply({ id: worker.lastId(), ok: true, saved, updates: [], version: 'saved' });
  await withoutHost;
  client.destroy();
});

test('save copies peer stories and state vector and omits them when absent', async () => {
  const { worker, client } = setup();
  const stateVector = new Uint8Array([1, 2, 3]);
  const stories = ['hf:rIdH1'];
  const pending = client.save({ comments: [], stateVector, stories });
  const request = worker.requestAt(0);
  expect(request).toEqual({ id: worker.lastId(), type: 'save', comments: [], stateVector, stories });
  if (request.type !== 'save') throw new Error('Expected a save request');
  expect(request.stateVector).not.toBe(stateVector);
  expect(request.stateVector!.buffer).not.toBe(stateVector.buffer);
  expect(request.stories).not.toBe(stories);
  const saved = new ArrayBuffer(4);
  worker.reply({ id: worker.lastId(), ok: true, saved, updates: [], version: 'saved' });
  await pending;
  const withoutVector = client.save({ comments: [] });
  expect(worker.requestAt(1)).toEqual({ id: worker.lastId(), type: 'save', comments: [] });
  worker.reply({ id: worker.lastId(), ok: true, saved, updates: [], version: 'saved' });
  await withoutVector;
  const empty = client.save({ comments: [], stories: [] });
  expect(worker.requestAt(2)).toEqual({ id: worker.lastId(), type: 'save', comments: [], stories: [] });
  worker.reply({ id: worker.lastId(), ok: true, saved, updates: [], version: 'saved' });
  await empty;
  client.destroy();
});

test('syncUpdate copies and acknowledges the peer diff, vector and worker repairs', async () => {
  const { worker, client } = setup();
  const update = new Uint8Array([7, 8]);
  const stateVector = new Uint8Array([1, 2]);
  client.invalidate(new Uint8Array([6]), null);
  const pending = client.syncUpdate(update, stateVector);
  client.invalidate(new Uint8Array([9]), null);
  const request = worker.requestAt(1);
  expect(worker.posted.map((message) => message.type)).toEqual(['applyUpdate', 'syncUpdate', 'applyUpdate']);
  expect(request).toMatchObject({ type: 'syncUpdate', update, stateVector });
  if (request.type !== 'syncUpdate') throw new Error('Expected syncUpdate');
  expect(request.update).not.toBe(update);
  expect(request.stateVector).not.toBe(stateVector);
  expect(worker.transfers[1]).toEqual([request.update.buffer, request.stateVector.buffer]);
  worker.reply({ id: request.id, ok: true, version: 'worker-v', stateVector: new Uint8Array([3]).buffer, repair: new Uint8Array([4]).buffer });
  expect(await pending).toEqual({ version: 'worker-v', stateVector: new Uint8Array([3]), repair: new Uint8Array([4]) });
  expect(client.remoteStateVector()).toEqual(new Uint8Array([3]));
  client.destroy();
});

test('syncUpdate sends an empty update even when the peer state vector is unchanged', async () => {
  const { worker, client } = setup();
  const vector = new Uint8Array([1, 2]);
  for (let i = 0; i < 2; i += 1) {
    const pending = client.syncUpdate(new Uint8Array(), vector);
    expect(worker.requestAt(i)).toMatchObject({ type: 'syncUpdate', update: new Uint8Array(), stateVector: vector });
    worker.reply({ id: worker.lastId(), ok: true, version: `v${i}`, stateVector: vector.slice().buffer, repair: null });
    expect((await pending).repair).toBeNull();
  }
  client.destroy();
});

test('syncUpdate rejects incomplete acknowledgments', async () => {
  const { worker, client } = setup();
  for (const fields of [
    { stateVector: new ArrayBuffer(0), repair: null },
    { version: 'v', repair: null },
    { version: 'v', stateVector: new ArrayBuffer(0) },
  ]) {
    const pending = client.syncUpdate(new Uint8Array(), new Uint8Array());
    worker.reply({ id: worker.lastId(), ok: true, ...fields });
    await expect(pending).rejects.toBeInstanceOf(ResidentWorkerFailureError);
  }
  client.destroy();
});

test('an empty syncUpdate preserves readiness of the retained worker frame', async () => {
  const { worker, client } = setup();
  const bootstrapped = client.bootstrap(snapshot, '');
  worker.reply(frameReply(worker.lastId()));
  await bootstrapped;
  expect(client.isReady()).toBe(true);
  const acknowledged = client.syncUpdate(new Uint8Array([0, 0]), new Uint8Array([0]));
  worker.reply({ id: worker.lastId(), ok: true, version: 'v', stateVector: new Uint8Array([0]).buffer, repair: null });
  await acknowledged;
  expect(client.isReady()).toBe(true);
  client.destroy();
});

test('syncUpdate rejects worker crashes and out-of-memory traps', async () => {
  const first = setup();
  const crashed = first.client.syncUpdate(new Uint8Array(), new Uint8Array());
  first.worker.onerror?.({ message: 'crash' } as ErrorEvent);
  await expect(crashed).rejects.toBeInstanceOf(ResidentWorkerFailureError);
  expect(first.worker.terminated).toBe(true);
  const second = setup();
  const trapped = second.client.syncUpdate(new Uint8Array(), new Uint8Array());
  second.worker.reply({ id: second.worker.lastId(), ok: false, error: 'out of memory', terminal: true, outOfMemory: true });
  await expect(trapped).rejects.toBeInstanceOf(ResidentWorkerOutOfMemoryError);
});

test('save rejects a missing or malformed saved buffer', async () => {
  const { worker, client } = setup();
  for (const reply of [
    { updates: [], version: 'v' },
    { saved: new Uint8Array(4), updates: [], version: 'v' },
    { saved: new ArrayBuffer(4), version: 'v' },
    { saved: new ArrayBuffer(4), updates: [] },
  ]) {
    const pending = client.save({ comments: [] });
    worker.reply({ id: worker.lastId(), ok: true, ...reply } as DocxEngineWorkerResponse);
    await expect(pending).rejects.toBeInstanceOf(ResidentWorkerFailureError);
  }
  client.destroy();
});

test('an unavailable save is a recoverable save failure', async () => {
  const { worker, client } = setup();
  const pending = client.save({ comments: [] });
  worker.reply({
    id: worker.lastId(), ok: false,
    error: 'Document worker is still opening', code: 'save-unavailable',
  });
  await expect(pending).rejects.toBeInstanceOf(DocxWorkerSaveUnavailableError);
  await expect(pending).rejects.toBeInstanceOf(ResidentWorkerFailureError);
  expect(client.hasFailed()).toBe(false);
  const retry = client.save({ comments: [] });
  const saved = new ArrayBuffer(4);
  worker.reply({ id: worker.lastId(), ok: true, saved, updates: [], version: 'v' });
  expect((await retry).bytes).toBe(saved);
  client.destroy();
});

test('a font base mismatch forgets optimistic revisions, including queued snapshots', async () => {
  const { worker, client } = setup();
  const bootstrap = client.bootstrap({ ...snapshot, fontsRevision: 1 }, '');
  worker.reply(frameReply(worker.lastId()));
  await bootstrap;
  const first = client.sync({ ...snapshot, fontsRevision: 2, fontsBaseRevision: 1 }, '', 0);
  const firstId = worker.lastId();
  const queued = client.sync({ ...snapshot, fontsRevision: 3, fontsBaseRevision: 2 }, '', 0);
  const queuedId = worker.lastId();
  expect(client.syncedFontsRevision()).toBe(3);
  worker.reply({ id: firstId, ok: false, error: 'Document worker font base revision mismatch' });
  await expect(first).rejects.toThrow('font base revision mismatch');
  expect(client.syncedFontsRevision()).toBeNull();
  worker.reply(frameReply(queuedId));
  await queued;
  expect(client.syncedFontsRevision()).toBeNull();
  const full = client.sync({ ...snapshot, fontsRevision: 3 }, '', 0);
  worker.reply(frameReply(worker.lastId()));
  await full;
  expect(client.syncedFontsRevision()).toBe(3);
  client.destroy();
});

test('frame results preserve the document version and preview provenance', async () => {
  const { worker, client } = setup();
  const pending = client.bootstrap(snapshot, '');
  worker.reply({ ...frameReply(worker.lastId()), documentVersion: 'preview', documentPreview: true });
  expect(await pending).toMatchObject({ documentVersion: 'preview', documentPreview: true });
  client.destroy();
});

test('a pending proposal keeps every page build waiting, a pending read only background builds', async () => {
  const { worker, client } = setup();
  const bootstrap = client.bootstrap(snapshot, '');
  worker.reply(frameReply(worker.lastId()));
  await bootstrap;
  const proposal = client.proposal({ kind: 'snapshot' });
  expect(client.frameRequestPending()).toBe(true);
  expect(client.frameRequestPending(false)).toBe(true);
  worker.reply({ id: worker.lastId(), ok: false, error: 'proposal failed' });
  await expect(proposal).rejects.toThrow('proposal failed');
  expect(client.frameRequestPending()).toBe(false);
  const read = client.documentRead({ kind: 'navigationTarget', story: 'body', paraId: 'p1' });
  expect(client.frameRequestPending()).toBe(true);
  expect(client.frameRequestPending(false)).toBe(false);
  worker.reply({ id: worker.lastId(), ok: true, read: { version: 'v1', value: 'missing-target' } });
  expect(await read).toEqual({ version: 'v1', value: 'missing-target' });
  expect(client.frameRequestPending()).toBe(false);
  client.destroy();
});

test('a version-checked read reports a superseded answer apart from a read value', async () => {
  const { worker, client } = setup();
  const read = () => client.documentReadAt({ kind: 'navigationTarget', story: 'body', paraId: 'p1' }, 'v1');
  const current = read();
  expect(worker.posted.at(-1)).toMatchObject({ type: 'documentRead', expectVersion: 'v1' });
  worker.reply({ id: worker.lastId(), ok: true, read: { version: 'v1', value: 'missing-target' } });
  expect(await current).toEqual({ status: 'ok', version: 'v1', value: 'missing-target' });
  const stale = read();
  worker.reply({ id: worker.lastId(), ok: true, superseded: true });
  expect(await stale).toEqual({ status: 'superseded' });
  expect(client.hasFailed()).toBe(false);
  client.destroy();
});

test('a superseded background build completes without failing the worker', async () => {
  const { worker, client } = setup();
  const pending = client.buildPages([5, 6, 7, 8, 9], 1, false, true);
  expect(worker.posted.at(-1)).toMatchObject({ type: 'buildPages', background: true });
  worker.reply({ id: worker.lastId(), ok: true, pageBuildSuperseded: true });
  expect(await pending).toBeNull();
  expect(client.hasFailed()).toBe(false);
  expect(worker.terminated).toBe(false);
  client.destroy();
});

test('sliced page replies preserve the ordered frames for idle adoption', async () => {
  const { worker, client } = setup();
  const pending = client.buildPages([5, 6, 7, 8, 9], 1, false, true);
  const first = Uint8Array.of(1).buffer;
  const last = Uint8Array.of(2).buffer;
  const reply = frameReply(worker.lastId());
  worker.reply({ ...reply, ok: true, frame: last, pageFrames: [first, last] });
  expect((await pending)?.pageFrames).toEqual([Uint8Array.of(1), Uint8Array.of(2)]);
  client.destroy();
});

test('identical font requirement reads share one request until another request is posted', async () => {
  const { worker, client } = setup();
  const first = client.fontRequirements('{"a":1}');
  const second = client.fontRequirements('{"a":1}');
  const other = client.fontRequirements('{"b":2}');
  const afterOther = client.fontRequirements('{"a":1}');
  client.eraseCaret();
  const afterPost = client.fontRequirements('{"a":1}');
  const reads = worker.posted.flatMap((request) =>
    request.type === 'fontRequirements' ? [request] : []
  );
  expect(reads.map(({ layoutInput }) => layoutInput)).toEqual(['{"a":1}', '{"b":2}', '{"a":1}', '{"a":1}']);
  for (const [index, { id }] of reads.entries()) {
    worker.reply({ id, ok: true, requirementsJson: `[${index}]` });
  }
  expect(await Promise.all([first, second, other, afterOther, afterPost])).toEqual([
    '[0]', '[0]', '[1]', '[2]', '[3]',
  ]);
  const settled = client.fontRequirements('{"a":1}');
  expect(worker.posted.at(-1)).toMatchObject({ type: 'fontRequirements', layoutInput: '{"a":1}' });
  worker.reply({ id: worker.lastId(), ok: true, requirementsJson: '[4]' });
  expect(await settled).toBe('[4]');
});

test('a shared font requirement read rejects every caller when the worker fails', async () => {
  const { worker, client } = setup();
  const first = client.fontRequirements('{}');
  const second = client.fontRequirements('{}');
  expect(worker.posted).toHaveLength(1);
  worker.reply({ id: worker.lastId(), ok: false, error: 'boom' });
  await expect(first).rejects.toThrow('boom');
  await expect(second).rejects.toThrow('boom');
});

test('release requests carry page identities and return a frame', async () => {
  const { worker, client } = setup();
  const pages = [{ index: 8, pageId: '9007199254740993' }];
  const released = client.releasePages(pages, 42, true);
  expect(worker.posted.at(-1)).toEqual({
    id: worker.lastId(),
    type: 'releasePages',
    pages,
    expectedFrameEpoch: 42,
    paintCaret: true,
  });
  expect(client.frameRequestPending()).toBe(true);
  worker.reply(frameReply(worker.lastId()));
  expect(await released).toMatchObject({ frame: new Uint8Array(), selection: null });
  expect(client.frameRequestPending()).toBe(false);
});

test('superseded release replies need no frame and leave the client usable', async () => {
  const { worker, client } = setup();
  const released = client.releasePages([{ index: 2, pageId: '3' }], 7);
  expect(worker.posted.at(-1)).toMatchObject({ type: 'releasePages', paintCaret: false });
  worker.reply({ id: worker.lastId(), ok: true, superseded: true });
  expect(await released).toEqual({ superseded: true });
  expect(client.frameRequestPending()).toBe(false);
  const built = client.buildPages([2], 7);
  worker.reply(frameReply(worker.lastId()));
  expect(await built).toHaveProperty('frame');
});

test('frame and edit requests carry the current display window and retention flag', async () => {
  const { worker, client } = setup();
  client.setRetainBuiltPages(true);
  const bootstrap = client.bootstrap(snapshot, '', { displayWindow: [0, 5] });
  expect(worker.posted.at(-1)).toMatchObject({
    type: 'bootstrap',
    displayWindow: [0, 5],
    retainBuiltPages: true,
  });
  worker.reply(frameReply(worker.lastId()));
  await bootstrap;

  const sync = client.sync(snapshot, '', 0, false, { displayWindow: [1, 6] });
  expect(worker.posted.at(-1)).toMatchObject({
    type: 'sync',
    displayWindow: [1, 6],
    retainBuiltPages: true,
  });
  worker.reply(frameReply(worker.lastId()));
  await sync;

  const frame = client.buildFrame('', 0, false, [8, 11]);
  expect(worker.posted.at(-1)).toMatchObject({
    type: 'buildFrame',
    displayWindow: [8, 11],
    retainBuiltPages: true,
  });
  worker.reply(frameReply(worker.lastId()));
  await frame;

  const input = client.applyInput('a', selection, 0, false, false, [9, 12]);
  expect(worker.posted.at(-1)).toMatchObject({
    type: 'applyInput',
    displayWindow: [9, 12],
    retainBuiltPages: true,
  });
  worker.reply(frameReply(worker.lastId()));
  expect(await input).toMatchObject({ applied: true });

  const deletion = client.applyDelete('backward', selection, 0, false, false, 1, [10, 13]);
  expect(worker.posted.at(-1)).toMatchObject({
    type: 'applyDelete',
    displayWindow: [10, 13],
    retainBuiltPages: true,
  });
  worker.reply(frameReply(worker.lastId()));
  expect(await deletion).toMatchObject({ applied: true });

  client.setRetainBuiltPages(false);
  const released = client.buildFrame('', 0, false, [10, 13]);
  expect(worker.posted.at(-1)).not.toHaveProperty('retainBuiltPages');
  worker.reply(frameReply(worker.lastId()));
  await released;

  client.setRetainBuiltPages(true);
  const unwindowed = client.buildFrame('', 0);
  expect(worker.posted.at(-1)).not.toHaveProperty('retainBuiltPages');
  worker.reply(frameReply(worker.lastId()));
  await unwindowed;
});

test('default windowed requests omit the retention flag', async () => {
  const { worker, client } = setup();
  const requests = [
    () => client.bootstrap(snapshot, '', { displayWindow: [0, 5] }),
    () => client.sync(snapshot, '', 0, false, { displayWindow: [0, 5] }),
    () => client.buildFrame('', 0, false, [0, 5]),
    () => client.applyInput('a', selection, 0, false, false, [0, 5]),
    () => client.applyDelete('backward', selection, 0, false, false, 1, [0, 5]),
  ];
  for (const request of requests) {
    const pending = request();
    expect(worker.posted.at(-1)).toHaveProperty('displayWindow', [0, 5]);
    expect(worker.posted.at(-1)).not.toHaveProperty('retainBuiltPages');
    worker.reply(frameReply(worker.lastId()));
    await pending;
  }
});

describe('warmup', () => {
  test('engine preload warms only the worker', async () => {
    globalThis.Worker = FakeWorker as unknown as typeof Worker;
    const hostPreload = spyOn(wasm, 'preloadEditWasm').mockRejectedValue(new Error('Unexpected host preload'));
    try {
      const warming = preloadDocxEngine();
      const worker = FakeWorker.instances[0]!;
      worker.reply({ id: worker.lastId(), ok: true });
      await warming;
      expect(worker.posted).toEqual([{ id: 1, type: 'warm' }]);
      expect(compileModule).not.toHaveBeenCalled();
      expect(hostPreload).not.toHaveBeenCalled();
    } finally {
      hostPreload.mockRestore();
    }
  });

  test('source warmup loads the engine in the worker without compiling it on the host', async () => {
    const worker = new FakeWorker();
    const client = new DocxSourceWorkerClient(worker);
    try {
      const warm = client.prewarm();
      expect(worker.posted).toEqual([{ id: 1, type: 'warm' }]);
      expect(compileModule).not.toHaveBeenCalled();
      worker.reply({ id: worker.lastId(), ok: true });
      await warm;
      expect(compileModule).not.toHaveBeenCalled();
    } finally {
      client.destroy();
    }
  });

  test.skipIf(engineKind === 'native')('waits for warm without marking a session ready or bootstrapped', async () => {
    const { worker, client } = setup();
    const warm = client.warm(true);
    expect(worker.posted).toEqual([{ id: 1, type: 'warm', hostModule: true }]);
    expect(client.isReady()).toBe(false);
    expect(client.bootstrapSent()).toBe(false);
    worker.reply({ id: worker.lastId(), ok: true });
    await warm;
    expect(worker.posted).toEqual([
      { id: 1, type: 'warm', hostModule: true },
      { type: 'editModule', module: editModule },
    ]);
    expect(client.isReady()).toBe(false);
    expect(client.remoteStateVector()).toBeNull();
    const bootstrap = client.bootstrap(snapshot, '');
    worker.reply(frameReply(worker.lastId()));
    await bootstrap;
    expect(client.isReady()).toBe(true);
  });

  test('a rejected warm leaves bootstrap usable', async () => {
    const { worker, client } = setup();
    const warm = client.warm(true);
    worker.reply({ id: worker.lastId(), ok: false, error: 'init failed' });
    await expect(warm).rejects.toThrow('init failed');
    const bootstrap = client.bootstrap(snapshot, '');
    worker.reply(frameReply(worker.lastId()));
    await bootstrap;
    expect(worker.terminated).toBe(false);
    expect(client.isReady()).toBe(true);
  });

  test.skipIf(engineKind === 'native')('posts the compiled module after warm without adding a request or watchdog', async () => {
    let resolve!: (module: WebAssembly.Module) => void;
    compileModule.mockReturnValue(
      new Promise((settle) => {
        resolve = settle;
      })
    );
    const { worker, client } = setup();
    const warm = client.warm(true);
    expect(compileModule).toHaveBeenCalledTimes(1);
    expect(worker.posted).toEqual([{ id: 1, type: 'warm', hostModule: true }]);
    const watchdogs = [...timers.keys()];
    resolve(editModule);
    await Promise.resolve();
    expect(worker.posted).toEqual([
      { id: 1, type: 'warm', hostModule: true },
      { type: 'editModule', module: editModule },
    ]);
    expect(worker.transfers).toEqual([[], []]);
    expect([...timers.keys()]).toEqual(watchdogs);
    worker.reply({ id: 1, ok: true });
    await warm;
    expect(timers.size).toBe(0);
    const bootstrap = client.bootstrap(snapshot, '');
    expect(worker.posted.at(-1)).toMatchObject({ id: 2, type: 'bootstrap' });
    worker.reply(frameReply(2));
    await bootstrap;
  });

  test.skipIf(engineKind === 'native')('posts null once when the host has no shared module', async () => {
    compileModule.mockResolvedValue(null);
    const { worker, client } = setup();
    const warm = client.warm(true);
    await Promise.resolve();
    expect(compileModule).toHaveBeenCalledTimes(1);
    expect(worker.posted).toEqual([
      { id: 1, type: 'warm', hostModule: true },
      { type: 'editModule' as const, module: null },
    ]);
    expect(worker.transfers).toEqual([[], []]);
    worker.reply({ id: 1, ok: true });
    await warm;
    expect(worker.posted.filter((message) => message.type === 'editModule')).toHaveLength(1);
  });

  test.skipIf(engineKind === 'native')('posts null when compilation fails', async () => {
    compileModule.mockRejectedValue(new Error('compile failed'));
    const { worker, client } = setup();
    const warm = client.warm(true);
    await Promise.resolve();
    expect(worker.posted).toEqual([
      { id: 1, type: 'warm', hostModule: true },
      { type: 'editModule' as const, module: null },
    ]);
    worker.reply({ id: 1, ok: true });
    await warm;
  });

  test.each(['destroy', 'failure'])('does not post a compiled module after %s', async (ending) => {
    let resolve!: (module: WebAssembly.Module) => void;
    compileModule.mockReturnValue(
      new Promise((settle) => {
        resolve = settle;
      })
    );
    const { worker, client } = setup();
    const warm = client.warm(true);
    if (ending === 'destroy') client.destroy();
    else worker.onerror?.({ message: 'crashed' } as ErrorEvent);
    await expect(warm).rejects.toThrow();
    const posted = [...worker.posted];
    resolve(editModule);
    await Promise.resolve();
    expect(worker.posted).toEqual(posted);
    expect(worker.posted.some((message) => message.type === 'editModule')).toBe(false);
  });

  if (engineKind !== 'native') test.each([false, true])('falls back to null on DataCloneError, even if null also throws=%s', async (rejectNull) => {
    const { worker, client } = setup();
    const post = worker.postMessage.bind(worker);
    const posting = spyOn(worker, 'postMessage').mockImplementation((message, transfer) => {
      if (message.type === 'editModule' && (message.module !== null || rejectNull)) {
        throw new DOMException('Module cannot be cloned', 'DataCloneError');
      }
      post(message, transfer);
    });
    try {
      const warm = client.warm(true);
      await Promise.resolve();
      expect(posting.mock.calls.map(([message]) => message)).toEqual([
        { id: 1, type: 'warm', hostModule: true },
        { type: 'editModule', module: editModule },
        { type: 'editModule' as const, module: null },
      ]);
      expect(worker.posted).toEqual([
        { id: 1, type: 'warm', hostModule: true },
        ...(!rejectNull ? [{ type: 'editModule' as const, module: null }] : []),
      ]);
      worker.reply({ id: 1, ok: true });
      await warm;
    } finally {
      posting.mockRestore();
    }
  });
});

describe('preloaded worker', () => {
  function installWorker(): void {
    globalThis.Worker = FakeWorker as unknown as typeof Worker;
  }

  async function preloaded(): Promise<FakeWorker> {
    installWorker();
    const warm = preloadResidentEngineWorker();
    const worker = FakeWorker.instances.at(-1)!;
    worker.reply({ id: worker.lastId(), ok: true });
    await warm;
    return worker;
  }

  test('keeps one spare and consumes it exactly once', async () => {
    installWorker();
    const first = preloadResidentEngineWorker();
    const second = preloadResidentEngineWorker();
    expect(first).toBe(second);
    expect(FakeWorker.instances).toHaveLength(1);
    const worker = FakeWorker.instances[0];
    expect(String(worker.url).endsWith('/yrs/docxWorker.mjs')).toBe(true);
    expect(worker.options).toEqual({ type: 'module', name: 'betteroffice-docx-worker' });
    worker.reply({ id: worker.lastId(), ok: true });
    await first;
    expect(worker.posted).toEqual([
      { id: 1, type: 'warm' },
    ]);
    expect(compileModule).not.toHaveBeenCalled();
    const client = takePreloadedResidentEngineWorker();
    expect(client).not.toBeNull();
    expect(takePreloadedResidentEngineWorker()).toBeNull();
    expect(timers.size).toBe(0);
    client?.destroy();
  });

  test('keeps a spare usable after a non-terminal warm failure', async () => {
    installWorker();
    const warm = preloadResidentEngineWorker();
    const worker = FakeWorker.instances[0];
    worker.reply({ id: worker.lastId(), ok: false, error: 'init failed' });
    await expect(warm).rejects.toThrow('init failed');
    expect(worker.terminated).toBe(false);
    const client = takePreloadedResidentEngineWorker()!;
    expect(client).not.toBeNull();
    expect(client.hasFailed()).toBe(false);
    const bootstrap = client.bootstrap(snapshot, '');
    expect(worker.posted.at(-1)).toMatchObject({ type: 'bootstrap' });
    worker.reply(frameReply(worker.lastId()));
    await bootstrap;
    client.destroy();
  });

  test('retries a non-terminal warm failure on the same spare', async () => {
    installWorker();
    const warm = preloadResidentEngineWorker();
    const worker = FakeWorker.instances[0];
    worker.reply({ id: worker.lastId(), ok: false, error: 'init failed' });
    await expect(warm).rejects.toThrow('init failed');
    const retry = preloadResidentEngineWorker();
    const sharedRetry = preloadResidentEngineWorker();
    expect(FakeWorker.instances).toHaveLength(1);
    expect(retry).not.toBe(warm);
    expect(sharedRetry).toBe(retry);
    expect(worker.posted.filter((message) => 'id' in message)).toEqual([
      { id: 1, type: 'warm' },
      { id: 2, type: 'warm' },
    ]);
    worker.reply({ id: worker.lastId(), ok: true });
    await retry;
    expect(worker.posted.filter((message) => message.type === 'editModule')).toHaveLength(0);
    expect(worker.terminated).toBe(false);
  });

  test('expires an unused spare after a non-terminal warm failure', async () => {
    installWorker();
    const warm = preloadResidentEngineWorker();
    const worker = FakeWorker.instances[0];
    worker.reply({ id: worker.lastId(), ok: false, error: 'init failed' });
    await expect(warm).rejects.toThrow('init failed');
    expect(worker.terminated).toBe(false);
    expect(armedBudgets()).toEqual([RESIDENT_WORKER_SILENCE_MS]);
    expireTimers();
    expect(worker.terminated).toBe(true);
    expect(takePreloadedResidentEngineWorker()).toBeNull();
  });

  test('drops a terminally failed spare so the next preload creates a fresh worker', async () => {
    installWorker();
    const warm = preloadResidentEngineWorker();
    const failed = FakeWorker.instances[0];
    failed.reply({ id: failed.lastId(), ok: false, error: 'init failed', terminal: true });
    await expect(warm).rejects.toThrow('init failed');
    expect(failed.terminated).toBe(true);
    expect(takePreloadedResidentEngineWorker()).toBeNull();
    const next = await preloaded();
    expect(next).not.toBe(failed);
    expect(FakeWorker.instances).toHaveLength(2);
  });

  test('an adopted spare can retry bootstrap after its pending warm fails', async () => {
    installWorker();
    const warm = preloadResidentEngineWorker();
    const worker = FakeWorker.instances[0];
    const client = takePreloadedResidentEngineWorker()!;
    const bootstrap = client.bootstrap(snapshot, '');
    worker.reply({ id: worker.requestAt(0).id, ok: false, error: 'init failed' });
    await expect(warm).rejects.toThrow('init failed');
    worker.reply(frameReply(worker.lastId()));
    await bootstrap;
    expect(worker.terminated).toBe(false);
    expect(client.isReady()).toBe(true);
    client.destroy();
  });

  test('does not adopt a spare made by another Worker constructor', async () => {
    const worker = await preloaded();
    class OtherWorker extends FakeWorker {}
    globalThis.Worker = OtherWorker as unknown as typeof Worker;
    expect(takePreloadedResidentEngineWorker()).toBeNull();
    expect(worker.terminated).toBe(true);
    const fresh = new ResidentEngineWorkerClient();
    expect(FakeWorker.instances.at(-1)).toBeInstanceOf(OtherWorker);
    fresh.destroy();
  });

  test('does not adopt a spare that crashed after warming', async () => {
    const worker = await preloaded();
    worker.onerror?.({ message: 'out of memory' } as ErrorEvent);
    expect(takePreloadedResidentEngineWorker()).toBeNull();
    expect(worker.terminated).toBe(true);
    const next = await preloaded();
    expect(next).not.toBe(worker);
  });

  test('keeps the spare through StrictMode cleanup and frees it after the last owner leaves', async () => {
    const worker = await preloaded();
    const release = retainPreloadedResidentEngineWorker();
    release();
    release();
    await preloadResidentEngineWorker();
    const remounted = retainPreloadedResidentEngineWorker();
    const secondOwner = retainPreloadedResidentEngineWorker();
    expireTimers();
    expect(worker.terminated).toBe(false);
    remounted();
    expireTimers();
    expect(worker.terminated).toBe(false);
    secondOwner();
    expireTimers();
    expect(worker.terminated).toBe(true);
    expect(takePreloadedResidentEngineWorker()).toBeNull();
  });

  test('releasing an owner cannot terminate an adopted worker or a later spare', async () => {
    const adopted = await preloaded();
    const release = retainPreloadedResidentEngineWorker();
    const client = takePreloadedResidentEngineWorker()!;
    const spare = await preloaded();
    const releaseSpare = retainPreloadedResidentEngineWorker();
    release();
    expireTimers();
    expect(adopted.terminated).toBe(false);
    expect(spare.terminated).toBe(false);
    releaseSpare();
    expireTimers();
    expect(spare.terminated).toBe(true);
    client.destroy();
  });

  test('expires an unused public preload', async () => {
    const worker = await preloaded();
    expireTimers();
    expect(worker.terminated).toBe(true);
    expect(takePreloadedResidentEngineWorker()).toBeNull();
  });

  test('skips worker startup where Worker is unavailable', async () => {
    globalThis.Worker = undefined as unknown as typeof Worker;
    await preloadResidentEngineWorker();
    expect(FakeWorker.instances).toHaveLength(0);
    expect(takePreloadedResidentEngineWorker()).toBeNull();
  });
});

describe('watchdog', () => {
  test('queued requests share one silence budget that each reply restarts', async () => {
    const { worker, client } = setup();
    const bootstrap = client.bootstrap(snapshot, '');
    const frame = client.buildFrame('', 0);
    expect(armedBudgets()).toEqual([RESIDENT_WORKER_SILENCE_MS]);
    const armed = [...timers.keys()];
    worker.reply(frameReply(worker.requestAt(0).id));
    await bootstrap;
    expect(armedBudgets()).toEqual([RESIDENT_WORKER_SILENCE_MS]);
    expect([...timers.keys()]).not.toEqual(armed);
    worker.reply(frameReply(worker.requestAt(1).id));
    await frame;
    expect(timers.size).toBe(0);
    expect(worker.terminated).toBe(false);
  });

  test('the engine may take five minutes to load, and a file that hangs afterwards still ends after one', async () => {
    const { worker, client } = setup();
    const warm = client.warm();
    advanceTimers(ENGINE_SILENCE_MS - 1);
    expect(worker.terminated).toBe(false);
    worker.reply({ id: worker.lastId(), ok: true });
    await warm;
    const frame = client.buildFrame('', 0).then(() => undefined, (error: Error) => error);
    advanceTimers(RESIDENT_WORKER_SILENCE_MS - 1);
    expect(worker.terminated).toBe(false);
    advanceTimers(1);
    expect((await frame)?.message).toContain('did not answer buildFrame');
    expect(worker.terminated).toBe(true);
  });

  test('a request that waits behind the engine has one minute once the engine has loaded', async () => {
    const { worker, client } = setup();
    const warm = client.warm();
    const loading = worker.lastId();
    const frame = client.buildFrame('', 0).then(() => undefined, (error: Error) => error);
    expect(armedBudgets()).toEqual([ENGINE_SILENCE_MS]);
    worker.reply({ id: loading, ok: true });
    await warm;
    expect(armedBudgets()).toEqual([RESIDENT_WORKER_SILENCE_MS]);
    advanceTimers(RESIDENT_WORKER_SILENCE_MS);
    expect((await frame)?.message).toContain('did not answer buildFrame');
  });

  test('a request that has to load the engine again after a failed attempt keeps the five minutes', async () => {
    const { worker, client } = setup();
    const warm = client.warm().then(() => undefined, (error: Error) => error);
    const loading = worker.lastId();
    const frame = client.buildFrame('', 0).then(() => undefined, (error: Error) => error);
    worker.reply({ id: loading, ok: false, error: 'Failed to fetch' });
    expect(await warm).toBeInstanceOf(Error);
    expect(armedBudgets()).toEqual([ENGINE_SILENCE_MS]);
    advanceTimers(RESIDENT_WORKER_SILENCE_MS + 30_000);
    expect(worker.terminated).toBe(false);
    worker.reply({ id: worker.lastId(), ok: false, error: 'done' });
    expect((await frame)?.message).toBe('done');
    expect(armedBudgets()).toEqual([]);
  });

  test('an engine that never loads ends after five minutes, also behind another request', async () => {
    const { worker, client } = setup();
    const frame = client.buildFrame('', 0).then(() => undefined, (error: Error) => error);
    const warm = client.warm().then(() => undefined, (error: Error) => error);
    expect(armedBudgets()).toEqual([ENGINE_SILENCE_MS]);
    advanceTimers(ENGINE_SILENCE_MS);
    expect(await warm).toBeInstanceOf(ResidentWorkerFailureError);
    expect(await frame).toBeInstanceOf(ResidentWorkerFailureError);
    expect(worker.terminated).toBe(true);
  });

  test('a superseded command frame restarts the silence budget for a pending save', async () => {
    const { worker, client } = setup();
    const identity = { session: 'watchdog-frame', incarnation: 1, epoch: 7 };
    const initial: DocxCommandInitReply = {
      ...identity, version: 0, throughSeq: 0, outcomes: [], selection: null,
      editState: {
        readOnly: false, toolbar: null, effectiveFormatting: null, storedMarks: null,
        canUndo: false, canRedo: false, hyperlink: null, tableContext: null,
      },
      frame: {
        coversThroughSeq: 0, revision: 1,
        payload: { frame: new ArrayBuffer(0), caret: { frameEpoch: 1, caretRect: null }, layoutRevision: 1 },
      },
    };
    try {
      const initialized = client.commandInit({
        ...identity, readOnly: false, fonts: [], layoutInput: '', layoutWithRegions: false,
        layoutRevision: 1, extras: '{}',
      });
      worker.reply({ id: worker.lastId(), ok: true, commandInitial: initial });
      await initialized;
      const built = client.buildPages([1], 1).then(() => undefined, (error: unknown) => error);
      const id = worker.lastId();
      let saveSettled = false;
      const saved = client.save({ comments: [] }).then(
        () => { saveSettled = true; return undefined; },
        (error: unknown) => { saveSettled = true; return error; }
      );
      advanceTimers(RESIDENT_WORKER_SILENCE_MS - 1);
      worker.reply({ id, ok: true, commandFrame: { ...identity, epoch: 6, frame: initial.frame } });
      expect(await built).toMatchObject({ code: 'disposed' });
      expect(armedBudgets()).toEqual([RESIDENT_WORKER_SILENCE_MS]);
      advanceTimers(1);
      await Promise.resolve();
      expect(saveSettled).toBe(false);
      expect(client.hasFailed()).toBe(false);
      expect(worker.terminated).toBe(false);
      advanceTimers(RESIDENT_WORKER_SILENCE_MS - 2);
      await Promise.resolve();
      expect(saveSettled).toBe(false);
      expect(client.hasFailed()).toBe(false);
      advanceTimers(1);
      expect(await saved).toMatchObject({ code: 'silence' });
      expect(worker.terminated).toBe(true);
      expect(timers.size).toBe(0);
    } finally {
      client.destroy();
    }
  });

  test('a reply slower than a keystroke budget keeps the worker', async () => {
    const { worker, client } = setup();
    const bootstrap = client.bootstrap(snapshot, '');
    worker.reply(frameReply(worker.lastId()));
    await bootstrap;
    const input = client.applyInput('a', selection, 0);
    expect(armedBudgets().every((ms) => ms >= 60_000)).toBe(true);
    worker.reply(frameReply(worker.lastId()));
    expect(await input).toMatchObject({ applied: true });
    expect(worker.terminated).toBe(false);
    expect(client.isReady()).toBe(true);
  });

  test('rejects an unanswered request, terminates the worker, refuses later ones', async () => {
    const { worker, client } = setup();
    const frame = client.buildFrame('', 0);
    expireTimers();
    const failure = await frame.then(
      () => { throw new Error('unanswered request resolved'); },
      (error: Error) => error
    );
    expect(failure.message).toContain('did not answer buildFrame');
    expect(failure).toBeInstanceOf(ResidentWorkerFailureError);
    expect(worker.terminated).toBe(true);
    await expect(client.buildFrame('', 0)).rejects.toThrow('did not answer buildFrame');
    expect(worker.posted).toHaveLength(1);
  });

  test('a save that keeps reporting progress outlives the silence window', async () => {
    const { worker, client } = setup();
    const bootstrap = client.bootstrap(snapshot, '');
    worker.reply(frameReply(worker.lastId()));
    await bootstrap;
    let settled = false;
    const saved = client.save({ comments: [] }).finally(() => { settled = true; });
    const id = worker.lastId();
    for (let elapsed = 0; elapsed < 5 * RESIDENT_WORKER_SILENCE_MS; elapsed += RESIDENT_WORKER_SILENCE_MS - 1) {
      advanceTimers(RESIDENT_WORKER_SILENCE_MS - 1);
      worker.reply({ id: 0, ok: true, progress: id });
      await Promise.resolve();
      expect(settled).toBe(false);
      expect(armedBudgets()).toEqual([RESIDENT_WORKER_SILENCE_MS]);
    }
    expect(worker.terminated).toBe(false);
    const bytes = new ArrayBuffer(4);
    worker.reply({ id, ok: true, saved: bytes, updates: [], version: 'v1' });
    expect(await saved).toMatchObject({ bytes, version: 'v1' });
    expect(timers.size).toBe(0);
    expect(client.isReady()).toBe(true);
  });

  test('a save whose progress stops fails once the worker stays silent', async () => {
    const { worker, client } = setup();
    const bootstrap = client.bootstrap(snapshot, '');
    worker.reply(frameReply(worker.lastId()));
    await bootstrap;
    const saved = client.save({ comments: [] }).then(
      () => { throw new Error('silent save resolved'); },
      (error: Error) => error
    );
    const id = worker.lastId();
    advanceTimers(RESIDENT_WORKER_SILENCE_MS - 1);
    worker.reply({ id: 0, ok: true, progress: id });
    advanceTimers(RESIDENT_WORKER_SILENCE_MS - 1);
    expect(worker.terminated).toBe(false);
    advanceTimers(1);
    const failure = await saved;
    expect(failure.message).toContain('did not answer save');
    expect(worker.terminated).toBe(true);
    expect(timers.size).toBe(0);
  });

  test('a progress notice with nothing pending arms no budget', () => {
    const { worker } = setup();
    worker.reply({ id: 0, ok: true, progress: 7 });
    expect(timers.size).toBe(0);
    expect(worker.terminated).toBe(false);
  });

  test('disarms the budget once the worker answers', async () => {
    const { worker, client } = setup();
    const frame = client.buildFrame('', 0);
    worker.reply(frameReply(worker.lastId()));
    await frame;
    expect(timers.size).toBe(0);
    expireTimers();
    void client.buildFrame('', 0);
    expect(worker.posted).toHaveLength(2);
    expect(worker.terminated).toBe(false);
  });
});

describe('worker failure', () => {
  test('onerror rejects every pending request and refuses later ones', async () => {
    const { worker, client } = setup();
    const first = client.buildFrame('', 0).catch(errorMessage);
    const second = client
      .attachCanvases([], [], 1, 1, { color: '#000', width: 2 })
      .catch(errorMessage);
    worker.onerror?.({ message: 'boom' } as ErrorEvent);
    expect(await first).toBe('Document worker failed: boom');
    expect(await second).toBe('Document worker failed: boom');
    expect(worker.terminated).toBe(true);
    expect(client.isReady()).toBe(false);
    await expect(client.buildFrame('', 0)).rejects.toThrow('worker failed: boom');
    expect(worker.posted).toHaveLength(2);
  });

  test('the failure listener hears an idle crash once and never a destroy', () => {
    const { worker, client } = setup();
    const failures: string[] = [];
    client.onFailure((error) => failures.push(error.message));
    worker.onerror?.({ message: 'boom' } as ErrorEvent);
    worker.onerror?.({ message: 'again' } as ErrorEvent);
    expect(failures).toEqual(['Document worker failed: boom']);
    const destroyed = setup();
    destroyed.client.onFailure((error) => failures.push(error.message));
    destroyed.client.destroy();
    expect(failures).toHaveLength(1);
  });

  test('a worker crash rejects input with a failure error, not an op error', async () => {
    const { worker, client } = setup();
    const bootstrap = client.bootstrap(snapshot, '');
    worker.reply(frameReply(worker.lastId()));
    await bootstrap;
    const input = client.applyInput('a', selection, 0);
    worker.onerror?.({ message: 'boom' } as ErrorEvent);
    const failure = await input.then(
      () => { throw new Error('crashed input resolved'); },
      (error: Error) => error
    );
    expect(failure).toBeInstanceOf(ResidentWorkerFailureError);
  });

  test('an engine-level input rejection stays a plain error', async () => {
    const { worker, client } = setup();
    const bootstrap = client.bootstrap(snapshot, '');
    worker.reply(frameReply(worker.lastId()));
    await bootstrap;
    const input = client.applyInput('a', selection, 0);
    worker.reply({
      id: worker.lastId(),
      ok: false,
      error: 'apply_input requires a collapsed selection',
    });
    const failure = await input.then(
      () => { throw new Error('rejected input resolved'); },
      (error: Error) => error
    );
    expect(failure.message).toContain('collapsed selection');
    expect(failure).not.toBeInstanceOf(ResidentWorkerFailureError);
    expect(worker.terminated).toBe(false);
  });

  test('a bootstrap carries the heap limit and the frame epoch to follow', () => {
    const { worker, client } = setup();
    void client.bootstrap(snapshot, '', { heapLimitBytes: 2048, frameEpoch: 7 });
    expect(worker.posted[0]).toMatchObject({
      type: 'bootstrap',
      heapLimitBytes: 2048,
      expectedFrameEpoch: 7,
    });
    const other = setup();
    void other.client.bootstrap(snapshot, '');
    expect('heapLimitBytes' in other.worker.posted[0]).toBe(false);
  });

  test('memory() is the memory of the latest reply that carried one', async () => {
    const { worker, client } = setup();
    expect(client.memory()).toBeNull();
    const bootstrap = client.bootstrap(snapshot, '');
    worker.reply({ ...frameReply(worker.lastId()), memory: [{ label: 'docx-edit', bufferBytes: 2 }] });
    await bootstrap;
    expect(client.memory()).toEqual([{ label: 'docx-edit', bufferBytes: 2 }]);
    const frame = client.buildFrame('', 0);
    worker.reply(frameReply(worker.lastId()));
    await frame;
    expect(client.memory()).toEqual([{ label: 'docx-edit', bufferBytes: 2 }]);
  });

  test('onmessageerror is terminal too', async () => {
    const { worker, client } = setup();
    const frame = client.buildFrame('', 0);
    worker.onmessageerror?.({} as MessageEvent);
    await expect(frame).rejects.toThrow('unreadable message');
    expect(worker.terminated).toBe(true);
    await expect(client.buildFrame('', 0)).rejects.toThrow('unreadable message');
  });
});

describe('document worker opening', () => {
  test('d0_pending_opened_bootstrap_keeps_reply_mode_during_command_init', async () => {
    const { worker, client } = setup();
    try {
      const opened = client.open(new Uint8Array([1]));
      worker.reply({ id: worker.lastId(), ok: true, hostJson: '{}', stateVector: new Uint8Array([1]).buffer });
      await opened;
      const bootstrapped = client.bootstrap(snapshot, '{}', { opened: true });
      const bootstrapId = worker.lastId();
      const initialized = client.commandInit({
        session: 'concurrent-init', incarnation: 1, epoch: 0, readOnly: false,
        fonts: [], layoutInput: '', layoutWithRegions: false, layoutRevision: 1, extras: '{}',
      });
      const initId = worker.lastId();
      worker.reply(frameReply(bootstrapId));
      worker.reply({ id: initId, ok: true, commandInitial: {
        session: 'concurrent-init', incarnation: 1, epoch: 0, version: 0, throughSeq: 0, outcomes: [],
        selection: null,
        editState: {
          readOnly: false, toolbar: null, effectiveFormatting: null, storedMarks: null,
          canUndo: false, canRedo: false, hyperlink: null, tableContext: null,
        },
        frame: {
          coversThroughSeq: 0, revision: 1,
          payload: { frame: new ArrayBuffer(0), caret: { frameEpoch: 1, caretRect: null }, layoutRevision: 1 },
        },
      } });
      await expect(bootstrapped).resolves.toMatchObject({ layoutRevision: 1 });
      await expect(initialized).resolves.toMatchObject({ session: 'concurrent-init', epoch: 0 });
    } finally {
      client.destroy();
    }
  }, 15_000);

  test.each([undefined, 256])('sends an optional preview paragraph budget %s', async (paragraphBudget) => {
    const { worker, client } = setup();
    const opened = client.openPreview(new Uint8Array([1, 2]), 200, { paragraphBudget });
    const request = worker.requestAt(0);
    expect(request).toMatchObject({ type: 'open', previewBlocks: 200 });
    if (request.type !== 'open') throw new Error('open request missing');
    expect(request.previewParagraphBudget).toBe(paragraphBudget);
    expect('previewParagraphBudget' in request).toBe(paragraphBudget !== undefined);
    worker.reply({ id: request.id, ok: true, hostJson: '{}', stateVector: new Uint8Array([1]).buffer });
    expect(await opened).not.toBeNull();
    client.destroy();
  });

  test('an opened bootstrap under another heap limit fails before touching its bookkeeping', async () => {
    const { worker, client } = setup();
    void client.open(new Uint8Array([1]), { heapLimitBytes: 1024 });
    await expect(
      client.bootstrap(snapshot, '', { opened: true, heapLimitBytes: 2048 })
    ).rejects.toThrow('another heap limit');
    expect(client.bootstrapSent()).toBe(false);
    expect(worker.posted).toHaveLength(1);
  });

  test('opens one document per worker and sends only the bytes of the view it gets', async () => {
    const { worker, client } = setup();
    // A Buffer view into a larger store: its `slice` shares that store rather than copying.
    const view = Buffer.from(new Uint8Array([0, 1, 2, 3, 4]).buffer, 1, 3);
    expect(view.buffer.byteLength).toBeGreaterThan(3);
    void client.open(view);
    const request = worker.posted[0];
    if (request.type !== 'open') throw new Error('open request missing');
    expect(request.bytes).not.toBe(view.buffer);
    expect(request.bytes.byteLength).toBe(3);
    expect(new Uint8Array(request.bytes)).toEqual(new Uint8Array([1, 2, 3]));
    expect(worker.transfers[0]).toEqual([request.bytes]);
    await expect(client.open(new Uint8Array([4]))).rejects.toThrow('already holds a document');
    expect(worker.posted).toHaveLength(1);
  });

  test.each([undefined, '', 'worker-version'])('versioned state encoding accepts version %s without proposals', async (version) => {
    const { worker, client } = setup();
    const state = client.encodeVersionedState();
    expect(worker.posted).toHaveLength(1);
    expect(worker.posted[0]).toMatchObject({ type: 'encodeState' });
    worker.reply({ id: worker.lastId(), ok: true, state: Uint8Array.of(4, 5).buffer, version });
    expect(await state).toEqual({ state: Uint8Array.of(4, 5), version });
  });

  test('versioned state encoding requires the worker state', async () => {
    const { worker, client } = setup();
    const state = client.encodeVersionedState();
    worker.reply({ id: worker.lastId(), ok: true, version: 'worker-version' });
    await expect(state).rejects.toThrow('Document worker omitted its state');
  });

  test('open, font requirements, and state handover report memory before an opened bootstrap', async () => {
    const { worker, client } = setup();
    const bytes = new Uint8Array([1, 2, 3]);
    const opened = client.open(bytes, { digest: 'abc', generation: 'opening', heapLimitBytes: 2048 });
    const request = worker.posted[0];
    expect(request).toMatchObject({
      type: 'open',
      digest: 'abc',
      generation: 'opening',
      heapLimitBytes: 2048,
    });
    if (request.type !== 'open') throw new Error('open request missing');
    expect(request.bytes).not.toBe(bytes.buffer);
    expect(new Uint8Array(request.bytes)).toEqual(bytes);
    const stateVector = new Uint8Array([5]);
    worker.reply({
      id: request.id,
      ok: true,
      hostJson: '{"host":1}',
      stateVector: stateVector.buffer,
      memory: [{ label: 'docx-edit', bufferBytes: 1 }],
    });
    expect(await opened).toEqual({ hostJson: '{"host":1}', stateVector });
    expect(client.remoteStateVector()).toEqual(stateVector);
    expect(client.memory()).toEqual([{ label: 'docx-edit', bufferBytes: 1 }]);

    const requirements = client.fontRequirements('{}');
    expect(worker.posted[1]).toMatchObject({ type: 'fontRequirements', layoutInput: '{}' });
    worker.reply({
      id: worker.lastId(),
      ok: true,
      requirementsJson: '[]',
      memory: [{ label: 'docx-edit', bufferBytes: 2 }],
    });
    expect(await requirements).toBe('[]');
    expect(client.memory()).toEqual([{ label: 'docx-edit', bufferBytes: 2 }]);

    const state = client.encodeState();
    expect(worker.posted[2]).toMatchObject({ type: 'encodeState' });
    worker.reply({
      id: worker.lastId(),
      ok: true,
      state: new Uint8Array([7, 8]).buffer,
      memory: [{ label: 'docx-edit', bufferBytes: 3 }],
    });
    expect(await state).toEqual(new Uint8Array([7, 8]));
    expect(client.memory()).toEqual([{ label: 'docx-edit', bufferBytes: 3 }]);

    const bootstrap = client.bootstrap(snapshot, '', { opened: true, frameEpoch: 7 });
    expect(worker.posted[3]).toMatchObject({ type: 'bootstrap', opened: true, expectedFrameEpoch: 7 });
    worker.reply(frameReply(worker.lastId()));
    await bootstrap;
    expect(client.isReady()).toBe(true);
  });

  for (const count of [0, 2]) {
    test(`reads a revision count of ${count} and reports memory`, async () => {
      const { worker, client } = setup();
      const pending = client.revisionCount();
      expect(worker.posted[0]).toMatchObject({ type: 'revisionCount' });
      const memory = [{ label: 'docx-edit', bufferBytes: 65536 }];
      worker.reply({ id: worker.lastId(), ok: true, revisionCount: count, memory });
      expect(await pending).toBe(count);
      expect(client.memory()).toEqual(memory);
    });
  }

  for (const count of [undefined, -1, 0.5, NaN, Infinity, '1', null]) {
    test(`rejects a malformed revision count of ${String(count)}`, async () => {
      const { worker, client } = setup();
      const pending = client.revisionCount();
      worker.reply({
        id: worker.lastId(),
        ok: true,
        revisionCount: count,
      } as DocxEngineWorkerResponse);
      await expect(pending).rejects.toBeInstanceOf(ResidentWorkerFailureError);
    });
  }

  test('a package that fails to open leaves the client able to open another', async () => {
    const { worker, client } = setup();
    const failed = client.open(new Uint8Array([1]));
    worker.reply({ id: worker.lastId(), ok: false, error: 'not a package' });
    await expect(failed).rejects.toThrow('not a package');
    const opened = client.open(new Uint8Array([2]));
    expect(worker.posted).toHaveLength(2);
    worker.reply({
      id: worker.lastId(),
      ok: true,
      hostJson: '{}',
      stateVector: new Uint8Array([5]).buffer,
    });
    expect((await opened).hostJson).toBe('{}');
    await expect(client.open(new Uint8Array([3]))).rejects.toThrow('already holds a document');
  });

  test('an opened bootstrap queued behind a failed open leaves the client able to open again', async () => {
    const { worker, client } = setup();
    const failed = client.open(new Uint8Array([1]));
    const bootstrap = client.bootstrap(snapshot, '', { opened: true });
    expect(worker.posted).toHaveLength(2);
    worker.reply({ id: worker.requestAt(0).id, ok: false, error: 'not a package' });
    await expect(failed).rejects.toThrow('not a package');
    worker.reply({
      id: worker.requestAt(1).id,
      ok: false,
      error: 'Document worker has no opened document',
    });
    await expect(bootstrap).rejects.toThrow('no opened document');
    expect(client.bootstrapSent()).toBe(false);
    expect(client.remoteStateVector()).toBeNull();
    const opened = client.open(new Uint8Array([2]));
    expect(worker.posted).toHaveLength(3);
    worker.reply({
      id: worker.lastId(),
      ok: true,
      hostJson: '{}',
      stateVector: new Uint8Array([5]).buffer,
    });
    expect((await opened).hostJson).toBe('{}');
  });

  test('a failed opened bootstrap leaves a later bootstrap in place', async () => {
    const { worker, client } = setup();
    const failed = client.open(new Uint8Array([1]));
    const opened = client.bootstrap(snapshot, '', { opened: true });
    worker.reply({ id: worker.requestAt(0).id, ok: false, error: 'not a package' });
    await expect(failed).rejects.toThrow('not a package');
    const recovery = client.bootstrap(snapshot, '');
    worker.reply({
      id: worker.requestAt(1).id,
      ok: false,
      error: 'Document worker has no opened document',
    });
    await expect(opened).rejects.toThrow('no opened document');
    worker.reply(frameReply(worker.requestAt(2).id));
    await recovery;
    expect(client.bootstrapSent()).toBe(true);
    await expect(client.open(new Uint8Array([2]))).rejects.toThrow('already holds a document');
  });

  test('an opened bootstrap without an open fails before touching its bookkeeping', async () => {
    const { worker, client } = setup();
    await expect(client.bootstrap(snapshot, '', { opened: true })).rejects.toThrow(
      'no opened document'
    );
    expect(client.bootstrapSent()).toBe(false);
    expect(worker.posted).toHaveLength(0);
  });

  test('bytes that cannot be copied leave the client able to open another', async () => {
    const { worker, client } = setup();
    const unreadable = {
      get length(): number {
        throw new TypeError('detached');
      },
    } as unknown as Uint8Array;
    await expect(client.open(unreadable)).rejects.toThrow('detached');
    expect(worker.posted).toHaveLength(0);
    void client.open(new Uint8Array([2]));
    expect(worker.posted).toHaveLength(1);
  });

  for (const type of ['open', 'fontRequirements', 'encodeState', 'revisionCount'] as const) {
    test(`${type} propagates the worker's OOM error and memory`, async () => {
      const { worker, client } = setup();
      const pending =
        type === 'open'
          ? client.open(new Uint8Array([1]))
          : type === 'fontRequirements'
            ? client.fontRequirements('{}')
            : type === 'encodeState'
              ? client.encodeState()
              : client.revisionCount();
      const memory = [{ label: 'docx-edit', bufferBytes: 65536, failedAllocationBytes: 64 }];
      worker.reply({
        id: worker.lastId(),
        ok: false,
        error: 'Document worker ran out of memory allocating 64 bytes: unreachable',
        terminal: true,
        outOfMemory: true,
        memory,
      });
      const failure = await pending.then(
        () => { throw new Error('trapped request resolved'); },
        (error: Error) => error
      );
      expect(failure).toBeInstanceOf(ResidentWorkerOutOfMemoryError);
      expect((failure as ResidentWorkerOutOfMemoryError).memory).toEqual(memory);
      expect(client.memory()).toEqual(memory);
      expect(worker.terminated).toBe(true);
      await expect(client.encodeState()).rejects.toBe(failure);
      expect(worker.posted).toHaveLength(1);
    });
  }
});

describe('wasm trap', () => {
  test('a terminal reply rejects the request and refuses later ones', async () => {
    const { worker, client } = setup();
    const frame = client.buildFrame('', 0);
    worker.reply({ id: worker.lastId(), ok: false, error: 'trapped: unreachable', terminal: true });
    await expect(frame).rejects.toThrow('trapped: unreachable');
    expect(worker.terminated).toBe(true);
    await expect(client.sync(snapshot, '', 0)).rejects.toThrow('trapped: unreachable');
    expect(worker.posted).toHaveLength(1);
  });

  test('an out-of-memory trap rejects with the memory the worker reported', async () => {
    const { worker, client } = setup();
    const frame = client.buildFrame('', 0);
    const memory = [
      { label: 'docx-edit', bufferBytes: 4294901760, liveBytes: 4172000000, peakBytes: 4172000000, failedAllocationBytes: 65536 },
    ];
    worker.reply({
      id: worker.lastId(),
      ok: false,
      error: 'Document worker ran out of memory allocating 65536 bytes: unreachable',
      terminal: true,
      outOfMemory: true,
      memory,
    });
    const failure = await frame.then(
      () => { throw new Error('trapped frame resolved'); },
      (error: Error) => error
    );
    expect(failure).toBeInstanceOf(ResidentWorkerOutOfMemoryError);
    expect(failure).not.toBeInstanceOf(ResidentWorkerFailureError);
    expect((failure as ResidentWorkerOutOfMemoryError).memory).toEqual(memory);
    expect(client.memory()).toEqual(memory);
    expect(worker.terminated).toBe(true);
  });

  test('input that runs the worker out of memory rejects instead of reporting not applied', async () => {
    const { worker, client } = setup();
    const bootstrap = client.bootstrap(snapshot, '');
    worker.reply(frameReply(worker.lastId()));
    await bootstrap;
    const input = client.applyInput('x', selection, 1);
    worker.reply({
      id: worker.lastId(),
      ok: false,
      error: 'Document worker ran out of memory allocating 64 bytes: unreachable',
      terminal: true,
      outOfMemory: true,
    });
    await expect(input).rejects.toBeInstanceOf(ResidentWorkerOutOfMemoryError);
    expect(await client.applyDelete('backward', selection, 1)).toEqual({ applied: false });
  });

  test('input is reported as not applied after a trap', async () => {
    const { worker, client } = setup();
    const bootstrap = client.bootstrap(snapshot, '');
    worker.reply(frameReply(worker.lastId()));
    await bootstrap;
    expect(client.isReady()).toBe(true);
    const input = client.applyInput('a', selection, 0);
    worker.reply({ id: worker.lastId(), ok: false, error: 'trapped: unreachable', terminal: true });
    expect(await input).toEqual({ applied: false });
    expect(await client.applyInput('b', selection, 0)).toEqual({ applied: false });
    expect(worker.posted).toHaveLength(2);
  });

  test('a transient unavailable reply keeps the worker alive', async () => {
    const { worker, client } = setup();
    const bootstrap = client.bootstrap(snapshot, '');
    worker.reply(frameReply(worker.lastId()));
    await bootstrap;
    const input = client.applyInput('a', selection, 0);
    worker.reply({
      id: worker.lastId(),
      ok: false,
      error: 'resident input state is not ready',
      residentUnavailable: true,
    });
    expect(await input).toEqual({ applied: false });
    expect(worker.terminated).toBe(false);
    void client.buildFrame('', 0);
    expect(worker.posted).toHaveLength(3);
  });
});

describe('queued snapshots', () => {
  test('a sync sent before the bootstrap answers diffs against the bootstrap state', async () => {
    const { worker, client } = setup();
    const sent = new Uint8Array([7, 7]);
    const bootstrap = client.bootstrap({ ...snapshot, fontsRevision: 3 }, '', {
      stateVector: sent,
      layoutExtras: '{}',
    });
    expect(client.bootstrapSent()).toBe(true);
    expect(client.remoteStateVector()).toEqual(sent);
    expect(client.syncedFontsRevision()).toBe(3);
    expect(worker.posted[0]).toMatchObject({ type: 'bootstrap', layoutExtras: '{}' });

    const sync = client.sync(snapshot, '', 0, false, { stateVector: new Uint8Array([8]) });
    expect(client.remoteStateVector()).toEqual(new Uint8Array([8]));
    expect(worker.posted[1]).not.toHaveProperty('layoutExtras');

    const layoutReply = frameReply(worker.requestAt(0).id);
    if (layoutReply.ok) layoutReply.layoutJson = '{"layout":{}}';
    worker.reply(layoutReply);
    expect((await bootstrap).layoutJson).toBe('{"layout":{}}');
    worker.reply(frameReply(worker.requestAt(1).id));
    expect((await sync).layoutJson).toBeUndefined();
  });
});

describe('sent snapshot state', () => {
  test('rebootstrap ignores a pending sync reply and records the new bootstrap', async () => {
    const { worker, client } = setup();
    const bootstrap = client.bootstrap({ ...snapshot, fontsRevision: 1 }, '');
    worker.reply(frameReply(worker.lastId()));
    await bootstrap;
    const sync = client.sync({ ...snapshot, fontsRevision: 2 }, '', 0, false, {
      stateVector: new Uint8Array([2]),
    });
    const oldId = worker.lastId();
    expect(client.syncedFontsRevision()).toBe(2);
    expect(client.remoteStateVector()).toEqual(new Uint8Array([2]));
    client.rebootstrap();
    expect(client.syncedFontsRevision()).toBeNull();
    expect(client.remoteStateVector()).toBeNull();
    worker.reply({ ...frameReply(oldId), stateVector: new Uint8Array([9]).buffer });
    await sync;
    expect(client.syncedFontsRevision()).toBeNull();
    expect(client.remoteStateVector()).toBeNull();
    const next = client.bootstrap({ ...snapshot, fontsRevision: 3 }, '');
    worker.reply({ ...frameReply(worker.lastId()), stateVector: new Uint8Array([3]).buffer });
    await next;
    expect(client.syncedFontsRevision()).toBe(3);
    expect(client.remoteStateVector()).toEqual(new Uint8Array([3]));
    client.destroy();
  });

  test('a reply to an earlier request does not replace a later snapshot hint', async () => {
    const { worker, client } = setup();
    const bootstrap = client.bootstrap({ ...snapshot, fontsRevision: 1 }, '', {
      stateVector: new Uint8Array([1]),
    });
    const sync = client.sync({ ...snapshot, fontsRevision: 2 }, '', 0, false, {
      stateVector: new Uint8Array([2]),
    });
    const early = frameReply(worker.requestAt(0).id);
    if (early.ok) early.stateVector = new Uint8Array([9]).buffer;
    worker.reply(early);
    await bootstrap;
    expect(client.remoteStateVector()).toEqual(new Uint8Array([2]));
    expect(client.syncedFontsRevision()).toBe(2);
    const late = frameReply(worker.requestAt(1).id);
    if (late.ok) late.stateVector = new Uint8Array([3]).buffer;
    worker.reply(late);
    await sync;
    expect(client.remoteStateVector()).toEqual(new Uint8Array([3]));
  });
});

describe('provisional layout', () => {
  test('a bootstrap asks for the first pages and completeLayout brings the rest', async () => {
    const { worker, client } = setup();
    const bootstrap = client.bootstrap(snapshot, '', { layoutExtras: '{}', provisionalPages: 3 });
    expect(worker.posted[0]).toMatchObject({ type: 'bootstrap', provisionalPages: 3 });
    worker.reply({ ...frameReply(worker.lastId()), layoutJson: '{}', layoutProvisional: true });
    expect((await bootstrap).layoutProvisional).toBe(true);

    const complete = client.completeLayout(4);
    expect(worker.posted[1]).toMatchObject({ type: 'completeLayout', expectedFrameEpoch: 4 });
    expect(client.frameRequestPending()).toBe(false);
    worker.reply({ ...frameReply(worker.lastId()), layoutJson: '{"full":1}' });
    expect(await complete).toMatchObject({ layoutJson: '{"full":1}' });

    const superseded = client.completeLayout(5);
    worker.reply({ id: worker.lastId(), ok: true });
    expect(await superseded).toBeNull();
  });
});
