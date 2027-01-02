import { describe, expect, it, spyOn } from 'bun:test';
import { SessionFailure, type SessionFailureCode } from '../types';
import { createWorkerEditSession } from './session';
import type {
  Checkpoint, CommandAck, CommandConnection, CommandEnvelope, RecoveryEvent,
  WorkerEditSessionOptions,
} from './types';

type Ack = CommandAck<string, string, string>;
type Options = WorkerEditSessionOptions<unknown, string, string, string, string, string>;
type ReopenInput = Parameters<Options['recovery']['reopen']>[0];

function deferred<T>() {
  let resolve!: (value: T) => void;
  let reject!: (error: unknown) => void;
  const promise = new Promise<T>((yes, no) => { resolve = yes; reject = no; });
  return { promise, resolve, reject };
}

function worker(incarnation = 0, checkpoint?: Checkpoint) {
  const edits: Array<{ envelope: CommandEnvelope<string>; reply: ReturnType<typeof deferred<Ack>> }> = [];
  const checkpoints: Array<ReturnType<typeof deferred<Checkpoint>>> = [];
  const listeners = new Set<(failure: SessionFailure) => void>();
  const removed: Array<(failure: SessionFailure) => void> = [];
  let failure: SessionFailure | undefined;
  let disposals = 0;
  const initial: Ack = {
    session: 'test', incarnation, epoch: checkpoint?.epoch ?? 1,
    version: checkpoint?.version ?? 0, throughSeq: checkpoint?.throughSeq ?? 0, outcomes: [],
    frame: { coversThroughSeq: checkpoint?.throughSeq ?? 0, revision: 0, payload: 'open' },
  };
  const connection: CommandConnection<string, string, string, string> = {
    initial,
    client: {
      call: {
        edit(envelope) {
          const reply = deferred<Ack>();
          edits.push({ envelope, reply });
          return reply.promise;
        },
        checkpoint() {
          const reply = deferred<Checkpoint>();
          checkpoints.push(reply);
          return reply.promise;
        },
      },
      get failure() { return failure; },
      onFailure(listener) {
        listeners.add(listener);
        return () => { listeners.delete(listener); removed.push(listener); };
      },
      dispose() { disposals += 1; return Promise.resolve(); },
    },
  };
  function ack(index: number, extra: Partial<Ack> = {}) {
    const seq = edits[index]!.envelope.seq;
    edits[index]!.reply.resolve({ ...initial, throughSeq: seq, version: initial.version + index + 1,
      outcomes: [{ seq, status: 'applied' }], frame: undefined, ...extra });
  }
  function fail(code: SessionFailureCode = 'crash') {
    failure = new SessionFailure(code, `worker ${code}`);
    for (const listener of [...listeners]) listener(failure);
    return failure;
  }
  return { connection, edits, checkpoints, ack, fail,
    staleFailure: () => { for (const listener of removed) listener(new SessionFailure('crash', 'obsolete')); },
    get disposals() { return disposals; } };
}

function harness(overrides: Partial<Options> = {}) {
  const first = worker();
  const queued: Array<() => void> = [];
  const reopens: Array<{ input: ReopenInput; reply: ReturnType<typeof deferred<CommandConnection<string, string, string, string>>> }> = [];
  const events: RecoveryEvent[] = [];
  const session = createWorkerEditSession({
    source: 'original', connection: first.connection,
    recovery: {
      reopen(input) {
        const reply = deferred<CommandConnection<string, string, string, string>>();
        reopens.push({ input, reply });
        return reply.promise;
      },
      checkpoint: (connection) => connection.client.call.checkpoint(),
      onRecovery: (event) => { events.push(event); },
    },
    enqueue: (callback) => { queued.push(callback); }, now: () => 0,
    requestFullFrame: (connection) => Promise.resolve(connection.initial), ...overrides,
  });
  function pump() { while (queued.length) queued.shift()!(); }
  function reopen(index: number) {
    const input = reopens[index]!.input;
    const next = worker(input.incarnation, input.checkpoint);
    reopens[index]!.reply.resolve(next.connection);
    return next;
  }
  return { first, session, reopens, events, pump, reopen };
}

async function turns() {
  for (let index = 0; index < 16; index += 1) await Promise.resolve();
}

function captureSource<T>(source: T) {
  const spy = spyOn(globalThis, 'structuredClone');
  try {
    const h = harness({ source });
    const index = spy.mock.calls.findIndex(([value]) => value === source);
    expect(index).toBeGreaterThanOrEqual(0);
    return { ...h, retained: spy.mock.results[index]!.value as T };
  } finally { spy.mockRestore(); }
}

describe('worker edit recovery', () => {
  it('immediately releases only the private buffer of a sliced source on disposal', async () => {
    const host = Uint8Array.of(0, 1, 2, 3);
    const source = host.subarray(1, 3);
    const h = captureSource(source);
    const other = harness({ source });
    expect(h.retained.buffer).not.toBe(host.buffer);
    expect(h.retained.buffer.byteLength).toBe(4);
    const closing = h.session.dispose();
    expect(h.retained.buffer.byteLength).toBe('transfer' in ArrayBuffer.prototype ? 0 : 4);
    expect(h.session.dispose()).toBe(closing);
    await closing;
    expect([...host]).toEqual([0, 1, 2, 3]);
    other.first.fail();
    expect(other.reopens[0]!.input.source).toEqual(Uint8Array.of(1, 2));
    other.reopen(0);
    await turns();
    expect(other.session.stage).toBe('ready');
    await other.session.dispose();
  });

  it('releases the private document, media and watermark buffers even when aliased', async () => {
    const originalBuffer = Uint8Array.of(1).buffer;
    const media = Uint8Array.of(2).buffer;
    const data = Uint8Array.of(3);
    const source = { originalBuffer, package: {
      media: new Map([['a', { data: media }], ['b', { data: media }]]),
      document: { sections: [{ properties: { watermark: { kind: 'picture', data } } }] },
    } };
    const { session, retained } = captureSource(source);
    await session.dispose();
    const length = 'transfer' in ArrayBuffer.prototype ? 0 : 1;
    expect(retained.originalBuffer.byteLength).toBe(length);
    expect(retained.package.media.get('a')!.data.byteLength).toBe(length);
    expect(retained.package.document.sections[0]!.properties.watermark.data.buffer.byteLength).toBe(length);
    expect([...new Uint8Array(originalBuffer), ...new Uint8Array(media), ...data]).toEqual([1, 2, 3]);
  });

  it('disposes without detaching bytes when transfer is unavailable', async () => {
    const { session, retained } = captureSource(Uint8Array.of(9));
    const descriptor = Object.getOwnPropertyDescriptor(ArrayBuffer.prototype, 'transfer');
    try {
      if (descriptor) Object.defineProperty(ArrayBuffer.prototype, 'transfer', { value: undefined });
      await session.dispose();
    } finally {
      if (descriptor) Object.defineProperty(ArrayBuffer.prototype, 'transfer', descriptor);
    }
    expect([...retained]).toEqual([9]);
    expect(session.stage).toBe('disposed');
  });

  it('leaves blobs and shared bytes untouched when cloning by reference', async () => {
    const shared = new SharedArrayBuffer(2);
    const bytes = new Uint8Array(shared);
    bytes.set([4, 5]);
    const blob = Object.assign(new Blob(['file']), { data: Uint8Array.of(6) });
    const descriptor = Object.getOwnPropertyDescriptor(globalThis, 'structuredClone')!;
    Object.defineProperty(globalThis, 'structuredClone', { value: undefined, configurable: true });
    try {
      for (const source of [blob, shared, bytes]) await harness({ source }).session.dispose();
    } finally { Object.defineProperty(globalThis, 'structuredClone', descriptor); }
    expect([...bytes]).toEqual([4, 5]);
    expect(await blob.text()).toBe('file');
    expect([...blob.data]).toEqual([6]);
  });

  it('reopens with all bytes on every attempt after many edits', async () => {
    const source = Uint8Array.of(1, 2, 3);
    const h = harness({ source, maxInFlight: 128, maxRecoveryAttempts: 3, checkpointPolicy: () => false });
    const edits = Array.from({ length: 128 }, () => h.session.submit('insert', 'a'));
    h.pump();
    edits.forEach((_, index) => h.first.ack(index));
    await Promise.all(edits.map(ticket => ticket.ack));
    h.first.fail();
    for (let index = 0; index < 3; index++) {
      const { input, reply } = h.reopens[index]!;
      expect(input.source).toEqual(Uint8Array.of(1, 2, 3));
      (input.source as Uint8Array).fill(0);
      reply.reject(new SessionFailure('crash', 'retry'));
      await turns();
    }
    expect(h.reopens).toHaveLength(3);
    expect(h.session.stage).toBe('failed');
    await h.session.dispose();
    expect([...source]).toEqual([1, 2, 3]);
  });

  it('does not reopen after disposal while recovery waits for descendant cancellations', async () => {
    const h = harness({ source: Uint8Array.of(1), maxInFlight: 66 });
    const root = h.session.submit('insert', 'root');
    for (let index = 0; index < 65; index++) h.session.submit('insert', 'child', { after: root });
    h.pump();
    h.first.edits[0]!.reply.reject(new Error('unknown outcome'));
    await turns();
    expect(h.session.stage).toBe('recovering');
    expect(h.reopens).toHaveLength(0);
    await h.session.dispose();
    h.pump();
    await turns();
    expect(h.reopens).toHaveLength(0);
    expect(h.session.stage).toBe('disposed');
  });

  it('leaves in-flight reopen bytes intact and ignores a late rejection after disposal', async () => {
    const h = captureSource(Uint8Array.of(7, 8));
    h.first.fail();
    const { input, reply } = h.reopens[0]!;
    await h.session.dispose();
    expect(h.retained.buffer.byteLength).toBe('transfer' in ArrayBuffer.prototype ? 0 : 2);
    expect(input.source).toEqual(Uint8Array.of(7, 8));
    reply.reject(new SessionFailure('crash', 'late'));
    await turns();
    expect(h.reopens).toHaveLength(1);
    expect(h.session.stage).toBe('disposed');
  });

  it('recovers and disposes a document without buffers', async () => {
    const source = { package: { document: { content: [] } } };
    const h = harness({ source });
    h.first.fail();
    expect(h.reopens[0]!.input.source).toEqual(source);
    h.reopen(0);
    await turns();
    expect(h.session.stage).toBe('ready');
    await h.session.dispose();
  });

  for (const registration of ['onFailure', 'onFrame'] as const) {
    it(`discards the initial recovery frame once when ${registration} registration throws`, async () => {
      const discarded: string[] = [];
      const h = harness({ maxRecoveryAttempts: 1, discardFrame(candidate) { discarded.push(candidate.payload); } });
      h.first.fail();
      const next = worker(h.reopens[0]!.input.incarnation);
      let unsubscribes = 0;
      next.connection.client.onFailure = () => () => { unsubscribes += 1; };
      next.connection.client[registration] = () => { throw new Error('registration failed'); };
      h.reopens[0]!.reply.resolve(next.connection);
      await turns();
      expect(next.disposals).toBe(1);
      expect(unsubscribes).toBe(registration === 'onFrame' ? 1 : 0);
      expect(discarded).toEqual(['open']);
      expect(h.events[h.events.length - 1]?.phase).toBe('failed');
      await h.session.dispose();
      expect(next.disposals).toBe(1);
      expect(discarded).toEqual(['open']);
    });
  }

  it('discards an initial recovery frame returned after disposal', async () => {
    const discarded: string[] = [];
    const h = harness({ discardFrame(candidate) { discarded.push(candidate.payload); } });
    h.first.fail();
    expect(h.reopens).toHaveLength(1);
    await h.session.dispose();
    const next = h.reopen(0);
    await turns();
    expect(discarded).toEqual(['open']);
    expect(next.disposals).toBe(1);
  });

  it('discards a replay frame returned after its connection was disposed', async () => {
    const discarded: string[] = [];
    const h = harness({ discardFrame(candidate) { discarded.push(candidate.payload); } });
    const ticket = h.session.submit('insert', 'a');
    void ticket.ack.catch(() => {});
    h.pump();
    h.first.fail();
    const next = h.reopen(0);
    await turns();
    expect(next.edits).toHaveLength(1);
    await h.session.dispose();
    next.ack(0, { frame: { coversThroughSeq: 1, revision: 1, payload: 'late replay' } });
    await turns();
    expect(discarded).toEqual(['late replay']);
    expect(await ticket.presented).toBe('dropped');
  });

  it('cancels a queued descendant when an acknowledged ancestor RPC rejects with recovery disabled', async () => {
    const h = harness({ maxRecoveryAttempts: 0, maxInFlight: 2 });
    const first = h.session.submit('insert', 'a');
    const second = h.session.submit('insert', 'b', { after: first });
    const third = h.session.submit('insert', 'c', { after: second });
    h.pump();
    expect(h.first.edits.map((entry) => entry.envelope.seq)).toEqual([1, 2]);
    expect(third.seq).toBeUndefined();
    const thirdOutcome = third.ack.catch((error: unknown) => error);
    h.first.ack(1, { version: 2, outcomes: [
      { seq: 1, status: 'applied' }, { seq: 2, status: 'applied' },
    ] });
    expect(await first.ack).toMatchObject({ seq: 1, status: 'applied' });
    expect(await second.ack).toMatchObject({ seq: 2, status: 'applied' });
    h.first.edits[0]!.reply.reject(new Error('apply failed'));
    await turns();
    expect(await thirdOutcome).toMatchObject({ status: 'cancelled', reason: 'dependency-refused' });
    expect(await first.ack).toMatchObject({ seq: 1, status: 'applied' });
    expect(await second.ack).toMatchObject({ seq: 2, status: 'applied' });
    expect(await Promise.all([first.presented, second.presented, third.presented])).toEqual([
      'dropped', 'dropped', 'dropped',
    ]);
    expect(h.reopens).toHaveLength(0);
    expect(h.first.edits).toHaveLength(2);
    await h.session.dispose();
  });

  const gone = (seq: number) => ({ version: 1, outcomes: [{ seq, status: 'refused' as const, reason: 'gone', inert: true as const }] });

  it('keeps what hangs on an inert refusal, sent, queued and later, and no ticket tells the mark', async () => {
    const acks: Ack[] = [];
    const h = harness({ maxInFlight: 2, onAck: (ack) => { acks.push(ack); } });
    const thing = h.session.submit('insert', 'thing'), sent = h.session.submit('insert', 'sent', { after: thing });
    const queued = h.session.submit('insert', 'queued', { after: thing });
    h.pump();
    h.first.ack(0, gone(1));
    expect(Object.keys(await thing.ack)).not.toContain('inert');
    expect(await thing.ack).toEqual({ seq: 1, status: 'refused', reason: 'gone' });
    expect(await thing.presented).toBe('dropped');
    expect(acks.flatMap(({ outcomes }) => outcomes.map(Object.keys))).toEqual([['seq', 'status', 'reason']]);
    const later = h.session.submit('insert', 'later', { after: thing });
    h.pump();
    h.first.ack(1);
    await turns();
    h.pump();
    expect(h.first.edits.map(({ envelope }) => [envelope.payload, envelope.afterSeq])).toEqual([
      ['thing', undefined], ['sent', 1], ['queued', 1], ['later', 1],
    ]);
    h.first.ack(2);
    h.first.ack(3);
    expect(await Promise.all([sent.ack, queued.ack, later.ack])).toMatchObject([2, 3, 4].map((seq) => ({ seq, status: 'applied' })));
    await h.session.dispose();
  });

  it('puts what hangs on an inert refusal behind what stood last before that on a new worker', async () => {
    const h = harness({ maxInFlight: 6 });
    const first = h.session.submit('insert', 'first');
    h.session.submit('insert', 'second');
    const gone2 = h.session.submit('insert', 'gone', { after: h.session.submit('insert', 'other') });
    const thing = h.session.submit('insert', 'thing', { after: first }), typed = h.session.submit('insert', 'typed', { after: thing });
    h.pump();
    h.first.ack(0);
    h.first.ack(1);
    h.first.ack(2, { version: 2, outcomes: [{ seq: 3, status: 'refused', reason: 'locked' }] });
    h.first.ack(3, { version: 2, outcomes: [{ seq: 4, status: 'cancelled', reason: 'dependency-refused' }] });
    h.first.ack(4, { ...gone(5), version: 2 });
    expect(await thing.ack).toEqual({ seq: 5, status: 'refused', reason: 'gone' });
    expect(await gone2.ack).toMatchObject({ status: 'cancelled' });
    h.first.fail();
    await turns();
    const next = h.reopen(0);
    await turns();
    next.ack(0);
    await turns();
    next.ack(1);
    await turns();
    expect(next.edits.map(({ envelope }) => [envelope.payload, envelope.afterSeq])).toEqual([['first', undefined], ['second', undefined], ['typed', 2]]);
    next.ack(2);
    expect(await typed.ack).toMatchObject({ seq: 6, status: 'applied' });
    await h.session.dispose();
  });

  it('does not replay an inert refusal, and what hangs on it goes on', async () => {
    const h = harness();
    const base = h.session.submit('insert', 'base'), thing = h.session.submit('insert', 'thing', { after: base });
    const typed = h.session.submit('insert', 'typed', { after: thing });
    h.pump();
    h.first.ack(0);
    h.first.ack(1, gone(2));
    h.first.ack(2, { version: 2 });
    expect(await typed.ack).toMatchObject({ seq: 3, status: 'applied' });
    h.first.fail();
    await turns();
    expect(h.reopens[0]!.input).toMatchObject({ refusedSeqs: [], replayAppliedSeqs: [1, 3], replayNoopSeqs: [] });
    const next = h.reopen(0);
    await turns();
    next.ack(0);
    await turns();
    next.ack(1, { version: 2 });
    await turns();
    const later = h.session.submit('insert', 'later', { after: thing });
    h.pump();
    expect(next.edits.map(({ envelope }) => [envelope.payload, envelope.afterSeq, envelope.replay])).toEqual([
      ['base', undefined, true], ['typed', 1, true], ['later', 1, undefined],
    ]);
    next.ack(2, { version: 3 });
    expect(await later.ack).toMatchObject({ seq: 4, status: 'applied' });
    expect(h.events.map(({ phase }) => phase)).not.toContain('diverged');
    await h.session.dispose();
  });

  it('cancels what hangs on a command that a new worker refuses, inert or not', async () => {
    const h = harness();
    const thing = h.session.submit('insert', 'thing'), typed = h.session.submit('insert', 'typed', { after: thing });
    h.pump();
    h.first.fail();
    await turns();
    const next = h.reopen(0);
    await turns();
    next.ack(0, gone(1));
    expect(Object.keys(await thing.ack)).toEqual(['seq', 'status', 'reason']);
    expect(await typed.ack).toMatchObject({ status: 'cancelled', reason: 'dependency-refused' });
    await h.session.dispose();
  });

  it('cancels all 65 queued descendants before terminating with recovery disabled', async () => {
    const h = harness({ maxRecoveryAttempts: 0, maxInFlight: 1 });
    const root = h.session.submit('insert', 'a');
    const children = Array.from({ length: 65 }, () => h.session.submit('insert', 'child', { after: root }));
    const independent = h.session.submit('insert', 'independent');
    const outcomes = children.map((ticket) => ticket.ack.catch((error: unknown) => error));
    const rejected = independent.ack.catch((error: unknown) => error);
    h.pump();
    expect(h.first.edits).toHaveLength(1);
    expect(children.every((ticket) => ticket.seq === undefined)).toBe(true);
    h.first.edits[0]!.reply.reject(new Error('apply failed'));
    await turns();
    expect(await root.ack).toMatchObject({ seq: 1, status: 'refused', reason: 'unknown-outcome' });
    for (const outcome of await Promise.all(outcomes)) {
      expect(outcome).toMatchObject({ status: 'cancelled', reason: 'dependency-refused' });
    }
    expect(await rejected).toBe(h.events[0]!.failure);
    expect(h.events).toEqual([expect.objectContaining({ phase: 'failed', attempt: 0 })]);
    expect(await Promise.all(children.map((ticket) => ticket.presented))).toEqual(Array(65).fill('dropped'));
    expect(await root.presented).toBe('dropped');
    expect(await independent.presented).toBe('dropped');
    expect(h.reopens).toHaveLength(0);
    expect(h.first.edits).toHaveLength(1);
    await h.session.dispose();
  });

  it('cancels a queued descendant after a reversed ack and an unknown ancestor outcome with recovery disabled', async () => {
    const h = harness({ maxRecoveryAttempts: 0, maxInFlight: 2 });
    const first = h.session.submit('insert', 'a');
    const second = h.session.submit('insert', 'b', { after: first });
    const third = h.session.submit('insert', 'c', { after: second });
    h.pump();
    expect(h.first.edits.map((entry) => entry.envelope.seq)).toEqual([1, 2]);
    expect(third.seq).toBeUndefined();
    const thirdOutcome = third.ack.catch((error: unknown) => error);
    h.first.ack(1, { version: 2 });
    expect(await second.ack).toMatchObject({ seq: 2, status: 'applied' });
    h.first.edits[0]!.reply.reject(new Error('apply failed'));
    await turns();
    expect(await first.ack).toMatchObject({ seq: 1, status: 'refused', reason: 'unknown-outcome' });
    expect(await thirdOutcome).toMatchObject({ status: 'cancelled', reason: 'dependency-refused' });
    expect(await second.ack).toMatchObject({ seq: 2, status: 'applied' });
    expect(await Promise.all([first.presented, second.presented, third.presented])).toEqual([
      'dropped', 'dropped', 'dropped',
    ]);
    expect(h.reopens).toHaveLength(0);
    expect(h.first.edits).toHaveLength(2);
    await h.session.dispose();
  });

  it('rejects every pending ack and drops presentations without recovery at zero attempts', async () => {
    for (const code of ['crash', 'trap', 'out-of-memory', 'silence'] as const) {
      const h = harness({ maxRecoveryAttempts: 0, maxInFlight: 2 });
      const acked = h.session.submit('insert', 'a');
      h.pump();
      h.first.ack(0);
      await acked.ack;
      const pending = ['b', 'c', 'd'].map((payload) => h.session.submit('insert', payload));
      h.pump();
      expect(pending.map((ticket) => ticket.seq)).toEqual([2, 3, undefined]);
      const rejections = pending.map((ticket) => ticket.ack.catch((error: unknown) => error));
      const covered = h.session.whenPresented(1);
      const future = h.session.whenPresented(4);
      const failure = h.first.fail(code);
      await turns();
      expect(h.reopens).toHaveLength(0);
      expect(h.first.checkpoints).toHaveLength(0);
      expect(h.events).toEqual([expect.objectContaining({ phase: 'failed', attempt: 0, failure })]);
      for (const error of await Promise.all(rejections)) expect(error).toBe(failure);
      expect(await Promise.all([acked, ...pending].map((ticket) => ticket.presented))).toEqual([
        'dropped', 'dropped', 'dropped', 'dropped',
      ]);
      expect(await covered).toBe('dropped');
      expect(await future).toBe('dropped');
      expect(await acked.ack).toMatchObject({ seq: 1, status: 'applied' });
      await h.session.dispose();
    }
  });

  it('never consults checkpoint policy or checkpoints after accepted acks when recovery is disabled', async () => {
    let policyCalls = 0;
    const h = harness({
      maxRecoveryAttempts: 0,
      checkpointPolicy() { policyCalls += 1; return true; },
    });
    const first = h.session.submit('insert', 'a');
    h.pump();
    h.first.ack(0);
    expect(await first.ack).toMatchObject({ status: 'applied' });
    h.pump();
    await turns();
    expect(policyCalls).toBe(0);
    expect(h.first.checkpoints).toHaveLength(0);
    const pending = h.session.submit('insert', 'b');
    h.pump();
    const rejected = pending.ack.catch((error: unknown) => error);
    const failure = h.first.fail();
    await turns();
    expect(h.reopens).toHaveLength(0);
    expect(policyCalls).toBe(0);
    expect(h.first.checkpoints).toHaveLength(0);
    expect(h.events).toEqual([expect.objectContaining({ phase: 'failed', attempt: 0, failure })]);
    expect(await rejected).toBe(failure);
    expect(await first.presented).toBe('dropped');
    expect(await pending.presented).toBe('dropped');
    await h.session.dispose();
  });

  it('constructs with an unread source holding a function when recovery is disabled', async () => {
    const first = worker();
    const source = { originalBuffer: Uint8Array.of(1).buffer, callback() {} };
    let sourceReads = 0;
    let reopens = 0;
    let checkpoints = 0;
    const session = createWorkerEditSession({
      get source() { sourceReads += 1; return source; },
      connection: first.connection, maxRecoveryAttempts: 0, now: () => 0,
      recovery: {
        reopen() { reopens += 1; return Promise.resolve(first.connection); },
        checkpoint() {
          checkpoints += 1;
          return Promise.resolve({ state: new Uint8Array(), epoch: 1, version: 0, throughSeq: 0 });
        },
      },
      requestFullFrame: () => Promise.resolve(first.connection.initial),
    });
    expect(sourceReads).toBe(0);
    expect(session.state.presentedThroughSeq).toBe(0);
    await session.dispose();
    expect(sourceReads).toBe(0);
    expect(source.originalBuffer.byteLength).toBe(1);
    expect(reopens).toBe(0);
    expect(checkpoints).toBe(0);
  });

  it('keeps unknown outcomes, pending presentations, and refusal dependencies intact with recovery disabled', async () => {
    const h = harness({ maxRecoveryAttempts: 0, maxInFlight: 3 });
    const root = h.session.submit('insert', 'a');
    const independent = h.session.submit('insert', 'b');
    const child = h.session.submit('insert', 'c', { after: root });
    const queuedChild = h.session.submit('insert', 'd', { after: child });
    h.pump();
    let rootAcked = false;
    let independentPresented = false;
    void root.ack.then(() => { rootAcked = true; });
    void independent.presented.then(() => { independentPresented = true; });
    h.first.ack(1, { version: 1 });
    expect(await independent.ack).toMatchObject({ seq: 2, status: 'applied' });
    expect(rootAcked).toBe(false);
    expect(independentPresented).toBe(false);
    const waiting = h.session.whenPresented(2);
    h.first.ack(0, { version: 0, outcomes: [{ seq: 1, status: 'refused', reason: 'locked' }] });
    expect(await root.ack).toMatchObject({ seq: 1, status: 'refused', reason: 'locked' });
    h.first.ack(2, { version: 1, outcomes: [{ seq: 3, status: 'cancelled', reason: 'dependency-refused' }] });
    expect(await child.ack).toMatchObject({ seq: 3, status: 'cancelled', reason: 'dependency-refused' });
    expect(await queuedChild.ack).toMatchObject({ status: 'cancelled', reason: 'dependency-refused' });
    const lateChild = h.session.submit('insert', 'e', { after: root });
    expect(await lateChild.ack).toMatchObject({ status: 'cancelled', reason: 'dependency-refused' });
    const later = h.session.submit('insert', 'f');
    h.pump();
    h.first.ack(3, { frame: { coversThroughSeq: 4, revision: 1, payload: 'bf' } });
    expect(await independent.presented).toBe('presented');
    expect(await waiting).toBe('presented');
    expect(await later.presented).toBe('presented');
    expect(await root.presented).toBe('dropped');
    expect(await child.presented).toBe('dropped');
    expect(await h.session.whenPresented(3)).toBe('dropped');
    const failure = h.first.fail();
    await turns();
    expect(h.reopens).toHaveLength(0);
    expect(h.events).toEqual([expect.objectContaining({ phase: 'failed', attempt: 0, failure })]);
    await h.session.dispose();
  });

  it('recovers after a crash when maxRecoveryAttempts is undefined', async () => {
    const h = harness({ maxRecoveryAttempts: undefined });
    const ticket = h.session.submit('insert', 'a');
    h.pump();
    h.first.fail();
    await turns();
    expect(h.reopens).toHaveLength(1);
    const next = h.reopen(0);
    await turns();
    next.ack(0, { frame: { coversThroughSeq: 1, revision: 1, payload: 'a' } });
    expect(await ticket.ack).toMatchObject({ seq: 1, status: 'applied' });
    expect(await ticket.presented).toBe('presented');
    await turns();
    expect(h.events.map((event) => event.phase)).toEqual(['recovering', 'recovered']);
    await h.session.dispose();
  });

  it('cancels indexed replay descendants in bounded chunks and keeps independent history', async () => {
    const h = harness({ maxInFlight: 256, checkpointPolicy: () => false });
    const root = h.session.submit('insert', 'root');
    const children = Array.from({ length: 130 }, () => h.session.submit('insert', 'child', { after: root }));
    const independent = h.session.submit('insert', 'independent');
    h.pump();
    h.first.ack(0);
    await root.ack;
    h.first.fail();
    await turns();
    const next = h.reopen(0);
    await turns();
    next.ack(0, { version: 0, outcomes: [{ seq: 1, status: 'refused', reason: 'missing' }] });
    await turns();
    let firstCancelled = false;
    let lastCancelled = false;
    void children[0]!.ack.then(() => { firstCancelled = true; });
    void children[129]!.ack.then(() => { lastCancelled = true; });
    await Promise.resolve();
    expect(firstCancelled).toBe(true);
    expect(lastCancelled).toBe(false);
    expect(next.edits).toHaveLength(1);
    h.pump();
    await turns();
    expect(lastCancelled).toBe(true);
    expect(next.edits.map((edit) => edit.envelope.seq)).toEqual([1, 132]);
    expect(await children[129]!.ack).toMatchObject({ status: 'cancelled', reason: 'dependency-refused' });
    next.ack(1, { version: 1, frame: { coversThroughSeq: 132, revision: 1, payload: 'independent' } });
    await turns();
    expect(await independent.ack).toMatchObject({ seq: 132, status: 'applied' });
    expect(h.events.some((event) => event.phase === 'recovered')).toBe(true);
    await h.session.dispose();
  });

  it('replays exactly once after crash before ack, after ack before checkpoint, and after checkpoint', async () => {
    for (const boundary of ['before-ack', 'after-ack', 'after-checkpoint']) {
      const h = harness({ checkpointPolicy: () => boundary === 'after-checkpoint' });
      const ticket = h.session.submit('insert', 'a');
      h.pump();
      if (boundary !== 'before-ack') {
        h.first.ack(0);
        await ticket.ack;
        h.pump();
      }
      if (boundary === 'after-checkpoint') {
        h.first.checkpoints[0]!.resolve({ state: new Uint8Array([7]), epoch: 1, version: 1, throughSeq: 1 });
        await turns();
      }
      h.first.fail();
      await turns();
      const next = h.reopen(0);
      await turns();
      if (boundary === 'after-checkpoint') {
        expect(next.edits).toHaveLength(0);
        expect(h.reopens[0]!.input.checkpoint?.throughSeq).toBe(1);
      } else {
        expect(next.edits.map((edit) => edit.envelope.seq)).toEqual([1]);
        expect(next.edits[0]!.envelope.replay).toBe(true);
        next.ack(0, { frame: { coversThroughSeq: 1, revision: 1, payload: 'a' } });
        await turns();
      }
      expect(await ticket.ack).toMatchObject({ status: 'applied', seq: 1 });
      expect(h.events.some((event) => event.phase === 'recovered')).toBe(true);
      await h.session.dispose();
    }
  });

  it('continues seq across incarnations, retains original replay seqs, and dedupes duplicate delivery', async () => {
    const h = harness();
    const first = h.session.submit('local', 'a');
    const remote = h.session.submit('remote', 'b', { lane: 'collab', after: first });
    h.pump();
    h.first.ack(0);
    h.first.ack(1);
    await h.session.flush();
    h.first.fail();
    await turns();
    const next = h.reopen(0);
    const later = h.session.submit('local', 'c');
    await turns();
    expect(later.seq).toBeUndefined();
    next.ack(0, { outcomes: [{ seq: 1, status: 'applied' }, { seq: 1, status: 'duplicate' }] });
    await turns();
    next.ack(1, { frame: { coversThroughSeq: 2, revision: 2, payload: 'ab' } });
    await turns();
    h.pump();
    expect(next.edits.map((edit) => [edit.envelope.seq, edit.envelope.replay])).toEqual([[1, true], [2, true], [3, undefined]]);
    expect(next.edits[1]!.envelope.afterSeq).toBe(1);
    expect(await first.ack).toMatchObject({ status: 'applied' });
    expect(remote.seq).toBe(2);
    await h.session.dispose();
  });

  it('recovers unknown apply outcomes, excludes the thrower, and cancels descendants', async () => {
    for (const named of [true, false]) {
      const h = harness({ maxInFlight: 2 });
      const thrower = h.session.submit('insert', 'a');
      const child = h.session.submit('insert', 'b', { after: thrower });
      const unsent = h.session.submit('insert', 'c', { after: child });
      const independent = h.session.submit('insert', 'd');
      h.pump();
      const error = new Error('apply failed');
      if (named) Object.assign(error, { name: 'CommandOutcomeUnknown', refusal: { seq: 1 } });
      h.first.edits[0]!.reply.reject(error);
      await turns();
      expect(await thrower.ack).toMatchObject({ status: 'refused', reason: 'unknown-outcome' });
      expect(await child.ack).toMatchObject({ status: 'cancelled', reason: 'dependency-refused' });
      expect(await unsent.presented).toBe('dropped');
      expect(h.reopens[0]!.input.refusedSeqs).toEqual([1, 2]);
      const next = h.reopen(0);
      await turns();
      h.pump();
      expect(next.edits).toHaveLength(1);
      expect(next.edits[0]!.envelope).toMatchObject({ seq: 3, payload: 'd' });
      expect(independent.seq).toBe(3);
      await h.session.dispose();
    }
  });

  it('leaves out a command that ends two connections and goes on with the ones behind it', async () => {
    const h = harness();
    const pending = h.session.submit('insert', 'a');
    h.pump();
    h.first.fail();
    await turns();
    const next = h.reopen(0);
    const queued = h.session.submit('insert', 'b');
    await turns();
    next.fail();
    await turns();
    expect(h.reopens[1]!.input.refusedSeqs).toEqual([1]);
    const final = h.reopen(1);
    await turns();
    expect(await pending.ack).toMatchObject({ status: 'refused', reason: 'unknown-outcome' });
    expect(await pending.presented).toBe('dropped');
    expect(h.events[h.events.length - 1]).toMatchObject({ phase: 'recovered', diverged: [1] });
    h.pump();
    await turns();
    final.ack(0, { version: 1, outcomes: [{ seq: 2, status: 'applied' }] });
    expect(await queued.ack).toMatchObject({ seq: 2, status: 'applied' });
    await h.session.dispose();
  });

  it('retries crash during replay, queues new submissions, and terminates after attempts exhaust', async () => {
    const h = harness();
    const first = h.session.submit('insert', 'a');
    const pending = h.session.submit('insert', 'b');
    h.pump();
    h.first.fail();
    await turns();
    const next = h.reopen(0);
    const queued = h.session.submit('insert', 'c');
    await turns();
    next.ack(0, { version: 1 });
    await turns();
    next.fail();
    await turns();
    expect(h.reopens).toHaveLength(2);
    expect(h.reopens[1]!.input.refusedSeqs).toEqual([]);
    const final = h.reopen(1);
    await turns();
    const failure = final.fail('trap');
    await turns();
    expect(await first.ack).toMatchObject({ seq: 1, status: 'applied' });
    expect(await pending.ack.catch((error) => error)).toBe(failure);
    expect(await queued.ack.catch((error) => error)).toBe(failure);
    expect(await pending.presented).toBe('dropped');
    expect(await queued.presented).toBe('dropped');
    expect(h.reopens).toHaveLength(2);
    expect(h.events[h.events.length - 1]?.phase).toBe('failed');
    await h.session.dispose();
  });

  it('requests full frames on a replacement after a replay connection fails with a pending request', async () => {
    const requests: Array<{
      connection: CommandConnection<string, string, string, string>;
      reply: ReturnType<typeof deferred<Ack>>;
    }> = [];
    const h = harness({ requestFullFrame(connection) {
      const reply = deferred<Ack>();
      requests.push({ connection, reply });
      return reply.promise;
    } });
    const first = h.session.submit('insert', 'a');
    const second = h.session.submit('insert', 'b');
    h.pump();
    h.first.fail();
    await turns();
    const next = h.reopen(0);
    await turns();
    next.ack(0, { frame: { coversThroughSeq: 1, revision: 1, baseRevision: 9, payload: 'a' } });
    await turns();
    expect(requests).toHaveLength(1);
    expect(next.edits).toHaveLength(2);
    next.fail();
    await turns();
    const final = h.reopen(1);
    await turns();
    final.ack(0, { frame: { coversThroughSeq: 1, revision: 1, baseRevision: 9, payload: 'a' } });
    await turns();
    expect(requests).toHaveLength(2);
    expect(requests[1]!.connection).toBe(final.connection);
    requests[0]!.reply.resolve({ ...next.connection.initial, throughSeq: 1, version: 1,
      frame: { coversThroughSeq: 1, revision: 99, payload: 'obsolete' } });
    final.ack(1, { frame: { coversThroughSeq: 2, revision: 2, baseRevision: 9, payload: 'b' } });
    await turns();
    expect(requests).toHaveLength(2);
    expect(h.session.state.presentedThroughSeq).toBe(0);
    requests[1]!.reply.resolve({ ...final.connection.initial, throughSeq: 2, version: 2,
      frame: { coversThroughSeq: 2, revision: 3, payload: 'full' } });
    expect(await first.presented).toBe('presented');
    expect(await second.presented).toBe('presented');
    expect(h.events.some((event) => event.phase === 'recovered')).toBe(true);
    await h.session.dispose();
  });

  it('cancels only the active replay call and ignores its late reply after replacement', async () => {
    const h = harness();
    const tickets = ['a', 'b', 'c'].map((payload) => h.session.submit('insert', payload));
    h.pump();
    h.first.fail();
    await turns();
    const next = h.reopen(0);
    await turns();
    next.ack(0);
    await turns();
    next.ack(1);
    await turns();
    expect(next.edits).toHaveLength(3);
    next.fail();
    await turns();
    expect(h.reopens).toHaveLength(2);
    const final = h.reopen(1);
    await turns();
    next.ack(2, { selection: 'obsolete', frame: { coversThroughSeq: 3, revision: 99, payload: 'obsolete' } });
    await turns();
    expect(h.session.state.throughSeq).toBe(0);
    expect(h.session.state.selection).toBeUndefined();
    expect(final.edits).toHaveLength(1);
    for (let index = 0; index < 3; index += 1) {
      final.ack(index, { frame: { coversThroughSeq: index + 1, revision: index + 1, payload: 'full' } });
      await turns();
    }
    expect(await Promise.all(tickets.map((ticket) => ticket.presented))).toEqual(['presented', 'presented', 'presented']);
    expect(h.events.filter((event) => event.phase === 'recovered')).toHaveLength(1);
    await h.session.dispose();
  });

  it('bypasses recorded-applied basis checks and reports replay refusal/throw divergence', async () => {
    for (const throws of [false, true]) {
      const h = harness();
      const first = h.session.submit('strict', 'a', { expectVersion: true });
      const child = h.session.submit('insert', 'b', { after: first });
      h.pump();
      h.first.ack(0);
      h.first.ack(1);
      await h.session.flush();
      h.first.fail();
      await turns();
      expect(h.reopens[0]!.input.replayAppliedSeqs).toEqual([1, 2]);
      const next = h.reopen(0);
      await turns();
      expect(next.edits[0]!.envelope).toMatchObject({ seq: 1, basis: { version: 0 }, expectVersion: true, replay: true });
      if (throws) next.edits[0]!.reply.reject(new Error('replay failed'));
      else next.ack(0, { version: 0, outcomes: [{ seq: 1, status: 'refused', reason: 'changed' }] });
      await turns();
      expect(h.events.some((event) => event.phase === 'diverged' && event.diverged.includes(1))).toBe(true);
      expect(await first.ack).toMatchObject({ status: 'applied' });
      expect(await first.presented).toBe('dropped');
      expect(await child.presented).toBe('dropped');
      expect(next.edits).toHaveLength(1);
      await h.session.dispose();
    }
  });

  it('validates checkpoints, truncates logs, preserves tombstones, and reports historyReset', async () => {
    const h = harness({ checkpointPolicy: () => true });
    const first = h.session.submit('insert', 'a');
    h.pump();
    h.first.ack(0);
    await first.ack;
    h.pump();
    h.first.checkpoints[0]!.resolve({ state: new Uint8Array([1]), epoch: 1, version: 1, throughSeq: 1 });
    await turns();
    const refused = h.session.submit('insert', 'b');
    h.pump();
    h.first.ack(1, { version: 1, outcomes: [{ seq: 2, status: 'refused', reason: 'locked' }] });
    await refused.ack;
    h.first.fail();
    await turns();
    expect(h.reopens[0]!.input.checkpoint?.state).toEqual(new Uint8Array([1]));
    expect(h.reopens[0]!.input.refusedSeqs).toEqual([2]);
    expect(h.reopens[0]!.input.replayAppliedSeqs).toEqual([]);
    const next = h.reopen(0);
    await turns();
    expect(next.edits).toHaveLength(0);
    expect(h.events.filter((event) => event.phase === 'recovered')[0]?.historyReset).toBe(true);
    await h.session.dispose();
  });

  it('rejects wrong-epoch, future-watermark, and mismatched-version checkpoints', async () => {
    for (const checkpoint of [
      { epoch: 2, version: 1, throughSeq: 1 },
      { epoch: 1, version: 1, throughSeq: 2 },
      { epoch: 1, version: 2, throughSeq: 1 },
    ]) {
      const h = harness({ checkpointPolicy: () => true });
      const ticket = h.session.submit('insert', 'a');
      h.pump();
      h.first.ack(0);
      await ticket.ack;
      h.pump();
      h.first.checkpoints[0]!.resolve({ state: new Uint8Array([1]), ...checkpoint });
      await turns();
      h.first.fail();
      await turns();
      expect(h.reopens[0]!.input.checkpoint).toBeUndefined();
      expect(h.reopens[0]!.input.replayAppliedSeqs).toEqual([1]);
      await h.session.dispose();
    }
  });

  it('retains checkpointed refusals in the epoch ledger', async () => {
    const h = harness({ checkpointPolicy: ({ applied }) => applied > 0 });
    const refused = h.session.submit('insert', 'a');
    const applied = h.session.submit('insert', 'b');
    h.pump();
    h.first.ack(0, { version: 0, outcomes: [{ seq: 1, status: 'refused', reason: 'locked' }] });
    h.first.ack(1, { version: 1 });
    await h.session.flush();
    h.pump();
    h.first.checkpoints[0]!.resolve({ state: new Uint8Array([1]), epoch: 1, version: 1, throughSeq: 2 });
    await turns();
    h.first.fail();
    await turns();
    expect(h.reopens[0]!.input.refusedSeqs).toEqual([1]);
    expect(h.reopens[0]!.input.checkpoint?.throughSeq).toBe(2);
    expect(await refused.presented).toBe('dropped');
    expect(await applied.ack).toMatchObject({ status: 'applied' });
    await h.session.dispose();
  });

  it('validates exact versions at initial and truncated checkpoint boundaries', async () => {
    for (const retained of [false, true]) {
      const h = harness({ checkpointPolicy: () => true });
      const first = h.session.submit('insert', 'a');
      h.pump();
      h.first.ack(0);
      await first.ack;
      h.pump();
      if (retained) {
        h.first.checkpoints[0]!.resolve({ state: new Uint8Array([1]), epoch: 1, version: 1, throughSeq: 1 });
        await turns();
        const second = h.session.submit('insert', 'b');
        h.pump();
        h.first.ack(1);
        await second.ack;
        h.pump();
      }
      h.first.checkpoints[retained ? 1 : 0]!.resolve({
        state: new Uint8Array([99]), epoch: 1,
        version: retained ? 2 : 1, throughSeq: retained ? 1 : 0,
      });
      await turns();
      h.first.fail();
      await turns();
      if (retained) {
        expect(h.reopens[0]!.input.checkpoint).toMatchObject({
          state: new Uint8Array([1]), version: 1, throughSeq: 1,
        });
        expect(h.reopens[0]!.input.replayAppliedSeqs).toEqual([2]);
      } else {
        expect(h.reopens[0]!.input.checkpoint).toBeUndefined();
        expect(h.reopens[0]!.input.replayAppliedSeqs).toEqual([1]);
      }
      await h.session.dispose();
    }
  });

  it('accepts a checkpoint at the exact initial boundary', async () => {
    const h = harness({ checkpointPolicy: () => true });
    const ticket = h.session.submit('insert', 'a');
    h.pump();
    h.first.ack(0);
    await ticket.ack;
    h.pump();
    h.first.checkpoints[0]!.resolve({ state: new Uint8Array([7]), epoch: 1, version: 0, throughSeq: 0 });
    await turns();
    h.first.fail();
    await turns();
    expect(h.reopens[0]!.input.checkpoint).toMatchObject({ version: 0, throughSeq: 0 });
    expect(h.reopens[0]!.input.replayAppliedSeqs).toEqual([1]);
    await h.session.dispose();
  });

  it('rejects checkpoints whose boundary version was never acknowledged', async () => {
    const h = harness({ checkpointPolicy: () => true });
    const first = h.session.submit('insert', 'a');
    const second = h.session.submit('insert', 'b');
    h.pump();
    h.first.ack(1, { version: 2, outcomes: [{ seq: 1, status: 'applied' }, { seq: 2, status: 'applied' }] });
    await first.ack;
    await second.ack;
    h.pump();
    h.first.checkpoints[0]!.resolve({ state: new Uint8Array([1]), epoch: 1, version: 1, throughSeq: 1 });
    await turns();
    h.first.fail();
    await turns();
    expect(h.reopens[0]!.input.checkpoint).toBeUndefined();
    expect(h.reopens[0]!.input.replayAppliedSeqs).toEqual([1, 2]);
    await h.session.dispose();
  });

  it('blocks descendants of already presented replay divergence across restarts', async () => {
    const h = harness({ checkpointPolicy: ({ applied }) => applied > 0 });
    const first = h.session.submit('insert', 'a');
    const child = h.session.submit('insert', 'b', { after: first });
    h.pump();
    h.first.ack(0);
    h.first.ack(1, { frame: { coversThroughSeq: 2, revision: 2, payload: 'ab' } });
    await child.presented;
    expect(await first.presented).toBe('presented');
    h.first.fail();
    await turns();
    const next = h.reopen(0);
    await turns();
    next.ack(0, { version: 0, outcomes: [{ seq: 1, status: 'refused', reason: 'changed' }] });
    await turns();
    expect(next.edits).toHaveLength(1);
    const independent = h.session.submit('insert', 'independent');
    h.pump();
    next.ack(1, { version: 1, frame: { coversThroughSeq: 3, revision: 3, payload: 'independent' } });
    await independent.ack;
    h.pump();
    next.checkpoints[0]!.resolve({ state: new Uint8Array([1]), epoch: 1, version: 1, throughSeq: 3 });
    await turns();
    const late = h.session.submit('insert', 'c', { after: child });
    let lateOutcome: unknown;
    void late.ack.then((outcome) => { lateOutcome = outcome; });
    await turns();
    expect(lateOutcome).toMatchObject({ status: 'cancelled', reason: 'dependency-refused' });
    next.fail();
    await turns();
    expect(h.reopens[1]!.input.refusedSeqs).toEqual([1, 2]);
    expect(h.reopens[1]!.input.checkpoint?.throughSeq).toBe(3);
    const again = h.reopen(1);
    await turns();
    expect(again.edits).toHaveLength(0);
    expect(await child.ack).toMatchObject({ status: 'applied' });
    await h.session.dispose();
  });

  it('validates boundary versions from reversed acknowledgements', async () => {
    const h = harness({ checkpointPolicy: () => true });
    const first = h.session.submit('insert', 'a');
    const second = h.session.submit('insert', 'b');
    h.pump();
    h.first.ack(1, { version: 2 });
    await second.ack;
    h.first.ack(0, { version: 1 });
    await first.ack;
    h.pump();
    h.first.checkpoints[0]!.resolve({ state: new Uint8Array([1]), epoch: 1, version: 0, throughSeq: 1 });
    await turns();
    h.first.fail();
    await turns();
    expect(h.reopens[0]!.input.checkpoint).toBeUndefined();
    await h.session.dispose();
  });

  it('ignores obsolete checkpoint replies and callbacks after restarting', async () => {
    const h = harness({ checkpointPolicy: () => true });
    const first = h.session.submit('insert', 'a');
    h.pump();
    h.first.ack(0);
    await first.ack;
    h.pump();
    h.first.fail();
    await turns();
    const next = h.reopen(0);
    h.first.checkpoints[0]!.resolve({ state: new Uint8Array([99]), epoch: 1, version: 1, throughSeq: 1 });
    h.first.staleFailure();
    await turns();
    expect(h.reopens).toHaveLength(1);
    expect(next.edits).toHaveLength(1);
    next.ack(0);
    await turns();
    h.first.ack(0, { version: 99, selection: 'obsolete' });
    await turns();
    expect(h.session.state.version).toBe(1);
    expect(h.session.state.selection).toBeUndefined();
    await h.session.dispose();
  });

  it('recovers eligible failure codes without re-settling promises; message/disposed do not reopen', async () => {
    for (const code of ['crash', 'trap', 'out-of-memory', 'silence', 'message', 'disposed'] as const) {
      const h = harness();
      const ticket = h.session.submit('insert', 'a');
      h.pump();
      const failure = h.first.fail(code);
      await turns();
      if (code === 'message' || code === 'disposed') {
        expect(h.reopens).toHaveLength(0);
        expect(await ticket.ack.catch((error) => error)).toBe(failure);
        expect(await ticket.presented).toBe('dropped');
      } else {
        const next = h.reopen(0);
        await turns();
        next.ack(0, { frame: { coversThroughSeq: 1, revision: 1, payload: 'a' } });
        expect(await ticket.ack).toMatchObject({ status: 'applied' });
      }
      await h.session.dispose();
    }
  });

  it('defaults checkpoint policy to 128 applied commands or one MiB of retained commands', async () => {
    for (const bytes of [false, true]) {
      const h = harness({ maxInFlight: 1, commandBytes: bytes ? () => 1024 * 1024 : undefined });
      const count = bytes ? 1 : 128;
      for (let index = 0; index < count; index += 1) {
        const ticket = h.session.submit('insert', 'a');
        h.pump();
        h.first.ack(index);
        await ticket.ack;
      }
      h.pump();
      expect(h.first.checkpoints).toHaveLength(1);
      await h.session.dispose();
    }
  });

  it('excludes non-committing applied outcomes from checkpoint counts and replayAppliedSeqs with recovery enabled', async () => {
    const samples: Array<{ applied: number; bytes: number }> = [];
    const h = harness({
      maxRecoveryAttempts: 2, maxInFlight: 1, commandBytes: () => 7,
      checkpointPolicy(stats) { samples.push(stats); return stats.applied >= 3; },
    });
    for (let index = 0; index < 3; index += 1) {
      const ticket = h.session.submit('select', 'selected');
      h.pump();
      h.first.ack(index, { version: 0, outcomes: [{ seq: index + 1, status: 'applied', committed: false }] });
      expect(await ticket.ack).toEqual({ seq: index + 1, status: 'applied', committed: false });
    }
    h.pump();
    expect(samples[samples.length - 1]).toEqual({ applied: 0, bytes: 21 });
    expect(h.first.checkpoints).toHaveLength(0);
    h.first.fail();
    await turns();
    expect(h.reopens).toHaveLength(1);
    expect(h.reopens[0]!.input.checkpoint).toBeUndefined();
    expect(h.reopens[0]!.input.replayAppliedSeqs).toEqual([]);
    expect(h.reopens[0]!.input.refusedSeqs).toEqual([]);
    const next = h.reopen(0);
    await turns();
    for (let index = 0; index < 3; index += 1) {
      expect(next.edits[index]!.envelope).toMatchObject({ seq: index + 1, replay: true });
      next.ack(index, {
        version: 0, outcomes: [{ seq: index + 1, status: 'applied', committed: false }],
        frame: { coversThroughSeq: index + 1, revision: index + 1, payload: 'selected' },
      });
      await turns();
    }
    h.pump();
    expect(samples[samples.length - 1]).toEqual({ applied: 0, bytes: 21 });
    expect(next.checkpoints).toHaveLength(0);
    expect(h.events.filter((event) => event.phase === 'recovered')).toHaveLength(1);
    await h.session.dispose();
  });

  it('drains in-flight edits and waits for individual outcomes before checkpointing', async () => {
    const h = harness({ checkpointPolicy: () => true, maxInFlight: 2 });
    const first = h.session.submit('insert', 'a');
    const second = h.session.submit('insert', 'b');
    h.pump();
    h.first.ack(1, { version: 2 });
    await second.ack;
    h.pump();
    expect(h.first.checkpoints).toHaveLength(0);
    h.first.ack(0, { version: 1 });
    await first.ack;
    h.pump();
    expect(h.first.checkpoints).toHaveLength(1);
    h.first.checkpoints[0]!.resolve({ state: new Uint8Array([2]), epoch: 1, version: 2, throughSeq: 2 });
    await turns();
    h.first.fail();
    await turns();
    expect(h.reopens[0]!.input.checkpoint?.throughSeq).toBe(2);
    expect(h.reopens[0]!.input.replayAppliedSeqs).toEqual([]);
    await h.session.dispose();
  });

  it('accounts applied commands and bytes across outcomes and checkpoint truncation', async () => {
    const samples: Array<{ applied: number; bytes: number }> = [];
    const h = harness({
      maxInFlight: 1, commandBytes: () => 7,
      checkpointPolicy(stats) { samples.push(stats); return stats.bytes >= 21; },
    });
    for (const [index, status] of (['applied', 'refused', 'noop'] as const).entries()) {
      const ticket = h.session.submit('insert', 'a');
      h.pump();
      h.first.ack(index, { version: 1, outcomes: [{ seq: index + 1, status }] });
      await ticket.ack;
    }
    h.pump();
    expect(samples[samples.length - 1]).toEqual({ applied: 1, bytes: 21 });
    h.first.checkpoints[0]!.resolve({ state: new Uint8Array([1]), epoch: 1, version: 1, throughSeq: 3 });
    await turns();
    const next = h.session.submit('insert', 'b');
    h.pump();
    h.first.ack(3, { version: 1, outcomes: [{ seq: 4, status: 'noop' }] });
    await next.ack;
    h.pump();
    expect(samples[samples.length - 1]).toEqual({ applied: 0, bytes: 7 });
    await h.session.dispose();
  });

  it('resets document recovery data on epoch replacement', async () => {
    const old = harness({ checkpointPolicy: () => true });
    const previous = old.session.submit('insert', 'old');
    old.pump();
    old.first.ack(0);
    await previous.ack;
    old.pump();
    old.first.checkpoints[0]!.resolve({ state: new Uint8Array([7]), epoch: 1, version: 1, throughSeq: 1 });
    await turns();
    await old.session.dispose();
    const replacement = worker();
    replacement.connection.initial = { ...replacement.connection.initial, session: 'new', epoch: 2, throughSeq: 1, version: 0, frame: undefined };
    const inputs: ReopenInput[] = [];
    const next = worker(1);
    next.connection.initial = { ...replacement.connection.initial, incarnation: 1 };
    const queued: Array<() => void> = [];
    const session = createWorkerEditSession({
      source: 'replacement', connection: replacement.connection,
      recovery: { reopen: (input) => { inputs.push(input); return Promise.resolve(next.connection); } },
      requestFullFrame: () => Promise.resolve(next.connection.initial),
      enqueue: (callback) => { queued.push(callback); },
      now: () => 0,
    });
    const fresh = session.submit('insert', 'fresh');
    while (queued.length) queued.shift()!();
    expect(fresh.seq).toBe(2);
    replacement.fail();
    await turns();
    expect(inputs[0]).toMatchObject({ source: 'replacement', epoch: 2, session: 'new', checkpoint: undefined });
    expect(inputs[0]!.replayAppliedSeqs).toEqual([]);
    expect(inputs[0]!.refusedSeqs).toEqual([]);
    expect(next.edits[0]!.envelope).toMatchObject({ seq: 2, payload: 'fresh', basis: { epoch: 2, version: 0 }, replay: true });
    await session.dispose();
  });

  it('retains source and checkpoint bytes across reopen-hook mutation and failed attempts', async () => {
    const first = worker();
    const bytes = new Uint8Array([4]);
    const snapshot = new Uint8Array([8]);
    const inputs: Array<{ source: number[]; checkpoint: number[] }> = [];
    const queued: Array<() => void> = [];
    const session = createWorkerEditSession({
      source: bytes, connection: first.connection,
      recovery: {
        checkpoint: (connection) => connection.client.call.checkpoint(),
        reopen(input) {
          inputs.push({ source: [...input.source], checkpoint: [...input.checkpoint!.state] });
          input.source.fill(99);
          input.checkpoint!.state.fill(99);
          return Promise.reject(new SessionFailure('crash', 'reopen failed'));
        },
      },
      checkpointPolicy: () => true, enqueue: (callback) => { queued.push(callback); },
      now: () => 0,
      requestFullFrame: () => Promise.resolve(first.connection.initial),
    });
    bytes.fill(55);
    const ticket = session.submit('insert', 'a');
    while (queued.length) queued.shift()!();
    first.ack(0);
    await ticket.ack;
    while (queued.length) queued.shift()!();
    first.checkpoints[0]!.resolve({ state: snapshot, epoch: 1, version: 1, throughSeq: 1 });
    await turns();
    snapshot.fill(55);
    first.fail();
    await turns();
    expect(inputs).toEqual([{ source: [4], checkpoint: [8] }, { source: [4], checkpoint: [8] }]);
    expect(await ticket.ack).toMatchObject({ status: 'applied' });
    await session.dispose();
  });
});
