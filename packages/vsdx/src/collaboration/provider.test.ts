import { describe, expect, it } from 'bun:test';
import { roomFullError } from '@betteroffice/shared/collaboration-errors';
import { Buffer } from 'node:buffer';
import { SessionFailure } from '@betteroffice/shared/office-session/types';
import {
  decodeAwarenessUpdate,
  decodeMessages,
  encodeAwarenessUpdate,
  encodeQueryAwareness,
  encodeSyncStep1,
  encodeSyncStep2,
  encodeUpdate,
} from './protocol';
import { PRESENCE_CLOCK_RETENTION_MS } from './presence';
import { CollaborationProvider, createAsyncCollaborationProvider } from './provider';
import type {
  CollaborationError,
  CollaborationProviderOptions,
  CollaborationReplica,
  CollaborationStatusChange,
  CollaborationTransport,
  CollaborationTransportEvent,
  CollaborationUpdateOrigin,
} from './types';

function concat(...parts: Uint8Array[]): Uint8Array {
  const output = new Uint8Array(parts.reduce((length, part) => length + part.byteLength, 0));
  let offset = 0;
  for (const part of parts) {
    output.set(part, offset);
    offset += part.byteLength;
  }
  return output;
}

function sentMessageTypes(transport: FakeTransport): string[] {
  return transport.sent.flatMap((frame) => decodeMessages(frame).map((message) => message.type));
}

function lastAwarenessFrame(transport: FakeTransport): Uint8Array {
  for (let index = transport.sent.length - 1; index >= 0; index -= 1) {
    if (decodeMessages(transport.sent[index]).some((message) => message.type === 'awareness')) {
      return transport.sent[index];
    }
  }
  throw new Error('Expected awareness frame');
}

class FakeReplica implements CollaborationReplica {
  stateVector = Uint8Array.of(7);
  stateUpdate = Uint8Array.of(8);
  applied: Uint8Array[] = [];
  remoteStateVectors: Uint8Array[] = [];
  unsubscribeCount = 0;
  disposeCount = 0;
  applyError: unknown;
  emitRemoteOnApply = false;
  private readonly listeners = new Set<
    (update: Uint8Array, origin: CollaborationUpdateOrigin) => void
  >();

  constructor(readonly clientId = 1) {}

  encodeStateVector(): Uint8Array {
    return this.stateVector;
  }

  encodeStateAsUpdate(remoteStateVector?: Uint8Array): Uint8Array {
    if (remoteStateVector) this.remoteStateVectors.push(remoteStateVector);
    return this.stateUpdate;
  }

  applyUpdate(update: Uint8Array): unknown {
    if (this.applyError) throw this.applyError;
    this.applied.push(update);
    if (this.emitRemoteOnApply) this.emit(update, 'remote');
    return undefined;
  }

  onUpdate(
    listener: (update: Uint8Array, origin: CollaborationUpdateOrigin) => void
  ): () => void {
    this.listeners.add(listener);
    let subscribed = true;
    return () => {
      if (!subscribed) return;
      subscribed = false;
      this.listeners.delete(listener);
      this.unsubscribeCount += 1;
    };
  }

  emit(update: Uint8Array, origin: CollaborationUpdateOrigin): void {
    for (const listener of [...this.listeners]) listener(update, origin);
  }

  dispose(): void {
    this.disposeCount += 1;
  }
}

class StatefulReplica implements CollaborationReplica {
  readonly clientId = 2;
  readonly state = new Set<number>();
  private readonly listeners = new Set<
    (update: Uint8Array, origin: CollaborationUpdateOrigin) => void
  >();

  encodeStateVector(): Uint8Array {
    return Uint8Array.from([...this.state].sort((left, right) => left - right));
  }

  encodeStateAsUpdate(remoteStateVector?: Uint8Array): Uint8Array {
    const remote = new Set(remoteStateVector ?? []);
    return Uint8Array.from([...this.state].filter((value) => !remote.has(value)));
  }

  applyUpdate(update: Uint8Array): void {
    for (const value of update) this.state.add(value);
    this.emit(update, 'remote');
  }

  onUpdate(
    listener: (update: Uint8Array, origin: CollaborationUpdateOrigin) => void
  ): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  edit(value: number): void {
    this.state.add(value);
    this.emit(Uint8Array.of(value), 'local');
  }

  private emit(update: Uint8Array, origin: CollaborationUpdateOrigin): void {
    for (const listener of [...this.listeners]) listener(update, origin);
  }
}

class FakeTransport implements CollaborationTransport {
  connectCount = 0;
  disconnectCount = 0;
  accept: unknown = true;
  mutateRejectedFrame = false;
  connectError: unknown;
  disconnectError: unknown;
  unsubscribeError: unknown;
  sendError: unknown;
  sent: Uint8Array[] = [];
  attempted: Uint8Array[] = [];
  readonly listenerHistory: Array<(event: CollaborationTransportEvent) => void> = [];
  private readonly listeners = new Set<(event: CollaborationTransportEvent) => void>();

  connect(): void {
    this.connectCount += 1;
    if (this.connectError) throw this.connectError;
  }

  disconnect(): void {
    this.disconnectCount += 1;
    if (this.disconnectError) throw this.disconnectError;
  }

  send(data: Uint8Array): boolean {
    if (this.sendError) throw this.sendError;
    this.attempted.push(data);
    if (this.accept === false) {
      if (this.mutateRejectedFrame) data.fill(0xff);
      return false;
    }
    if (typeof this.accept !== 'boolean') return this.accept as boolean;
    this.sent.push(data);
    return true;
  }

  onEvent(listener: (event: CollaborationTransportEvent) => void): () => void {
    this.listeners.add(listener);
    this.listenerHistory.push(listener);
    return () => {
      this.listeners.delete(listener);
      if (this.unsubscribeError) throw this.unsubscribeError;
    };
  }

  emit(event: CollaborationTransportEvent): void {
    for (const listener of [...this.listeners]) listener(event);
  }
}

function open(replica = new FakeReplica(), transport = new FakeTransport()) {
  const provider = new CollaborationProvider(replica, transport);
  provider.connect();
  transport.emit({ type: 'open' });
  return { provider, replica, transport };
}

function deferred() {
  let resolve!: () => void;
  const promise = new Promise<void>((done) => { resolve = done; });
  return { promise, resolve };
}

function openAsync(applyUpdate: (update: Uint8Array) => Promise<void>, {
  encodeStateVector = async () => Uint8Array.of(7),
  ...options
}: CollaborationProviderOptions & { encodeStateVector?: () => Promise<Uint8Array> } = {}) {
  const transport = new FakeTransport();
  const replica = new FakeReplica();
  const diff = deferred();
  let failure: SessionFailure | undefined;
  const failureListeners = new Set<(error: SessionFailure) => void>();
  const provider = createAsyncCollaborationProvider({
    clientId: replica.clientId,
    get failure() { return failure; },
    onFailure: (listener) => {
      failureListeners.add(listener);
      return () => failureListeners.delete(listener);
    },
    encodeStateVector,
    encodeStateAsUpdate: async () => replica.stateUpdate,
    encodeDiff: async () => { diff.resolve(); return Uint8Array.of(9); },
    applyUpdate,
    onUpdate: (listener) => replica.onUpdate(listener),
    onResync: () => () => {},
  }, transport, options);
  provider.connect();
  transport.emit({ type: 'open' });
  return {
    provider, transport, diff, replica,
    fail(error: SessionFailure) {
      failure = error;
      for (const listener of failureListeners) listener(error);
    },
  };
}

describe('CollaborationProvider async replica', () => {
  it('awaits a marked replica encoder that returns a thenable', async () => {
    const bytes = Uint8Array.of(7);
    const thenable = { then: (resolve: (value: Uint8Array) => void) => resolve(bytes) };
    const { provider, transport } = openAsync(async () => {}, {
      encodeStateVector: () => thenable as unknown as Promise<Uint8Array>,
    });
    try {
      await Bun.sleep(0);
      expect(transport.sent[0]).toEqual(encodeSyncStep1(bytes));
      expect(provider.status).toBe('connected');
    } finally {
      provider.destroy();
    }
  });

  it('copies reused Buffer frames and bounds queued inbound bytes', async () => {
    const release = deferred();
    const applied: number[] = [];
    const frame = Buffer.from(encodeUpdate(Uint8Array.of(1)));
    const { provider, transport } = openAsync(async ([value]) => { applied.push(value); }, {
      encodeStateVector: async () => { await release.promise; return Uint8Array.of(7); },
      maxPendingBytes: frame.byteLength,
    });
    try {
      transport.emit({ type: 'message', data: frame });
      frame[frame.byteLength - 1] = 9;
      release.resolve();
      await Bun.sleep(0);
      expect(applied).toEqual([1]);

      const errors: string[] = [];
      provider.onError(({ code }) => errors.push(code));
      transport.emit({ type: 'message', data: frame });
      transport.emit({ type: 'message', data: frame });
      expect(provider.status).toBe('disconnected');
      expect(errors).toEqual(['backpressure']);
      await Bun.sleep(0);
      expect(applied).toEqual([1]);
    } finally {
      release.resolve();
      provider.destroy();
    }
  });

  it('rejects invalid frames immediately and invalidates queued sync steps', async () => {
    for (const data of [
      Uint8Array.of(0, 2, 2, 1), Uint8Array.of(9), new Uint8Array(257),
    ]) {
      const started = deferred();
      const release = deferred();
      const applied: number[] = [];
      const { provider, transport } = openAsync(async ([value]) => {
        applied.push(value);
        started.resolve();
        await release.promise;
      }, { maxFrameBytes: 256 });
      try {
        const errors: string[] = [];
        provider.onError(({ code }) => errors.push(code));
        transport.emit({ type: 'message', data: encodeSyncStep2(Uint8Array.of(1)) });
        await started.promise;
        transport.emit({ type: 'message', data: encodeSyncStep2(Uint8Array.of(2)) });
        transport.emit({ type: 'message', data });
        expect(provider.status).toBe('disconnected');
        expect(errors).toEqual(['protocol']);
        release.resolve();
        await Bun.sleep(0);
        expect(provider.synced).toBe(false);
        expect(applied).toEqual([1]);
      } finally {
        release.resolve();
        provider.destroy();
      }
    }
  });

  it('applies SyncStep2 after malformed awareness in the same frame', async () => {
    const applied: Uint8Array[] = [];
    const update = Uint8Array.of(7);
    const { provider, transport } = openAsync(async (bytes) => { applied.push(bytes); });
    try {
      const errors: CollaborationError[] = [];
      provider.onError((error) => errors.push(error));
      transport.emit({ type: 'message', data: concat(Uint8Array.of(1, 1, 1), encodeSyncStep2(update)) });
      await Bun.sleep(0);
      expect(applied).toEqual([update]);
      expect(provider.status).toBe('connected');
      expect(provider.synced).toBe(true);
      expect(errors).toHaveLength(1);
      expect(errors[0]).toMatchObject({
        code: 'protocol',
        message: 'Invalid awareness update: Truncated varUint',
      });
    } finally {
      provider.destroy();
    }
  });

  it('holds local updates and cursor presence until both handshake frames', async () => {
    const release = deferred();
    const { provider, transport, replica } = openAsync(async () => {}, {
      encodeStateVector: async () => { await release.promise; return Uint8Array.of(7); },
    });
    try {
      provider.setCursor({ pageId: 'page:1' });
      replica.emit(Uint8Array.of(5), 'local');
      expect(transport.sent).toEqual([]);
      release.resolve();
      await Bun.sleep(0);
      expect(sentMessageTypes(transport)).toEqual([
        'sync-step-1', 'sync-step-2', 'awareness', 'query-awareness', 'update',
      ]);
      const [awareness] = decodeMessages(lastAwarenessFrame(transport));
      if (awareness.type !== 'awareness') throw new Error('Expected awareness');
      expect(decodeAwarenessUpdate(awareness.update)[0].state?.cursor).toEqual({ pageId: 'page:1' });
    } finally {
      release.resolve();
      provider.destroy();
    }
  });

  it('does not send a leave ahead of backpressured handshake frames', async () => {
    const release = deferred();
    const { provider, transport } = openAsync(async () => {}, {
      encodeStateVector: async () => { await release.promise; return Uint8Array.of(7); },
    });
    try {
      transport.accept = false;
      release.resolve();
      await Bun.sleep(0);
      expect(provider.pendingBytes).toBeGreaterThan(0);
      transport.accept = true;
      provider.disconnect();
      expect(transport.sent).toEqual([]);
    } finally {
      release.resolve();
      provider.destroy();
    }
  });

  it('awaits replies and applies inbound updates in order', async () => {
    const firstStarted = deferred();
    const releaseFirst = deferred();
    const lastStarted = deferred();
    const applied: number[] = [];
    const { provider, transport, diff } = openAsync(async ([value]) => {
      applied.push(value);
      if (value === 1) {
        firstStarted.resolve();
        await releaseFirst.promise;
      }
      if (value === 3) lastStarted.resolve();
    });
    try {
      transport.emit({ type: 'message', data: encodeSyncStep1(Uint8Array.of(7)) });
      transport.emit({ type: 'message', data: concat(
        encodeSyncStep2(Uint8Array.of(1)), encodeUpdate(Uint8Array.of(2)),
      ) });
      transport.emit({ type: 'message', data: encodeUpdate(Uint8Array.of(3)) });
      await firstStarted.promise;
      await diff.promise;
      expect(sentMessageTypes(transport).slice(0, 2)).toEqual(['sync-step-1', 'sync-step-2']);
      expect(transport.sent.flatMap((frame) => decodeMessages(frame))).toContainEqual({
        type: 'sync-step-2', update: Uint8Array.of(9),
      });
      expect(provider.synced).toBe(false);
      expect(applied).toEqual([1]);
      releaseFirst.resolve();
      await lastStarted.promise;
      expect(provider.synced).toBe(true);
      expect(applied).toEqual([1, 2, 3]);
    } finally {
      releaseFirst.resolve();
      provider.destroy();
    }
  });

  it('ignores a stale apply and queued frames when a transport reopens', async () => {
    const started = deferred();
    const release = deferred();
    const fresh = deferred();
    const applied: number[] = [];
    const { provider, transport } = openAsync(async ([value]) => {
      applied.push(value);
      if (value === 1) {
        started.resolve();
        await release.promise;
      }
      if (value === 3) fresh.resolve();
    });
    try {
      transport.emit({ type: 'message', data: encodeSyncStep2(Uint8Array.of(1)) });
      transport.emit({ type: 'message', data: encodeUpdate(Uint8Array.of(2)) });
      await started.promise;
      transport.emit({ type: 'close' });
      transport.emit({ type: 'open' });
      release.resolve();
      transport.emit({ type: 'message', data: encodeUpdate(Uint8Array.of(3)) });
      await fresh.promise;
      expect(provider.synced).toBe(false);
      expect(applied).toEqual([1, 3]);
    } finally {
      release.resolve();
      provider.destroy();
    }
  });

  it('fails the connection on worker failure with queued frames', async () => {
    const started = deferred();
    const release = deferred();
    const { provider, transport, fail } = openAsync(async () => {
      started.resolve();
      await release.promise;
    });
    try {
      const errors: CollaborationError[] = [];
      provider.onError((error) => errors.push(error));
      transport.emit({ type: 'message', data: encodeSyncStep2(Uint8Array.of(1)) });
      await started.promise;
      transport.emit({ type: 'message', data: encodeSyncStep2(Uint8Array.of(2)) });
      const failure = new SessionFailure('disposed', 'Session was disposed');
      fail(failure);
      expect(provider.status).toBe('disconnected');
      expect(errors).toMatchObject([{ code: 'replica', cause: failure }]);
      release.resolve();
      await Bun.sleep(0);
      expect(provider.synced).toBe(false);
    } finally {
      release.resolve();
      provider.destroy();
    }
  });

  it('reports a rejected worker call as a replica failure', async () => {
    for (const code of ['crash', 'trap', 'out-of-memory', 'silence'] as const) {
      const failure = new SessionFailure(code, 'Worker failed');
      const { provider, transport } = openAsync(async () => { throw failure; });
      try {
        const errors: CollaborationError[] = [];
        provider.onError((error) => errors.push(error));
        transport.emit({ type: 'message', data: encodeSyncStep2(Uint8Array.of(1)) });
        await Bun.sleep(0);
        expect(provider.status).toBe('disconnected');
        expect(provider.synced).toBe(false);
        expect(errors).toMatchObject([{ code: 'replica', cause: failure }]);
      } finally {
        provider.destroy();
      }
    }
  });
});

describe('CollaborationProvider sync', () => {
  it('rejects a Promise from an unmarked encoder synchronously', () => {
    const replica = new FakeReplica();
    replica.encodeStateVector = () => Promise.resolve(replica.stateVector) as unknown as Uint8Array;
    const transport = new FakeTransport();
    const provider = new CollaborationProvider(replica, transport);
    const errors: string[] = [];
    provider.onError(({ code }) => errors.push(code));
    try {
      provider.connect();
      transport.emit({ type: 'open' });
      expect(provider.status).toBe('disconnected');
      expect(errors).toEqual(['replica']);
      expect(transport.disconnectCount).toBe(1);
      expect(transport.sent).toEqual([]);
    } finally {
      provider.destroy();
    }
  });

  it('marks a synchronous SyncStep2 applied across a reentrant close as synced', () => {
    const replica = new Proxy(new FakeReplica(), {
      has() { throw new Error('Unexpected replica capability check'); },
    });
    const { provider, transport } = open(replica);
    try {
      replica.applyUpdate = () => transport.emit({ type: 'close' });
      transport.emit({ type: 'message', data: encodeSyncStep2(Uint8Array.of(1)) });
      expect(provider.status).toBe('connected');
      expect(provider.synced).toBe(true);
    } finally {
      provider.destroy();
    }
  });

  it('starts unsynced and sends an exact Step1 frame on open', () => {
    const replica = new FakeReplica();
    replica.stateVector = Uint8Array.of(1, 2);
    const transport = new FakeTransport();
    const provider = new CollaborationProvider(replica, transport);

    expect(provider.status).toBe('disconnected');
    expect(provider.synced).toBe(false);
    provider.connect();
    expect(provider.status).toBe('connecting');
    transport.emit({ type: 'open' });

    expect(provider.status).toBe('connected');
    expect(provider.synced).toBe(false);
    expect([...transport.sent[0]]).toEqual([0, 0, 2, 1, 2]);
    expect(sentMessageTypes(transport)).toEqual([
      'sync-step-1',
      'sync-step-2',
      'awareness',
      'query-awareness',
    ]);
    const [awareness] = decodeMessages(transport.sent[2]);
    if (awareness.type !== 'awareness') throw new Error('Expected awareness');
    expect(decodeAwarenessUpdate(awareness.update)[0].state).toMatchObject({
      clientId: 1,
      clock: 1,
      user: { name: 'Guest 1' },
      cursor: null,
    });
  });

  it('answers Step1 with a diff encoded as Step2', () => {
    const { provider, replica, transport } = open();
    transport.sent = [];
    replica.stateUpdate = Uint8Array.of(5, 6);

    transport.emit({ type: 'message', data: encodeSyncStep1(Uint8Array.of(9, 10)) });

    expect(replica.remoteStateVectors).toEqual([Uint8Array.of(9, 10)]);
    expect(transport.sent.map((frame) => [...frame])).toEqual([[0, 1, 2, 5, 6]]);
    expect(provider.synced).toBe(false);
  });

  it('applies Step2 and updates sync state', () => {
    const { provider, replica, transport } = open();
    transport.emit({ type: 'message', data: encodeSyncStep2(Uint8Array.of(4)) });
    expect(replica.applied).toEqual([Uint8Array.of(4)]);
    expect(provider.synced).toBe(true);
  });

  it('forwards only local observer updates and never echoes remote application', () => {
    const { replica, transport } = open();
    transport.sent = [];
    replica.emitRemoteOnApply = true;

    replica.emit(Uint8Array.of(1), 'local');
    replica.emit(Uint8Array.of(2), 'remote');
    transport.emit({ type: 'message', data: encodeUpdate(Uint8Array.of(3)) });

    expect(transport.sent.map((frame) => [...frame])).toEqual([[0, 2, 1, 1]]);
    expect(replica.applied).toEqual([Uint8Array.of(3)]);
  });

  it('allows an explicit reconnect after a physical close', () => {
    const { provider, transport } = open();
    transport.emit({ type: 'message', data: encodeSyncStep2(Uint8Array.of()) });
    expect(provider.synced).toBe(true);

    transport.emit({ type: 'close' });
    expect(provider.status).toBe('disconnected');
    expect(provider.synced).toBe(false);
    provider.connect();
    expect(provider.status).toBe('connecting');
    expect(transport.connectCount).toBe(2);
    transport.emit({ type: 'open' });

    expect(provider.status).toBe('connected');
    expect(provider.synced).toBe(false);
    expect(sentMessageTypes(transport)).toEqual([
      'sync-step-1',
      'sync-step-2',
      'awareness',
      'query-awareness',
      'sync-step-1',
      'sync-step-2',
      'awareness',
      'query-awareness',
    ]);
  });

  it('also accepts a transport-managed reopen on the existing subscription', () => {
    const { provider, transport } = open();
    transport.emit({ type: 'close' });
    transport.emit({ type: 'open' });

    expect(provider.status).toBe('connected');
    expect(transport.connectCount).toBe(1);
    expect(sentMessageTypes(transport)).toEqual([
      'sync-step-1',
      'sync-step-2',
      'awareness',
      'query-awareness',
      'sync-step-1',
      'sync-step-2',
      'awareness',
      'query-awareness',
    ]);
  });

  it('delegates duplicate and out-of-order updates unchanged', () => {
    const { replica, transport } = open();
    for (const value of [2, 1, 2]) {
      transport.emit({ type: 'message', data: encodeUpdate(Uint8Array.of(value)) });
    }
    expect(replica.applied).toEqual([
      Uint8Array.of(2),
      Uint8Array.of(1),
      Uint8Array.of(2),
    ]);
  });

  it('handles concatenated sync, awareness, and query-awareness messages', () => {
    const { provider, replica, transport } = open();
    transport.sent = [];
    const frame = concat(
      encodeUpdate(Uint8Array.of(3)),
      Uint8Array.of(1, 1, 0),
      Uint8Array.of(3),
      encodeSyncStep2(Uint8Array.of(4))
    );

    transport.emit({ type: 'message', data: frame });

    expect(replica.applied).toEqual([Uint8Array.of(3), Uint8Array.of(4)]);
    expect(sentMessageTypes(transport)).toEqual(['awareness']);
    const [awareness] = decodeMessages(transport.sent[0]);
    if (awareness.type !== 'awareness') throw new Error('Expected awareness');
    expect(decodeAwarenessUpdate(awareness.update)[0].state).toMatchObject({
      clientId: 1,
      clock: 2,
    });
    expect(provider.synced).toBe(true);
  });

  it('keeps document sync alive after malformed inner awareness data', () => {
    const { provider, replica, transport } = open();
    const errors: CollaborationError[] = [];
    provider.onError((error) => errors.push(error));
    transport.sent = [];
    const malformedAwareness = Uint8Array.of(1, 5, 1, 2, 1, 1, 123);

    transport.emit({
      type: 'message',
      data: concat(malformedAwareness, encodeSyncStep2(Uint8Array.of(4))),
    });
    replica.emit(Uint8Array.of(5), 'local');

    expect(provider.status).toBe('connected');
    expect(provider.synced).toBe(true);
    expect(transport.disconnectCount).toBe(0);
    expect(replica.applied).toEqual([Uint8Array.of(4)]);
    expect(sentMessageTypes(transport)).toEqual(['update']);
    expect(errors.map((error) => error.code)).toEqual(['protocol']);
  });

  it('applies remote presence clocks and explicit leave without echoing local state', () => {
    const { provider, transport } = open();
    const changes: number[][] = [];
    provider.onPresence((peers) =>
      changes.push(peers.map((peer) => peer.state.clientId))
    );
    const state = {
      clientId: 2,
      clock: 3,
      user: { name: 'Calm Fox', color: '#2E7D32' },
      cursor: { pageId: 'page-a', shapeId: 'shape-b' },
    };

    transport.emit({
      type: 'message',
      data: encodeAwarenessUpdate([{ clientId: 2, clock: 3, state }]),
    });
    transport.emit({
      type: 'message',
      data: encodeAwarenessUpdate([
        { clientId: 2, clock: 2, state: { ...state, clock: 2 } },
      ]),
    });
    transport.emit({
      type: 'message',
      data: encodeAwarenessUpdate([{ clientId: 1, clock: 99, state: null }]),
    });
    transport.emit({
      type: 'message',
      data: encodeAwarenessUpdate([{ clientId: 2, clock: 4, state: null }]),
    });

    expect(changes).toEqual([[], [2], []]);
    expect(provider.peers).toEqual([]);
  });

  it('accepts a recreated provider with the same client id after clock retention expires', () => {
    const originalDateNow = Date.now;
    let now = 1_000;
    Date.now = () => now;
    const receiverReplica = new FakeReplica();
    const receiverTransport = new FakeTransport();
    const receiver = new CollaborationProvider(receiverReplica, receiverTransport);
    const senderReplica = new FakeReplica(2);
    const firstSenderTransport = new FakeTransport();
    const firstSender = new CollaborationProvider(senderReplica, firstSenderTransport);
    let secondSender: CollaborationProvider | undefined;

    try {
      receiver.connect();
      receiverTransport.emit({ type: 'open' });
      firstSender.connect();
      firstSenderTransport.emit({ type: 'open' });
      firstSenderTransport.emit({ type: 'message', data: encodeQueryAwareness() });
      firstSenderTransport.emit({ type: 'message', data: encodeQueryAwareness() });
      receiverTransport.emit({
        type: 'message',
        data: lastAwarenessFrame(firstSenderTransport),
      });
      expect(receiver.peers[0].state).toMatchObject({ clientId: 2, clock: 3 });

      firstSender.destroy();
      now += PRESENCE_CLOCK_RETENTION_MS;
      const retained = (
        receiver as unknown as {
          remotePresence: {
            expire(now: number): boolean;
            trackedIdCount: number;
          };
        }
      ).remotePresence;
      expect(retained.expire(now)).toBe(true);
      expect(retained.trackedIdCount).toBe(0);
      expect(receiver.peers).toEqual([]);

      const secondSenderTransport = new FakeTransport();
      secondSender = new CollaborationProvider(senderReplica, secondSenderTransport);
      secondSender.connect();
      secondSenderTransport.emit({ type: 'open' });
      receiverTransport.emit({
        type: 'message',
        data: lastAwarenessFrame(secondSenderTransport),
      });

      expect(receiver.peers[0].state).toMatchObject({ clientId: 2, clock: 1 });
    } finally {
      secondSender?.destroy();
      firstSender.destroy();
      receiver.destroy();
      Date.now = originalDateNow;
    }
  });

  it('coalesces cursor changes and sends the latest shape', async () => {
    const { provider, transport } = open();
    transport.sent = [];

    provider.setCursor({ pageId: 'page-a', shapeId: 'shape-a' });
    provider.setCursor({ pageId: 'page-a', shapeId: 'shape-b' });
    await Bun.sleep(90);

    expect(sentMessageTypes(transport)).toEqual(['awareness']);
    const [awareness] = decodeMessages(transport.sent[0]);
    if (awareness.type !== 'awareness') throw new Error('Expected awareness');
    expect(decodeAwarenessUpdate(awareness.update)[0].state?.cursor).toEqual({
      pageId: 'page-a',
      shapeId: 'shape-b',
    });
    provider.destroy();
  });

  it('truncates an overlength local name and keeps document sync alive', () => {
    const replica = new FakeReplica();
    const transport = new FakeTransport();
    const provider = new CollaborationProvider(replica, transport, {
      user: { name: 'n'.repeat(2000) },
    });
    const errors: CollaborationError[] = [];
    provider.onError((error) => errors.push(error));
    provider.connect();
    transport.emit({ type: 'open' });

    const [announced] = decodeMessages(transport.sent[2]);
    if (announced.type !== 'awareness') throw new Error('Expected awareness');
    expect(decodeAwarenessUpdate(announced.update)[0].state?.user.name).toHaveLength(1024);

    transport.sent = [];
    transport.emit({ type: 'message', data: encodeSyncStep2(Uint8Array.of(4)) });
    replica.emit(Uint8Array.of(5), 'local');

    expect(provider.status).toBe('connected');
    expect(provider.synced).toBe(true);
    expect(transport.disconnectCount).toBe(0);
    expect(replica.applied).toEqual([Uint8Array.of(4)]);
    expect(sentMessageTypes(transport)).toEqual(['update']);
    expect(errors).toEqual([]);
    provider.destroy();
  });

  it('drops an overlength cursor identifier without touching the connection', async () => {
    const { provider, replica, transport } = open();
    const errors: CollaborationError[] = [];
    provider.onError((error) => errors.push(error));
    transport.sent = [];

    provider.setCursor({ pageId: 'page-a', shapeId: 'shape-a' });
    provider.setCursor({ pageId: 'page-a', shapeId: 's'.repeat(2000) });
    await Bun.sleep(90);

    expect(errors.map((error) => error.code)).toEqual(['protocol']);
    expect(errors[0].message).toContain('cursor dropped');
    expect(sentMessageTypes(transport)).toEqual(['awareness']);
    const [awareness] = decodeMessages(transport.sent[0]);
    if (awareness.type !== 'awareness') throw new Error('Expected awareness');
    expect(decodeAwarenessUpdate(awareness.update)[0].state?.cursor).toBeNull();

    transport.sent = [];
    transport.emit({ type: 'message', data: encodeSyncStep2(Uint8Array.of(4)) });
    replica.emit(Uint8Array.of(5), 'local');

    expect(provider.status).toBe('connected');
    expect(provider.synced).toBe(true);
    expect(transport.disconnectCount).toBe(0);
    expect(replica.applied).toEqual([Uint8Array.of(4)]);
    expect(sentMessageTypes(transport)).toEqual(['update']);
    provider.destroy();
  });

  it('keeps the connection open when local presence cannot be encoded', () => {
    const replica = new FakeReplica();
    const transport = new FakeTransport();
    const provider = new CollaborationProvider(replica, transport, { maxFrameBytes: 20 });
    const errors: CollaborationError[] = [];
    provider.onError((error) => errors.push(error));
    provider.connect();
    transport.emit({ type: 'open' });

    expect(errors.map((error) => error.code)).toEqual(['protocol']);
    expect(errors[0].message).toContain('Failed to encode awareness update');
    expect(sentMessageTypes(transport)).toEqual(['sync-step-1', 'sync-step-2', 'query-awareness']);

    transport.emit({ type: 'message', data: encodeSyncStep2(Uint8Array.of(4)) });
    replica.emit(Uint8Array.of(5), 'local');

    expect(provider.status).toBe('connected');
    expect(provider.synced).toBe(true);
    expect(transport.disconnectCount).toBe(0);
    expect(replica.applied).toEqual([Uint8Array.of(4)]);
    expect(sentMessageTypes(transport)).toEqual([
      'sync-step-1',
      'sync-step-2',
      'query-awareness',
      'update',
    ]);
  });

  it('stops presence once the awareness clock is exhausted and keeps syncing', () => {
    const { provider, replica, transport } = open();
    const errors: CollaborationError[] = [];
    provider.onError((error) => errors.push(error));
    (provider as unknown as { localClock: number }).localClock = Number.MAX_SAFE_INTEGER;
    transport.sent = [];

    transport.emit({ type: 'message', data: encodeQueryAwareness() });
    transport.emit({ type: 'message', data: encodeQueryAwareness() });

    expect(errors.map((error) => error.code)).toEqual(['protocol']);
    expect(errors[0].message).toContain('Awareness clock');
    expect(sentMessageTypes(transport)).toEqual([]);

    transport.emit({ type: 'message', data: encodeSyncStep2(Uint8Array.of(4)) });
    replica.emit(Uint8Array.of(5), 'local');

    expect(provider.status).toBe('connected');
    expect(provider.synced).toBe(true);
    expect(transport.disconnectCount).toBe(0);
    expect(replica.applied).toEqual([Uint8Array.of(4)]);
    expect(sentMessageTypes(transport)).toEqual(['update']);
    provider.destroy();
  });
});

describe('CollaborationProvider transport flow control', () => {
  it('queues on backpressure and drains frames in order', () => {
    const { provider, replica, transport } = open();
    transport.sent = [];
    transport.accept = false;
    replica.emit(Uint8Array.of(1), 'local');
    replica.emit(Uint8Array.of(2), 'local');

    expect(provider.pendingBytes).toBe(8);
    expect(transport.sent).toEqual([]);
    transport.accept = true;
    transport.emit({ type: 'drain' });

    expect(provider.pendingBytes).toBe(0);
    expect(transport.sent.map((frame) => [...frame])).toEqual([
      [0, 2, 1, 1],
      [0, 2, 1, 2],
    ]);
  });

  it('keeps owned queue bytes when a rejecting transport mutates its argument', () => {
    const { provider, replica, transport } = open();
    transport.sent = [];
    transport.accept = false;
    transport.mutateRejectedFrame = true;
    replica.emit(Uint8Array.of(5), 'local');

    transport.accept = true;
    transport.emit({ type: 'drain' });
    expect(provider.pendingBytes).toBe(0);
    expect(transport.sent.map((frame) => [...frame])).toEqual([[0, 2, 1, 5]]);
  });

  it('fails on overflow and converges through a fresh state-vector handshake', () => {
    const replica = new StatefulReplica();
    const server = new StatefulReplica();
    const transport = new FakeTransport();
    const provider = new CollaborationProvider(replica, transport, { maxPendingBytes: 4 });
    const errors: CollaborationError[] = [];
    provider.onError((error) => errors.push(error));
    provider.connect();
    transport.emit({ type: 'open' });
    transport.sent = [];
    transport.accept = false;

    replica.edit(1);
    replica.edit(2);
    expect(provider.pendingBytes).toBe(0);
    expect(provider.status).toBe('disconnected');
    expect(provider.synced).toBe(false);
    expect(transport.disconnectCount).toBe(1);
    expect(errors.map((error) => error.code)).toEqual(['backpressure']);

    transport.accept = true;
    provider.connect();
    transport.emit({ type: 'open' });
    transport.sent = [];
    transport.emit({ type: 'message', data: encodeSyncStep1(server.encodeStateVector()) });

    expect(transport.sent.map((frame) => [...frame])).toEqual([[0, 1, 2, 1, 2]]);
    const [message] = decodeMessages(transport.sent[0]);
    expect(message.type).toBe('sync-step-2');
    if (message.type === 'sync-step-2') server.applyUpdate(message.update);
    expect([...server.state]).toEqual([...replica.state]);
  });

  it('fails instead of dropping a frame when send returns a non-boolean', () => {
    const { provider, replica, transport } = open();
    const errors: CollaborationError[] = [];
    provider.onError((error) => errors.push(error));
    transport.accept = undefined;

    replica.emit(Uint8Array.of(1), 'local');

    expect(provider.status).toBe('disconnected');
    expect(provider.synced).toBe(false);
    expect(transport.disconnectCount).toBe(1);
    expect(errors.map((error) => error.code)).toEqual(['transport']);
  });

  it('drops pending frames on close and resynchronizes on reopen', () => {
    const { provider, replica, transport } = open();
    transport.accept = false;
    replica.emit(Uint8Array.of(1), 'local');
    expect(provider.pendingBytes).toBe(4);

    transport.emit({ type: 'close' });
    expect(provider.pendingBytes).toBe(0);
    transport.accept = true;
    transport.sent = [];
    transport.emit({ type: 'open' });
    expect(sentMessageTypes(transport)).toEqual([
      'sync-step-1',
      'sync-step-2',
      'awareness',
      'query-awareness',
    ]);
  });
});

describe('CollaborationProvider errors and ownership', () => {
  it('fails closed on malformed, unknown, auth, and oversized frames', () => {
    const cases = [
      Uint8Array.of(0, 2, 2, 1),
      Uint8Array.of(9),
      Uint8Array.of(2, 0, 3, 110, 111, 112),
      new Uint8Array(257),
    ];

    for (const data of cases) {
      const replica = new FakeReplica();
      const transport = new FakeTransport();
      const provider = new CollaborationProvider(replica, transport, { maxFrameBytes: 256 });
      const errors: CollaborationError[] = [];
      provider.onError((error) => errors.push(error));
      provider.connect();
      transport.emit({ type: 'open' });
      transport.emit({ type: 'message', data });

      expect(provider.status).toBe('disconnected');
      expect(provider.synced).toBe(false);
      expect(transport.disconnectCount).toBe(1);
      expect(errors.map((error) => error.code)).toEqual(['protocol']);
      if (data[0] === 2) expect(errors[0].message).toContain('Authentication denied: nop');
    }
  });

  it('fails before processing a concatenated message flood', () => {
    const replica = new FakeReplica();
    const transport = new FakeTransport();
    const provider = new CollaborationProvider(replica, transport, { maxMessagesPerFrame: 4 });
    const errors: CollaborationError[] = [];
    provider.onError((error) => errors.push(error));
    provider.connect();
    transport.emit({ type: 'open' });
    transport.sent = [];

    transport.emit({ type: 'message', data: new Uint8Array(5).fill(3) });

    expect(transport.sent).toEqual([]);
    expect(provider.status).toBe('disconnected');
    expect(errors[0].message).toContain('Frame exceeds 4 messages');
  });

  it('normalizes transport and replica failures and fails closed', () => {
    const send = open();
    const sendErrors: CollaborationError[] = [];
    send.provider.onError((error) => sendErrors.push(error));
    send.transport.sendError = new Error('blocked');
    send.replica.emit(Uint8Array.of(1), 'local');
    expect(sendErrors.map((error) => error.code)).toEqual(['transport']);
    expect(send.provider.status).toBe('disconnected');

    const transportEvent = open();
    const transportErrors: CollaborationError[] = [];
    transportEvent.provider.onError((error) => transportErrors.push(error));
    transportEvent.transport.emit({ type: 'error', error: 'socket failed' });
    expect(transportErrors.map((error) => error.code)).toEqual(['transport']);
    expect(transportEvent.provider.status).toBe('disconnected');

    const apply = open();
    const applyErrors: CollaborationError[] = [];
    apply.provider.onError((error) => applyErrors.push(error));
    apply.replica.applyError = new Error('bad update');
    apply.transport.emit({ type: 'message', data: encodeSyncStep2(Uint8Array.of(2)) });
    expect(applyErrors.map((error) => error.code)).toEqual(['replica']);
    expect(apply.provider.status).toBe('disconnected');
    expect(apply.provider.synced).toBe(false);
  });

  it('normalizes synchronous connect failures and returns to disconnected', () => {
    const replica = new FakeReplica();
    const transport = new FakeTransport();
    transport.connectError = new Error('offline');
    const provider = new CollaborationProvider(replica, transport);
    const errors: CollaborationError[] = [];
    provider.onError((error) => errors.push(error));

    provider.connect();
    expect(provider.status).toBe('disconnected');
    expect(errors).toHaveLength(1);
    expect(errors[0].code).toBe('transport');
    expect(errors[0].cause).toBe(transport.connectError);
    expect(transport.disconnectCount).toBe(1);
  });

  it('copies incoming frame bytes before applying them', () => {
    const { replica, transport } = open();
    const frame = encodeUpdate(Uint8Array.of(4, 5));
    transport.emit({ type: 'message', data: frame });
    frame.fill(9);
    expect(replica.applied).toEqual([Uint8Array.of(4, 5)]);
  });

  it.each([
    ['sync', 'open', 'Failed to publish replica state'],
    ['async', 'open', 'Replica operation failed'],
    ['sync', 'resync', 'Failed to resync replica'],
    ['async', 'resync', 'Replica operation failed'],
    ['sync', 'resync vector', 'Failed to resync replica'],
    ['async', 'resync vector', 'Replica operation failed'],
  ])('reports an oversized %s %s frame once', async (kind, route, context) => {
    const replica = new FakeReplica();
    const transport = new FakeTransport();
    const options = { maxFrameBytes: 256 };
    let resync!: () => void;
    const onResync = (listener: () => void) => { resync = listener; return () => {}; };
    const provider = kind === 'async'
      ? createAsyncCollaborationProvider({
          clientId: replica.clientId, failure: undefined, onFailure: () => () => {},
          encodeStateVector: async () => replica.stateVector,
          encodeStateAsUpdate: async () => replica.stateUpdate,
          encodeDiff: async () => replica.stateUpdate,
          applyUpdate: async () => {}, onUpdate: () => () => {},
          onResync: listener => onResync(() => listener({ update: replica.stateUpdate })),
        }, transport, options)
      : new CollaborationProvider(Object.assign(replica, { onResync }), transport, options);
    const errors: CollaborationError[] = [];
    provider.onError(error => errors.push(error));
    try {
      if (route === 'open') replica.stateUpdate = new Uint8Array(256);
      provider.connect();
      transport.emit({ type: 'open' });
      if (kind === 'async') await Bun.sleep(0);
      if (route !== 'open') {
        expect(provider.status).toBe('connected');
        if (route === 'resync vector') replica.stateVector = new Uint8Array(256);
        else replica.stateUpdate = new Uint8Array(256);
        resync();
        if (kind === 'async') await Bun.sleep(0);
      }
      const diagnostic = `${context}: Frame exceeds 256 bytes`;
      expect(errors).toHaveLength(1);
      expect(errors[0].code).toBe('replica');
      if (route === 'resync vector') expect(errors[0].message).toBe(diagnostic);
      else {
        expect(errors[0].message).toBe('This document is too large to be edited together.');
        expect((errors[0].cause as Error).message).toBe(diagnostic);
      }
      expect(provider.status).toBe('disconnected');
    } finally { provider.destroy(); }
  });

  it.each([
    ['SyncStep2', 'This document is too large to be edited together.'],
    ['update', 'This change is too large to be shared. Your changes are no longer shared.'],
  ])('enforces outbound frame limits for %s', (frame, message) => {
    const replica = new FakeReplica();
    const transport = new FakeTransport();
    const provider = new CollaborationProvider(replica, transport, { maxFrameBytes: 256 });
    const errors: CollaborationError[] = [];
    provider.onError((error) => errors.push(error));
    provider.connect();
    transport.emit({ type: 'open' });
    const update = new Uint8Array(253);
    if (frame === 'SyncStep2') {
      replica.stateUpdate = update;
      transport.emit({ type: 'message', data: encodeSyncStep1(Uint8Array.of(0)) });
    } else {
      transport.emit({ type: 'message', data: encodeSyncStep2(Uint8Array.of(0, 0)) });
      expect(provider.synced).toBe(true);
      replica.emit(update, 'local');
    }
    replica.emit(update, 'local');
    expect(errors).toHaveLength(1);
    expect(errors[0]).toMatchObject({ code: 'protocol', message });
    expect((errors[0].cause as Error).message).toBe(`Failed to encode ${frame}: Frame exceeds 256 bytes`);
    expect(provider.status).toBe('disconnected');
    expect(transport.disconnectCount).toBe(1);
    provider.destroy();
  });
});

describe('CollaborationProvider lifecycle', () => {
  it('broadcasts an explicit leave before disconnecting', () => {
    const { provider, transport } = open();
    transport.sent = [];

    provider.disconnect();

    expect(sentMessageTypes(transport)).toEqual(['awareness']);
    const [awareness] = decodeMessages(transport.sent[0]);
    if (awareness.type !== 'awareness') throw new Error('Expected awareness');
    expect(decodeAwarenessUpdate(awareness.update)).toEqual([
      { clientId: 1, clock: 2, state: null },
    ]);
    expect(transport.disconnectCount).toBe(1);
  });

  it('attempts an explicit leave while queued frames remain backpressured', () => {
    const { provider, replica, transport } = open();
    transport.sent = [];
    transport.attempted = [];
    transport.accept = false;
    replica.emit(Uint8Array.of(9), 'local');
    expect(provider.pendingBytes).toBe(4);
    transport.attempted = [];

    provider.destroy();

    expect(transport.attempted).toHaveLength(1);
    const [awareness] = decodeMessages(transport.attempted[0]);
    if (awareness.type !== 'awareness') throw new Error('Expected awareness');
    expect(decodeAwarenessUpdate(awareness.update)).toEqual([
      { clientId: 1, clock: 2, state: null },
    ]);
    expect(provider.pendingBytes).toBe(0);
    expect(provider.status).toBe('destroyed');
    expect(transport.disconnectCount).toBe(1);
  });

  for (const [code, ended, event] of [
    ['transport', 'retry', { type: 'error', error: new Error('offline') }],
    ['transport', 'reload', { type: 'error', error: roomFullError() }],
    ['protocol', 'reload', { type: 'message', data: Uint8Array.of(0xff) }],
    ['replica', 'reload', { type: 'message', data: encodeSyncStep2(Uint8Array.of(1)) }],
    ['backpressure', 'retry', undefined],
  ] as const) {
    it(`reports ${ended} before the ${code} error`, () => {
      const replica = new FakeReplica();
      const transport = new FakeTransport();
      const provider = new CollaborationProvider(replica, transport, { maxPendingBytes: 0 });
      const events: Array<CollaborationStatusChange | string> = [];
      provider.onStatus((change) => events.push(change));
      provider.onError((error) => events.push(error.code));
      transport.accept = code !== 'backpressure';
      if (code === 'replica') replica.applyError = new Error('merge refused');
      provider.connect();
      transport.emit({ type: 'open' });
      if (event) transport.emit(event);
      expect(events).toEqual([
        { status: 'connecting', synced: false },
        { status: 'connected', synced: false },
        { status: 'disconnected', synced: false, ended },
        code,
      ]);
      expect(provider.ended).toBe(ended);
      provider.disconnect();
      expect(provider.ended).toBeUndefined();
      expect(events[events.length - 1]).toEqual({ status: 'disconnected', synced: false });
      provider.destroy();
    });
  }

  it('hides an end from later listeners when an earlier one connects again', () => {
    const transport = new FakeTransport();
    const provider = new CollaborationProvider(new FakeReplica(), transport);
    provider.onStatus((change) => { if (change.ended) provider.connect(); });
    const later: CollaborationStatusChange[] = [];
    provider.onStatus((change) => later.push(change));
    provider.connect();
    transport.emit({ type: 'open' });
    transport.emit({ type: 'error', error: new Error('offline') });
    expect(later).toEqual([
      { status: 'connecting', synced: false },
      { status: 'connected', synced: false },
      { status: 'connecting', synced: false },
    ]);
    expect(provider.ended).toBeUndefined();
    provider.destroy();
  });

  it('emits connection and initial-sync status changes', () => {
    const replica = new FakeReplica();
    const transport = new FakeTransport();
    const provider = new CollaborationProvider(replica, transport);
    const changes: CollaborationStatusChange[] = [];
    const snapshots: Array<CollaborationStatusChange['ended']> = [];
    provider.onStatus((change) => {
      changes.push({ ...change });
      snapshots.push(provider.ended);
    });

    provider.connect();
    transport.emit({ type: 'open' });
    transport.emit({ type: 'message', data: encodeSyncStep2(Uint8Array.of()) });
    transport.emit({ type: 'close', reason: 'network' });
    transport.emit({ type: 'close' });
    transport.emit({ type: 'error', error: new Error('offline') });
    provider.connect();
    provider.disconnect();
    provider.destroy();

    expect(changes).toStrictEqual([
      { status: 'connecting', synced: false },
      { status: 'connected', synced: false },
      { status: 'connected', synced: true },
      { status: 'disconnected', synced: false },
      { status: 'disconnected', synced: false, ended: 'retry' },
      { status: 'connecting', synced: false },
      { status: 'disconnected', synced: false },
      { status: 'destroyed', synced: false },
    ]);
    expect(snapshots).toEqual(changes.map((change) => change.ended));
  });

  it('unsubscribes status and error listeners independently', () => {
    const replica = new FakeReplica();
    const transport = new FakeTransport();
    const provider = new CollaborationProvider(replica, transport);
    const changes: CollaborationStatusChange[] = [];
    const errors: CollaborationError[] = [];
    const offStatus = provider.onStatus((change) => changes.push(change));
    const offError = provider.onError((error) => errors.push(error));
    offStatus();
    offError();

    provider.connect();
    transport.emit({ type: 'error', error: new Error('ignored') });
    expect(changes).toEqual([]);
    expect(errors).toEqual([]);
  });

  it('keeps duplicate status and error subscriptions independent', () => {
    const replica = new FakeReplica();
    const transport = new FakeTransport();
    const provider = new CollaborationProvider(replica, transport);
    let statusCalls = 0;
    let errorCalls = 0;
    const statusListener = () => {
      statusCalls += 1;
    };
    const errorListener = () => {
      errorCalls += 1;
    };
    const offStatusFirst = provider.onStatus(statusListener);
    provider.onStatus(statusListener);
    const offErrorFirst = provider.onError(errorListener);
    provider.onError(errorListener);
    offStatusFirst();
    offErrorFirst();

    provider.connect();
    expect(statusCalls).toBe(1);
    transport.emit({ type: 'open' });
    transport.emit({ type: 'message', data: Uint8Array.of(9) });

    expect(errorCalls).toBe(1);
  });

  it('cannot regress from destroyed during a reentrant cleanup error', () => {
    const replica = new FakeReplica();
    const transport = new FakeTransport();
    const provider = new CollaborationProvider(replica, transport);
    transport.unsubscribeError = new Error('unsubscribe failed');
    provider.onError(() => provider.destroy());
    provider.connect();

    provider.disconnect();

    expect(provider.status).toBe('destroyed');
    provider.connect();
    expect(transport.connectCount).toBe(1);
  });

  it('ignores stale callbacks from an earlier connection attempt', () => {
    const replica = new FakeReplica();
    const transport = new FakeTransport();
    const provider = new CollaborationProvider(replica, transport);
    provider.connect();
    const staleListener = transport.listenerHistory[0];
    provider.disconnect();
    provider.connect();

    staleListener({ type: 'open' });
    staleListener({ type: 'message', data: encodeUpdate(Uint8Array.of(9)) });
    expect(transport.sent).toEqual([]);
    expect(replica.applied).toEqual([]);

    transport.emit({ type: 'open' });
    expect(sentMessageTypes(transport)).toEqual([
      'sync-step-1',
      'sync-step-2',
      'awareness',
      'query-awareness',
    ]);
  });

  it('makes connect, disconnect, and destroy idempotent without disposing the replica', () => {
    const replica = new FakeReplica();
    const transport = new FakeTransport();
    const provider = new CollaborationProvider(replica, transport);

    provider.connect();
    provider.connect();
    expect(transport.connectCount).toBe(1);
    provider.disconnect();
    provider.disconnect();
    expect(transport.disconnectCount).toBe(1);
    provider.destroy();
    provider.destroy();
    provider.connect();

    expect(provider.status).toBe('destroyed');
    expect(provider.synced).toBe(false);
    expect(replica.unsubscribeCount).toBe(1);
    expect(replica.disposeCount).toBe(0);
    expect(transport.connectCount).toBe(1);
    expect(transport.disconnectCount).toBe(1);
  });
});
