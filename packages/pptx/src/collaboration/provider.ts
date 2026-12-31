import {
  CHANGE_TOO_LARGE,
  DOCUMENT_TOO_LARGE,
  connectionRecovery,
  createErrorNormalizer,
} from '@betteroffice/shared/collaboration-errors';
import { PipedCollaboration } from '@betteroffice/shared/collaboration-pipe/main';
import type { PipeArrival } from '@betteroffice/shared/collaboration-pipe/worker';
import { collaborationPipeFor } from './asyncReplica';
import {
  decodeAwarenessUpdate,
  decodeMessages,
  DEFAULT_MAX_FRAME_BYTES,
  DEFAULT_MAX_MESSAGES_PER_FRAME,
  encodeAwarenessUpdate,
  encodeQueryAwareness,
  encodeSyncStep1,
  encodeSyncStep2,
  encodeUpdate,
  parseSyncRequest,
  withOpenSyncRequest,
  withoutDocumentFingerprint,
} from './protocol';
import {
  MAX_AWARENESS_STRING_LENGTH,
  encodablePresenceCursor,
  PRESENCE_CURSOR_INTERVAL_MS,
  PRESENCE_HEARTBEAT_MS,
  PresencePeers,
  presenceUser,
  samePresenceCursor,
} from './presence';
import {
  CollaborationError,
  type CollaborationErrorListener,
  type CollaborationProviderOptions,
  type AsyncCollaborationReplica,
  type CollaborationReplica,
  type CollaborationStatus,
  type CollaborationStatusChange,
  type CollaborationStatusListener,
  type CollaborationTransport,
  type CollaborationTransportEvent,
  type PptxPresenceCursor,
  type PptxPresenceListener,
  type PptxPresencePeer,
  type PptxPresenceState,
  type PptxPresenceUser,
} from './types';

const DEFAULT_MAX_PENDING_BYTES = 16 * 1024 * 1024;
const MAX_UPDATE_BATCH_BYTES = 16 * 1024 * 1024;

type ChunkedReplica = AsyncCollaborationReplica & {
  applyUpdateChunks?(updates: readonly Uint8Array[]): Promise<unknown>;
};
type IncomingFrame = { token: number; data: Uint8Array };

function validateLimit(name: string, value: number, allowZero: boolean): number {
  if (!Number.isSafeInteger(value) || value < (allowZero ? 0 : 1)) {
    throw new RangeError(`${name} must be ${allowZero ? 'a non-negative' : 'a positive'} integer`);
  }
  return value;
}

const normalizeError = createErrorNormalizer(CollaborationError);

function requireBytes(value: unknown, operation: string): Uint8Array {
  if (!(value instanceof Uint8Array)) {
    throw new TypeError(`${operation} must return a Uint8Array`);
  }
  return value.slice();
}

function unrefTimer(timer: ReturnType<typeof setTimeout>): void {
  if (typeof timer === 'object' && timer && 'unref' in timer) {
    (timer as { unref(): void }).unref();
  }
}

function requireClientId(value: number): number {
  if (!Number.isSafeInteger(value) || value < 0) {
    throw new RangeError('Replica clientId must be a non-negative safe integer');
  }
  return value;
}

function normalizeCursor(cursor: PptxPresenceCursor | null): PptxPresenceCursor | null {
  if (cursor === null) return null;
  if (!cursor || typeof cursor.slideId !== 'string' || cursor.slideId.length === 0) {
    throw new TypeError('Presence cursor slideId must be a non-empty string');
  }
  if (
    cursor.shapeId !== undefined &&
    (typeof cursor.shapeId !== 'string' || cursor.shapeId.length === 0)
  ) {
    throw new TypeError('Presence cursor shapeId must be a non-empty string');
  }
  return cursor.shapeId
    ? { slideId: cursor.slideId, shapeId: cursor.shapeId }
    : { slideId: cursor.slideId };
}

const arrivals = new WeakMap<CollaborationProvider, () => PipeArrival>();
const leaves = new WeakMap<CollaborationProvider, () => { clock: number; frame: Uint8Array } | null>();

/** @internal */
export function providerArrival(provider: CollaborationProvider): PipeArrival {
  return arrivals.get(provider)!();
}

/** @internal */
export function providerLeave(provider: CollaborationProvider): { clock: number; frame: Uint8Array } | null {
  return leaves.get(provider)!();
}

export class CollaborationProvider {
  private readonly piped: PipedCollaboration<CollaborationError, PptxPresenceCursor, PptxPresencePeer> | undefined;
  private openEpoch = 0;
  private readonly replica: CollaborationReplica | AsyncCollaborationReplica;
  private readonly transport: CollaborationTransport;
  private readonly maxFrameBytes: number;
  private readonly maxMessagesPerFrame: number;
  private readonly maxPendingBytes: number;
  private readonly localClientId: number;
  private readonly localUser: PptxPresenceUser;
  private readonly remotePresence: PresencePeers;
  private readonly statusListeners = new Map<number, CollaborationStatusListener>();
  private readonly errorListeners = new Map<number, CollaborationErrorListener>();
  private readonly presenceListeners = new Map<number, PptxPresenceListener>();
  private readonly pendingFrames: Uint8Array[] = [];
  private unsubscribeReplica: () => void;
  private unsubscribeTransport: () => void = () => {};
  private hasTransportSubscription = false;
  private connectionStatus: CollaborationStatus = 'disconnected';
  private isSynced = false;
  private connectionEnded: CollaborationStatusChange['ended'];
  private statusRevision = 0;
  private wantsConnection = false;
  private isOpen = false;
  private isDestroyed = false;
  private epoch = 0;
  private connectAttempt = 0;
  private nextListenerId = 0;
  private queuedBytes = 0;
  private readonly incoming: IncomingFrame[] = [];
  private incomingBytes = 0;
  private incomingBusy = false;
  private asyncReplica = false;
  private incomingGeneration = 0;
  private isFlushing = false;
  private localClock = 0;
  private reportedClockExhaustion = false;
  private localCursor: PptxPresenceCursor | null = null;
  private applyingArrival: { deferred: boolean; synced: boolean } | undefined;
  private lastAwarenessSentAt = 0;
  private cursorTimer: ReturnType<typeof setTimeout> | null = null;
  private heartbeatTimer: ReturnType<typeof setInterval> | null = null;
  private expiryTimer: ReturnType<typeof setTimeout> | null = null;

  constructor(replica: CollaborationReplica, transport: CollaborationTransport, options?: CollaborationProviderOptions);
  constructor(replica: AsyncCollaborationReplica, transport: CollaborationTransport, options?: CollaborationProviderOptions);
  constructor(
    replica: CollaborationReplica | AsyncCollaborationReplica,
    transport: CollaborationTransport,
    options: CollaborationProviderOptions = {}
  ) {
    this.replica = replica;
    if ('setCollaborative' in replica) replica.setCollaborative?.();
    this.transport = transport;
    this.localClientId = requireClientId(replica.clientId);
    this.localUser = presenceUser(this.localClientId, options.user);
    this.remotePresence = new PresencePeers(this.localClientId);
    this.maxFrameBytes = validateLimit(
      'maxFrameBytes',
      options.maxFrameBytes ?? DEFAULT_MAX_FRAME_BYTES,
      false
    );
    this.maxMessagesPerFrame = validateLimit(
      'maxMessagesPerFrame',
      options.maxMessagesPerFrame ?? DEFAULT_MAX_MESSAGES_PER_FRAME,
      false
    );
    this.maxPendingBytes = validateLimit(
      'maxPendingBytes',
      options.maxPendingBytes ?? DEFAULT_MAX_PENDING_BYTES,
      true
    );

    arrivals.set(this, () => this.beginArrival());
    leaves.set(this, () => this.leaveFrame());
    const channel = collaborationPipeFor(replica);
    if (channel) {
      this.unsubscribeReplica = () => {};
      this.piped = new PipedCollaboration(channel, transport, {
        worker: { maxFrameBytes: this.maxFrameBytes, maxMessagesPerFrame: this.maxMessagesPerFrame,
          user: { ...this.localUser } },
        maxPendingBytes: this.maxPendingBytes,
        hasUser: true,
        makeError: (code, message, cause) => new CollaborationError(code, message, cause),
        normalize: normalizeError,
      });
      return;
    }

    try {
      this.unsubscribeReplica = replica.onUpdate((update, origin) => {
        if (origin === 'local') this.forwardLocalUpdate(update);
      });
    } catch (cause) {
      throw normalizeError('replica', 'Failed to observe replica updates', cause);
    }
  }

  get status(): CollaborationStatus {
    return this.piped ? this.piped.status : this.connectionStatus;
  }

  get synced(): boolean {
    return this.piped ? this.piped.synced : this.isSynced;
  }

  get ended(): CollaborationStatusChange['ended'] {
    return this.piped ? this.piped.ended : this.connectionEnded;
  }

  get pendingBytes(): number {
    return this.piped ? this.piped.pendingBytes : this.queuedBytes;
  }

  get peers(): readonly PptxPresencePeer[] {
    return this.piped ? this.piped.peers : this.remotePresence.peers;
  }

  setCursor(cursor: PptxPresenceCursor | null): void {
    if (this.isDestroyed || this.piped?.status === 'destroyed') return;
    const normalized = normalizeCursor(cursor);
    const next = !normalized || encodablePresenceCursor(normalized) ? normalized : null;
    if (normalized && !next) {
      const error = new CollaborationError('protocol',
        `Presence cursor identifiers exceed ${MAX_AWARENESS_STRING_LENGTH} characters; cursor dropped`);
      this.report(error);
    }
    if (samePresenceCursor(this.localCursor, next)) return;
    this.localCursor = next;
    if (this.piped) return this.piped.setCursor(next, true);
    if (this.isOpen && this.wantsConnection) this.scheduleCursorBroadcast();
  }

  connect(): void {
    if (this.piped) return this.piped.connect();
    if (this.isDestroyed || this.isOpen || this.connectionStatus === 'connecting') return;

    this.wantsConnection = true;
    const token = this.hasTransportSubscription ? this.epoch : ++this.epoch;
    const attempt = ++this.connectAttempt;
    this.setStatus('connecting', false);
    if (!this.isCurrent(token)) return;

    if (!this.hasTransportSubscription) {
      let unsubscribe: () => void;
      try {
        unsubscribe = this.transport.onEvent((event) => this.handleTransportEvent(token, event));
        if (typeof unsubscribe !== 'function') {
          throw new TypeError('Transport event subscription must return a function');
        }
      } catch (cause) {
        this.failConnection(
          token,
          normalizeError('transport', 'Failed to subscribe to transport events', cause)
        );
        return;
      }

      if (!this.isCurrent(token)) {
        try {
          unsubscribe();
        } catch (cause) {
          if (!this.isDestroyed) {
            this.report(
              normalizeError('transport', 'Failed to unsubscribe from stale transport events', cause)
            );
          }
        }
        return;
      }
      this.unsubscribeTransport = unsubscribe;
      this.hasTransportSubscription = true;
    }

    try {
      const result = this.transport.connect();
      if (result) {
        void result.catch((cause) => {
          if (this.isCurrent(token) && this.connectAttempt === attempt) {
            this.failConnection(
              token,
              normalizeError('transport', 'Transport connect failed', cause)
            );
          }
        });
      }
    } catch (cause) {
      this.failConnection(token, normalizeError('transport', 'Transport connect failed', cause));
    }
  }

  disconnect(): void {
    if (this.piped) return this.piped.disconnect();
    if (this.isDestroyed) return;
    const active =
      this.wantsConnection ||
      this.isOpen ||
      this.hasTransportSubscription ||
      this.connectionStatus !== 'disconnected';
    if (!active) return this.setStatus('disconnected', false);

    if (this.isOpen && this.wantsConnection) {
      const token = this.epoch;
      this.broadcastLocalPresence(true);
      if (!this.isCurrent(token)) return;
    }
    this.stopPresenceTimers();
    this.wantsConnection = false;
    this.isOpen = false;
    this.epoch += 1;
    this.connectAttempt += 1;
    const unsubscribe = this.takeTransportSubscription();
    this.clearPending();
    this.clearRemotePresence();
    const cleanupErrors = this.cleanupTransport(unsubscribe, true);
    this.setStatus('disconnected', false);
    for (const error of cleanupErrors) this.report(error);
  }

  destroy(): void {
    if (this.piped) {
      this.piped.destroy();
      this.isDestroyed = true;
      this.errorListeners.clear();
      return;
    }
    if (this.isDestroyed) return;

    if (this.isOpen && this.wantsConnection) this.broadcastLocalPresence(true);
    if (this.isDestroyed) return;
    const active =
      this.wantsConnection ||
      this.isOpen ||
      this.hasTransportSubscription ||
      this.connectionStatus === 'connecting' ||
      this.connectionStatus === 'connected';
    this.stopPresenceTimers();
    this.isDestroyed = true;
    this.wantsConnection = false;
    this.isOpen = false;
    this.epoch += 1;
    this.connectAttempt += 1;
    const unsubscribe = this.takeTransportSubscription();
    this.clearPending();
    this.clearRemotePresence();
    const cleanupErrors = this.cleanupTransport(unsubscribe, active);
    this.setStatus('destroyed', false);
    for (const error of cleanupErrors) this.report(error);
    try {
      this.unsubscribeReplica();
    } catch (cause) {
      this.report(normalizeError('replica', 'Failed to unsubscribe from replica updates', cause));
    }
    this.unsubscribeReplica = () => {};
    this.statusListeners.clear();
    this.errorListeners.clear();
    this.presenceListeners.clear();
  }

  onStatus(listener: CollaborationStatusListener): () => void {
    if (this.isDestroyed) return () => {};
    if (typeof listener !== 'function') throw new TypeError('status listener must be a function');
    if (this.piped) return this.piped.onStatus(listener);
    const id = this.nextListenerId++;
    this.statusListeners.set(id, listener);
    return () => this.statusListeners.delete(id);
  }

  onError(listener: CollaborationErrorListener): () => void {
    if (this.isDestroyed) return () => {};
    if (typeof listener !== 'function') throw new TypeError('error listener must be a function');
    if (this.piped) {
      const off = this.piped.onError(listener);
      const id = this.nextListenerId++;
      this.errorListeners.set(id, listener);
      return () => { off(); this.errorListeners.delete(id); };
    }
    const id = this.nextListenerId++;
    this.errorListeners.set(id, listener);
    return () => this.errorListeners.delete(id);
  }

  onPresence(listener: PptxPresenceListener): () => void {
    if (this.isDestroyed) return () => {};
    if (typeof listener !== 'function') throw new TypeError('presence listener must be a function');
    if (this.piped) return this.piped.onPeers((peers) => { try { listener(peers); } catch {} });
    const id = this.nextListenerId++;
    this.presenceListeners.set(id, listener);
    try {
      listener(this.peers);
    } catch {}
    return () => this.presenceListeners.delete(id);
  }

  private beginArrival(): PipeArrival {
    const token = this.epoch;
    const connection = this.openEpoch;
    const applying = this.applyingArrival;
    if (applying) applying.deferred = true;
    let done = false;
    const finish = (action: () => void) => {
      if (done) return;
      done = true;
      if (this.isCurrent(token) && this.isOpen && this.openEpoch === connection) action();
    };
    return {
      settle: () => finish(() => { if (applying?.synced) this.setStatus('connected', true); }),
      fail: (cause) => finish(() => this.failConnection(token,
        normalizeError('replica', 'Failed to apply remote update', cause))),
    };
  }

  private leaveFrame(): { clock: number; frame: Uint8Array } | null {
    if (!this.isOpen || this.isDestroyed || !this.wantsConnection || this.localClock >= Number.MAX_SAFE_INTEGER) return null;
    try {
      const clock = this.localClock + 1;
      return { clock, frame: encodeAwarenessUpdate([{ clientId: this.localClientId, clock, state: null }], this.maxFrameBytes) };
    } catch { return null; }
  }

  private isCurrent(token: number): boolean {
    return !this.isDestroyed && this.wantsConnection && token === this.epoch;
  }

  private failConnection(token: number, error: CollaborationError): void {
    if (!this.isCurrent(token)) return;

    this.wantsConnection = false;
    this.isOpen = false;
    this.epoch += 1;
    this.connectAttempt += 1;
    this.stopPresenceTimers();
    const unsubscribe = this.takeTransportSubscription();
    this.clearPending();
    this.clearRemotePresence();
    const cleanupErrors = this.cleanupTransport(unsubscribe, true);
    this.setStatus('disconnected', false, connectionRecovery(error.code, error.cause));
    this.report(error);
    for (const cleanupError of cleanupErrors) this.report(cleanupError);
  }

  private takeTransportSubscription(): () => void {
    const unsubscribe = this.unsubscribeTransport;
    this.unsubscribeTransport = () => {};
    this.hasTransportSubscription = false;
    return unsubscribe;
  }

  private cleanupTransport(unsubscribe: () => void, disconnect: boolean): CollaborationError[] {
    const errors: CollaborationError[] = [];
    try {
      unsubscribe();
    } catch (cause) {
      errors.push(
        normalizeError('transport', 'Failed to unsubscribe from transport events', cause)
      );
    }
    if (!disconnect) return errors;

    try {
      const result = this.transport.disconnect();
      if (result) {
        void result.catch((cause) => {
          if (!this.isDestroyed) {
            this.report(normalizeError('transport', 'Transport disconnect failed', cause));
          }
        });
      }
    } catch (cause) {
      errors.push(normalizeError('transport', 'Transport disconnect failed', cause));
    }
    return errors;
  }

  private handleTransportEvent(token: number, event: CollaborationTransportEvent): void {
    if (!this.isCurrent(token)) return;

    switch (event.type) {
      case 'open':
        this.handleOpen(token);
        break;
      case 'message':
        if (this.isOpen) this.enqueueMessage(token, event.data);
        break;
      case 'close':
        this.isOpen = false;
        this.connectAttempt += 1;
        this.stopPresenceTimers();
        this.clearPending();
        this.clearRemotePresence();
        this.setStatus('disconnected', false);
        break;
      case 'error':
        this.failConnection(
          token,
          normalizeError('transport', 'Transport error', event.error)
        );
        break;
      case 'drain':
        if (this.isOpen) this.flushPending();
        break;
      default:
        this.failConnection(
          token,
          new CollaborationError('transport', 'Unknown transport event')
        );
    }
  }

  private handleOpen(token: number): void {
    if (this.isOpen) return;
    this.isOpen = true;
    this.openEpoch += 1;
    this.clearPending();
    this.setStatus('connected', false);
    if (!this.isCurrent(token) || !this.isOpen) return;

    const attempt = this.connectAttempt;
    this.replicaResult(token, attempt, () => this.replica.encodeStateVector(), (value) => {
      try {
        const stateVector = requireBytes(value, 'encodeStateVector');
        const marked = withOpenSyncRequest(stateVector);
        this.sendFrame(encodeSyncStep1(marked ?? stateVector, this.maxFrameBytes));
        if (!this.isCurrent(token) || !this.isOpen) return;
        if (!marked) this.sendFullUpdate(token, attempt);
        if (!this.isCurrent(token) || !this.isOpen) return;
        this.startPresenceTimers();
        this.broadcastLocalPresence(false);
        if (!this.isCurrent(token) || !this.isOpen) return;
        this.sendFrame(encodeQueryAwareness(this.maxFrameBytes));
      } catch (cause) {
        this.failConnection(token, normalizeError('protocol', 'Failed to encode handshake', cause));
      }
    });
  }

  private sendFullUpdate(token: number, attempt: number): void {
    void this.replicaResult(token, attempt, () => this.replica.encodeStateAsUpdate(), (value) => {
      try { this.sendFrame(encodeUpdate(requireBytes(value, 'encodeStateAsUpdate'), this.maxFrameBytes)); }
      catch (cause) { this.failConnection(token, normalizeError('protocol', 'Failed to encode handshake', cause, DOCUMENT_TOO_LARGE)); }
    });
  }

  private replicaResult<T>(token: number, attempt: number, operation: () => T | Promise<T>, done: (value: T) => void): void | Promise<void> {
    const finish = (value: T) => { if (this.isCurrent(token) && this.isOpen && this.connectAttempt === attempt) done(value); };
    const fail = (cause: unknown) => {
      if (this.isCurrent(token) && this.isOpen && this.connectAttempt === attempt) {
        this.failConnection(token, normalizeError('replica', 'Collaboration replica operation failed', cause));
      }
    };
    try {
      const result = operation();
      if (result instanceof Promise) {
        this.asyncReplica = true;
        return result.then(finish, fail).catch(fail);
      }
      finish(result);
    } catch (cause) { fail(cause); }
  }

  private handleMessage(token: number, data: Uint8Array): void | Promise<void> {
    let messages: ReturnType<typeof decodeMessages>;
    try {
      messages = decodeMessages(data.slice(), this.maxFrameBytes, this.maxMessagesPerFrame);
    } catch (cause) {
      this.failConnection(
        token,
        normalizeError('protocol', 'Invalid collaboration frame', cause)
      );
      return;
    }

    const attempt = this.connectAttempt;
    const next = (index: number): void | Promise<void> => {
      for (; index < messages.length; index++) {
        if (!this.isCurrent(token) || !this.isOpen || this.connectAttempt !== attempt) return;
        const message = messages[index]!;
        let pending: void | Promise<void> = undefined;
        switch (message.type) {
          case 'sync-step-1':
            pending = this.answerSyncStep1(token, attempt, message.stateVector);
            break;
          case 'sync-step-2': case 'update': {
            const arrival = { deferred: false, synced: message.type === 'sync-step-2' };
            pending = this.replicaResult(token, attempt,
              () => {
                const previous = this.applyingArrival;
                this.applyingArrival = arrival;
                try { return this.replica.applyUpdate(withoutDocumentFingerprint(message.update).slice()); }
                finally { this.applyingArrival = previous; }
              },
              () => { if (arrival.synced && !arrival.deferred) this.setStatus('connected', true); });
            break;
          }
          case 'awareness':
            try {
              const entries = decodeAwarenessUpdate(message.update, this.maxMessagesPerFrame);
              if (this.remotePresence.apply(entries, Date.now())) this.emitPresence();
              this.schedulePresenceExpiry();
            } catch (cause) { this.report(normalizeError('protocol', 'Invalid awareness update', cause)); }
            break;
          case 'auth':
            this.failConnection(token, new CollaborationError('protocol',
              message.reason ? `Authentication denied: ${message.reason}` : 'Authentication denied'));
            return;
          case 'query-awareness': this.broadcastLocalPresence(false); break;
        }
        if (pending instanceof Promise) return pending.then(() => next(index + 1));
      }
    };
    return next(0);
  }

  private answerSyncStep1(token: number, attempt: number, remoteStateVector: Uint8Array): void | Promise<void> {
    const request = parseSyncRequest(remoteStateVector);
    const answered = this.replicaResult(token, attempt,
      () => this.replica.encodeStateAsUpdate(withoutDocumentFingerprint(request.stateVector).slice()),
      (value) => {
        try { this.sendFrame(encodeSyncStep2(requireBytes(value, 'encodeStateAsUpdate'), this.maxFrameBytes)); }
        catch (cause) { this.failConnection(token, normalizeError('protocol', 'Failed to encode SyncStep2', cause, DOCUMENT_TOO_LARGE)); }
      });
    if (!request.open) return answered;
    const reverse = () => {
      if (!this.isCurrent(token) || !this.isOpen || this.connectAttempt !== attempt) return;
      return this.replicaResult(token, attempt, () => this.replica.encodeStateVector(), (value) => {
        try { this.sendFrame(encodeSyncStep1(requireBytes(value, 'encodeStateVector'), this.maxFrameBytes)); }
        catch (cause) { this.failConnection(token, normalizeError('protocol', 'Failed to encode handshake', cause)); }
      });
    };
    return answered instanceof Promise ? answered.then(reverse) : reverse();
  }

  private enqueueMessage(token: number, data: Uint8Array): void {
    if (this.asyncReplica && this.incomingBytes + data.byteLength > this.maxPendingBytes) {
      this.failConnection(token, new CollaborationError('backpressure', 'Incoming collaboration queue is full'));
      return;
    }
    this.incoming.push({ token, data: data.slice() });
    this.incomingBytes += data.byteLength;
    this.drainIncoming();
  }

  private drainIncoming(): void {
    if (this.incomingBusy) return;
    const generation = this.incomingGeneration;
    while (this.incoming.length) {
      const batch = this.takeUpdateBatch();
      const items = batch?.items ?? [this.incoming.shift()!];
      const bytes = items.reduce((total, item) => total + item.data.byteLength, 0);
      this.incomingBusy = true;
      const pending = batch ? this.applyUpdateBatch(items[0]!.token, batch.updates) : this.handleMessage(items[0]!.token, items[0]!.data);
      if (generation !== this.incomingGeneration) return;
      if (pending instanceof Promise) {
        void pending.finally(() => {
          if (generation !== this.incomingGeneration) return;
          this.incomingBusy = false;
          this.incomingBytes -= bytes;
          this.drainIncoming();
        }).catch(() => {});
        return;
      }
      this.incomingBusy = false;
      this.incomingBytes -= bytes;
    }
  }

  /** Takes the queued frames that carry only remote updates, up to the frame and worker byte limits, for one chunked apply. */
  private takeUpdateBatch(): { items: IncomingFrame[]; updates: Uint8Array[] } | null {
    if (!this.asyncReplica || typeof (this.replica as ChunkedReplica).applyUpdateChunks !== 'function') return null;
    const items: IncomingFrame[] = [];
    const updates: Uint8Array[] = [];
    const limit = Math.min(this.maxFrameBytes, MAX_UPDATE_BATCH_BYTES);
    let total = 0;
    for (const item of this.incoming) {
      if (item.token !== this.incoming[0]!.token) break;
      const found = this.remoteUpdates(item.data);
      const size = found?.reduce((sum, update) => sum + update.byteLength, 0) ?? 0;
      if (!found?.length || items.length && total + size > limit) break;
      items.push(item);
      updates.push(...found);
      total += size;
    }
    if (items.length < 2) return null;
    this.incoming.splice(0, items.length);
    return { items, updates };
  }

  private remoteUpdates(data: Uint8Array): Uint8Array[] | null {
    try {
      const messages = decodeMessages(data.slice(), this.maxFrameBytes, this.maxMessagesPerFrame);
      return messages.every((message) => message.type === 'update')
        ? messages.map((message) => withoutDocumentFingerprint(message.update).slice()) : null;
    } catch { return null; }
  }

  private applyUpdateBatch(token: number, updates: Uint8Array[]): void | Promise<void> {
    if (!this.isCurrent(token) || !this.isOpen) return;
    const replica = this.replica as ChunkedReplica;
    return this.replicaResult(token, this.connectAttempt, () => replica.applyUpdateChunks!(updates), () => {});
  }

  private forwardLocalUpdate(update: Uint8Array): void {
    if (this.isDestroyed || !this.isOpen || !this.wantsConnection) return;
    const token = this.epoch;

    let ownedUpdate: Uint8Array;
    try {
      ownedUpdate = requireBytes(update, 'Replica update');
    } catch (cause) {
      this.failConnection(token, normalizeError('replica', 'Invalid replica update', cause));
      return;
    }

    try {
      this.sendFrame(encodeUpdate(ownedUpdate, this.maxFrameBytes));
    } catch (cause) {
      this.failConnection(token, normalizeError('protocol', 'Failed to encode update', cause, CHANGE_TOO_LARGE));
    }
  }

  private scheduleCursorBroadcast(): void {
    if (this.cursorTimer) return;
    const delay = Math.max(
      0,
      PRESENCE_CURSOR_INTERVAL_MS - (Date.now() - this.lastAwarenessSentAt)
    );
    if (delay === 0) {
      this.broadcastLocalPresence(false);
      return;
    }
    this.cursorTimer = setTimeout(() => {
      this.cursorTimer = null;
      this.broadcastLocalPresence(false);
    }, delay);
    unrefTimer(this.cursorTimer);
  }

  private broadcastLocalPresence(leaving: boolean): void {
    if (!this.isOpen || this.isDestroyed || !this.wantsConnection) return;
    if (this.localClock >= Number.MAX_SAFE_INTEGER) {
      if (!this.reportedClockExhaustion) {
        this.reportedClockExhaustion = true;
        this.report(
          new CollaborationError('protocol', 'Awareness clock exceeds Number.MAX_SAFE_INTEGER')
        );
      }
      return;
    }
    this.localClock += 1;
    const clock = this.localClock;
    const state: PptxPresenceState | null = leaving
      ? null
      : {
          clientId: this.localClientId,
          clock,
          user: { ...this.localUser },
          cursor: this.localCursor ? { ...this.localCursor } : null,
        };
    if (this.cursorTimer) clearTimeout(this.cursorTimer);
    this.cursorTimer = null;
    this.lastAwarenessSentAt = Date.now();
    try {
      const frame = encodeAwarenessUpdate(
        [{ clientId: this.localClientId, clock, state }],
        this.maxFrameBytes
      );
      if (leaving) this.sendLeaveFrameBestEffort(frame);
      else this.sendFrame(frame);
    } catch (cause) {
      this.report(normalizeError('protocol', 'Failed to encode awareness update', cause));
    }
  }

  private sendLeaveFrameBestEffort(frame: Uint8Array): void {
    try {
      this.transport.send(frame.slice());
    } catch {}
  }

  private startPresenceTimers(): void {
    this.stopPresenceTimers();
    this.heartbeatTimer = setInterval(() => {
      this.broadcastLocalPresence(false);
    }, PRESENCE_HEARTBEAT_MS);
    unrefTimer(this.heartbeatTimer);
    this.schedulePresenceExpiry();
  }

  private stopPresenceTimers(): void {
    if (this.cursorTimer) clearTimeout(this.cursorTimer);
    if (this.heartbeatTimer) clearInterval(this.heartbeatTimer);
    if (this.expiryTimer) clearTimeout(this.expiryTimer);
    this.cursorTimer = null;
    this.heartbeatTimer = null;
    this.expiryTimer = null;
  }

  private schedulePresenceExpiry(): void {
    if (this.expiryTimer) clearTimeout(this.expiryTimer);
    this.expiryTimer = null;
    if (!this.isOpen || this.isDestroyed) return;
    const expiresAt = this.remotePresence.nextExpiryAt;
    if (expiresAt === undefined) return;
    this.expiryTimer = setTimeout(() => {
      this.expiryTimer = null;
      if (this.remotePresence.expire(Date.now())) this.emitPresence();
      this.schedulePresenceExpiry();
    }, Math.max(0, expiresAt - Date.now()));
    unrefTimer(this.expiryTimer);
  }

  private clearRemotePresence(): void {
    if (this.remotePresence.clear()) this.emitPresence();
  }

  private emitPresence(): void {
    const peers = this.peers;
    for (const [id, listener] of [...this.presenceListeners]) {
      if (this.presenceListeners.get(id) !== listener) continue;
      try {
        listener(peers);
      } catch {}
    }
  }

  private sendFrame(frame: Uint8Array): void {
    if (!this.isOpen || this.isDestroyed || !this.wantsConnection) return;
    const token = this.epoch;
    if (this.pendingFrames.length > 0) {
      this.queueFrame(token, frame);
      return;
    }

    let accepted: boolean;
    try {
      accepted = this.transport.send(frame.slice());
    } catch (cause) {
      this.failConnection(token, normalizeError('transport', 'Transport send failed', cause));
      return;
    }

    if (typeof accepted !== 'boolean') {
      this.failConnection(
        token,
        new CollaborationError('transport', 'Transport send must return a boolean')
      );
      return;
    }
    if (!accepted && this.isCurrent(token) && this.isOpen) this.queueFrame(token, frame);
  }

  private queueFrame(token: number, frame: Uint8Array): void {
    if (frame.byteLength > this.maxPendingBytes - this.queuedBytes) {
      this.failConnection(
        token,
        new CollaborationError(
          'backpressure',
          `Pending collaboration data exceeds ${this.maxPendingBytes} bytes`
        )
      );
      return;
    }

    const ownedFrame = frame.slice();
    this.pendingFrames.push(ownedFrame);
    this.queuedBytes += ownedFrame.byteLength;
  }

  private flushPending(): void {
    if (this.isFlushing) return;
    this.isFlushing = true;
    try {
      while (this.isOpen && !this.isDestroyed && this.pendingFrames.length > 0) {
        const token = this.epoch;
        const frame = this.pendingFrames[0];
        let accepted: boolean;
        try {
          accepted = this.transport.send(frame.slice());
        } catch (cause) {
          this.failConnection(token, normalizeError('transport', 'Transport send failed', cause));
          return;
        }

        if (typeof accepted !== 'boolean') {
          this.failConnection(
            token,
            new CollaborationError('transport', 'Transport send must return a boolean')
          );
          return;
        }
        if (!accepted) return;
        if (!this.isOpen || this.pendingFrames[0] !== frame) return;
        this.pendingFrames.shift();
        this.queuedBytes -= frame.byteLength;
      }
    } finally {
      this.isFlushing = false;
    }
  }

  private clearPending(): void {
    this.incoming.length = 0;
    this.incomingBytes = 0;
    this.incomingBusy = false;
    this.incomingGeneration += 1;
    this.pendingFrames.length = 0;
    this.queuedBytes = 0;
  }

  private setStatus(status: CollaborationStatus, synced: boolean, ended?: CollaborationStatusChange['ended']): void {
    if (this.connectionStatus === status && this.isSynced === synced && this.connectionEnded === ended) return;
    this.connectionStatus = status;
    this.isSynced = synced;
    this.connectionEnded = ended;
    const revision = ++this.statusRevision;
    const change: CollaborationStatusChange = { status, synced };
    if (ended) change.ended = ended;
    for (const [id, listener] of [...this.statusListeners]) {
      if (this.statusRevision !== revision) return;
      if (this.statusListeners.get(id) !== listener) continue;
      try {
        listener(change);
      } catch {}
    }
  }

  private report(error: CollaborationError): void {
    for (const [id, listener] of [...this.errorListeners]) {
      if (this.errorListeners.get(id) !== listener) continue;
      try {
        listener(error);
      } catch {}
    }
  }
}
