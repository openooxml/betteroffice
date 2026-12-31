import {
  CHANGE_TOO_LARGE,
  DOCUMENT_TOO_LARGE,
  connectionRecovery,
  createErrorNormalizer,
} from '@betteroffice/shared/collaboration-errors';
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
  ProtocolError,
  type DecodedProtocolMessage,
} from './protocol';
import {
  MAX_AWARENESS_STRING_LENGTH,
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
  type CollaborationReplica,
  type CollaborationStatus,
  type CollaborationStatusChange,
  type CollaborationStatusListener,
  type CollaborationTransport,
  type CollaborationTransportEvent,
  type VsdxPresenceCursor,
  type VsdxPresenceListener,
  type VsdxPresencePeer,
  type VsdxPresenceState,
  type VsdxPresenceUser,
} from './types';
import type { AsyncDiagramSession } from '../session/protocol';

const DEFAULT_MAX_PENDING_BYTES = 16 * 1024 * 1024;
const asyncAdapters = new WeakMap<CollaborationReplica, AsyncReplica>();

type AsyncReplica = Pick<AsyncDiagramSession,
  'clientId' | 'encodeStateVector' | 'encodeStateAsUpdate' | 'encodeDiff' | 'onUpdate' | 'onResync' | 'failure' | 'onFailure'> & {
  applyUpdate(update: Uint8Array): Promise<unknown>;
};
type ReplicaTurn = (current: () => boolean) => void | Promise<void>;
type AsyncMessage = Exclude<DecodedProtocolMessage, { type: 'auth' }>;

export function createAsyncCollaborationProvider(
  replica: AsyncReplica,
  transport: CollaborationTransport,
  options?: CollaborationProviderOptions,
): CollaborationProvider {
  const adapter: AsyncReplica = {
    clientId: replica.clientId,
    get failure() { return replica.failure; },
    onFailure: (listener) => replica.onFailure(listener),
    encodeStateVector: () => replica.encodeStateVector(),
    encodeStateAsUpdate: (vector) => replica.encodeStateAsUpdate(vector),
    encodeDiff: (vector) => replica.encodeDiff(vector),
    applyUpdate: (update) => replica.applyUpdate(update),
    onUpdate: (listener) => replica.onUpdate(listener),
    onResync: (listener) => replica.onResync(listener),
  };
  const marked = adapter as unknown as CollaborationReplica;
  asyncAdapters.set(marked, adapter);
  return new CollaborationProvider(marked, transport, options);
}

function validateLimit(name: string, value: number, allowZero: boolean): number {
  if (!Number.isSafeInteger(value) || value < (allowZero ? 0 : 1)) {
    throw new RangeError(`${name} must be ${allowZero ? 'a non-negative' : 'a positive'} integer`);
  }
  return value;
}

const normalizeError = createErrorNormalizer(CollaborationError);

function encodeReplicaState(update: Uint8Array, maxFrameBytes: number, context: string): Uint8Array {
  try {
    return encodeSyncStep2(update, maxFrameBytes);
  } catch (cause) {
    throw normalizeError('replica', context, cause, DOCUMENT_TOO_LARGE);
  }
}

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

function normalizeCursor(cursor: VsdxPresenceCursor | null): VsdxPresenceCursor | null {
  if (cursor === null) return null;
  if (!cursor || typeof cursor.pageId !== 'string' || cursor.pageId.length === 0) {
    throw new TypeError('Presence cursor pageId must be a non-empty string');
  }
  if (
    cursor.shapeId !== undefined &&
    (typeof cursor.shapeId !== 'string' || cursor.shapeId.length === 0)
  ) {
    throw new TypeError('Presence cursor shapeId must be a non-empty string');
  }
  return cursor.shapeId
    ? { pageId: cursor.pageId, shapeId: cursor.shapeId }
    : { pageId: cursor.pageId };
}

function encodableCursor(cursor: VsdxPresenceCursor): boolean {
  return (
    cursor.pageId.length <= MAX_AWARENESS_STRING_LENGTH &&
    (cursor.shapeId === undefined || cursor.shapeId.length <= MAX_AWARENESS_STRING_LENGTH)
  );
}

export class CollaborationProvider {
  private readonly replica: CollaborationReplica;
  private readonly asyncReplica?: AsyncReplica;
  private readonly transport: CollaborationTransport;
  private readonly maxFrameBytes: number;
  private readonly maxMessagesPerFrame: number;
  private readonly maxPendingBytes: number;
  private readonly localClientId: number;
  private readonly localUser: VsdxPresenceUser;
  private readonly remotePresence: PresencePeers;
  private readonly statusListeners = new Map<number, CollaborationStatusListener>();
  private readonly errorListeners = new Map<number, CollaborationErrorListener>();
  private readonly presenceListeners = new Map<number, VsdxPresenceListener>();
  private readonly pendingFrames: Uint8Array[] = [];
  private unsubscribeReplica: () => void;
  private unsubscribeResync: () => void = () => {};
  private unsubscribeFailure?: () => void;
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
  private isFlushing = false;
  private localClock = 0;
  private reportedClockExhaustion = false;
  private localCursor: VsdxPresenceCursor | null = null;
  private lastAwarenessSentAt = 0;
  private cursorTimer: ReturnType<typeof setTimeout> | null = null;
  private heartbeatTimer: ReturnType<typeof setInterval> | null = null;
  private expiryTimer: ReturnType<typeof setTimeout> | null = null;
  private readonly replicaQueue = new Set<{ run: ReplicaTurn; bytes: number }>();
  private replicaQueueBytes = 0;
  private replicaGeneration = 0;
  private replicaRunning = false;
  private handshakeComplete = false;
  private pendingHandshakeFrame?: Uint8Array;

  constructor(
    replica: CollaborationReplica,
    transport: CollaborationTransport,
    options: CollaborationProviderOptions = {}
  ) {
    this.replica = replica;
    this.asyncReplica = asyncAdapters.get(replica);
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

    try {
      this.unsubscribeReplica = replica.onUpdate((update, origin) => {
        if (origin === 'local') this.forwardLocalUpdate(update);
      });
      this.unsubscribeResync = replica.onResync?.(() => this.resyncReplica()) ?? (() => {});
      this.unsubscribeFailure = this.asyncReplica?.onFailure((cause) => {
        this.failConnection(this.epoch, normalizeError('replica', 'Replica worker failed', cause));
      });
    } catch (cause) {
      throw normalizeError('replica', 'Failed to observe replica updates', cause);
    }
  }

  get status(): CollaborationStatus {
    return this.connectionStatus;
  }

  get synced(): boolean {
    return this.isSynced;
  }

  get ended(): CollaborationStatusChange['ended'] {
    return this.connectionEnded;
  }

  get pendingBytes(): number {
    return this.queuedBytes;
  }

  get peers(): readonly VsdxPresencePeer[] {
    return this.remotePresence.peers;
  }

  setCursor(cursor: VsdxPresenceCursor | null): void {
    if (this.isDestroyed) return;
    const normalized = normalizeCursor(cursor);
    const next = !normalized || encodableCursor(normalized) ? normalized : null;
    if (normalized && !next) {
      this.report(
        new CollaborationError(
          'protocol',
          `Presence cursor identifiers exceed ${MAX_AWARENESS_STRING_LENGTH} characters; cursor dropped`
        )
      );
    }
    if (samePresenceCursor(this.localCursor, next)) return;
    this.localCursor = next;
    if (this.isOpen && this.wantsConnection) this.scheduleCursorBroadcast();
  }

  connect(): void {
    if (this.isDestroyed || this.isOpen || this.connectionStatus === 'connecting') return;

    this.wantsConnection = true;
    const token = this.hasTransportSubscription ? this.epoch : ++this.epoch;
    const attempt = ++this.connectAttempt;
    this.setStatus('connecting', false);
    if (!this.isCurrent(token)) return;
    const failure = this.asyncReplica?.failure;
    if (failure) {
      this.failConnection(token, normalizeError('replica', 'Replica worker failed', failure));
      return;
    }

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
    if (this.asyncReplica) this.invalidateReplicaTurns();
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
    if (this.asyncReplica) this.invalidateReplicaTurns();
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
    try {
      this.unsubscribeResync();
    } catch (cause) {
      this.report(normalizeError('replica', 'Failed to unsubscribe from replica resync', cause));
    }
    this.unsubscribeResync = () => {};
    this.unsubscribeFailure?.();
    this.unsubscribeFailure = undefined;
    this.statusListeners.clear();
    this.errorListeners.clear();
    this.presenceListeners.clear();
  }

  onStatus(listener: CollaborationStatusListener): () => void {
    if (this.isDestroyed) return () => {};
    if (typeof listener !== 'function') throw new TypeError('status listener must be a function');
    const id = this.nextListenerId++;
    this.statusListeners.set(id, listener);
    return () => this.statusListeners.delete(id);
  }

  onError(listener: CollaborationErrorListener): () => void {
    if (this.isDestroyed) return () => {};
    if (typeof listener !== 'function') throw new TypeError('error listener must be a function');
    const id = this.nextListenerId++;
    this.errorListeners.set(id, listener);
    return () => this.errorListeners.delete(id);
  }

  onPresence(listener: VsdxPresenceListener): () => void {
    if (this.isDestroyed) return () => {};
    if (typeof listener !== 'function') throw new TypeError('presence listener must be a function');
    const id = this.nextListenerId++;
    this.presenceListeners.set(id, listener);
    try {
      listener(this.peers);
    } catch {}
    return () => this.presenceListeners.delete(id);
  }

  private isCurrent(token: number): boolean {
    return !this.isDestroyed && this.wantsConnection && token === this.epoch;
  }

  private invalidateReplicaTurns(): void {
    this.replicaGeneration += 1;
    this.replicaQueue.clear();
    this.replicaQueueBytes = 0;
    this.replicaRunning = false;
    this.handshakeComplete = false;
  }

  private queueReplicaTurn(token: number, run: ReplicaTurn, bytes = 0): void {
    if (bytes > this.maxPendingBytes - this.replicaQueueBytes) {
      this.failConnection(token, new CollaborationError(
        'backpressure', `Pending replica data exceeds ${this.maxPendingBytes} bytes`
      ));
      return;
    }
    this.replicaQueue.add({ run, bytes });
    this.replicaQueueBytes += bytes;
    if (this.replicaRunning) return;
    this.replicaRunning = true;
    const generation = this.replicaGeneration;
    void Promise.resolve().then(() => this.drainReplicaTurns(token, generation));
  }

  private async drainReplicaTurns(token: number, generation: number): Promise<void> {
    const current = () => this.isCurrent(token) && this.isOpen && generation === this.replicaGeneration;
    for (const turn of this.replicaQueue) {
      if (!current()) return;
      this.replicaQueue.delete(turn);
      this.replicaQueueBytes -= turn.bytes;
      try {
        await turn.run(current);
      } catch (cause) {
        if (current()) this.failConnection(token, normalizeError('replica', 'Replica operation failed', cause));
        return;
      }
    }
    if (current()) this.replicaRunning = false;
  }

  private failConnection(token: number, error: CollaborationError): void {
    if (!this.isCurrent(token)) return;

    this.wantsConnection = false;
    this.isOpen = false;
    if (this.asyncReplica) this.invalidateReplicaTurns();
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
        if (this.asyncReplica) this.handleAsyncOpen(token, this.asyncReplica);
        else this.handleOpen(token);
        break;
      case 'message':
        if (!this.isOpen) break;
        if (this.asyncReplica) this.handleAsyncMessage(token, this.asyncReplica, event.data);
        else this.handleMessage(token, event.data);
        break;
      case 'close':
        this.isOpen = false;
        if (this.asyncReplica) this.invalidateReplicaTurns();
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
    this.clearPending();
    this.setStatus('connected', false);
    if (!this.isCurrent(token) || !this.isOpen) return;

    let stateVector: Uint8Array;
    try {
      stateVector = requireBytes(this.replica.encodeStateVector(), 'encodeStateVector');
    } catch (cause) {
      this.failConnection(
        token,
        normalizeError('replica', 'Failed to encode replica state vector', cause)
      );
      return;
    }

    try {
      this.sendFrame(encodeSyncStep1(stateVector, this.maxFrameBytes));
    } catch (cause) {
      this.failConnection(token, normalizeError('protocol', 'Failed to encode SyncStep1', cause));
      return;
    }
    if (!this.isCurrent(token) || !this.isOpen) return;
    const context = 'Failed to publish replica state';
    try {
      const update = requireBytes(this.replica.encodeStateAsUpdate(), 'encodeStateAsUpdate');
      this.sendFrame(encodeReplicaState(update, this.maxFrameBytes, context));
    } catch (cause) {
      this.failConnection(token, normalizeError('replica', context, cause));
      return;
    }
    if (!this.isCurrent(token) || !this.isOpen) return;
    this.startPresenceTimers();
    this.broadcastLocalPresence(false);
    if (!this.isCurrent(token) || !this.isOpen) return;
    try {
      this.sendFrame(encodeQueryAwareness(this.maxFrameBytes));
    } catch (cause) {
      this.report(normalizeError('protocol', 'Failed to encode awareness query', cause));
    }
  }

  private handleAsyncOpen(token: number, replica: AsyncReplica): void {
    if (this.isOpen) return;
    this.isOpen = true;
    this.clearPending();
    this.queueReplicaTurn(token, async (current) => {
      const stateVector = requireBytes(await replica.encodeStateVector(), 'encodeStateVector');
      if (!current()) return;
      try {
        this.sendFrame(encodeSyncStep1(stateVector, this.maxFrameBytes));
      } catch (cause) {
        this.failConnection(token, normalizeError('protocol', 'Failed to encode SyncStep1', cause));
        return;
      }
      if (!current()) return;
      const update = requireBytes(await replica.encodeStateAsUpdate(), 'encodeStateAsUpdate');
      if (!current()) return;
      this.sendFrame(encodeReplicaState(update, this.maxFrameBytes, 'Replica operation failed'));
      if (!current()) return;
      this.pendingHandshakeFrame = this.pendingFrames[this.pendingFrames.length - 1];
      this.handshakeComplete = true;
      this.startPresenceTimers();
      this.broadcastLocalPresence(false);
      if (!current()) return;
      try {
        this.sendFrame(encodeQueryAwareness(this.maxFrameBytes));
      } catch (cause) {
        this.report(normalizeError('protocol', 'Failed to encode awareness query', cause));
      }
    });
    this.setStatus('connected', false);
  }

  private handleAsyncMessage(token: number, replica: AsyncReplica, data: Uint8Array): void {
    let messages: AsyncMessage[];
    try {
      if (!(data instanceof Uint8Array)) throw new ProtocolError('Frame must be a Uint8Array');
      if (data.byteLength > this.maxFrameBytes) {
        throw new ProtocolError(`Frame exceeds ${this.maxFrameBytes} bytes`);
      }
      const frame = new Uint8Array(data);
      messages = decodeMessages(frame, this.maxFrameBytes, this.maxMessagesPerFrame).map<AsyncMessage>((message) => {
        if (message.type === 'auth') {
          throw new CollaborationError(
            'protocol',
            message.reason ? `Authentication denied: ${message.reason}` : 'Authentication denied'
          );
        }
        return message;
      });
    } catch (cause) {
      this.failConnection(token, normalizeError('protocol', 'Invalid collaboration frame', cause));
      return;
    }

    this.queueReplicaTurn(token, async (current) => {
      for (const message of messages) {
        if (!current()) return;
        switch (message.type) {
          case 'sync-step-1': {
            const update = requireBytes(await replica.encodeDiff(message.stateVector), 'encodeDiff');
            if (!current()) return;
            try {
              this.sendFrame(encodeSyncStep2(update, this.maxFrameBytes));
            } catch (cause) {
              this.failConnection(token, normalizeError('protocol', 'Failed to encode SyncStep2', cause, DOCUMENT_TOO_LARGE));
            }
            break;
          }
          case 'sync-step-2':
          case 'update':
            await replica.applyUpdate(message.update);
            if (message.type === 'sync-step-2' && current()) this.setStatus('connected', true);
            break;
          case 'awareness': {
            try {
              const entries = decodeAwarenessUpdate(message.update, this.maxMessagesPerFrame);
              if (this.remotePresence.apply(entries, Date.now())) this.emitPresence();
              this.schedulePresenceExpiry();
            } catch (cause) {
              this.report(normalizeError('protocol', 'Invalid awareness update', cause));
            }
            break;
          }
          case 'query-awareness':
            this.broadcastLocalPresence(false);
            break;
        }
      }
    }, data.byteLength);
  }

  private handleMessage(token: number, data: Uint8Array): void {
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

    for (const message of messages) {
      if (!this.isCurrent(token) || !this.isOpen) return;

      switch (message.type) {
        case 'sync-step-1':
          this.respondToSyncStep1(token, message.stateVector);
          break;
        case 'sync-step-2':
          if (this.applyRemoteUpdate(token, message.update) && this.isCurrent(token)) {
            this.setStatus('connected', true);
          }
          break;
        case 'update':
          this.applyRemoteUpdate(token, message.update);
          break;
        case 'awareness': {
          try {
            const entries = decodeAwarenessUpdate(message.update, this.maxMessagesPerFrame);
            if (this.remotePresence.apply(entries, Date.now())) this.emitPresence();
            this.schedulePresenceExpiry();
          } catch (cause) {
            this.report(normalizeError('protocol', 'Invalid awareness update', cause));
          }
          break;
        }
        case 'auth':
          this.failConnection(
            token,
            new CollaborationError(
              'protocol',
              message.reason ? `Authentication denied: ${message.reason}` : 'Authentication denied'
            )
          );
          return;
        case 'query-awareness':
          this.broadcastLocalPresence(false);
          break;
      }
    }
  }

  private respondToSyncStep1(token: number, remoteStateVector: Uint8Array): void {
    let update: Uint8Array;
    try {
      update = requireBytes(
        this.replica.encodeStateAsUpdate(remoteStateVector.slice()),
        'encodeStateAsUpdate'
      );
    } catch (cause) {
      this.failConnection(
        token,
        normalizeError('replica', 'Failed to encode replica update', cause)
      );
      return;
    }

    try {
      this.sendFrame(encodeSyncStep2(update, this.maxFrameBytes));
    } catch (cause) {
      this.failConnection(token, normalizeError('protocol', 'Failed to encode SyncStep2', cause, DOCUMENT_TOO_LARGE));
    }
  }

  private applyRemoteUpdate(token: number, update: Uint8Array): boolean {
    try {
      this.replica.applyUpdate(update.slice());
      return true;
    } catch (cause) {
      this.failConnection(
        token,
        normalizeError('replica', 'Failed to apply remote update', cause)
      );
      return false;
    }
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
      const frame = encodeUpdate(ownedUpdate, this.maxFrameBytes);
      if (this.asyncReplica) this.queueReplicaTurn(token, () => this.sendFrame(frame), frame.byteLength);
      else this.sendFrame(frame);
    } catch (cause) {
      this.failConnection(token, normalizeError('protocol', 'Failed to encode update', cause, CHANGE_TOO_LARGE));
    }
  }

  private resyncReplica(): void {
    if (this.isDestroyed || !this.isOpen || !this.wantsConnection) return;
    const token = this.epoch;
    const replica = this.asyncReplica;
    if (replica) {
      this.queueReplicaTurn(token, async (current) => {
        const update = requireBytes(await replica.encodeStateAsUpdate(), 'encodeStateAsUpdate');
        if (!current()) return;
        const vector = requireBytes(await replica.encodeStateVector(), 'encodeStateVector');
        if (!current()) return;
        if (!this.pendingHandshakeFrame) this.clearPending();
        this.sendFrame(encodeReplicaState(update, this.maxFrameBytes, 'Replica operation failed'));
        if (current()) this.sendFrame(encodeSyncStep1(vector, this.maxFrameBytes));
      });
      return;
    }
    this.clearPending();
    const context = 'Failed to resync replica';
    try {
      const update = requireBytes(this.replica.encodeStateAsUpdate(), 'encodeStateAsUpdate');
      const vector = requireBytes(this.replica.encodeStateVector(), 'encodeStateVector');
      this.sendFrame(encodeReplicaState(update, this.maxFrameBytes, context));
      this.sendFrame(encodeSyncStep1(vector, this.maxFrameBytes));
    } catch (cause) {
      this.failConnection(token, normalizeError('replica', context, cause));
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
    if (this.asyncReplica && (!this.handshakeComplete || (leaving && this.pendingHandshakeFrame))) return;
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
    const state: VsdxPresenceState | null = leaving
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
        if (frame === this.pendingHandshakeFrame) this.pendingHandshakeFrame = undefined;
      }
    } finally {
      this.isFlushing = false;
    }
  }

  private clearPending(): void {
    this.pendingFrames.length = 0;
    this.queuedBytes = 0;
    this.pendingHandshakeFrame = undefined;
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
