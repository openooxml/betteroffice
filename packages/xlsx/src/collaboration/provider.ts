import {
  CHANGE_TOO_LARGE,
  DOCUMENT_TOO_LARGE,
  connectionRecovery,
  createErrorNormalizer,
} from '@betteroffice/shared/collaboration-errors';
import { PipedCollaboration } from '@betteroffice/shared/collaboration-pipe/main';
import type { PipeArrival } from '@betteroffice/shared/collaboration-pipe/worker';
import {
  decodeAwarenessUpdate,
  decodeMessages,
  DEFAULT_MAX_AWARENESS_STATES,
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
  type ProtocolError,
} from './protocol';
import {
  applyAwarenessUpdates,
  AWARENESS_BROADCAST_INTERVAL_MS,
  AWARENESS_HEARTBEAT_INTERVAL_MS,
  AWARENESS_PEER_TIMEOUT_MS,
  awarenessPeers,
  expireAwarenessPeers,
  validAwarenessCursor,
  MAX_AWARENESS_SHEET_LENGTH,
  MAX_TRACKED_AWARENESS_PEERS,
  normalizeCollaborationUser,
  type AwarenessPeerStore,
} from './awareness';
import {
  CollaborationError,
  type AwarenessCursor,
  type AwarenessListener,
  type AwarenessPeer,
  type CollaborationUser,
  type CollaborationErrorListener,
  type CollaborationProviderOptions,
  type CollaborationReplica,
  type CollaborationStatus,
  type CollaborationStatusChange,
  type CollaborationStatusListener,
  type CollaborationTransport,
  type CollaborationTransportEvent,
} from './types';
import { asyncReplicaFor, collaborationPipeFor, type AsyncCollaborationReplica } from './asyncReplica';

/** A room holds one frame's worth and sends it to a joiner twice, as its replay and as the sync answer. */
const DEFAULT_MAX_PENDING_BYTES = 3 * DEFAULT_MAX_FRAME_BYTES;

type UpdateBatch = { connection: number; bytes: number; updates: Uint8Array[] };
const AWARENESS_EXPIRY_INTERVAL_MS = 1000;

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

function unrefTimer(timer: ReturnType<typeof setTimeout> | ReturnType<typeof setInterval>): void {
  const handle = timer as unknown as { unref?: () => void };
  handle.unref?.();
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
  private readonly replica: CollaborationReplica;
  private readonly piped: PipedCollaboration<CollaborationError, AwarenessCursor, AwarenessPeer> | undefined;
  private readonly asyncReplica: AsyncCollaborationReplica | undefined;
  private replicaTail: Promise<void> = Promise.resolve();
  private replicaBytes = 0;
  private updateBatch: UpdateBatch | null = null;
  private syncArrival: { deferred: boolean } | undefined;
  private openEpoch = 0;
  private readonly transport: CollaborationTransport;
  private readonly maxFrameBytes: number;
  private readonly maxMessagesPerFrame: number;
  private readonly maxPendingBytes: number;
  private readonly statusListeners = new Map<number, CollaborationStatusListener>();
  private readonly errorListeners = new Map<number, CollaborationErrorListener>();
  private readonly awarenessListeners = new Map<number, AwarenessListener>();
  private readonly awarenessStore: AwarenessPeerStore = new Map();
  private readonly awarenessUser: CollaborationUser;
  private readonly pendingFrames: Uint8Array[] = [];
  private unsubscribeReplica: () => void;
  private unsubscribeTransport: () => void = () => {};
  private hasTransportSubscription = false;
  private connectionStatus: CollaborationStatus = 'disconnected';
  private isSynced = false;
  private connectionEnded: CollaborationStatusChange['ended'];
  private wantsConnection = false;
  private isOpen = false;
  private isDestroyed = false;
  private epoch = 0;
  private connectAttempt = 0;
  private nextListenerId = 0;
  private queuedBytes = 0;
  private isFlushing = false;
  private transportCleanup: Promise<void> | undefined;
  private statusRevision = 0;
  private awarenessClock = 0;
  private reportedClockExhaustion = false;
  private awarenessCursor: AwarenessCursor | null = null;
  private lastAwarenessSentAt = Number.NEGATIVE_INFINITY;
  private awarenessBroadcastTimer: ReturnType<typeof setTimeout> | undefined;
  private awarenessHeartbeatTimer: ReturnType<typeof setInterval> | undefined;
  private awarenessExpiryTimer: ReturnType<typeof setInterval> | undefined;
  private hasPublishedAwarenessForOpen = false;

  constructor(
    replica: CollaborationReplica,
    transport: CollaborationTransport,
    options: CollaborationProviderOptions = {}
  ) {
    this.replica = replica;
    this.asyncReplica = asyncReplicaFor(replica);
    this.transport = transport;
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
    this.awarenessUser = normalizeCollaborationUser(options.user, replica.clientId);
    arrivals.set(this, () => this.beginArrival());
    leaves.set(this, () => this.leaveFrame());
    const channel = collaborationPipeFor(replica);
    if (channel) {
      this.unsubscribeReplica = () => {};
      let subscribe: (() => void) | undefined;
      this.piped = new PipedCollaboration(channel, {
        connect: () => this.connectPipedTransport(() => subscribe?.()),
        disconnect: () => {
          this.wantsConnection = false;
          this.connectAttempt += 1;
          const errors = this.cleanupTransport(() => {}, true);
          if (errors.length) throw errors[0];
        },
        send: (data) => transport.send(data),
        onEvent: (listener) => {
          if (!this.transportCleanup) return transport.onEvent(listener);
          let active = true;
          let unsubscribe = () => {};
          const start = () => {
            subscribe = undefined;
            try {
              const stop = transport.onEvent(listener);
              if (typeof stop !== 'function') throw new TypeError('Transport event subscription must return a function');
              if (active) unsubscribe = stop;
              else stop();
            } catch (cause) {
              throw normalizeError('transport', 'Failed to subscribe to transport events', cause);
            }
          };
          subscribe = start;
          return () => {
            active = false;
            if (subscribe === start) subscribe = undefined;
            unsubscribe();
          };
        },
      }, {
        worker: { maxFrameBytes: this.maxFrameBytes, maxMessagesPerFrame: this.maxMessagesPerFrame,
          user: { ...this.awarenessUser } },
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

  get peers(): readonly AwarenessPeer[] {
    return this.piped ? this.piped.peers : awarenessPeers(this.awarenessStore);
  }

  connect(): void {
    if (this.piped) return this.piped.connect();
    if (this.isDestroyed || this.isOpen || this.connectionStatus === 'connecting') return;

    this.wantsConnection = true;
    this.setStatus('connecting', false);
    if (this.transportCleanup || this.isDestroyed || !this.wantsConnection) return;
    this.startConnection();
  }

  private connectPipedTransport(subscribe: () => void): void | Promise<void> {
    this.wantsConnection = true;
    const attempt = ++this.connectAttempt;
    if (!this.transportCleanup) return this.transport.connect();
    return this.transportCleanup.then(() => {
      if (this.isDestroyed || !this.wantsConnection || attempt !== this.connectAttempt) return;
      subscribe();
      if (this.isDestroyed || !this.wantsConnection || attempt !== this.connectAttempt) return;
      return this.transport.connect();
    });
  }

  private startConnection(): void {
    if (this.isDestroyed || !this.wantsConnection || this.isOpen || this.transportCleanup) return;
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

    this.clearPending();
    this.resetReplicaQueue();
    this.publishAwareness(null, 'best-effort');
    this.stopAwarenessTimers();
    this.clearAwarenessPeers();
    this.hasPublishedAwarenessForOpen = false;
    this.wantsConnection = false;
    this.isOpen = false;
    this.epoch += 1;
    this.connectAttempt += 1;
    const unsubscribe = this.takeTransportSubscription();
    const cleanupErrors = this.cleanupTransport(unsubscribe, true);
    this.setStatus('disconnected', false);
    for (const error of cleanupErrors) this.report(error);
  }

  destroy(): void {
    if (this.piped) {
      this.isDestroyed = true;
      this.piped.destroy();
      this.errorListeners.clear();
      return;
    }
    if (this.isDestroyed) return;

    const active =
      this.wantsConnection ||
      this.isOpen ||
      this.hasTransportSubscription ||
      this.connectionStatus === 'connecting' ||
      this.connectionStatus === 'connected';
    this.clearPending();
    this.resetReplicaQueue();
    this.publishAwareness(null, 'best-effort');
    this.stopAwarenessTimers();
    this.clearAwarenessPeers();
    this.hasPublishedAwarenessForOpen = false;
    this.isDestroyed = true;
    this.wantsConnection = false;
    this.isOpen = false;
    this.epoch += 1;
    this.connectAttempt += 1;
    const unsubscribe = this.takeTransportSubscription();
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
    this.awarenessListeners.clear();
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
    const stopPipe = this.piped?.onError(listener);
    const id = this.nextListenerId++;
    this.errorListeners.set(id, listener);
    return () => { stopPipe?.(); this.errorListeners.delete(id); };
  }

  onAwareness(listener: AwarenessListener): () => void {
    if (this.isDestroyed) return () => {};
    if (typeof listener !== 'function') throw new TypeError('awareness listener must be a function');
    if (this.piped) return this.piped.onPeers((peers) => {
      try { listener(peers); } catch {}
    });
    const id = this.nextListenerId++;
    this.awarenessListeners.set(id, listener);
    try {
      listener(this.peers);
    } catch {}
    return () => this.awarenessListeners.delete(id);
  }

  setCursor(cursor: AwarenessCursor | null): void {
    if (this.isDestroyed) return;
    const encodable = cursor ? validAwarenessCursor(cursor) : false;
    this.awarenessCursor =
      cursor && encodable
        ? {
            sheet: cursor.sheet,
            anchor: { ...cursor.anchor },
            head: { ...cursor.head },
          }
        : null;
    if (cursor && !encodable) {
      this.report(
        new CollaborationError(
          'protocol',
          `Awareness cursor needs a sheet identifier of 1 to ${MAX_AWARENESS_SHEET_LENGTH} characters and non-negative cell coordinates; cursor dropped`
        )
      );
    }
    if (this.piped) {
      this.piped.setCursor(this.awarenessCursor, true);
      return;
    }
    if (!this.isOpen || !this.wantsConnection) return;

    const remaining =
      AWARENESS_BROADCAST_INTERVAL_MS - (Date.now() - this.lastAwarenessSentAt);
    if (remaining <= 0) {
      this.publishAwareness();
      return;
    }
    if (this.awarenessBroadcastTimer) return;
    this.awarenessBroadcastTimer = setTimeout(() => {
      this.awarenessBroadcastTimer = undefined;
      this.publishAwareness();
    }, remaining);
    unrefTimer(this.awarenessBroadcastTimer);
  }

  private isCurrent(token: number): boolean {
    return !this.isDestroyed && this.wantsConnection && token === this.epoch;
  }

  private failConnection(token: number, error: CollaborationError): void {
    if (!this.isCurrent(token)) return;

    this.resetReplicaQueue();
    this.stopAwarenessTimers();
    this.clearAwarenessPeers();
    this.hasPublishedAwarenessForOpen = false;
    this.wantsConnection = false;
    this.isOpen = false;
    this.epoch += 1;
    this.connectAttempt += 1;
    const unsubscribe = this.takeTransportSubscription();
    this.clearPending();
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
    if (this.transportCleanup) return errors;

    try {
      const result = this.transport.disconnect();
      if (result) {
        let failed = false;
        const cleanup = Promise.resolve(result)
          .catch((cause) => {
            failed = true;
            if (!this.isDestroyed) {
              this.report(normalizeError('transport', 'Transport disconnect failed', cause));
            }
          })
          .finally(() => {
            if (this.transportCleanup !== cleanup) return;
            const retrying = failed && !this.isDestroyed && this.wantsConnection;
            if (retrying) {
              this.wantsConnection = false;
              this.piped?.disconnect('retry');
            }
            this.transportCleanup = undefined;
            if (this.isDestroyed) return;
            if (failed) {
              if (retrying && !this.piped) this.setStatus('disconnected', false, 'retry');
            } else if (this.wantsConnection && !this.piped) {
              this.startConnection();
            }
          });
        this.transportCleanup = cleanup;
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
        if (this.isOpen) this.handleMessage(token, event.data);
        break;
      case 'close':
        this.resetReplicaQueue();
        this.stopAwarenessTimers();
        this.clearAwarenessPeers();
        this.hasPublishedAwarenessForOpen = false;
        this.isOpen = false;
        this.connectAttempt += 1;
        this.clearPending();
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
    const connection = ++this.openEpoch;
    this.replicaTail = Promise.resolve();
    this.replicaBytes = 0;
    this.updateBatch = null;
    this.isOpen = true;
    this.hasPublishedAwarenessForOpen = false;
    this.clearPending();
    this.setStatus('connected', false);
    if (!this.isCurrent(token) || !this.isOpen) return;

    if (this.asyncReplica) {
      const opening = Promise.resolve().then(() => {
        if (!this.isCurrentOpen(token, connection)) return undefined;
        return this.asyncReplica!.encodeStateVector();
      });
      void opening.then((vector) => {
        if (!this.isCurrentOpen(token, connection)) return;
        this.sendHandshake(token, requireBytes(vector, 'encodeStateVector'), connection);
      }).catch((cause) => {
        if (this.isCurrentOpen(token, connection)) this.failConnection(token,
          normalizeError('replica', 'Failed to encode replica state vector', cause));
      });
      return;
    }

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

    this.sendHandshake(token, stateVector, connection);
  }

  private sendHandshake(token: number, stateVector: Uint8Array, connection: number): void {
    if (!this.isCurrentOpen(token, connection)) return;
    let marked: Uint8Array | undefined;
    try {
      marked = withOpenSyncRequest(stateVector);
      this.sendFrame(encodeSyncStep1(marked ?? stateVector, this.maxFrameBytes));
    } catch (cause) {
      this.failConnection(
        token,
        normalizeError('protocol', 'Failed to encode collaboration handshake', cause)
      );
      return;
    }
    if (!marked && this.isCurrentOpen(token, connection)) this.sendFullUpdate(token, connection);
    if (!this.isCurrentOpen(token, connection)) return;

    try {
      this.sendFrame(encodeQueryAwareness(this.maxFrameBytes));
    } catch (cause) {
      this.report(normalizeError('protocol', 'Failed to encode awareness query', cause));
    }
    if (!this.isCurrentOpen(token, connection)) return;
    if (!this.hasPublishedAwarenessForOpen) this.publishAwareness();
    if (!this.isCurrentOpen(token, connection)) return;
    this.startAwarenessTimers();
  }

  private sendFullUpdate(token: number, connection: number): void {
    const send = (update: Uint8Array) => {
      if (!this.isCurrentOpen(token, connection)) return;
      try {
        this.sendFrame(encodeUpdate(update, this.maxFrameBytes));
      } catch (cause) {
        this.failConnection(token, normalizeError('protocol', 'Failed to encode collaboration handshake', cause, DOCUMENT_TOO_LARGE));
      }
    };
    const fail = (cause: unknown) => {
      if (this.isCurrentOpen(token, connection)) {
        this.failConnection(token, normalizeError('replica', 'Failed to encode replica update', cause));
      }
    };
    if (this.asyncReplica) {
      void this.asyncReplica.encodeStateAsUpdate()
        .then((update) => requireBytes(update, 'encodeStateAsUpdate'))
        .then(send, fail);
      return;
    }
    let update: Uint8Array;
    try {
      update = requireBytes(this.replica.encodeStateAsUpdate(), 'encodeStateAsUpdate');
    } catch (cause) {
      fail(cause);
      return;
    }
    send(update);
  }

  private handleMessage(token: number, data: Uint8Array, decoded?: ReturnType<typeof decodeMessages>): void {
    let messages: ReturnType<typeof decodeMessages>;
    try {
      if (!(data instanceof Uint8Array)) throw new TypeError('Frame must be a Uint8Array');
      if (data.byteLength > this.maxFrameBytes) {
        throw new RangeError(`Frame exceeds ${this.maxFrameBytes} bytes`);
      }
      messages = decoded ?? decodeMessages(data, this.maxFrameBytes, this.maxMessagesPerFrame);
    } catch (cause) {
      this.failConnection(
        token,
        normalizeError('protocol', 'Invalid collaboration frame', cause)
      );
      return;
    }

    if (this.asyncReplica && !decoded) {
      const replicaMessages: typeof messages = [];
      for (const message of messages) {
        if (!this.isCurrent(token) || !this.isOpen) return;
        if (message.type === 'sync-step-1' || message.type === 'sync-step-2' || message.type === 'update') {
          replicaMessages.push(message);
        } else this.handleMessage(token, new Uint8Array(), [message]);
      }
      if (replicaMessages.length && this.isCurrent(token) && this.isOpen) {
        if (this.asyncReplica.applyUpdateChunks && replicaMessages.every((message) => message.type === 'update')) {
          this.enqueueRemoteUpdates(token, data.byteLength, replicaMessages.map((message) => message.update));
        } else this.enqueueReplicaMessages(token, data.byteLength, replicaMessages);
      }
      return;
    }

    for (const message of messages) {
      if (!this.isCurrent(token) || !this.isOpen) return;

      switch (message.type) {
        case 'sync-step-1':
          this.respondToSyncStep1(token, message.stateVector);
          break;
        case 'sync-step-2': {
          const previous = this.syncArrival;
          const arrival = this.syncArrival = { deferred: false };
          try {
            if (this.applyRemoteUpdate(token, message.update) && this.isCurrent(token) && !arrival.deferred) {
              this.setStatus('connected', true);
            }
          } finally { this.syncArrival = previous; }
          break;
        }
        case 'update':
          this.applyRemoteUpdate(token, message.update);
          break;
        case 'awareness':
          try {
            const decodeErrors: ProtocolError[] = [];
            let discardedPeers = 0;
            const changed = applyAwarenessUpdates(
              this.awarenessStore,
              decodeAwarenessUpdate(
                message.update,
                DEFAULT_MAX_AWARENESS_STATES,
                (cause) => decodeErrors.push(cause)
              ),
              this.replica.clientId,
              Date.now(),
              {
                onPeersDiscarded: (count) => {
                  discardedPeers = count;
                },
              }
            );
            for (const cause of decodeErrors) {
              this.report(normalizeError('protocol', 'Invalid awareness update', cause));
            }
            if (discardedPeers > 0) {
              this.report(
                new CollaborationError(
                  'protocol',
                  `${discardedPeers} awareness ${
                    discardedPeers === 1 ? 'entry was' : 'entries were'
                  } discarded because the tracked peer limit of ${MAX_TRACKED_AWARENESS_PEERS} was reached`
                )
              );
            }
            if (!this.isCurrent(token) || !this.isOpen) return;
            if (changed) this.emitAwareness();
          } catch (cause) {
            this.report(normalizeError('protocol', 'Invalid awareness update', cause));
          }
          break;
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
          this.publishAwareness();
          break;
      }
    }
  }

  private isCurrentOpen(token: number, connection: number): boolean {
    return this.isCurrent(token) && this.isOpen && connection === this.openEpoch;
  }

  private resetReplicaQueue(): void {
    this.openEpoch += 1;
    this.replicaTail = Promise.resolve();
    this.replicaBytes = 0;
    this.updateBatch = null;
  }

  private enqueueReplicaMessages(token: number, bytes: number, messages: ReturnType<typeof decodeMessages>): void {
    if (bytes > this.maxPendingBytes - this.replicaBytes) {
      this.failConnection(token, new CollaborationError('backpressure', 'Pending replica data exceeds the byte limit'));
      return;
    }
    this.replicaBytes += bytes;
    this.updateBatch = null;
    const connection = this.openEpoch;
    const operation = this.replicaTail.then(async () => {
      for (const message of messages) {
        if (!this.isCurrentOpen(token, connection)) return;
        try {
          if (message.type === 'sync-step-1') {
            const request = parseSyncRequest(message.stateVector);
            const update = await this.asyncReplica!.encodeStateAsUpdate(withoutDocumentFingerprint(request.stateVector).slice());
            if (!this.isCurrentOpen(token, connection)) return;
            try {
              this.sendFrame(encodeSyncStep2(requireBytes(update, 'encodeStateAsUpdate'), this.maxFrameBytes));
            } catch (cause) {
              this.failConnection(token, normalizeError('replica', 'Async replica operation failed', cause, DOCUMENT_TOO_LARGE));
              return;
            }
            if (request.open && this.isCurrentOpen(token, connection)) {
              const vector = requireBytes(await this.asyncReplica!.encodeStateVector(), 'encodeStateVector');
              if (this.isCurrentOpen(token, connection)) this.sendFrame(encodeSyncStep1(vector, this.maxFrameBytes));
            }
          } else if (message.type === 'sync-step-2' || message.type === 'update') {
            await this.asyncReplica!.applyUpdate(withoutDocumentFingerprint(message.update).slice());
            if (message.type === 'sync-step-2' && this.isCurrentOpen(token, connection)) this.setStatus('connected', true);
          }
        } catch (cause) {
          if (this.isCurrentOpen(token, connection)) this.failConnection(token,
            normalizeError('replica', 'Async replica operation failed', cause));
          return;
        }
      }
    }).finally(() => {
      if (connection === this.openEpoch) this.replicaBytes -= bytes;
    });
    this.replicaTail = operation.catch(() => {});
  }

  /** Remote updates that arrive while the replica is busy join the queued batch and merge in one call. */
  private enqueueRemoteUpdates(token: number, bytes: number, updates: Uint8Array[]): void {
    if (bytes > this.maxPendingBytes - this.replicaBytes) {
      this.failConnection(token, new CollaborationError('backpressure', 'Pending replica data exceeds the byte limit'));
      return;
    }
    this.replicaBytes += bytes;
    const connection = this.openEpoch;
    const stripped = updates.map((update) => withoutDocumentFingerprint(update).slice());
    const pending = this.updateBatch;
    if (pending?.connection === connection) {
      pending.updates.push(...stripped);
      pending.bytes += bytes;
      return;
    }
    const batch: UpdateBatch = { connection, bytes, updates: stripped };
    this.updateBatch = batch;
    const operation = this.replicaTail.then(async () => {
      if (this.updateBatch === batch) this.updateBatch = null;
      if (!this.isCurrentOpen(token, connection)) return;
      try {
        if (batch.updates.length === 1) await this.asyncReplica!.applyUpdate(batch.updates[0]!);
        else await this.asyncReplica!.applyUpdateChunks!(batch.updates);
      } catch (cause) {
        if (this.isCurrentOpen(token, connection)) this.failConnection(token,
          normalizeError('replica', 'Async replica operation failed', cause));
      }
    }).finally(() => {
      if (connection === this.openEpoch) this.replicaBytes -= batch.bytes;
    });
    this.replicaTail = operation.catch(() => {});
  }

  private respondToSyncStep1(token: number, remoteStateVector: Uint8Array): void {
    const request = parseSyncRequest(remoteStateVector);
    let update: Uint8Array;
    try {
      update = requireBytes(
        this.replica.encodeStateAsUpdate(withoutDocumentFingerprint(request.stateVector).slice()),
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
      return;
    }
    if (!request.open || !this.isCurrent(token) || !this.isOpen) return;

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
      this.failConnection(
        token,
        normalizeError('protocol', 'Failed to encode collaboration handshake', cause)
      );
    }
  }

  private beginArrival(): PipeArrival {
    const token = this.epoch;
    const connection = this.openEpoch;
    const sync = this.syncArrival;
    if (sync) sync.deferred = true;
    let done = false;
    const finish = (action: () => void) => {
      if (done) return;
      done = true;
      if (this.isCurrentOpen(token, connection)) action();
    };
    return {
      settle: () => finish(() => { if (sync) this.setStatus('connected', true); }),
      fail: (cause) => finish(() => this.failConnection(token,
        normalizeError('replica', 'Failed to apply remote update', cause))),
    };
  }

  private leaveFrame(): { clock: number; frame: Uint8Array } | null {
    if (!this.isOpen || this.isDestroyed || !this.wantsConnection || this.awarenessClock >= Number.MAX_SAFE_INTEGER) return null;
    try {
      const clock = this.awarenessClock + 1;
      return { clock, frame: encodeAwarenessUpdate([{ clientId: this.replica.clientId, clock, state: null }], this.maxFrameBytes) };
    } catch {
      return null;
    }
  }

  private applyRemoteUpdate(token: number, update: Uint8Array): boolean {
    try {
      this.replica.applyUpdate(withoutDocumentFingerprint(update).slice());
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
      this.sendFrame(encodeUpdate(ownedUpdate, this.maxFrameBytes));
    } catch (cause) {
      this.failConnection(token, normalizeError('protocol', 'Failed to encode update', cause, CHANGE_TOO_LARGE));
    }
  }

  private publishAwareness(
    state: 'current' | null = 'current',
    delivery: 'queued' | 'best-effort' = 'queued'
  ): void {
    if (!this.isOpen || this.isDestroyed || !this.wantsConnection) return;
    if (this.awarenessBroadcastTimer) {
      clearTimeout(this.awarenessBroadcastTimer);
      this.awarenessBroadcastTimer = undefined;
    }
    if (this.awarenessClock >= Number.MAX_SAFE_INTEGER) {
      if (delivery === 'queued' && !this.reportedClockExhaustion) {
        this.reportedClockExhaustion = true;
        this.report(new CollaborationError('protocol', 'Awareness clock exhausted'));
      }
      return;
    }
    this.awarenessClock += 1;
    try {
      this.hasPublishedAwarenessForOpen = true;
      const frame = encodeAwarenessUpdate(
        [
          {
            clientId: this.replica.clientId,
            clock: this.awarenessClock,
            state:
              state === null
                ? null
                : {
                    user: this.awarenessUser,
                    cursor: this.awarenessCursor,
                  },
          },
        ],
        this.maxFrameBytes
      );
      if (delivery === 'best-effort') this.sendBestEffort(frame);
      else this.sendFrame(frame);
      this.lastAwarenessSentAt = Date.now();
    } catch (cause) {
      if (delivery === 'queued') {
        this.report(normalizeError('protocol', 'Failed to encode awareness update', cause));
      }
    }
  }

  private startAwarenessTimers(): void {
    this.stopAwarenessTimers();
    this.awarenessHeartbeatTimer = setInterval(() => {
      this.publishAwareness();
    }, AWARENESS_HEARTBEAT_INTERVAL_MS);
    this.awarenessExpiryTimer = setInterval(() => {
      if (
        expireAwarenessPeers(
          this.awarenessStore,
          Date.now(),
          AWARENESS_PEER_TIMEOUT_MS
        )
      ) {
        this.emitAwareness();
      }
    }, AWARENESS_EXPIRY_INTERVAL_MS);
    unrefTimer(this.awarenessHeartbeatTimer);
    unrefTimer(this.awarenessExpiryTimer);
  }

  private stopAwarenessTimers(): void {
    if (this.awarenessBroadcastTimer) clearTimeout(this.awarenessBroadcastTimer);
    if (this.awarenessHeartbeatTimer) clearInterval(this.awarenessHeartbeatTimer);
    if (this.awarenessExpiryTimer) clearInterval(this.awarenessExpiryTimer);
    this.awarenessBroadcastTimer = undefined;
    this.awarenessHeartbeatTimer = undefined;
    this.awarenessExpiryTimer = undefined;
  }

  private clearAwarenessPeers(): void {
    if (this.awarenessStore.size === 0) return;
    const hadPeers = this.peers.length > 0;
    this.awarenessStore.clear();
    if (hadPeers) this.emitAwareness();
  }

  private emitAwareness(): void {
    const peers = this.peers;
    for (const [id, listener] of [...this.awarenessListeners]) {
      if (this.awarenessListeners.get(id) !== listener) continue;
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

  private sendBestEffort(frame: Uint8Array): void {
    try {
      this.transport.send(frame.slice());
    } catch {}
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
