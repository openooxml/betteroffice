export type CollaborationUpdateOrigin = 'local' | 'remote';

export interface CollaborationReplica {
  readonly clientId: number;
  encodeStateVector(): Uint8Array;
  encodeStateAsUpdate(remoteStateVector?: Uint8Array): Uint8Array;
  applyUpdate(update: Uint8Array): unknown;
  onUpdate(
    listener: (update: Uint8Array, origin: CollaborationUpdateOrigin) => void
  ): () => void;
  /** Replicas that wrap a PresentationHandle must forward this to it. */
  setCollaborative?(): void;
}

export interface AsyncCollaborationReplica {
  readonly clientId: number;
  encodeStateVector(): Promise<Uint8Array>;
  encodeStateAsUpdate(remoteStateVector?: Uint8Array): Promise<Uint8Array>;
  /** Optional. Encodes the update for `remoteStateVector` as chunks of at most `maxChunkBytes`. */
  encodeStateAsUpdateChunks?(remoteStateVector: Uint8Array, maxChunkBytes: number): Promise<Uint8Array[]>;
  applyUpdate(update: Uint8Array): Promise<unknown>;
  /** Optional. Resolves once the worker has merged the updates as a single change. */
  applyUpdateChunks?(updates: readonly Uint8Array[]): Promise<unknown>;
  onUpdate(listener: (update: Uint8Array, origin: CollaborationUpdateOrigin) => void): () => void;
}

export type CollaborationTransportEvent =
  | { type: 'open' }
  | { type: 'message'; data: Uint8Array }
  | { type: 'close'; reason?: string }
  | { type: 'error'; error: unknown }
  | { type: 'drain' };

export interface CollaborationTransport {
  /** Starts one connection attempt; transports may also reopen while still subscribed. */
  connect(): void | Promise<void>;
  disconnect(): void | Promise<void>;
  /** Returns true only when the owned frame was accepted; false requires a later drain event. */
  send(data: Uint8Array): boolean;
  onEvent(listener: (event: CollaborationTransportEvent) => void): () => void;
}

export type CollaborationStatus = 'disconnected' | 'connecting' | 'connected' | 'destroyed';

export interface CollaborationStatusChange {
  status: CollaborationStatus;
  synced: boolean;
  /** When sharing ends, call `connect()` for `retry` or reload the page for `reload`. */
  ended?: 'retry' | 'reload';
}

export type CollaborationErrorCode = 'backpressure' | 'protocol' | 'replica' | 'transport';

export class CollaborationError extends Error {
  readonly code: CollaborationErrorCode;
  readonly cause: unknown;

  constructor(code: CollaborationErrorCode, message: string, cause?: unknown) {
    super(message);
    this.name = 'CollaborationError';
    this.code = code;
    this.cause = cause;
  }
}

export interface CollaborationProviderOptions {
  maxFrameBytes?: number;
  maxMessagesPerFrame?: number;
  maxPendingBytes?: number;
  user?: CollaborationUser;
}

export type CollaborationStatusListener = (change: CollaborationStatusChange) => void;
export type CollaborationErrorListener = (error: CollaborationError) => void;

export interface CollaborationUser {
  name: string;
  color?: string;
}

export interface PptxPresenceUser {
  name: string;
  color: string;
}

export interface PptxPresenceCursor {
  slideId: string;
  shapeId?: string;
}

export interface PptxPresenceState {
  clientId: number;
  clock: number;
  user: PptxPresenceUser;
  cursor: PptxPresenceCursor | null;
}

export interface PptxPresencePeer {
  state: PptxPresenceState;
  lastSeen: number;
  cursorMovedAt: number;
}

export type PptxPresenceListener = (peers: readonly PptxPresencePeer[]) => void;

export interface PptxPresence {
  readonly peers: readonly PptxPresencePeer[];
  setCursor(cursor: PptxPresenceCursor | null): void;
  onPresence(listener: PptxPresenceListener): () => void;
}
