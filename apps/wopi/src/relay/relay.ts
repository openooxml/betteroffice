import { timingSafeEqual } from "node:crypto";

import { MAX_COLLABORATION_FRAME_BYTES } from "@betteroffice/shared/collaboration-limits";
import type { FileSession } from "../session/fileSession";
import type { SessionRegistry } from "../session/registry";
import type { UserSession } from "../session/userSession";
import { decodeSequencedFrame, encodeSequenceAck } from "./sequence";
import {
  classifyFrame,
  encodeAwarenessFrameRaw,
  encodeAwarenessRemoval,
  encodeAwarenessUpdateRaw,
  encodeSyncStep1,
  encodeSyncStep2,
  encodeUpdateFrame,
  stripReservedSyncEntries,
  TOP_LEVEL_SYNC,
  type ParsedAwarenessEntry,
} from "./frames";

/** Minimal socket surface the relay needs. */
export interface RelaySocket {
  send(data: Uint8Array): unknown;
  close(code?: number, reason?: string): unknown;
  /** Ends the connection at once and gives up what is still queued. */
  terminate?(): unknown;
  ping?(data?: Uint8Array): unknown;
  /** Bytes accepted by send() that have not left the process yet. */
  getBufferedAmount?(): number;
  readonly readyState?: number;
  data?: RelaySocketData;
}

/** Data attached at upgrade time. */
export interface RelaySocketData {
  handle: string;
  baselineGeneration: number;
}

export interface ResolvedHandle {
  session: FileSession;
  user: UserSession;
}

const BACKPRESSURE_LIMIT_BYTES = MAX_COLLABORATION_FRAME_BYTES + 2 * 1024 * 1024;
const CONTROL_FRAME_HEADROOM_BYTES = 64 * 1024;
const MAX_FRAME_HEADER_BYTES = 10;
/**
 * Document data for one connection from the first frame that had to wait. A page with more than
 * MAX_COLLABORATION_FRAME_BYTES of unfinished work disconnects for good; closing before lets it come back.
 */
const SLOW_DATA_LIMIT_BYTES = MAX_COLLABORATION_FRAME_BYTES - 1024 * 1024;
/** This long after the last of it has left, the count starts anew. A page that reconnects waits as long. */
const SLOW_DATA_REST_MS = 250;
const AWARENESS_RATE_CAPACITY = 30;
const AWARENESS_REFILL_PER_SECOND = 30;
/** Client ids one socket may keep in awareness; a page announces only its own. */
export const MAX_AWARENESS_CLIENTS_PER_SOCKET = 8;
/** How long a closing socket may stand still: before anything left its queue, and after that. */
const CLOSING_STALL_MS = 16_000;
const CLOSING_PAUSE_MS = 104_000;
/** Payload of the ping behind the last byte: its pong says that the client has read everything. */
const DELIVERED = new TextEncoder().encode("delivered");

interface SocketState {
  ws: RelaySocket;
  session: FileSession;
  user: UserSession;
  generation: number;
  awareness: Map<number, number>;
  awarenessFrames: Map<number, Uint8Array>;
  bucketTokens: number;
  bucketAt: number;
  connectionId: string | null;
  appliedSeq: number;
  sequenceFailed: boolean;
  /** What waits for an empty queue: the state for the newest state vector asked for, and everybody's newest cursor. */
  owedSync: Uint8Array | null;
  owesAwareness: boolean;
  /** Bytes of document data since the first such frame that had to wait, that one included. */
  slowData: number;
  /** When the last frame of it that had to wait left the queue; Infinity while it waits. */
  slowDataAt: number;
}

/** A socket out of its room that closes once the client has read its queue. */
interface ClosingSocket {
  userId: string;
  fileKey: string;
  code: number;
  reason: string;
  timer: ReturnType<typeof setTimeout>;
  /** The least that was queued since the close; only less than that is progress. */
  queued: number;
  pinged: boolean;
}

function queuedBytes(ws: RelaySocket): number {
  return ws.getBufferedAmount?.() ?? 0;
}

function safeReason(reason: string): string {
  return reason.slice(0, 120);
}

function isEmptyUpdate(update: Uint8Array): boolean {
  return update.length === 0 || (update.length === 2 && update[0] === 0 && update[1] === 0);
}

export function isSessionUserAuthorized(session: FileSession, user: UserSession): boolean {
  return session.getUser(user.id) === user && session.isUserTokenValid(user.id);
}

/** Finds the file and user session for a handle with a constant time compare. */
export function findByHandle(registry: SessionRegistry, handle: string): ResolvedHandle | null {
  const candidate = Buffer.from(handle);
  let found: ResolvedHandle | null = null;
  for (const session of registry.list()) {
    for (const user of session.users) {
      const expected = Buffer.from(user.id);
      if (expected.length === candidate.length && timingSafeEqual(expected, candidate) && isSessionUserAuthorized(session, user)) {
        found = { session, user };
      }
    }
  }
  return found;
}

/** Authoritative WebSocket rooms, one per file session. */
export class CollabRelay {
  #registry: SessionRegistry;
  #byUser = new Map<string, SocketState>();
  #bySocket = new Map<RelaySocket, SocketState>();
  #rooms = new Map<string, Set<SocketState>>();
  #closing = new Map<RelaySocket, ClosingSocket>();
  #subscribed = new Set<FileSession>();

  constructor(registry: SessionRegistry) {
    this.#registry = registry;
  }

  get registry(): SessionRegistry {
    return this.#registry;
  }

  /** Resolves a session handle, or null. */
  resolve(handle: string): ResolvedHandle | null {
    return findByHandle(this.#registry, handle);
  }

  /** Registers a socket, replacing any previous socket for that user. */
  attach(ws: RelaySocket, resolved: ResolvedHandle, baselineGeneration: number | null): SocketState | null {
    if (baselineGeneration !== resolved.session.baselineGeneration) {
      try { ws.close(4409, "rejoin from source"); } catch {}
      return null;
    }
    const others = new Set([...(this.#rooms.get(resolved.session.fileKey) ?? [])].map((state) => state.user.id));
    for (const [socket, entry] of this.#closing) {
      if (entry.userId === resolved.user.id) this.#terminate(socket);
      else if (entry.fileKey === resolved.session.fileKey) others.add(entry.userId);
    }
    others.delete(resolved.user.id);
    const previous = this.#byUser.get(resolved.user.id);
    if (others.size >= resolved.session.maxEditorsPerFile) {
      try { ws.close(1013, "too many editors"); } catch {}
      return null;
    }
    const generation = resolved.session.connect(resolved.user.id);
    if (previous && previous.ws !== ws) {
      this.#remove(previous, true);
      this.#close(previous, 1000, "replaced");
    }
    if (!this.#subscribed.has(resolved.session)) {
      this.#subscribed.add(resolved.session);
      resolved.session.on("closed", () => this.closeSession(resolved.session, 1000, "session closed"));
      resolved.session.on("userInvalidated", ({ userId }) => this.closeUser(userId, 4401, "unauthorized"));
      resolved.session.on("rejoinRequired", () => this.#closeRoom(resolved.session, 4409, "rejoin from source"));
      resolved.session.on("writable", () => {
        const replica = resolved.session.replica;
        if (!replica || resolved.session.viewOnly) return;
        for (const state of [...(this.#rooms.get(resolved.session.fileKey) ?? [])]) {
          if (!state.user.canWrite || !this.#authorize(state)) continue;
          try {
            this.#send(state, encodeSyncStep1(replica.encodeStateVector()));
          } catch {
            this.#close(state, 1011, "sync failed");
          }
        }
      });
      resolved.session.on("replicaUpdate", ({ update }) => {
        this.#broadcastAll(resolved.session, encodeUpdateFrame(update));
      });
    }
    const state: SocketState = {
      ws,
      session: resolved.session,
      user: resolved.user,
      generation,
      awareness: new Map(),
      awarenessFrames: new Map(),
      bucketTokens: AWARENESS_RATE_CAPACITY,
      bucketAt: Date.now(),
      connectionId: null,
      appliedSeq: 0,
      sequenceFailed: false,
      owedSync: null,
      owesAwareness: false,
      slowData: 0,
      slowDataAt: 0,
    };
    this.#byUser.set(resolved.user.id, state);
    this.#bySocket.set(ws, state);
    let room = this.#rooms.get(resolved.session.fileKey);
    if (!room) {
      room = new Set();
      this.#rooms.set(resolved.session.fileKey, room);
    }
    room.add(state);
    this.#heartbeat(state);
    return state;
  }

  hasSocket(session: FileSession, userId: string): boolean {
    return this.#byUser.get(userId)?.session === session;
  }

  appliedSequence(session: FileSession, userId: string, connectionId: string): number | null {
    const state = this.#byUser.get(userId);
    if (!state || state.session !== session || state.connectionId !== connectionId || state.sequenceFailed) return null;
    return state.appliedSeq;
  }

  #remove(state: SocketState, broadcastRemoval: boolean): void {
    if (this.#byUser.get(state.user.id) === state) this.#byUser.delete(state.user.id);
    this.#bySocket.delete(state.ws);
    const room = this.#rooms.get(state.session.fileKey);
    if (room) {
      room.delete(state);
      if (room.size === 0) this.#rooms.delete(state.session.fileKey);
    }
    if (broadcastRemoval && state.awareness.size > 0) {
      const removal = encodeAwarenessRemoval(
        [...state.awareness.entries()].map(([clientId, clock]) => ({ clientId, clock })),
      );
      this.#broadcast(state, removal);
    }
  }

  /** Closes one user's socket and removes it from the relay. */
  closeUser(userId: string, code = 1000, reason = "session closed"): void {
    const state = this.#byUser.get(userId);
    if (!state) return;
    this.#remove(state, true);
    this.#close(state, code, reason);
  }

  /** Closes every socket in one file session room. */
  closeSession(session: FileSession, code = 1000, reason = "session closed"): void {
    this.#subscribed.delete(session);
    this.#closeRoom(session, code, reason);
  }

  #closeRoom(session: FileSession, code: number, reason: string): void {
    const room = this.#rooms.get(session.fileKey);
    if (!room) return;
    for (const state of [...room]) {
      this.#remove(state, false);
      this.#close(state, code, reason);
    }
  }

  /** Handles socket close and error: the user counts as disconnected. */
  detach(ws: RelaySocket): void {
    const state = this.#bySocket.get(ws);
    if (!state) return;
    const isCurrent = this.#byUser.get(state.user.id) === state;
    this.#remove(state, isCurrent);
    if (!isCurrent) return;
    try {
      void state.session.disconnect(state.user.id, state.generation).catch(() => {});
    } catch {}
  }

  /** Counts a socket ping or pong as a heartbeat. */
  ping(ws: RelaySocket): void {
    const state = this.#bySocket.get(ws);
    if (state) this.#heartbeat(state);
  }

  #heartbeat(state: SocketState): void {
    if (!this.#authorize(state)) return;
    try {
      state.session.heartbeat(state.user.id, state.generation);
    } catch {}
  }

  #close(state: SocketState, code: number, reason: string): void {
    state.sequenceFailed = true;
    const { ws } = state;
    if (this.#closing.has(ws)) return;
    if (queuedBytes(ws) > 0) {
      this.#closing.set(ws, {
        userId: state.user.id,
        fileKey: state.session.fileKey,
        code,
        reason: safeReason(reason),
        timer: setTimeout(() => this.#terminate(ws), CLOSING_STALL_MS).unref(),
        queued: queuedBytes(ws),
        pinged: false,
      });
      this.detach(ws);
      return;
    }
    try {
      ws.close(code, safeReason(reason));
    } catch {}
  }

  #forgetClosing(ws: RelaySocket): ClosingSocket | undefined {
    const closing = this.#closing.get(ws);
    if (closing) clearTimeout(closing.timer);
    this.#closing.delete(ws);
    return closing;
  }

  #terminate(ws: RelaySocket): void {
    this.#forgetClosing(ws);
    try {
      ws.terminate?.();
    } catch {}
  }

  /** Answers what a socket is owed; asks the client of a closing one, once its queue is empty, whether everything has arrived. */
  drained(ws: RelaySocket): void {
    const closing = this.#closing.get(ws);
    if (!closing) {
      const state = this.#bySocket.get(ws);
      if (!state || !this.#authorize(state)) return;
      if (state.slowDataAt === Infinity && queuedBytes(ws) === 0) state.slowDataAt = Date.now();
      this.#answer(state);
      return;
    }
    if (closing.pinged) return;
    const queued = queuedBytes(ws);
    if (queued >= closing.queued) return;
    closing.queued = queued;
    clearTimeout(closing.timer);
    if (queued > 0) {
      closing.timer = setTimeout(() => this.#terminate(ws), CLOSING_PAUSE_MS).unref();
      return;
    }
    closing.pinged = true;
    closing.timer = setTimeout(() => this.#finish(ws), CLOSING_PAUSE_MS).unref();
    try {
      ws.ping?.(DELIVERED);
    } catch {}
  }

  #finish(ws: RelaySocket): void {
    const closing = this.#forgetClosing(ws);
    if (!closing) return;
    try {
      if (queuedBytes(ws) > 0) ws.terminate?.();
      else ws.close(closing.code, closing.reason);
    } catch {}
  }

  #pong(ws: RelaySocket, data?: Uint8Array): void {
    if (data && this.#closing.get(ws)?.pinged && Buffer.from(DELIVERED).equals(data)) this.#finish(ws);
    else this.ping(ws);
  }

  #send(state: SocketState, frame: Uint8Array): boolean {
    if (!this.#authorize(state)) return false;
    const bytes = frame.byteLength;
    const isData = frame[0] === TOP_LEVEL_SYNC;
    try {
      const held = queuedBytes(state.ws) + (state.owedSync?.byteLength ?? 0);
      const fits = held === 0 || held + bytes + MAX_FRAME_HEADER_BYTES <= BACKPRESSURE_LIMIT_BYTES;
      if (held === 0 && Date.now() - state.slowDataAt >= SLOW_DATA_REST_MS) state.slowData = 0;
      const pageTakes = !isData || state.slowData === 0 || state.slowData + bytes <= SLOW_DATA_LIMIT_BYTES;
      if (fits && pageTakes) {
        const sent = state.ws.send(frame.slice());
        if (isData && (sent === -1 || state.slowData > 0)) state.slowData += bytes;
        if (isData && sent === -1) state.slowDataAt = Infinity;
        if (sent !== 0 && (sent !== -1 || state.slowData <= SLOW_DATA_LIMIT_BYTES)) return true;
      }
    } catch {}
    this.#close(state, 1013, "delivery dropped, reconnect");
    this.detach(state.ws);
    return false;
  }

  #authorize(state: SocketState): boolean {
    if (!this.#bySocket.has(state.ws)) return false;
    if (isSessionUserAuthorized(state.session, state.user)) return true;
    this.closeUser(state.user.id, 4401, "unauthorized");
    return false;
  }

  #broadcast(from: SocketState, frame: Uint8Array): void {
    const room = this.#rooms.get(from.session.fileKey);
    if (!room) return;
    for (const peer of [...room]) {
      if (peer !== from) this.#send(peer, frame);
    }
  }

  /** Cursors go out of date: a socket that is behind gets at once only who has gone, and the newest cursors after its queue and the answers it waits for. */
  #broadcastAwareness(from: SocketState, entries: ParsedAwarenessEntry[]): void {
    const room = this.#rooms.get(from.session.fileKey);
    if (!room) return;
    const gone = entries.filter((entry) => entry.isNull);
    const frame = encodeAwarenessFrameRaw(entries);
    const goneFrame = encodeAwarenessFrameRaw(gone);
    for (const peer of [...room]) {
      if (peer === from) continue;
      const behind = queuedBytes(peer.ws) > 0 || peer.owedSync !== null || peer.owesAwareness;
      if (behind && gone.length < entries.length) peer.owesAwareness = true;
      if (!behind) this.#send(peer, frame);
      else if (gone.length > 0) this.#send(peer, goneFrame);
    }
  }

  #broadcastAll(session: FileSession, frame: Uint8Array): void {
    const room = this.#rooms.get(session.fileKey);
    if (!room) return;
    for (const peer of [...room]) this.#send(peer, frame);
  }

  #consumeAwareness(state: SocketState): boolean {
    const now = Date.now();
    const elapsed = (now - state.bucketAt) / 1000;
    if (elapsed > 0) {
      state.bucketTokens = Math.min(
        AWARENESS_RATE_CAPACITY,
        state.bucketTokens + elapsed * AWARENESS_REFILL_PER_SECOND,
      );
      state.bucketAt = now;
    }
    if (state.bucketTokens < 1) return false;
    state.bucketTokens -= 1;
    return true;
  }

  /** Sends the state and the awareness a socket asked for, each once its queue is empty. */
  #answer(state: SocketState): void {
    const { ws, session, owedSync } = state;
    if (owedSync && queuedBytes(ws) === 0) {
      state.owedSync = null;
      const { replica } = session;
      if (!replica) {
        this.#close(state, 1011, "session is not open");
        return;
      }
      try {
        if (!this.#send(state, encodeSyncStep2(replica.encodeStateAsUpdate(owedSync)))) return;
        if (this.#canWrite(state)) this.#send(state, encodeSyncStep1(replica.encodeStateVector()));
      } catch {
        this.#close(state, 1011, "sync failed");
        return;
      }
    }
    if (!state.owesAwareness || queuedBytes(ws) > 0) return;
    state.owesAwareness = false;
    const sent = new Set<number>();
    for (const peer of this.#rooms.get(session.fileKey) ?? []) {
      if (peer === state) continue;
      for (const [clientId, payload] of peer.awarenessFrames) {
        if (sent.has(clientId)) continue;
        sent.add(clientId);
        if (!this.#send(state, bytesForAwareness(payload))) return;
      }
    }
  }

  #canWrite({ user, session }: SocketState): boolean {
    return user.canWrite && !session.viewOnly && session.isUserTokenValid(user.id);
  }

  /** Handles one incoming frame. */
  handleMessage(ws: RelaySocket, data: Uint8Array | ArrayBuffer | string): void {
    const state = this.#bySocket.get(ws);
    if (!state) return;
    if (!this.#authorize(state)) return;
    if (typeof data === "string") {
      this.#close(state, 1003, "binary frames only");
      return;
    }
    let bytes: Uint8Array = data instanceof Uint8Array ? data.slice() : new Uint8Array(data.slice(0));
    let sequence: ReturnType<typeof decodeSequencedFrame>;
    try {
      sequence = decodeSequencedFrame(bytes);
    } catch {
      this.#close(state, 1002, "malformed sequence frame");
      return;
    }
    if (sequence) {
      if (state.sequenceFailed) return;
      if (sequence.seq === 0 && state.connectionId === null) {
        state.connectionId = sequence.connectionId;
        this.#heartbeat(state);
        return;
      }
      if (sequence.connectionId !== state.connectionId || sequence.seq !== state.appliedSeq + 1) {
        this.#close(state, 1002, "invalid frame sequence");
        return;
      }
      bytes = sequence.payload;
    } else if (state.connectionId !== null) {
      this.#close(state, 1002, "missing frame sequence");
      return;
    }
    if (bytes.byteLength > MAX_COLLABORATION_FRAME_BYTES) {
      this.#close(state, 1009, "frame too large");
      return;
    }
    this.#heartbeat(state);
    const classified = classifyFrame(bytes);
    if (classified.kind === "invalid") {
      this.#close(state, 1002, "malformed collaboration frame");
      return;
    }
    if (classified.kind === "oversize-awareness") {
      this.#close(state, 1009, "awareness too large");
      return;
    }
    if (classified.kind === "auth") {
      this.#close(state, 1008, "auth messages are server only");
      return;
    }
    if (classified.hasAwareness && !this.#consumeAwareness(state)) {
      this.#close(state, 1008, "awareness rate exceeded");
      return;
    }
    const replica = state.session.replica;
    const canWrite = this.#canWrite(state);
    for (const message of classified.messages) {
      if (!this.#bySocket.has(ws)) return;
      if (message.type === "sync-step-1") {
        const vector = stripReservedSyncEntries(message.stateVector);
        if (queuedBytes(ws) + vector.byteLength > BACKPRESSURE_LIMIT_BYTES) {
          this.#close(state, 1013, "delivery dropped, reconnect");
          return;
        }
        state.owedSync = new Uint8Array(vector);
        this.#answer(state);
      } else if (message.type === "sync-step-2" || message.type === "update") {
        if (isEmptyUpdate(message.update)) continue;
        if (!canWrite) {
          this.#close(state, 4403, "read only");
          return;
        }
        const before = replica?.version;
        let result: ReturnType<FileSession["applyUpdate"]>;
        try {
          result = state.session.applyUpdate(state.user.id, message.update.slice());
        } catch {
          this.#close(state, 4400, "update rejected, resync");
          return;
        }
        if (result.accepted && replica && replica.version !== before) {
          this.#broadcast(state, encodeUpdateFrame(message.update));
        }
        for (const followUp of result.followUps ?? []) {
          this.#broadcastAll(state.session, encodeUpdateFrame(followUp));
        }
        if (!result.accepted) {
          if (result.reason === "causalGap") {
            if (sequence) {
              this.#close(state, 4400, "update rejected, resync");
              return;
            }
            if (replica) {
              try {
                if (!this.#send(state, encodeSyncStep1(replica.encodeStateVector()))) return;
              } catch {}
            }
            continue;
          }
          const readOnly = /read only|token expired|not connected|not open/i.test(result.reason);
          this.#close(state, readOnly ? 4403 : 4400, result.reason || "update rejected, resync");
          return;
        }
      } else if (message.type === "awareness") {
        const room = this.#rooms.get(state.session.fileKey);
        const ownedByOther = new Set<number>();
        if (room) {
          for (const peer of room) {
            if (peer === state) continue;
            for (const clientId of peer.awareness.keys()) ownedByOther.add(clientId);
          }
        }
        const accepted: ParsedAwarenessEntry[] = [];
        for (const entry of message.entries) {
          if (ownedByOther.has(entry.clientId)) continue;
          if (entry.isNull) {
            state.awareness.delete(entry.clientId);
            state.awarenessFrames.delete(entry.clientId);
          } else {
            if (!state.awareness.has(entry.clientId) && state.awareness.size >= MAX_AWARENESS_CLIENTS_PER_SOCKET) {
              this.#close(state, 1008, "too many awareness clients");
              this.detach(state.ws);
              return;
            }
            state.awareness.set(entry.clientId, entry.clock);
            state.awarenessFrames.set(entry.clientId, encodeAwarenessUpdateRaw([entry]));
          }
          accepted.push(entry);
        }
        if (accepted.length > 0) this.#broadcastAwareness(state, accepted);
      } else if (message.type === "query-awareness") {
        state.owesAwareness = true;
        this.#answer(state);
      }
    }
    if (sequence && !state.sequenceFailed) {
      state.appliedSeq = sequence.seq;
      this.#send(state, encodeSequenceAck(sequence));
    }
  }

  /** Bun WebSocket handlers for this relay. */
  get websocket() {
    return {
      maxPayloadLength: MAX_COLLABORATION_FRAME_BYTES + 4096,
      backpressureLimit: BACKPRESSURE_LIMIT_BYTES + CONTROL_FRAME_HEADROOM_BYTES,
      open: (ws: RelaySocket) => {
        const handle = ws.data?.handle;
        const resolved = handle ? this.resolve(handle) : null;
        if (!resolved) {
          try {
            ws.close(4401, "unauthorized");
          } catch {}
          return;
        }
        this.attach(ws, resolved, ws.data?.baselineGeneration ?? null);
      },
      message: (ws: RelaySocket, message: Uint8Array | ArrayBuffer | string) => {
        this.handleMessage(ws, message);
      },
      drain: (ws: RelaySocket) => {
        // Bun does not end the TCP connection for a close() inside this handler.
        setTimeout(() => this.drained(ws), 0);
      },
      close: (ws: RelaySocket) => {
        this.#forgetClosing(ws);
        this.detach(ws);
      },
      ping: (ws: RelaySocket) => {
        this.ping(ws);
      },
      pong: (ws: RelaySocket, data?: Uint8Array) => {
        this.#pong(ws, data);
      },
    };
  }
}

function bytesForAwareness(update: Uint8Array): Uint8Array {
  const parts = [encodeVarUintLocal(1), encodeVarUintLocal(update.byteLength), update];
  const out = new Uint8Array(parts.reduce((n, p) => n + p.byteLength, 0));
  let offset = 0;
  for (const part of parts) {
    out.set(part, offset);
    offset += part.byteLength;
  }
  return out;
}

function encodeVarUintLocal(value: number): Uint8Array {
  const bytes: number[] = [];
  let remaining = value;
  while (remaining >= 128) {
    bytes.push((remaining % 128) | 0x80);
    remaining = Math.floor(remaining / 128);
  }
  bytes.push(remaining);
  return Uint8Array.from(bytes);
}
