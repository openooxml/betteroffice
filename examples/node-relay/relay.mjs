import { isUtf8 } from "node:buffer";
import crypto from "node:crypto";

const WS_MAGIC = "258EAFA5-E914-47DA-95CA-C5AB0DC85B11";
const WS_KEY = /^[A-Za-z0-9+/]{22}==$/;
const ROOM_PATH = /^\/room\/([\w.-]{1,96})(\/opening)?$/;

export const MAX_FRAME_BYTES = 16 * 1024 * 1024;
const MAX_OPENING_BYTES = 64 * 1024 * 1024;
const MAX_RETAINED_OPENING_BYTES = 128 * 1024 * 1024;
const MAX_ROOMS = 128;
const MAX_CONNECTIONS = 128;
const MAX_PEERS_PER_ROOM = 16;
const MAX_SOCKET_BACKLOG = 2 * (MAX_FRAME_BYTES + 10);
const MAX_FRAGMENTS = 256;
const MAX_INCOMPLETE_MESSAGE_BYTES = 128 * 1024 * 1024;
const MESSAGE_ASSEMBLY_TIMEOUT_MS = 10_000;
const HEARTBEAT_MS = 30_000;
const CLAIM_TTL_MS = 25_000;
const FIRST_JOIN_TTL_MS = 30_000;
const SWEEP_MS = 1_000;
const UPGRADE_TIMEOUT_MS = 5_000;
const CLOSE_DEADLINE_MS = 250;

const SYNC = 0;
const AWARENESS = 1;
const AUTH = 2;
const QUERY_AWARENESS = 3;
const SYNC_STEP_1 = 0;
const MAX_SYNC_SUBTYPE = 2;
const AUTH_PERMISSION_DENIED = 0;
const MAX_MESSAGES_PER_FRAME = 4096;
const MAX_AWARENESS_BYTES = 32 * 1024;
const AWARENESS_BURST = 30;
const AWARENESS_PER_SECOND = 30;

const CLOSE_PROTOCOL = 1002;
const CLOSE_UNSUPPORTED = 1003;
const CLOSE_INVALID_DATA = 1007;
const CLOSE_POLICY = 1008;
const CLOSE_TOO_BIG = 1009;
const CLOSE_UNAVAILABLE = 1011;
const CLOSE_REFETCH = 1013;

function validRoomId(id) {
  return typeof id === "string" && id.length > 0 && id.length <= 96 &&
    !/[^\w.-]/.test(id) && id !== "." && id !== "..";
}

export function roomIdFromUrl(url, opening = false) {
  const match = url?.split("?", 1)[0].match(ROOM_PATH);
  if (!match || Boolean(match[2]) !== opening || !validRoomId(match[1])) return null;
  return match[1];
}

function upgradeKey(req) {
  const { headers } = req;
  const key = headers["sec-websocket-key"];
  if (
    req.method !== "GET" || req.httpVersion !== "1.1" ||
    headers.upgrade?.toLowerCase() !== "websocket" ||
    !headers.connection?.split(",").some((token) => token.trim().toLowerCase() === "upgrade") ||
    !WS_KEY.test(key ?? "") ||
    Buffer.from(key, "base64").toString("base64") !== key
  ) return null;
  return key;
}

function encodeFrame(opcode, payload) {
  const length = payload.length;
  let header;
  if (length < 126) {
    header = Buffer.alloc(2);
    header[1] = length;
  } else if (length < 65536) {
    header = Buffer.alloc(4);
    header[1] = 126;
    header.writeUInt16BE(length, 2);
  } else {
    header = Buffer.alloc(10);
    header[1] = 127;
    header.writeBigUInt64BE(BigInt(length), 2);
  }
  header[0] = 0x80 | opcode;
  return Buffer.concat([header, payload]);
}

function validCloseCode(code) {
  return code >= 1000 && code <= 1014 && ![1004, 1005, 1006].includes(code) ||
    code >= 3000 && code <= 4999;
}

function classifyFrame(bytes) {
  let offset = 0;
  let kind = "transient";
  let hasAwareness = false;
  let awarenessBytes = 0;
  let hasAuth = false;

  function readVarUint() {
    let value = 0;
    let multiplier = 1;
    for (let count = 0; count < 8 && offset < bytes.length; count += 1) {
      const byte = bytes[offset++];
      const digit = byte & 0x7f;
      if (digit > Math.floor((Number.MAX_SAFE_INTEGER - value) / multiplier)) return null;
      value += digit * multiplier;
      if ((byte & 0x80) === 0) return count > 0 && digit === 0 ? null : value;
      multiplier *= 128;
    }
    return null;
  }

  function readPayload() {
    const length = readVarUint();
    if (length === null || length > bytes.length - offset) return null;
    const start = offset;
    offset += length;
    return bytes.subarray(start, offset);
  }

  if (!bytes.length) return { kind: "invalid" };
  for (let count = 0; offset < bytes.length; count += 1) {
    if (count >= MAX_MESSAGES_PER_FRAME) return { kind: "invalid" };
    const type = readVarUint();
    if (type === SYNC) {
      const subtype = readVarUint();
      if (subtype === null || subtype > MAX_SYNC_SUBTYPE || readPayload() === null) return { kind: "invalid" };
      if (subtype !== SYNC_STEP_1) kind = "document";
    } else if (type === AWARENESS) {
      const payload = readPayload();
      if (payload === null) return { kind: "invalid" };
      hasAwareness = true;
      awarenessBytes += payload.length;
    } else if (type === AUTH) {
      const subtype = readVarUint();
      const reason = readPayload();
      if (subtype !== AUTH_PERMISSION_DENIED || reason === null || !isUtf8(reason)) return { kind: "invalid" };
      hasAuth = true;
    } else if (type !== QUERY_AWARENESS) {
      return { kind: "invalid" };
    }
  }

  if (hasAuth) kind = "auth";
  if (awarenessBytes > MAX_AWARENESS_BYTES) kind = "oversize-awareness";
  return { kind, hasAwareness };
}

export function createRelay({
  authorize = () => true,
  log = () => {},
  now = Date.now,
  onClaimExpired = () => {},
  maxRooms = MAX_ROOMS,
  maxConnections = MAX_CONNECTIONS,
  maxOpeningBytes = MAX_OPENING_BYTES,
  maxRetainedOpeningBytes = MAX_RETAINED_OPENING_BYTES,
  maxSocketBacklog = MAX_SOCKET_BACKLOG,
  maxIncompleteMessageBytes = MAX_INCOMPLETE_MESSAGE_BYTES,
  messageAssemblyTimeoutMs = MESSAGE_ASSEMBLY_TIMEOUT_MS,
  heartbeatMs = HEARTBEAT_MS,
  firstJoinTtlMs = FIRST_JOIN_TTL_MS,
  sweepMs = SWEEP_MS,
  closeDeadlineMs = CLOSE_DEADLINE_MS,
} = {}) {
  const rooms = new Map();
  const sockets = new Set();
  let generation = BigInt(`0x${crypto.randomBytes(16).toString("hex")}`);
  let retainedOpeningBytes = 0;
  let incompleteMessageBytes = 0;
  let shuttingDown = false;

  async function isAuthorized(roomId, request) {
    try {
      return Boolean(await authorize(roomId, request));
    } catch {
      return false;
    }
  }

  function dropRoom(room) {
    if (rooms.get(room.id) !== room) return;
    retainedOpeningBytes -= room.opening?.length ?? 0;
    room.opening = null;
    rooms.delete(room.id);
    if (room.claim) onClaimExpired(room.id, room.claim);
    log("room removed", room.id);
  }

  function currentRoom(id, time) {
    const room = rooms.get(id);
    if (!room || room.peers.size > 0 || time < room.expiresAt) return room;
    dropRoom(room);
    return undefined;
  }

  function sweep(time = now()) {
    for (const id of rooms.keys()) currentRoom(id, time);
  }

  function broadcastPeers(room) {
    const payload = Buffer.from(JSON.stringify({ type: "peers", count: room.peers.size }));
    const frame = encodeFrame(0x1, payload);
    for (const peer of room.peers) peer.send(frame);
  }

  function endSocket(socket, bytes) {
    const deadline = setTimeout(() => socket.destroy(), closeDeadlineMs);
    deadline.unref();
    socket.once("close", () => clearTimeout(deadline));
    socket.end(bytes);
    socket.resume();
  }

  class Peer {
    constructor(socket, room) {
      this.socket = socket;
      this.room = room;
      this.header = Buffer.alloc(14);
      this.headerBytes = 0;
      this.frame = null;
      this.fragments = [];
      this.fragmentBytes = 0;
      this.assemblyBytes = 0;
      this.assemblyTimer = null;
      this.awarenessTokens = AWARENESS_BURST;
      this.awarenessAt = now();
      this.alive = true;
      this.closed = false;
    }

    send(frame) {
      if (this.closed || this.socket.destroyed) return;
      if (this.socket.writableLength + frame.length > maxSocketBacklog) {
        this.close(CLOSE_UNAVAILABLE, "Socket backlog");
        return;
      }
      this.socket.write(frame);
    }

    close(code, reason) {
      const body = Buffer.alloc(2 + Buffer.byteLength(reason));
      body.writeUInt16BE(code);
      body.write(reason, 2);
      this.finish(body);
    }

    finish(payload) {
      if (this.closed || this.socket.destroyed) return;
      this.leave();
      const frame = encodeFrame(0x8, payload);
      endSocket(this.socket, this.socket.writableLength + frame.length <= maxSocketBacklog ? frame : undefined);
    }

    clearAssembly() {
      clearTimeout(this.assemblyTimer);
      this.assemblyTimer = null;
      incompleteMessageBytes -= this.assemblyBytes;
      this.assemblyBytes = 0;
      this.fragments = [];
      this.fragmentBytes = 0;
    }

    leave() {
      if (this.closed) return;
      this.closed = true;
      this.frame = null;
      this.clearAssembly();
      const { room } = this;
      if (!room?.peers.delete(this)) return;
      if (room.peers.size === 0) dropRoom(room);
      else queueMicrotask(() => broadcastPeers(room));
    }

    readHeader() {
      const first = this.header[0];
      const fin = (first & 0x80) !== 0;
      const opcode = first & 0x0f;
      const lengthCode = this.header[1] & 0x7f;
      const control = opcode >= 0x8;
      if (first & 0x70) return this.close(CLOSE_PROTOCOL, "Reserved bits set");
      if (!(this.header[1] & 0x80)) return this.close(CLOSE_PROTOCOL, "Client frames must be masked");
      if (![0x0, 0x1, 0x2, 0x8, 0x9, 0xa].includes(opcode)) {
        return this.close(CLOSE_PROTOCOL, "Unknown opcode");
      }
      if (control && (!fin || lengthCode > 125)) return this.close(CLOSE_PROTOCOL, "Invalid control frame");

      let length = lengthCode;
      if (lengthCode === 126) {
        length = this.header.readUInt16BE(2);
        if (length < 126) return this.close(CLOSE_PROTOCOL, "Non-minimal frame length");
      } else if (lengthCode === 127) {
        const size = this.header.readBigUInt64BE(2);
        if (this.header[2] & 0x80) return this.close(CLOSE_PROTOCOL, "Invalid 64-bit frame length");
        if (size < 65536n) return this.close(CLOSE_PROTOCOL, "Non-minimal frame length");
        if (size > BigInt(MAX_FRAME_BYTES)) return this.close(CLOSE_TOO_BIG, "Frame too large");
        length = Number(size);
      }
      if (opcode === 0x0 && !this.fragments.length) return this.close(CLOSE_PROTOCOL, "Unexpected continuation");
      if ((opcode === 0x1 || opcode === 0x2) && this.fragments.length) {
        return this.close(CLOSE_PROTOCOL, "Expected continuation");
      }
      if (opcode === 0x1) return this.close(CLOSE_UNSUPPORTED, "Binary messages only");
      if (opcode === 0x0 && this.fragments.length >= MAX_FRAGMENTS) {
        return this.close(CLOSE_TOO_BIG, "Too many fragments");
      }
      if (!control && this.fragmentBytes + length > MAX_FRAME_BYTES) {
        return this.close(CLOSE_TOO_BIG, "Message too large");
      }

      if (!control && !this.assemblyTimer) {
        this.assemblyTimer = setTimeout(
          () => this.close(CLOSE_POLICY, "Message assembly timed out"), messageAssemblyTimeoutMs,
        );
        this.assemblyTimer.unref();
      }
      this.frame = { fin, opcode, length, maskOffset: this.headerBytes - 4, payload: Buffer.alloc(0), received: 0 };
    }

    onData(chunk) {
      let offset = 0;
      while (!this.closed && offset < chunk.length) {
        if (!this.frame) {
          if (this.headerBytes < 2) {
            const count = chunk.copy(
              this.header, this.headerBytes, offset, Math.min(chunk.length, offset + 2 - this.headerBytes),
            );
            this.headerBytes += count;
            offset += count;
            if (this.headerBytes < 2) return;
          }
          const lengthCode = this.header[1] & 0x7f;
          const extendedBytes = lengthCode === 127 ? 8 : lengthCode === 126 ? 2 : 0;
          const maskBytes = this.header[1] & 0x80 ? 4 : 0;
          const headerLength = 2 + extendedBytes + maskBytes;
          const count = chunk.copy(
            this.header, this.headerBytes, offset, Math.min(chunk.length, offset + headerLength - this.headerBytes),
          );
          this.headerBytes += count;
          offset += count;
          if (this.headerBytes < headerLength) return;
          this.readHeader();
          this.headerBytes = 0;
          if (this.closed) return;
        }

        const frame = this.frame;
        const count = Math.min(frame.length - frame.received, chunk.length - offset);
        const received = frame.received + count;
        if (received > frame.payload.length) {
          // Grow with received bytes so a header alone can't reserve a whole frame.
          let capacity = Math.min(frame.length, Math.max(received, frame.payload.length * 2));
          if (frame.opcode < 0x8) {
            const available = frame.payload.length + maxIncompleteMessageBytes - incompleteMessageBytes;
            if (received > available) return this.close(CLOSE_TOO_BIG, "Incomplete message capacity reached");
            capacity = Math.min(capacity, available);
            const growth = capacity - frame.payload.length;
            incompleteMessageBytes += growth;
            this.assemblyBytes += growth;
          }
          const payload = Buffer.allocUnsafe(capacity);
          frame.payload.copy(payload, 0, 0, frame.received);
          frame.payload = payload;
        }
        for (let i = 0; i < count; i += 1) {
          const index = frame.received + i;
          frame.payload[index] = chunk[offset + i] ^ this.header[frame.maskOffset + (index & 3)];
        }
        offset += count;
        frame.received = received;
        if (received < frame.length) return;
        this.frame = null;
        this.onFrame(frame);
      }
    }

    onFrame({ fin, opcode, payload }) {
      if (opcode === 0x8) {
        if (payload.length === 1 || (payload.length >= 2 && !validCloseCode(payload.readUInt16BE()))) {
          return this.close(CLOSE_PROTOCOL, "Invalid close code");
        }
        if (payload.length >= 2 && !isUtf8(payload.subarray(2))) {
          return this.close(CLOSE_INVALID_DATA, "Invalid close reason");
        }
        return this.finish(payload);
      }
      if (opcode === 0x9) return this.send(encodeFrame(0xa, payload));
      if (opcode === 0xa) {
        this.alive = true;
        return;
      }

      if (opcode === 0x2 && fin) {
        this.clearAssembly();
        return this.deliver(payload);
      }
      this.fragments.push(payload);
      this.fragmentBytes += payload.length;
      if (!fin) return;
      const whole = Buffer.concat(this.fragments, this.fragmentBytes);
      this.clearAssembly();
      this.deliver(whole);
    }

    consumeAwarenessToken() {
      const time = now();
      const elapsed = (time - this.awarenessAt) / 1000;
      if (elapsed > 0) {
        this.awarenessTokens = Math.min(AWARENESS_BURST, this.awarenessTokens + elapsed * AWARENESS_PER_SECOND);
        this.awarenessAt = time;
      }
      if (this.awarenessTokens < 1) return false;
      this.awarenessTokens -= 1;
      return true;
    }

    deliver(payload) {
      const { kind, hasAwareness } = classifyFrame(payload);
      if (kind === "invalid") return this.close(CLOSE_PROTOCOL, "Malformed collaboration frame");
      if (kind === "oversize-awareness") return this.close(CLOSE_TOO_BIG, "Awareness exceeds 32 KiB");
      if (kind === "auth") return this.close(CLOSE_POLICY, "Auth messages are server-only");
      if (hasAwareness && !this.consumeAwarenessToken()) {
        return this.close(CLOSE_POLICY, "Awareness frame rate exceeded");
      }
      let frame;
      for (const peer of this.room.peers) {
        if (peer === this || peer.closed) continue;
        frame ??= encodeFrame(0x2, payload);
        peer.send(frame);
      }
    }
  }

  function reject(socket, status, message, headers = "") {
    if (!socket.destroyed) {
      endSocket(socket, `HTTP/1.1 ${status} ${message}\r\n${headers}Connection: close\r\nContent-Length: 0\r\n\r\n`);
    }
  }

  async function handleUpgrade(req, socket, head) {
    socket.on("error", () => socket.destroy());
    const key = upgradeKey(req);
    if (!key) return reject(socket, 400, "Bad Request");
    if (req.headers["sec-websocket-version"] !== "13") {
      return reject(socket, 426, "Upgrade Required", "Sec-WebSocket-Version: 13\r\n");
    }
    const id = roomIdFromUrl(req.url);
    if (!id) return reject(socket, 404, "Not Found");
    if (shuttingDown || sockets.size >= maxConnections) return reject(socket, 503, "Connection limit");

    sockets.add(socket);
    socket.once("close", () => sockets.delete(socket));
    socket.pause();
    socket.setTimeout(UPGRADE_TIMEOUT_MS, () => socket.destroy());
    if (!(await isAuthorized(id, req))) {
      socket.setTimeout(0);
      return reject(socket, 403, "Forbidden");
    }
    if (socket.destroyed) return;

    const room = currentRoom(id, now());
    const requestedGenerations = new URL(req.url, "http://localhost").searchParams.getAll("generation");
    const hasGeneration = room?.opening && requestedGenerations.length === 1 &&
      requestedGenerations[0] === room.generation;
    socket.setTimeout(0);
    if (hasGeneration && room.peers.size >= MAX_PEERS_PER_ROOM) return reject(socket, 503, "Room full");

    const accept = crypto.createHash("sha1").update(key + WS_MAGIC).digest("base64");
    socket.setNoDelay(true);
    socket.write(
      `HTTP/1.1 101 Switching Protocols\r\nUpgrade: websocket\r\nConnection: Upgrade\r\nSec-WebSocket-Accept: ${accept}\r\n\r\n`,
    );
    const peer = new Peer(socket, room);
    if (!hasGeneration) {
      peer.close(CLOSE_REFETCH, "Opening state changed; refetch");
      return;
    }

    room.peers.add(peer);
    socket.on("data", (chunk) => peer.onData(chunk));
    socket.once("end", () => peer.close(1000, ""));
    socket.once("close", () => peer.leave());
    const welcome = { type: "welcome", peerId: crypto.randomBytes(8).toString("hex"), hasOpeningState: true };
    peer.send(encodeFrame(0x1, Buffer.from(JSON.stringify(welcome))));
    broadcastPeers(room);
    log("join", id, welcome.peerId, room.peers.size);
    if (head?.length) peer.onData(head);
    socket.resume();
  }

  const ping = encodeFrame(0x9, Buffer.alloc(0));
  const heartbeat = setInterval(() => {
    for (const room of rooms.values()) {
      for (const peer of room.peers) {
        if (peer.closed) continue;
        if (!peer.alive) {
          peer.close(CLOSE_UNAVAILABLE, "Heartbeat timeout");
          continue;
        }
        peer.alive = false;
        peer.send(ping);
      }
    }
  }, heartbeatMs);
  heartbeat.unref();
  const expiry = setInterval(sweep, sweepMs);
  expiry.unref();

  function openingState(id) {
    if (!validRoomId(id)) return { error: "invalid room id" };
    const time = now();
    const room = currentRoom(id, time);
    if (room?.opening) return { seed: room.opening.toString("base64"), generation: room.generation };
    if (room?.claim) return { wait: true, peers: 0 };
    if (rooms.size >= maxRooms) sweep(time);
    if (shuttingDown || rooms.size >= maxRooms) return { error: "room capacity reached" };
    const token = crypto.randomBytes(16).toString("hex");
    rooms.set(id, { id, peers: new Set(), opening: null, claim: token, expiresAt: time + CLAIM_TTL_MS });
    return { claim: token, peers: 0 };
  }

  function claimedRoom(id, token, time) {
    const room = currentRoom(id, time);
    if (!shuttingDown && token && room?.claim === token) return room;
    return undefined;
  }

  function publishOpening(id, token, bytes) {
    const time = now();
    const room = claimedRoom(id, token, time);
    if (!room) return { ok: false, status: 409, error: "stale claim" };
    if (!bytes || bytes.length < 2) return { ok: false, status: 400, error: "empty state" };
    if (bytes.length > maxOpeningBytes) return { ok: false, status: 413, error: "state too large" };
    if (retainedOpeningBytes + bytes.length > maxRetainedOpeningBytes) sweep(time);
    if (retainedOpeningBytes + bytes.length > maxRetainedOpeningBytes) {
      return { ok: false, status: 429, error: "opening state capacity reached" };
    }
    room.opening = Buffer.from(bytes);
    room.claim = null;
    room.generation = (++generation).toString();
    room.expiresAt = time + firstJoinTtlMs;
    retainedOpeningBytes += room.opening.length;
    return { ok: true, bytes: room.opening.length };
  }

  return {
    handleUpgrade,
    isAuthorized,
    openingState,
    claimDeadline: (id, token) => claimedRoom(id, token, now())?.expiresAt,
    publishOpening,
    stats() {
      let peers = 0;
      for (const room of rooms.values()) peers += room.peers.size;
      return { rooms: rooms.size, peers };
    },
    close() {
      shuttingDown = true;
      clearInterval(heartbeat);
      clearInterval(expiry);
      for (const socket of sockets) socket.destroy();
      rooms.clear();
      retainedOpeningBytes = 0;
    },
    limits: { MAX_FRAME_BYTES, MAX_OPENING_BYTES: maxOpeningBytes, MAX_PEERS_PER_ROOM, MAX_FRAGMENTS, CLAIM_TTL_MS },
  };
}
