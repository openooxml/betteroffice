// A minimal collaboration relay for Node — one room per document, no dependencies.
//
// The relay is deliberately dumb: it forwards Yjs sync and awareness frames to the other peers in
// the room and never interprets them. The CRDT does the work, so the server only needs to know
// which peers share a room.
//
// Zero dependencies is a constraint, not a boast: this file carries its own RFC 6455 framing
// (handshake, masking, fragmentation, ping/pong, close) so the sample runs on a bare Node install
// and shows every byte the wire carries. Use `ws` or the Cloudflare relay in apps/relay if you want
// a maintained implementation instead of a reference one.
//
// The one piece of state that is NOT the CRDT is the room's *opening state*. Two peers that import
// the same document bytes independently produce two unrelated Yrs id spaces, and merging those
// duplicates the document. So the first visitor of an empty room builds the opening state in its own
// editor and publishes it here; every later visitor starts from exactly those bytes. See
// docs/content/docs/collaboration-hosting.mdx for the full argument.

import crypto from "node:crypto";

const WS_MAGIC = "258EAFA5-E914-47DA-95CA-C5AB0DC85B11";

/** Matches `shared/collaboration-limits.ts`: relays must accept a full collaboration frame. */
export const MAX_FRAME_BYTES = 16 * 1024 * 1024;
const MAX_OPENING_BYTES = 64 * 1024 * 1024;
const MAX_PEERS_PER_ROOM = 16;
const MAX_SOCKET_BACKLOG = 12 * 1024 * 1024;
const HEARTBEAT_MS = 30_000;
const CLAIM_TTL_MS = 25_000;

const CLOSE_PROTOCOL = 1002;
const CLOSE_TOO_BIG = 1009;
const CLOSE_UNAVAILABLE = 1011;

const ROOM_PATH = /^\/rooms\/([\w.-]{1,96})$/;

function acceptKey(key) {
  return crypto.createHash("sha1").update(key + WS_MAGIC).digest("base64");
}

/** One server-to-client frame. Server frames are never masked. */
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

/**
 * @param {object} [options]
 * @param {(roomId: string) => boolean | Promise<boolean>} [options.authorize]
 *   Called once per upgrade. Return false to refuse the room (unknown document, no access). This is
 *   where a host plugs in its own document lookup and room authorization; the relay stays generic.
 * @param {(…args: unknown[]) => void} [options.log]
 */
export function createRelay({ authorize = () => true, log = () => {} } = {}) {
  /** roomId -> { peers: Map<string, Peer>, opening: Buffer|null, claim: {token, at}|null } */
  const rooms = new Map();

  function room(id) {
    let r = rooms.get(id);
    if (!r) {
      r = { peers: new Map(), opening: null, claim: null };
      rooms.set(id, r);
    }
    return r;
  }

  function control(peer, value) {
    peer.sendText(JSON.stringify(value));
  }

  function broadcastPeers(r) {
    const payload = JSON.stringify({ type: "peers", count: r.peers.size });
    for (const peer of r.peers.values()) peer.sendText(payload);
  }

  function leave(peer) {
    const r = rooms.get(peer.roomId);
    if (!r) return;
    if (r.peers.get(peer.id) === peer) r.peers.delete(peer.id);
    broadcastPeers(r);
    if (r.peers.size > 0) return;
    // The opening state belongs to the room that was open. Drop it: the next visitor rebuilds it
    // from whatever the last save wrote, which is the only state that is still true.
    rooms.delete(peer.roomId);
    log("room closed", peer.roomId);
  }

  class Peer {
    constructor(socket, roomId, id) {
      this.socket = socket;
      this.roomId = roomId;
      this.id = id;
      this.buffer = Buffer.alloc(0);
      this.fragments = [];
      this.fragmentBytes = 0;
      this.fragmentOpcode = 0;
      this.alive = true;
      this.closed = false;
    }

    sendFrame(opcode, payload) {
      if (this.closed || this.socket.destroyed) return;
      if (this.socket.writableLength > MAX_SOCKET_BACKLOG) {
        // A peer that cannot keep up is dropped rather than buffered without bound.
        this.close(CLOSE_UNAVAILABLE, "backlog");
        return;
      }
      try {
        this.socket.write(encodeFrame(opcode, payload));
      } catch {
        this.close(CLOSE_UNAVAILABLE, "write failed");
      }
    }

    sendText(text) {
      this.sendFrame(0x1, Buffer.from(text, "utf8"));
    }

    sendBinary(bytes) {
      this.sendFrame(0x2, bytes);
    }

    ping() {
      this.sendFrame(0x9, Buffer.alloc(0));
    }

    close(code, reason = "") {
      if (this.closed) return;
      this.closed = true;
      try {
        const body = Buffer.alloc(2 + Buffer.byteLength(reason));
        body.writeUInt16BE(code, 0);
        body.write(reason, 2);
        this.socket.write(encodeFrame(0x8, body));
      } catch {}
      try {
        this.socket.end();
      } catch {}
      leave(this);
    }

    onData(chunk) {
      if (this.closed) return;
      this.buffer = this.buffer.length ? Buffer.concat([this.buffer, chunk]) : chunk;
      // 14 bytes is the largest possible header (2 + 8 length + 4 mask).
      if (this.buffer.length > MAX_FRAME_BYTES + 14) return this.close(CLOSE_TOO_BIG, "frame too large");
      for (;;) {
        if (this.buffer.length < 2) return;
        const fin = (this.buffer[0] & 0x80) !== 0;
        const opcode = this.buffer[0] & 0x0f;
        const masked = (this.buffer[1] & 0x80) !== 0;
        let length = this.buffer[1] & 0x7f;
        let offset = 2;
        if (length === 126) {
          if (this.buffer.length < 4) return;
          length = this.buffer.readUInt16BE(2);
          offset = 4;
        } else if (length === 127) {
          if (this.buffer.length < 10) return;
          const big = this.buffer.readBigUInt64BE(2);
          if (big > BigInt(MAX_FRAME_BYTES)) return this.close(CLOSE_TOO_BIG, "frame too large");
          length = Number(big);
          offset = 10;
        }
        if (length > MAX_FRAME_BYTES) return this.close(CLOSE_TOO_BIG, "frame too large");
        const maskLength = masked ? 4 : 0;
        if (this.buffer.length < offset + maskLength + length) return;
        if (!masked) return this.close(CLOSE_PROTOCOL, "client frames must be masked");

        const mask = this.buffer.subarray(offset, offset + 4);
        const payload = Buffer.allocUnsafe(length);
        const start = offset + 4;
        for (let i = 0; i < length; i += 1) payload[i] = this.buffer[start + i] ^ mask[i & 3];
        this.buffer = this.buffer.subarray(start + length);

        if (opcode === 0x8) return this.close(1000, "");
        if (opcode === 0x9) {
          this.sendFrame(0xa, payload);
          continue;
        }
        if (opcode === 0xa) {
          this.alive = true;
          continue;
        }
        if (opcode === 0x1 || opcode === 0x2) {
          if (this.fragments.length) return this.close(CLOSE_PROTOCOL, "expected continuation");
          if (fin) {
            this.deliver(payload);
            continue;
          }
          this.fragments = [payload];
          this.fragmentOpcode = opcode;
          this.fragmentBytes = payload.length;
          continue;
        }
        if (opcode === 0x0) {
          if (!this.fragments.length) return this.close(CLOSE_PROTOCOL, "unexpected continuation");
          this.fragmentBytes += payload.length;
          if (this.fragmentBytes > MAX_FRAME_BYTES) return this.close(CLOSE_TOO_BIG, "message too large");
          this.fragments.push(payload);
          if (!fin) continue;
          const whole = Buffer.concat(this.fragments, this.fragmentBytes);
          this.fragments = [];
          this.fragmentBytes = 0;
          this.deliver(whole);
          continue;
        }
        return this.close(CLOSE_PROTOCOL, `unsupported opcode ${opcode}`);
      }
    }

    /** One complete message from this peer: forward it to every other peer in the room. */
    deliver(payload) {
      const r = rooms.get(this.roomId);
      if (!r) return;
      for (const peer of r.peers.values()) {
        if (peer === this) continue;
        peer.sendBinary(payload);
      }
    }
  }

  function reject(socket, status, message) {
    try {
      socket.write(`HTTP/1.1 ${status} ${message}\r\nconnection: close\r\ncontent-length: 0\r\n\r\n`);
    } catch {}
    try {
      socket.destroy();
    } catch {}
  }

  function upgrade(req, socket) {
    const key = String(req.headers["sec-websocket-key"] || "");
    if (!key || String(req.headers.upgrade || "").toLowerCase() !== "websocket") {
      return reject(socket, 400, "Bad Request");
    }
    socket.write(
      [
        "HTTP/1.1 101 Switching Protocols",
        "Upgrade: websocket",
        "Connection: Upgrade",
        `Sec-WebSocket-Accept: ${acceptKey(key)}`,
        "\r\n",
      ].join("\r\n"),
    );
    socket.setNoDelay(true);
    // An editor sends whole updates; a large frame arriving slowly must not be cut off by a socket
    // timeout. Liveness is the heartbeat below, not an idle timeout.
    socket.setTimeout(0);
    return true;
  }

  /** Wire to your http server: `server.on("upgrade", (req, socket, head) => relay.handleUpgrade(...))`. */
  async function handleUpgrade(req, socket, head) {
    let roomId;
    try {
      const path = new URL(req.url, "http://relay").pathname;
      const match = path.match(ROOM_PATH);
      if (!match) return reject(socket, 404, "Not Found");
      roomId = match[1];
      if (!(await authorize(roomId))) return reject(socket, 403, "Forbidden");
      if (room(roomId).peers.size >= MAX_PEERS_PER_ROOM) return reject(socket, 503, "Room full");
    } catch {
      return reject(socket, 400, "Bad Request");
    }

    if (!upgrade(req, socket)) return;
    const peer = new Peer(socket, roomId, crypto.randomBytes(8).toString("hex"));
    const r = room(roomId);
    r.peers.set(peer.id, peer);

    socket.on("data", (chunk) => peer.onData(chunk));
    socket.on("error", () => peer.close(CLOSE_UNAVAILABLE, "socket error"));
    socket.on("close", () => peer.close(1000, ""));
    socket.on("end", () => peer.close(1000, ""));
    if (head?.length) peer.onData(head);

    control(peer, { type: "welcome", peerId: peer.id, hasOpeningState: !!r.opening });
    broadcastPeers(r);
    log("join", roomId, peer.id, `${r.peers.size} in room`);
  }

  // A peer that misses one heartbeat round is dropped, and its leave is broadcast to the room.
  const heartbeat = setInterval(() => {
    for (const r of [...rooms.values()]) {
      for (const peer of [...r.peers.values()]) {
        if (!peer.alive) {
          peer.close(CLOSE_UNAVAILABLE, "heartbeat");
          continue;
        }
        peer.alive = false;
        peer.ping();
      }
    }
  }, HEARTBEAT_MS);
  heartbeat.unref?.();

  /**
   * The opening state a joining editor must start from.
   *
   * - `{ seed }` — the room already has one; pass it as `initialUpdate`.
   * - `{ claim }` — the room is empty and you are first: open the document, encode your replica, and
   *   POST it back with this token.
   * - `{ wait: true }` — another visitor holds the claim; poll until the seed arrives, because two
   *   different opening states would duplicate the document on merge.
   */
  function openingState(roomId) {
    const r = room(roomId);
    if (r.opening) return { seed: r.opening.toString("base64"), peers: r.peers.size };
    if (r.claim && Date.now() - r.claim.at < CLAIM_TTL_MS) return { wait: true, peers: r.peers.size };
    r.claim = { token: crypto.randomBytes(16).toString("hex"), at: Date.now() };
    return { claim: r.claim.token, peers: r.peers.size };
  }

  /** Publish the opening state for a claimed room. A wrong or expired token writes nothing. */
  function publishOpening(roomId, token, bytes) {
    const r = room(roomId);
    if (!r.claim || !token || r.claim.token !== token) return { ok: false, error: "stale claim" };
    if (!bytes || bytes.length < 2) return { ok: false, error: "empty state" };
    if (bytes.length > MAX_OPENING_BYTES) return { ok: false, error: "state too large" };
    r.opening = Buffer.from(bytes);
    r.claim = null;
    return { ok: true, bytes: r.opening.length };
  }

  function stats() {
    const out = { rooms: 0, peers: 0, roomsOpen: [] };
    for (const [id, r] of rooms) {
      out.rooms += 1;
      out.peers += r.peers.size;
      out.roomsOpen.push({ id, peers: r.peers.size, openingBytes: r.opening?.length ?? 0 });
    }
    return out;
  }

  return {
    handleUpgrade,
    openingState,
    publishOpening,
    stats,
    close() {
      clearInterval(heartbeat);
      for (const r of rooms.values()) for (const peer of r.peers.values()) peer.close(1001, "shutdown");
    },
    limits: { MAX_FRAME_BYTES, MAX_OPENING_BYTES, MAX_PEERS_PER_ROOM, CLAIM_TTL_MS },
  };
}
