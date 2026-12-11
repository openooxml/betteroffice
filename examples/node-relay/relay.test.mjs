import test from "node:test";
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { once } from "node:events";
import http from "node:http";
import net from "node:net";
import { Duplex } from "node:stream";
import { setTimeout as delay } from "node:timers/promises";

import { createRelay, MAX_FRAME_BYTES } from "./relay.mjs";
import { createRelayServer } from "./server.mjs";
import { maskedFrame, open, waitForPeers } from "./ws-client.mjs";

const UPDATE = Buffer.from([0, 2, 2, 0, 0]);
const SEED = Buffer.from([10, 20, 30]);
const MiB = 1024 * 1024;

async function startRelay(t, options) {
  const { relay, server } = createRelayServer(options);
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  const { port } = server.address();
  t.after(async () => {
    relay.close();
    const closed = new Promise((resolve) => server.close(resolve));
    server.closeAllConnections();
    await closed;
  });
  return { relay, port, server };
}

function seedRoom(relay, id) {
  const { claim } = relay.openingState(id);
  assert.ok(claim);
  assert.deepEqual(relay.publishOpening(id, claim, SEED), { ok: true, bytes: SEED.length });
  return openingPath(id, relay.openingState(id).generation);
}

function openingPath(id, generation) {
  return `/room/${id}?generation=${encodeURIComponent(generation)}`;
}

function httpRequest(port, path, { method = "GET", headers } = {}) {
  const req = http.request({ hostname: "127.0.0.1", port, path, method, headers, agent: false });
  req.setTimeout(2000, () => req.destroy(new Error("timed out waiting for an HTTP response")));
  const response = new Promise((resolve, reject) => {
    req.on("error", reject);
    req.on("response", async (res) => {
      try {
        const chunks = [];
        for await (const chunk of res) chunks.push(chunk);
        resolve({ status: res.statusCode, body: JSON.parse(Buffer.concat(chunks).toString()) });
      } catch (error) {
        reject(error);
      }
    });
  });
  return { req, response };
}

function request(port, path, { body, ...options } = {}) {
  const { req, response } = httpRequest(port, path, options);
  req.end(body);
  return response;
}

function claim(port, id) {
  return request(port, `/room/${id}/opening`);
}

function upload(port, id, token, body) {
  return request(port, `/room/${id}/opening`, {
    method: "POST",
    headers: { "x-claim-token": token, "content-length": body.length },
    body,
  });
}

async function until(predicate) {
  const deadline = Date.now() + 1000;
  while (!predicate()) {
    assert.ok(Date.now() < deadline, "timed out waiting for relay state");
    await delay(5);
  }
}

function varUint(value) {
  const bytes = [];
  while (value >= 128) {
    bytes.push((value % 128) | 0x80);
    value = Math.floor(value / 128);
  }
  bytes.push(value);
  return Buffer.from(bytes);
}

function sizedUpdate(size) {
  const length = size - 2 - varUint(size - 2).length;
  const bytes = Buffer.alloc(size);
  bytes[1] = 2;
  varUint(length).copy(bytes, 2);
  return bytes;
}

function awareness(size) {
  return Buffer.concat([Buffer.from([1]), varUint(size), Buffer.alloc(size)]);
}

function extendedHeader(lengthCode, length, opcode = 0x2) {
  const header = Buffer.alloc(lengthCode === 126 ? 8 : 14);
  header[0] = 0x80 | opcode;
  header[1] = 0x80 | lengthCode;
  if (lengthCode === 126) header.writeUInt16BE(length, 2);
  else header.writeBigUInt64BE(BigInt(length), 2);
  return header;
}

function rawUpgrade(port, overrides) {
  const {
    method = "GET",
    path = "/room/doc",
    version = "1.1",
    upgrade = "websocket",
    connection = "Upgrade",
    wsVersion = "13",
    key = "dGhlIHNhbXBsZSBub25jZQ==",
  } = overrides;

  return new Promise((resolve, reject) => {
    const socket = net.connect(port, "127.0.0.1");
    let response = "";
    socket.setTimeout(2000, () => socket.destroy(new Error("timed out waiting for upgrade refusal")));
    socket.on("error", reject);
    socket.on("connect", () => {
      socket.write([
        `${method} ${path} HTTP/${version}`,
        `Host: 127.0.0.1:${port}`,
        `Upgrade: ${upgrade}`,
        `Connection: ${connection}`,
        `Sec-WebSocket-Version: ${wsVersion}`,
        `Sec-WebSocket-Key: ${key}`,
        "\r\n",
      ].join("\r\n"));
    });
    socket.on("data", (chunk) => {
      response += chunk.toString("latin1");
      if (response.includes("\r\n\r\n")) {
        resolve(response.split("\r\n\r\n")[0]);
        socket.destroy();
      }
    });
    socket.on("close", () => reject(new Error("socket closed before an upgrade response")));
  });
}

const nextBinary = (peer) => peer.waitFor((message) => message.binary !== undefined);
const nextClose = (peer) => peer.waitFor((message) => message.close !== undefined);

test("frames and peer counts stay within a room", async (t) => {
  const { relay, port } = await startRelay(t);
  const firstRoom = seedRoom(relay, "doc-a");
  const secondRoom = seedRoom(relay, "doc-b");

  const first = await open(port, firstRoom);
  const second = await open(port, firstRoom);
  const other = await open(port, secondRoom);
  await waitForPeers(first, 2);
  await waitForPeers(second, 2);
  await waitForPeers(other, 1);

  first.send(UPDATE);
  assert.deepEqual((await nextBinary(second)).binary, UPDATE);
  await Promise.all([
    assert.rejects(first.next(25), /timed out/),
    assert.rejects(other.next(25), /timed out/),
  ]);

  first.sendRaw(Buffer.concat([
    maskedFrame(0x2, UPDATE.subarray(0, 2), false),
    maskedFrame(0x9, Buffer.from("ping")),
    maskedFrame(0x0, UPDATE.subarray(2)),
  ]));
  assert.deepEqual((await nextBinary(second)).binary, UPDATE);
  second.close();
  await waitForPeers(first, 1);
});

test("the HTTP opening routes claim, wait, publish, and return a seed", async (t) => {
  const { port } = await startRelay(t);

  const first = await claim(port, "doc");
  assert.equal(first.status, 200);
  assert.match(first.body.claim, /^[a-f0-9]{32}$/);
  assert.deepEqual(await claim(port, "doc"), { status: 200, body: { wait: true, peers: 0 } });
  assert.deepEqual(await upload(port, "doc", first.body.claim, SEED), {
    status: 200, body: { ok: true, bytes: SEED.length, room: "doc" },
  });
  const shared = await claim(port, "doc");
  assert.equal(shared.status, 200);
  assert.deepEqual(Buffer.from(shared.body.seed, "base64"), SEED);
  assert.equal(typeof shared.body.generation, "string");

  const peer = await open(port, openingPath("doc", shared.body.generation));
  const welcome = JSON.parse((await peer.next()).text);
  assert.equal(welcome.type, "welcome");
  assert.equal(welcome.hasOpeningState, true);
  await waitForPeers(peer, 1);
  assert.deepEqual(await request(port, "/healthz"), {
    status: 200, body: { ok: true, rooms: 1, peers: 1 },
  });

  for (const path of ["/rooms/doc/opening", "/room/doc", "/room/%2F/opening", "/room/../opening", `/room/${"a".repeat(97)}/opening`]) {
    assert.equal((await request(port, path)).status, 404, path);
  }
  assert.equal((await request(port, "/room/doc/opening", { method: "PUT" })).status, 405);
});

test("authorize receives the request and gates upgrades, claims, and publishes", async (t) => {
  const calls = [];
  const { relay, port } = await startRelay(t, {
    authorize: async (id, req) => {
      calls.push([id, req.method, req.url]);
      return id !== "private";
    },
  });
  const { body } = await claim(port, "public");
  assert.equal((await upload(port, "public", body.claim, SEED)).status, 200);
  const publicPath = openingPath("public", relay.openingState("public").generation);
  await waitForPeers(await open(port, publicPath), 1);

  assert.equal((await claim(port, "private")).status, 403);
  const post = httpRequest(port, "/room/private/opening", {
    method: "POST",
    headers: { expect: "100-continue", "content-length": SEED.length },
  });
  post.req.flushHeaders();
  assert.equal((await post.response).status, 403);
  await assert.rejects(open(port, "/room/private"), /403/);
  assert.deepEqual(calls, [
    ["public", "GET", "/room/public/opening"],
    ["public", "POST", "/room/public/opening"],
    ["public", "GET", publicPath],
    ["private", "GET", "/room/private/opening"],
    ["private", "POST", "/room/private/opening"],
    ["private", "GET", "/room/private"],
  ]);
  assert.equal(relay.stats().rooms, 1);
});

test("missing and wrong claims are refused before the request body", async (t) => {
  const { port } = await startRelay(t);
  const { body } = await claim(port, "doc");

  for (const token of [undefined, "wrong-token"]) {
    const headers = { expect: "100-continue", "content-length": SEED.length };
    if (token) headers["x-claim-token"] = token;
    const post = httpRequest(port, "/room/doc/opening", { method: "POST", headers });
    post.req.flushHeaders();
    assert.equal((await post.response).status, 409);
  }

  assert.equal((await upload(port, "doc", body.claim, Buffer.alloc(0))).status, 400);
  assert.equal((await upload(port, "doc", body.claim, SEED)).status, 200);
});

test("claim expiry aborts a stalled upload and releases its reservation", async (t) => {
  let time = 0;
  const { relay, port } = await startRelay(t, { now: () => time, sweepMs: 5, maxInFlightUploadBytes: SEED.length });
  const { body } = await claim(port, "doc");
  const post = httpRequest(port, "/room/doc/opening", {
    method: "POST",
    headers: { expect: "100-continue", "content-length": SEED.length, "x-claim-token": body.claim },
  });
  t.after(() => post.req.destroy());
  const ready = once(post.req, "continue");
  post.req.flushHeaders();
  await ready;
  time = relay.limits.CLAIM_TTL_MS;

  assert.equal((await post.response).status, 409);
  const next = await claim(port, "doc");
  assert.ok(next.body.claim);
  assert.notEqual(next.body.claim, body.claim);
  assert.equal((await upload(port, "doc", next.body.claim, SEED)).status, 200);
});

test("uploads require Content-Length and reject oversized declarations", async (t) => {
  const { port } = await startRelay(t, { maxOpeningBytes: 8, maxInFlightUploadBytes: 8 });
  const { body } = await claim(port, "doc");
  const headers = { "x-claim-token": body.claim };
  const declared = httpRequest(port, "/room/doc/opening", {
    method: "POST",
    headers: { ...headers, expect: "100-continue", "content-length": 9 },
  });
  declared.req.flushHeaders();
  assert.equal((await declared.response).status, 413);

  const chunked = await request(port, "/room/doc/opening", {
    method: "POST",
    headers: { ...headers, "transfer-encoding": "chunked" },
    body: Buffer.alloc(9),
  });
  assert.equal(chunked.status, 411);
  assert.equal((await upload(port, "doc", body.claim, SEED)).status, 200);
});

test("concurrent uploads reserve their declared size and allow one upload per claim", async (t) => {
  const { port } = await startRelay(t, { maxOpeningBytes: 8, maxInFlightUploadBytes: 8 });
  const first = await claim(port, "a");
  const second = await claim(port, "b");
  const post = httpRequest(port, "/room/a/opening", {
    method: "POST",
    headers: { expect: "100-continue", "content-length": 5, "x-claim-token": first.body.claim },
  });
  t.after(() => post.req.destroy());
  const ready = once(post.req, "continue");
  post.req.flushHeaders();
  await ready;
  const duplicate = await upload(port, "a", first.body.claim, SEED);
  assert.equal(duplicate.status, 409);
  assert.match(duplicate.body.error, /already in progress/);
  assert.equal((await upload(port, "b", second.body.claim, Buffer.alloc(4))).status, 429);
  assert.equal((await upload(port, "b", second.body.claim, SEED)).status, 200);
  post.req.end(Buffer.alloc(5));
  assert.equal((await post.response).status, 200);
});

test("the upload deadline releases the claim and byte budget for a retry", async (t) => {
  const { port } = await startRelay(t, { maxInFlightUploadBytes: SEED.length, uploadTimeoutMs: 250 });
  const { body } = await claim(port, "doc");
  const post = httpRequest(port, "/room/doc/opening", {
    method: "POST",
    headers: { expect: "100-continue", "content-length": SEED.length, "x-claim-token": body.claim },
  });
  t.after(() => post.req.destroy());
  const ready = once(post.req, "continue");
  post.req.flushHeaders();
  await ready;
  post.req.write(SEED.subarray(0, 1));
  assert.equal((await post.response).status, 408);
  assert.equal((await upload(port, "doc", body.claim, SEED)).status, 200);
});

test("joins without an opening state or matching generation ask the client to refetch", async (t) => {
  const { relay, port } = await startRelay(t);
  assert.ok((await claim(port, "claimed")).body.claim);
  const path = seedRoom(relay, "doc");
  for (const url of ["/room/missing?generation=1", "/room/claimed?generation=1", "/room/doc", `${path}0`]) {
    const peer = await open(port, url);
    const closed = await nextClose(peer);
    assert.equal(closed.close, 1013);
    assert.match(closed.reason, /refetch/);
  }
  assert.deepEqual(relay.stats(), { rooms: 2, peers: 0 });
});

test("the last peer removes the opening state and pending joins must refetch", async (t) => {
  let time = 0;
  const { relay, port } = await startRelay(t, { now: () => time, firstJoinTtlMs: 100 });
  const oldPath = seedRoom(relay, "doc");
  const peer = await open(port, oldPath);
  await waitForPeers(peer, 1);
  time += 500;
  assert.equal((await claim(port, "doc")).body.seed, SEED.toString("base64"));

  peer.close();
  await until(() => relay.stats().rooms === 0);
  const { body: next } = await claim(port, "doc");
  const newerSeed = Buffer.from([40, 50, 60]);
  assert.equal((await upload(port, "doc", next.claim, newerSeed)).status, 200);
  const { body: shared } = await claim(port, "doc");
  assert.equal(shared.seed, newerSeed.toString("base64"));
  const newPath = openingPath("doc", shared.generation);
  assert.notEqual(newPath, oldPath);
  assert.equal((await nextClose(await open(port, oldPath))).close, 1013);
  await waitForPeers(await open(port, newPath), 1);
});

test("room and retained seed caps recover after unused rooms expire", async (t) => {
  let time = 0;
  const { relay, port } = await startRelay(t, {
    now: () => time, firstJoinTtlMs: 100, sweepMs: 5, maxRooms: 2, maxRetainedOpeningBytes: SEED.length,
  });
  seedRoom(relay, "a");
  const { body } = await claim(port, "b");
  assert.equal((await claim(port, "c")).status, 429);
  assert.equal((await upload(port, "b", body.claim, SEED)).status, 429);
  time += 100;
  await until(() => relay.stats().rooms === 1);
  assert.equal((await upload(port, "b", body.claim, SEED)).status, 200);

  assert.ok((await claim(port, "c")).body.claim);
  time += relay.limits.CLAIM_TTL_MS;
  await until(() => relay.stats().rooms === 0);
  assert.ok((await claim(port, "c")).body.claim);
});

test("a full room refuses more peers", async (t) => {
  const { relay, port } = await startRelay(t);
  const path = seedRoom(relay, "doc");
  for (let i = 0; i < relay.limits.MAX_PEERS_PER_ROOM; i += 1) {
    await open(port, path);
  }
  await assert.rejects(open(port, path), /503 Room full/);
});

test("the connection cap applies across rooms", async (t) => {
  const { relay, port, server } = await startRelay(t, { maxConnections: 1 });
  const firstRoom = seedRoom(relay, "a");
  const secondRoom = seedRoom(relay, "b");
  const connected = once(server, "connection");
  const first = await open(port, firstRoom);
  const [socket] = await connected;
  const closed = once(socket, "close");
  await assert.rejects(open(port, secondRoom), /503 Connection limit/);
  first.close();
  await closed;
  await waitForPeers(await open(port, secondRoom), 1);
});

test("bad upgrades are refused without allocating rooms", async (t) => {
  const { relay, port } = await startRelay(t);
  for (const overrides of [
    { method: "POST" },
    { version: "1.0" },
    { upgrade: "h2c" },
    { upgrade: "" },
    { connection: "keep-alive" },
    { key: "bad-key" },
    { key: Buffer.alloc(15).toString("base64") },
    { key: "dGhlIHNhbXBsZSBub25jZR==" },
    { path: "/room/.." },
    { path: "/rooms/doc" },
  ]) {
    assert.match(await rawUpgrade(port, overrides), /^HTTP\/1\.1 40[04] /, JSON.stringify(overrides));
  }
  const versionMismatch = await rawUpgrade(port, { wsVersion: "12" });
  assert.match(versionMismatch, /^HTTP\/1\.1 426 /);
  assert.match(versionMismatch, /\r\nSec-WebSocket-Version: 13(?:\r\n|$)/i);
  assert.deepEqual(relay.stats(), { rooms: 0, peers: 0 });
});

test("invalid WebSocket frames are rejected on the wire", async (t) => {
  const { relay, port } = await startRelay(t);
  const path = seedRoom(relay, "doc");
  await waitForPeers(await open(port, path), 1);
  const rsv = maskedFrame(0x2, UPDATE);
  rsv[0] |= 0x40;

  const malformed = [
    ["unmasked data", Buffer.from([0x82, 0]), 1002],
    ["reserved bits", rsv, 1002],
    ["reserved opcode", maskedFrame(0x3, UPDATE), 1002],
    ["fragmented control", maskedFrame(0x9, Buffer.alloc(0), false), 1002],
    ["oversized control", maskedFrame(0x9, Buffer.alloc(126)), 1002],
    ["one-byte close", maskedFrame(0x8, Buffer.from([0])), 1002],
    ["reserved close code", maskedFrame(0x8, Buffer.from([3, 237])), 1002],
    ["unnegotiated close code", maskedFrame(0x8, Buffer.from([7, 208])), 1002],
    ["invalid close reason", maskedFrame(0x8, Buffer.from([3, 232, 0xff])), 1007],
    ["non-minimal 16-bit length", extendedHeader(126, 125), 1002],
    ["non-minimal 64-bit length", extendedHeader(127, 65535), 1002],
    ["high bit of 64-bit length", extendedHeader(127, 1n << 63n), 1002],
    ["frame larger than limit", extendedHeader(127, MAX_FRAME_BYTES + 1), 1009],
    ["unexpected continuation", maskedFrame(0x0, UPDATE), 1002],
    ["new data before continuation", Buffer.concat([
      maskedFrame(0x2, UPDATE, false), maskedFrame(0x2, UPDATE),
    ]), 1002],
    ["text", maskedFrame(0x1, Buffer.from("hello")), 1003],
  ];
  for (const [label, bytes, code] of malformed) {
    const peer = await open(port, path);
    peer.sendRaw(bytes);
    assert.equal((await nextClose(peer)).close, code, label);
  }
});

test("two max-size frames in one write are accepted and relayed", async (t) => {
  const { relay, port } = await startRelay(t);
  const path = seedRoom(relay, "doc");
  const sender = await open(port, path);
  const receiver = await open(port, path);
  await waitForPeers(sender, 2);
  await waitForPeers(receiver, 2);
  const first = sizedUpdate(MAX_FRAME_BYTES);
  const second = Buffer.from(first);
  second[second.length - 1] = 1;

  sender.sendRaw(Buffer.concat([maskedFrame(0x2, first), maskedFrame(0x2, second)]));
  for (const expected of [first, second]) {
    const { binary } = await receiver.waitFor((message) => message.binary !== undefined, 5000);
    assert.ok(binary.equals(expected));
  }
});

async function parserPeer(relay, path) {
  const writes = [];
  const socket = new Duplex({
    read() {},
    write(bytes, _encoding, done) {
      writes.push(bytes);
      done();
    },
  });
  socket.setTimeout = () => {};
  socket.setNoDelay = () => {};
  await relay.handleUpgrade({
    method: "GET",
    url: path,
    httpVersion: "1.1",
    headers: {
      upgrade: "websocket",
      connection: "Upgrade",
      "sec-websocket-version": "13",
      "sec-websocket-key": "dGhlIHNhbXBsZSBub25jZQ==",
    },
  }, socket);
  return { socket, writes };
}

test("the parser accepts a chunk boundary exactly between two max-size frames", async (t) => {
  const relay = createRelay();
  t.after(() => relay.close());
  const path = seedRoom(relay, "doc");
  const { socket } = await parserPeer(relay, path);
  const { writes } = await parserPeer(relay, path);
  writes.length = 0;
  const first = sizedUpdate(MAX_FRAME_BYTES);
  const second = Buffer.from(first);
  second[second.length - 1] = 1;
  const firstFrame = maskedFrame(0x2, first);
  const secondFrame = maskedFrame(0x2, second);

  socket.emit("data", firstFrame.subarray(0, -1));
  assert.equal(writes.length, 0);
  socket.emit("data", firstFrame.subarray(-1));
  assert.equal(writes.length, 1);
  socket.emit("data", secondFrame.subarray(0, 14));
  assert.equal(writes.length, 1);
  socket.emit("data", secondFrame.subarray(14));
  assert.equal(writes.length, 2);
  assert.ok(writes[0].subarray(10).equals(first));
  assert.ok(writes[1].subarray(10).equals(second));
});

test("fragment count and assembled message size are bounded", async (t) => {
  const { relay, port } = await startRelay(t);
  const peer = await open(port, seedRoom(relay, "doc"));
  const continuation = maskedFrame(0x0, Buffer.alloc(0), false);
  peer.sendRaw(Buffer.concat([
    maskedFrame(0x2, Buffer.alloc(0), false),
    ...Array(relay.limits.MAX_FRAGMENTS).fill(continuation),
  ]));
  assert.equal((await nextClose(peer)).close, 1009);

  const another = await open(port, seedRoom(relay, "doc"));
  another.sendRaw(Buffer.concat([
    maskedFrame(0x2, Buffer.from([0]), false),
    extendedHeader(127, MAX_FRAME_BYTES, 0x0),
  ]));
  assert.equal((await nextClose(another)).close, 1009);
});

test("incomplete messages share a byte budget across rooms", async (t) => {
  const relay = createRelay({ maxIncompleteMessageBytes: 6 });
  t.after(() => relay.close());
  const first = await parserPeer(relay, seedRoom(relay, "a"));
  const second = await parserPeer(relay, seedRoom(relay, "b"));
  first.socket.emit("data", maskedFrame(0x2, UPDATE.subarray(0, 4), false));
  const partial = maskedFrame(0x2, UPDATE);
  second.socket.emit("data", partial.subarray(0, 8));
  second.socket.emit("data", partial.subarray(8, 9));
  const close = second.writes.at(-1);
  assert.equal(close[0], 0x88);
  assert.equal(close.readUInt16BE(2), 1009);

  first.socket.emit("data", maskedFrame(0x0, UPDATE.subarray(4)));
  const { writes } = await parserPeer(relay, seedRoom(relay, "b"));
  writes.length = 0;
  first.socket.emit("data", partial);
  assert.equal(relay.stats().peers, 2);
  assert.equal(writes.length, 0);
});

test("a fragmented message that never finishes closes the sender with 1008", async (t) => {
  const { relay, port } = await startRelay(t, { messageAssemblyTimeoutMs: 100 });
  const path = seedRoom(relay, "doc");
  const sender = await open(port, path);
  const receiver = await open(port, path);
  await waitForPeers(receiver, 2);
  sender.sendRaw(maskedFrame(0x2, UPDATE.subarray(0, 2), false));
  const closed = await nextClose(sender);
  assert.equal(closed.close, 1008);
  assert.match(closed.reason, /assembly timed out/);
  await waitForPeers(receiver, 1);
});

test("invalid collaboration messages close only the sender", async (t) => {
  const { relay, port } = await startRelay(t);
  const path = seedRoom(relay, "doc");
  const receiver = await open(port, path);
  await waitForPeers(receiver, 1);
  for (const [payload, code] of [
    [Buffer.from([0x80, 0x00, 0, 0]), 1002],
    [Buffer.from([0, 3, 0]), 1002],
    [Buffer.from([2, 0, 0]), 1008],
    [Buffer.concat([UPDATE, awareness(16 * 1024), awareness(16 * 1024 + 1)]), 1009],
  ]) {
    const sender = await open(port, path);
    await waitForPeers(receiver, 2);
    sender.send(payload);
    assert.equal((await nextClose(sender)).close, code);
    await waitForPeers(receiver, 1);
  }
});

test("mixed update and awareness frames share the per-peer burst and refill", async (t) => {
  let time = 0;
  const { relay, port } = await startRelay(t, { now: () => time });
  const path = seedRoom(relay, "doc");
  const sender = await open(port, path);
  const receiver = await open(port, path);
  await waitForPeers(receiver, 2);
  const mixed = Buffer.concat([UPDATE, awareness(1)]);

  for (let i = 0; i < 30; i += 1) sender.send(mixed);
  for (let i = 0; i < 30; i += 1) assert.deepEqual((await nextBinary(receiver)).binary, mixed);
  sender.send(UPDATE);
  assert.deepEqual((await nextBinary(receiver)).binary, UPDATE);
  time += 34;
  sender.send(mixed);
  assert.deepEqual((await nextBinary(receiver)).binary, mixed);
  sender.send(awareness(1));
  assert.equal((await nextClose(sender)).close, 1008);
  await waitForPeers(receiver, 1);
});

test("a slow reader is dropped even when its socket will not drain", async (t) => {
  const size = 4 * MiB;
  const { relay, port } = await startRelay(t, { maxSocketBacklog: size + 10, closeDeadlineMs: 25 });
  const path = seedRoom(relay, "doc");
  const sender = await open(port, path);
  const slow = await open(port, path);
  t.after(() => slow.close());
  await waitForPeers(sender, 2);
  await waitForPeers(slow, 2);
  slow.pause();

  const frame = maskedFrame(0x2, sizedUpdate(size));
  for (let i = 0; i < 6; i += 1) sender.sendRaw(frame);
  await sender.waitFor((message) => message.text && JSON.parse(message.text).count === 1, 5000);
  assert.equal(relay.stats().peers, 1);
});

test("the test client removes timed-out waiters and settles waits on close", async (t) => {
  const { relay, port } = await startRelay(t);
  const path = seedRoom(relay, "doc");
  const first = await open(port, path);
  const second = await open(port, path);
  await waitForPeers(first, 2);
  await waitForPeers(second, 2);
  await assert.rejects(first.next(20), /timed out/);
  second.send(UPDATE);
  assert.deepEqual((await first.next()).binary, UPDATE);

  const closed = first.next();
  const remaining = assert.rejects(first.next(), /closed/);
  first.close();
  assert.equal((await closed).close, 1005);
  await remaining;
});

test("the test client checks the handshake and reassembles unmasked fragments", async (t) => {
  const server = http.createServer();
  const sockets = new Set();
  let validSocket;
  server.on("upgrade", (req, socket) => {
    sockets.add(socket);
    socket.once("close", () => sockets.delete(socket));
    const accept = createHash("sha1")
      .update(req.headers["sec-websocket-key"] + "258EAFA5-E914-47DA-95CA-C5AB0DC85B11")
      .digest("base64");
    const valid = req.url === "/valid";
    socket.write([
      "HTTP/1.1 101 Switching Protocols",
      req.url === "/invalid-upgrade" ? "Upgrade: h2c" : "Upgrade: WebSocket",
      req.url === "/invalid-connection" ? "Connection: keep-alive" : "Connection: keep-alive, UpGrAdE",
      `Sec-WebSocket-Accept: ${req.url === "/invalid" ? "incorrect" : accept}`,
      "\r\n",
    ].join("\r\n"));
    if (valid) {
      validSocket = socket;
      socket.write(Buffer.from([0x02, 2, 1, 2, 0x80, 1, 3]));
    }
  });
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  t.after(() => {
    for (const socket of sockets) socket.destroy();
    return new Promise((resolve) => server.close(resolve));
  });

  const { port } = server.address();
  await assert.rejects(open(port, "/invalid"), /invalid Sec-WebSocket-Accept/);
  await assert.rejects(open(port, "/invalid-upgrade"), /invalid Upgrade header/);
  await assert.rejects(open(port, "/invalid-connection"), /invalid Connection header/);
  const peer = await open(port, "/valid");
  assert.deepEqual((await nextBinary(peer)).binary, Buffer.from([1, 2, 3]));
  const rejected = assert.rejects(peer.next(), /server frame is masked/);
  validSocket.write(maskedFrame(0x2, UPDATE));
  await rejected;
});
