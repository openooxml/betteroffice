import test from "node:test";
import assert from "node:assert/strict";
import http from "node:http";

import { createRelay } from "./relay.mjs";
import { open, unmaskedFrame, waitForPeers } from "./ws-client.mjs";

async function startRelay(options) {
  const relay = createRelay(options);
  const server = http.createServer((_req, res) => {
    res.writeHead(404).end();
  });
  server.on("upgrade", (req, socket, head) => {
    relay.handleUpgrade(req, socket, head).catch(() => socket.destroy());
  });
  await new Promise((done) => server.listen(0, "127.0.0.1", done));
  return {
    relay,
    port: server.address().port,
    async stop() {
      relay.close();
      await new Promise((done) => server.close(done));
    },
  };
}

const sleep = (ms) => new Promise((done) => setTimeout(done, ms));

test("a frame reaches the other peers in the room and nobody else", async (t) => {
  const { port, stop } = await startRelay();
  t.after(stop);

  const first = await open(port, "/rooms/doc-a");
  const second = await open(port, "/rooms/doc-a");
  const other = await open(port, "/rooms/doc-b");
  await waitForPeers(first, 2);
  await waitForPeers(second, 2);
  await waitForPeers(other, 1);

  first.send(Buffer.from([0, 1, 2, 250]));
  const relayed = await second.waitFor((message) => !!message.binary);
  assert.deepEqual([...relayed.binary], [0, 1, 2, 250]);

  // The sender never gets its own frame back, and another room is not part of this conversation.
  await assert.rejects(other.next(200), /timed out/);
  await assert.rejects(first.next(200), /timed out/);
});

test("peer counts follow joins and leaves", async (t) => {
  const { port, stop } = await startRelay();
  t.after(stop);

  const first = await open(port, "/rooms/doc-c");
  await waitForPeers(first, 1);
  const second = await open(port, "/rooms/doc-c");
  await waitForPeers(first, 2);
  await waitForPeers(second, 2);

  second.close();
  await waitForPeers(first, 1);
});

test("the first visitor claims the opening state and its peers start from it", async (t) => {
  const { relay, port, stop } = await startRelay();
  t.after(stop);

  const opening = relay.openingState("doc-d");
  assert.ok(opening.claim, "an empty room hands out a claim");
  assert.equal(opening.seed, undefined);

  // A second request while the claim is live must not hand out a second opening state: two peers
  // encoding the same document independently would produce unrelated id spaces, and merging them
  // duplicates the document.
  assert.deepEqual(relay.openingState("doc-d"), { wait: true, peers: 0 });

  const bytes = Buffer.from([10, 20, 30]);
  assert.deepEqual(relay.publishOpening("doc-d", opening.claim, bytes), { ok: true, bytes: 3 });

  const shared = relay.openingState("doc-d");
  assert.deepEqual(Buffer.from(shared.seed, "base64"), bytes);

  const late = await open(port, "/rooms/doc-d");
  const welcome = await late.waitFor((message) => !!message.text && message.text.includes("welcome"));
  assert.equal(JSON.parse(welcome.text).hasOpeningState, true);
});

test("a wrong or expired claim token writes nothing", async (t) => {
  const { relay, stop } = await startRelay();
  t.after(stop);

  const opening = relay.openingState("doc-e");
  assert.deepEqual(relay.publishOpening("doc-e", "not-the-token", Buffer.from([1, 2])), {
    ok: false,
    error: "stale claim",
  });
  assert.equal(relay.openingState("doc-e").seed, undefined, "the claim is still outstanding");
  assert.deepEqual(relay.publishOpening("doc-e", opening.claim, Buffer.from([])), {
    ok: false,
    error: "empty state",
  });
});

test("an empty room forgets its opening state", async (t) => {
  const { relay, port, stop } = await startRelay();
  t.after(stop);

  const peer = await open(port, "/rooms/doc-f");
  await waitForPeers(peer, 1);
  const opening = relay.openingState("doc-f");
  relay.publishOpening("doc-f", opening.claim, Buffer.from([7, 7, 7]));
  assert.ok(relay.openingState("doc-f").seed);

  peer.close();
  await sleep(150);

  // The next visitor rebuilds from whatever the last save wrote; a stale in-memory state would be
  // older than the file.
  assert.ok(relay.openingState("doc-f").claim, "the room starts over");
  assert.equal(relay.stats().rooms, 1);
});

test("an unmasked client frame is a protocol error", async (t) => {
  const { port, stop } = await startRelay();
  t.after(stop);

  const peer = await open(port, "/rooms/doc-g");
  await waitForPeers(peer, 1);
  peer.sendRaw(unmaskedFrame(0x1, Buffer.from("nope")));
  const closed = await peer.waitFor((message) => message.close !== undefined);
  assert.equal(closed.close, 1002);
});

test("authorize can refuse a room", async (t) => {
  const { port, stop } = await startRelay({ authorize: (roomId) => roomId !== "private" });
  t.after(stop);

  await assert.rejects(open(port, "/rooms/private"), /403/);
  const allowed = await open(port, "/rooms/public");
  await waitForPeers(allowed, 1);
});
