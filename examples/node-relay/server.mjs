// A sample host: one relay, two HTTP endpoints, one process.
//
//   GET  /rooms/:id/opening        -> { seed } | { claim } | { wait }
//   POST /rooms/:id/opening        -> publish the seed; the claim token goes in x-claim-token
//   GET  /healthz                  -> room and peer counts
//   ws   /rooms/:id                -> the collaboration socket for that room
//
// Run it: `node server.mjs` (PORT=8788 by default) and point a transport at
// ws://127.0.0.1:8788/rooms/<documentId>.

import http from "node:http";
import { createRelay } from "./relay.mjs";

const PORT = Number(process.env.PORT || 8788);
const ROOM_ROUTE = /^\/rooms\/([\w.-]{1,96})(\/opening)?$/;

const relay = createRelay({
  // Your authorization hook: does this document exist, and may this caller open it?
  // The sample accepts every well-formed room id.
  authorize: (roomId) => /^[\w.-]{1,96}$/.test(roomId),
  log: (...args) => console.log("[relay]", ...args),
});

function json(res, status, value) {
  const body = Buffer.from(JSON.stringify(value));
  res.writeHead(status, { "content-type": "application/json", "content-length": body.length });
  res.end(body);
}

async function readBody(req, limit = 64 * 1024 * 1024) {
  const chunks = [];
  let bytes = 0;
  for await (const chunk of req) {
    bytes += chunk.length;
    if (bytes > limit) throw new Error("body too large");
    chunks.push(chunk);
  }
  return Buffer.concat(chunks);
}

const server = http.createServer(async (req, res) => {
  try {
    const path = new URL(req.url, "http://relay").pathname;
    if (path === "/healthz") return json(res, 200, { ok: true, ...relay.stats() });

    const match = path.match(ROOM_ROUTE);
    if (!match || !match[2]) return json(res, 404, { error: "not found" });
    const roomId = match[1];

    if (req.method === "GET") {
      // `{ wait: true }` means another visitor is building the opening state right now. Poll this
      // endpoint; do not open the document and encode your own, or the room ends up with two
      // unrelated Yrs id spaces and merging them duplicates the document.
      return json(res, 200, relay.openingState(roomId));
    }

    if (req.method === "POST") {
      const result = relay.publishOpening(roomId, req.headers["x-claim-token"], await readBody(req));
      return json(res, result.ok ? 200 : 409, { ...result, room: roomId });
    }

    return json(res, 405, { error: "method not allowed" });
  } catch (error) {
    json(res, 400, { error: String(error?.message || error) });
  }
});

server.on("upgrade", (req, socket, head) => {
  relay.handleUpgrade(req, socket, head).catch(() => socket.destroy());
});

server.listen(PORT, "127.0.0.1", () => {
  console.log(`relay listening on http://127.0.0.1:${PORT}`);
});

for (const signal of ["SIGINT", "SIGTERM"]) {
  process.on(signal, () => {
    relay.close();
    server.close(() => process.exit(0));
  });
}
