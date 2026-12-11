import http from "node:http";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { createRelay, roomIdFromUrl } from "./relay.mjs";

const DEFAULT_PORT = 8788;
const MAX_IN_FLIGHT_UPLOAD_BYTES = 128 * 1024 * 1024;

function json(res, status, value, close = false) {
  const body = Buffer.from(JSON.stringify(value));
  const headers = {
    "content-type": "application/json",
    "content-length": body.length,
    "cache-control": "no-store",
  };
  if (close) headers.connection = "close";
  res.writeHead(status, headers);
  res.end(body);
}

async function readBody(req, limit) {
  let body = Buffer.alloc(0);
  let length = 0;
  // Keep the response socket open long enough to send 413 on an oversized stream.
  for await (const chunk of req.iterator({ destroyOnReturn: false })) {
    const nextLength = length + chunk.length;
    if (nextLength > limit) return null;
    if (nextLength > body.length) {
      const grown = Buffer.allocUnsafe(Math.min(limit, Math.max(nextLength, body.length * 2)));
      body.copy(grown, 0, 0, length);
      body = grown;
    }
    chunk.copy(body, length);
    length = nextLength;
  }
  return body.subarray(0, length);
}

export function createRelayServer({
  maxInFlightUploadBytes = MAX_IN_FLIGHT_UPLOAD_BYTES,
  ...relayOptions
} = {}) {
  const relay = createRelay(relayOptions);
  const maxOpeningBytes = relay.limits.MAX_OPENING_BYTES;
  let inFlightBytes = 0;

  async function handleRequest(req, res, expectContinue) {
    const path = req.url?.split("?", 1)[0];
    if (path === "/healthz" && req.method === "GET") {
      return json(res, 200, { ok: true, ...relay.stats() }, expectContinue);
    }

    const roomId = roomIdFromUrl(req.url, true);
    if (!roomId) return json(res, 404, { error: "not found" }, true);
    if (req.method !== "GET" && req.method !== "POST") {
      return json(res, 405, { error: "method not allowed" }, true);
    }
    if (!(await relay.isAuthorized(roomId, req))) {
      return json(res, 403, { error: "forbidden" }, true);
    }
    if (res.destroyed) return;

    if (req.method === "GET") {
      const opening = relay.openingState(roomId);
      return json(res, opening.error ? 429 : 200, opening, expectContinue);
    }

    const token = req.headers["x-claim-token"];
    if (!relay.hasClaim(roomId, token)) {
      return json(res, 409, { ok: false, error: "stale claim", room: roomId }, true);
    }

    const reserved = Number(req.headers["content-length"] ?? maxOpeningBytes);
    if (reserved > maxOpeningBytes) return json(res, 413, { error: "state too large" }, true);
    if (inFlightBytes + reserved > maxInFlightUploadBytes) {
      return json(res, 429, { error: "upload capacity reached" }, true);
    }

    inFlightBytes += reserved;
    try {
      if (expectContinue) res.writeContinue();
      const bytes = await readBody(req, reserved);
      if (!bytes) return json(res, 413, { error: "state too large" }, true);
      const { status = 200, ...result } = relay.publishOpening(roomId, token, bytes);
      return json(res, status, { ...result, room: roomId });
    } finally {
      inFlightBytes -= reserved;
    }
  }

  function respond(req, res, expectContinue = false) {
    handleRequest(req, res, expectContinue).catch(() => {
      if (!res.destroyed && !res.headersSent) json(res, 400, { error: "invalid request" }, true);
    });
  }

  const server = http.createServer((req, res) => respond(req, res));
  server.on("checkContinue", (req, res) => respond(req, res, true));
  server.on("upgrade", (req, socket, head) => {
    relay.handleUpgrade(req, socket, head).catch(() => socket.destroy());
  });
  return { relay, server };
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const port = Number(process.env.PORT || DEFAULT_PORT);
  const { relay, server } = createRelayServer({ log: (...args) => console.log("[relay]", ...args) });
  server.listen(port, "127.0.0.1", () => {
    console.log(`relay listening on http://127.0.0.1:${server.address().port}`);
  });

  for (const signal of ["SIGINT", "SIGTERM"]) {
    process.once(signal, () => {
      relay.close();
      server.close(() => process.exit(0));
    });
  }
}
