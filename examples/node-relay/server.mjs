import http from "node:http";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { createRelay, roomIdFromUrl } from "./relay.mjs";

const DEFAULT_PORT = 8788;
const MAX_IN_FLIGHT_UPLOAD_BYTES = 128 * 1024 * 1024;
const UPLOAD_TIMEOUT_MS = 15_000;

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

function staleClaim(room) {
  return { status: 409, ok: false, error: "stale claim", room };
}

function readBody(req, length, signal) {
  return new Promise((resolve) => {
    const body = Buffer.allocUnsafe(length);
    let received = 0;

    function finish(result) {
      signal.removeEventListener("abort", onAbort);
      req.pause();
      req.off("data", onData);
      req.off("end", onEnd);
      req.off("close", onInterrupted);
      req.off("error", onInterrupted);
      resolve(result);
    }

    function onData(chunk) {
      if (received + chunk.length > length) return finish({ status: 413, error: "state too large" });
      chunk.copy(body, received);
      received += chunk.length;
    }

    function onEnd() {
      if (received === length) finish({ bytes: body });
      else onInterrupted();
    }

    function onInterrupted() {
      finish({ status: 400, error: "incomplete upload" });
    }

    function onAbort() {
      finish(signal.reason);
    }

    if (signal.aborted) return onAbort();
    signal.addEventListener("abort", onAbort, { once: true });
    req.once("end", onEnd);
    req.once("close", onInterrupted);
    req.once("error", onInterrupted);
    req.on("data", onData);
  });
}

export function createRelayServer({
  now = Date.now,
  maxInFlightUploadBytes = MAX_IN_FLIGHT_UPLOAD_BYTES,
  uploadTimeoutMs = UPLOAD_TIMEOUT_MS,
  ...relayOptions
} = {}) {
  const activeUploads = new Map();
  const relay = createRelay({
    ...relayOptions,
    now,
    onClaimExpired: (roomId, token) => activeUploads.get(token)?.abort(staleClaim(roomId)),
  });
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

    const contentLength = req.headers["content-length"];
    if (contentLength === undefined) return json(res, 411, { error: "Content-Length required" }, true);
    const token = req.headers["x-claim-token"];
    const startedAt = now();
    const claimDeadline = relay.claimDeadline(roomId, token);
    if (claimDeadline === undefined || claimDeadline <= startedAt) {
      const { status, ...error } = staleClaim(roomId);
      return json(res, status, error, true);
    }
    if (activeUploads.has(token)) return json(res, 409, { error: "upload already in progress" }, true);

    const reserved = Number(contentLength);
    if (!Number.isSafeInteger(reserved) || reserved < 0 || reserved > maxOpeningBytes) {
      return json(res, 413, { error: "state too large" }, true);
    }
    if (inFlightBytes + reserved > maxInFlightUploadBytes) {
      return json(res, 429, { error: "upload capacity reached" }, true);
    }

    const claimRemaining = claimDeadline - startedAt;
    const uploadTimeout = { status: 408, error: "upload timed out" };
    const timeoutResult = claimRemaining <= uploadTimeoutMs ? staleClaim(roomId) : uploadTimeout;
    const upload = new AbortController();
    const timer = setTimeout(() => upload.abort(timeoutResult), Math.min(claimRemaining, uploadTimeoutMs));
    timer.unref();
    activeUploads.set(token, upload);
    inFlightBytes += reserved;
    try {
      if (expectContinue) res.writeContinue();
      let read = await readBody(req, reserved, upload.signal);
      if (res.destroyed) return;
      if (read.bytes) {
        const finishedAt = now();
        if (finishedAt >= claimDeadline) read = staleClaim(roomId);
        else if (finishedAt - startedAt >= uploadTimeoutMs) read = uploadTimeout;
      }
      const { bytes, status: readStatus, ...error } = read;
      if (readStatus) return json(res, readStatus, error, true);
      const { status = 200, ...result } = relay.publishOpening(roomId, token, bytes);
      return json(res, status, { ...result, room: roomId });
    } finally {
      clearTimeout(timer);
      activeUploads.delete(token);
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
