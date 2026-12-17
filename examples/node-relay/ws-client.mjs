// A dependency-free WebSocket client for the relay tests.
import net from "node:net";
import crypto from "node:crypto";

const WS_MAGIC = "258EAFA5-E914-47DA-95CA-C5AB0DC85B11";

function headerValues(headers, name) {
  const prefix = `${name}:`;
  return headers
    .filter((line) => line.toLowerCase().startsWith(prefix))
    .map((line) => line.slice(prefix.length).trim());
}

export function maskedFrame(opcode, payload, fin = true) {
  const length = payload.length;
  let header;
  if (length < 126) {
    header = Buffer.alloc(2);
    header[1] = 0x80 | length;
  } else if (length < 65536) {
    header = Buffer.alloc(4);
    header[1] = 0x80 | 126;
    header.writeUInt16BE(length, 2);
  } else {
    header = Buffer.alloc(10);
    header[1] = 0x80 | 127;
    header.writeBigUInt64BE(BigInt(length), 2);
  }
  header[0] = (fin ? 0x80 : 0) | opcode;
  const mask = crypto.randomBytes(4);
  const body = Buffer.allocUnsafe(length);
  for (let i = 0; i < length; i += 1) body[i] = payload[i] ^ mask[i & 3];
  return Buffer.concat([header, mask, body]);
}

export function open(port, path) {
  return new Promise((resolve, reject) => {
    const socket = net.connect(port, "127.0.0.1");
    const key = crypto.randomBytes(16).toString("base64");
    const accept = crypto.createHash("sha1").update(key + WS_MAGIC).digest("base64");
    const messages = [];
    const waiters = new Set();
    let buffer = Buffer.alloc(0);
    let start = 0;
    let end = 0;
    let fragmentOpcode = null;
    let fragments = [];
    let handshaken = false;
    let closeError = null;
    const handshakeTimer = setTimeout(() => fail(new Error("timed out waiting for an upgrade")), 2000);

    function push(message) {
      const waiter = waiters.values().next().value;
      if (waiter) waiter.finish(null, message);
      else messages.push(message);
    }

    function finish(error) {
      if (closeError) return;
      closeError = error;
      clearTimeout(handshakeTimer);
      if (!handshaken) reject(error);
      for (const waiter of waiters) waiter.finish(error);
    }

    function fail(error) {
      finish(error);
      socket.destroy();
    }

    function append(chunk) {
      if (start === end) start = end = 0;
      if (end + chunk.length > buffer.length) {
        const length = end - start;
        if (length + chunk.length > buffer.length) {
          const grown = Buffer.allocUnsafe(Math.max(length + chunk.length, buffer.length * 2));
          buffer.copy(grown, 0, start, end);
          buffer = grown;
        } else {
          buffer.copy(buffer, 0, start, end);
        }
        start = 0;
        end = length;
      }
      chunk.copy(buffer, end);
      end += chunk.length;
    }

    function pushData(opcode, payload) {
      if (opcode === 0x1) push({ text: payload.toString("utf8") });
      else push({ binary: payload });
    }

    function parse() {
      while (!closeError && end - start >= 2) {
        const opcode = buffer[start] & 0x0f;
        const fin = (buffer[start] & 0x80) !== 0;
        if (buffer[start + 1] & 0x80) return fail(new Error("server frame is masked"));
        let length = buffer[start + 1] & 0x7f;
        let offset = start + 2;
        if (length === 126) {
          if (end - offset < 2) return;
          length = buffer.readUInt16BE(offset);
          offset += 2;
        } else if (length === 127) {
          if (end - offset < 8) return;
          const size = buffer.readBigUInt64BE(offset);
          if (size > BigInt(Number.MAX_SAFE_INTEGER)) return fail(new Error("invalid server frame length"));
          length = Number(size);
          offset += 8;
        }
        if (end - offset < length) return;
        const payload = Buffer.from(buffer.subarray(offset, offset + length));
        start = offset + length;

        if (opcode === 0x8) {
          const code = payload.length >= 2 ? payload.readUInt16BE(0) : 1005;
          push({ close: code, reason: payload.subarray(2).toString("utf8") });
          finish(new Error("WebSocket closed"));
          if (socket.writable) socket.end(maskedFrame(0x8, payload));
        } else if (opcode === 0x9) {
          if (socket.writable) socket.write(maskedFrame(0xa, payload));
        } else if (opcode === 0x0) {
          if (fragmentOpcode === null) return fail(new Error("unexpected server continuation"));
          fragments.push(payload);
          if (fin) {
            pushData(fragmentOpcode, Buffer.concat(fragments));
            fragmentOpcode = null;
            fragments = [];
          }
        } else if (opcode === 0x1 || opcode === 0x2) {
          if (fragmentOpcode !== null) return fail(new Error("expected a server continuation"));
          if (fin) pushData(opcode, payload);
          else {
            fragmentOpcode = opcode;
            fragments = [payload];
          }
        }
      }
    }

    const client = {
      send(data) {
        const binary = Buffer.isBuffer(data);
        const payload = binary ? data : Buffer.from(String(data), "utf8");
        socket.write(maskedFrame(binary ? 0x2 : 0x1, payload));
      },
      sendRaw(bytes) {
        socket.write(bytes);
      },
      pause() {
        socket.pause();
      },
      next(timeoutMs = 2000) {
        if (messages.length) return Promise.resolve(messages.shift());
        if (closeError) return Promise.reject(closeError);
        return new Promise((done, rejectWait) => {
          const waiter = {
            finish(error, message) {
              clearTimeout(timer);
              waiters.delete(waiter);
              if (error) rejectWait(error);
              else done(message);
            },
          };
          const timer = setTimeout(() => waiter.finish(new Error("timed out waiting for a frame")), timeoutMs);
          waiters.add(waiter);
        });
      },
      async waitFor(predicate, timeoutMs = 2000) {
        const deadline = Date.now() + timeoutMs;
        for (;;) {
          const remaining = deadline - Date.now();
          if (remaining <= 0) throw new Error("timed out waiting for a matching frame");
          const message = await client.next(remaining);
          if (predicate(message)) return message;
        }
      },
      close() {
        if (socket.writable) socket.end(maskedFrame(0x8, Buffer.alloc(0)));
        socket.resume();
      },
    };

    socket.on("connect", () => {
      socket.write(
        [
          `GET ${path} HTTP/1.1`,
          `Host: 127.0.0.1:${port}`,
          "Upgrade: websocket",
          "Connection: Upgrade",
          `Sec-WebSocket-Key: ${key}`,
          "Sec-WebSocket-Version: 13",
          "\r\n",
        ].join("\r\n"),
      );
    });

    socket.on("data", (chunk) => {
      if (closeError) return;
      append(chunk);
      if (!handshaken) {
        const headEnd = buffer.subarray(0, end).indexOf("\r\n\r\n");
        if (headEnd < 0) {
          if (end > 16 * 1024) fail(new Error("upgrade response headers too large"));
          return;
        }
        const [status, ...headers] = buffer.subarray(0, headEnd).toString("latin1").split("\r\n");
        if (!/^HTTP\/1\.1 101(?: |$)/.test(status)) return fail(new Error(status));
        const upgrade = headerValues(headers, "upgrade");
        if (upgrade.length !== 1 || upgrade[0].toLowerCase() !== "websocket") {
          return fail(new Error("invalid Upgrade header"));
        }
        const connection = headerValues(headers, "connection").flatMap((value) => value.split(","));
        if (!connection.some((token) => token.trim().toLowerCase() === "upgrade")) {
          return fail(new Error("invalid Connection header"));
        }
        const values = headerValues(headers, "sec-websocket-accept");
        if (values.length !== 1 || values[0] !== accept) return fail(new Error("invalid Sec-WebSocket-Accept"));
        clearTimeout(handshakeTimer);
        start = headEnd + 4;
        handshaken = true;
        resolve(client);
      }
      parse();
    });
    socket.on("error", fail);
    socket.on("end", () => finish(new Error("WebSocket closed")));
    socket.on("close", () => finish(new Error("WebSocket closed")));
  });
}

export function waitForPeers(client, count) {
  return client.waitFor((message) => {
    if (!message.text) return false;
    try {
      const value = JSON.parse(message.text);
      return value.type === "peers" && value.count === count;
    } catch {
      return false;
    }
  });
}
