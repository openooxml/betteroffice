// A dependency-free WebSocket client, just enough to exercise the relay in tests.
//
// The tests must run on a bare Node install with no `ws` package, and they must exercise the same
// wire format a browser produces — masked client frames, unmasked server frames — so this client
// writes its own framing instead of leaning on a library that would hide it.

import net from "node:net";
import crypto from "node:crypto";

function maskedFrame(opcode, payload) {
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
  header[0] = 0x80 | opcode;
  const mask = crypto.randomBytes(4);
  const body = Buffer.allocUnsafe(length);
  for (let i = 0; i < length; i += 1) body[i] = payload[i] ^ mask[i & 3];
  return Buffer.concat([header, mask, body]);
}

/** An unmasked frame, for the protocol-violation test. */
export function unmaskedFrame(opcode, payload) {
  const header = Buffer.alloc(2);
  header[0] = 0x80 | opcode;
  header[1] = payload.length;
  return Buffer.concat([header, payload]);
}

export function open(port, path) {
  return new Promise((resolve, reject) => {
    const socket = net.connect(port, "127.0.0.1");
    const key = crypto.randomBytes(16).toString("base64");
    const messages = [];
    const waiters = [];
    let buffer = Buffer.alloc(0);
    let handshaken = false;
    let closed = false;

    function push(message) {
      const waiter = waiters.shift();
      if (waiter) waiter(message);
      else messages.push(message);
    }

    function parse() {
      for (;;) {
        if (buffer.length < 2) return;
        const opcode = buffer[0] & 0x0f;
        let length = buffer[1] & 0x7f;
        let offset = 2;
        if (length === 126) {
          if (buffer.length < 4) return;
          length = buffer.readUInt16BE(2);
          offset = 4;
        } else if (length === 127) {
          if (buffer.length < 10) return;
          length = Number(buffer.readBigUInt64BE(2));
          offset = 10;
        }
        if (buffer.length < offset + length) return;
        const payload = buffer.subarray(offset, offset + length);
        buffer = buffer.subarray(offset + length);
        if (opcode === 0x1) push({ text: payload.toString("utf8") });
        else if (opcode === 0x2) push({ binary: Buffer.from(payload) });
        else if (opcode === 0x9) socket.write(maskedFrame(0xa, payload));
        else if (opcode === 0x8) {
          closed = true;
          const code = payload.length >= 2 ? payload.readUInt16BE(0) : 1005;
          push({ close: code });
          socket.end();
        }
      }
    }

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
      buffer = buffer.length ? Buffer.concat([buffer, chunk]) : chunk;
      if (!handshaken) {
        const end = buffer.indexOf("\r\n\r\n");
        if (end < 0) return;
        const head = buffer.subarray(0, end).toString("latin1");
        buffer = buffer.subarray(end + 4);
        if (!head.startsWith("HTTP/1.1 101")) return reject(new Error(head.split("\r\n")[0]));
        handshaken = true;
        resolve({
          messages,
          send(data) {
            const payload = Buffer.isBuffer(data) ? data : Buffer.from(String(data), "utf8");
            socket.write(maskedFrame(Buffer.isBuffer(data) ? 0x2 : 0x1, payload));
          },
          sendRaw(bytes) {
            socket.write(bytes);
          },
          /** The next message, or a timeout. */
          next(timeoutMs = 2000) {
            if (messages.length) return Promise.resolve(messages.shift());
            return new Promise((done, fail) => {
              const timer = setTimeout(() => fail(new Error("timed out waiting for a frame")), timeoutMs);
              waiters.push((message) => {
                clearTimeout(timer);
                done(message);
              });
            });
          },
          /** Skips control frames until `predicate` matches, or times out. */
          async waitFor(predicate, timeoutMs = 2000) {
            const deadline = Date.now() + timeoutMs;
            for (;;) {
              const left = deadline - Date.now();
              if (left <= 0) throw new Error("timed out waiting for a matching frame");
              const message = await this.next(left);
              if (predicate(message)) return message;
            }
          },
          get closed() {
            return closed;
          },
          close() {
            socket.end();
          },
        });
      }
      parse();
    });

    socket.on("error", reject);
  });
}

/** Resolves once the relay has told this peer how many peers share the room. */
export async function waitForPeers(client, count) {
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
