import { afterEach, beforeEach, expect, jest, test } from "bun:test";
import { CollaborationProvider } from "../../../packages/docx/src/collaboration/provider";
import type { CollaborationError } from "../../../packages/docx/src/collaboration/types";
import { ROOM_FULL_REASON } from "../../collaboration-limits";
import { createRoomTransport } from "./createRoomTransport";
import type { CollaborationTransportEvent } from "./types";

const original = globalThis.WebSocket;
const sockets: Socket[] = [];

class Socket {
  static OPEN = 1;
  static CONNECTING = 0;
  readyState = Socket.OPEN;
  bufferedAmount = 0;
  onopen!: () => void;
  onclose!: (event: { code: number; reason: string }) => void;
  onerror?: (event: unknown) => void;
  constructor() { sockets.push(this); }
  send() {}
  close() { this.readyState = 3; }
  /** What a browser fires when a connection breaks or cannot be opened. */
  fail() {
    this.readyState = 3;
    this.onerror?.(new Event("error"));
    this.onclose({ code: 1006, reason: "" });
  }
}

const replica = {
  clientId: 1,
  encodeStateVector: () => Uint8Array.of(0),
  encodeStateAsUpdate: () => Uint8Array.of(0, 0),
  applyUpdate() {},
  onUpdate: () => () => {},
};

beforeEach(() => {
  jest.useFakeTimers();
  globalThis.WebSocket = Socket as unknown as typeof WebSocket;
});

afterEach(() => {
  globalThis.WebSocket = original;
  sockets.length = 0;
  jest.useRealTimers();
});

test("a full room reports one error and waits for a manual connection", () => {
  const transport = createRoomTransport("https://relay.test", "a");
  const events: CollaborationTransportEvent[] = [];
  transport.onEvent(event => events.push(event));
  transport.connect();
  const close = { code: 1009, reason: ROOM_FULL_REASON };
  sockets[0].onclose(close);
  sockets[0].onclose(close);
  jest.advanceTimersByTime(10_000);
  expect(sockets).toHaveLength(1);
  expect(events.map(event => event.type)).toEqual(["error"]);
  transport.connect();
  expect(sockets).toHaveLength(2);
  transport.disconnect();
});

test("a full room reaches onError once without a transport prefix", () => {
  const transport = createRoomTransport("https://relay.test", "a");
  const provider = new CollaborationProvider(replica, transport);
  const errors: CollaborationError[] = [];
  provider.onError(error => errors.push(error));
  provider.connect();
  sockets[0].onopen();
  sockets[0].onclose({ code: 1009, reason: ROOM_FULL_REASON });
  jest.advanceTimersByTime(10_000);
  expect(provider.status).toBe("disconnected");
  expect(errors.map(error => [error.code, error.message])).toEqual([
    ["transport", "This room is full. Your changes are no longer shared."],
  ]);
  expect(sockets).toHaveLength(1);
  provider.connect();
  sockets[1].onopen();
  expect(provider.status).toBe("connected");
  provider.destroy();
});

test("a provider connects again after the network was gone for several attempts", () => {
  const provider = new CollaborationProvider(replica, createRoomTransport("https://relay.test", "a"));
  const errors: CollaborationError[] = [];
  provider.onError(error => errors.push(error));
  provider.connect();
  sockets[0].onopen();
  for (let attempt = 1; attempt <= 3; attempt++) {
    sockets[attempt - 1].fail();
    jest.advanceTimersByTime(5_000);
    expect(sockets).toHaveLength(attempt + 1);
  }
  sockets[3].onopen();
  expect(provider.status).toBe("connected");
  expect(errors).toEqual([]);
  provider.destroy();
});

test.each([
  [1009, "Frame exceeds 16777216 bytes"],
  [1009, "Awareness exceeds 32768 bytes"],
  [1009, ""],
  [1011, ROOM_FULL_REASON],
  [1006, ""],
] as const)("reconnects after close %i %s", (code, reason) => {
  const transport = createRoomTransport("https://relay.test", "a");
  const events: CollaborationTransportEvent[] = [];
  transport.onEvent(event => events.push(event));
  transport.connect();
  sockets[0].onclose({ code, reason });
  jest.advanceTimersByTime(250);
  expect(events).toEqual([{ type: "close", reason }]);
  expect(sockets).toHaveLength(2);
  transport.disconnect();
});
