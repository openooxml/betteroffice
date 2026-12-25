import { GlobalRegistrator } from "@happy-dom/global-registrator";
import type { GlobalWindow } from "happy-dom";
import { afterAll, afterEach, beforeEach, expect, mock, spyOn, test } from "bun:test";
import { useEffect } from "react";
import * as ReactDOMClient from "react-dom/client";
import { CollaborationError } from "../../../../packages/docx/src/collaboration/types";
import type { EditorApi, EditorProps, PreparedFile } from "../../../../shared/editor-host/Editor";
import { SessionApi } from "./api";
import { parseWopiConfig } from "./config";
import { PostMessageBridge } from "./postMessage";
import { decodeSequencedFrame, encodeSequenceAck } from "../../src/relay/sequence";
import type { WebSocketLike } from "./transport";
import type { Loaded } from "./page";
import { applyUpdate, Doc, encodeStateAsUpdate, encodeStateVector } from "yjs";
import { classifyFrame, encodeSyncStep1, encodeSyncStep2, encodeUpdateFrame } from "../../src/relay/frames";

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();

const mounts: EditorProps[] = [];
const lifecycle: string[] = [];
let flush: EditorApi["flushPendingInput"] = async () => {};
let whenReady: EditorApi["whenReady"] = async () => {};
let hasPendingUpdates = () => false;
let serialize: EditorApi["serialize"] = async () => Uint8Array.of(1);
let publish = (_update: Uint8Array) => false;
let stopConnection = () => {};
let serverDoc: Doc;
let attachGeneration: number | null = null;
let acknowledge = true;
let readOnlyRelay = false;
const prepareFile = mock(async (bytes: Uint8Array, format: PreparedFile["format"]) => ({ bytes, format }));
mock.module("../../../../shared/editor-host/Editor", () => ({
  prepareFile,
  default: (props: EditorProps) => {
    useEffect(() => {
      mounts.push(props);
      lifecycle.push("mount");
      const transport = props.createTransport!("wopi");
      publish = (update) => transport.send(encodeUpdateFrame(update));
      stopConnection = () => transport.disconnect();
      const unsubscribe = transport.onEvent((event) => {
        if (event.type === "open") transport.send(Uint8Array.of(8));
        if (event.type === "message" && classifyFrame(event.data).messages.some((message) => message.type === "sync-step-1")) {
          transport.send(encodeSyncStep2(Uint8Array.of(0, 0)));
        }
      });
      transport.connect();
      const api: EditorApi = {
        hasPendingUpdates: () => hasPendingUpdates(), flushPendingInput: (options) => flush(options), whenReady: () => whenReady(),
        encodeStateVector: async () => Uint8Array.of(7), encodeStateAsUpdate: async () => Uint8Array.of(8), serialize: () => serialize(),
        focus() {}, print() {},
      };
      props.onReady(api);
      return () => {
        lifecycle.push("destroy");
        unsubscribe();
        transport.disconnect();
        props.onReady(null);
      };
    }, []);
    return <div data-testid="editor" data-readonly={String(props.readOnly ?? false)} />;
  },
}));
mock.module("@betteroffice/docx/layout", () => ({ configureDefaultFonts: () => {} }));

const { act, cleanup, render } = await import("@testing-library/react");
const { default: WopiApp } = await import("./page");

const sockets: TestSocket[] = [];
class TestSocket implements WebSocketLike {
  binaryType = "";
  readyState = 0;
  bufferedAmount = 0;
  onopen: (() => void) | null = null;
  onmessage: ((event: { data: unknown }) => void) | null = null;
  onerror: ((event: unknown) => void) | null = null;
  onclose: ((event: { code?: number; reason?: string }) => void) | null = null;
  sent: ArrayBuffer[] = [];

  constructor(readonly url: string, readonly protocols: string[]) { sockets.push(this); }
  send(data: ArrayBuffer) {
    this.sent.push(data);
    const frame = decodeSequencedFrame(new Uint8Array(data));
    if (!frame || frame.seq === 0) return;
    if (acknowledge) queueMicrotask(() => this.onmessage?.({ data: encodeSequenceAck(frame) }));
    const parsed = classifyFrame(frame.payload);
    if (parsed.kind !== "document") return;
    for (const message of parsed.messages) {
      if (message.type === "update") applyUpdate(serverDoc, message.update);
    }
  }
  close() { this.readyState = 3; }
  open() {
    if (attachGeneration !== null && this.protocols[2] !== `bo-wopi.generation.${attachGeneration}`) {
      this.drop(4409);
      return;
    }
    this.readyState = 1;
    this.onopen?.();
    if (!readOnlyRelay) this.onmessage?.({ data: encodeSyncStep1(Uint8Array.of(0)) });
  }
  drop(code: number) { this.readyState = 3; this.onclose?.({ code, reason: "rejoin from source" }); }
}

const socketDescriptor = Object.getOwnPropertyDescriptor(globalThis, "WebSocket");
Object.defineProperty(globalThis, "WebSocket", { configurable: true, writable: true, value: TestSocket });

let previousUrl: string;
beforeEach(() => {
  serverDoc = new Doc();
  previousUrl = window.location.href;
  (window as unknown as GlobalWindow).happyDOM.setURL("https://office.example/wopi/edit");
});
afterEach(() => {
  cleanup();
  serverDoc.destroy();
  attachGeneration = null;
  acknowledge = true;
  readOnlyRelay = false;
  (window as unknown as GlobalWindow).happyDOM.setURL(previousUrl);
  sockets.length = 0;
  mounts.length = 0;
  lifecycle.length = 0;
  flush = async () => {};
  whenReady = async () => {};
  hasPendingUpdates = () => false;
  serialize = async () => Uint8Array.of(1);
  prepareFile.mockClear();
});
afterAll(async () => {
  if (socketDescriptor) Object.defineProperty(globalThis, "WebSocket", socketDescriptor);
  else Reflect.deleteProperty(globalThis, "WebSocket");
  if (ownsDom) await GlobalRegistrator.unregister();
});

async function mount(replaceBeforeAttach = false, format: PreparedFile["format"] = "docx", options: {
  canWrite?: boolean;
  credentialCanWrite?: boolean;
  readOnlyRelay?: boolean;
  tokenExpiresAt?: number | null;
  unsavedEdits?: boolean;
  unsavedAfterRejoin?: boolean;
  snapshot?: { canWrite: boolean; viewOnlyReason: string | null };
} = {}) {
  let canWrite = options.canWrite ?? true;
  let snapshot = options.snapshot;
  readOnlyRelay = options.readOnlyRelay ?? false;
  const calls: string[] = [];
  const closeBodies: unknown[] = [];
  const messages: Array<{ MessageId: string; SendTime: number; Values: Record<string, unknown> }> = [];
  const streams: ReadableStreamDefaultController<Uint8Array>[] = [];
  let sourceGate = Promise.resolve();
  let failSource = false;
  let active = true;
  let failRecovery = false;
  const copies: Uint8Array[] = [];
  let generation = 1;
  let hostText = "";
  let structureRequest = async (_body: unknown): Promise<Response> => Response.json({ applied: true });
  let closeRequest = async (_signal?: AbortSignal | null): Promise<Response> => Response.json({ closed: true });
  let recoveryRequest = async (_signal?: AbortSignal | null): Promise<Response> =>
    failRecovery ? new Response(null, { status: 502 }) : Response.json({ copyName: "file (conflict recovered).docx" });
  const api = new SessionApi("same-handle", async (input, init) => {
    expect(new Headers(init?.headers).get("Authorization")).toBe("Bearer same-handle");
    const path = String(input);
    calls.push(path);
    if (!active && path.endsWith("/join")) return new Response(null, { status: 401 });
    if (path.endsWith("/source")) {
      lifecycle.push("source");
      await sourceGate;
      return failSource ? new Response(null, { status: 503 }) : new Response(Uint8Array.of(2), { headers: { "X-WOPI-Baseline-Generation": String(generation) } });
    }
    if (path.endsWith("/join")) return Response.json({ format, initialUpdate: "Aw==", baselineGeneration: generation, canWrite, unsavedEdits: options.unsavedAfterRejoin });
    if (path.endsWith("/events")) {
      return new Response(new ReadableStream<Uint8Array>({
        start(controller) {
          streams.push(controller);
          if (snapshot) controller.enqueue(new TextEncoder().encode(`event: snapshot\ndata: ${JSON.stringify(snapshot)}\n\n`));
          init?.signal?.addEventListener("abort", () => { try { controller.close(); } catch {} }, { once: true });
        },
      }));
    }
    if (path.endsWith("/recovery")) {
      copies.push(new Uint8Array(await new Response(init?.body).arrayBuffer()));
      return recoveryRequest(init?.signal);
    }
    if (path.endsWith("/structure")) return structureRequest(JSON.parse(String(init?.body)));
    if (path.endsWith("/structure-ready")) return Response.json({ ready: true });
    if (path.endsWith("/save")) { hostText = serverDoc.getText("body").toString(); return Response.json({ itemVersion: "2" }); }
    if (path.endsWith("/close")) {
      closeBodies.push(init?.body ? JSON.parse(String(init.body)) : null);
      return closeRequest(init?.signal);
    }
    throw new Error(`Unexpected request: ${path}`);
  });
  const config = parseWopiConfig({
    sessionHandle: "same-handle", format, fileName: `file.${format}`, canWrite: options.credentialCanWrite ?? true,
    postMessageOrigin: "https://host.example", userFriendlyName: "Peer", closePostMessage: true, tokenExpiresAt: options.tokenExpiresAt,
    unsavedEdits: options.unsavedEdits,
  });
  const bridge = new PostMessageBridge({
    parent: { postMessage(message) { messages.push(JSON.parse(message)); } },
    addEventListener() {}, removeEventListener() {},
  }, config.postMessageOrigin, {
    onSave: (options) => loaded.actions.save!(options), onClose() {}, onBlurFocus() {}, onGrabFocus() {}, onGetViews: () => [],
  });
  const loaded: Loaded = {
    config, api, bridge, file: { bytes: Uint8Array.of(0), format },
    join: { format, initialUpdate: Uint8Array.of(1), baselineGeneration: 1, canWrite, unsavedEdits: false }, clientId: 7, actions: { views: [] },
  };
  let view!: ReturnType<typeof render>;
  bridge.frameReady();
  await act(async () => { view = render(<WopiApp loaded={loaded} />); });
  if (replaceBeforeAttach) { generation = 2; attachGeneration = generation; }
  await act(async () => sockets[0]!.open());
  return {
    calls, closeBodies, messages, loaded, view, copies,
    endSession() { active = false; },
    failRecovery() { failRecovery = true; },
    get hostText() { return hostText; },
    setCloseRequest(request: typeof closeRequest) { closeRequest = request; },
    setStructureRequest(request: typeof structureRequest) { structureRequest = request; },
    send(event: string, data: unknown) {
      streams.at(-1)!.enqueue(new TextEncoder().encode(`event: ${event}\ndata: ${JSON.stringify(data)}\n\n`));
    },
    setRecoveryRequest(request: typeof recoveryRequest) { recoveryRequest = request; },
    blockSource() { let release!: () => void; sourceGate = new Promise((resolve) => { release = resolve; }); return release; },
    failSource() { failSource = true; },
    closedEvent() { streams.at(-1)!.enqueue(new TextEncoder().encode("event: closed\ndata: {}\n\n")); },
    savedEvent() { streams.at(-1)!.enqueue(new TextEncoder().encode('event: saved\ndata: {"itemVersion":"2"}\n\n')); },
    saveFailedEvent(kind = "network") { streams.at(-1)!.enqueue(new TextEncoder().encode(`event: saveFailed\ndata: ${JSON.stringify({ kind })}\n\n`)); },
    conflictEvent() { streams.at(-1)!.enqueue(new TextEncoder().encode('event: conflict\ndata: {"copyName":"copy.docx"}\n\n')); },
    tokenExpiringEvent() { streams.at(-1)!.enqueue(new TextEncoder().encode("event: tokenExpiring\ndata: {}\n\n")); },
    viewOnlyEvent(reason = "lockLost") {
      canWrite = false;
      readOnlyRelay = true;
      streams.at(-1)!.enqueue(new TextEncoder().encode(`event: viewOnly\ndata: ${JSON.stringify({ reason })}\n\n`));
    },
    writableEvent(writable = true) {
      canWrite = writable;
      readOnlyRelay = !writable;
      streams.at(-1)!.enqueue(new TextEncoder().encode(`event: writable\ndata: ${JSON.stringify({ canWrite })}\n\n`));
    },
    disconnectEvents(permission: NonNullable<typeof snapshot>) { snapshot = permission; streams.at(-1)!.close(); },
    snapshotEvent(writable: boolean, viewOnlyReason: string | null) {
      streams.at(-1)!.enqueue(new TextEncoder().encode(`event: snapshot\ndata: ${JSON.stringify({ canWrite: writable, viewOnlyReason })}\n\n`));
    },
    event() { streams.at(-1)!.enqueue(new TextEncoder().encode('event: rejoinRequired\ndata: {"reason":"sourceChanged"}\n\n')); },
  };
}

const compositionSaves = (["docx", "xlsx", "pptx"] as const).flatMap((format) =>
  (["Action_Save", "Save button", "Close"] as const).map((action) => [format, action] as const));

test.each(["expiry", "unmount"] as const)("a 40-day token timer handles %s after rearming", async (finish) => {
  const maxDelay = 2_147_483_647;
  const lifetime = 40 * 24 * 60 * 60 * 1000;
  let now = Date.now();
  const expiresAt = now + lifetime;
  const clock = spyOn(Date, "now").mockImplementation(() => now);
  const schedule = globalThis.setTimeout;
  const cancel = globalThis.clearTimeout;
  const deadlines = new Map<ReturnType<typeof setTimeout>, { callback: () => void; delay: number }>();
  const timers = spyOn(globalThis, "setTimeout").mockImplementation(((callback: () => void, delay: number) => {
    if (delay === undefined || delay < 100_000) return schedule(callback, delay);
    const timer = schedule(() => {}, 0);
    cancel(timer);
    deadlines.set(timer, { callback, delay });
    return timer;
  }) as typeof setTimeout);
  const cancellations = spyOn(globalThis, "clearTimeout").mockImplementation(((timer: ReturnType<typeof setTimeout>) => {
    deadlines.delete(timer);
    cancel(timer);
  }) as typeof clearTimeout);
  try {
    const h = await mount(false, "docx", { tokenExpiresAt: expiresAt });
    expect(h.view.getByTestId("editor").dataset.readonly).toBe("false");
    expect(deadlines.size).toBe(1);
    const [first, chunk] = [...deadlines][0]!;
    expect(chunk.delay).toBe(maxDelay);
    deadlines.delete(first);
    now += chunk.delay;
    await act(async () => chunk.callback());
    expect(h.view.getByTestId("editor").dataset.readonly).toBe("false");
    expect(deadlines.size).toBe(1);
    const [latest, remaining] = [...deadlines][0]!;
    expect(remaining.delay).toBe(lifetime - maxDelay);
    expect(timers.mock.calls.every(([, delay]) => delay === undefined || delay <= maxDelay)).toBe(true);
    if (finish === "unmount") {
      h.view.unmount();
      expect(cancellations).toHaveBeenCalledWith(latest);
      expect(deadlines.size).toBe(0);
    } else {
      now = expiresAt - 1;
      await act(async () => h.writableEvent());
      expect(h.view.getByTestId("editor").dataset.readonly).toBe("false");
      deadlines.delete(latest);
      now += 1;
      await act(async () => remaining.callback());
      expect(h.view.getByTestId("editor").dataset.readonly).toBe("true");
      expect(deadlines.size).toBe(0);
      h.view.unmount();
    }
  } finally {
    cleanup();
    timers.mockRestore();
    cancellations.mockRestore();
    clock.mockRestore();
  }
});

test.each(["docx", "xlsx", "pptx"] as const)("%s initially view-only joins reject Save and complete Close without outbound resync", async (format) => {
  const h = await mount(false, format, { canWrite: false, readOnlyRelay: true });
  const flushing = mock(async () => {});
  flush = flushing;
  const warning = spyOn(console, "error").mockImplementation(() => {});
  try {
    expect(h.loaded.config.canWrite).toBe(true);
    expect(h.view.getByTestId("editor").getAttribute("data-readonly")).toBe("true");
    await act(async () => {
      await expect(Promise.resolve(mounts[0]!.onSaveRequest!())).rejects.toThrow("notAllowed");
      h.loaded.bridge.handleMessage({ origin: "https://host.example", data: {
        MessageId: "Action_Save", Values: { Notify: true },
      } });
    });
    expect(h.messages.filter((message) => message.MessageId === "Action_Save_Resp")).toEqual([
      { MessageId: "Action_Save_Resp", SendTime: expect.any(Number), Values: { success: false, result: "notAllowed" } },
    ]);
    expect(flushing).not.toHaveBeenCalled();
    expect(h.calls.filter((path) => path.endsWith("/save"))).toEqual([]);
    await act(async () => { await h.loaded.actions.close!(); });
    expect(flushing).not.toHaveBeenCalled();
    expect(h.calls.filter((path) => path.endsWith("/save"))).toEqual([]);
    expect(h.calls.filter((path) => path.endsWith("/close"))).toHaveLength(1);
    expect(h.view.queryByTestId("editor")).toBeNull();
    expect(h.messages.filter((message) => message.MessageId === "UI_Close")).toHaveLength(1);
  } finally { warning.mockRestore(); }
});

test("session permission events update editing and subsequent Close decisions", async () => {
  const h = await mount(false, "xlsx", { canWrite: false, readOnlyRelay: true });
  expect(h.view.getByTestId("editor").getAttribute("data-readonly")).toBe("true");
  await act(async () => h.writableEvent());
  expect(h.view.getByTestId("editor").getAttribute("data-readonly")).toBe("false");
  await act(async () => h.viewOnlyEvent());
  expect(h.view.getByTestId("editor").getAttribute("data-readonly")).toBe("true");
  const flushing = mock(async () => {});
  flush = flushing;
  await act(async () => { await h.loaded.actions.close!(); });
  expect(flushing).not.toHaveBeenCalled();
  expect(h.calls.filter((path) => path.endsWith("/save"))).toHaveLength(0);
  expect(h.calls.filter((path) => path.endsWith("/close"))).toHaveLength(1);
  expect(h.messages.filter((message) => message.MessageId === "UI_Close")).toHaveLength(1);
});

test.each((["docx", "xlsx", "pptx"] as const).flatMap((format) =>
  (["provider", "unacknowledged"] as const).map((pending) => [format, pending] as const),
))("%s read-only Close preserves %s work before notifying the host", async (format, pending) => {
  const h = await mount(false, format);
  const local = new Doc();
  const recovered = new Doc();
  let blob: Blob | undefined;
  let downloadName = "";
  const createUrl = spyOn(URL, "createObjectURL").mockImplementation((value) => {
    blob = value as Blob;
    return "blob:recovery";
  });
  const revokeUrl = spyOn(URL, "revokeObjectURL").mockImplementation(() => {});
  const click = spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(function (this: HTMLAnchorElement) {
    downloadName = this.download;
  });
  try {
    local.getText("body").insert(0, "queued before permission loss");
    sockets[0]!.bufferedAmount = 2 * 1024 * 1024;
    expect(publish(encodeStateAsUpdate(local))).toBe(false);
    if (pending === "provider") hasPendingUpdates = () => true;
    else mounts[0]!.onLocalUpdate!();
    const serializing = mock(async () => encodeStateAsUpdate(local));
    serialize = serializing;
    await act(async () => h.viewOnlyEvent());
    await act(async () => { await h.loaded.actions.close!(); });
    expect(serializing).toHaveBeenCalledTimes(1);
    expect(h.view.getByRole("button", { name: "Download recovered document" })).toBeDefined();
    expect(h.view.getByTestId("editor")).toBeDefined();
    expect(lifecycle).not.toContain("destroy");
    expect(h.calls.filter((path) => path.endsWith("/save") || path.endsWith("/close"))).toEqual([]);
    expect(h.messages.filter((message) => message.MessageId === "UI_Close")).toEqual([]);
    await act(async () => h.view.getByRole("button", { name: "Download recovered document" }).click());
    applyUpdate(recovered, new Uint8Array(await blob!.arrayBuffer()));
    expect(recovered.getText("body").toString()).toBe("queued before permission loss");
    expect(downloadName).toMatch(new RegExp(`^file \\(recovered .+\\)\\.${format}$`));
    expect(h.calls.filter((path) => path.endsWith("/save"))).toEqual([]);
    expect(h.calls.filter((path) => path.endsWith("/close"))).toHaveLength(1);
    expect(h.copies).toEqual([]);
    expect(h.messages.filter((message) => message.MessageId === "UI_Close")).toHaveLength(1);
    expect(h.view.queryByTestId("editor")).toBeNull();
  } finally {
    local.destroy(); recovered.destroy();
    createUrl.mockRestore(); revokeUrl.mockRestore(); click.mockRestore();
  }
});

test("a failed read-only Close recovery keeps unsent work open for another Close", async () => {
  const h = await mount();
  hasPendingUpdates = () => true;
  serialize = async () => { throw new Error("serialization failed"); };
  await act(async () => h.viewOnlyEvent());
  await act(async () => { await h.loaded.actions.close!(); });
  expect(h.view.getByRole("alert").textContent).toContain("serialization failed");
  expect(h.view.getByTestId("editor")).toBeDefined();
  expect(h.view.container.querySelector("main")!.inert).toBe(false);
  expect(h.calls.filter((path) => path.endsWith("/close"))).toEqual([]);
  expect(h.messages.filter((message) => message.MessageId === "UI_Close")).toEqual([]);
  serialize = async () => Uint8Array.of(7);
  await act(async () => { await h.loaded.actions.close!(); });
  expect(h.view.getByRole("button", { name: "Download recovered document" })).toBeDefined();
  expect(lifecycle).not.toContain("destroy");
});

test.each((["docx", "xlsx", "pptx"] as const).flatMap((format) =>
  (["Close", "baseline replacement", "session end"] as const).map((action) => [format, action] as const),
))("%s acknowledged local edits survive %s before a host save", async (format, action) => {
  const h = await mount(false, format);
  const local = new Doc();
  const recovered = new Doc();
  let blob: Blob | undefined;
  const createUrl = spyOn(URL, "createObjectURL").mockImplementation((value) => { blob = value as Blob; return "blob:recovery"; });
  const revokeUrl = spyOn(URL, "revokeObjectURL").mockImplementation(() => {});
  const click = spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(() => {});
  try {
    serialize = async () => encodeStateAsUpdate(local);
    await act(async () => {
      local.getText("body").insert(0, "acknowledged but unsaved");
      mounts[0]!.onLocalUpdate!();
      expect(publish(encodeStateAsUpdate(local))).toBe(true);
    });
    expect(serverDoc.getText("body").toString()).toBe("acknowledged but unsaved");
    expect(hasPendingUpdates()).toBe(false);
    expect(h.calls.filter((path) => path.endsWith("/save"))).toEqual([]);
    await act(async () => {
      if (action === "Close") { h.viewOnlyEvent(); await Promise.resolve(); }
      else if (action === "baseline replacement") sockets[0]!.drop(4409);
      else { h.endSession(); h.closedEvent(); }
    });
    if (action === "Close") await act(async () => { await h.loaded.actions.close!(); });
    if (action === "baseline replacement") {
      expect(h.copies).toHaveLength(1);
      applyUpdate(recovered, h.copies[0]!);
      expect(mounts).toHaveLength(2);
    } else {
      expect(h.view.getByTestId("editor")).toBeDefined();
      expect(lifecycle).not.toContain("destroy");
      expect(h.calls.filter((path) => path.endsWith("/close"))).toEqual([]);
      expect(h.messages.filter((message) => message.MessageId === "UI_Close")).toEqual([]);
      await act(async () => h.view.getByRole("button", { name: "Download recovered document" }).click());
      applyUpdate(recovered, new Uint8Array(await blob!.arrayBuffer()));
      if (action === "Close") {
        expect(h.view.queryByTestId("editor")).toBeNull();
        expect(h.messages.filter((message) => message.MessageId === "UI_Close")).toHaveLength(1);
      }
    }
    expect(recovered.getText("body").toString()).toBe("acknowledged but unsaved");
  } finally {
    local.destroy(); recovered.destroy();
    createUrl.mockRestore(); revokeUrl.mockRestore(); click.mockRestore();
  }
});

test.each(["later edit", "edit during save", "unrelated saved event"])("Close recovers acknowledged work after %s", async (timing) => {
  const h = await mount();
  const local = new Doc();
  const recovered = new Doc();
  let release!: () => void;
  const gate = new Promise<void>((resolve) => { release = resolve; });
  const save = spyOn(h.loaded.api, "save").mockImplementation(async () => { await gate; return { itemVersion: "2" }; });
  let blob: Blob | undefined;
  const createUrl = spyOn(URL, "createObjectURL").mockImplementation((value) => { blob = value as Blob; return "blob:recovery"; });
  const revokeUrl = spyOn(URL, "revokeObjectURL").mockImplementation(() => {});
  const click = spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(() => {});
  try {
    serialize = async () => encodeStateAsUpdate(local);
    let saving: Promise<void> | undefined;
    if (timing !== "unrelated saved event") {
      await act(async () => {
        local.getText("body").insert(0, "saved ");
        mounts[0]!.onLocalUpdate!();
        expect(publish(encodeStateAsUpdate(local))).toBe(true);
        saving = h.loaded.actions.save!();
      });
      expect(save).toHaveBeenCalledTimes(1);
      if (timing === "later edit") await act(async () => { release(); await saving; });
    }
    await act(async () => {
      local.getText("body").insert(local.getText("body").length, "unsaved");
      mounts[0]!.onLocalUpdate!();
      expect(publish(encodeStateAsUpdate(local))).toBe(true);
    });
    await act(async () => { h.savedEvent(); release(); await saving; });
    await act(async () => h.viewOnlyEvent());
    await act(async () => { await h.loaded.actions.close!(); });
    expect(h.view.getByTestId("editor")).toBeDefined();
    expect(lifecycle).not.toContain("destroy");
    await act(async () => h.view.getByRole("button", { name: "Download recovered document" }).click());
    applyUpdate(recovered, new Uint8Array(await blob!.arrayBuffer()));
    expect(recovered.getText("body").toString()).toBe(timing === "unrelated saved event" ? "unsaved" : "saved unsaved");
  } finally {
    release(); local.destroy(); recovered.destroy(); save.mockRestore();
    createUrl.mockRestore(); revokeUrl.mockRestore(); click.mockRestore();
  }
});

test.each((["docx", "xlsx", "pptx"] as const).flatMap((format) =>
  (["viewOnly", "snapshot"] as const).map((permission) => [format, permission] as const),
))("%s %s during composition fences its text before read-only and Close recovery", async (format, permission) => {
  const h = await mount(false, format);
  const input = h.view.getByTestId("editor");
  const local = new Doc();
  const recovered = new Doc();
  let release!: () => void;
  const worker = new Promise<void>((resolve) => { release = resolve; });
  let commit = Promise.resolve();
  const flushing = mock(async () => { await commit; });
  flush = flushing;
  serialize = async () => encodeStateAsUpdate(local);
  input.addEventListener("compositionend", () => {
    if (input.dataset.readonly === "true" || h.view.container.querySelector("main")!.inert) return;
    commit = worker.then(() => {
      local.getText("body").insert(0, "漢字");
      mounts[0]!.onLocalUpdate!();
      expect(publish(encodeStateAsUpdate(local))).toBe(true);
    });
  });
  let blob: Blob | undefined;
  const createUrl = spyOn(URL, "createObjectURL").mockImplementation((value) => { blob = value as Blob; return "blob:recovery"; });
  const revokeUrl = spyOn(URL, "revokeObjectURL").mockImplementation(() => {});
  const click = spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(() => {});
  const warning = spyOn(console, "error").mockImplementation(() => {});
  try {
    await act(async () => {
      input.dispatchEvent(new Event("compositionstart", { bubbles: true }));
      if (permission === "viewOnly") h.viewOnlyEvent();
      else h.snapshotEvent(false, "lockedElsewhere");
    });
    expect(input.dataset.readonly).toBe("false");
    expect(h.view.container.querySelector("main")!.inert).not.toBe(true);
    await act(async () => { await expect(h.loaded.actions.save!()).rejects.toThrow("notAllowed"); });
    expect(flushing).not.toHaveBeenCalled();
    await act(async () => {
      input.dispatchEvent(new Event("compositionend", { bubbles: true }));
      await new Promise((resolve) => setTimeout(resolve, 60));
    });
    expect(flushing).toHaveBeenCalledTimes(1);
    expect(input.dataset.readonly).toBe("false");
    expect(lifecycle).not.toContain("destroy");
    await act(async () => { release(); await commit; });
    expect(input.dataset.readonly).toBe("true");
    expect(serverDoc.getText("body").toString()).toBe("漢字");
    await act(async () => { await h.loaded.actions.close!(); });
    expect(h.view.getByTestId("editor")).toBe(input);
    expect(h.messages.filter((message) => message.MessageId === "UI_Close")).toEqual([]);
    await act(async () => h.view.getByRole("button", { name: "Download recovered document" }).click());
    applyUpdate(recovered, new Uint8Array(await blob!.arrayBuffer()));
    expect(recovered.getText("body").toString()).toBe("漢字");
    expect(h.view.queryByTestId("editor")).toBeNull();
    expect(h.calls.filter((path) => path.endsWith("/save"))).toEqual([]);
  } finally {
    release(); await commit; local.destroy(); recovered.destroy(); warning.mockRestore();
    createUrl.mockRestore(); revokeUrl.mockRestore(); click.mockRestore();
  }
});

test("permission loss retains unfinished composition and Close after the flush deadline", async () => {
  const h = await mount(false, "pptx");
  const input = h.view.getByTestId("editor");
  const local = new Doc();
  const flushing = mock(async () => {});
  flush = flushing;
  serialize = async () => encodeStateAsUpdate(local);
  input.addEventListener("compositionend", () => {
    if (input.dataset.readonly === "true" || h.view.container.querySelector("main")!.inert) return;
    local.getText("body").insert(0, "漢字");
    mounts[0]!.onLocalUpdate!();
    expect(publish(encodeStateAsUpdate(local))).toBe(true);
  });
  const schedule = globalThis.setTimeout;
  const cancel = globalThis.clearTimeout;
  const deadlines = new Map<ReturnType<typeof setTimeout>, () => void>();
  const timers = spyOn(globalThis, "setTimeout").mockImplementation(((callback: () => void, delay: number) => {
    if (delay < 100 || delay > 10_000) return schedule(callback, delay);
    const timer = schedule(() => {}, delay);
    deadlines.set(timer, callback);
    return timer;
  }) as typeof setTimeout);
  const cancellations = spyOn(globalThis, "clearTimeout").mockImplementation(((timer: ReturnType<typeof setTimeout>) => {
    deadlines.delete(timer); cancel(timer);
  }) as typeof clearTimeout);
  try {
    await act(async () => {
      input.dispatchEvent(new Event("compositionstart", { bubbles: true }));
      h.viewOnlyEvent();
    });
    expect(deadlines.size).toBe(1);
    await act(async () => { for (const deadline of [...deadlines.values()]) deadline(); });
    expect(h.view.getByRole("alert").textContent).toMatch(/finish typing/i);
    expect(input.dataset.readonly).toBe("false");
    expect(h.view.container.querySelector("main")!.inert).not.toBe(true);
    let closing!: Promise<void>;
    await act(async () => { closing = h.loaded.actions.close!(); });
    await act(async () => { for (const deadline of [...deadlines.values()]) deadline(); await closing; });
    expect(h.view.getByTestId("editor")).toBe(input);
    expect(input.dataset.readonly).toBe("false");
    expect(h.view.container.querySelector("main")!.inert).not.toBe(true);
    expect(flushing).not.toHaveBeenCalled();
    expect(h.calls.filter((path) => path.endsWith("/save") || path.endsWith("/close"))).toEqual([]);
    expect(lifecycle).not.toContain("destroy");
    await act(async () => {
      input.dispatchEvent(new Event("compositionend", { bubbles: true }));
      await new Promise((resolve) => setTimeout(resolve, 60));
    });
    await act(async () => { await h.loaded.actions.close!(); });
    expect(local.getText("body").toString()).toBe("漢字");
    expect(h.view.getByRole("button", { name: "Download recovered document" })).toBeDefined();
    expect(lifecycle).not.toContain("destroy");
  } finally {
    for (const timer of deadlines.keys()) cancel(timer);
    timers.mockRestore(); cancellations.mockRestore(); local.destroy();
  }
});

test.each(["first attachment", "reconnection"])("permission snapshots apply on %s", async (attachment) => {
  const permission = { canWrite: false, viewOnlyReason: "lockedElsewhere" };
  const h = await mount(false, "docx", { snapshot: attachment === "first attachment" ? permission : undefined });
  const warning = spyOn(console, "error").mockImplementation(() => {});
  try {
    if (attachment === "reconnection") {
      await act(async () => {
        h.disconnectEvents(permission);
        await new Promise((resolve) => setTimeout(resolve, 1100));
      });
    }
    expect(h.view.getByTestId("editor").getAttribute("data-readonly")).toBe("true");
    expect(h.view.getByRole("alert").textContent).toContain("being edited elsewhere");
    await act(async () => { await expect(h.loaded.actions.save!()).rejects.toThrow("notAllowed"); });
    expect(h.calls.filter((path) => path.endsWith("/save"))).toEqual([]);
    await act(async () => h.snapshotEvent(true, null));
    expect(h.view.getByTestId("editor").getAttribute("data-readonly")).toBe("false");
    expect(h.view.queryByRole("alert")).toBeNull();
  } finally { warning.mockRestore(); }
});

test("a writable session event keeps credential viewers read-only", async () => {
  const h = await mount(false, "docx", { canWrite: false, credentialCanWrite: false, readOnlyRelay: true });
  await act(async () => h.writableEvent(false));
  expect(h.view.getByTestId("editor").getAttribute("data-readonly")).toBe("true");
  await act(async () => { await h.loaded.actions.close!(); });
  expect(h.calls.filter((path) => path.endsWith("/save"))).toEqual([]);
  expect(h.messages.filter((message) => message.MessageId === "UI_Close")).toHaveLength(1);
});

test.each(["docx", "pptx"] as const)("%s DontTerminateEdit waits for the worker commit after compositionend", async (format) => {
  const h = await mount(false, format);
  const local = new Doc();
  const input = h.view.getByTestId("editor");
  let release!: () => void;
  const worker = new Promise<void>((resolve) => { release = resolve; });
  let commit = Promise.resolve();
  let draft = "unfinished draft";
  const flushing = mock(async (options?: { terminateEdit?: boolean }) => {
    if (options?.terminateEdit !== false) draft = "";
    await commit;
  });
  flush = flushing;
  input.tabIndex = 0;
  input.focus();
  input.addEventListener("compositionend", () => {
    commit = worker.then(() => {
      local.getText("body").insert(0, "漢字");
      expect(publish(encodeStateAsUpdate(local))).toBe(true);
      mounts[0]!.onChange();
    });
  });
  try {
    await act(async () => {
      input.dispatchEvent(new Event("compositionstart", { bubbles: true }));
      h.loaded.bridge.handleMessage({ origin: "https://host.example", data: {
        MessageId: "Action_Save", Values: { Notify: true, DontTerminateEdit: true },
      } });
    });
    expect(flushing).not.toHaveBeenCalled();
    await act(async () => {
      input.dispatchEvent(new Event("compositionend", { bubbles: true }));
      await new Promise((resolve) => setTimeout(resolve, 60));
    });
    expect(flushing).toHaveBeenCalledTimes(1);
    expect(draft).toBe("unfinished draft");
    expect(h.calls.filter((path) => path.endsWith("/save"))).toEqual([]);
    expect(h.messages.filter((message) => message.MessageId === "Action_Save_Resp")).toEqual([]);
    expect(document.activeElement).toBe(input);
    await act(async () => { release(); await commit; });
    expect(h.hostText).toBe("漢字");
    expect(h.calls.filter((path) => path.endsWith("/save"))).toHaveLength(1);
    expect(h.messages.filter((message) => message.MessageId === "Action_Save_Resp")).toEqual([
      { MessageId: "Action_Save_Resp", SendTime: expect.any(Number), Values: { success: true } },
    ]);
  } finally { release(); await commit; local.destroy(); }
});

test.each(compositionSaves)("%s %s waits for compositionend and saves the composed edit", async (format, action) => {
  const h = await mount(false, format);
  const local = new Doc();
  const input = h.view.getByTestId("editor");
  const flushing = mock(async () => {});
  flush = flushing;
  input.addEventListener("compositionstart", (event) => event.stopPropagation());
  input.addEventListener("compositionend", (event) => {
    event.stopPropagation();
    local.getText("body").insert(0, "漢字");
    expect(publish(encodeStateAsUpdate(local))).toBe(true);
    mounts[0]!.onChange();
  });
  try {
    let saving: Promise<unknown> | undefined;
    await act(async () => {
      input.dispatchEvent(new Event("compositionstart", { bubbles: true }));
      if (action === "Action_Save") {
        h.loaded.bridge.handleMessage({ origin: "https://host.example", data: { MessageId: action, Values: { Notify: true } } });
      } else {
        saving = action === "Close" ? h.loaded.actions.close!() : Promise.resolve(mounts[0]!.onSaveRequest!());
      }
    });
    expect(flushing).not.toHaveBeenCalled();
    expect(h.calls.filter((path) => path.endsWith("/save") || path.endsWith("/close"))).toEqual([]);
    expect(h.messages.filter((message) => message.MessageId === "Action_Save_Resp" || message.MessageId === "UI_Close")).toEqual([]);
    expect(local.getText("body").toString()).toBe("");
    await act(async () => {
      input.dispatchEvent(new Event("compositionend", { bubbles: true }));
      await new Promise((resolve) => setTimeout(resolve, 60));
      await saving;
    });
    expect(flushing).toHaveBeenCalledTimes(1);
    expect(h.calls.filter((path) => path.endsWith("/save"))).toHaveLength(1);
    expect(h.hostText).toBe("漢字");
    if (action === "Action_Save") {
      expect(h.messages.filter((message) => message.MessageId === "Action_Save_Resp")).toEqual([
        { MessageId: "Action_Save_Resp", SendTime: expect.any(Number), Values: { success: true } },
      ]);
    } else if (action === "Close") {
      expect(h.calls.filter((path) => path.endsWith("/close"))).toHaveLength(1);
      expect(h.messages.filter((message) => message.MessageId === "UI_Close")).toHaveLength(1);
    }
  } finally { local.destroy(); }
});

test.each(compositionSaves)("%s %s fails with compositionActive at the deadline and can be retried", async (format, action) => {
  const h = await mount(false, format);
  const input = h.view.getByTestId("editor");
  const flushing = mock(async () => {});
  flush = flushing;
  const schedule = globalThis.setTimeout;
  const cancel = globalThis.clearTimeout;
  const deadlines = new Map<ReturnType<typeof setTimeout>, () => void>();
  const timers = spyOn(globalThis, "setTimeout").mockImplementation(((callback: () => void, delay: number) => {
    if (delay < 100 || delay > 10_000) return schedule(callback, delay);
    const timer = schedule(() => {}, delay);
    deadlines.set(timer, callback);
    return timer;
  }) as typeof setTimeout);
  const cancellations = spyOn(globalThis, "clearTimeout").mockImplementation(((timer: ReturnType<typeof setTimeout>) => {
    deadlines.delete(timer);
    cancel(timer);
  }) as typeof clearTimeout);
  const warning = spyOn(console, "error").mockImplementation(() => {});
  try {
    let outcome: Promise<unknown> | undefined;
    await act(async () => {
      input.dispatchEvent(new Event("compositionstart", { bubbles: true }));
      if (action === "Action_Save") {
        h.loaded.bridge.handleMessage({ origin: "https://host.example", data: {
          MessageId: action, Values: { Notify: true, DontTerminateEdit: true },
        } });
      } else {
        const saving = action === "Close" ? h.loaded.actions.close!() : Promise.resolve(mounts[0]!.onSaveRequest!());
        outcome = saving.then(() => "saved", (error: Error) => error.message);
      }
    });
    if (action === "Close") expect(h.view.container.querySelector("main")!.inert).toBe(true);
    expect(deadlines.size).toBe(1);
    await act(async () => {
      for (const deadline of [...deadlines.values()]) deadline();
      await outcome;
    });
    expect(flushing).not.toHaveBeenCalled();
    expect(h.calls.filter((path) => path.endsWith("/save") || path.endsWith("/close"))).toEqual([]);
    expect(h.view.getByRole("alert").textContent).toMatch(/finish typing/i);
    expect(h.view.getByTestId("editor")).toBe(input);
    if (action === "Close") expect(h.view.container.querySelector("main")!.inert).toBe(false);
    else expect(h.view.container.querySelector("main")!.inert).not.toBe(true);
    expect(h.messages.filter((message) => message.MessageId === "UI_Close")).toEqual([]);
    if (action === "Action_Save") {
      expect(h.messages.filter((message) => message.MessageId === "Action_Save_Resp")).toEqual([
        { MessageId: "Action_Save_Resp", SendTime: expect.any(Number), Values: { success: false, result: "compositionActive" } },
      ]);
    } else if (action === "Save button") {
      expect(await outcome).toBe("compositionActive");
    }
    await act(async () => input.dispatchEvent(new Event("compositionend", { bubbles: true })));
    expect(h.calls.filter((path) => path.endsWith("/save"))).toEqual([]);
    await act(async () => {
      if (action === "Close") await h.loaded.actions.close!();
      else await h.loaded.actions.save!();
    });
    expect(h.calls.filter((path) => path.endsWith("/save"))).toHaveLength(1);
    expect(h.view.queryByRole("alert")).toBeNull();
    if (action === "Close") expect(h.messages.filter((message) => message.MessageId === "UI_Close")).toHaveLength(1);
  } finally {
    for (const timer of deadlines.keys()) cancel(timer);
    timers.mockRestore(); cancellations.mockRestore(); warning.mockRestore();
  }
});

test.each(["remount", "teardown"])("%s cancels composition waiting and clears the old editor's composition", async (action) => {
  const h = await mount();
  const oldInput = h.view.getByTestId("editor");
  const warning = spyOn(console, "error").mockImplementation(() => {});
  try {
    let outcome!: Promise<string>;
    await act(async () => {
      oldInput.dispatchEvent(new Event("compositionstart", { bubbles: true }));
      outcome = h.loaded.actions.save!().then(() => "saved", (error: Error) => error.message);
    });
    expect(h.calls.filter((path) => path.endsWith("/save"))).toEqual([]);
    await act(async () => {
      if (action === "remount") sockets[0]!.drop(4409);
      else h.view.unmount();
      await outcome;
    });
    expect(await outcome).toBe(action === "remount" ? "rejoinRequired" : "editorDisposed");
    if (action === "remount") {
      expect(mounts).toHaveLength(1);
      await act(async () => { oldInput.dispatchEvent(new Event("compositionend", { bubbles: true })); });
      for (let i = 0; i < 40 && mounts.length < 2; i += 1) {
        await act(async () => { await new Promise((resolve) => setTimeout(resolve, 25)); });
      }
      expect(mounts).toHaveLength(2);
      oldInput.dispatchEvent(new Event("compositionstart", { bubbles: true }));
      await act(async () => { sockets[1]!.open(); await h.loaded.actions.save!(); });
      expect(h.calls.filter((path) => path.endsWith("/save"))).toHaveLength(1);
    } else {
      oldInput.dispatchEvent(new Event("compositionstart", { bubbles: true }));
      expect(h.calls.filter((path) => path.endsWith("/save"))).toEqual([]);
    }
  } finally { warning.mockRestore(); }
});

test.each(["socket", "event", "socket and event", "event and socket"])("%s replaces the baseline exactly once", async (signal) => {
  const h = await mount();
  const first = sockets[0]!;
  const oldClose = first.onclose!;
  const barrier = decodeSequencedFrame(new Uint8Array(first.sent[0]!))!;
  const release = h.blockSource();
  const oldMount = mounts[0]!;
  await act(async () => {
    oldMount.onChange();
    if (signal === "socket") first.drop(4409);
    else if (signal === "event") h.event();
    else if (signal === "socket and event") { h.event(); first.drop(4409); }
    else { h.event(); await Promise.resolve(); first.drop(4409); }
  });
  expect(h.view.queryByTestId("editor")).toBeNull();
  expect(lifecycle).toEqual(["mount", "destroy", "source"]);
  expect(sockets).toHaveLength(1);
  expect(h.calls.filter((path) => path.endsWith("/source"))).toHaveLength(1);
  await expect(h.loaded.actions.save!()).rejects.toThrow("rejoinRequired");
  await act(async () => release());
  expect(mounts).toHaveLength(2);
  expect(h.calls.filter((path) => path.endsWith("/source"))).toHaveLength(1);
  expect(h.calls.filter((path) => path.endsWith("/join"))).toHaveLength(1);
  expect(prepareFile).toHaveBeenCalledWith(Uint8Array.of(2), "docx", { fontBaseUrl: "/fonts/" });
  expect(mounts[1]!.file.bytes).toEqual(Uint8Array.of(2));
  expect(mounts[1]!.initialUpdate).toEqual(Uint8Array.of(3));
  expect(sockets).toHaveLength(2);
  await act(async () => sockets[1]!.open());
  const newBarrier = decodeSequencedFrame(new Uint8Array(sockets[1]!.sent[0]!))!;
  expect(newBarrier.connectionId).not.toBe(barrier.connectionId);
  expect(newBarrier.seq).toBe(0);
  expect(sockets[1]!.protocols).toEqual(["bo-wopi.v1", "same-handle", "bo-wopi.generation.1"]);
  expect(h.messages.filter((message) => message.Values.Status === "Document_Loaded")).toHaveLength(2);
  expect(h.messages.filter((message) => message.Values.Status === "Frame_Ready")).toHaveLength(2);
  await act(async () => {
    oldClose({ code: 4409 });
    oldMount.onChange();
    await new Promise((resolve) => setTimeout(resolve, 300));
  });
  expect(sockets).toHaveLength(2);
  expect(mounts).toHaveLength(2);
  expect(h.calls.filter((path) => path.endsWith("/source"))).toHaveLength(1);
  expect(h.messages.filter((message) => message.Values.Modified === true)).toHaveLength(1);
});

test("rejoin rejects an in-flight host save and a late flush cannot save the replacement", async () => {
  const h = await mount();
  let release!: () => void;
  const pendingFlush = new Promise<void>((resolve) => { release = resolve; });
  flush = () => pendingFlush;
  const warning = spyOn(console, "error").mockImplementation(() => {});
  try {
    await act(async () => {
      h.loaded.bridge.handleMessage({ origin: "https://host.example", data: { MessageId: "Action_Save", Values: { Notify: true } } });
    });
    expect(release).toBeDefined();
    await act(async () => sockets[0]!.drop(4409));
    expect(h.messages.filter((message) => message.MessageId === "Action_Save_Resp")).toEqual([
      { MessageId: "Action_Save_Resp", SendTime: expect.any(Number), Values: { success: false, result: "rejoinRequired" } },
    ]);
    await act(async () => release());
    expect(h.calls.filter((path) => path.endsWith("/save"))).toHaveLength(0);
    expect(mounts).toHaveLength(2);
  } finally {
    warning.mockRestore();
  }
});

test.each([1006])("close code %i reconnects the existing editor without refetching", async (code) => {
  const h = await mount();
  await act(async () => {
    sockets[0]!.drop(code);
    await new Promise((resolve) => setTimeout(resolve, 300));
  });
  expect(sockets).toHaveLength(2);
  expect(mounts).toHaveLength(1);
  expect(lifecycle).toEqual(["mount"]);
  expect(h.calls.filter((path) => path.endsWith("/source") || path.endsWith("/join"))).toHaveLength(0);
});

test("a failed refetch reports failure and leaves the old editor destroyed", async () => {
  const h = await mount();
  h.failSource();
  await act(async () => sockets[0]!.drop(4409));
  expect(h.view.queryByTestId("editor")).toBeNull();
  expect(h.view.getByRole("alert").textContent).toContain("503");
  expect(h.messages.filter((message) => message.Values.Status === "Failed")).toHaveLength(1);
  expect(mounts).toHaveLength(1);
});

test("deleting while disconnected then Close says that the changes are not saved yet and keeps the editor open", async () => {
  const h = await mount();
  const doc = new Doc();
  doc.getText("body").insert(0, "before");
  const vector = encodeStateVector(doc);
  flush = async () => { doc.getText("body").delete(0, 6); };
  const warning = spyOn(console, "error").mockImplementation(() => {});
  try {
    await act(async () => {
      sockets[0]!.drop(1006);
      await h.loaded.actions.close!();
    });
    expect(encodeStateVector(doc)).toEqual(vector);
    expect(doc.getText("body").toString()).toBe("");
    expect(h.calls.filter((path) => path.endsWith("/save") || path.endsWith("/close"))).toEqual([]);
    expect(h.view.getByRole("alert").textContent).toBe("Your latest changes could not be saved yet. Keep this page open and try again.");
    expect(h.view.getByTestId("editor")).toBeDefined();
    expect(h.view.container.querySelector("main")!.inert).toBe(false);
  } finally { doc.destroy(); warning.mockRestore(); }
});

test("the message about changes that are not saved yet goes away with the next save", async () => {
  const h = await mount();
  const warning = spyOn(console, "error").mockImplementation(() => {});
  try {
    await act(async () => {
      sockets[0]!.drop(1006);
      await h.loaded.actions.close!();
    });
    expect(h.view.getByRole("alert").textContent).toMatch(/could not be saved yet/);
    for (let i = 0; i < 40 && sockets.length < 2; i += 1) {
      await act(async () => { await new Promise((resolve) => setTimeout(resolve, 25)); });
    }
    await act(async () => { sockets.at(-1)!.open(); await h.loaded.actions.save!(); });
    expect(h.calls.filter((path) => path.endsWith("/save"))).toHaveLength(1);
    expect(h.view.queryByRole("alert")).toBeNull();
  } finally { warning.mockRestore(); }
});

test("a late save does not take the message away while newer text is not saved", async () => {
  const h = await mount();
  let stored!: () => void;
  const save = spyOn(h.loaded.api, "save").mockImplementation(() => new Promise((resolve) => { stored = () => resolve({ itemVersion: "2" }); }));
  const warning = spyOn(console, "error").mockImplementation(() => {});
  try {
    let saving!: Promise<void>;
    await act(async () => { saving = h.loaded.actions.save!(); await new Promise((resolve) => setTimeout(resolve, 20)); });
    expect(save).toHaveBeenCalledTimes(1);
    await act(async () => {
      sockets[0]!.drop(1006);
      mounts[0]!.onLocalUpdate!();
      await h.loaded.actions.close!();
    });
    expect(h.view.getByRole("alert").textContent).toMatch(/could not be saved yet/);
    await act(async () => { stored(); await saving; });
    expect(h.view.getByRole("alert").textContent).toMatch(/could not be saved yet/);
  } finally { save.mockRestore(); warning.mockRestore(); }
});

test.each(["socket", "event"])("a session that ends during Close (%s) keeps its message with the download", async (signal) => {
  const h = await mount();
  const local = new Doc();
  local.getText("body").insert(0, "unsaved edit");
  serialize = async () => encodeStateAsUpdate(local);
  mounts[0]!.onLocalUpdate!();
  let ended = false;
  flush = async () => {
    if (ended) return;
    ended = true;
    if (signal === "socket") sockets[0]!.drop(4401);
    else h.closedEvent();
    await new Promise((resolve) => setTimeout(resolve, 100));
  };
  const warning = spyOn(console, "error").mockImplementation(() => {});
  try {
    await act(async () => { await h.loaded.actions.close!(); });
    expect(h.calls.filter((path) => path.endsWith("/save") || path.endsWith("/close"))).toEqual([]);
    expect(h.view.getByRole("button", { name: "Download recovered document" })).toBeDefined();
    expect(h.view.getByRole("alert").textContent).toMatch(/^This session has ended\. Download your recovered document/);
  } finally { local.destroy(); warning.mockRestore(); }
});

test("a page that was sent more than it can take asks for a reload, also after Close failed", async () => {
  const h = await mount();
  const warning = spyOn(console, "error").mockImplementation(() => {});
  const reload = /lost its connection.*not saved or shared.*reload the page/i;
  try {
    await act(async () => {
      stopConnection();
      mounts[0]!.onError(new CollaborationError("backpressure", "Pending replica data exceeds the byte limit"));
    });
    expect(h.view.getByRole("alert").textContent).toMatch(reload);
    await act(async () => { await h.loaded.actions.close!(); });
    expect(h.calls.filter((path) => path.endsWith("/save") || path.endsWith("/close"))).toEqual([]);
    expect(h.view.getByRole("alert").textContent).toMatch(reload);
    expect(h.view.getByTestId("editor")).toBeDefined();
    await act(async () => mounts[0]!.onError(new CollaborationError("protocol", "This document is too large to be edited together.")));
    expect(h.view.getByRole("alert").textContent).toBe("This document is too large to be edited together.");
    await act(async () => { await h.loaded.actions.close!(); });
    expect(h.view.getByRole("alert").textContent).toMatch(reload);
  } finally { warning.mockRestore(); }
});

test("a stalled Close completes after timeout and a second Close is a no-op", async () => {
  const h = await mount();
  const signals: Array<AbortSignal | null | undefined> = [];
  h.setCloseRequest((signal) => {
    signals.push(signal);
    return signals.length === 1 ? new Promise<Response>(() => {}) : Promise.resolve(Response.json({ closed: true }));
  });
  const schedule = globalThis.setTimeout;
  const cancel = globalThis.clearTimeout;
  const deadlines = new Map<ReturnType<typeof setTimeout>, () => void>();
  const timers = spyOn(globalThis, "setTimeout").mockImplementation(((callback: () => void, delay: number) => {
    if (delay !== 10_000) return schedule(callback, delay);
    const timer = schedule(() => {}, delay);
    deadlines.set(timer, callback);
    return timer;
  }) as typeof setTimeout);
  const cancellations = spyOn(globalThis, "clearTimeout").mockImplementation(((timer: ReturnType<typeof setTimeout>) => {
    deadlines.delete(timer);
    cancel(timer);
  }) as typeof clearTimeout);
  try {
    let first!: Promise<void>;
    await act(async () => { first = h.loaded.actions.close!(); });
    expect(h.loaded.actions.close!()).toBe(first);
    const container = h.view.container.querySelector("main")!;
    expect(container.inert).toBe(true);
    expect(deadlines.size).toBe(1);
    await act(async () => { for (const deadline of [...deadlines.values()]) deadline(); await first; });
    expect(signals).toHaveLength(1);
    expect(signals[0]?.aborted).toBe(true);
    expect(container.inert).toBe(true);
    expect(h.view.queryByRole("alert")).toBeNull();
    expect(h.view.queryByTestId("editor")).toBeNull();
    expect(h.messages.filter((message) => message.MessageId === "UI_Close")).toHaveLength(1);
    await act(async () => { await h.loaded.actions.close!(); });
    expect(signals).toHaveLength(1);
    expect(h.calls.filter((path) => path.endsWith("/save"))).toHaveLength(1);
    expect(h.view.queryByTestId("editor")).toBeNull();
    expect(h.messages.filter((message) => message.MessageId === "UI_Close")).toHaveLength(1);
  } finally {
    for (const timer of deadlines.keys()) cancel(timer);
    timers.mockRestore();
    cancellations.mockRestore();
  }
});

test("Action_Save with DontSaveIfUnmodified saves before idle change notifications", async () => {
  const h = await mount();
  const doc = new Doc();
  flush = async () => {
    doc.getText("body").insert(0, "pending edit");
    expect(publish(encodeStateAsUpdate(doc))).toBe(true);
  };
  try {
    await act(async () => {
      h.loaded.bridge.handleMessage({ origin: "https://host.example", data: {
        MessageId: "Action_Save", Values: { DontSaveIfUnmodified: true, Notify: true },
      } });
    });
    expect(h.messages.filter((message) => message.Values.Modified === true)).toEqual([]);
    expect(h.calls.filter((path) => path.endsWith("/save"))).toHaveLength(1);
    expect(h.hostText).toBe("pending edit");
    expect(h.messages.filter((message) => message.MessageId === "Action_Save_Resp")).toEqual([
      { MessageId: "Action_Save_Resp", SendTime: expect.any(Number), Values: { success: true } },
    ]);
  } finally { doc.destroy(); }
});

test("every editor the page mounts has the remote font source off", async () => {
  await mount(true);
  expect(mounts).toHaveLength(2);
  expect(mounts.map((props) => props.remoteFonts)).toEqual(["off", "off"]);
});

test("replacement after join but before socket attach refetches exactly once", async () => {
  const h = await mount(true);
  expect(h.calls.filter((path) => path.endsWith("/source"))).toHaveLength(1);
  expect(h.calls.filter((path) => path.endsWith("/join"))).toHaveLength(1);
  expect(mounts).toHaveLength(2);
  expect(mounts[1]!.file.bytes).toEqual(Uint8Array.of(2));
  expect(sockets).toHaveLength(2);
  await act(async () => sockets[1]!.open());
  expect(sockets[1]!.readyState).toBe(1);
  expect(sockets[1]!.protocols[2]).toBe("bo-wopi.generation.2");
  expect(h.calls.filter((path) => path.endsWith("/source"))).toHaveLength(1);
  expect(h.messages.filter((message) => message.Values.Status === "Document_Loaded")).toHaveLength(2);
});

test("source and join from different generations retry before preparing an editor", async () => {
  const calls: string[] = [];
  let sources = 0;
  const api = new SessionApi("same-handle", async (input) => {
    const path = String(input);
    calls.push(path);
    if (path.endsWith("/source")) {
      sources += 1;
      return new Response(Uint8Array.of(sources), { headers: { "X-WOPI-Baseline-Generation": String(sources) } });
    }
    return Response.json({ format: "docx", initialUpdate: "Aw==", baselineGeneration: 2, canWrite: true });
  });
  const { loadBaseline } = await import("./page");
  const baseline = await loadBaseline(api);
  expect(calls).toEqual(["/api/session/source", "/api/session/join", "/api/session/source", "/api/session/join"]);
  expect(prepareFile).toHaveBeenCalledTimes(1);
  expect(baseline.file.bytes).toEqual(Uint8Array.of(2));
  expect(baseline.join.baselineGeneration).toBe(2);
});

test("a failed server autosave shows Save failed", async () => {
  const h = await mount();
  await act(async () => h.saveFailedEvent());
  expect(h.view.getByRole("status").textContent).toBe("Save failed");
});

test("saves that keep failing offer no Save now to somebody who may only read any more, and are named only while they have unsaved edits", async () => {
  const h = await mount();
  await act(async () => { h.saveFailedEvent("server"); h.saveFailedEvent("server"); });
  expect(h.view.queryByRole("button", { name: "Save now" })).not.toBeNull();
  await act(async () => h.writableEvent(false));
  expect(h.view.queryByRole("alert")).toBeNull();
  await act(async () => h.writableEvent());
  await act(async () => mounts[0]!.onLocalUpdate!());
  await act(async () => h.saveFailedEvent("server"));
  expect(h.view.queryByRole("button", { name: "Save now" })).not.toBeNull();
  await act(async () => h.writableEvent(false));
  expect(h.view.getByRole("alert").textContent).toMatch(/saving is tried again\. You can also download a copy\./);
  expect(h.view.queryByRole("button", { name: "Save now" })).toBeNull();
  expect(h.view.queryByRole("button", { name: "Download a copy" })).not.toBeNull();
});

test("saves that keep failing say so and offer a copy until one works", async () => {
  const h = await mount();
  let blob: Blob | undefined;
  const createUrl = spyOn(URL, "createObjectURL").mockImplementation((value) => { blob = value as Blob; return "blob:copy"; });
  const click = spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(() => {});
  serialize = async () => Uint8Array.of(7, 8);
  try {
    await act(async () => h.saveFailedEvent("server"));
    expect(h.view.queryByRole("alert")).toBeNull();
    await act(async () => h.saveFailedEvent("server"));
    expect(h.view.getByRole("alert").textContent).toMatch(/cannot be saved at the moment\. Your text is still here\. Keep this page open/);
    await act(async () => h.view.getByRole("button", { name: "Download a copy" }).click());
    expect(new Uint8Array(await blob!.arrayBuffer())).toEqual(Uint8Array.of(7, 8));
    await act(async () => h.savedEvent());
    expect(h.view.queryByRole("alert")).toBeNull();
    await act(async () => h.saveFailedEvent("server"));
    expect(h.view.queryByRole("alert")).toBeNull();
    await act(async () => h.saveFailedEvent("server"));
    await act(async () => h.view.getByRole("button", { name: "Save now" }).click());
    expect(h.calls.filter((path) => path.endsWith("/save"))).toHaveLength(1);
    expect(h.view.queryByRole("alert")).toBeNull();
  } finally { createUrl.mockRestore(); click.mockRestore(); }
});

test.each(["saveFailed", "saveTimeout"])("Close that cannot save (%s) says so in words and keeps the editor open", async (reason) => {
  const h = await mount();
  const save = spyOn(h.loaded.api, "save").mockImplementation(async () => { throw new Error(reason); });
  const warning = spyOn(console, "error").mockImplementation(() => {});
  try {
    await act(async () => { await h.loaded.actions.close!(); });
    expect(h.view.getByRole("alert").textContent).toMatch(/cannot be saved at the moment\. Your text is still here/);
    expect(h.view.getByTestId("editor")).toBeDefined();
    expect(h.view.container.querySelector("main")!.inert).toBe(false);
    await act(async () => h.closedEvent());
    expect(h.view.getByRole("alert").textContent).toMatch(/^This session has ended/);
  } finally { save.mockRestore(); warning.mockRestore(); }
});

test.each(["saved", "conflict", "snapshot"] as const)("a save the host refuses offers a copy until the edits are stored (%s)", async (stored) => {
  const h = await mount();
  let blob: Blob | undefined;
  const createUrl = spyOn(URL, "createObjectURL").mockImplementation((value) => { blob = value as Blob; return "blob:copy"; });
  const click = spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(() => {});
  serialize = async () => Uint8Array.of(7, 8);
  try {
    await act(async () => h.saveFailedEvent());
    expect(h.view.queryByRole("button", { name: "Download a copy" })).toBeNull();
    await act(async () => h.saveFailedEvent("refused"));
    expect(h.view.getByRole("alert").textContent).toMatch(/host refused to save/i);
    await act(async () => h.view.getByRole("button", { name: "Download a copy" }).click());
    expect(new Uint8Array(await blob!.arrayBuffer())).toEqual(Uint8Array.of(7, 8));
    await act(async () => { h.saveFailedEvent(); h.conflictEvent(); });
    expect(h.view.queryByRole("button", { name: "Download a copy" })).not.toBeNull();
    if (stored === "conflict") await act(async () => h.viewOnlyEvent("externalChange"));
    await act(async () => stored === "snapshot" ? h.snapshotEvent(true, null) : h[`${stored}Event`]());
    expect(h.view.queryByRole("button", { name: "Download a copy" })).toBeNull();
  } finally {
    createUrl.mockRestore();
    click.mockRestore();
  }
});

test.each([false, true])("token expiry directs the user back to the host with pending edits=%s", async (pending) => {
  const expiresAt = Date.now() + 60000;
  const h = await mount(false, "docx", { tokenExpiresAt: expiresAt });
  hasPendingUpdates = () => pending;
  const clock = spyOn(Date, "now").mockReturnValue(expiresAt);
  try {
    await act(async () => h.closedEvent());
    const message = h.view.getByRole("alert").textContent;
    expect(message).toMatch(/session.*ended.*open the document.*from the host/i);
    expect(message).not.toMatch(/reload/i);
    if (pending) {
      expect(message).toMatch(/download.*first.*reopen/i);
      expect(h.view.getByRole("button", { name: "Download recovered document" })).toBeDefined();
    }
  } finally {
    clock.mockRestore();
  }
});

test("token expiring then a session end before the page clock reaches expiry directs the user back to the host", async () => {
  const h = await mount(false, "docx", { tokenExpiresAt: Date.now() + 60000 });
  await act(async () => h.tokenExpiringEvent());
  await act(async () => h.closedEvent());
  const message = h.view.getByRole("alert").textContent;
  expect(message).toMatch(/session.*ended.*open the document.*from the host/i);
  expect(message).not.toMatch(/reload/i);
});

test.each(["unauthorized", "rejected upgrade", "closed event"])("an ended session blocks input and stops retries after %s", async (reason) => {
  const h = await mount(false, "docx", { tokenExpiresAt: Date.now() + 60000 });
  await act(async () => {
    if (reason === "closed event") {
      h.endSession();
      h.closedEvent();
    } else if (reason === "unauthorized") sockets[0]!.drop(4401);
    else {
      sockets[0]!.drop(1006);
      await new Promise((resolve) => setTimeout(resolve, 300));
      h.endSession();
      sockets[1]!.drop(1006);
    }
  });
  const count = sockets.length;
  await act(async () => { await new Promise((resolve) => setTimeout(resolve, 600)); });
  expect(sockets).toHaveLength(count);
  expect(h.view.container.querySelector("main")!.inert).toBe(true);
  expect(h.view.getByRole("alert").textContent).toMatch(/session.*ended.*reload/i);
  expect(mounts).toHaveLength(1);
});

test.each(["provider", "unacknowledged", "none"])("expired reconnect preserves %s local work as a download", async (pending) => {
  const h = await mount();
  const local = new Doc();
  const recovered = new Doc();
  let blob: Blob | undefined;
  let downloadName = "";
  const createUrl = spyOn(URL, "createObjectURL").mockImplementation((value) => {
    blob = value as Blob;
    return "blob:recovery";
  });
  const revokeUrl = spyOn(URL, "revokeObjectURL").mockImplementation(() => {});
  const click = spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(function (this: HTMLAnchorElement) {
    downloadName = this.download;
  });
  try {
    await act(async () => {
      sockets[0]!.drop(1006);
      if (pending !== "none") local.getText("body").insert(0, "edit made offline");
      serialize = async () => encodeStateAsUpdate(local);
      if (pending === "provider") hasPendingUpdates = () => true;
      if (pending === "unacknowledged") mounts[0]!.onLocalUpdate!();
      expect(publish(encodeStateAsUpdate(local))).toBe(false);
      await new Promise((resolve) => setTimeout(resolve, 300));
      h.endSession();
      sockets[1]!.drop(1006);
    });
    expect(h.view.container.querySelector("main")!.inert).toBe(true);
    expect(mounts).toHaveLength(1);
    expect(createUrl).not.toHaveBeenCalled();
    if (pending === "none") {
      expect(h.view.queryByRole("button", { name: "Download recovered document" })).toBeNull();
      expect(h.view.getByRole("alert").textContent).toMatch(/session.*ended.*reload/i);
      return;
    }
    expect(h.view.getByRole("alert").textContent).toMatch(/download.*before.*reload/i);
    act(() => h.view.getByRole("button", { name: "Download recovered document" }).click());
    expect(downloadName).toMatch(/^file \(recovered .+\)\.docx$/);
    applyUpdate(recovered, new Uint8Array(await blob!.arrayBuffer()));
    expect(recovered.getText("body").toString()).toBe("edit made offline");
    expect(h.copies).toHaveLength(0);
    expect(lifecycle).not.toContain("destroy");
    expect(h.view.getByRole("button", { name: "Download recovered document" })).toBeDefined();
  } finally {
    local.destroy(); recovered.destroy();
    createUrl.mockRestore(); revokeUrl.mockRestore(); click.mockRestore();
  }
});

test.each((["docx", "xlsx", "pptx"] as const).flatMap((format) =>
  [false, true].map((closing) => [format, closing] as const),
))("%s baseline recovery waits for composition and preserves its worker commit after Close=%s", async (format, closing) => {
  const h = await mount(false, format);
  const input = h.view.getByTestId("editor");
  const local = new Doc();
  const recovered = new Doc();
  let release!: () => void;
  const worker = new Promise<void>((resolve) => { release = resolve; });
  let commit = Promise.resolve();
  const flushing = mock(async () => { await commit; });
  const warning = spyOn(console, "error").mockImplementation(() => {});
  flush = flushing;
  serialize = async () => encodeStateAsUpdate(local);
  input.addEventListener("compositionend", () => {
    if (input.dataset.readonly === "true" || h.view.container.querySelector("main")!.inert) return;
    commit = worker.then(() => {
      local.getText("body").insert(0, "漢字");
      mounts[0]!.onLocalUpdate!();
    });
  });
  try {
    await act(async () => {
      input.dispatchEvent(new Event("compositionstart", { bubbles: true }));
      if (closing) void h.loaded.actions.close!();
      sockets[0]!.drop(4409);
    });
    expect(h.view.getByTestId("editor")).toBe(input);
    expect(input.dataset.readonly).toBe("false");
    expect(h.view.container.querySelector("main")!.inert).not.toBe(true);
    expect(flushing).not.toHaveBeenCalled();
    expect(h.copies).toHaveLength(0);
    expect(lifecycle).not.toContain("destroy");
    await act(async () => {
      input.dispatchEvent(new Event("compositionend", { bubbles: true }));
      await new Promise((resolve) => setTimeout(resolve, 60));
    });
    expect(flushing).toHaveBeenCalledTimes(1);
    expect(h.view.container.querySelector("main")!.inert).toBe(true);
    expect(h.copies).toHaveLength(0);
    expect(lifecycle).not.toContain("destroy");
    await act(async () => { release(); await commit; });
    expect(h.copies).toHaveLength(1);
    applyUpdate(recovered, h.copies[0]!);
    expect(recovered.getText("body").toString()).toBe("漢字");
    expect(mounts).toHaveLength(2);
    expect(h.calls.filter((path) => path.endsWith("/save") || path.endsWith("/close"))).toEqual([]);
    expect(h.messages.filter((message) => message.MessageId === "UI_Close")).toEqual([]);
  } finally { release(); await commit; local.destroy(); recovered.destroy(); warning.mockRestore(); }
});

test.each([false, true])("baseline recovery retains unfinished composition after its deadline and Retry with Close=%s", async (closing) => {
  const h = await mount(false, "pptx");
  const input = h.view.getByTestId("editor");
  const local = new Doc();
  const recovered = new Doc();
  const flushing = mock(async () => {});
  const warning = spyOn(console, "error").mockImplementation(() => {});
  flush = flushing;
  serialize = async () => encodeStateAsUpdate(local);
  input.addEventListener("compositionend", () => {
    if (input.dataset.readonly === "true" || h.view.container.querySelector("main")!.inert) return;
    local.getText("body").insert(0, "漢字");
    mounts[0]!.onLocalUpdate!();
  });
  const schedule = globalThis.setTimeout;
  const cancel = globalThis.clearTimeout;
  const deadlines = new Map<ReturnType<typeof setTimeout>, () => void>();
  const timers = spyOn(globalThis, "setTimeout").mockImplementation(((callback: () => void, delay: number) => {
    if (delay < 100 || delay > 10_000) return schedule(callback, delay);
    const timer = schedule(() => {}, delay);
    deadlines.set(timer, callback);
    return timer;
  }) as typeof setTimeout);
  const cancellations = spyOn(globalThis, "clearTimeout").mockImplementation(((timer: ReturnType<typeof setTimeout>) => {
    deadlines.delete(timer);
    cancel(timer);
  }) as typeof clearTimeout);
  try {
    await act(async () => {
      input.dispatchEvent(new Event("compositionstart", { bubbles: true }));
      if (closing) void h.loaded.actions.close!();
      sockets[0]!.drop(4409);
    });
    expect(deadlines.size).toBe(1);
    await act(async () => { for (const deadline of [...deadlines.values()]) deadline(); });
    expect(h.view.getByRole("alert").textContent).toMatch(/composition.*timed out/i);
    expect(h.view.getByTestId("editor")).toBe(input);
    expect(input.dataset.readonly).toBe("false");
    expect(h.view.container.querySelector("main")!.inert).not.toBe(true);
    expect(flushing).not.toHaveBeenCalled();
    expect(h.copies).toHaveLength(0);
    expect(h.calls.filter((path) => path.endsWith("/source"))).toHaveLength(0);
    expect(lifecycle).not.toContain("destroy");
    await act(async () => h.view.getByRole("button", { name: "Retry" }).click());
    expect(input.dataset.readonly).toBe("false");
    expect(h.view.container.querySelector("main")!.inert).not.toBe(true);
    expect(flushing).not.toHaveBeenCalled();
    await act(async () => {
      input.dispatchEvent(new Event("compositionend", { bubbles: true }));
      await new Promise((resolve) => setTimeout(resolve, 60));
    });
    expect(h.copies).toHaveLength(1);
    applyUpdate(recovered, h.copies[0]!);
    expect(recovered.getText("body").toString()).toBe("漢字");
    expect(mounts).toHaveLength(2);
  } finally {
    for (const timer of deadlines.keys()) cancel(timer);
    timers.mockRestore(); cancellations.mockRestore(); warning.mockRestore();
    local.destroy(); recovered.destroy();
  }
});

test.each(["flush", "serialization", "upload"])("a stalled recovery %s times out and can be retried", async (stage) => {
  const h = await mount();
  hasPendingUpdates = () => true;
  const signals: Array<AbortSignal | null | undefined> = [];
  if (stage === "flush") flush = () => new Promise<void>(() => {});
  if (stage === "serialization") serialize = () => new Promise<Uint8Array>(() => {});
  if (stage === "upload") h.setRecoveryRequest((signal) => {
    signals.push(signal);
    return new Promise<Response>(() => {});
  });
  const schedule = globalThis.setTimeout;
  const cancel = globalThis.clearTimeout;
  const deadlines = new Map<ReturnType<typeof setTimeout>, () => void>();
  const timers = spyOn(globalThis, "setTimeout").mockImplementation(((callback: () => void, delay: number) => {
    if (delay < 100 || delay > 60_000) return schedule(callback, delay);
    const timer = schedule(() => {}, delay);
    deadlines.set(timer, callback);
    return timer;
  }) as typeof setTimeout);
  const cancellations = spyOn(globalThis, "clearTimeout").mockImplementation(((timer: ReturnType<typeof setTimeout>) => {
    deadlines.delete(timer);
    cancel(timer);
  }) as typeof clearTimeout);
  try {
    await act(async () => sockets[0]!.drop(4409));
    expect(deadlines.size).toBe(1);
    await expect(h.loaded.actions.save!()).rejects.toThrow(/recovery/i);
    await expect(h.loaded.actions.close!()).rejects.toThrow(/recovery/i);
    await act(async () => { for (const deadline of [...deadlines.values()]) deadline(); });
    expect(h.view.getByRole("alert").textContent).toMatch(/recovery.*timed out/i);
    expect(h.view.container.querySelector("main")!.inert).toBe(true);
    expect(mounts).toHaveLength(1);
    expect(lifecycle).not.toContain("destroy");
    expect(h.calls.filter((path) => path.endsWith("/source"))).toHaveLength(0);
    if (stage === "upload") expect(signals[0]?.aborted).toBe(true);
    flush = async () => {};
    serialize = async () => Uint8Array.of(7);
    h.setRecoveryRequest(async () => Response.json({ copyName: "file (retried).docx" }));
    await act(async () => h.view.getByRole("button", { name: "Retry" }).click());
    expect(mounts).toHaveLength(2);
    expect(h.copies.at(-1)).toEqual(Uint8Array.of(7));
    expect(h.view.getByRole("alert").textContent).toContain("file (retried).docx");
  } finally {
    for (const timer of deadlines.keys()) cancel(timer);
    timers.mockRestore(); cancellations.mockRestore();
  }
});

test("an ended handle during recovery offers the serialized document as a local download", async () => {
  const h = await mount();
  hasPendingUpdates = () => true;
  h.setRecoveryRequest(async () => Response.json({ error: { kind: "unauthorized" } }, { status: 401 }));
  await act(async () => sockets[0]!.drop(4409));
  expect(h.view.getByRole("button", { name: "Download recovered document" })).toBeDefined();
  expect(h.view.container.querySelector("main")!.inert).toBe(true);
  expect(mounts).toHaveLength(1);
  expect(lifecycle).not.toContain("destroy");
  expect(h.view.queryByRole("button", { name: "Retry" })).toBeNull();
});

test("a rejected save detects an ended handle and preserves unacknowledged work", async () => {
  const h = await mount();
  const local = new Doc();
  local.getText("body").insert(0, "unacknowledged edit");
  serialize = async () => encodeStateAsUpdate(local);
  mounts[0]!.onLocalUpdate!();
  const save = spyOn(h.loaded.api, "save").mockImplementation(() =>
    new SessionApi("expired", async () => new Response(null, { status: 401 }))
      .save({ connectionId: crypto.randomUUID(), seq: 1 }));
  const warning = spyOn(console, "error").mockImplementation(() => {});
  try {
    await act(async () => { await expect(h.loaded.actions.save!()).rejects.toThrow("sessionEnded"); });
    expect(h.view.getByRole("button", { name: "Download recovered document" })).toBeDefined();
    expect(h.view.container.querySelector("main")!.inert).toBe(true);
    expect(lifecycle).not.toContain("destroy");
  } finally { local.destroy(); save.mockRestore(); warning.mockRestore(); }
});

test("own Close completes on handle invalidation while the close response is delayed", async () => {
  const h = await mount();
  let invalidate!: () => void;
  const requested = new Promise<void>((resolve) => { invalidate = resolve; });
  h.setCloseRequest(() => { invalidate(); return new Promise<Response>(() => {}); });
  let closing!: Promise<void>;
  await act(async () => { closing = h.loaded.actions.close!(); await requested; });
  const container = h.view.container.querySelector("main")!;
  expect(container.inert).toBe(true);
  await act(async () => { sockets[0]!.drop(4401); await closing; });
  expect(container.inert).toBe(true);
  expect(h.view.queryByTestId("editor")).toBeNull();
  expect(h.messages.filter((message) => message.MessageId === "UI_Close")).toHaveLength(1);
  await act(async () => { await h.loaded.actions.close!(); });
  expect(h.calls.filter((path) => path.endsWith("/save"))).toHaveLength(1);
  expect(h.messages.filter((message) => message.MessageId === "UI_Close")).toHaveLength(1);
});

test.each(["socket", "event"])("%s baseline rejoin uploads pending offline work once before destroying the editor", async (reason) => {
  const h = await mount();
  const local = new Doc();
  local.getText("body").insert(0, "offline edit");
  mounts[0]!.onLocalUpdate!();
  serialize = async () => { lifecycle.push("serialize"); return encodeStateAsUpdate(local); };
  let release!: () => void;
  const gate = new Promise<void>((resolve) => { release = resolve; });
  flush = () => gate;
  await act(async () => {
    if (reason === "socket") sockets[0]!.drop(4409);
    else h.event();
  });
  expect(h.view.getByTestId("editor")).toBeDefined();
  expect(h.view.container.querySelector("main")!.inert).toBe(true);
  expect(lifecycle).not.toContain("destroy");
  await act(async () => { sockets[0]!.drop(4409); release(); });
  expect(h.copies).toHaveLength(1);
  const recovered = new Doc();
  try {
    applyUpdate(recovered, h.copies[0]!);
    expect(recovered.getText("body").toString()).toBe("offline edit");
    expect(lifecycle.indexOf("serialize")).toBeLessThan(lifecycle.indexOf("destroy"));
    expect(mounts).toHaveLength(2);
    expect(h.view.getByRole("alert").textContent).toContain("file (conflict recovered).docx");
  } finally { local.destroy(); recovered.destroy(); }
});

test("baseline rejoin with no pending updates does not upload a copy", async () => {
  const h = await mount();
  await act(async () => sockets[0]!.drop(4409));
  expect(h.copies).toHaveLength(0);
  expect(mounts).toHaveLength(2);
});

test("failed recovery upload preserves the old editor read-only", async () => {
  const h = await mount();
  h.failRecovery();
  hasPendingUpdates = () => true;
  await act(async () => sockets[0]!.drop(4409));
  expect(h.copies).toHaveLength(1);
  expect(mounts).toHaveLength(1);
  expect(lifecycle).not.toContain("destroy");
  expect(h.view.getByTestId("editor")).toBeDefined();
  expect(h.view.container.querySelector("main")!.inert).toBe(true);
  expect(h.view.getByRole("alert").textContent).toMatch(/recovery.*502/i);
  expect(h.calls.filter((path) => path.endsWith("/source"))).toHaveLength(0);
});

test("a sent but unacknowledged edit is recovered even with an empty provider queue", async () => {
  const h = await mount();
  const local = new Doc();
  local.getText("body").insert(0, "sent edit");
  serialize = async () => encodeStateAsUpdate(local);
  acknowledge = false;
  try {
    expect(publish(encodeStateAsUpdate(local))).toBe(true);
    await act(async () => sockets[0]!.drop(4409));
    expect(h.copies).toHaveLength(1);
    expect(mounts).toHaveLength(2);
  } finally { local.destroy(); }
});

test("an unacknowledged initial resync without local edits does not upload a copy", async () => {
  acknowledge = false;
  const h = await mount();
  await act(async () => sockets[0]!.drop(4409));
  expect(h.copies).toHaveLength(0);
  expect(mounts).toHaveLength(2);
});

test("an invalid handle response after the final save completes Close", async () => {
  const h = await mount();
  h.setCloseRequest(async () => new Response(null, { status: 401 }));
  await act(async () => { await h.loaded.actions.close!(); });
  expect(h.calls.filter((path) => path.endsWith("/save"))).toHaveLength(1);
  expect(h.view.queryByTestId("editor")).toBeNull();
  expect(h.messages.filter((message) => message.MessageId === "UI_Close")).toHaveLength(1);
});

const flushEvents = () => new Promise((resolve) => setTimeout(resolve, 60));

test("a structural edit waits for local edits to reach the server and reopens on the new sheet", async () => {
  const h = await mount(false, "xlsx");
  const bodies: unknown[] = [];
  h.setStructureRequest(async (body) => {
    bodies.push(body);
    h.send("rejoinRequired", { reason: "structure" });
    return Response.json({ applied: true });
  });
  hasPendingUpdates = () => true;
  const ops = [{ type: "addSheet", index: 1, name: "New" }] as const;
  let edit!: Promise<void>;
  await act(async () => { edit = mounts[0]!.onStructuralEdit!(ops); await flushEvents(); });
  expect(bodies).toEqual([]);
  expect(h.view.container.querySelector("main")!.inert).toBe(true);
  hasPendingUpdates = () => false;
  await act(async () => { await edit; await flushEvents(); });
  expect(bodies).toEqual([{ baselineGeneration: 1, ops: [...ops] }]);
  expect(mounts).toHaveLength(2);
  expect(mounts[1]!.workbookPosition!.current).toMatchObject({ sheet: "New", index: 1 });
  expect(h.copies).toHaveLength(0);
});

test("a refused structural edit gives the editor back with the reason", async () => {
  const h = await mount(false, "xlsx");
  const position = { sheet: "Data", index: 0, selection: { anchor: { row: 1, col: 1 }, focus: { row: 1, col: 1 } } };
  mounts[0]!.workbookPosition!.current = position;
  for (const [failure, message] of [
    [{ kind: "othersBusy" }, /another person is typing/i],
    [{ kind: "editRefused", message: "Table Amounts would break." }, /Table Amounts would break/],
  ] as const) {
    h.setStructureRequest(async () => Response.json({ error: failure }, { status: 409 }));
    let refused: unknown;
    await act(async () => {
      refused = await mounts[0]!.onStructuralEdit!([{ type: "addSheet", index: 1, name: "New" }]).catch((error) => error);
    });
    expect(String(refused)).toMatch(message);
    expect(h.view.container.querySelector("main")!.inert).toBe(false);
    expect(mounts[0]!.workbookPosition!.current).toBe(position);
  }
  expect(mounts).toHaveLength(1);
});

test("another person's structural edit is announced ready only after local input is sent", async () => {
  const h = await mount(false, "xlsx");
  let flushed!: () => void;
  flush = () => new Promise((resolve) => { flushed = resolve; });
  await act(async () => { h.send("structurePending", { own: false, attempt: 1 }); await flushEvents(); });
  expect(h.calls.filter((path) => path.endsWith("/structure-ready"))).toHaveLength(0);
  await act(async () => { flushed(); await flushEvents(); });
  expect(h.calls.filter((path) => path.endsWith("/structure-ready"))).toHaveLength(1);
  expect(h.view.container.querySelector("main")!.inert).toBe(true);
  await act(async () => { h.send("structureEnded", {}); await flushEvents(); });
  expect(h.view.container.querySelector("main")!.inert).toBe(false);
});

test("Close leaves a document that is still loading without saving it", async () => {
  whenReady = () => new Promise(() => {});
  flush = () => new Promise(() => {});
  const h = await mount(false, "xlsx");
  await act(async () => { await h.loaded.actions.close!(); });
  expect(h.calls.some((path) => path.endsWith("/save"))).toBe(false);
  expect(h.calls.filter((path) => path.endsWith("/close"))).toHaveLength(1);
  expect(h.view.getByRole("status").textContent).toBe("Document closed.");
});

test("Close leaves an editor that stopped, unless the server misses edits", async () => {
  for (const received of [true, false]) {
    const h = await mount(false, "xlsx");
    flush = async () => { throw new Error("stopped"); };
    acknowledge = received;
    await act(async () => {
      mounts.at(-1)!.onChange();
      mounts.at(-1)!.onLocalUpdate!();
      publish(Uint8Array.of(0, 0));
      mounts.at(-1)!.onError(Object.assign(new Error("stopped"), { code: "worker-session-failed" }));
      await flushEvents();
    });
    await act(async () => { await h.loaded.actions.close!().catch(() => {}); });
    expect(h.calls.filter((path) => path.endsWith("/close"))).toHaveLength(received ? 1 : 0);
    expect(h.view.queryByText("Document closed.") !== null).toBe(received);
    h.view.unmount();
  }
});

test("Close first warns when an editor stopped after input it may not have turned into an edit", async () => {
  const h = await mount(false, "xlsx");
  const main = h.view.container.querySelector("main")!;
  const stop = () => act(async () => { mounts[0]!.onError(Object.assign(new Error("stopped"), { code: "worker-session-failed" })); await flushEvents(); });
  main.dispatchEvent(new KeyboardEvent("keydown", { key: "a", bubbles: true }));
  await stop();
  await act(async () => { await expect(h.loaded.actions.close!()).rejects.toThrow("inputMayBeLost"); });
  expect(h.view.getByRole("alert").textContent).toMatch(/typed last may not be saved/);
  expect(h.calls.some((path) => path.endsWith("/close"))).toBe(false);
  await act(async () => { await h.loaded.actions.close!(); });
  expect(h.calls.filter((path) => path.endsWith("/close"))).toHaveLength(1);
});

test("Close does not warn about input that a save has sent", async () => {
  const h = await mount(false, "xlsx");
  h.view.container.querySelector("main")!.dispatchEvent(new KeyboardEvent("keydown", { key: "a", bubbles: true }));
  await act(async () => { await h.loaded.actions.save!(); });
  await act(async () => { mounts[0]!.onError(Object.assign(new Error("stopped"), { code: "worker-session-failed" })); await flushEvents(); });
  await act(async () => { await h.loaded.actions.close!(); });
  expect(h.calls.filter((path) => path.endsWith("/close"))).toHaveLength(1);
});

test("an edit made after the server had everything is kept as a copy", async () => {
  const h = await mount(false, "xlsx");
  await act(async () => { h.send("structurePending", { own: false, attempt: 1, ops: [{ type: "insertRows", sheet: 0, at: 0, count: 1 }] }); await flushEvents(); });
  expect(h.calls.filter((path) => path.endsWith("/structure-ready"))).toHaveLength(1);
  await act(async () => { mounts[0]!.onLocalUpdate!(); publish(Uint8Array.of(0, 0)); await flushEvents(); });
  await act(async () => { h.send("rejoinRequired", { reason: "structure" }); await flushEvents(); });
  expect(h.copies).toHaveLength(1);
  expect(mounts).toHaveLength(2);
});

test("a reconnection ends the wait for someone else's structural edit", async () => {
  const h = await mount(false, "xlsx");
  const main = h.view.container.querySelector("main")!;
  const cell = { row: 4, col: 0 };
  mounts[0]!.workbookPosition!.current = { sheet: "Data", index: 0, selection: { anchor: cell, focus: cell } };
  await act(async () => { h.send("structurePending", { own: false, attempt: 1, ops: [{ type: "insertRows", sheet: 0, at: 0, count: 1 }] }); await flushEvents(); });
  expect(main.inert).toBe(true);
  await act(async () => { h.snapshotEvent(true, null); await flushEvents(); });
  expect(main.inert).toBe(false);
  // The next one's announcement was missed as well: the kept position is not moved by the wrong edit.
  await act(async () => { h.send("rejoinRequired", { reason: "structure" }); await flushEvents(); });
  expect(mounts[1]!.workbookPosition!.current!.selection.focus).toEqual(cell);
});

test("a structural edit refused because the workbook was reopened says so on the new page", async () => {
  const h = await mount(false, "xlsx");
  h.setStructureRequest(async () => {
    h.send("rejoinRequired", { reason: "sourceChanged" });
    await flushEvents();
    return Response.json({ error: { kind: "stale" } }, { status: 409 });
  });
  act(() => mounts[0]!.onChange());
  await act(async () => {
    await mounts[0]!.onStructuralEdit!([{ type: "addSheet", index: 1, name: "New" }]).catch(() => {});
    await flushEvents();
  });
  expect(mounts).toHaveLength(2);
  expect(h.messages.filter((message) => message.MessageId === "Doc_ModifiedStatus").map((message) => message.Values.Modified)).toEqual([true, false]);
  expect(h.copies).toHaveLength(0);
  expect(h.view.getByRole("alert").textContent).toMatch(/has just changed/);
});

test("Close works once the edits a failed recovery kept are downloaded", async () => {
  const h = await mount(false, "xlsx");
  const click = spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(() => {});
  try {
    h.failRecovery();
    act(() => mounts[0]!.onLocalUpdate!());
    await act(async () => { h.send("rejoinRequired", { reason: "sourceChanged" }); await flushEvents(); });
    await expect(h.loaded.actions.close!()).rejects.toThrow(/recovery/i);
    await act(async () => h.view.getByRole("button", { name: "Download recovered document" }).click());
    await act(async () => { await h.loaded.actions.close!(); });
    expect(h.view.getByRole("status").textContent).toBe("Document closed.");
  } finally {
    click.mockRestore();
  }
});

test("a retried recovery reopens the document once the edits are downloaded", async () => {
  const h = await mount(false, "xlsx");
  const click = spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(() => {});
  try {
    h.failRecovery();
    act(() => mounts[0]!.onLocalUpdate!());
    await act(async () => { h.send("rejoinRequired", { reason: "sourceChanged" }); await flushEvents(); });
    await act(async () => h.view.getByRole("button", { name: "Download recovered document" }).click());
    await act(async () => { h.view.getByRole("button", { name: "Retry" }).click(); await flushEvents(); });
    expect(h.copies).toHaveLength(1);
    expect(mounts).toHaveLength(2);
  } finally {
    click.mockRestore();
  }
});

test("a rejoin offers the edits the file cannot take", async () => {
  serialize = async () => Uint8Array.of(5);
  const h = await mount(false, "xlsx", { unsavedAfterRejoin: true });
  await act(async () => { h.send("rejoinRequired", { reason: "sourceChanged" }); await flushEvents(); });
  await act(flushEvents);
  expect(mounts).toHaveLength(2);
  expect(h.view.getByRole("alert").textContent).toMatch(/another application/);
});

test("a file that did not open shows why, with a Close button", async () => {
  const { FailurePage } = await import("./failure");
  const messages: string[] = [];
  const bridge = new PostMessageBridge({
    parent: { postMessage(message) { messages.push(JSON.parse(message).MessageId); } },
    addEventListener() {}, removeEventListener() {},
  }, "https://host.example", { onSave: async () => {}, onClose() {}, onBlurFocus() {}, onGrabFocus() {}, onGetViews: () => [] });
  const view = render(<FailurePage bridge={bridge} message="Too large." config={{ fileName: "book.xlsx", locale: "fr", postMessageOrigin: "", closeUrl: "" }} />);
  expect(view.getByRole("alert").textContent).toBe("Too large.");
  expect(view.container.textContent).toContain("book.xlsx");
  view.getByRole("button", { name: "Fermer" }).click();
  expect(messages).toEqual(["UI_Close"]);
});

test("a page that failed after joining leaves the session before it closes", async () => {
  const h = await mount(false, "xlsx");
  h.failSource();
  await act(async () => { h.send("rejoinRequired", { reason: "sourceChanged" }); await flushEvents(); });
  await act(flushEvents);
  expect(h.view.getByRole("alert").textContent).toContain("503");
  let left!: () => void;
  h.setCloseRequest(() => new Promise((resolve) => { left = () => resolve(Response.json({ closed: true })); }));
  const uiClose = () => h.messages.filter((message) => message.MessageId === "UI_Close").length;
  await act(async () => { h.view.getByRole("button", { name: "Close" }).click(); await flushEvents(); });
  expect(h.calls.filter((path) => path.endsWith("/close"))).toHaveLength(1);
  expect(uiClose()).toBe(0);
  await act(async () => { left(); await flushEvents(); });
  expect(uiClose()).toBe(1);
  await act(async () => { await h.loaded.actions.close!(); });
  expect(h.calls.filter((path) => path.endsWith("/close"))).toHaveLength(1);
  expect(uiClose()).toBe(2);
});

test("a file taken by another application offers the edits as a download once, and then closes", async () => {
  const h = await mount(false, "xlsx");
  const serialized = mock(async () => Uint8Array.of(5));
  serialize = serialized;
  const click = spyOn(HTMLAnchorElement.prototype, "click").mockImplementation(() => {});
  try {
    act(() => mounts[0]!.onLocalUpdate!());
    await act(async () => { h.saveFailedEvent(); await flushEvents(); });
    expect(h.view.queryByRole("button", { name: "Download recovered document" })).toBeNull();
    await act(async () => { h.send("viewOnly", { reason: "externalChange" }); h.saveFailedEvent(); await flushEvents(); });
    await act(async () => { h.saveFailedEvent(); await flushEvents(); });
    expect(serialized).toHaveBeenCalledTimes(1);
    expect(h.view.getByRole("alert").textContent).toMatch(/another application/);
    await act(async () => h.view.getByRole("button", { name: "Download recovered document" }).click());
    expect(click).toHaveBeenCalledTimes(1);
    expect(h.calls.some((path) => path.endsWith("/close"))).toBe(false);
    await act(async () => { await h.loaded.actions.close!(); });
    expect(serialized).toHaveBeenCalledTimes(1);
    expect(h.closeBodies).toEqual([{ downloaded: { stateVector: "Bw==", deletions: "CA==" } }]);
  } finally {
    click.mockRestore();
  }
});

test("a session left with edits its file cannot take offers them on opening", async () => {
  serialize = async () => Uint8Array.of(5);
  const h = await mount(false, "xlsx", { canWrite: false, unsavedEdits: true, snapshot: { canWrite: false, viewOnlyReason: "externalChange" } });
  await act(flushEvents);
  expect(h.view.getByRole("alert").textContent).toMatch(/another application/);
  await act(async () => { await h.loaded.actions.close!(); });
  expect(h.closeBodies).toEqual([null]);
});

test("another person's structural edit waits for a typing pause, then moves the kept position", async () => {
  const h = await mount(false, "xlsx");
  const main = h.view.container.querySelector("main")!;
  const cell = { row: 11, col: 0 };
  mounts[0]!.workbookPosition!.current = { sheet: "Data", index: 0, selection: { anchor: cell, focus: cell } };
  const ready = () => h.calls.filter((path) => path.endsWith("/structure-ready")).length;
  let now = 10_000;
  const clock = spyOn(performance, "now").mockImplementation(() => now);
  const timers: Array<() => void> = [];
  const timeout = globalThis.setTimeout;
  const timer = spyOn(globalThis, "setTimeout").mockImplementation(((run: () => void, ms?: number) =>
    ms !== undefined && ms > 1000 && ms <= 1500 ? timers.push(run) : timeout(run, ms)) as typeof setTimeout);
  try {
    const ops = [{ type: "insertRows", sheet: 0, at: 2, count: 1 }];
    const press = () => main.dispatchEvent(new KeyboardEvent("keydown", { key: "a", bubbles: true }));
    press();
    await act(async () => { h.send("structurePending", { own: false, attempt: 1, ops }); await flushEvents(); });
    now += 1400;
    press();
    now += 100;
    await act(async () => { timers.shift()!(); await flushEvents(); });
    expect(ready()).toBe(0);
    expect(main.inert).toBe(false);

    await act(async () => { h.send("structureEnded", {}); await flushEvents(); });
    now += 1400;
    await act(async () => { timers.shift()!(); await flushEvents(); });
    expect(ready()).toBe(0);
    expect(main.inert).toBe(false);

    await act(async () => { h.send("structurePending", { own: false, attempt: 1, ops }); await flushEvents(); });
    expect(ready()).toBe(1);
    expect(main.inert).toBe(true);
    await act(async () => { h.send("rejoinRequired", { reason: "structure" }); await flushEvents(); });
    expect(mounts).toHaveLength(2);
    expect(mounts[1]!.workbookPosition!.current!.selection.focus).toEqual({ row: 12, col: 0 });
  } finally {
    clock.mockRestore();
    timer.mockRestore();
  }
});

test("host messages during deferred boot receive normal replies through the window listener", async () => {
  const previousRoot = document.getElementById("root");
  const element = document.createElement("script");
  element.id = "wopi-config";
  element.textContent = JSON.stringify({ sessionHandle: "boot-handle", format: "docx", fileName: "file.docx",
    postMessageOrigin: "https://host.example", userFriendlyName: "Peer" });
  document.body.appendChild(element);
  let release!: (value: { bytes: Uint8Array; baselineGeneration: number }) => void;
  const source = spyOn(SessionApi.prototype, "source").mockImplementation(() => new Promise((resolve) => { release = resolve; }));
  const join = spyOn(SessionApi.prototype, "join").mockResolvedValue({ format: "docx", initialUpdate: Uint8Array.of(0), baselineGeneration: 1, canWrite: true, unsavedEdits: false });
  const root = { render: mock(() => {}), unmount() {} };
  const createRoot = spyOn(ReactDOMClient, "createRoot").mockReturnValue(root);
  const send = (MessageId: string, Values = {}) => window.dispatchEvent(new MessageEvent("message", {
    origin: "https://host.example", data: JSON.stringify({ MessageId, Values }),
  }));
  const messages: Array<{ MessageId: string; Values: unknown }> = [];
  const post = spyOn(window.parent, "postMessage").mockImplementation((data: unknown) => {
    const message = JSON.parse(String(data));
    messages.push(message);
    if (message.Values.Status === "Frame_Ready") {
      send("Action_Save", { Notify: true });
      send("Get_Views");
    }
  });
  let bridge: PostMessageBridge | undefined;
  const frameReady = PostMessageBridge.prototype.frameReady;
  const ready = spyOn(PostMessageBridge.prototype, "frameReady").mockImplementation(function (this: PostMessageBridge) {
    bridge = this;
    frameReady.call(this);
  });
  try {
    await act(async () => { await import("./main"); });
    expect(source).toHaveBeenCalledTimes(1);
    expect(root.render).not.toHaveBeenCalled();
    send("Action_Save", { Notify: true });
    send("Get_Views");
    await Promise.resolve();
    expect(messages.filter((message) => message.MessageId === "Action_Save_Resp")).toEqual([
      expect.objectContaining({ Values: { success: false, result: "editorNotReady" } }),
      expect.objectContaining({ Values: { success: false, result: "editorNotReady" } }),
    ]);
    expect(messages.filter((message) => message.MessageId === "Get_Views_Resp")).toEqual([
      expect.objectContaining({ Values: [{ ViewId: 0, UserName: "Peer" }] }),
      expect.objectContaining({ Values: [{ ViewId: 0, UserName: "Peer" }] }),
    ]);
  } finally {
    release?.({ bytes: Uint8Array.of(2), baselineGeneration: 1 });
    await act(async () => { await new Promise((resolve) => setTimeout(resolve, 0)); });
    bridge?.dispose(); element.remove();
    if (!previousRoot) document.getElementById("root")?.remove();
    source.mockRestore(); join.mockRestore(); createRoot.mockRestore(); post.mockRestore(); ready.mockRestore();
  }
});
