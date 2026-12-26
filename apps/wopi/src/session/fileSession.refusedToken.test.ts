import { beforeAll, describe, expect, test } from "bun:test";
import { initEngines } from "../replica/engines";
import { openFreshClient, openTestClient, sourceBytes, type TestClient } from "../../test/replica/clients";
import { addToken, makeHarness, SRC, type Harness } from "../../test/session/harness";
import { AUTOSAVE_DEBOUNCE_MS, HOLD_FLUSH_MS, LOCK_REFRESH_MS, type FileSession } from "./fileSession";

beforeAll(async () => {
  await initEngines();
}, 30_000);

let clientId = 97000;

/** Answers the calls that `refuses` picks with that status. */
function refuse(h: Harness, refuses: (request: Request, token: string | null) => number | false): void {
  const answer = h.host.fetch.bind(h.host);
  h.host.fetch = async (request: Request) => {
    const status = refuses(request, new URL(request.url).searchParams.get("access_token"));
    return status ? new Response(null, { status }) : answer(request);
  };
}

const overrideOf = (request: Request) => request.headers.get("X-WOPI-Override");

/** A host that answers every call of a listed token with that status. */
function refusingHost(statuses: Record<string, number>): Harness {
  const h = makeHarness({ reconnectGraceMs: 0 });
  for (const token of ["tok-a", "tok-b", "tok-c"]) addToken(h, token, `user-${token.at(-1)}`);
  refuse(h, (_request, token) => statuses[token ?? ""] ?? false);
  return h;
}

const joinEditor = (h: Harness, token: string, accessTokenTtl = 0) =>
  h.registry.join({ wopiSrc: SRC, accessToken: token, accessTokenTtl, mode: "edit" });

async function typist(session: FileSession, joined: Awaited<ReturnType<typeof joinEditor>>) {
  const client: TestClient = await openTestClient(joined.joinPayload, sourceBytes("xlsx"), (clientId += 11));
  let slot = 0;
  return {
    type(marker: string) {
      client.edit(marker, slot++);
      expect(session.applyUpdate(joined.user.id, client.encodeStateAsUpdate(session.replica!.encodeStateVector())).accepted).toBe(true);
    },
    destroy: () => client.destroy(),
  };
}

async function saved(h: Harness, marker: string): Promise<boolean> {
  const fresh = await openFreshClient("xlsx", h.host.files.get("file1")!.bytes, (clientId += 11));
  try {
    return fresh.contains(marker);
  } finally {
    fresh.destroy();
  }
}

const putTokens = (h: Harness) => h.callsFor("PUT").map((call) => call.token);

describe("a token the host refuses", () => {
  for (const status of [401, 403, 404]) {
    test(`with ${status} on a save makes the next writer save at once, and ends only that user`, async () => {
      const statuses: Record<string, number> = {};
      const h = refusingHost(statuses);
      const a = await joinEditor(h, "tok-a");
      const b = await joinEditor(h, "tok-b");
      const { session } = a;
      const out: string[] = [];
      const failed: string[] = [];
      session.on("userInvalidated", ({ userId }) => out.push(userId));
      session.on("saveFailed", ({ kind }) => failed.push(kind));
      const typing = await typist(session, b);
      try {
        typing.type("taken-over ");
        statuses["tok-a"] = status;
        await h.clock.advance(AUTOSAVE_DEBOUNCE_MS);
        expect(putTokens(h)).toEqual(["tok-a", "tok-b"]);
        expect(await saved(h, "taken-over")).toBe(true);
        expect(failed).toEqual([]);
        expect(out).toEqual([a.user.id]);
        expect(session.leader?.id).toBe(b.user.id);
        typing.type("goes-on ");
        await h.clock.advance(AUTOSAVE_DEBOUNCE_MS);
        expect(putTokens(h)).toEqual(["tok-a", "tok-b", "tok-b"]);
        expect(await saved(h, "goes-on")).toBe(true);
      } finally {
        typing.destroy();
        session.abandon();
      }
    });
  }

  test("does not end anybody when every writer is refused, and uploads once per try", async () => {
    const statuses: Record<string, number> = {};
    const h = refusingHost(statuses);
    const joined = [await joinEditor(h, "tok-a"), await joinEditor(h, "tok-b"), await joinEditor(h, "tok-c")];
    const a = joined[0]!;
    const { session } = a;
    const autosave = async () => {
      for (const { user } of joined) session.heartbeat(user.id);
      await h.clock.advance(AUTOSAVE_DEBOUNCE_MS);
    };
    const out: string[] = [];
    const failed: string[] = [];
    session.on("userInvalidated", ({ userId }) => out.push(userId));
    session.on("saveFailed", ({ kind }) => failed.push(kind));
    const typing = await typist(session, a);
    try {
      typing.type("kept ");
      for (const token of ["tok-a", "tok-b", "tok-c"]) statuses[token] = 404;
      await autosave();
      await autosave();
      expect(putTokens(h)).toEqual(["tok-a", "tok-a"]);
      expect(failed).toEqual(["refused", "refused"]);
      expect(out).toEqual([]);
      expect(session.dirty).toBe(true);
      for (const token of Object.keys(statuses)) delete statuses[token];
      await autosave();
      expect(await saved(h, "kept")).toBe(true);
      expect(out).toEqual([]);
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  for (const [info, uploads] of [["read only", 1], ["writable", 3]] as const) {
    test(`uploads a refused save ${uploads} times per try while the host calls the file ${info}`, async () => {
      const h = refusingHost({});
      const tokens = ["tok-a", "tok-b", "tok-c", "tok-d", "tok-e"];
      for (const token of tokens) addToken(h, token, `user-${token.at(-1)}`);
      const joined: Array<Awaited<ReturnType<typeof joinEditor>>> = [];
      for (const token of tokens) joined.push(await joinEditor(h, token));
      const { session } = joined[0]!;
      refuse(h, (request) => overrideOf(request) === "PUT" && 403);
      if (info === "read only") for (const token of tokens) addToken(h, token, `user-${token.at(-1)}`, { canWrite: false });
      const typing = await typist(session, joined[0]!);
      try {
        typing.type("kept ");
        expect((await session.requestSave(joined[0]!.user.id)).saved).toBe(false);
        expect(putTokens(h)).toEqual(tokens.slice(0, uploads));
        expect(joined.every(({ user }) => session.isUserTokenValid(user.id))).toBe(true);
      } finally {
        typing.destroy();
        session.abandon();
      }
    });
  }

  for (const status of [401, 403]) {
    test(`with ${status} counts once for a user who has the file open five times`, async () => {
      const statuses: Record<string, number> = {};
      const h = refusingHost(statuses);
      const { session } = await joinEditor(h, "tok-a");
      for (let again = 0; again < 4; again++) await joinEditor(h, "tok-a");
      const b = await joinEditor(h, "tok-b");
      const typing = await typist(session, b);
      try {
        typing.type("one-user ");
        statuses["tok-a"] = status;
        await h.clock.advance(AUTOSAVE_DEBOUNCE_MS);
        expect(putTokens(h)).toEqual(["tok-a", "tok-b"]);
        expect(await saved(h, "one-user")).toBe(true);
      } finally {
        typing.destroy();
        session.abandon();
      }
    });
  }

  test("with 401 for all writers but the last still saves at once", async () => {
    const statuses: Record<string, number> = {};
    const h = refusingHost(statuses);
    const tokens = ["tok-a", "tok-b", "tok-c", "tok-d", "tok-e", "tok-f", "tok-g", "tok-h"];
    for (const token of tokens) addToken(h, token, `user-${token.at(-1)}`);
    const joined: Array<Awaited<ReturnType<typeof joinEditor>>> = [];
    for (const token of tokens) joined.push(await joinEditor(h, token));
    const { session } = joined[0]!;
    const typing = await typist(session, joined.at(-1)!);
    try {
      typing.type("last-writer ");
      for (const token of tokens.slice(0, -1)) statuses[token] = 401;
      await h.clock.advance(AUTOSAVE_DEBOUNCE_MS);
      expect(putTokens(h).at(-1)).toBe("tok-h");
      expect(await saved(h, "last-writer")).toBe(true);
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  test("comes last in the next try, so that every editor's access is tried", async () => {
    const h = refusingHost({});
    const tokens = ["tok-a", "tok-b", "tok-c", "tok-d", "tok-e", "tok-f", "tok-g", "tok-h"];
    for (const token of tokens) addToken(h, token, `user-${token.at(-1)}`);
    const joined: Array<Awaited<ReturnType<typeof joinEditor>>> = [];
    for (const token of tokens) joined.push(await joinEditor(h, token));
    const { session } = joined[0]!;
    let writable = true;
    refuse(h, (request, token) => token !== "tok-h" && (!writable || overrideOf(request) === "PUT") && 404);
    const typing = await typist(session, joined[0]!);
    const save = async () => {
      const before = h.calls.length;
      const { saved: stored } = await session.requestSave(joined[0]!.user.id);
      return { stored, calls: h.calls.slice(before) };
    };
    try {
      typing.type("kept ");
      writable = false;
      const first = await save();
      expect(first.stored).toBe(false);
      // The first one also asks whether the file changed.
      expect(first.calls.map((call) => call.token)).toEqual(["tok-a", ...tokens.slice(0, 5)]);
      writable = true;
      let tries = 0;
      do tries += 1; while (tries < 4 && !(await save()).stored);
      expect(tries).toBe(2);
      expect(await saved(h, "kept")).toBe(true);
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  test("comes last with every handle when the host calls the file read only for this user", async () => {
    const h = refusingHost({});
    const readers = ["tok-b", "tok-c", "tok-d", "tok-e"];
    for (const token of [...readers, "tok-f"]) addToken(h, token, `user-${token.at(-1)}`);
    const a = await joinEditor(h, "tok-a");
    const { session } = a;
    for (const token of [...readers, ...readers, "tok-f"]) await joinEditor(h, token);
    refuse(h, (request, token) => overrideOf(request) === "PUT" && token !== "tok-f" && 403);
    for (const token of readers) addToken(h, token, `user-${token.at(-1)}`, { canWrite: false });
    const typing = await typist(session, a);
    try {
      typing.type("kept ");
      expect((await session.requestSave(a.user.id)).saved).toBe(false);
      expect((await session.requestSave(a.user.id)).saved).toBe(true);
      expect(putTokens(h).at(-1)).toBe("tok-f");
      expect(await saved(h, "kept")).toBe(true);
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  test("on a lock refresh hands the lock to the next writer and puts nobody out", async () => {
    const statuses: Record<string, number> = {};
    const h = refusingHost(statuses);
    const a = await joinEditor(h, "tok-a");
    const b = await joinEditor(h, "tok-b");
    const { session } = a;
    try {
      for (let at = 0; at < LOCK_REFRESH_MS; at += AUTOSAVE_DEBOUNCE_MS) {
        if (at + AUTOSAVE_DEBOUNCE_MS >= LOCK_REFRESH_MS) statuses["tok-a"] = 403;
        session.heartbeat(a.user.id);
        session.heartbeat(b.user.id);
        await h.clock.advance(AUTOSAVE_DEBOUNCE_MS);
      }
      expect(h.callsFor("REFRESH_LOCK").map((call) => call.token).slice(0, 2)).toEqual(["tok-a", "tok-b"]);
      expect(session.lockHeld).toBe(true);
      expect(session.isUserTokenValid(a.user.id)).toBe(true);
    } finally {
      session.abandon();
    }
  });

  test("a server error does not use another writer's token", async () => {
    const statuses: Record<string, number> = {};
    const h = refusingHost(statuses);
    const a = await joinEditor(h, "tok-a");
    await joinEditor(h, "tok-b");
    const typing = await typist(a.session, a);
    try {
      typing.type("waits ");
      statuses["tok-a"] = 503;
      expect((await a.session.requestSave(a.user.id)).saved).toBe(false);
      expect(putTokens(h)).toEqual(["tok-a"]);
      expect(a.session.isUserTokenValid(a.user.id)).toBe(true);
    } finally {
      typing.destroy();
      a.session.abandon();
    }
  });
});

describe("the token of a user who left", () => {
  test("still saves what was open at that moment, and is not used afterwards", async () => {
    const statuses: Record<string, number> = {};
    const h = refusingHost(statuses);
    const a = await joinEditor(h, "tok-a");
    const b = await joinEditor(h, "tok-b");
    const { session } = a;
    const typing = await typist(session, a);
    try {
      typing.type("before-leaving ");
      await session.leave(b.user.id);
      statuses["tok-a"] = 404;
      await session.leave(a.user.id);
      expect(putTokens(h)).toEqual(["tok-a", "tok-b"]);
      expect(await saved(h, "before-leaving")).toBe(true);
      expect(h.callsFor("UNLOCK").map((call) => call.token)).toEqual(["tok-b"]);
      expect(session.state).toBe("closed");
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  for (const status of [403, 404]) test(`is not used while an editor is there whom the host refuses with ${status}, only when nobody is there any more`, async () => {
    const h = refusingHost({});
    const a = await joinEditor(h, "tok-a");
    const b = await joinEditor(h, "tok-b");
    const { session } = a;
    refuse(h, (request, token) => overrideOf(request) === "PUT" && token === "tok-b" && status);
    const typing = await typist(session, a);
    try {
      typing.type("kept ");
      await session.leave(a.user.id);
      for (let i = 0; i < 3; i++) {
        session.heartbeat(b.user.id);
        await h.clock.advance(AUTOSAVE_DEBOUNCE_MS);
      }
      expect((await session.requestSave(b.user.id)).saved).toBe(false);
      expect(new Set(putTokens(h))).toEqual(new Set(["tok-b"]));
      await session.leave(b.user.id);
      expect(putTokens(h).at(-1)).toBe("tok-a");
      expect(await saved(h, "kept")).toBe(true);
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  test("comes after a 401 behind that of every editor who is there", async () => {
    const statuses: Record<string, number> = {};
    const h = refusingHost(statuses);
    const a = await joinEditor(h, "tok-a");
    const b = await joinEditor(h, "tok-b");
    const c = await joinEditor(h, "tok-c");
    const { session } = a;
    const typing = await typist(session, a);
    try {
      typing.type("kept ");
      await session.leave(b.user.id);
      statuses["tok-a"] = statuses["tok-c"] = 403;
      expect((await session.requestSave(c.user.id)).saved).toBe(false);
      delete statuses["tok-c"];
      statuses["tok-a"] = 401;
      expect((await session.requestSave(a.user.id)).saved).toBe(true);
      expect(putTokens(h)).toEqual(["tok-c", "tok-a", "tok-c"]);
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  test("is not used after a 401 when the host refuses the next editor with 403", async () => {
    const h = refusingHost({});
    const a = await joinEditor(h, "tok-a");
    const b = await joinEditor(h, "tok-b");
    await joinEditor(h, "tok-c");
    const { session } = a;
    refuse(h, (request, token) => overrideOf(request) === "PUT" && (token === "tok-a" ? 401 : token === "tok-c" && 403));
    const typing = await typist(session, a);
    try {
      typing.type("kept ");
      await session.leave(b.user.id);
      expect((await session.requestSave(a.user.id)).saved).toBe(false);
      expect(putTokens(h)).toEqual(["tok-a", "tok-c"]);
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  test("is kept when the host refuses it once while another editor is there", async () => {
    const h = refusingHost({});
    const a = await joinEditor(h, "tok-a");
    const b = await joinEditor(h, "tok-b");
    const c = await joinEditor(h, "tok-c");
    const { session } = a;
    let refused = true;
    refuse(h, (request, token) => overrideOf(request) === "PUT" && (token === "tok-a" ? 401 : refused && 403));
    addToken(h, "tok-c", "user-c", { canWrite: false });
    const typing = await typist(session, a);
    try {
      typing.type("kept ");
      await session.leave(b.user.id);
      expect((await session.requestSave(a.user.id)).saved).toBe(false);
      expect(putTokens(h)).toEqual(["tok-a", "tok-b"]);
      await session.leave(c.user.id);
      expect(session.awaitingFlushToken).toBe(true);
      refused = false;
      await h.clock.advance(AUTOSAVE_DEBOUNCE_MS);
      expect(await saved(h, "kept")).toBe(true);
      expect(putTokens(h).at(-1)).toBe("tok-b");
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  for (const back of [true, false]) test(`is kept when another editor ${back ? "comes back" : "is still there"}, is refused too and leaves`, async () => {
    const h = refusingHost({});
    const a = await joinEditor(h, "tok-a");
    let b = await joinEditor(h, "tok-b");
    const { session } = a;
    const refused = new Set(["tok-a", "tok-b"]);
    refuse(h, (request, token) => overrideOf(request) === "PUT" && refused.has(token ?? "") && 403);
    const typing = await typist(session, a);
    try {
      if (back) await session.leave(b.user.id);
      typing.type("kept ");
      await session.leave(a.user.id);
      expect(session.awaitingFlushToken).toBe(back);
      if (back) b = await joinEditor(h, "tok-b");
      else await h.clock.advance(AUTOSAVE_DEBOUNCE_MS);
      expect(session.awaitingFlushToken).toBe(false);
      await session.leave(b.user.id);
      expect(session.awaitingFlushToken).toBe(true);
      refused.delete("tok-a");
      await h.clock.advance(AUTOSAVE_DEBOUNCE_MS);
      expect(await saved(h, "kept")).toBe(true);
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  test("also unlocks the file when the last editor's token has died", async () => {
    const statuses: Record<string, number> = {};
    const h = refusingHost(statuses);
    const a = await joinEditor(h, "tok-a");
    const b = await joinEditor(h, "tok-b");
    const { session } = a;
    const typing = await typist(session, a);
    try {
      typing.type("before ");
      await session.leave(b.user.id);
      statuses["tok-a"] = 401;
      expect((await session.requestSave(a.user.id)).saved).toBe(true);
      await h.clock.flush();
      expect(h.callsFor("UNLOCK").map((call) => call.token)).toEqual(["tok-b"]);
      expect(h.host.files.get("file1")!.lock).toBeNull();
      expect(session.state).toBe("closed");
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  test("also unlocks the file when the editor who leaves last may not", async () => {
    const statuses: Record<string, number> = {};
    const h = refusingHost(statuses);
    const a = await joinEditor(h, "tok-a");
    const b = await joinEditor(h, "tok-b");
    const c = await joinEditor(h, "tok-c");
    const { session } = a;
    const typing = await typist(session, a);
    try {
      typing.type("before ");
      await session.leave(b.user.id);
      statuses["tok-a"] = 401;
      addToken(h, "tok-c", "user-c", { canWrite: false });
      expect((await session.requestSave(a.user.id)).saved).toBe(true);
      expect(putTokens(h)).toEqual(["tok-a", "tok-b"]);
      await h.clock.flush();
      statuses["tok-c"] = 401;
      await session.leave(c.user.id);
      await h.clock.flush();
      expect(h.callsFor("UNLOCK").at(-1)?.token).toBe("tok-b");
      expect(h.host.files.get("file1")!.lock).toBeNull();
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  test("is not held up by one who left before and whose uploads always fail", async () => {
    const h = refusingHost({});
    const a = await joinEditor(h, "tok-a");
    const b = await joinEditor(h, "tok-b");
    const { session } = a;
    let refused = true;
    refuse(h, (request, token) => overrideOf(request) === "PUT" && (token === "tok-b" ? 503 : refused && 403));
    const typing = await typist(session, a);
    try {
      typing.type("kept ");
      await session.leave(b.user.id);
      await session.leave(a.user.id);
      expect(putTokens(h)).toEqual(["tok-a", "tok-b"]);
      refused = false;
      await h.clock.advance(AUTOSAVE_DEBOUNCE_MS);
      expect(putTokens(h)).toEqual(["tok-a", "tok-b", "tok-a"]);
      expect(await saved(h, "kept")).toBe(true);
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  for (const failure of ["a server error", "no connection"]) {
    test(`gets a turn in every try, however many left whose uploads always fail (${failure})`, async () => {
      const h = refusingHost({});
      const others = ["tok-b", "tok-c", "tok-d", "tok-e", "tok-f", "tok-g", "tok-h"];
      for (const token of others) addToken(h, token, `user-${token.at(-1)}`);
      const a = await joinEditor(h, "tok-a");
      const { session } = a;
      const left = [a];
      for (const token of others) left.push(await joinEditor(h, token));
      const tried: string[] = [];
      refuse(h, (request, token) => {
        if (overrideOf(request) !== "PUT" || !token) return false;
        tried.push(token);
        if (token === "tok-e") return tried.filter((other) => other === token).length === 1 && 503;
        if (failure === "no connection") throw new Error("connection reset");
        return 503;
      });
      const typing = await typist(session, a);
      try {
        typing.type("kept ");
        for (const { user } of left) await session.leave(user.id);
        expect(tried).toEqual(["tok-h", "tok-a", ...others.slice(0, -1)]);
        await h.clock.advance(HOLD_FLUSH_MS);
        expect(await saved(h, "kept")).toBe(true);
      } finally {
        typing.destroy();
        session.abandon();
      }
    });
  }

  test("waits for the next try when the host takes long to fail", async () => {
    const h = refusingHost({});
    const a = await joinEditor(h, "tok-a");
    const b = await joinEditor(h, "tok-b");
    const { session } = a;
    const tried: string[] = [];
    refuse(h, (request, token) => {
      if (overrideOf(request) !== "PUT" || !token) return false;
      tried.push(token);
      h.clock.t += 20_000;
      return 503;
    });
    const typing = await typist(session, a);
    try {
      typing.type("kept ");
      await session.leave(b.user.id);
      await session.leave(a.user.id);
      expect(tried).toEqual(["tok-a"]);
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  test("comes first in every try when they joined first, however long the others take to fail", async () => {
    const h = refusingHost({});
    const others = ["tok-b", "tok-c", "tok-d", "tok-e", "tok-f", "tok-g", "tok-h", "tok-i"];
    for (const token of others) addToken(h, token, `user-${token.at(-1)}`);
    const a = await joinEditor(h, "tok-a");
    const { session } = a;
    const left = [a];
    for (const token of others) left.push(await joinEditor(h, token));
    const start = h.clock.t;
    refuse(h, (request, token) => {
      if (overrideOf(request) !== "PUT" || (token === "tok-a" && h.clock.t > start + 20 * 60_000)) return false;
      h.clock.t += 20_000;
      return 503;
    });
    const typing = await typist(session, a);
    try {
      typing.type("kept ");
      for (const { user } of left) await session.leave(user.id);
      await h.clock.advance(HOLD_FLUSH_MS);
      expect(await saved(h, "kept")).toBe(true);
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  test("comes first again before their access runs out", async () => {
    const h = refusingHost({});
    const a = await joinEditor(h, "tok-a");
    const b = await joinEditor(h, "tok-b");
    const { session } = a;
    const tried: string[] = [];
    refuse(h, (request, token) => {
      if (overrideOf(request) !== "PUT" || !token) return false;
      tried.push(token);
      if (token === "tok-a" && tried.length > 1) return false;
      h.clock.t += 20_000;
      return 503;
    });
    const typing = await typist(session, a);
    try {
      typing.type("kept ");
      a.user.expiresAt = h.clock.t + 45_000;
      await session.leave(b.user.id);
      await session.leave(a.user.id);
      await h.clock.advance(AUTOSAVE_DEBOUNCE_MS);
      expect(tried).toEqual(["tok-a", "tok-a"]);
      expect(await saved(h, "kept")).toBe(true);
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  test("gets a turn in the last try when the one who joined first always takes long to fail", async () => {
    const h = refusingHost({});
    const a = await joinEditor(h, "tok-a");
    const b = await joinEditor(h, "tok-b");
    const { session } = a;
    const tried: string[] = [];
    refuse(h, (request, token) => {
      if (overrideOf(request) !== "PUT" || !token) return false;
      tried.push(token);
      if (token === "tok-b") return false;
      h.clock.t += 20_000;
      return 503;
    });
    const typing = await typist(session, a);
    try {
      typing.type("kept ");
      await session.leave(b.user.id);
      await session.leave(a.user.id);
      await h.clock.advance(HOLD_FLUSH_MS);
      expect(tried.slice(0, -1).every((token) => token === "tok-a")).toBe(true);
      expect(tried.at(-1)).toBe("tok-b");
      expect(await saved(h, "kept")).toBe(true);
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  /** A joined first and left last; the host answers each upload with what `answer` says for that token at that time. */
  async function allLeft(answer: (token: string, ms: number, clock: Harness["clock"]) => number | false, { life = 0, others = ["tok-b"], check = (_token: string, _clock: Harness["clock"]) => {} } = {}) {
    const h = refusingHost({});
    const a = await joinEditor(h, "tok-a", life && h.clock.t + life);
    const left = [];
    for (const token of others) left.push(await joinEditor(h, token));
    const { session } = a;
    const start = h.clock.t;
    const uploads: Record<string, number[]> = {};
    refuse(h, (request, token) => {
      if (token && overrideOf(request) === null) check(token, h.clock);
      if (overrideOf(request) !== "PUT" || !token) return false;
      const ms = h.clock.t - start;
      (uploads[token] ??= []).push(ms / 1000);
      return answer(token, ms, h.clock);
    });
    const typing = await typist(session, a);
    typing.type("kept ");
    for (const { user } of [...left, a]) await session.leave(user.id);
    typing.destroy();
    return { h, session, uploads };
  }

  test("is not missed when the first one's access works only for 40 seconds", async () => {
    const works = 20 * 60_000 + 5_000;
    const { h, session, uploads } = await allLeft((token, ms) => (token === "tok-a" && ms >= works && ms < works + 40_000 ? false : 503));
    try {
      await h.clock.advance(HOLD_FLUSH_MS);
      expect(uploads["tok-a"]!.at(-1)).toBe(1230);
      expect(await saved(h, "kept")).toBe(true);
    } finally {
      session.abandon();
    }
  });

  test("the first one is asked every 30 seconds, the others at growing distances", async () => {
    const { h, session, uploads } = await allLeft(() => 503);
    try {
      await h.clock.advance(HOLD_FLUSH_MS);
      expect(uploads["tok-a"]).toEqual(Array.from({ length: 60 }, (_, i) => i * 30));
      expect(uploads["tok-b"]).toEqual([0, 30, 90, 210, 450, 930, 1740]);
      expect(session.state).toBe("closed");
    } finally {
      session.abandon();
    }
  });

  test("the first one keeps the rhythm of 30 seconds when their access runs out soon", async () => {
    const { h, session, uploads } = await allLeft((_token, ms) => ms < 55_000 && 503, { life: 65_000 });
    try {
      await h.clock.advance(60_000);
      expect(uploads["tok-a"]).toEqual([0, 30, 60]);
      expect(await saved(h, "kept")).toBe(true);
    } finally {
      session.abandon();
    }
  });

  test("the first one is asked again in time when the host takes long to refuse the others", async () => {
    const { h, session, uploads } = await allLeft((token, ms, clock) => {
      if (token === "tok-a") return ms < 25_000 && 403;
      clock.t += 20_000;
      return 403;
    }, { life: 35_000, others: ["tok-b", "tok-c"] });
    try {
      await h.clock.advance(15_000);
      expect(uploads).toEqual({ "tok-a": [0, 30], "tok-b": [0] });
      expect(await saved(h, "kept")).toBe(true);
    } finally {
      session.abandon();
    }
  });

  test("the first one is asked again in time when the host takes long to say that another may write", async () => {
    const { h, session, uploads } = await allLeft((token, ms) => token === "tok-b" ? 503 : ms < 25_000 && 403, {
      life: 35_000,
      check: (token, clock) => {
        if (token === "tok-b") clock.t += 25_000;
      },
    });
    try {
      await h.clock.advance(6_000);
      expect(uploads).toEqual({ "tok-a": [0, 30] });
      expect(await saved(h, "kept")).toBe(true);
    } finally {
      session.abandon();
    }
  });

  test("the first one is asked again in time when the others take long to fail", async () => {
    const { h, session, uploads } = await allLeft((token, ms, clock) => {
      if (token === "tok-b" && ms > 0) clock.t += 20_000;
      return 503;
    });
    try {
      await h.clock.advance(5 * 60_000);
      expect(uploads["tok-b"]!.length).toBeGreaterThan(3);
      expect(uploads["tok-a"]).toEqual(Array.from({ length: uploads["tok-a"]!.length }, (_, i) => i * 30));
    } finally {
      session.abandon();
    }
  });

  test("the next one is asked every 30 seconds instead when the host answers the first one with 401", async () => {
    const works = 20 * 60_000 + 5_000;
    const { h, session, uploads } = await allLeft((token, ms) => (token === "tok-a" ? ms >= 60_000 && 401 || 503 : ms >= works && ms < works + 40_000 ? false : 503));
    try {
      await h.clock.advance(HOLD_FLUSH_MS);
      expect(uploads["tok-a"]).toEqual([0, 30, 60]);
      expect(uploads["tok-b"]!.at(-1)).toBe(1230);
      expect(await saved(h, "kept")).toBe(true);
    } finally {
      session.abandon();
    }
  });

  test("the others' next turn saves the edits when the first one is refused for good", async () => {
    const { h, session, uploads } = await allLeft((token, ms) => (token === "tok-a" ? 403 : ms < 16 * 60_000 && 503));
    try {
      await h.clock.advance(28 * 60_000);
      expect(uploads["tok-b"]!.at(-1)).toBe(930);
      expect(session.dirty).toBe(true);
      await h.clock.advance(60_000);
      expect(uploads["tok-b"]!.at(-1)).toBe(1740);
      expect(await saved(h, "kept")).toBe(true);
    } finally {
      session.abandon();
    }
  });

  test("finds the one editor among many who left whose access works", async () => {
    const h = refusingHost({});
    const tokens = ["tok-a", "tok-b", "tok-c", "tok-d"];
    for (const token of tokens) addToken(h, token, `user-${token.at(-1)}`);
    const joined: Array<Awaited<ReturnType<typeof joinEditor>>> = [];
    for (const token of tokens) joined.push(await joinEditor(h, token));
    const { session } = joined[0]!;
    let down = true;
    refuse(h, (request, token) => overrideOf(request) === "PUT" && (token !== "tok-c" ? 403 : down && 500));
    const typing = await typist(session, joined[0]!);
    try {
      typing.type("kept ");
      for (const { user } of [...joined.slice(1), joined[0]!]) await session.leave(user.id);
      expect(session.awaitingFlushToken).toBe(true);
      down = false;
      await h.clock.advance(4 * 60_000);
      expect(await saved(h, "kept")).toBe(true);
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  /** The only editor leaves with unsaved edits while the host answers with that status. */
  async function lastOneLeaves(status: number, { tokenLife = 0, after = 0 } = {}) {
    const statuses: Record<string, number> = {};
    const h = refusingHost(statuses);
    const a = await joinEditor(h, "tok-a", tokenLife && h.clock.t + tokenLife);
    const { session } = a;
    const viewer = await h.registry.join({ wopiSrc: SRC, accessToken: "tok-c", accessTokenTtl: 0, mode: "view" });
    const lost: unknown[] = [];
    session.on("lostFlush", (event) => lost.push(event));
    const typing = await typist(session, a);
    typing.type("last-edit ");
    typing.destroy();
    await session.leave(viewer.user.id);
    statuses["tok-a"] = status;
    await h.clock.advance(after);
    const before = h.calls.length;
    await session.leave(a.user.id);
    expect(session.awaitingFlushToken).toBe(true);
    return { h, session, statuses, lost, calls: () => h.calls.slice(before) };
  }

  for (const status of [403, 404]) {
    test(`saves the last edits when the host refuses them with ${status} for a while`, async () => {
      const { h, session, statuses, lost } = await lastOneLeaves(status);
      try {
        await h.clock.advance(30_000);
        expect(putTokens(h)).toEqual(["tok-a", "tok-a"]);
        delete statuses["tok-a"];
        await h.clock.advance(29_000);
        expect(putTokens(h).length).toBe(2);
        await h.clock.advance(1_000);
        expect(putTokens(h).length).toBe(3);
        expect(await saved(h, "last-edit")).toBe(true);
        expect(h.host.files.get("file1")!.lock).toBeNull();
        expect(session.state).toBe("closed");
        expect(lost).toEqual([]);
      } finally {
        session.abandon();
      }
    });
  }

  test("only repeats the last save, every 30 seconds, when the host keeps refusing it", async () => {
    const { h, session, lost, calls } = await lastOneLeaves(404);
    try {
      await h.clock.advance(29 * 60_000);
      expect(calls().map((call) => call.token)).toEqual(Array(2 * 59).fill("tok-a"));
      expect(putTokens(h).length).toBe(59);
      expect(session.state).toBe("open");
      await h.clock.advance(60 * 60_000);
      expect(putTokens(h).length).toBe(60);
      expect(session.state).toBe("closed");
      expect(lost).toHaveLength(1);
      expect(await saved(h, "last-edit")).toBe(false);
    } finally {
      session.abandon();
    }
  });

  test("saves the last edits when the host is back only shortly before the end", async () => {
    const { h, session, statuses } = await lastOneLeaves(500);
    try {
      await h.clock.advance(28 * 60_000);
      expect(session.dirty).toBe(true);
      delete statuses["tok-a"];
      await h.clock.advance(60_000);
      expect(await saved(h, "last-edit")).toBe(true);
      expect(session.state).toBe("closed");
    } finally {
      session.abandon();
    }
  });

  for (const { tokenLife, after, back } of [{ tokenLife: 40_000, after: 20_000, back: 5_000 }, { tokenLife: 80_000, after: 0, back: 50_000 }, { tokenLife: 5 * 60_000, after: 0, back: 4 * 60_000 }]) {
    test(`saves the last edits before a token of ${tokenLife / 1000} s expires`, async () => {
      const { h, session, statuses } = await lastOneLeaves(500, { tokenLife, after });
      try {
        await h.clock.advance(back);
        expect(session.dirty).toBe(true);
        delete statuses["tok-a"];
        await h.clock.advance(tokenLife - after - back - 1);
        expect(await saved(h, "last-edit")).toBe(true);
      } finally {
        session.abandon();
      }
    });
  }

  test("is not used once more for every viewer who leaves", async () => {
    const { h, session } = await lastOneLeaves(403);
    try {
      const viewer = await h.registry.join({ wopiSrc: SRC, accessToken: "tok-b", accessTokenTtl: 0, mode: "view" });
      expect(viewer.session).toBe(session);
      await session.leave(viewer.user.id);
      expect(putTokens(h)).toEqual(["tok-a"]);
      expect(session.awaitingFlushToken).toBe(true);
    } finally {
      session.abandon();
    }
  });

  test("does not put the editor out who comes to save", async () => {
    const { h, session, statuses } = await lastOneLeaves(403);
    const out: string[] = [];
    session.on("userInvalidated", ({ userId }) => out.push(userId));
    try {
      delete statuses["tok-a"];
      refuse(h, (request, token) => token === "tok-b" && overrideOf(request) === "REFRESH_LOCK" && 403);
      const b = await joinEditor(h, "tok-b");
      expect(await saved(h, "last-edit")).toBe(true);
      expect(putTokens(h)).toEqual(["tok-a", "tok-b"]);
      expect(out).toEqual([]);
      expect(session.isUserTokenValid(b.user.id)).toBe(true);
    } finally {
      session.abandon();
    }
  });

  for (const stay of [false, true]) test(`does not save over a change made by another program while the lock was lost (${stay ? "two editors" : "everybody has left"})`, async () => {
    const h = refusingHost({});
    const a = await joinEditor(h, "tok-a");
    const b = stay ? await joinEditor(h, "tok-b") : null;
    const present = b ? [a, b] : [a];
    const pass = async (ms: number) => {
      for (let at = 0; at < ms; at += AUTOSAVE_DEBOUNCE_MS) {
        for (const { user } of present) if (session.isUserTokenValid(user.id)) session.heartbeat(user.id);
        await h.clock.advance(AUTOSAVE_DEBOUNCE_MS);
      }
    };
    const { session } = a;
    const typing = await typist(session, a);
    const file = () => h.host.files.get("file1")!;
    let failing = (request: Request) => overrideOf(request) === "PUT";
    refuse(h, (request, token) => stay && token === "tok-a" && overrideOf(request) === "LOCK" ? 403 : failing(request) && 500);
    try {
      typing.type("mine ");
      file().lock = "another program";
      await pass(LOCK_REFRESH_MS + AUTOSAVE_DEBOUNCE_MS);
      expect(session.lockHeld).toBe(false);
      if (!stay) {
        present.length = 0;
        await session.leave(a.user.id);
        expect(session.awaitingFlushToken).toBe(true);
      }
      const theirs = sourceBytes("xlsx");
      h.host.setFile("file1", theirs, { lastModifiedTime: "2030-01-01T00:00:00.000Z" });
      file().lock = null;
      const uploads = putTokens(h).length;
      failing = (request) => request.method === "GET";
      await pass(2 * 60_000);
      expect(session.lockHeld).toBe(true);
      expect(putTokens(h).length).toBe(uploads);
      failing = () => false;
      await pass(5 * 60_000);
      expect(putTokens(h).length).toBe(uploads);
      expect(file().bytes).toEqual(theirs);
      expect(h.callsFor("PUT_RELATIVE")).toHaveLength(1);
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  test("saves the edits of an editor who reconnects twice during a try", async () => {
    const h = refusingHost({});
    const a = await joinEditor(h, "tok-a");
    const { session } = a;
    const typing = await typist(session, a);
    const hanging = { end: null as (() => void) | null };
    const fetching = h.host.fetch.bind(h.host);
    let status: number | null = 500;
    h.host.fetch = async (request: Request) => {
      if (status === null || overrideOf(request) !== "PUT") return fetching(request);
      if (status === 503) await new Promise<void>((resolve) => { hanging.end = resolve; });
      return new Response(null, { status: 500 });
    };
    try {
      typing.type("first ");
      await session.disconnect(a.user.id);
      expect(session.awaitingFlushToken).toBe(true);
      status = 503;
      const trying = h.clock.advance(AUTOSAVE_DEBOUNCE_MS);
      for (let i = 0; i < 500 && !hanging.end; i += 1) await Bun.sleep(5);
      session.connect(a.user.id);
      session.connect(a.user.id);
      status = null;
      hanging.end!();
      await trying;
      await h.clock.flush();
      expect(session.awaitingFlushToken).toBe(false);
      typing.type("second ");
      session.heartbeat(a.user.id);
      await h.clock.advance(AUTOSAVE_DEBOUNCE_MS);
      expect(await saved(h, "second")).toBe(true);
    } finally {
      typing.destroy();
      session.abandon();
    }
  });

  test("gives way as soon as another editor is there", async () => {
    const { h, session, statuses, calls } = await lastOneLeaves(403);
    try {
      await h.clock.advance(30_000);
      delete statuses["tok-a"];
      let refusing = true;
      refuse(h, (request) => refusing && overrideOf(request) === "PUT" && 403);
      const before = calls().length;
      const b = await joinEditor(h, "tok-b");
      expect(b.session).toBe(session);
      expect(session.awaitingFlushToken).toBe(false);
      expect(session.dirty).toBe(true);
      refusing = false;
      await h.clock.advance(AUTOSAVE_DEBOUNCE_MS);
      expect(await saved(h, "last-edit")).toBe(true);
      expect(new Set(calls().slice(before).map((call) => call.token))).toEqual(new Set(["tok-b"]));
    } finally {
      session.abandon();
    }
  });

  test("tries again while the host is down, until the token expires", async () => {
    const statuses: Record<string, number> = {};
    const h = refusingHost(statuses);
    const a = await joinEditor(h, "tok-a", h.clock.t + 3 * 60_000);
    const typing = await typist(a.session, a);
    try {
      typing.type("host-down ");
      statuses["tok-a"] = 500;
      await a.session.leave(a.user.id);
      await h.clock.advance(2 * 60_000);
      expect(putTokens(h).length).toBeGreaterThan(2);
      await h.clock.advance(60_000);
      const calls = h.calls.length;
      await h.clock.advance(5 * 60_000);
      expect(h.calls.length).toBe(calls);
    } finally {
      typing.destroy();
      a.session.abandon();
    }
  });

  for (const how of ["leave", "disconnect"] as const) {
    test(`is not used once their edits are saved (${how})`, async () => {
      const statuses: Record<string, number> = {};
      const h = refusingHost(statuses);
      const a = await joinEditor(h, "tok-a");
      const b = await joinEditor(h, "tok-b");
      const { session } = a;
      const typing = await typist(session, a);
      try {
        typing.type("first ");
        await session[how](b.user.id);
        expect((await session.requestSave(a.user.id)).saved).toBe(true);
        typing.type("second ");
        statuses["tok-a"] = 401;
        const before = h.calls.length;
        expect((await session.requestSave(a.user.id)).saved).toBe(false);
        expect(h.calls.slice(before).map((call) => call.token)).toEqual(["tok-a", "tok-a"]);
      } finally {
        typing.destroy();
        session.abandon();
      }
    });
  }
});

test("a recovery copy is written only with the uploader's own token", async () => {
  const statuses: Record<string, number> = {};
  const h = refusingHost(statuses);
  const a = await joinEditor(h, "tok-a");
  await joinEditor(h, "tok-b");
  try {
    statuses["tok-a"] = 401;
    await expect(a.session.recoverCopy(a.user.id, sourceBytes("xlsx"))).rejects.toThrow("recovery copy failed");
    expect(h.callsFor("PUT_RELATIVE").map((call) => call.token)).toEqual(["tok-a"]);
    expect([...h.host.files.keys()]).toEqual(["file1"]);
  } finally {
    a.session.abandon();
  }
});
