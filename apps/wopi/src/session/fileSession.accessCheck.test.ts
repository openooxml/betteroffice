import { beforeAll, describe, expect, test } from "bun:test";
import { initEngines } from "../replica/engines";
import { openFreshClient, openTestClient, sourceBytes } from "../../test/replica/clients";
import { addToken, makeHarness, SRC, type Harness } from "../../test/session/harness";

beforeAll(async () => {
  await initEngines();
}, 30_000);

const ACCESS_CHECK_MS = 5 * 60_000;
const ACCESS_REFUSED_MS = 2 * 60_000;
const AUTOSAVE_MS = 30_000;

type Answer = number | "readOnly" | "mayLock" | "no connection";

/** Two users in one document; `answers` decides what the host says about a token: a status, that the user may only read (and still lock), or nothing. */
async function openShared(modeB: "edit" | "view" = "edit") {
  const h: Harness = makeHarness({ reconnectGraceMs: 0 });
  addToken(h, "tok-a", "user-a");
  addToken(h, "tok-b", "user-b");
  addToken(h, "tok-c", "user-c");
  const answers: Record<string, Answer> = {};
  const reply = h.host.fetch.bind(h.host);
  h.host.fetch = async (request: Request) => {
    const answer = answers[new URL(request.url).searchParams.get("access_token") ?? ""];
    if (answer === "no connection") throw new Error("connection reset");
    if (typeof answer === "number") return new Response(null, { status: answer });
    if (answer === "readOnly" && request.method !== "GET") return new Response(null, { status: 403 });
    if (answer === "mayLock" && request.headers.get("X-WOPI-Override") === "PUT") return new Response(null, { status: 403 });
    const response = await reply(request);
    if ((answer !== "readOnly" && answer !== "mayLock") || request.method !== "GET" || new URL(request.url).pathname.endsWith("/contents")) return response;
    return Response.json({ ...(await response.json() as object), UserCanWrite: false });
  };
  const join = (token: string, mode: "edit" | "view") => h.registry.join({ wopiSrc: SRC, accessToken: token, accessTokenTtl: 0, mode });
  const a = await join("tok-a", "edit");
  const b = await join("tok-b", modeB);
  const { session } = a;
  const out: string[] = [];
  session.on("userInvalidated", ({ userId }) => out.push(userId));
  let stay = [a.user.id, b.user.id];
  const pass = async (ms: number) => {
    for (let left = ms; left > 0; left -= 30_000) {
      for (const id of stay) if (!out.includes(id)) session.heartbeat(id);
      await h.clock.advance(Math.min(left, 30_000));
    }
  };
  const checks = (token: string) => h.calls.filter((call) => call.override === null && !call.pathname.endsWith("/contents") && call.token === token).length;
  /** Lets time pass until the host was asked about the token so many times. */
  const asked = async (token: string, times: number) => {
    for (let i = 0; i < 80 && checks(token) < times; i += 1) await pass(10_000);
    expect(checks(token)).toBe(times);
  };
  const client = await openTestClient(a.joinPayload, sourceBytes("xlsx"), 98011);
  let slot = 0;
  const type = (userId: string, marker: string) => {
    client.edit(marker, slot++);
    return session.applyUpdate(userId, client.encodeStateAsUpdate(session.replica!.encodeStateVector()));
  };
  const saved = async (marker: string) => {
    const fresh = await openFreshClient("xlsx", h.host.files.get("file1")!.bytes, 98100 + slot);
    try {
      return fresh.contains(marker);
    } finally {
      fresh.destroy();
    }
  };
  const end = () => {
    client.destroy();
    session.abandon();
  };
  return { h, a, b, session, out, answers, join, pass, checks, asked, type, saved, end, only: (...ids: string[]) => { stay = ids; } };
}

/** Delivers the host's answers to checks of that token only on `deliver`; each answer is the one of the moment it was asked for. */
function delayChecks(s: Awaited<ReturnType<typeof openShared>>, token: string, afterUpload = false) {
  const answer = s.h.host.fetch.bind(s.h.host);
  const waiting: Array<() => void> = [];
  let delaying = !afterUpload;
  s.h.host.fetch = async (request: Request) => {
    if (afterUpload && request.headers.get("X-WOPI-Override") === "PUT") delaying = true;
    const url = new URL(request.url);
    const response = await answer(request);
    if (delaying && request.method === "GET" && !url.pathname.endsWith("/contents") && url.searchParams.get("access_token") === token) {
      await new Promise<void>((resolve) => waiting.push(resolve));
    }
    return response;
  };
  return { waiting, stop: () => { delaying = false; }, deliver: async () => { for (const resolve of waiting.splice(0)) resolve(); await s.h.clock.drain(); } };
}

/** The host answers uploads with these tokens with that status; `<token> copy` is an upload of a conflict copy. Returns the uploads answered so far. */
function answerUploads(s: Awaited<ReturnType<typeof openShared>>, statuses: Record<string, number>): string[] {
  const answered: string[] = [];
  const reply = s.h.host.fetch.bind(s.h.host);
  s.h.host.fetch = async (request: Request) => {
    const token = new URL(request.url).searchParams.get("access_token");
    const override = request.headers.get("X-WOPI-Override");
    const upload = override === "PUT" ? `${token}` : override === "PUT_RELATIVE" ? `${token} copy` : "";
    const status = statuses[upload];
    if (!status) return reply(request);
    answered.push(upload);
    return new Response(null, { status });
  };
  return answered;
}

describe("access is checked again while a document is open", () => {
  for (const mode of ["edit", "view"] as const) {
    for (const status of [401, 403, 404]) {
      test(`a user with ${mode} access whom the host refuses with ${status} is out, the others go on`, async () => {
        const s = await openShared(mode);
        try {
          s.answers["tok-b"] = status;
          await s.pass(ACCESS_CHECK_MS + ACCESS_REFUSED_MS);
          expect(s.out).toEqual([s.b.user.id]);
          expect(s.session.isUserTokenValid(s.b.user.id)).toBe(false);
          expect(s.b.user.connected).toBe(false);
          expect(s.a.user.connected).toBe(true);
          expect(s.session.state).toBe("open");
        } finally {
          s.end();
        }
      });
    }
  }

  test("refusals put a user out only when nothing else comes for two minutes", async () => {
    const s = await openShared();
    try {
      s.answers["tok-b"] = 403;
      await s.asked("tok-b", 4);
      delete s.answers["tok-b"];
      await s.asked("tok-b", 5);
      s.answers["tok-b"] = 403;
      await s.asked("tok-b", 8);
      s.answers["tok-b"] = 500;
      await s.asked("tok-b", 9);
      s.answers["tok-b"] = 403;
      await s.asked("tok-b", 12);
      expect(s.out).toEqual([]);
      expect(s.b.user.canWrite).toBe(true);
      await s.asked("tok-b", 14);
      expect(s.out).toEqual([s.b.user.id]);
    } finally {
      s.end();
    }
  });

  for (const [answer, attempts] of [[500, 1], [503, 3], ["no connection", 3]] as const) {
    test(`a host that fails (${answer}) puts nobody out`, async () => {
      const s = await openShared();
      try {
        const before = s.checks("tok-b");
        s.answers["tok-a"] = answer;
        s.answers["tok-b"] = answer;
        for (let round = 1; round <= 3; round += 1) {
          await s.pass(ACCESS_CHECK_MS);
          for (let i = 0; i < 300 && s.checks("tok-b") - before < round * attempts; i += 1) await new Promise((resolve) => setTimeout(resolve, 10));
          expect(s.checks("tok-b") - before).toBeGreaterThanOrEqual(round * attempts);
          await s.h.clock.drain();
        }
        expect(s.out).toEqual([]);
        expect(s.b.user.canWrite).toBe(true);
      } finally {
        s.end();
      }
    }, 15_000);
  }

  test("a user who may only read any more is a viewer until the host says otherwise", async () => {
    const s = await openShared();
    let writable = 0;
    s.session.on("writable", () => { writable += 1; });
    try {
      s.answers["tok-a"] = "readOnly";
      await s.pass(2 * ACCESS_CHECK_MS);
      expect(s.out).toEqual([]);
      expect(writable).toBe(1);
      expect(s.session.leader?.id).toBe(s.b.user.id);
      expect(s.type(s.a.user.id, "refused ")).toEqual({ accepted: false, reason: "user is read only" });
      expect(s.type(s.b.user.id, "accepted ").accepted).toBe(true);
      await s.pass(AUTOSAVE_MS);
      expect(s.h.callsFor("PUT").map((call) => call.token)).toEqual(["tok-b"]);
      delete s.answers["tok-a"];
      await s.pass(ACCESS_CHECK_MS);
      expect(writable).toBe(2);
      expect(s.type(s.a.user.id, "again ").accepted).toBe(true);
    } finally {
      s.end();
    }
  });

  test("the edits of one who may only read any more are still offered when the host refuses the others", async () => {
    const s = await openShared();
    const reply = s.h.host.fetch.bind(s.h.host);
    let down = true;
    s.h.host.fetch = async (request: Request) => {
      const url = new URL(request.url);
      const token = url.searchParams.get("access_token");
      if (request.headers.get("X-WOPI-Override") === "PUT" && (down || token === "tok-b")) return new Response(null, { status: down ? 503 : 403 });
      const response = await reply(request);
      if (token !== "tok-a" || request.method !== "GET" || url.pathname.endsWith("/contents")) return response;
      return Response.json({ ...(await response.json() as object), UserCanWrite: false });
    };
    try {
      expect(s.type(s.a.user.id, "offered ").accepted).toBe(true);
      await s.pass(ACCESS_CHECK_MS);
      expect(s.a.user.canWrite).toBe(false);
      expect(await s.saved("offered")).toBe(false);
      down = false;
      await s.pass(AUTOSAVE_MS);
      expect(await s.saved("offered")).toBe(true);
    } finally {
      s.end();
    }
  });

  test("one who may only read any more does not keep an editor from saving when their upload fails", async () => {
    const s = await openShared();
    const c = await s.join("tok-c", "edit");
    s.only(s.a.user.id, s.b.user.id, c.user.id);
    const statuses: Record<string, number> = { "tok-a": 403, "tok-b": 503, "tok-c": 403 };
    answerUploads(s, statuses);
    try {
      s.answers["tok-b"] = "readOnly";
      await s.pass(ACCESS_CHECK_MS);
      expect(s.type(c.user.id, "kept ").accepted).toBe(true);
      expect((await s.session.requestSave(c.user.id)).saved).toBe(false);
      delete statuses["tok-c"];
      await s.pass(AUTOSAVE_MS);
      expect(await s.saved("kept")).toBe(true);
      expect(s.b.user.connected).toBe(true);
    } finally {
      s.end();
    }
  });

  test("one who may only read any more stays when the host answers their upload with 401", async () => {
    const s = await openShared();
    const statuses: Record<string, number> = { "tok-a": 403, "tok-b": 401 };
    answerUploads(s, statuses);
    try {
      s.answers["tok-b"] = "readOnly";
      await s.pass(ACCESS_CHECK_MS);
      expect(s.type(s.a.user.id, "kept ").accepted).toBe(true);
      expect((await s.session.requestSave(s.a.user.id)).saved).toBe(false);
      delete statuses["tok-a"];
      await s.pass(AUTOSAVE_MS);
      expect(await s.saved("kept")).toBe(true);
      expect(s.out).toEqual([]);
      expect([s.b.user.connected, s.b.user.canWrite]).toEqual([true, false]);
    } finally {
      s.end();
    }
  });

  test("one who may edit again stays when their upload was refused shortly before", async () => {
    const s = await openShared();
    const c = await s.join("tok-c", "edit");
    s.only(s.a.user.id, s.b.user.id, c.user.id);
    const statuses: Record<string, number> = { "tok-a": 503, "tok-b": 401, "tok-c": 403 };
    answerUploads(s, statuses);
    try {
      s.answers["tok-b"] = "readOnly";
      await s.pass(ACCESS_CHECK_MS);
      expect(s.type(c.user.id, "kept ").accepted).toBe(true);
      expect((await s.session.requestSave(c.user.id)).saved).toBe(false);
      statuses["tok-a"] = 403;
      delete statuses["tok-c"];
      delete s.answers["tok-b"];
      await s.pass(AUTOSAVE_MS);
      expect(await s.saved("kept")).toBe(true);
      expect(s.out).not.toContain(s.b.user.id);
      expect(s.b.user.connected).toBe(true);
    } finally {
      s.end();
    }
  });

  test("one who may only read any more stays when the host refuses their conflict copy with 401", async () => {
    const s = await openShared();
    const answered = answerUploads(s, { "tok-a": 403, "tok-b": 409, "tok-b copy": 401 });
    try {
      s.answers["tok-b"] = "readOnly";
      await s.pass(ACCESS_CHECK_MS);
      expect(s.type(s.a.user.id, "kept ").accepted).toBe(true);
      expect((await s.session.requestSave(s.a.user.id)).saved).toBe(false);
      expect(answered).toEqual(["tok-a", "tok-b", "tok-b copy"]);
      expect(s.out).toEqual([]);
      expect(s.b.user.connected).toBe(true);
    } finally {
      s.end();
    }
  });

  test("two users who may only read any more are both viewers while a third saves", async () => {
    const s = await openShared();
    const c = await s.join("tok-c", "edit");
    s.only(s.a.user.id, s.b.user.id, c.user.id);
    try {
      s.answers["tok-a"] = s.answers["tok-b"] = "readOnly";
      await s.pass(ACCESS_CHECK_MS);
      expect(s.session.leader?.id).toBe(c.user.id);
      expect(s.out).toEqual([]);
      expect([s.a, s.b, c].map(({ user }) => [user.connected, user.canWrite])).toEqual([[true, false], [true, false], [true, true]]);
      expect(s.session.lockHeld).toBe(true);
    } finally {
      s.end();
    }
  });

  test("the only editor's edits are saved after a time of reading only, and nobody has to leave", async () => {
    const s = await openShared("view");
    try {
      s.answers["tok-a"] = "readOnly";
      expect(s.type(s.a.user.id, "waiting ").accepted).toBe(true);
      await s.pass(ACCESS_CHECK_MS);
      expect(s.a.user.canWrite).toBe(false);
      await s.session.leave(s.b.user.id);
      expect(s.session.state).toBe("open");
      expect(s.a.user.connected).toBe(true);
      delete s.answers["tok-a"];
      await s.pass(AUTOSAVE_MS);
      expect(await s.saved("waiting")).toBe(true);
      await s.pass(ACCESS_CHECK_MS);
      expect(s.a.user.canWrite).toBe(true);
    } finally {
      s.end();
    }
  });

  test("the last editor's edits are saved while another user may only read, and the file is unlocked when that one leaves", async () => {
    const s = await openShared();
    try {
      s.answers["tok-a"] = "readOnly";
      await s.pass(ACCESS_CHECK_MS);
      expect(s.a.user.canWrite).toBe(false);
      expect(s.type(s.b.user.id, "leaving ").accepted).toBe(true);
      await s.session.leave(s.b.user.id);
      await s.pass(AUTOSAVE_MS);
      expect(await s.saved("leaving")).toBe(true);
      expect(s.h.callsFor("PUT").map((call) => call.token)).toEqual(["tok-a", "tok-b"]);
      expect(s.session.state).toBe("open");
      expect(s.a.user.connected).toBe(true);
      await s.session.leave(s.a.user.id);
      expect(s.h.host.files.get("file1")!.lock).toBeNull();
      expect(s.session.state).toBe("closed");
    } finally {
      s.end();
    }
  });

  test("the edits of one who left and whose access is refused are kept for more than 30 minutes while a user who may only read is there", async () => {
    const s = await openShared();
    const lost: unknown[] = [];
    s.session.on("lostFlush", () => lost.push(true));
    try {
      s.answers["tok-a"] = "readOnly";
      await s.pass(ACCESS_CHECK_MS);
      expect(s.a.user.canWrite).toBe(false);
      expect(s.type(s.b.user.id, "kept ").accepted).toBe(true);
      s.answers["tok-b"] = 403;
      await s.session.leave(s.b.user.id);
      await s.pass(31 * 60_000);
      expect(lost).toEqual([]);
      expect(s.session.state).toBe("open");
      expect(s.a.user.connected).toBe(true);
      delete s.answers["tok-a"];
      await s.pass(ACCESS_CHECK_MS + 2 * AUTOSAVE_MS);
      expect(s.a.user.canWrite).toBe(true);
      expect(await s.saved("kept")).toBe(true);
    } finally {
      s.end();
    }
  });

  test("the access of one who left is kept when a user who may only read comes back and leaves again", async () => {
    const s = await openShared();
    try {
      s.answers["tok-b"] = "readOnly";
      await s.pass(ACCESS_CHECK_MS);
      expect(s.b.user.canWrite).toBe(false);
      await s.session.disconnect(s.b.user.id);
      expect(s.type(s.a.user.id, "kept ").accepted).toBe(true);
      s.answers["tok-a"] = 403;
      await s.session.leave(s.a.user.id);
      expect(s.session.awaitingFlushToken).toBe(true);
      s.session.heartbeat(s.b.user.id);
      await s.h.clock.drain();
      expect(s.session.awaitingFlushToken).toBe(false);
      await s.session.disconnect(s.b.user.id);
      expect(s.session.awaitingFlushToken).toBe(true);
      delete s.answers["tok-a"];
      s.only();
      await s.pass(AUTOSAVE_MS);
      expect(await s.saved("kept")).toBe(true);
    } finally {
      s.end();
    }
  });

  test("the last save is tried for as long as ever after a user who may only read has left too", async () => {
    const s = await openShared();
    const lost: unknown[] = [];
    s.session.on("lostFlush", () => lost.push(true));
    try {
      s.answers["tok-a"] = "mayLock";
      await s.pass(ACCESS_CHECK_MS);
      expect(s.a.user.canWrite).toBe(false);
      expect(s.type(s.b.user.id, "kept ").accepted).toBe(true);
      s.answers["tok-b"] = 403;
      await s.session.leave(s.b.user.id);
      await s.pass(29 * 60_000);
      await s.session.leave(s.a.user.id);
      expect(s.session.awaitingFlushToken).toBe(true);
      await s.h.clock.advance(5 * 60_000);
      expect(lost).toEqual([]);
      delete s.answers["tok-a"];
      await s.h.clock.advance(AUTOSAVE_MS);
      expect(await s.saved("kept")).toBe(true);
    } finally {
      s.end();
    }
  });

  test("a user who may only read any more has a turn when the edits of many who left are saved", async () => {
    const s = await openShared();
    const others = [s.a];
    for (const token of ["tok-c", "tok-d", "tok-e", "tok-f"]) {
      addToken(s.h, token, `user-${token.at(-1)}`);
      others.push(await s.join(token, "edit"));
    }
    try {
      s.answers["tok-b"] = "readOnly";
      s.only(s.b.user.id, ...others.map(({ user }) => user.id));
      await s.pass(ACCESS_CHECK_MS);
      expect(s.b.user.canWrite).toBe(false);
      expect(s.type(s.a.user.id, "waiting ").accepted).toBe(true);
      for (const { user } of others) {
        s.answers[user.accessToken] = 403;
        await s.session.leave(user.id);
      }
      expect(s.session.awaitingFlushToken).toBe(false);
      await s.session.leave(s.b.user.id);
      expect(s.session.awaitingFlushToken).toBe(true);
      delete s.answers["tok-b"];
      s.only();
      await s.pass(4 * 60_000);
      expect(await s.saved("waiting")).toBe(true);
    } finally {
      s.end();
    }
  });

  test("a save does not wait for the check of the user it was refused for", async () => {
    const s = await openShared();
    const delayed = delayChecks(s, "tok-a", true);
    try {
      expect(s.type(s.a.user.id, "taken over ").accepted).toBe(true);
      s.answers["tok-a"] = "readOnly";
      let stored: boolean | null = null;
      void s.session.requestSave(s.a.user.id).then((result) => { stored = result.saved; });
      for (let i = 0; i < 500 && stored === null; i += 1) await Bun.sleep(5);
      expect(stored as boolean | null).toBe(true);
      expect(s.a.user.canWrite).toBe(true);
      await delayed.deliver();
      expect(s.a.user.canWrite).toBe(false);
      expect(s.out).toEqual([]);
    } finally {
      await delayed.deliver();
      s.end();
    }
  });

  test("an older answer of the host does not undo a newer one", async () => {
    const s = await openShared();
    const delayed = delayChecks(s, "tok-a");
    try {
      await s.asked("tok-a", s.checks("tok-a") + 1);
      expect(delayed.waiting).toHaveLength(1);
      delayed.stop();
      expect(s.type(s.a.user.id, "taken over ").accepted).toBe(true);
      s.answers["tok-a"] = "readOnly";
      expect((await s.session.requestSave(s.a.user.id)).saved).toBe(true);
      await s.h.clock.drain();
      expect(s.a.user.canWrite).toBe(false);
      await delayed.deliver();
      expect(s.a.user.canWrite).toBe(false);
    } finally {
      await delayed.deliver();
      s.end();
    }
  });

  test("a check that is still running does not put off the one after a reconnect", async () => {
    const s = await openShared();
    const delayed = delayChecks(s, "tok-b");
    try {
      await s.asked("tok-b", 2);
      await s.session.disconnect(s.b.user.id);
      s.session.connect(s.b.user.id);
      delayed.stop();
      await delayed.deliver();
      await s.pass(80_000);
      expect(s.checks("tok-b")).toBe(3);
    } finally {
      await delayed.deliver();
      s.end();
    }
  });

  test("a user is not put out when the host lets them in again before a running save ends", async () => {
    const s = await openShared();
    const reply = s.h.host.fetch.bind(s.h.host);
    let uploading = false;
    let finish = () => {};
    const line = new Promise<void>((resolve) => { finish = resolve; });
    s.h.host.fetch = async (request: Request) => {
      if (request.headers.get("X-WOPI-Override") === "PUT") {
        uploading = true;
        await line;
      }
      return reply(request);
    };
    try {
      s.session.connect(s.b.user.id);
      s.answers["tok-b"] = 403;
      await s.asked("tok-b", 5);
      expect(s.type(s.a.user.id, "slow ").accepted).toBe(true);
      const saving = s.session.requestSave(s.a.user.id);
      for (let i = 0; i < 500 && !uploading; i += 1) await Bun.sleep(5);
      expect(uploading).toBe(true);
      await s.asked("tok-b", 6);
      delete s.answers["tok-b"];
      s.session.connect(s.b.user.id);
      await s.asked("tok-b", 7);
      finish();
      expect((await saving).saved).toBe(true);
      await s.h.clock.drain();
      expect(s.out).toEqual([]);
      expect(s.b.user.connected).toBe(true);
    } finally {
      finish();
      s.end();
    }
  });

  test("a check without an answer after a refused save puts nobody out", async () => {
    const s = await openShared();
    const reply = s.h.host.fetch.bind(s.h.host);
    s.h.host.fetch = async (request: Request) => {
      if (new URL(request.url).searchParams.get("access_token") !== "tok-a") return reply(request);
      return new Response(null, { status: request.method === "GET" ? 503 : 403 });
    };
    try {
      expect(s.type(s.a.user.id, "taken over ").accepted).toBe(true);
      expect((await s.session.requestSave(s.a.user.id)).saved).toBe(true);
      await s.h.clock.drain();
      expect(s.out).toEqual([]);
      expect(s.a.user.canWrite).toBe(true);
    } finally {
      s.end();
    }
  });

  test("the edits of one who left are saved once the last editor is known to only read, and the file is unlocked when they leave too", async () => {
    const s = await openShared();
    const uploads = () => s.h.callsFor("PUT").map((call) => call.token);
    try {
      expect(s.type(s.b.user.id, "left behind ").accepted).toBe(true);
      s.answers["tok-a"] = "readOnly";
      await s.session.leave(s.b.user.id);
      await s.pass(2 * AUTOSAVE_MS);
      expect(s.a.user.canWrite).toBe(true);
      expect(new Set(uploads())).toEqual(new Set(["tok-a"]));
      await s.pass(ACCESS_CHECK_MS + AUTOSAVE_MS);
      expect(s.a.user.canWrite).toBe(false);
      expect(uploads().filter((token) => token !== "tok-a")).toEqual(["tok-b"]);
      expect(await s.saved("left behind")).toBe(true);
      await s.session.leave(s.a.user.id);
      expect(s.h.callsFor("UNLOCK").at(-1)?.token).toBe("tok-b");
      expect(s.h.host.files.get("file1")!.lock).toBeNull();
      expect(s.session.state).toBe("closed");
    } finally {
      s.end();
    }
  });

  test("edits are kept while a user who may only read is there, also when the access of the one who left ends", async () => {
    const s = await openShared();
    const lost: unknown[] = [];
    s.session.on("lostFlush", () => lost.push(true));
    try {
      s.answers["tok-b"] = "readOnly";
      await s.pass(ACCESS_CHECK_MS);
      expect(s.b.user.canWrite).toBe(false);
      expect(s.type(s.a.user.id, "kept ").accepted).toBe(true);
      s.answers["tok-a"] = 403;
      await s.session.leave(s.a.user.id);
      expect(s.session.awaitingFlushToken).toBe(false);
      s.answers["tok-a"] = 401;
      await s.pass(35 * 60_000);
      expect(lost).toEqual([]);
      expect(s.session.state).toBe("open");
      delete s.answers["tok-b"];
      await s.pass(ACCESS_CHECK_MS + 2 * AUTOSAVE_MS);
      expect(await s.saved("kept")).toBe(true);
    } finally {
      s.end();
    }
  });

  test("a refused user is out in the end, also when they are away between the checks", async () => {
    const s = await openShared();
    try {
      s.answers["tok-b"] = 403;
      await s.asked("tok-b", 3);
      for (let i = 0; i < 4 && s.out.length === 0; i += 1) {
        await s.session.disconnect(s.b.user.id);
        s.only(s.a.user.id);
        await s.pass(3 * 60_000);
        s.session.connect(s.b.user.id);
        s.only(s.a.user.id, s.b.user.id);
        await s.pass(100_000);
      }
      expect(s.out).toEqual([s.b.user.id]);
    } finally {
      s.end();
    }
  });

  test("a few refusals do not put a user out, however long they were away in between", async () => {
    const s = await openShared();
    try {
      s.answers["tok-b"] = 403;
      await s.asked("tok-b", 2);
      await s.session.disconnect(s.b.user.id);
      s.only(s.a.user.id);
      await s.pass(2 * ACCESS_CHECK_MS);
      s.session.connect(s.b.user.id);
      s.only(s.a.user.id, s.b.user.id);
      await s.asked("tok-b", 4);
      expect(s.out).toEqual([]);
      delete s.answers["tok-b"];
      await s.asked("tok-b", 5);
      expect(s.b.user.connected).toBe(true);
    } finally {
      s.end();
    }
  });

  test("the edits of the only editor who is out are saved when the host takes them again", async () => {
    const s = await openShared("view");
    try {
      s.answers["tok-a"] = 403;
      expect(s.type(s.a.user.id, "kept ").accepted).toBe(true);
      await s.pass(ACCESS_CHECK_MS + ACCESS_REFUSED_MS);
      expect(s.out).toEqual([s.a.user.id]);
      expect(s.session.awaitingFlushToken).toBe(true);
      delete s.answers["tok-a"];
      await s.h.clock.advance(2 * 60_000);
      expect(await s.saved("kept")).toBe(true);
    } finally {
      s.end();
    }
  });

  test("a new connection is checked soon, however often it comes back", async () => {
    const s = await openShared();
    try {
      s.session.connect(s.b.user.id);
      for (let i = 0; i < 40; i += 1) {
        s.session.connect(s.b.user.id);
        await s.pass(2_000);
      }
      expect(s.checks("tok-b")).toBeGreaterThanOrEqual(2);
      expect(s.checks("tok-b")).toBeLessThanOrEqual(9);
      s.answers["tok-b"] = 403;
      for (let i = 0; i < 150 && s.out.length === 0; i += 1) {
        s.session.connect(s.b.user.id);
        await s.pass(2_000);
      }
      expect(s.out).toEqual([s.b.user.id]);
    } finally {
      s.end();
    }
  });

  test("a user who left or lost the connection is not asked about", async () => {
    const s = await openShared();
    try {
      await s.session.disconnect(s.b.user.id);
      s.only(s.a.user.id);
      await s.pass(2 * ACCESS_CHECK_MS);
      expect(s.checks("tok-b")).toBe(1);
      expect(s.checks("tok-a")).toBeGreaterThanOrEqual(3);
      s.session.connect(s.b.user.id);
      s.only(s.a.user.id, s.b.user.id);
      await s.pass(70_000);
      expect(s.checks("tok-b")).toBe(2);
    } finally {
      s.end();
    }
  });
});
