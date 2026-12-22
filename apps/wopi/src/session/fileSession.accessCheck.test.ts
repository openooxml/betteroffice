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

type Answer = number | "readOnly" | "no connection";

/** Two users in one document; `answers` decides what the host says about a token: a status, that the user may only read, or nothing. */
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
    const response = await reply(request);
    if (answer !== "readOnly" || new URL(request.url).pathname.endsWith("/contents")) return response;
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

  test("the last editor's edits are saved and the file is unlocked while another user may only read", async () => {
    const s = await openShared();
    try {
      s.answers["tok-a"] = "readOnly";
      await s.pass(ACCESS_CHECK_MS);
      expect(s.a.user.canWrite).toBe(false);
      expect(s.type(s.b.user.id, "leaving ").accepted).toBe(true);
      s.answers["tok-b"] = 403;
      await s.session.leave(s.b.user.id);
      expect(s.session.awaitingFlushToken).toBe(true);
      delete s.answers["tok-b"];
      await s.pass(2 * 60_000);
      expect(await s.saved("leaving")).toBe(true);
      expect(s.h.callsFor("PUT").map((call) => call.token)).toEqual(["tok-b", "tok-b"]);
      expect(s.h.callsFor("UNLOCK").map((call) => call.token)).toEqual(["tok-b"]);
      expect(s.h.host.files.get("file1")!.lock).toBeNull();
    } finally {
      s.end();
    }
  });

  test("a refusal before a long absence does not count when the user is back", async () => {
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
