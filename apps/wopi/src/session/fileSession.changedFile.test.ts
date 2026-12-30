import { beforeAll, expect, test } from "bun:test";
import { mkdtempSync, readdirSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { initEngines } from "../replica/engines";
import { openTestClient, sourceBytes } from "../../test/replica/clients";
import { addToken, makeHarness, SRC, type Harness } from "../../test/session/harness";

beforeAll(async () => {
  await initEngines();
}, 30_000);

const EXTERNAL = new Uint8Array([1, 2, 3]);

async function open(h: Harness, clientId: number, format: "docx" | "xlsx" = "xlsx") {
  addToken(h, "tok-a", "user-a");
  const joined = await h.registry.join({ hostId: "testhost", wopiSrc: SRC, accessToken: "tok-a", accessTokenTtl: 0, mode: "edit" });
  const client = await openTestClient(joined.joinPayload, sourceBytes(format), clientId);
  const { session } = joined;
  return {
    session,
    userId: joined.user.id,
    client,
    copy() {
      const stateVector = client.encodeStateVector();
      return { stateVector, deletions: client.encodeStateAsUpdate(stateVector) };
    },
    edit(marker: string, slot = 0) {
      client.edit(marker, slot);
      expect(session.applyUpdate(joined.user.id, client.encodeStateAsUpdate(session.replica!.encodeStateVector())).accepted).toBe(true);
    },
  };
}

function changeOutside(h: Harness, bytes: Uint8Array): void {
  const file = h.host.files.get("file1")!;
  file.bytes = bytes;
  file.version += 1;
  file.itemVersion = `outside-${file.version}`;
}

test("a file changed behind our lock is not overwritten, and closing after a download frees it", async () => {
  const h = makeHarness({ relativeStatus: () => 404 });
  const a = await open(h, 92001);
  try {
    a.edit("mine ");
    changeOutside(h, EXTERNAL);
    expect((await a.session.requestSave(a.userId)).saved).toBe(false);
    expect(h.putCount()).toBe(0);
    expect(h.host.files.get("file1")!.bytes).toEqual(EXTERNAL);
    expect(a.session.viewOnlyReason).toBe("externalChange");
    expect(a.session.dirty).toBe(true);
    await a.session.leave(a.userId, { downloaded: a.copy() });
    expect(a.session.state).toBe("closed");
    expect(h.callsFor("UNLOCK")).toHaveLength(1);
  } finally {
    a.client.destroy();
    await a.session.close();
  }
});

test("opening the file after a download gives the changed version, even while someone is still connected", async () => {
  const h = makeHarness({ relativeStatus: () => 404 });
  const a = await open(h, 92007);
  addToken(h, "tok-b", "user-b");
  const join = () => h.registry.join({ hostId: "testhost", wopiSrc: SRC, accessToken: "tok-b", accessTokenTtl: 0, mode: "edit" });
  const rejoins: unknown[] = [];
  try {
    await join();
    a.session.on("rejoinRequired", (event) => rejoins.push(event));
    a.edit("mine ");
    changeOutside(h, sourceBytes("xlsx").slice());
    expect((await a.session.requestSave(a.userId)).saved).toBe(false);
    expect((await join()).file.canWrite).toBe(false);
    expect(rejoins).toHaveLength(0);
    await a.session.leave(a.userId, { downloaded: a.copy() });
    const fresh = await join();
    expect(fresh.session).toBe(a.session);
    expect(fresh.file.canWrite).toBe(true);
    expect(a.session.sourceBytes).toEqual(h.host.files.get("file1")!.bytes);
    expect(a.session.dirty).toBe(false);
    expect(rejoins).toEqual([{ reason: "sourceChanged" }]);
  } finally {
    a.client.destroy();
    await a.session.close();
  }
});

test.each(["typed", "deleted"] as const)("a download without what someone else %s does not discard it", async (change) => {
  const h = makeHarness({ format: "docx", relativeStatus: () => 404 });
  const a = await open(h, 92011, "docx");
  addToken(h, "tok-b", "user-b");
  const joined = await h.registry.join({ hostId: "testhost", wopiSrc: SRC, accessToken: "tok-b", accessTokenTtl: 0, mode: "edit" });
  const other = await openTestClient(joined.joinPayload, sourceBytes("docx"), 92012);
  try {
    a.edit("mine ");
    other.applyUpdate(a.session.replica!.encodeStateAsUpdate(other.encodeStateVector()));
    const before = a.copy();
    if (change === "typed") other.edit("theirs ", 1);
    else other.remove("mine ");
    expect(a.session.applyUpdate(joined.user.id, other.encodeStateAsUpdate(a.session.replica!.encodeStateVector())).accepted).toBe(true);
    changeOutside(h, EXTERNAL);
    expect((await a.session.requestSave(a.userId)).saved).toBe(false);
    await a.session.leave(joined.user.id);
    await a.session.leave(a.userId, { downloaded: before });
    expect(a.session.dirty).toBe(true);
    expect(a.session.state).toBe("open");
  } finally {
    a.client.destroy();
    other.destroy();
    await a.session.close();
  }
});

test("closing without a download keeps the edits for the next editor", async () => {
  const h = makeHarness({ relativeStatus: () => 404 });
  const a = await open(h, 92002);
  try {
    a.edit("mine ");
    changeOutside(h, EXTERNAL);
    await a.session.leave(a.userId);
    expect(a.session.state).toBe("open");
    expect(a.session.dirty).toBe(true);
    expect(h.host.files.get("file1")!.bytes).toEqual(EXTERNAL);
  } finally {
    a.client.destroy();
    await a.session.close();
  }
});

test("a download does not discard edits that can still be saved", async () => {
  const h = makeHarness();
  const a = await open(h, 92003);
  try {
    a.edit("mine ");
    await a.session.leave(a.userId, { downloaded: a.copy() });
    expect(h.putCount()).toBe(1);
  } finally {
    a.client.destroy();
    await a.session.close();
  }
});

test("a save whose answer was lost is not taken for someone else's change", async () => {
  const h = makeHarness();
  const a = await open(h, 92004);
  const putFile = h.hostClient.putFile;
  try {
    a.edit("first ");
    h.hostClient.putFile = async (input) => {
      await putFile(input);
      throw new Error("connection lost");
    };
    expect((await a.session.requestSave(a.userId)).saved).toBe(false);
    h.hostClient.putFile = putFile;
    a.edit("second ", 1);
    expect((await a.session.requestSave(a.userId)).saved).toBe(true);
    expect(a.session.viewOnlyReason).toBeNull();
    expect(h.callsFor("PUT_RELATIVE")).toHaveLength(0);
  } finally {
    a.client.destroy();
    await a.session.close();
  }
});

test("a version that cannot be read back yet is not taken for someone else's change", async () => {
  const h = makeHarness();
  const a = await open(h, 92008);
  const { putFile, readFile } = h.hostClient;
  const timestamps = () => h.callsFor("PUT").map((call) => call.headers.get("X-COOL-WOPI-Timestamp"));
  try {
    a.edit("first ");
    h.hostClient.putFile = async (input) => {
      await putFile(input);
      throw new Error("connection lost");
    };
    expect((await a.session.requestSave(a.userId)).saved).toBe(false);
    h.hostClient.putFile = putFile;
    h.hostClient.readFile = async () => { throw new Error("read failed"); };
    expect((await a.session.requestSave(a.userId)).saved).toBe(false);
    expect(a.session.viewOnlyReason).toBeNull();
    h.hostClient.readFile = readFile;
    h.host.files.get("file1")!.lastModifiedTime = "2026-11-01T12:00:00.000Z";
    a.edit("second ", 1);
    expect((await a.session.requestSave(a.userId)).saved).toBe(true);
    expect(timestamps().at(-1)).toBe("2026-11-01T12:00:00.000Z");
  } finally {
    a.client.destroy();
    await a.session.close();
  }
});

test("edits left by a crash do not block a file that changed when the host takes no copy", async () => {
  const journalDir = mkdtempSync(join(tmpdir(), "wopi-changed-"));
  const h = makeHarness({ journalDir, relativeStatus: () => 404 });
  const a = await open(h, 92005);
  a.edit("lost ");
  a.client.destroy();
  a.session.abandon();
  const changed = sourceBytes("xlsx").slice();
  h.host.files.get("file1")!.lock = null;
  changeOutside(h, changed);
  const b = await open(h, 92006);
  try {
    expect(b.session).not.toBe(a.session);
    expect(b.session.viewOnly).toBe(false);
    expect(readdirSync(journalDir).filter((name) => name.includes(".unsaved-"))).toHaveLength(1);
    b.edit("after ");
    expect((await b.session.requestSave(b.userId)).saved).toBe(true);
  } finally {
    b.client.destroy();
    await b.session.close();
    rmSync(journalDir, { recursive: true, force: true });
  }
});
