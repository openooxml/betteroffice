import { beforeAll, expect, test } from "bun:test";
import { mkdtempSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { openWorkbook } from "../../../../packages/xlsx/src/wasm/loader";
import { openTestClient } from "../../test/replica/clients";
import { addToken, makeHarness, SRC, type Harness } from "../../test/session/harness";
import { initEngines } from "../replica/engines";
import { STRUCTURE_READY_MS, type FileSession } from "./fileSession";
import { parseStructureOps, type StructureOp } from "./structure";

beforeAll(async () => {
  await initEngines();
}, 30_000);

const INSERT: StructureOp[] = [{ type: "insertRows", sheet: 0, at: 0, count: 1 }];

async function open(h: Harness, tokens: string[]) {
  const joined = [];
  for (const token of tokens) {
    addToken(h, token, token);
    joined.push(await h.registry.join({ hostId: "testhost", wopiSrc: SRC, accessToken: token, accessTokenTtl: 0, mode: "edit" }));
  }
  const session = joined[0]!.session;
  for (const { user } of joined) session.connect(user.id);
  const events: string[] = [];
  session.on("rejoinRequired", (event) => events.push(`rejoin ${event.reason}`));
  const attempts: number[] = [];
  session.on("structurePending", (event) => { events.push("pending"); attempts.push(event.attempt); });
  session.on("structureEnded", () => events.push("ended"));
  return { session, users: joined.map((entry) => entry.user.id), joined, events, attempts };
}

function type(session: FileSession, userId: string, text: string, clientId: number): Promise<void> {
  return openTestClient(session.replica!.joinPayload(), session.sourceBytes!, clientId).then((client) => {
    client.edit(text);
    const update = client.encodeStateAsUpdate(session.replica!.encodeStateVector());
    client.destroy();
    expect(session.applyUpdate(userId, update).accepted).toBe(true);
  });
}

function savedCell(h: Harness, row: number): string {
  const workbook = openWorkbook(h.host.files.get("file1")!.bytes.slice());
  try {
    return workbook.cell(0, row, 0).input;
  } finally {
    workbook.dispose();
  }
}

test("a row insert keeps unsaved edits, is saved and makes everyone rejoin", async () => {
  const h = makeHarness();
  const { session, users, events, attempts } = await open(h, ["ann", "bob"]);
  await type(session, users[1]!, "typed by bob", 71);
  const generation = session.baselineGeneration;
  const edit = session.applyStructure(users[0]!, generation, INSERT);
  await h.clock.flush();
  session.structureReady(users[1]!, attempts[0]!);
  await edit;
  expect(events).toEqual(["pending", "rejoin structure"]);
  expect(session.baselineGeneration).toBe(generation + 1);
  expect(session.dirty).toBe(false);
  expect(savedCell(h, 25)).not.toBe("typed by bob");
  expect(savedCell(h, 26)).toBe("typed by bob");
  await type(session, users[1]!, "after", 72);
  await session.requestSave(users[1]!);
  expect(savedCell(h, 25)).toBe("after");
});

test("an editor who has not sent everything blocks the edit", async () => {
  const h = makeHarness();
  const { session, users, events } = await open(h, ["ann", "bob"]);
  const before = session.sourceBytes;
  const edit = session.applyStructure(users[0]!, session.baselineGeneration, INSERT).catch((error) => error.kind);
  await h.clock.flush();
  await h.clock.advance(STRUCTURE_READY_MS);
  expect(await edit).toBe("othersBusy");
  expect(events).toEqual(["pending", "ended"]);
  expect(session.sourceBytes).toBe(before);
  await type(session, users[1]!, "still works", 73);
});

test("a late answer to one edit does not let the next one through", async () => {
  const h = makeHarness();
  const { session, users, attempts } = await open(h, ["ann", "bob"]);
  const start = () => session.applyStructure(users[0]!, session.baselineGeneration, INSERT).catch((error) => error.kind);
  const first = start();
  await h.clock.flush();
  await h.clock.advance(STRUCTURE_READY_MS);
  expect(await first).toBe("othersBusy");
  const second = start();
  await h.clock.flush();
  session.structureReady(users[1]!, attempts[0]!);
  await h.clock.advance(STRUCTURE_READY_MS);
  expect(await second).toBe("othersBusy");
  expect(attempts[1]).not.toBe(attempts[0]);
});

test("refused and stale edits change nothing", async () => {
  const h = makeHarness();
  const { session, users, events } = await open(h, ["ann"]);
  const generation = session.baselineGeneration;
  const refused = await session.applyStructure(users[0]!, generation, [{ type: "removeSheet", index: 99 }]).catch((error) => error.kind);
  expect(refused).toBe("editRefused");
  expect(await session.applyStructure(users[0]!, generation - 1, INSERT).catch((error) => error.kind)).toBe("stale");
  expect(events).toEqual(["pending", "ended"]);
  expect(session.baselineGeneration).toBe(generation);
  expect(h.putCount()).toBe(0);
});

test("a journal restores edits typed after a structural edit", async () => {
  const journalDir = mkdtempSync(join(tmpdir(), "bo-structure-"));
  try {
    const h = makeHarness({ journalDir });
    const { session, users } = await open(h, ["ann"]);
    await session.applyStructure(users[0]!, session.baselineGeneration, INSERT);
    await type(session, users[0]!, "not saved", 74);
    const journal = (await import("./journal")).FileJournal;
    const data = new journal(journalDir, session.fileKey).read();
    expect(data?.source).toEqual(Buffer.from(session.sourceBytes!));
    expect(data?.updates.length).toBe(1);
    expect([data?.itemVersion, ...(data?.writtenVersions ?? [])]).toContain(session.itemVersion);
  } finally {
    rmSync(journalDir, { recursive: true, force: true });
  }
});

test("an editor whose page is still loading does not block the edit", async () => {
  const h = makeHarness();
  const { session, users, events } = await open(h, ["ann"]);
  addToken(h, "bob", "bob");
  await h.registry.join({ hostId: "testhost", wopiSrc: SRC, accessToken: "bob", accessTokenTtl: 0, mode: "edit" });
  await session.applyStructure(users[0]!, session.baselineGeneration, INSERT);
  expect(events).toEqual(["pending", "rejoin structure"]);
});

test("a structural edit does not overwrite a file that another application changed", async () => {
  const h = makeHarness();
  const { session, users, events } = await open(h, ["ann"]);
  const file = h.host.files.get("file1")!;
  const outside = file.bytes.slice();
  file.bytes = outside;
  file.version += 1;
  file.itemVersion = "outside";
  expect(await session.applyStructure(users[0]!, session.baselineGeneration, INSERT).catch((error) => error.kind)).toBe("stale");
  expect(events).toContain("rejoin sourceChanged");
  expect(h.putCount()).toBe(0);
  expect(file.bytes).toBe(outside);
  expect(session.itemVersion).toBe("outside");
  await session.applyStructure(users[0]!, session.baselineGeneration, INSERT);
  expect(h.putCount()).toBe(1);
});

test("a structural edit the host has not stored survives a crash", async () => {
  const journalDir = mkdtempSync(join(tmpdir(), "bo-structure-"));
  try {
    const h = makeHarness({ journalDir });
    const first = await open(h, ["ann"]);
    await type(first.session, first.users[0]!, "moved", 75);
    await first.session.requestSave(first.users[0]!);
    const putFile = h.hostClient.putFile;
    h.hostClient.putFile = async () => { throw new Error("host down"); };
    await first.session.applyStructure(first.users[0]!, first.session.baselineGeneration, INSERT);
    expect(first.session.dirty).toBe(true);
    first.session.abandon();
    h.hostClient.putFile = putFile;
    h.host.files.get("file1")!.lock = null;
    const { session, users } = await open(h, ["ann"]);
    expect(session).not.toBe(first.session);
    expect(users).toHaveLength(1);
    await h.clock.advance(60_000);
    expect(session.dirty).toBe(false);
    expect(savedCell(h, 26)).toBe("moved");
    await session.close();
  } finally {
    rmSync(journalDir, { recursive: true, force: true });
  }
});

test("only known structural edits are parsed", () => {
  expect(parseStructureOps([{ type: "renameSheet", sheet: 0, name: "New", extra: 1 }])).toEqual([{ type: "renameSheet", sheet: 0, name: "New" }]);
  for (const ops of [null, [], [{ type: "setCell", sheet: 0 }], [{ type: "insertRows", sheet: -1, at: 0, count: 1 }], [{ type: "addSheet", index: 0, name: "" }], Array(101).fill(INSERT[0])]) {
    expect(parseStructureOps(ops)).toBeNull();
  }
});
