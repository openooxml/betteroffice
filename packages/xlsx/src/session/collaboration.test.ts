import { beforeAll, expect, test } from 'bun:test';
import { isHostMessage, isTransferResult } from '@betteroffice/shared/office-session/protocol';
import { openWorkbook } from '../wasm/loader';
import { CollaborationProvider } from '../collaboration/provider';
import { decodeMessages } from '../collaboration/protocol';
import type { CollaborationTransport, CollaborationTransportEvent, CollaborationUpdateOrigin } from '../collaboration/types';
import type { WorkbookSession } from './client';
import type { WorkbookAck, WorkbookCommand } from './commandProtocol';
import { createWorkbookCommandState } from './commandHandlers';
import { createWorkbookCommandHost } from './commandHost';
import { createTestWorkbookSession, loadWorkbookSessionFixtures } from './testHelpers';

let bytes: Uint8Array;
beforeAll(async () => { bytes = (await loadWorkbookSessionFixtures()).fixture; });

function transports() {
  const listeners = [new Set<(event: CollaborationTransportEvent) => void>(),
    new Set<(event: CollaborationTransportEvent) => void>()];
  const frames: Uint8Array[][] = [[], []];
  const pair: CollaborationTransport[] = listeners.map((local, index) => ({
    connect() { for (const listener of local) listener({ type: 'open' }); },
    disconnect() { for (const listener of local) listener({ type: 'close' }); },
    send(data) {
      frames[index].push(data.slice());
      for (const listener of listeners[1 - index]) listener({ type: 'message', data: data.slice() });
      return true;
    },
    onEvent(listener) { local.add(listener); return () => { local.delete(listener); }; },
  }));
  return { pair, frames };
}

function whenSynced(provider: CollaborationProvider): Promise<void> {
  if (provider.synced) return Promise.resolve();
  return new Promise((resolve) => {
    const off = provider.onStatus(({ synced }) => { if (synced) { off(); resolve(); } });
  });
}

function whenAcknowledged(session: WorkbookSession, throughSeq = session.throughSeq + 1): Promise<void> {
  if (session.throughSeq >= throughSeq) return Promise.resolve();
  return new Promise((resolve) => {
    const off = session.onAck((ack) => { if (ack.throughSeq >= throughSeq) { off(); resolve(); } });
  });
}

async function quiet(progress: () => number) {
  for (let idle = 0, seen = -1; idle < 64;) {
    await new Promise((resolve) => setTimeout(resolve, 0));
    const moved = progress();
    idle = moved === seen ? idle + 1 : 0;
    seen = moved;
  }
}

async function edit(session: WorkbookSession, input: string) {
  const ticket = session.editSession!.submit('editCell', {
    payload: { args: [0, 2, 1, input] },
    frame: { sheet: 0, viewport: { x: 0, y: 0, width: 800, height: 600 }, zoom: 1, dpr: 1, generation: 1 },
  });
  expect((await ticket.ack).status).toBe('applied');
}

test('collaborative worker replicas paint initial state and serialize edits, merges and undo', async () => {
  const left = await createTestWorkbookSession(bytes, undefined, { collaborative: true, clientId: 101 });
  let right: WorkbookSession | undefined;
  const providers: CollaborationProvider[] = [];
  let hold = false;
  const delayed: (() => void)[] = [];
  let held: { count: number; resolve(): void } | undefined;
  const whenHeld = (count: number) => new Promise<void>((resolve) => {
    if (delayed.length >= count) resolve();
    else held = { count, resolve };
  });
  try {
    expect(left.replica).toBeDefined();
    await edit(left, 'seed');
    const initialUpdate = await left.replica!.async.encodeStateAsUpdate();
    right = await createTestWorkbookSession(bytes, (transport) => ({ ...transport,
      post(message, transfer) {
        if (hold && isHostMessage(message) && message.kind === 'reply' && message.ok &&
          message.value && typeof message.value === 'object' && 'outcomes' in message.value) {
          delayed.push(() => transport.post(message, transfer));
          if (held && delayed.length >= held.count) { held.resolve(); held = undefined; }
        } else transport.post(message, transfer);
      },
    }), {
      collaborative: true, clientId: 202, initialUpdate,
      initialViewport: { width: 800, height: 600, zoom: 1, dpr: 1, requestGeneration: 0 },
    });
    expect(right.initialPaint?.frame.displayList.commands.some((command) =>
      command.op === 'text' && command.text === 'seed')).toBe(true);
    expect(right.initialPaint?.frame.version).toBe(right.confirmedBasis.version);
    const wire = transports();
    providers.push(new CollaborationProvider(left.replica!, wire.pair[0]),
      new CollaborationProvider(right.replica!, wire.pair[1]));
    const acks: number[] = [];
    const remotePaints: WorkbookAck[] = [];
    const updates: CollaborationUpdateOrigin[] = [];
    right.replica!.onUpdate((_, origin) => updates.push(origin));
    right.onAck((ack) => {
      acks.push(ack.throughSeq);
      if (ack.frame) remotePaints.push(ack);
    });
    const synced = Promise.all(providers.map(whenSynced));
    for (const provider of providers) provider.connect();
    await synced;
    await Promise.all([left.call.version(), right.call.version()]);
    await quiet(() => wire.frames[0].length + wire.frames[1].length + left.throughSeq + right!.throughSeq);
    expect(providers.every((provider) => provider.synced)).toBe(true);
    const remoteUpdates = () => wire.frames[1].flatMap((frame) => decodeMessages(frame))
      .filter((message) => message.type === 'update').length;
    const before = remoteUpdates();
    const received = updates.length;
    const paints = remotePaints.length;
    let merged = whenAcknowledged(right);
    await edit(left, 'local');
    await merged;
    expect((await right.call.cellInputs(0, 'B3')).cells[0][0].input).toBe('local');
    expect(updates.slice(received)).toEqual(['remote']);
    expect(remoteUpdates()).toBe(before);
    expect(remotePaints.length).toBeGreaterThan(paints);
    expect(remotePaints.slice(paints).some((ack) => ack.frame && ack.frame.version === ack.version &&
      ack.frame.coversThroughSeq === ack.throughSeq && ack.frame.displayList.commands.some((command) =>
        command.op === 'text' && command.text === 'local'))).toBe(true);
    merged = whenAcknowledged(right);
    const undo = left.editSession!.submit('undo', { payload: { args: [] } });
    expect((await undo.ack).status).toBe('applied');
    await merged;
    expect((await right.call.cellInputs(0, 'B3')).cells[0][0].input).toBe('seed');
    expect(remoteUpdates()).toBe(before);
    const concurrent = Promise.all([whenAcknowledged(left, left.throughSeq + 2),
      whenAcknowledged(right, right.throughSeq + 2)]);
    await Promise.all([edit(left, 'left'), edit(right, 'right')]);
    await concurrent;
    expect(updates).toContain('local');
    expect((await left.call.cellInputs(0, 'B3')).cells).toEqual((await right.call.cellInputs(0, 'B3')).cells);
    hold = true;
    const accepted = acks.length;
    const queued = whenAcknowledged(right, right.throughSeq + 2);
    await edit(left, 'queued remote');
    await whenHeld(1);
    merged = whenAcknowledged(left);
    const local = edit(right, 'queued local');
    await whenHeld(2);
    expect(delayed).toHaveLength(2);
    expect(acks).toHaveLength(accepted);
    hold = false;
    for (const reply of delayed.splice(0)) reply();
    await Promise.all([local, queued, merged]);
    await Promise.all([left.call.version(), right.call.version()]);
    expect((await left.call.cellInputs(0, 'B3')).cells).toEqual((await right.call.cellInputs(0, 'B3')).cells);
    const structural = right.editSession!.submit('applyOps', {
      payload: { args: [[{ type: 'insertRows', sheet: 0, at: 0, count: 1 }]] },
    });
    expect(await structural.ack).toMatchObject({ status: 'refused', reason: 'unsupported' });
    const calculation = right.editSession!.submit('editCell', {
      payload: { args: [0, 2, 1, 'fixed'], calculation: { nowSerial: 0, randSeed: 1 } },
    });
    expect(await calculation.ack).toMatchObject({ status: 'refused', reason: 'unsupported' });
    await expect(right.replica!.async.applyUpdate(Uint8Array.of(0xff))).rejects.toThrow('invalid-update');
    expect(right.failure).toBeUndefined();
    merged = whenAcknowledged(left);
    await edit(right, 'after refusal');
    await merged;
    expect((await left.call.cellInputs(0, 'B3')).cells).toEqual((await right.call.cellInputs(0, 'B3')).cells);
    expect(acks.every((seq, index) => index === 0 || seq === acks[index - 1] + 1)).toBe(true);
    expect(right.throughSeq).toBe(acks[acks.length - 1]);
  } finally {
    for (const provider of providers) provider.destroy();
    await left.dispose();
    await right?.dispose();
  }
});

test('a burst of remote updates lands in one worker command', async () => {
  const left = await createTestWorkbookSession(bytes, undefined, { collaborative: true, clientId: 111 });
  const right = await createTestWorkbookSession(bytes, undefined, { collaborative: true, clientId: 112 });
  try {
    const updates: Uint8Array[] = [];
    left.replica!.onUpdate((update, origin) => { if (origin === 'local') updates.push(update); });
    for (const [col, input] of [[1, 'one'], [2, 'two'], [3, 'three'], [1, 'four']] as const) {
      const ticket = left.editSession!.submit('editCell', { payload: { args: [0, 2, col, input] } });
      expect((await ticket.ack).status).toBe('applied');
    }
    expect(updates).toHaveLength(4);
    const seq = right.throughSeq;
    const chunks = right.replica!.async.applyUpdateChunks!;
    await chunks([updates[0]!, updates[1]!]);
    expect(right.throughSeq).toBe(seq + 1);
    await expect(chunks([updates[2]!, Uint8Array.of(0xff), updates[3]!])).rejects.toThrow('invalid-update');
    expect(right.failure).toBeUndefined();
    expect(right.throughSeq).toBe(seq + 2);
    expect((await right.call.cellInputs(0, 'B3:D3')).cells[0].map((cell) => cell.input)).toEqual(['one', 'two', 'three']);
    await expect(chunks([Uint8Array.of(0xff), updates[3]!])).rejects.toThrow('invalid-update');
    expect((await right.call.cellInputs(0, 'B3')).cells[0][0].input).toBe('one');
    await chunks([updates[3]!]);
    expect(right.failure).toBeUndefined();
    expect((await right.call.cellInputs(0, 'B3:D3')).cells).toEqual((await left.call.cellInputs(0, 'B3:D3')).cells);
  } finally {
    await left.dispose();
    await right.dispose();
  }
});

test('collaborative worker replicas sync freeze panes and undo', async () => {
  const left = await createTestWorkbookSession(bytes, undefined, { collaborative: true, clientId: 301 });
  const right = await createTestWorkbookSession(bytes, undefined, { collaborative: true, clientId: 302 });
  const wire = transports();
  const providers = [
    new CollaborationProvider(left.replica!, wire.pair[0]),
    new CollaborationProvider(right.replica!, wire.pair[1]),
  ];
  try {
    const synced = Promise.all(providers.map(whenSynced));
    for (const provider of providers) provider.connect();
    await synced;
    expect(await left.call.sheetView(0)).toMatchObject({ frozenRows: 0, frozenCols: 0, frozenHeight: 0 });
    expect(await right.call.sheetView(0)).toMatchObject({ frozenRows: 0, frozenCols: 0, frozenHeight: 0 });

    let merged = whenAcknowledged(right);
    const freeze = left.editSession!.submit('applyOps', {
      payload: {
        args: [[{ type: 'setFreezePane', sheet: 0, pane: { rows: 1, cols: 0, top_left: { row: 1, col: 0 } } }]],
      },
    });
    expect((await freeze.ack).status).toBe('applied');
    await merged;
    const leftFrozen = await left.call.sheetView(0);
    const rightFrozen = await right.call.sheetView(0);
    expect(leftFrozen).toMatchObject({ frozenRows: 1, frozenCols: 0 });
    expect(leftFrozen.frozenHeight).toBeGreaterThan(0);
    expect(rightFrozen).toMatchObject({
      frozenRows: leftFrozen.frozenRows,
      frozenCols: leftFrozen.frozenCols,
      frozenWidth: leftFrozen.frozenWidth,
      frozenHeight: leftFrozen.frozenHeight,
    });

    merged = whenAcknowledged(right);
    const undo = left.editSession!.submit('undo', { payload: { args: [] } });
    expect((await undo.ack).status).toBe('applied');
    await merged;
    expect(await left.call.sheetView(0)).toMatchObject({ frozenRows: 0, frozenCols: 0, frozenHeight: 0 });
    expect(await right.call.sheetView(0)).toMatchObject({ frozenRows: 0, frozenCols: 0, frozenHeight: 0 });
  } finally {
    for (const provider of providers) provider.destroy();
    await left.dispose();
    await right.dispose();
  }
});

test('collaborative worker replicas sync cell merges and undo', async () => {
  const left = await createTestWorkbookSession(bytes, undefined, { collaborative: true, clientId: 401 });
  const right = await createTestWorkbookSession(bytes, undefined, { collaborative: true, clientId: 402 });
  const wire = transports();
  const providers = [
    new CollaborationProvider(left.replica!, wire.pair[0]),
    new CollaborationProvider(right.replica!, wire.pair[1]),
  ];
  const range = { start: { row: 29, col: 0 }, end: { row: 30, col: 1 } };
  const mergedRanges = async (session: WorkbookSession) => {
    const geometry = await session.call.cellGeometry(0, range.start.row, range.start.col);
    const frame = await session.call.frame({
      x: geometry.scrollPosition.x, y: geometry.scrollPosition.y, width: 800, height: 600,
    }, { sheet: 0 });
    return (frame.mergedRanges ?? []).filter((merged) =>
      merged.start.row <= range.end.row && range.start.row <= merged.end.row &&
      merged.start.col <= range.end.col && range.start.col <= merged.end.col);
  };
  try {
    const synced = Promise.all(providers.map(whenSynced));
    for (const provider of providers) provider.connect();
    await synced;
    expect(await mergedRanges(left)).toEqual([]);
    expect(await mergedRanges(right)).toEqual([]);
    for (const type of ['mergeCells', 'unmergeCells'] as const) {
      let merged = whenAcknowledged(right);
      const edit = left.editSession!.submit('applyOps', {
        payload: { args: [[{ type, sheet: 0, range }]] },
      });
      expect((await edit.ack).status).toBe('applied');
      await merged;
      const expected = type === 'mergeCells' ? [range] : [];
      expect(await mergedRanges(left)).toEqual(expected);
      expect(await mergedRanges(right)).toEqual(expected);

      merged = whenAcknowledged(right);
      const undo = left.editSession!.submit('undo', { payload: { args: [] } });
      expect((await undo.ack).status).toBe('applied');
      await merged;
      const undone = type === 'mergeCells' ? [] : [range];
      expect(await mergedRanges(left)).toEqual(undone);
      expect(await mergedRanges(right)).toEqual(undone);

      merged = whenAcknowledged(right);
      const redo = left.editSession!.submit('redo', { payload: { args: [] } });
      expect((await redo.ack).status).toBe('applied');
      await merged;
      expect(await mergedRanges(right)).toEqual(expected);
      const refused = left.editSession!.submit('applyOps', {
        payload: { args: [[{ type, sheet: 0, range: { start: { row: 1_048_576, col: 0 }, end: { row: 1_048_576, col: 1 } } }]] },
      });
      expect((await refused.ack).status).toBe('refused');
      expect(await mergedRanges(left)).toEqual(expected);
    }
  } finally {
    for (const provider of providers) provider.destroy();
    await left.dispose();
    await right.dispose();
  }
});

test('a defined name set on one replica lists and recalculates on the other', async () => {
  const left = await createTestWorkbookSession(bytes, undefined, { collaborative: true, clientId: 711 });
  const right = await createTestWorkbookSession(bytes, undefined, { collaborative: true, clientId: 712 });
  const wire = transports();
  const providers = [
    new CollaborationProvider(left.replica!, wire.pair[0]),
    new CollaborationProvider(right.replica!, wire.pair[1]),
  ];
  const submit = (session: WorkbookSession, ops: unknown[]) =>
    session.editSession!.submit('applyOps', { payload: { args: [ops] } }).ack;
  const listed = async (session: WorkbookSession) =>
    (await session.call.listDefinedNames({ scope: null })).items.map((item) => item.name);
  const value = async (session: WorkbookSession) => {
    const read = await session.call.readCells({ ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1', a1: 'B3' } }] });
    if (!read.ok) throw new Error(read.failure.message);
    return read.ranges[0].cells[0][0].value;
  };
  try {
    const synced = Promise.all(providers.map(whenSynced));
    for (const provider of providers) provider.connect();
    await synced;
    await quiet(() => wire.frames[0].length + wire.frames[1].length + left.throughSeq + right.throughSeq);

    let merged = whenAcknowledged(left);
    await edit(right, '=Shared*2');
    await merged;
    expect(await value(right)).toMatchObject({ kind: 'error', value: '#NAME?' });

    merged = whenAcknowledged(right);
    expect(await submit(left, [{ type: 'setDefinedName', name: 'Shared', refers_to: '21' }]))
      .toMatchObject({ status: 'applied' });
    await merged;
    expect(await listed(right)).toContain('Shared');
    expect(await value(right)).toEqual({ kind: 'number', value: 42 });

    merged = whenAcknowledged(right);
    expect(await submit(left, [{ type: 'setDefinedName', name: 'Shared', refers_to: '5' }]))
      .toMatchObject({ status: 'applied' });
    await merged;
    expect(await value(right)).toEqual({ kind: 'number', value: 10 });

    merged = whenAcknowledged(left);
    expect(await submit(right, [{ type: 'deleteDefinedName', name: 'Shared' }])).toMatchObject({ status: 'applied' });
    await merged;
    expect(await listed(left)).not.toContain('Shared');
    expect(await value(left)).toMatchObject({ kind: 'error', value: '#NAME?' });

    expect(await submit(left, [{ type: 'setDefinedNames', defined_names: [] }]))
      .toMatchObject({ status: 'refused', reason: 'unsupported' });
    expect(left.failure).toBeUndefined();
    expect(right.failure).toBeUndefined();
  } finally {
    for (const provider of providers) provider.destroy();
    await left.dispose();
    await right.dispose();
  }
});

test('a sheet appended on one replica joins the other catalog and its undo refuses a peer edit', async () => {
  const left = await createTestWorkbookSession(bytes, undefined, { collaborative: true, clientId: 701 });
  const right = await createTestWorkbookSession(bytes, undefined, { collaborative: true, clientId: 702 });
  const wire = transports();
  const providers = [
    new CollaborationProvider(left.replica!, wire.pair[0]),
    new CollaborationProvider(right.replica!, wire.pair[1]),
  ];
  const catalog = (session: WorkbookSession) => (session.editState.sheets ?? []).map((sheet) => sheet.name);
  const submit = (session: WorkbookSession, ops: unknown[]) =>
    session.editSession!.submit('applyOps', { payload: { args: [ops] } }).ack;
  try {
    const synced = Promise.all(providers.map(whenSynced));
    for (const provider of providers) provider.connect();
    await synced;
    await quiet(() => wire.frames[0].length + wire.frames[1].length + left.throughSeq + right.throughSeq);
    const names = (await left.call.sheets()).map((sheet) => sheet.name);
    const end = names.length;

    let merged = whenAcknowledged(right);
    expect(await submit(left, [{ type: 'addSheet', index: end, name: 'Appended' }])).toMatchObject({ status: 'applied' });
    await merged;
    expect(catalog(left)).toEqual([...names, 'Appended']);
    expect(catalog(right)).toEqual([...names, 'Appended']);

    const appended = right.editState.sheets![end].id;
    merged = whenAcknowledged(left);
    expect(await submit(right, [{ type: 'setCell', sheet: end, at: { row: 0, col: 0 },
      cell: { value: { kind: 'text', value: 'from the peer' }, formula: null, style: null } }])).toMatchObject({ status: 'applied' });
    await merged;
    expect((await left.call.cellInputs(end, 'A1')).cells[0][0].input).toBe('from the peer');
    expect(appended).toBeString();

    expect(await submit(right, [{ type: 'addSheet', index: 0, name: 'Early' }]))
      .toMatchObject({ status: 'refused', reason: 'unsupported' });
    expect(catalog(right)).toEqual([...names, 'Appended']);

    const refused = left.editSession!.submit('undo', { payload: { args: [] } });
    expect(await refused.ack).toMatchObject({ status: 'refused', reason: 'unsupported', committed: false });
    expect(catalog(left)).toEqual([...names, 'Appended']);
    expect((await right.call.cellInputs(end, 'A1')).cells[0][0].input).toBe('from the peer');
    expect(left.failure).toBeUndefined();
    expect(right.failure).toBeUndefined();
  } finally {
    for (const provider of providers) provider.destroy();
    await left.dispose();
    await right.dispose();
  }
});

test('hyperlink edit limits have the same refusal on the main thread and worker', async () => {
  const main = openWorkbook(bytes, { collaborative: true, clientId: 501 });
  const worker = await createTestWorkbookSession(bytes, undefined, { collaborative: true, clientId: 502 });
  const identity = { session: 'hyperlink-limits', incarnation: 'main' };
  const selected = { sheetId: main.sheetInfo().sheetIds[0], range: { kind: 'a1' as const, a1: 'A1' } };
  const state = createWorkbookCommandState(identity, { epoch: 1, version: main.version() },
    selected, main.sheetInfo().sheetIds);
  const host = createWorkbookCommandHost({ handle: main, state,
    frame: () => { throw new Error('Unexpected frame'); } });
  const op = (row: number) => ({
    type: 'setHyperlink', sheet: 0,
    hyperlink: { range: { start: { row, col: 25 }, end: { row, col: 25 } }, location: 'Data!A1' },
  });
  const sendMain = async (seq: number, ops: unknown[]) => {
    const reply = await host.command({ ...identity, seq, basis: { epoch: 1, version: main.version() },
      kind: 'applyOps', payload: { args: [ops] } } as WorkbookCommand);
    return (isTransferResult(reply) ? reply.value : reply).statuses[0];
  };
  const sendWorker = (ops: unknown[]) => worker.editSession!.submit('applyOps', {
    payload: { args: [ops] },
  }).ack;
  try {
    const fill = Array.from({ length: 4096 }, (_, row) => op(row));
    expect(await sendMain(1, fill)).toMatchObject({ status: 'applied' });
    expect(await sendWorker(fill)).toMatchObject({ status: 'applied' });
    const beforeMain = main.encodeStateAsUpdate();
    const beforeWorker = await worker.replica!.async.encodeStateAsUpdate();
    expect(await sendMain(2, [op(4096)]))
      .toMatchObject({ status: 'refused', reason: 'limit-exceeded', committed: false });
    expect(await sendWorker([op(4096)]))
      .toMatchObject({ status: 'refused', reason: 'limit-exceeded', committed: false });
    expect(main.encodeStateAsUpdate()).toEqual(beforeMain);
    expect(await worker.replica!.async.encodeStateAsUpdate()).toEqual(beforeWorker);
    expect(worker.failure).toBeUndefined();
    expect(await sendMain(3, [{
      type: 'removeHyperlink', sheet: 0, range: op(0).hyperlink.range,
    }])).toMatchObject({ status: 'applied' });
    expect(await sendWorker([{
      type: 'removeHyperlink', sheet: 0, range: op(0).hyperlink.range,
    }])).toMatchObject({ status: 'applied' });
    expect(await sendMain(4, [op(4096)])).toMatchObject({ status: 'applied' });
    expect(await sendWorker([op(4096)])).toMatchObject({ status: 'applied' });
  } finally {
    main.dispose();
    await worker.dispose();
  }
}, 70_000);
