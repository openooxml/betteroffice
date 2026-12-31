import { beforeAll, expect, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import type { CommandStatus, WorkbookAck, WorkbookCommand } from '@betteroffice/xlsx/worker';
import { isTransferResult } from '@betteroffice/shared/office-session/protocol';
import { createWorkbookCommandState } from '../../../xlsx/src/session/commandHandlers';
import { createWorkbookCommandHost } from '../../../xlsx/src/session/commandHost';
import { numbersWorkbook } from '../../../xlsx/src/session/testHelpers';
import { initWasm, openWorkbook } from '../../../xlsx/src/wasm/loader';
import { createPeerlessWorkerInputCoordinator } from '../commands/peerlessWorkerInputCoordinator';

beforeAll(async () => {
  await initWasm(await readFile(new URL('../../../xlsx/src/wasm/generated/xlsx_wasm_bg.wasm', import.meta.url)));
});

async function draftAcrossCommands(acknowledged: number, inFlight: number, refused = false) {
  const collaborative = inFlight > 0 || refused;
  const handle = openWorkbook(await numbersWorkbook(1), collaborative ? { collaborative, clientId: 701 } : {});
  const identity = { session: 'book', incarnation: 'worker' };
  const basis = { epoch: 1, version: handle.version() };
  const { sheetIds } = handle.sheetInfo();
  const target = { sheetId: sheetIds[0], range: { kind: 'a1' as const, a1: 'A1' } };
  const state = createWorkbookCommandState(identity, basis, { ...target, range: { kind: 'a1', a1: 'B1' } }, sheetIds);
  state.collaborative = collaborative;
  const host = createWorkbookCommandHost({ handle, state, frame: () => { throw new Error('Unexpected frame'); } });
  const pending: { command: WorkbookCommand; resolve(status: CommandStatus): void }[] = [];
  const listeners = new Set<(ack: WorkbookAck) => void>();
  const session = {
    commandIdentity: identity, confirmedBasis: basis, throughSeq: 0,
    submit(command: WorkbookCommand) {
      return new Promise<CommandStatus>((resolve) => { pending.push({ command, resolve }); });
    },
    onAck(listener: (ack: WorkbookAck) => void) {
      listeners.add(listener);
      return () => { listeners.delete(listener); };
    },
    save: async () => handle.save(), whenPresented: async () => {},
  };
  const held: (() => void)[] = [];
  async function processNext(hold = false) {
    const { command, resolve } = pending.shift()!;
    const result = await host.command(command);
    const ack = isTransferResult(result) ? result.value : result;
    const release = () => {
      session.throughSeq = ack.throughSeq;
      for (const listener of listeners) listener({ throughSeq: ack.throughSeq, version: ack.version, statuses: ack.statuses });
      resolve(ack.statuses[0]);
    };
    if (hold) held.push(release);
    else release();
    return command;
  }
  let after: number | null = null;
  const coordinator = createPeerlessWorkerInputCoordinator({
    session: () => session, generation: () => 1, isReady: () => true, seal: () => ({}), sync() {},
    target: () => target, draftTarget: () => target, dependency: () => after,
  });
  try {
    const dependency = refused
      ? coordinator.command({ kind: 'applyOps', payload: { args: [[{ type: 'insertRows', sheet: 0, at: 0, count: 1 }]] } })
      : coordinator.command({ kind: 'select', payload: { selection: target } });
    after = dependency.seq;
    expect(after).toBe(1);
    const draft = { generation: 1, sheet: 0, row: 0, col: 0, source: 'cell' as const, value: 'b' };
    coordinator.setDraft(draft);
    await processNext();
    if (refused) await expect(dependency.result).rejects.toMatchObject({
      status: { status: 'refused', reason: 'unsupported' },
    });
    else expect((await dependency.result).status).toBe('applied');

    for (let i = 0; i < acknowledged; i++) {
      const refresh = coordinator.command({ kind: 'applyOps', payload: { toolbar: { id: 'refreshProposals', args: null } } });
      await processNext();
      expect((await refresh.result).status).toBe('applied');
    }
    const updates: Promise<CommandStatus>[] = [];
    if (inFlight) {
      const update = handle.encodeStateAsUpdate(handle.encodeStateVector());
      for (let i = 0; i < inFlight; i++) {
        updates.push(coordinator.command({ kind: 'applyUpdate', payload: { update } }).result);
        await processNext(true);
      }
    }
    expect(coordinator.throughSeq).toBe(1 + acknowledged);
    expect(state.throughSeq).toBe(1 + acknowledged + inFlight);
    expect(held).toHaveLength(inFlight);
    expect(state.statuses.size).toBe(256);
    expect(state.statuses.has(1)).toBe(false);
    expect(coordinator.draft).toEqual(draft);
    expect(handle.cell(0, 0, 0).input).toBe('0');
    const edit = coordinator.submit({ ...draft, value: 'be' });
    if (inFlight) expect(edit.seq).toBeNull();
    for (const release of held) release();
    await Promise.all(updates);
    const command = await processNext();
    expect(command.afterSeq).toBe(refused ? 1 : undefined);
    if (refused) await expect(edit.result).rejects.toMatchObject({
      status: { status: 'cancelled', reason: 'dependency-refused', committed: false },
    });
    else expect(await edit.result).toMatchObject({ status: 'applied', committed: true });
    expect(handle.cell(0, 0, 0).input).toBe(refused ? '0' : 'be');
  } finally {
    coordinator.retire();
    handle.dispose();
  }
}

test('a draft survives 260 commands after its selection is applied', () => draftAcrossCommands(260, 0));
test('a draft survives 192 acknowledged commands with 64 more in flight', () => draftAcrossCommands(192, 64));
test('a draft still depends on a refused command after 260 more commands', () => draftAcrossCommands(260, 0, true));
