import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, beforeEach, expect, spyOn, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import * as xlsx from '@betteroffice/xlsx';
import { XLSX_MAX_COLUMNS, XLSX_MAX_ROWS } from '@betteroffice/xlsx/collaboration';
import type { CommandStatus, OpenWorkbookSessionOptions, WorkbookCommand, WorkbookCommandSelection } from '@betteroffice/xlsx/worker';
import { isClientMessage, isHostMessage } from '@betteroffice/shared/office-session';
import { capturedWorkbookCommand, createTestWorkbookSession, numbersWorkbook } from '../../../xlsx/src/session/testHelpers';
import { initWasm } from '../../../xlsx/src/wasm/loader';
import { workerFrames } from '../__fixtures__/workerFrames';
import { isMacPlatform } from '../commands/descriptors';
import type { XlsxAsyncEditorApi } from './createAsyncEditorApi';
import { editableWorkbookSessionBackend } from './useEditableSessionWorkbook';
import { XlsxWorkerEditor } from './XlsxWorkerEditor';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, render } = await import('@testing-library/react');

const restore: (() => void)[] = [];
let frames: ReturnType<typeof workerFrames<XlsxAsyncEditorApi>>;
let sessionToDispose: xlsx.WorkbookSession | undefined;

beforeAll(async () => {
  await initWasm(await readFile(new URL('../../../xlsx/src/wasm/generated/xlsx_wasm_bg.wasm', import.meta.url)));
});

beforeEach(() => {
  frames = workerFrames<XlsxAsyncEditorApi>(act, restore);
  const resize = globalThis.ResizeObserver;
  globalThis.ResizeObserver = class { observe() {} unobserve() {} disconnect() {} } as unknown as typeof ResizeObserver;
  restore.push(() => {
    globalThis.ResizeObserver = resize;
  });
  for (const [key, value] of [['clientWidth', 800], ['clientHeight', 600]] as const) {
    const original = Object.getOwnPropertyDescriptor(HTMLElement.prototype, key);
    Object.defineProperty(HTMLElement.prototype, key, { configurable: true, get: () => value });
    restore.push(() => {
      if (original) Object.defineProperty(HTMLElement.prototype, key, original);
      else Reflect.deleteProperty(HTMLElement.prototype, key);
    });
  }
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
    save() {}, restore() {}, setTransform() {}, beginPath() {}, rect() {}, clip() {},
  } as unknown as CanvasRenderingContext2D);
  const paint = spyOn(xlsx, 'paintDisplayList').mockImplementation(() => {});
  restore.push(() => context.mockRestore(), () => paint.mockRestore());
});

afterEach(async () => {
  frames.abort();
  try {
    await act(async () => { cleanup(); });
    await sessionToDispose?.dispose();
  } finally {
    sessionToDispose = undefined;
    for (const reset of restore.splice(0).reverse()) reset();
  }
});
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

const paintFrames = () => frames.paint();

type CommandMatch = (command: WorkbookCommand) => boolean;

const toolbar = (id: string): CommandMatch => (command) =>
  command.kind === 'applyOps' && 'toolbar' in command.payload && command.payload.toolbar.id === id;
const edit = (value: string, col = 0): CommandMatch => (command) =>
  command.kind === 'editCell' && command.payload.args[1] === 0 &&
  command.payload.args[2] === col && command.payload.args[3] === value;

async function workbookWithSheet(change: (xml: string) => string) {
  const zip = await JSZip.loadAsync(await numbersWorkbook(1));
  const sheet = 'xl/worksheets/sheet1.xml';
  zip.file(sheet, change(await zip.file(sheet)!.async('string')));
  return zip.generateAsync({ type: 'uint8array' });
}

function selectColumn(view: ReturnType<typeof render>, col: number, shiftKey = false) {
  const header = view.getByTestId('xlsx-column-headers').querySelector(`[data-col="${col}"]`)!;
  fireEvent.mouseDown(header, { button: 0, shiftKey });
}

async function mount(selection: 'columnA' | 'A1' | 'B1' | 'B2', bytes?: Uint8Array,
  options?: OpenWorkbookSessionOptions, proposalsAvailable = false) {
  bytes ??= await numbersWorkbook(1);
  const calls = new Map<number, WorkbookCommand>();
  const findCommand = (match: CommandMatch, seq?: number, commands = calls.values()) =>
    [...commands].find((item) => (seq === undefined || item.seq === seq) && match(item));
  const statuses = new Map<number, CommandStatus>();
  const { when, notify } = frames;
  const describe = (event: string, match: CommandMatch, seq?: number) => () => {
    const target = seq ?? findCommand(match)?.seq;
    return target === undefined ? `a matching worker command for ${event}` : `worker ${event} for seq ${target}`;
  };
  let held: Map<WorkbookCommand, () => void> | undefined;
  const session = await createTestWorkbookSession(bytes, (transport) => ({
    ...transport,
    listen: (listener) => transport.listen((message) => {
      if (isClientMessage(message) && message.kind === 'call') {
        const command = capturedWorkbookCommand(message);
        if (command) calls.set(message.id, command);
      }
      listener(message);
    }),
    post(message, transfer) {
      const command = isHostMessage(message) && message.kind === 'reply' ? calls.get(message.id) : undefined;
      if (held && command) {
        held.set(command, () => transport.post(message, transfer));
        notify();
      } else transport.post(message, transfer);
    },
  }), { ...options, includeEditState: true });
  sessionToDispose = session;
  restore.push(session.onFailure(frames.onError));
  restore.push(session.onAck((ack) => {
    for (const status of ack.statuses) statuses.set(status.seq, status);
    notify();
  }));
  const selected = (range: WorkbookCommandSelection['range']) =>
    frames.until(() => Bun.deepEquals(session.selection?.range, range) ? session.selection : undefined,
      `selection ${JSON.stringify(range)}`);
  const open = spyOn(editableWorkbookSessionBackend, 'open').mockResolvedValue(session);
  const proposals = spyOn(xlsx, 'isProposalsAvailable').mockReturnValue(proposalsAvailable);
  restore.push(() => open.mockRestore(), () => proposals.mockRestore());
  const view = render(<XlsxWorkerEditor backend="peerless" file={bytes} showSheetHeaders
    onReady={frames.onReady} onError={frames.onError} />);
  const api = await frames.ready();

  if (selection === 'columnA') {
    selectColumn(view, 0);
  } else {
    const name = view.getByTestId('xlsx-name-box');
    fireEvent.change(name, { target: { value: selection } });
    fireEvent.keyDown(name, { key: 'Enter' });
  }
  const col = selection.startsWith('B') ? 1 : 0;
  const row = selection === 'B2' ? 1 : 0;
  await selected({ kind: 'rowCol',
    start: { row, col }, end: { row: selection === 'columnA' ? XLSX_MAX_ROWS - 1 : row, col },
  });
  await paintFrames();
  const grid = view.getByTestId('xlsx-scroll');
  act(() => { grid.focus(); });

  return {
    api, view, session, grid, selected, findCommand,
    status(match: CommandMatch, seq?: number) {
      return when(() => {
        const command = findCommand(match, seq);
        return command && statuses.get(command.seq);
      }, describe('acknowledgement', match, seq));
    },
    async withHeldReplies<T>(work: (reply: (match: CommandMatch, seq?: number) => Promise<WorkbookCommand>) => Promise<T>) {
      const replies = new Map<WorkbookCommand, () => void>();
      held = replies;
      try {
        return await work((match, seq) => when(() => findCommand(match, seq, replies.keys()), describe('reply', match, seq)));
      } finally {
        held = undefined;
        if (!session.failure) for (const release of replies.values()) release();
      }
    },
  };
}

type MountedEditor = Awaited<ReturnType<typeof mount>>;

function startDraft({ grid }: MountedEditor) {
  act(() => { grid.focus(); });
  fireEvent.keyDown(grid, { key: 'b' });
}

async function startedDraft({ view }: MountedEditor) {
  const input = await frames.mountedElement(view.container, '[data-testid="xlsx-cell-editor"]') as HTMLInputElement;
  expect(input.value).toBe('b');
  return input;
}

async function openDraft(run: MountedEditor) {
  startDraft(run);
  return startedDraft(run);
}

function commitDraft(input: HTMLInputElement, value = 'be', key = { key: 'Enter', shiftKey: false }) {
  fireEvent.change(input, { target: { value } });
  expect(fireEvent.keyDown(input, key)).toBe(false);
}

async function typeCell(run: MountedEditor, value = 'be', key = { key: 'Enter', shiftKey: false }) {
  commitDraft(await openDraft(run), value, key);
}

async function typeWhilePending<T>(run: MountedEditor, trigger: () => T, pending: CommandMatch[],
  type: (run: MountedEditor) => Promise<void> = typeCell) {
  const { result } = await run.withHeldReplies(async (reply) => {
    const result = trigger();
    for (const match of pending) await reply(match);
    await type(run);
    return { result };
  });
  return result;
}

async function cellInput(session: xlsx.WorkbookSession, address = 'A1', sheet = 0) {
  return (await session.call.cellInputs(sheet, address)).cells[0][0].input;
}

async function expectKept(run: MountedEditor, value = 'be') {
  expect(await run.status(edit(value))).toMatchObject({ status: 'applied', committed: true });
  expect(await cellInput(run.session)).toBe(value);
}

async function expectLimitRefusal(run: MountedEditor, match: CommandMatch) {
  expect(await run.status(match)).toMatchObject({ status: 'refused', reason: 'limit-exceeded' });
}

async function expectRefusalUnchanged(run: MountedEditor, trigger: (run: MountedEditor) => unknown, match: CommandMatch) {
  const { session, view } = run;
  const version = session.state.version;
  const engineVersion = session.confirmedBasis.version;
  const anchor = structuredClone(session.selection?.activeCell);
  const nameBox = view.getByTestId('xlsx-name-box') as HTMLInputElement;
  const activeAddress = nameBox.value;
  expect(anchor).toBeDefined();
  await trigger(run);
  await expectLimitRefusal(run, match);
  await paintFrames();
  expect(session.state.version).toBe(version);
  expect(session.confirmedBasis.version).toBe(engineVersion);
  expect(session.selection?.activeCell).toEqual(anchor);
  expect(nameBox.value).toBe(activeAddress);
}

async function undo(run: MountedEditor) {
  const before = run.session.throughSeq;
  expect(await run.api.commands.execute('undo', null)).toEqual({ ok: true, status: 'executed' });
  expect(await run.status((command) => command.kind === 'undo' && command.seq > before))
    .toMatchObject({ status: 'applied', committed: true });
}

test('A1 typing survives a worker refusal to bold the whole column', async () => {
  const run = await mount('columnA');
  const result = await typeWhilePending(run, () => run.api.commands.execute('bold', null), [toolbar('bold')]);
  expect(result).toMatchObject({ ok: false, failure: { code: 'edit-unsupported' } });
  await expectLimitRefusal(run, toolbar('bold'));
  await expectKept(run);
}, 20_000);

test('A1 typing survives an accepted worker bold command', async () => {
  const run = await mount('A1');
  const result = await typeWhilePending(run, () => run.api.commands.execute('bold', null), [toolbar('bold')]);
  expect(result).toEqual({ ok: true, status: 'executed' });
  expect(await run.status(toolbar('bold'))).toMatchObject({ status: 'applied', committed: true });
  await expectKept(run);
}, 20_000);

const merge = ({ api }: MountedEditor) => api.commands.execute('merge', { value: 'all' });
const deleteCells = ({ grid }: MountedEditor) => fireEvent.keyDown(grid, { key: 'Delete' });
const boldShortcut = ({ grid }: MountedEditor) =>
  fireEvent.keyDown(grid, { key: 'b', code: 'KeyB', ctrlKey: !isMacPlatform(), metaKey: isMacPlatform() });

async function typeThroughMerge(run: MountedEditor) {
  const { result } = await run.withHeldReplies(async (reply) => {
    const result = merge(run);
    await reply(toolbar('merge'));
    startDraft(run);
    await paintFrames();
    expect(run.view.queryByTestId('xlsx-cell-editor')).toBeNull();
    return { result };
  });
  commitDraft(await startedDraft(run));
  return result;
}

async function mountFormatPainter() {
  const run = await mount('A1');
  await act(async () => {
    expect(await run.api.commands.execute('paintFormat', null)).toEqual({ ok: true, status: 'executed' });
  });
  return run;
}

const formats: [string, (run: MountedEditor) => unknown, CommandMatch, (() => Promise<MountedEditor>)?][] = [
  ['Bold shortcut', boldShortcut, toolbar('bold')],
  ['fill color', ({ api }) => api.commands.execute('fillColor', { color: '#ff0000' }),
    (command) => command.kind === 'patchRangeStyle' && command.payload.args[2].fillColor === '#ff0000'],
  ['built-in number format', ({ api }) => api.commands.execute('numberFormat', { value: 'percent' }),
    (command) => command.kind === 'setNumberFormat' && command.payload.args[2] === 'percent'],
  ['custom number format', ({ api }) => api.commands.execute('numberFormat', { value: 'custom' }), toolbar('numberFormat')],
  ['format painter apply', ({ view }) => selectColumn(view, 0), (command) => {
    if (command.kind !== 'applyFormat' || !('formatToken' in command.payload)) return false;
    const { range } = command.payload.target;
    return range.kind === 'rowCol' && range.start.row === 0 && range.start.col === 0 &&
      range.end.row === XLSX_MAX_ROWS - 1 && range.end.col === 0;
  }, mountFormatPainter],
  ['merge', merge, toolbar('merge')],
];

for (const [name, trigger, match, setup = () => mount('columnA')] of formats) {
  test(`typing is kept after refused ${name}`, async () => {
    const run = await setup();
    await typeWhilePending(run, () => trigger(run), [match]);
    await expectLimitRefusal(run, match);
    await expectKept(run);
  }, 20_000);
  test(`version and anchor are unchanged after refused ${name}`, async () => {
    await expectRefusalUnchanged(await setup(), trigger, match);
  }, 20_000);
}

async function mountLargeUsedColumn() {
  const bytes = await workbookWithSheet((xml) => xml.replace('</sheetData>',
    '<row r="100001"><c r="A100001"><v>1</v></c></row></sheetData>'));
  const run = await mount('columnA', bytes);
  const { usedRange } = await run.session.call.selectionData(0, 0, 0, 'usedRange');
  expect(usedRange).toMatchObject({ top: 0, left: 0, bottom: 100_000 });
  return run;
}

test('typing is kept after Delete is refused for a large used range', async () => {
  const run = await mountLargeUsedColumn();
  await typeWhilePending(run, () => deleteCells(run), [toolbar('clear')]);
  await expectLimitRefusal(run, toolbar('clear'));
  await expectKept(run);
}, 20_000);

test('version and anchor are unchanged after refused Delete', async () => {
  await expectRefusalUnchanged(await mountLargeUsedColumn(), deleteCells, toolbar('clear'));
}, 20_000);

test('typing during an accepted merge from B2 to A1', async () => {
  const run = await mount('B2');
  fireEvent.keyDown(run.grid, { key: 'ArrowLeft', shiftKey: true });
  fireEvent.keyDown(run.grid, { key: 'ArrowUp', shiftKey: true });
  const range = { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } };
  expect((await run.selected({ kind: 'rowCol', ...range })).activeCell).toMatchObject(range.end);
  await paintFrames();

  const result = await typeThroughMerge(run);
  expect(result).toEqual({ ok: true, status: 'executed' });
  expect(await run.status(toolbar('merge'))).toMatchObject({ status: 'applied', committed: true });
  await run.status((command) => command.kind === 'editCell' && command.payload.args[3] === 'be');
  const { cells } = await run.session.call.cellInputs(0, 'A1:B2');
  const { mergedRanges: merges = [] } = await run.session.call.frame({ x: 0, y: 0, width: 800, height: 600 }, { sheet: 0 });
  await paintFrames();
  const open = run.view.queryByTestId('xlsx-cell-editor') as HTMLInputElement | null;
  const refused = run.view.queryAllByTestId('xlsx-refused-draft').map((draft) => ({
    row: draft.getAttribute('data-row'), col: draft.getAttribute('data-col'), value: draft.textContent,
  }));
  expect({ cells: Object.fromEntries(cells.flat().map(({ a1, input }) => [a1, input])), open: open?.value ?? null, refused })
    .toEqual({ cells: { A1: 'be', B1: '0', A2: '', B2: '' }, open: null, refused: [] });
  expect(merges).toEqual([range]);
}, 20_000);

test('typing is kept in B1 after a refused merge of columns A and B', async () => {
  const run = await mount('B1');
  selectColumn(run.view, 0, true);
  expect((await run.selected({ kind: 'rowCol',
    start: { row: 0, col: 0 }, end: { row: XLSX_MAX_ROWS - 1, col: 1 },
  })).activeCell).toMatchObject({ row: 0, col: 1 });
  await paintFrames();

  await typeThroughMerge(run);
  await expectLimitRefusal(run, toolbar('merge'));
  expect(await run.status(edit('be', 1))).toMatchObject({ status: 'applied', committed: true });
  expect(await cellInput(run.session, 'B1')).toBe('be');
  expect(await cellInput(run.session)).toBe('0');
}, 20_000);

test('typing during accepted Delete is kept and undo restores each edit separately', async () => {
  const run = await mount('A1');
  const original = await cellInput(run.session);
  await typeWhilePending(run, () => deleteCells(run), [toolbar('clear')]);
  expect(await run.status(toolbar('clear'))).toMatchObject({ status: 'applied', committed: true });
  expect(await run.status(edit('be'))).toMatchObject({ status: 'applied', committed: true });
  const typed = await cellInput(run.session);
  await undo(run);
  const firstUndo = await cellInput(run.session);
  await undo(run);
  const secondUndo = await cellInput(run.session);
  expect([typed, firstUndo, secondUndo]).toEqual(['be', '', original]);
}, 20_000);

test('typing is kept after two refused formats in a row', async () => {
  const run = await mount('columnA');
  const pending = [toolbar('bold'), toolbar('italic')];
  await typeWhilePending(run, () => Promise.all([
    run.api.commands.execute('bold', null), run.api.commands.execute('italic', null),
  ]), pending);
  for (const match of pending) await expectLimitRefusal(run, match);
  await expectKept(run);
}, 20_000);

test('formula bar typing is kept after a refused format', async () => {
  const run = await mount('columnA');
  await typeWhilePending(run, () => run.api.commands.execute('bold', null), [toolbar('bold')], async () => {
    const input = run.view.getByTestId('xlsx-formula-input');
    act(() => { input.focus(); });
    fireEvent.change(input, { target: { value: 'be' } });
    expect(fireEvent.keyDown(input, { key: 'Enter' })).toBe(false);
  });
  await expectLimitRefusal(run, toolbar('bold'));
  await expectKept(run);
}, 20_000);

test('IME composition text is kept after a refused format', async () => {
  const run = await mount('columnA');
  await typeWhilePending(run, () => run.api.commands.execute('bold', null), [toolbar('bold')], async () => {
    const input = await openDraft(run);
    fireEvent.compositionStart(input);
    fireEvent.change(input, { target: { value: '日本語' } });
    await act(async () => { fireEvent.compositionEnd(input, { data: '日本語' }); });
  });
  await expectLimitRefusal(run, toolbar('bold'));
  await expectKept(run, '日本語');
}, 20_000);

test('undo removes only the text kept after a refused format', async () => {
  const run = await mount('columnA');
  const before = await Promise.all(['A1', 'B1'].map((address) => cellInput(run.session, address)));
  await typeWhilePending(run, () => run.api.commands.execute('bold', null), [toolbar('bold')]);
  await expectLimitRefusal(run, toolbar('bold'));
  await expectKept(run);
  await undo(run);
  expect(await Promise.all(['A1', 'B1'].map((address) => cellInput(run.session, address)))).toEqual(before);
  expect(run.session.editState.canUndo).toBe(false);
}, 20_000);

test('a refused Shift+Tab edit cancels the queued edit in the next cell', async () => {
  const run = await mount('B1');
  const oversized = 'x'.repeat(32_768);
  const first = edit(oversized, 1);
  await run.withHeldReplies(async (reply) => {
    await typeCell(run, oversized, { key: 'Tab', shiftKey: true });
    await reply(first);
    expect((run.view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
    await typeCell(run);
  });
  expect(await run.status(first)).toMatchObject({ status: 'refused', reason: 'invalid-step' });
  expect(await run.status(edit('be'))).toMatchObject({ status: 'cancelled', reason: 'dependency-refused' });
  expect(await cellInput(run.session)).toBe('0');
  expect(await cellInput(run.session, 'B1')).toBe('0');
}, 20_000);

const insertRows: CommandMatch = (command) => command.kind === 'applyOps' && 'args' in command.payload &&
  command.payload.args[0].some((op) => (op as { type: string }).type === 'insertRows');

function workbookWithInvalidFormula() {
  return workbookWithSheet((xml) => xml.replace('<c r="B1"><v>0</v></c>',
    '<c r="B1"><f>SUM(</f><v>0</v></c>'));
}

test('typing cancellation is unchanged after a refused row insert', async () => {
  const run = await mount('A1', await workbookWithInvalidFormula());
  await typeWhilePending(run, () => run.api.commands.execute('insertRows', { position: 'above' }), [insertRows]);
  expect(await run.status(insertRows)).toMatchObject({ status: 'refused', reason: 'unsupported' });
  expect(await run.status(edit('be'))).toMatchObject({ status: 'cancelled', reason: 'dependency-refused' });
  expect(await cellInput(run.session)).toBe('0');
}, 20_000);

const select: CommandMatch = (command) => command.kind === 'select';
const refreshProposals = toolbar('refreshProposals');

async function draftWhileSelecting(run: MountedEditor) {
  const before = run.session.throughSeq;
  return run.withHeldReplies(async (reply) => {
    selectColumn(run.view, 0);
    const dependency = await reply((command) => select(command) && command.seq > before);
    return { dependency, input: await openDraft(run) };
  });
}

async function expectKeptAfterSelection(run: MountedEditor) {
  await expectKept(run);
  expect(run.findCommand(edit('be'))!.afterSeq).toBeUndefined();
}

async function refreshWhileTyping(run: MountedEditor, after: number) {
  await act(async () => {
    for (const seq of [after + 1, after + 2]) {
      expect(await run.api.commands.execute('proposalsPanel', { open: true })).toMatchObject({ ok: true });
      expect(await run.status(refreshProposals, seq))
        .toMatchObject({ status: 'applied' });
      expect(await run.api.commands.execute('proposalsPanel', { open: false })).toMatchObject({ ok: true });
    }
  });
  expect(run.view.getByTestId('xlsx-cell-editor')).toHaveProperty('value', 'b');
  expect(await cellInput(run.session)).toBe('0');
}

test('a draft survives proposal refreshes after its selection is applied', async () => {
  const run = await mount('A1', undefined, undefined, true);
  const { dependency, input } = await draftWhileSelecting(run);
  expect(await run.status((command) => command === dependency)).toMatchObject({ status: 'applied' });
  await refreshWhileTyping(run, dependency.seq);
  commitDraft(input);
  await expectKeptAfterSelection(run);
}, 20_000);

test('a draft survives proposal refreshes with updates in flight', async () => {
  const run = await mount('A1', undefined, { collaborative: true, clientId: 701 }, true);
  const replica = run.api.collaboration!;
  const update = await replica.encodeStateAsUpdate(await replica.encodeStateVector());
  const { dependency, input } = await draftWhileSelecting(run);
  expect(await run.status((command) => command === dependency)).toMatchObject({ status: 'applied' });
  await refreshWhileTyping(run, dependency.seq);

  const before = run.session.throughSeq;
  const { updates } = await run.withHeldReplies(async (reply) => {
    const count = 64;
    const updates = Promise.all(Array.from({ length: count }, () => replica.applyUpdate(update)));
    void updates.catch(frames.onError);
    for (let seq = before + 1; seq <= before + count; seq++) {
      await reply((command) => command.kind === 'applyUpdate', seq);
    }
    expect(run.session.throughSeq).toBe(before);
    commitDraft(input);
    return { updates };
  });
  await updates;
  await expectKeptAfterSelection(run);
}, 20_000);

test('a draft still depends on a refused command after proposal refreshes', async () => {
  const run = await mount('A1', await workbookWithInvalidFormula(), undefined, true);
  const { dependency, input } = await run.withHeldReplies(async (reply) => {
    void run.api.commands.execute('insertRows', { position: 'above' });
    const dependency = await reply(insertRows);
    return { dependency, input: await openDraft(run) };
  });
  expect(await run.status(insertRows)).toMatchObject({ status: 'refused', reason: 'unsupported' });
  await refreshWhileTyping(run, dependency.seq);
  await run.withHeldReplies(async (reply) => {
    commitDraft(input);
    expect((await reply(edit('be'))).afterSeq).toBe(dependency.seq);
  });
  expect(await run.status(edit('be'))).toMatchObject({ status: 'cancelled', reason: 'dependency-refused' });
  expect(await cellInput(run.session)).toBe('0');
}, 20_000);

test('Enter submits afterSeq while the selection reply is still held', async () => {
  const run = await mount('A1');
  const send = run.session.submit.bind(run.session);
  const submit = spyOn(run.session, 'submit').mockImplementation((command) => {
    frames.notify();
    return send(command);
  });
  restore.push(() => submit.mockRestore());
  const before = run.session.throughSeq;
  await run.withHeldReplies(async (reply) => {
    selectColumn(run.view, 0);
    const dependency = await reply((command) => select(command) && command.seq > before);
    commitDraft(await openDraft(run));
    const submitted = await frames.when(() => submit.mock.calls.map(([command]) => command).find(edit('be')),
      () => `editCell submission after seq ${dependency.seq}`);
    expect(submitted.afterSeq).toBe(dependency.seq);
    expect(run.session.throughSeq).toBeLessThan(dependency.seq);
  });
  await expectKept(run);
}, 20_000);

test('Enter stores the draft immediately after the selection reply', async () => {
  const run = await mount('A1');
  const { dependency, input } = await draftWhileSelecting(run);
  expect(await run.status((command) => command === dependency)).toMatchObject({ status: 'applied' });
  commitDraft(input);
  await expectKeptAfterSelection(run);
}, 20_000);

async function expectTypingAfterRefusedDependency(
  run: MountedEditor, trigger: () => unknown, dependency: CommandMatch, formatAccepted: boolean,
) {
  const format = toolbar('bold');
  const typed: CommandMatch = (command) => command.kind === 'editCell' && command.payload.args[3] === 'be';
  await run.withHeldReplies(async (reply) => {
    trigger();
    await reply(dependency);
    void run.api.commands.execute('bold', null);
    await reply(format);
    startDraft(run);
    await paintFrames();
    const input = run.view.queryByTestId('xlsx-cell-editor') as HTMLInputElement | null;
    if (input) commitDraft(input);
    else {
      fireEvent.keyDown(run.grid, { key: 'e' });
      fireEvent.keyDown(run.grid, { key: 'Enter' });
    }
  });

  expect(await run.status(dependency)).toMatchObject({ status: 'refused', reason: 'unsupported', committed: false });
  expect(await run.status(format)).toMatchObject(formatAccepted ? { status: 'applied', committed: true }
    : { status: 'refused', reason: 'limit-exceeded', committed: false });
  expect(await run.status(typed)).toMatchObject({ status: 'applied', committed: true });
}

async function appendSheet({ api }: MountedEditor) {
  expect(await api.applyEdits({ expectVersion: await api.version(),
    steps: [{ op: 'addSheet', name: 'Other', index: 1 }] })).toMatchObject({ ok: true, applied: true });
}

async function mountRefusedUndo(selection: 'A1' | 'columnA') {
  const bytes = await numbersWorkbook(1);
  const run = await mount(selection, bytes, { collaborative: true, clientId: 701 });
  await appendSheet(run);
  const peer = await createTestWorkbookSession(bytes, undefined, { collaborative: true, clientId: 702 });
  try {
    const local = run.session.replica!.async;
    const remote = peer.replica!.async;
    await remote.applyUpdate(await local.encodeStateAsUpdate(await remote.encodeStateVector()));
    const ticket = peer.editSession!.submit('applyOps', { payload: { args: [[{
      type: 'setCell', sheet: 1, at: { row: 0, col: 0 },
      cell: { value: { kind: 'text', value: 'from the peer' }, formula: null, style: null },
    }]] } });
    expect(await ticket.ack).toMatchObject({ status: 'applied' });
    await local.applyUpdate(await remote.encodeStateAsUpdate(await local.encodeStateVector()));
    expect(await cellInput(run.session, 'A1', 1)).toBe('from the peer');
  } finally {
    await peer.dispose();
  }
  await paintFrames();
  return run;
}

for (const formatAccepted of [false, true]) {
  const formatStatus = formatAccepted ? 'accepted' : 'refused';
  const selection = formatAccepted ? 'A1' : 'columnA';

  test(`typing around a refused row insert and ${formatStatus} format is applied once both are answered`, async () => {
    const run = await mount('A1', await workbookWithInvalidFormula());
    if (!formatAccepted) {
      const header = await frames.mountedElement(run.view.container, '[data-testid="xlsx-row-headers"] [data-row="6"]');
      fireEvent.mouseDown(header, { button: 0, shiftKey: true });
      await run.selected({ kind: 'rowCol',
        start: { row: 0, col: 0 }, end: { row: 6, col: XLSX_MAX_COLUMNS - 1 },
      });
    }
    await expectTypingAfterRefusedDependency(run,
      () => run.api.commands.execute('insertRows', { position: 'above' }), insertRows, formatAccepted);
  }, 20_000);

  const undoTest = formatAccepted ? 'typing is applied after a refused undo and accepted format'
    : 'typing after a refused undo and refused format keeps the text where main cancelled it';
  test(undoTest, async () => {
    const run = await mountRefusedUndo(selection);
    await expectTypingAfterRefusedDependency(run, () => run.api.commands.execute('undo', null),
      (command) => command.kind === 'undo', formatAccepted);
    if (!formatAccepted) expect(await cellInput(run.session)).toBe('be');
  }, 20_000);
}

const PROTECTED = 'This cell is on a protected sheet.';
const tab = { key: 'Tab', shiftKey: false };

/** Rows 1 and 2 of a protected sheet: column A is locked, column B is not. With `plain`, an unprotected sheet comes first. */
async function protectedWorkbook(plain = false) {
  const zip = await JSZip.loadAsync(await numbersWorkbook(2));
  const replace = async (path: string, from: string | RegExp, to: string) =>
    zip.file(path, (await zip.file(path)!.async('string')).replace(from, to));
  await replace('[Content_Types].xml', '</Types>',
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
  await replace('xl/_rels/workbook.xml.rels', '</Relationships>',
    '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  zip.file('xl/styles.xml', '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf applyProtection="1"><protection locked="0"/></xf></cellXfs></styleSheet>');
  await replace('xl/worksheets/sheet1.xml', /(<c r="B\d")/g, '$1 s="1"');
  await replace('xl/worksheets/sheet1.xml', '</worksheet>', '<sheetProtection sheet="1"/></worksheet>');
  if (plain) {
    zip.file('xl/worksheets/sheet2.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>');
    await replace('[Content_Types].xml', '</Types>',
      '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
    await replace('xl/_rels/workbook.xml.rels', '</Relationships>',
      '<Relationship Id="rIdPlain" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>');
    await replace('xl/workbook.xml', '<sheets>', '<sheets><sheet name="Plain" sheetId="2" r:id="rIdPlain"/>');
  }
  return zip.generateAsync({ type: 'uint8array' });
}

const mountProtected = async () => mount('A1', await protectedWorkbook());

const refusal = (run: MountedEditor) => run.view.queryByTestId('xlsx-input-refusal')?.textContent ?? null;

async function goTo(run: MountedEditor, address: string) {
  const name = run.view.getByTestId('xlsx-name-box');
  fireEvent.change(name, { target: { value: address } });
  fireEvent.keyDown(name, { key: 'Enter' });
  await paintFrames();
}

for (const [name, leave] of [
  ['Tab', (run: MountedEditor) => typeCell(run, 'locked', tab)],
  ['the name box', async (run: MountedEditor) => { await typeCell(run, 'locked'); await goTo(run, 'B1'); }],
  ['the arrow keys', async (run: MountedEditor) => {
    await typeCell(run, 'locked', { key: 'Enter', shiftKey: true });
    fireEvent.keyDown(run.grid, { key: 'ArrowRight' });
    await paintFrames();
  }],
] as const) {
  test(`typing in the next cell, reached with ${name}, is kept when protection refuses the cell before it`, async () => {
    const run = await mountProtected();
    await run.withHeldReplies(async (reply) => {
      await leave(run);
      await reply(edit('locked'));
      await typeCell(run);
    });
    expect(await run.status(edit('locked'))).toMatchObject({ status: 'refused', reason: 'locked-target' });
    expect(await run.status(edit('be', 1))).toMatchObject({ status: 'applied', committed: true });
    expect(await cellInput(run.session)).toBe('0');
    expect(await cellInput(run.session, 'B1')).toBe('be');
    await paintFrames();
    expect(refusal(run)).toBe(PROTECTED);
  }, 20_000);
}

for (const [key, address, col, row] of [['Tab', 'B1', 1, 0], ['Enter', 'A2', 0, 1]] as const) {
  test(`the selection stays where ${key} moved it when protection refuses the cell before it`, async () => {
    const run = await mountProtected();
    await typeCell(run, 'locked', { key, shiftKey: false });
    expect(await run.status(edit('locked'))).toMatchObject({ status: 'refused', reason: 'locked-target' });
    await run.selected({ kind: 'rowCol', start: { row, col }, end: { row, col } });
    await paintFrames();
    expect((run.view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe(address);
    expect(refusal(run)).toBe(PROTECTED);
  }, 20_000);
}

test('the selection stays in the next cell when a save starts before the cell before it is refused', async () => {
  const run = await mountProtected();
  const { saved } = await run.withHeldReplies(async (reply) => {
    await typeCell(run, 'locked', tab);
    await reply(edit('locked'));
    return { saved: run.api.save() };
  });
  expect((await saved).byteLength).toBeGreaterThan(0);
  await paintFrames();
  expect((run.view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B1');
  await typeCell(run);
  expect(await run.status(edit('be', 1))).toMatchObject({ status: 'applied', committed: true });
}, 20_000);

test('typing after two refused cells goes into the cell the selection moved to', async () => {
  const run = await mountProtected();
  await run.withHeldReplies(async (reply) => {
    await typeCell(run, 'locked');
    await reply(edit('locked'));
    await typeCell(run, 'locked too', tab);
  });
  await run.selected({ kind: 'rowCol', start: { row: 1, col: 1 }, end: { row: 1, col: 1 } });
  await typeCell(run);
  await paintFrames();
  expect(await cellInput(run.session, 'B2')).toBe('be');
}, 20_000);

test('typing in the next cell is kept right after switching to a protected sheet', async () => {
  const run = await mount('A1', await protectedWorkbook(true));
  await run.withHeldReplies(async (reply) => {
    fireEvent.click(run.view.getByRole('tab', { name: 'Data' }));
    act(() => { run.grid.focus(); });
    for (const key of [...'locked', 'Tab', ...'be', 'Enter']) fireEvent.keyDown(run.grid, { key });
    await reply((command) => command.kind === 'setActiveSheet');
  });
  expect(await run.status(edit('locked'))).toMatchObject({ status: 'refused', reason: 'locked-target' });
  expect(await run.status(edit('be', 1))).toMatchObject({ status: 'applied', committed: true });
  expect(await cellInput(run.session, 'B1', 1)).toBe('be');
}, 20_000);

const activeTab = (run: MountedEditor) => run.view.getAllByRole('tab', { selected: true }).map((tab) => tab.textContent);

test('switching the sheet right after text in a locked cell goes through and typing there is kept', async () => {
  const run = await mount('A1', await protectedWorkbook(true));
  fireEvent.click(run.view.getByRole('tab', { name: 'Data' }));
  await frames.until(() => run.session.editState.activeSheet === 1 ? true : undefined, 'the protected sheet');
  await paintFrames();
  await run.withHeldReplies(async (reply) => {
    await typeCell(run, 'locked');
    fireEvent.click(run.view.getByRole('tab', { name: 'Plain' }));
    act(() => { run.grid.focus(); });
    for (const key of [...'be', 'Enter']) fireEvent.keyDown(run.grid, { key });
    await reply(edit('locked'));
  });
  expect(await run.status(edit('locked'))).toMatchObject({ status: 'refused', reason: 'locked-target' });
  expect(await run.status(edit('be'))).toMatchObject({ status: 'applied', committed: true });
  await paintFrames();
  expect(await cellInput(run.session)).toBe('be');
  expect(run.session.editState.activeSheet).toBe(0);
  expect(activeTab(run)).toEqual(['Plain']);
}, 20_000);

test('switching the sheet after text refused for its length on a protected sheet is undone with it', async () => {
  const run = await mount('A1', await protectedWorkbook(true));
  fireEvent.click(run.view.getByRole('tab', { name: 'Data' }));
  await frames.until(() => run.session.editState.activeSheet === 1 ? true : undefined, 'the protected sheet');
  await goTo(run, 'B1');
  await run.selected({ kind: 'rowCol', start: { row: 0, col: 1 }, end: { row: 0, col: 1 } });
  const oversized = 'x'.repeat(32_768);
  await run.withHeldReplies(async (reply) => {
    await typeCell(run, oversized);
    fireEvent.click(run.view.getByRole('tab', { name: 'Plain' }));
    await reply(edit(oversized, 1));
  });
  expect(await run.status(edit(oversized, 1))).toMatchObject({ status: 'refused', reason: 'invalid-step' });
  await paintFrames();
  expect(run.session.editState.activeSheet).toBe(1);
  expect(activeTab(run)).toEqual(['Data']);
}, 20_000);

for (const [name, flush] of [
  ['save()', async (run: MountedEditor) => (await run.api.save()).byteLength],
  ['version()', async (run: MountedEditor) => (await run.api.version()).length],
] as const) {
  test(`${name} drops the text being typed in a locked cell and goes on`, async () => {
    const run = await mountProtected();
    fireEvent.change(await openDraft(run), { target: { value: 'locked' } });
    expect(await flush(run)).toBeGreaterThan(0);
    await paintFrames();
    expect(refusal(run)).toBe(PROTECTED);
    expect(run.view.queryByTestId('xlsx-cell-editor')).toBeNull();
    expect(await cellInput(run.session)).toBe('0');
  }, 20_000);

  test(`${name} goes on after a locked cell was left for another before the answer`, async () => {
    const run = await mountProtected();
    const { flushed } = await run.withHeldReplies(async (reply) => {
      await typeCell(run, 'locked');
      await goTo(run, 'B1');
      await reply(edit('locked'));
      return { flushed: flush(run) };
    });
    expect(await flushed).toBeGreaterThan(0);
    await paintFrames();
    expect(refusal(run)).toBe(PROTECTED);
    expect((run.view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B1');
  }, 20_000);

  test(`${name} goes on while protection refuses two cells and accepts a third`, async () => {
    const run = await mountProtected();
    const { flushed } = await run.withHeldReplies(async (reply) => {
      await typeCell(run, 'locked');
      await reply(edit('locked'));
      await typeCell(run, 'locked too', tab);
      await typeCell(run);
      return { flushed: flush(run) };
    });
    expect(await flushed).toBeGreaterThan(0);
    expect(await Promise.all(['A1', 'A2', 'B2'].map((address) => cellInput(run.session, address)))).toEqual(['0', '1', 'be']);
  }, 20_000);
}

test('the message about dropped text stays when what was typed before it is accepted after it', async () => {
  const run = await mountProtected();
  const { saved } = await run.withHeldReplies(async (reply) => {
    await typeCell(run, 'locked', tab);
    await reply(edit('locked'));
    const saving = run.api.save();
    for (const key of [...'be', 'Enter']) fireEvent.keyDown(run.grid, { key });
    return { saved: saving };
  });
  expect((await saved).byteLength).toBeGreaterThan(0);
  expect(await run.status(edit('be', 1))).toMatchObject({ status: 'applied', committed: true });
  await paintFrames();
  expect(refusal(run)).toBe(PROTECTED);
}, 20_000);

function paste({ grid }: MountedEditor) {
  fireEvent.keyDown(grid, { key: 'v', ctrlKey: !isMacPlatform(), metaKey: isMacPlatform() });
  expect(fireEvent.paste(grid, { clipboardData: { types: ['text/plain'], getData: () => 'pasted' } })).toBe(false);
}

test('typing after Delete in the next cell is kept when protection refuses the cell before it', async () => {
  const run = await mountProtected();
  const press = (...keys: string[]) => { for (const key of keys) {
    const input = run.view.queryByTestId('xlsx-cell-editor') as HTMLInputElement | null;
    fireEvent.keyDown(input ?? run.grid, { key });
    if (input && key.length === 1) fireEvent.change(input, { target: { value: input.value + key } });
  } };
  await run.withHeldReplies(async (reply) => {
    press('Delete', ...'no', 'Tab', 'Delete', ...'be', 'Enter');
    await reply(() => true);
  });
  expect(await run.status(edit('be', 1))).toMatchObject({ status: 'applied', committed: true });
  expect(await cellInput(run.session, 'B1')).toBe('be');
}, 20_000);

test('a paste cancelled right after Tab from a locked cell is reported', async () => {
  const run = await mountProtected();
  await run.withHeldReplies(async (reply) => {
    await typeCell(run, 'locked', tab);
    paste(run);
    await reply(edit('locked'));
  });
  await frames.until(() => refusal(run)?.startsWith('The cell entry before this could not be saved.') || undefined,
    'the message about the paste');
  expect(await cellInput(run.session, 'B1')).toBe('0');
}, 20_000);

test('a Delete protection refuses still fails the save under way', async () => {
  const run = await mountProtected();
  const { saved } = await run.withHeldReplies(async () => {
    fireEvent.keyDown(run.grid, { key: 'Delete' });
    return { saved: run.api.save().then(() => true, () => false) };
  });
  expect(await saved).toBe(false);
  await paintFrames();
  expect(refusal(run)).toBe(PROTECTED);
  expect((await run.api.save()).byteLength).toBeGreaterThan(0);
}, 20_000);

for (const [lost, enter] of [
  ['paste', paste],
  ['Delete', (run: MountedEditor) => { fireEvent.keyDown(run.grid, { key: 'Delete' }); }],
] as const) for (const [name, save] of [
  ['save()', (run: MountedEditor) => run.api.save().then(() => true, () => false)],
  ['the save command', (run: MountedEditor) => run.api.commands.execute('save', null).then((result) => result.ok)],
] as const) {
  test(`a ${lost} cancelled with the locked cell before it is reported and fails ${name} under way`, async () => {
    const run = await mountProtected();
    const { saved } = await run.withHeldReplies(async (reply) => {
      await typeCell(run, 'locked');
      await goTo(run, 'B1');
      enter(run);
      await reply(edit('locked'));
      return { saved: save(run) };
    });
    expect(await saved).toBe(false);
    await frames.until(() => refusal(run)?.startsWith('The cell entry before this could not be saved.') || undefined,
      `the message about the ${lost}`);
    expect(await cellInput(run.session, 'B1')).toBe('0');
    expect((await run.api.save()).byteLength).toBeGreaterThan(0);
  }, 20_000);
}

test('the message about a cancelled paste stays when the text typed after it is accepted', async () => {
  const run = await mountProtected();
  await run.withHeldReplies(async (reply) => {
    await typeCell(run, 'locked');
    await goTo(run, 'B1');
    paste(run);
    await goTo(run, 'B2');
    for (const key of ['7', 'Enter']) fireEvent.keyDown(run.grid, { key });
    await reply(edit('locked'));
  });
  expect(await run.status((command) => command.kind === 'editCell' && command.payload.args[3] === '7'))
    .toMatchObject({ status: 'applied', committed: true });
  await paintFrames();
  expect(refusal(run)).toContain('dependency-refused');
  expect(await cellInput(run.session, 'B2')).toBe('7');
}, 20_000);

test('the message about text composed in a locked cell stays after Tab', async () => {
  const run = await mountProtected();
  await run.withHeldReplies(async (reply) => {
    const input = await openDraft(run);
    fireEvent.compositionStart(input);
    fireEvent.change(input, { target: { value: '한국어' } });
    await act(async () => { fireEvent.compositionEnd(input, { data: '한국어' }); });
    fireEvent.keyDown(input, tab);
    await reply(edit('한국어'));
  });
  await paintFrames();
  await run.api.version();
  await paintFrames();
  expect(refusal(run)).toBe(PROTECTED);
}, 20_000);

test('text composed in a locked cell is dropped and the next Enter counts', async () => {
  const run = await mountProtected();
  const input = await openDraft(run);
  fireEvent.compositionStart(input);
  fireEvent.keyDown(input, { key: 'Enter', keyCode: 229 });
  fireEvent.change(input, { target: { value: '日本語' } });
  await act(async () => { fireEvent.compositionEnd(input, { data: '日本語' }); });
  expect(await run.status(edit('日本語'))).toMatchObject({ status: 'refused', reason: 'locked-target' });
  await paintFrames();
  expect(refusal(run)).toBe(PROTECTED);
  expect(run.view.queryByTestId('xlsx-cell-editor')).toBeNull();
  await goTo(run, 'B1');
  await typeCell(run);
  expect(await run.status(edit('be', 1))).toMatchObject({ status: 'applied', committed: true });
}, 20_000);

test('saving works after a refused text in a locked cell was shortened', async () => {
  const run = await mountProtected();
  const oversized = 'x'.repeat(1_048_577);
  await typeCell(run, oversized);
  expect(await run.status(edit(oversized))).toMatchObject({ status: 'refused', reason: 'limit-exceeded' });
  await paintFrames();
  commitDraft(run.view.getByTestId('xlsx-cell-editor') as HTMLInputElement, 'locked');
  expect(await run.status(edit('locked'))).toMatchObject({ status: 'refused', reason: 'locked-target' });
  expect((await run.api.save()).byteLength).toBeGreaterThan(0);
}, 20_000);

test('the message about dropped text stays while another person edits and goes with the next own edit', async () => {
  const bytes = await protectedWorkbook();
  const run = await mount('A1', bytes, { collaborative: true, clientId: 701 });
  await typeCell(run, 'locked');
  expect(await run.status(edit('locked'))).toMatchObject({ status: 'refused', reason: 'locked-target' });
  await paintFrames();
  expect(refusal(run)).toBe(PROTECTED);
  const peer = await createTestWorkbookSession(bytes, undefined, { collaborative: true, clientId: 702 });
  try {
    const local = run.api.collaboration!;
    const remote = peer.replica!.async;
    await remote.applyUpdate(await local.encodeStateAsUpdate(await remote.encodeStateVector()));
    const ticket = peer.editSession!.submit('applyOps', { payload: { args: [[{
      type: 'setCell', sheet: 0, at: { row: 1, col: 1 },
      cell: { value: { kind: 'text', value: 'from the peer' }, formula: null, style: 1 },
    }]] } });
    expect(await ticket.ack).toMatchObject({ status: 'applied' });
    const update = await remote.encodeStateAsUpdate(await local.encodeStateVector());
    await act(async () => { await local.applyUpdate(update); });
  } finally {
    await peer.dispose();
  }
  expect(await cellInput(run.session, 'B2')).toBe('from the peer');
  await paintFrames();
  expect(refusal(run)).toBe(PROTECTED);
  await goTo(run, 'B1');
  await typeCell(run);
  expect(await run.status(edit('be', 1))).toMatchObject({ status: 'applied', committed: true });
  await paintFrames();
  expect(refusal(run)).toBeNull();
}, 20_000);
