import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, beforeEach, expect, spyOn, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import * as xlsx from '@betteroffice/xlsx';
import { XLSX_MAX_COLUMNS, XLSX_MAX_ROWS } from '@betteroffice/xlsx/collaboration';
import type { CommandStatus, OpenWorkbookSessionOptions, WorkbookCommand } from '@betteroffice/xlsx/worker';
import { isClientMessage, isHostMessage } from '../../../../shared/office-session';
import { capturedWorkbookCommand, createTestWorkbookSession, numbersWorkbook } from '../../../xlsx/src/session/testHelpers';
import { initWasm } from '../../../xlsx/src/wasm/loader';
import { MOUNTED } from '../__fixtures__/mounted';
import { isMacPlatform } from '../commands/descriptors';
import type { XlsxAsyncEditorApi } from './createAsyncEditorApi';
import { editableWorkbookSessionBackend } from './useEditableSessionWorkbook';
import { XlsxWorkerEditor } from './XlsxWorkerEditor';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, render, waitFor } = await import('@testing-library/react');

const restore: (() => void)[] = [];
let frames: Map<number, FrameRequestCallback>;
let sessionToDispose: xlsx.WorkbookSession | undefined;

beforeAll(async () => {
  await initWasm(await readFile(new URL('../../../xlsx/src/wasm/generated/xlsx_wasm_bg.wasm', import.meta.url)));
});

beforeEach(() => {
  frames = new Map();
  let nextFrame = 0;
  const raf = globalThis.requestAnimationFrame;
  const cancel = globalThis.cancelAnimationFrame;
  const resize = globalThis.ResizeObserver;
  globalThis.requestAnimationFrame = (callback) => { const id = ++nextFrame; frames.set(id, callback); return id; };
  globalThis.cancelAnimationFrame = (id) => { frames.delete(id); };
  globalThis.ResizeObserver = class { observe() {} unobserve() {} disconnect() {} } as unknown as typeof ResizeObserver;
  restore.push(() => {
    globalThis.requestAnimationFrame = raf;
    globalThis.cancelAnimationFrame = cancel;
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
  try {
    await act(async () => { cleanup(); });
    await sessionToDispose?.dispose();
  } finally {
    sessionToDispose = undefined;
    for (const reset of restore.splice(0).reverse()) reset();
  }
});
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

async function paintFrames() {
  await act(async () => {
    const callbacks = [...frames.values()];
    frames.clear();
    for (const callback of callbacks) callback(0);
  });
}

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
  const statuses = new Map<number, CommandStatus>();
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
      if (held && command) held.set(command, () => transport.post(message, transfer));
      else transport.post(message, transfer);
    },
  }), { ...options, includeEditState: true });
  sessionToDispose = session;
  restore.push(session.onAck((ack) => {
    for (const status of ack.statuses) statuses.set(status.seq, status);
  }));
  const open = spyOn(editableWorkbookSessionBackend, 'open').mockResolvedValue(session);
  const proposals = spyOn(xlsx, 'isProposalsAvailable').mockReturnValue(proposalsAvailable);
  restore.push(() => open.mockRestore(), () => proposals.mockRestore());
  let api: XlsxAsyncEditorApi | undefined;
  const view = render(<XlsxWorkerEditor backend="peerless" file={bytes} showSheetHeaders
    onReady={(ready) => { api = ready; }} />);
  await waitFor(async () => {
    await paintFrames();
    expect(api).toBeDefined();
  }, MOUNTED);

  if (selection === 'columnA') {
    selectColumn(view, 0);
  } else {
    const name = view.getByTestId('xlsx-name-box');
    fireEvent.change(name, { target: { value: selection } });
    fireEvent.keyDown(name, { key: 'Enter' });
  }
  const col = selection.startsWith('B') ? 1 : 0;
  const row = selection === 'B2' ? 1 : 0;
  await waitFor(() => expect(session.selection?.range).toEqual({ kind: 'rowCol',
    start: { row, col }, end: { row: selection === 'columnA' ? XLSX_MAX_ROWS - 1 : row, col },
  }), MOUNTED);
  await paintFrames();
  const grid = view.getByTestId('xlsx-scroll');
  act(() => { grid.focus(); });

  return {
    api: api!, view, session, grid,
    status(match: CommandMatch) {
      return waitFor(() => {
        const command = [...calls.values()].find(match);
        const status = command && statuses.get(command.seq);
        expect(status).toBeDefined();
        return status!;
      }, MOUNTED);
    },
    async withHeldReplies<T>(work: (reply: (match: CommandMatch) => Promise<WorkbookCommand>,
      release: (command: WorkbookCommand) => void) => Promise<T>) {
      const replies = new Map<WorkbookCommand, () => void>();
      held = replies;
      try {
        return await work((match) => waitFor(() => {
          const command = [...replies.keys()].find(match);
          expect(command).toBeDefined();
          return command!;
        }, MOUNTED), (command) => {
          const release = replies.get(command)!;
          replies.delete(command);
          release();
        });
      } finally {
        held = undefined;
        for (const release of replies.values()) release();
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
  const input = await waitFor(() => view.getByTestId('xlsx-cell-editor') as HTMLInputElement, MOUNTED);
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
  await waitFor(async () => expect(await cellInput(run.session)).toBe('be'), MOUNTED);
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
  await waitFor(() => expect(run.session.selection).toMatchObject({
    activeCell: range.end, range: { kind: 'rowCol', ...range },
  }), MOUNTED);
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
  await waitFor(() => expect(run.session.selection).toMatchObject({
    activeCell: { row: 0, col: 1 }, range: { kind: 'rowCol',
      start: { row: 0, col: 0 }, end: { row: XLSX_MAX_ROWS - 1, col: 1 } },
  }), MOUNTED);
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

const insertRefusal = "This edit can't be applied here. The workbook is unchanged.";
const draftCancellation = 'The change could not be applied.';

async function draftBehindRefusedInsert(run: MountedEditor, value: string) {
  const before = run.session.throughSeq;
  const dependency: CommandMatch = (command) => command.seq > before && insertRows(command);
  const { input, insertion } = await run.withHeldReplies(async (reply) => {
    const insertion = run.api.commands.execute('insertRows', { position: 'above' });
    await reply(dependency);
    const input = await openDraft(run);
    fireEvent.change(input, { target: { value } });
    return { input, insertion };
  });
  expect(await insertion).toMatchObject({ ok: false });
  expect(await run.status(dependency)).toMatchObject({ status: 'refused', reason: 'unsupported' });
  await paintFrames();
  const banner = run.view.getByRole('alert');
  expect(banner.textContent).toBe(insertRefusal);
  return { input, banner };
}

async function cancelDraftBehindRefusedInsert(run: MountedEditor, input: HTMLInputElement, value: string, commit: 'read' | 'blur') {
  if (commit === 'blur') fireEvent.blur(input);
  else await expect(run.api.version()).rejects.toMatchObject({ code: 'input-failed', message: 'dependency-refused' });
  expect(await run.status(edit(value))).toMatchObject({ status: 'cancelled', reason: 'dependency-refused' });
  await paintFrames();
}

for (const commit of ['read', 'blur'] as const) {
  test(`cancelling a draft on ${commit} preserves its dependency's refusal banner`, async () => {
    const run = await mount('A1', await workbookWithInvalidFormula());
    const { input, banner } = await draftBehindRefusedInsert(run, 'be');
    await cancelDraftBehindRefusedInsert(run, input, 'be', commit);
    expect(run.view.getAllByRole('alert')).toHaveLength(1);
    expect(run.view.getByRole('alert')).toBe(banner);
    expect(banner.textContent).toBe(insertRefusal);
    expect(run.view.queryByTestId('xlsx-cell-editor')).toBeNull();
    expect(await cellInput(run.session)).toBe('0');
  }, 20_000);
}

test('cancelling a draft on blur replaces an unrelated menu refusal', async () => {
  const run = await mount('A1', await workbookWithInvalidFormula());
  const { input } = await draftBehindRefusedInsert(run, 'be');
  await act(async () => {
    expect(await run.api.commands.execute('proposalsPanel', { open: true }))
      .toMatchObject({ ok: false, failure: { code: 'unsupported-command' } });
  });
  expect(run.view.getByRole('alert').textContent).toBe('Not supported yet.');
  expect(input.value).toBe('be');

  await cancelDraftBehindRefusedInsert(run, input, 'be', 'blur');
  const alerts = run.view.getAllByRole('alert');
  expect(alerts).toHaveLength(1);
  expect(alerts[0]!.textContent).toBe(draftCancellation);
  expect(run.view.queryByTestId('xlsx-cell-editor')).toBeNull();
  expect(await cellInput(run.session)).toBe('0');
}, 20_000);

test('the dependency refusal replaces an earlier draft cancellation banner', async () => {
  const run = await mount('A1', await workbookWithInvalidFormula());
  const insertion = await run.withHeldReplies(async (reply, release) => {
    const result = run.api.commands.execute('insertRows', { position: 'above' });
    const dependency = await reply(insertRows);
    const input = await openDraft(run);
    fireEvent.change(input, { target: { value: 'be' } });
    fireEvent.blur(input);
    const draft = await reply(edit('be'));
    expect(draft.afterSeq).toBe(dependency.seq);
    release(draft);
    expect(await run.status(edit('be'))).toMatchObject({ status: 'cancelled', reason: 'dependency-refused' });
    await paintFrames();
    expect(run.view.getByRole('alert').textContent).toBe(draftCancellation);
    return { result };
  });
  expect(await insertion.result).toMatchObject({ ok: false });
  await paintFrames();
  expect(run.view.getAllByRole('alert')).toHaveLength(1);
  expect(run.view.getByRole('alert').textContent).toBe(insertRefusal);
}, 20_000);

test('each cancelled draft reports once after a committed update clears the dependency banner', async () => {
  const bytes = await workbookWithInvalidFormula();
  const run = await mount('A1', bytes, { collaborative: true, clientId: 701 });
  const peer = await createTestWorkbookSession(bytes, undefined, { collaborative: true, clientId: 702 });
  const local = run.api.collaboration!;
  let banner: HTMLElement | undefined;
  try {
    for (const value of ['be', 'bee']) {
      const { input } = await draftBehindRefusedInsert(run, value);
      const ticket = peer.editSession!.submit('applyOps', { payload: { args: [[{
        type: 'setCell', sheet: 0, at: { row: 0, col: 2 },
        cell: { value: { kind: 'text', value }, formula: null, style: null },
      }]] } });
      expect(await ticket.ack).toMatchObject({ status: 'applied' });
      const update = await peer.replica!.async.encodeStateAsUpdate(await local.encodeStateVector());
      await local.applyUpdate(update);
      await paintFrames();
      expect(run.view.queryByRole('alert')).toBeNull();
      expect(input.value).toBe(value);
      await cancelDraftBehindRefusedInsert(run, input, value, 'read');
      expect(run.view.getAllByRole('alert')).toHaveLength(1);
      const current = run.view.getByRole('alert');
      expect(current.textContent).toBe(draftCancellation);
      expect(current).not.toBe(banner);
      banner = current;
    }
  } finally {
    await peer.dispose();
  }

  const input = await openDraft(run);
  fireEvent.change(input, { target: { value: 'bu' } });
  fireEvent.change(input, { target: { value: 'bun' } });
  await paintFrames();
  expect(input.value).toBe('bun');
  expect(run.view.getByRole('alert')).toBe(banner);
  expect(banner?.textContent).toBe(draftCancellation);
}, 20_000);

test('cancelling a draft with Escape stays silent', async () => {
  const run = await mount('A1');
  const input = await openDraft(run);
  fireEvent.change(input, { target: { value: 'be' } });
  fireEvent.keyDown(input, { key: 'Escape' });
  await paintFrames();
  expect(run.view.queryByTestId('xlsx-cell-editor')).toBeNull();
  expect(run.view.queryByTestId('xlsx-input-refusal')).toBeNull();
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

async function refreshWhileTyping(run: MountedEditor, after: number, count: number) {
  for (let seq = after + 1; seq <= after + count; seq++) {
    await act(async () => {
      expect(await run.api.commands.execute('proposalsPanel', { open: true })).toMatchObject({ ok: true });
      expect(await run.status((command) => refreshProposals(command) && command.seq === seq))
        .toMatchObject({ status: 'applied' });
      expect(await run.api.commands.execute('proposalsPanel', { open: false })).toMatchObject({ ok: true });
    });
  }
  expect(run.view.getByTestId('xlsx-cell-editor')).toHaveProperty('value', 'b');
  expect(await cellInput(run.session)).toBe('0');
}

test('a draft survives 260 commands after its selection is applied', async () => {
  const run = await mount('A1', undefined, undefined, true);
  const { dependency, input } = await draftWhileSelecting(run);
  expect(await run.status((command) => command === dependency)).toMatchObject({ status: 'applied' });
  await refreshWhileTyping(run, dependency.seq, 260);
  commitDraft(input);
  await expectKept(run);
}, 45_000);

test('a draft survives 192 acknowledged commands with 64 more in flight', async () => {
  const run = await mount('A1', undefined, { collaborative: true, clientId: 701 }, true);
  const replica = run.api.collaboration!;
  const update = await replica.encodeStateAsUpdate(await replica.encodeStateVector());
  const { dependency, input } = await draftWhileSelecting(run);
  expect(await run.status((command) => command === dependency)).toMatchObject({ status: 'applied' });
  await refreshWhileTyping(run, dependency.seq, 192);

  const first = dependency.seq + 193;
  const { updates } = await run.withHeldReplies(async (reply) => {
    const updates = Promise.all(Array.from({ length: 64 }, () => replica.applyUpdate(update)));
    void updates.catch(() => {});
    await reply((command) => command.kind === 'applyUpdate' && command.seq === first + 63);
    expect(run.session.throughSeq).toBe(first - 1);
    commitDraft(input);
    return { updates };
  });
  await updates;
  await expectKept(run);
}, 45_000);

test('a draft still depends on a refused command after 260 more commands', async () => {
  const run = await mount('A1', await workbookWithInvalidFormula(), undefined, true);
  const { dependency, input } = await run.withHeldReplies(async (reply) => {
    void run.api.commands.execute('insertRows', { position: 'above' });
    const dependency = await reply(insertRows);
    return { dependency, input: await openDraft(run) };
  });
  expect(await run.status(insertRows)).toMatchObject({ status: 'refused', reason: 'unsupported' });
  await refreshWhileTyping(run, dependency.seq, 260);
  await run.withHeldReplies(async (reply) => {
    commitDraft(input);
    expect((await reply(edit('be'))).afterSeq).toBe(dependency.seq);
  });
  expect(await run.status(edit('be'))).toMatchObject({ status: 'cancelled', reason: 'dependency-refused' });
  expect(await cellInput(run.session)).toBe('0');
}, 45_000);

test('Enter submits afterSeq while the selection reply is still held', async () => {
  const run = await mount('A1');
  const submit = spyOn(run.session, 'submit');
  restore.push(() => submit.mockRestore());
  const before = run.session.throughSeq;
  await run.withHeldReplies(async (reply) => {
    selectColumn(run.view, 0);
    const dependency = await reply((command) => select(command) && command.seq > before);
    commitDraft(await openDraft(run));
    await waitFor(() => {
      const command = submit.mock.calls.map(([command]) => command).find(edit('be'));
      expect(command?.afterSeq).toBe(dependency.seq);
    }, MOUNTED);
    expect(run.session.throughSeq).toBeLessThan(dependency.seq);
  });
  await expectKept(run);
}, 20_000);

test('Enter stores the draft immediately after the selection reply', async () => {
  const run = await mount('A1');
  const { dependency, input } = await draftWhileSelecting(run);
  expect(await run.status((command) => command === dependency)).toMatchObject({ status: 'applied' });
  commitDraft(input);
  await expectKept(run);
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
      const header = await waitFor(async () => {
        await paintFrames();
        const row = run.view.getByTestId('xlsx-row-headers').querySelector('[data-row="6"]');
        expect(row).not.toBeNull();
        return row!;
      }, MOUNTED);
      fireEvent.mouseDown(header, { button: 0, shiftKey: true });
      await waitFor(() => expect(run.session.selection?.range).toEqual({ kind: 'rowCol',
        start: { row: 0, col: 0 }, end: { row: 6, col: XLSX_MAX_COLUMNS - 1 },
      }), MOUNTED);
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
