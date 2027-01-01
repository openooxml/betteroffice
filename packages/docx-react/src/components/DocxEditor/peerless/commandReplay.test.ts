import { expect, mock, test } from 'bun:test';
import type { DocxCommandConnection, DocxCommandEnvelope } from '@betteroffice/docx/worker';
import { createCommandReplay } from './commandReplay';

type Edit = ReturnType<ReturnType<typeof createCommandReplay>['edits']>;
const at = (offset: number, paraId = 'p1') => ({ story: 'body', paraId, offset });
const ended = { status: 'applied', written: 4, steps: 1, saves: 0, selection: { anchor: at(3), focus: at(3) }, editState: {} as object, frame: undefined as object | undefined };

/** A worker that ends each command as `ends` says. */
function worker(ends: (seq: number) => Partial<typeof ended>, steps = 0) {
  const sent: DocxCommandEnvelope[] = [];
  const edit = async (command: DocxCommandEnvelope) => {
    sent.push(command);
    const { status, written, steps, saves, selection, editState, frame } = { ...ended, ...ends(command.seq) };
    return { version: command.seq, throughSeq: command.seq, outcomes: [{ seq: command.seq, status }], selection, editState, frame, end: { written, steps, saves } };
  };
  const initial = { version: 0, selection: null, editState: {}, end: { written: 0, steps, saves: 0 } };
  return { sent, resident: { initial, client: { call: { edit } } } as unknown as DocxCommandConnection };
}
const send = (edit: Edit, seq: number, kind: string, payload: object, replay = false) =>
  edit({ seq, kind, payload, replay, basis: { version: seq - 1 } } as unknown as Parameters<Edit>[0]);

const SIGNS: Record<string, [kind: string, first: Partial<typeof ended>, then: Partial<typeof ended>]> = {
  'its outcome': ['insertText', {}, { status: 'noop' }],
  'how much was written': ['insertText', {}, { written: 5 }],
  'the place of the caret': ['insertText', {}, { selection: { anchor: at(3), focus: at(4) } }],
  'the paragraph of the caret': ['insertText', {}, { selection: { anchor: at(3, 'p2'), focus: at(3, 'p2') } }],
  'the selected cells': ['insertText', { editState: { tableContext: { hasMultiCellSelection: true, cells: 2 } } },
    { editState: { tableContext: { hasMultiCellSelection: true, cells: 3 } } }],
  'the page numbers it gave': ['insertText', { editState: { pageNumbers: { seq: 2, result: 'one' } } }, { editState: { pageNumbers: { seq: 2, result: 'two' } } }],
  'the steps an undo took back': ['undo', { steps: 0 }, { steps: 1 }],
};
for (const [sign, [kind, first, then]] of Object.entries(SIGNS)) test(`a command is left out when ${sign} is another`, async () => {
  const replay = createCommandReplay();
  const before = replay.edits(worker(seq => seq === 2 ? first : {}).resident);
  await send(before, 1, 'insertText', { text: 'one' });
  await send(before, 2, kind, { text: 'two' });

  const same = replay.edits(worker(seq => seq === 2 ? first : {}).resident);
  for (const seq of [1, 2]) expect((await send(same, seq, seq === 1 ? 'insertText' : kind, { text: 'two' }, true)).outcomes[0]!.status).toBe('applied');

  const other = replay.edits(worker(seq => seq === 2 ? then : {}).resident);
  await send(other, 1, 'insertText', { text: 'one' }, true);
  await expect(send(other, 2, kind, { text: 'two' }, true)).rejects.toThrow('Command 2');

  const { sent, resident } = worker(() => ({}));
  const last = replay.edits(resident);
  expect((await send(last, 1, 'insertText', { text: 'one' }, true)).outcomes[0]!.status).toBe('applied');
  expect((await send(last, 2, kind, { text: 'two' }, true)).outcomes).toEqual([{ seq: 2, status: 'refused', reason: 'left-out', committed: false }]);
  expect(sent[1]!.payload as unknown).toEqual({ leftOut: true });
  expect(replay.leftOut([2])).toBe(true);
  expect(replay.told()).toEqual(kind === 'undo' ? { typed: '', more: true } : { typed: 'two', more: false });
});

/** Plays `kinds` on a worker that ends them as `first` says, then on one that ends them as `then` says. */
async function twice(kinds: readonly string[], first: Parameters<typeof worker>[0], then: Parameters<typeof worker>[0], steps = 0) {
  const replay = createCommandReplay();
  const before = replay.edits(worker(first, steps).resident);
  for (const [index, kind] of kinds.entries()) await send(before, index + 1, kind, { text: kind });
  replay.forget(1);
  const { sent, resident } = worker(then);
  const again = replay.edits(resident);
  const played: number[] = [];
  let left: ReturnType<typeof replay.told>;
  try {
    for (let seq = 2; seq <= kinds.length; seq += 1) { await send(again, seq, kinds[seq - 1]!, { text: kinds[seq - 1] }, true); played.push(seq); }
  } catch { replay.leftOut(kinds.map((_, index) => index + 1).slice(played.length + 1)); left = replay.told(); }
  return { played, left, sent };
}

test('an undo is the same when it goes back to where it went, whatever began before the checkpoint', async () => {
  const kinds = ['insertText', 'insertText', 'insertText', 'undo', 'redo', 'undo', 'undo'];
  // The first command is what the checkpoint holds: two steps. The second joins the last of them, and begins one in the new worker.
  const before = [2, 2, 3, 2, 3, 2, 1], after = [0, 1, 2, 1, 2, 1, 0];
  const { played, left } = await twice(kinds, seq => ({ steps: before[seq - 1] }), seq => ({ steps: after[seq - 1] }));
  expect([played, left]).toEqual([[2, 3, 4, 5, 6], { typed: '', more: true }]);
});

test('an undo that ends between two steps of one command is told, as they may hold something else', async () => {
  // Bold in three cells: the steps of the first worker may be A and BC, those of the new one AB and C.
  const { played, left } = await twice(['insertText', 'formatSelection', 'undo'], seq => ({ steps: [1, 3, 2][seq - 1] }), seq => ({ steps: [0, 2, 1][seq - 1] }), 1);
  expect([played, left]).toEqual([[2], { typed: '', more: true }]);
});

test('a step from before does not stand for one between two steps of a later command', async () => {
  const kinds = ['insertText', 'insertText', 'insertText', 'undo', 'formatSelection', 'undo'];
  const { played, left } = await twice(kinds, seq => ({ steps: [1, 2, 3, 2, 4, 3][seq - 1] }), seq => ({ steps: [0, 1, 2, 1, 3, 2][seq - 1] }), 1);
  expect([played, left]).toEqual([[2, 3, 4, 5], { typed: '', more: true }]);
});

test('an undo first answered by the second worker is the same in a third one', async () => {
  const replay = createCommandReplay();
  const kinds = ['insertText', 'insertText', 'insertText', 'undo'];
  const first = replay.edits(worker(seq => ({ steps: [2, 2, 3][seq - 1] }), 1).resident);
  for (let seq = 1; seq <= 3; seq += 1) await send(first, seq, kinds[seq - 1]!, {});
  replay.forget(1);
  const played: number[] = [];
  for (let life = 2; life <= 3; life += 1) {
    const next = replay.edits(worker(seq => ({ steps: [0, 1, 2, 1][seq - 1] })).resident);
    for (let seq = 2; seq <= 4; seq += 1) { await send(next, seq, kinds[seq - 1]!, {}, true); played.push(seq); }
  }
  expect(played).toEqual([2, 3, 4, 2, 3, 4]);
});

test('a command that takes back a step under another name is held to the same', async () => {
  const { played } = await twice(['insertText', 'insertText', 'insertText', 'insertText'], seq => ({ steps: [0, 1, 2, 1][seq - 1] }), seq => ({ steps: [0, 1, 3, 2][seq - 1] }));
  expect(played).toEqual([2, 3]);
});

test('what a refused command met is told with the next one that is kept', async () => {
  const { sent } = await twice(['insertText', 'insertPageBreak', 'insertText', 'insertText'],
    seq => ({ status: seq === 2 ? 'refused' : 'applied', saves: seq > 1 ? 1 : 0, steps: seq > 1 ? 2 : 1 }), () => ({}));
  expect(sent.filter(command => command.seq === 3).map(({ again }) => again)).toEqual([{ newStep: true, saved: true }]);
});

for (const kind of ['navigateCell', 'select']) for (const [status, told] of [['applied', { typed: '', more: true }], ['noop', undefined]] as const)
  test(`${kind} is ${told ? 'told when it changed something and is left out' : 'not missed when it changed nothing'}`, async () => {
    const { left } = await twice(['insertText', kind], () => ({ status }), () => ({ status, written: 9 }));
    expect(left).toEqual(told as typeof left);
  });

test('a command that waited is told by what it would change', () => {
  const replay = createCommandReplay();
  replay.dropped({ kind: 'select', payload: {} } as unknown as Parameters<typeof replay.dropped>[0]);
  expect([replay.leftOut([]), replay.told()]).toEqual([false, undefined]);
});

test('the pages of a command that ended otherwise are given back', async () => {
  const close = mock(() => {});
  const frame = { payload: { stagedPresentation: { frameEpoch: 1, pages: [{ bitmap: { close } }] } } };
  await twice(['insertText', 'insertText'], () => ({}), () => ({ written: 9, frame }));
  expect(close).toHaveBeenCalledTimes(1);
});
