import { afterEach, expect, spyOn, test } from 'bun:test';
import type { SubmitOptions } from '@betteroffice/shared/office-session/commands/types';
import type { DocxCommandKind, DocxCommandPayload } from './residentCommandProtocol';
import {
  closeCommandEngines, command, execute, expectCaret, openCommandEngine, selection, snapshot, storyRange, texts, TIMEOUT,
  type CommandArm,
} from './residentCommandTestSupport';

afterEach(closeCommandEngines);

const WRITER = { name: 'Writer', date: '2026-11-17T00:00:00Z' };

function step(arm: CommandArm, text: string, replaceBefore?: string, extra: Record<string, unknown> = {}) {
  return execute(arm, command(arm, 'insertText', { text, ...(replaceBefore === undefined ? {} : { replaceBefore }), ...extra }));
}

test('plain paste places the worker caret after the retained UTF-16 units', async () => {
  const arm = await openCommandEngine(['Seed text']);
  const paraId = arm.engine.paragraphs('body')[0]!.paraId;
  const pasted = execute(arm, command(arm, 'replaceSelection', {
    text: 'A\f😀', selection: selection(paraId, 0, 4),
  }));
  expectCaret(pasted, { story: 'body', paraId, offset: 3 });
  expect(texts(arm)).toEqual(['A😀 text']);
}, TIMEOUT);

test('typed text and replacement ranges exclude dropped characters', async () => {
  const arm = await openCommandEngine(['abc']);
  const paraId = arm.engine.paragraphs('body')[0]!.paraId;
  expect(step(arm, 'a\u000B').status).toBe('refused');
  expect(step(arm, '\f\uFFFF').status).toBe('noop');
  expectCaret(step(arm, 'A\u0001😀\f'), { story: 'body', paraId, offset: 3 });
  expectCaret(step(arm, 'B\uFFFE', 'A\u0001😀\f'), { story: 'body', paraId, offset: 1 });
  expect(texts(arm)).toEqual(['Babc']);
  const removed = execute(arm, command(arm, 'replaceSelection', {
    text: '\u0008\u001F', selection: selection(paraId, 0, 1),
  }));
  expectCaret(removed, { story: 'body', paraId, offset: 0 });
  expect(texts(arm)).toEqual(['abc']);
}, TIMEOUT);

test('composition_steps_replace_the_text_before_the_caret_and_keep_stored_marks', async () => {
  const arm = await openCommandEngine(['abc']);
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  expect(execute(arm, command(arm, 'toggleMark', { mark: { type: 'bold' } })).status).toBe('noop');
  expect(step(arm, 'ㄱ').status).toBe('applied');
  const replaced = step(arm, '가', 'ㄱ');
  expect(replaced.status).toBe('applied');
  expect(texts(arm)).toEqual(['가abc']);
  expectCaret(replaced, { story: 'body', paraId: id, offset: 1 });
  expect(step(arm, '간', '가').status).toBe('applied');
  expect(texts(arm)).toEqual(['간abc']);
  expect(arm.engine.selectionContext(storyRange(selection(id, 0, 1))).bold).toBe(true);
  expect(arm.engine.selectionContext(storyRange(selection(id, 1, 2))).bold).not.toBe(true);
  expect(arm.state.storedMarks?.delta.bold).toBe(true);
  expect(step(arm, 'X').status).toBe('applied');
  expect(arm.engine.selectionContext(storyRange(selection(id, 1, 2))).bold).toBe(true);
}, TIMEOUT);

test('composition_steps_take_the_resident_text_edit_and_keep_the_typed_over_formatting', async () => {
  const arm = await openCommandEngine(['abc def']);
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  expect(execute(arm, command(arm, 'toggleMark', { mark: { type: 'bold' }, selection: selection(id, 4, 7) })).status).toBe('applied');
  const resident = spyOn(arm.native, 'edit_text_resident');
  const replaced = spyOn(arm.native, 'replace_range');
  const spans = spyOn(arm.engine.geometryReader, 'paragraphSpans');
  try {
    // Typing over a bold word: the composition keeps the bold although the space before it is not bold.
    expect(execute(arm, command(arm, 'replaceSelection', { text: 'ㄱ', selection: selection(id, 4, 7) })).status).toBe('applied');
    expect(step(arm, '가', 'ㄱ').status).toBe('applied');
    expect(step(arm, '각', '가').status).toBe('applied');
    expect(texts(arm)).toEqual(['abc 각']);
    expect(arm.engine.selectionContext(storyRange(selection(id, 4, 5))).bold).toBe(true);
    expect(replaced).not.toHaveBeenCalled();
    expect(resident.mock.calls.map(call => [call[2], call[4], call[5]])).toEqual([[4, 7, 'ㄱ'], [4, 5, '가'], [4, 5, '각']]);
    // A step reads the caret's paragraph alone, not every paragraph of the story.
    expect(spans).not.toHaveBeenCalled();
    resident.mockClear();
    const removed = step(arm, '', '각');
    expect(removed.status).toBe('applied');
    expect(texts(arm)).toEqual(['abc ']);
    expectCaret(removed, { story: 'body', paraId: id, offset: 4 });
    expect(resident.mock.calls.map(call => [call[2], call[4], call[5]])).toEqual([[4, 5, undefined]]);
    expect(replaced).not.toHaveBeenCalled();
  } finally {
    spans.mockRestore();
    resident.mockRestore();
    replaced.mockRestore();
  }
}, TIMEOUT);

test('composition_step_is_refused_without_writing_when_other_text_is_before_the_caret', async () => {
  const arm = await openCommandEngine(['abc']);
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  execute(arm, command(arm, 'select', { selection: selection(id, 2) }));
  const before = snapshot(arm);
  expect(step(arm, '가', 'ㄱ')).toMatchObject({ status: 'refused', reason: 'replaced-text-mismatch' });
  expect(step(arm, '가', 'xab')).toMatchObject({ status: 'refused', reason: 'replaced-text-mismatch' });
  expect(execute(arm, command(arm, 'insertText', { text: '가', replaceBefore: 'ab', selection: selection(id, 1, 2) })))
    .toMatchObject({ status: 'refused', reason: 'replaced-text-mismatch' });
  expect(snapshot(arm)).toEqual(before);
  expect(step(arm, '가', 'ab').status).toBe('applied');
  expect(texts(arm)).toEqual(['가c']);
}, TIMEOUT);

const symbolBody = '<w:p w14:paraId="00000001"><w:r><w:t>A</w:t><w:sym w:font="Wingdings" w:char="0001"/><w:t>B</w:t></w:r></w:p>';

test('replaceSelection preserves a source symbol and lands after it', async () => {
  const arm = await openCommandEngine([], { bodyXml: symbolBody });
  const paraId = arm.state.selection!.focus.paraId;
  const result = execute(arm, command(arm, 'replaceSelection', { text: 'A\u0001B', selection: selection(paraId, 0, 3) }));
  expect(texts(arm)).toEqual(['A\u0001B']);
  expectCaret(result, { story: 'body', paraId, offset: 3 });
}, TIMEOUT);

test('known_limit insertText deletes a source symbol when replacing it with itself', async () => {
  const arm = await openCommandEngine([], { bodyXml: symbolBody });
  const paraId = arm.state.selection!.focus.paraId;
  expect(texts(arm)).toEqual(['A\u0001B']);
  execute(arm, command(arm, 'select', { selection: selection(paraId, 2) }));
  const result = step(arm, '\u0001', '\u0001');
  expect(result.status).toBe('applied');
  expect(texts(arm)).toEqual(['AB']);
  expectCaret(result, { story: 'body', paraId, offset: 1 });
}, TIMEOUT);

test('replaceBefore matches the exact text supplied', async () => {
  const arm = await openCommandEngine(['ab']);
  const id = arm.state.selection!.focus.paraId;
  execute(arm, command(arm, 'select', { selection: selection(id, 1) }));
  expect(step(arm, 'x', '\u0001a')).toMatchObject({ status: 'refused', reason: 'replaced-text-mismatch' });
  expect(step(arm, 'x', '\u0001', { selection: selection(id, 1, 2) }))
    .toMatchObject({ status: 'refused', reason: 'replaced-text-mismatch' });
  expect(step(arm, 'a').status).toBe('applied');
  const before = snapshot(arm);
  expect(step(arm, 'x', '\u0001a')).toMatchObject({ status: 'refused', reason: 'replaced-text-mismatch' });
  expect(snapshot(arm)).toEqual(before);
  expect(step(arm, 'a\u0001').status).toBe('applied');
  expect(step(arm, 'b', 'a\u0001').status).toBe('applied');
  expect(texts(arm)).toEqual(['aabb']);
}, TIMEOUT);

test('composition_step_payloads_are_validated', async () => {
  const arm = await openCommandEngine(['abc']);
  const before = snapshot(arm);
  expect(step(arm, '가', '')).toMatchObject({ status: 'refused', reason: 'invalid-text' });
  expect(step(arm, '가', 'a\nb')).toMatchObject({ status: 'refused', reason: 'invalid-text' });
  expect(step(arm, '가', '￼')).toMatchObject({ status: 'refused', reason: 'invalid-text' });
  expect(execute(arm, { ...command(arm, 'insertText', { text: '가' }), payload: { text: '가', replaceBefore: 1 } as never }))
    .toMatchObject({ status: 'refused', reason: 'invalid-text' });
  expect(execute(arm, { ...command(arm, 'replaceSelection', { text: '가' }), payload: { text: '가', replaceBefore: 'a' } as never }))
    .toMatchObject({ status: 'refused', reason: 'invalid-payload' });
  expect(snapshot(arm)).toEqual(before);
}, TIMEOUT);

test('an_empty_composition_step_removes_the_composed_text', async () => {
  const arm = await openCommandEngine(['abc']);
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  step(arm, 'ㄱ');
  step(arm, '가', 'ㄱ');
  const removed = step(arm, '', '가');
  expect(removed.status).toBe('applied');
  expect(texts(arm)).toEqual(['abc']);
  expectCaret(removed, { story: 'body', paraId: id, offset: 0 });
}, TIMEOUT);

test('composition_steps_replace_a_surrogate_pair_whole', async () => {
  const arm = await openCommandEngine(['abc']);
  step(arm, '\u{20000}');
  expect(step(arm, '가', '\u{20000}').status).toBe('applied');
  expect(texts(arm)).toEqual(['가abc']);
}, TIMEOUT);

test('one_composition_is_one_undo_step_however_long_it_is_composed', async () => {
  const arm = await openCommandEngine(['Alpha']);
  let now = 1_000_000;
  const clock = spyOn(Date, 'now').mockImplementation(() => now);
  try {
    const steps: Array<[string, string | undefined, number, number]> = [
      ['ㅎ', undefined, 10, 10], ['하', 'ㅎ', 10, 700], ['한', '하', 10, 1_400],
      ['ㄱ', undefined, 2_100, 2_100], ['그', 'ㄱ', 2_100, 2_800], ['글', '그', 2_100, 3_500],
    ];
    for (const [text, replaceBefore, inputTime, lastInputTime] of steps) {
      execute(arm, command(arm, 'insertText', { text, ...(replaceBefore ? { replaceBefore } : {}) }, { inputTime, lastInputTime }));
      now += 700;
    }
  } finally {
    clock.mockRestore();
  }
  expect(texts(arm)).toEqual(['한글Alpha']);
  execute(arm, command(arm, 'undo', {}));
  expect(texts(arm)).toEqual(['한Alpha']);
  execute(arm, command(arm, 'undo', {}));
  expect(texts(arm)).toEqual(['Alpha']);
}, TIMEOUT);

/** This editor and a collaborator on the same document; `sync` sends one side's missing edits to the other. */
async function collaborators(paragraphs: string[]) {
  const arm = await openCommandEngine(paragraphs, { clientId: 8301 });
  const peer = await openCommandEngine(paragraphs, { clientId: 8302, checkpoint: arm.engine.encodeState() });
  const sync = (to: CommandArm, from: CommandArm) => to.engine.applyUpdate(from.engine.encodeStateAsUpdate(to.engine.encodeStateVector()));
  return { arm, peer, id: arm.engine.paragraphs('body')[0]!.paraId, sync };
}

test('a_composition_types_over_its_own_text_when_a_collaborator_types_right_after_it', async () => {
  const { arm, peer, id, sync } = await collaborators(['abc']);
  execute(arm, command(arm, 'select', { selection: selection(id, 1) }));
  expect(step(arm, 'ㄱ').status).toBe('applied');
  sync(peer, arm);
  // Exactly at the caret, between the composed text and what followed it.
  peer.engine.insertText({ story: 'body', paraId: id, offset: 2 }, 'X');
  sync(arm, peer);
  expect(texts(arm)).toEqual(['aㄱXbc']);
  const typed = step(arm, '가', 'ㄱ');
  expect(typed.status).toBe('applied');
  expect(texts(arm)).toEqual(['a가Xbc']);
  expectCaret(typed, { story: 'body', paraId: id, offset: 2 });
  expect(step(arm, '각', '가').status).toBe('applied');
  sync(peer, arm);
  expect(texts(arm)).toEqual(['a각Xbc']);
  expect(texts(peer)).toEqual(['a각Xbc']);
}, TIMEOUT);

test('a_composition_keeps_text_a_collaborator_types_before_it_and_further_on', async () => {
  const { arm, peer, id, sync } = await collaborators(['abc']);
  execute(arm, command(arm, 'select', { selection: selection(id, 1) }));
  expect(step(arm, 'ㅎ').status).toBe('applied');
  sync(peer, arm);
  peer.engine.insertText({ story: 'body', paraId: id, offset: 1 }, 'P');
  peer.engine.insertText({ story: 'body', paraId: id, offset: 4 }, 'Q');
  sync(arm, peer);
  expect(texts(arm)).toEqual(['aPㅎbQc']);
  expect(step(arm, '하', 'ㅎ').status).toBe('applied');
  expect(step(arm, '한', '하').status).toBe('applied');
  expect(texts(arm)).toEqual(['aP한bQc']);
}, TIMEOUT);

test('a_composition_step_is_refused_and_writes_nothing_when_a_collaborator_deleted_the_composed_text', async () => {
  // The text before the deleted composition reads the same as it: comparing text alone would type over it.
  const { arm, peer, id, sync } = await collaborators(['하bc']);
  execute(arm, command(arm, 'select', { selection: selection(id, 1) }));
  expect(step(arm, '하').status).toBe('applied');
  sync(peer, arm);
  peer.engine.deleteRange({ story: 'body', start: { paraId: id, offset: 1 }, end: { paraId: id, offset: 2 } });
  sync(arm, peer);
  expect(texts(arm)).toEqual(['하bc']);
  const before = snapshot(arm);
  expect(step(arm, '한', '하')).toMatchObject({ status: 'refused', reason: 'replaced-text-mismatch' });
  expect(snapshot(arm)).toEqual(before);
}, TIMEOUT);

test('a_composition_step_writes_nothing_after_a_refused_shape_when_a_collaborator_deleted_the_composed_text', async () => {
  const { arm, peer, id, sync } = await collaborators(['하bc']);
  execute(arm, command(arm, 'select', { selection: selection(id, 1) }));
  expect(step(arm, '하').status).toBe('applied');
  sync(peer, arm);
  peer.engine.deleteRange({ story: 'body', start: { paraId: id, offset: 1 }, end: { paraId: id, offset: 2 } });
  sync(arm, peer);
  const shape = { preset: 'cloudy', width: 914400, height: 457200 } as never;
  expect(execute(arm, command(arm, 'insertShape', { selection: selection(id, 0), shape })).status).toBe('refused');
  expect(step(arm, '한', '하')).toMatchObject({ status: 'refused', reason: 'replaced-text-mismatch' });
  expect(texts(arm)).toEqual(['하bc']);
}, TIMEOUT);

test('a_composition_step_types_over_its_own_text_and_keeps_what_a_collaborator_typed_inside_it', async () => {
  const { arm, peer, id, sync } = await collaborators(['abc']);
  execute(arm, command(arm, 'select', { selection: selection(id, 3) }));
  expect(step(arm, 'か').status).toBe('applied');
  expect(step(arm, 'かん', 'か').status).toBe('applied');
  sync(peer, arm);
  peer.engine.insertText({ story: 'body', paraId: id, offset: 4 }, 'X');
  sync(arm, peer);
  expect(texts(arm)).toEqual(['abcかXん']);
  expect(step(arm, 'かんじ', 'かん').status).toBe('applied');
  sync(peer, arm);
  expect([texts(arm), texts(peer)]).toEqual([['abcかんじX'], ['abcかんじX']]);
}, TIMEOUT);

test('a_composition_types_over_its_text_after_a_collaborator_formats_it', async () => {
  const { arm, peer, id, sync } = await collaborators(['abc']);
  execute(arm, command(arm, 'select', { selection: selection(id, 3) }));
  expect(step(arm, 'ㄱ').status).toBe('applied');
  sync(peer, arm);
  peer.engine.formatRange({ story: 'body', start: { paraId: id, offset: 3 }, end: { paraId: id, offset: 4 } }, { bold: true });
  sync(arm, peer);
  expect(step(arm, '가', 'ㄱ').status).toBe('applied');
  expect(texts(arm)).toEqual(['abc가']);
}, TIMEOUT);

test('a_composition_is_one_undo_step_with_a_collaborator_edit_between_its_steps', async () => {
  const { arm, peer, id, sync } = await collaborators(['Alpha']);
  let now = 1_000_000;
  const clock = spyOn(Date, 'now').mockImplementation(() => now);
  try {
    execute(arm, command(arm, 'insertText', { text: 'ㅎ' }, { inputTime: 10, lastInputTime: 10 }));
    now += 700;
    sync(peer, arm);
    peer.engine.insertText({ story: 'body', paraId: id, offset: 1 }, 'X');
    sync(arm, peer);
    now += 700;
    execute(arm, command(arm, 'insertText', { text: '하', replaceBefore: 'ㅎ' }, { inputTime: 10, lastInputTime: 1_400 }));
    now += 700;
    execute(arm, command(arm, 'insertText', { text: '한', replaceBefore: '하' }, { inputTime: 10, lastInputTime: 2_100 }));
  } finally {
    clock.mockRestore();
  }
  expect(texts(arm)).toEqual(['한XAlpha']);
  execute(arm, command(arm, 'undo', {}));
  expect(texts(arm)).toEqual(['XAlpha']);
}, TIMEOUT);

test('suggested_composition_steps_remove_their_own_insertion_instead_of_striking_it', async () => {
  const arm = await openCommandEngine(['abc']);
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  expect(execute(arm, command(arm, 'insertText', { text: 'ㄱ', selection: selection(id, 1, 2), suggesting: WRITER })).status).toBe('applied');
  expect(step(arm, '가', 'ㄱ', { suggesting: WRITER }).status).toBe('applied');
  expect(step(arm, '각', '가', { suggesting: WRITER }).status).toBe('applied');
  expect(texts(arm)).toEqual(['ab각c']);
  const removed = step(arm, '', '각', { suggesting: WRITER });
  expect(removed.status).toBe('applied');
  expect(texts(arm)).toEqual(['abc']);
}, TIMEOUT);

test('keys_the_engine_cannot_type_with_stored_marks_are_typed_then_formatted', async () => {
  // An engine that has not laid the document out takes no resident edit.
  const arm = await openCommandEngine(['abc']);
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  expect(execute(arm, command(arm, 'toggleMark', { mark: { type: 'bold' } })).status).toBe('noop');
  const marked = spyOn(arm.native, 'edit_text_resident_marked').mockReturnValue(undefined);
  const formatted = spyOn(arm.native, 'format_range');
  try {
    expect(step(arm, 'x').status).toBe('applied');
    expect(texts(arm)).toEqual(['xabc']);
    expect(arm.engine.selectionContext(storyRange(selection(id, 0, 1))).bold).toBe(true);
    expect(marked).toHaveBeenCalledTimes(1);
    expect(formatted).toHaveBeenCalledTimes(1);
  } finally {
    formatted.mockRestore();
    marked.mockRestore();
  }
  // Suggested typing keeps the two edits: the formatting is tracked as its own change.
  const suggestedMarked = spyOn(arm.native, 'edit_text_resident_marked');
  const suggestedFormatted = spyOn(arm.native, 'format_range');
  try {
    expect(step(arm, 'y', undefined, { suggesting: WRITER }).status).toBe('applied');
    expect(suggestedMarked).not.toHaveBeenCalled();
    expect(suggestedFormatted).toHaveBeenCalledTimes(1);
  } finally {
    suggestedFormatted.mockRestore();
    suggestedMarked.mockRestore();
  }
}, TIMEOUT);

function timed(arm: CommandArm, kind: 'insertText' | 'replaceSelection', payload: Record<string, unknown>, inputTime: number, lastInputTime = inputTime) {
  return execute(arm, command(arm, kind, payload as never, { inputTime, lastInputTime }));
}

test('cancelling_a_composition_over_a_selection_gives_the_selection_back_with_its_formatting', async () => {
  const arm = await openCommandEngine(['abc def']);
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  expect(execute(arm, command(arm, 'toggleMark', { mark: { type: 'bold' }, selection: selection(id, 4, 7) })).status).toBe('applied');
  expect(timed(arm, 'insertText', { text: 'Z', selection: selection(id, 0) }, 10).status).toBe('applied');
  expect(timed(arm, 'replaceSelection', { text: 'ㄱ', selection: selection(id, 5, 8) }, 100).status).toBe('applied');
  expect(timed(arm, 'insertText', { text: '가', replaceBefore: 'ㄱ' }, 100, 200).status).toBe('applied');
  expect(texts(arm)).toEqual(['Zabc 가']);
  expect(timed(arm, 'insertText', { text: '', replaceBefore: '가' }, 100, 300).status).toBe('applied');
  expect(texts(arm)).toEqual(['Zabc def']);
  expect(arm.engine.selectionContext(storyRange(selection(id, 5, 8))).bold).toBe(true);
  // The typing before the composition is a step of its own.
  execute(arm, command(arm, 'undo', {}));
  expect(texts(arm)).toEqual(['abc def']);
}, TIMEOUT);

async function commandAdmission(arm: CommandArm, workerSelection: ReturnType<typeof selection> | null) {
  const { admitIntent, admitInputIntents, createInputAdmission } = await import(
    new URL('../../../docx-react/src/components/DocxEditor/peerless/inputAdmission.ts', import.meta.url).href
  );
  const admission = createInputAdmission({
    session: {
      state: {}, flush: async () => {},
      submit(kind: DocxCommandKind, payload: DocxCommandPayload, options: SubmitOptions<unknown>) {
        const { after, inputTime, lastInputTime } = options;
        expect(after?.seq).toBe(arm.seq || undefined);
        const intent = command(arm, kind, payload, { afterSeq: after?.seq, inputTime, lastInputTime });
        const result = execute(arm, intent, after && arm.state.selection);
        expect(['applied', 'noop']).toContain(result.status);
        return { id: arm.seq, seq: arm.seq, ack: Promise.resolve(result) };
      },
    },
    viewStore: { getSnapshot: () => ({ workerSelection }), setProvisionalCaret() {} },
    echoPainter: { disable() {}, preview() {} },
  });
  return { admission, admitIntent, admitInputIntents };
}

test('IME cancellation preserves a queued selection and filtered paste has its own undo step', async () => {
  const { normalizeInputEvent } = await import(
    new URL('../../../docx-react/src/components/DocxEditor/peerless/inputEvents.ts', import.meta.url).href
  );
  for (const [source, text] of [['ime', ''], ['ime', 'a'], ['paste', '\f'], ['paste', '\f\nnext']] as const) {
    const arm = await openCommandEngine(['abc def']);
    const id = arm.state.selection!.focus.paraId;
    const { admission, admitIntent, admitInputIntents } = await commandAdmission(arm, null);
    try {
      admitIntent(admission, { kind: 'insertText', payload: { text: 'Z' } }, { inputTime: 10 });
      const selected = selection(id, 5, 8);
      admitIntent(admission, { kind: 'select', payload: { selection: selected } }, { inputTime: 50 });
      if (source === 'ime') {
        const { slot, target } = admission.reserveComposition(100);
        expect(target.kind).toBe('predecessor');
        admission.composeText(slot, text, 110);
        expect(admission.settleComposition(slot, { text: '\u0001', target }, 150).status).toBe('ignored');
        expect(arm.state.selection).toMatchObject(selected);
      } else {
        const event = { source, text, eventId: 1, inputTime: 100 };
        const state = { composing: false, compositionId: null, lastHandledEventId: null, trailingCompositionText: null };
        const { intents, fence } = normalizeInputEvent(event, state);
        admitInputIntents(admission, intents, { source, inputTime: event.inputTime, fence });
        await admission.getSnapshot().tail.ack;
        expect(texts(arm)).toEqual(text.includes('\n') ? ['Zabc ', 'next'] : ['Zabc ']);
        expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
      }
      expect(texts(arm)).toEqual(['Zabc def']);
      expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
      expect(texts(arm)).toEqual(['abc def']);
    } finally { admission.dispose(); }
  }
}, TIMEOUT);

test('a forbidden-only IME commit keeps the selection and peer text while suggesting', async () => {
  const { arm, peer, id, sync } = await collaborators(['abc def.']);
  const selected = selection(id, 4, 7);
  const { admission } = await commandAdmission(arm, selected);
  try {
    admission.setSuggesting(WRITER.name);
    const { slot, target } = admission.reserveComposition(100);
    admission.composeText(slot, 'a', 110);
    expect(texts(arm)).toEqual(['abc defa.']);
    sync(peer, arm);
    peer.engine.insertText({ story: 'body', paraId: id, offset: 9 }, 'X');
    sync(arm, peer);
    const final = admission.settleComposition(slot, { text: '\u0001', target }, 710);
    expect(await final.removal.ack).toMatchObject({ status: 'applied', selection: selected });
    expect(texts(arm)).toEqual(['abc def.X']);
    expect(arm.engine.geometryReader.listRevisions()).toHaveLength(0);
  } finally { admission.dispose(); }
}, TIMEOUT);

test('typing_after_an_empty_preedit_still_replaces_the_original_selection', async () => {
  const arm = await openCommandEngine(['abc def']);
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  expect(timed(arm, 'replaceSelection', { text: 'ㄱ', selection: selection(id, 4, 7) }, 100).status).toBe('applied');
  const empty = timed(arm, 'insertText', { text: '', replaceBefore: 'ㄱ' }, 100, 200);
  expect(empty.status).toBe('applied');
  expect(texts(arm)).toEqual(['abc def']);
  const next = command(arm, 'replaceSelection', { text: 'ㄴ' }, { afterSeq: arm.seq, inputTime: 100, lastInputTime: 300 });
  expect(execute(arm, next, empty.selection).status).toBe('applied');
  expect(texts(arm)).toEqual(['abc ㄴ']);
}, TIMEOUT);

test('redo_cannot_reapply_a_cancelled_preedit_over_a_selection', async () => {
  const arm = await openCommandEngine(['abc def']);
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  expect(timed(arm, 'replaceSelection', { text: 'ㄱ', selection: selection(id, 4, 7) }, 100).status).toBe('applied');
  const cancel = timed(arm, 'insertText', { text: '', replaceBefore: 'ㄱ' }, 100, 200);
  expect(cancel.status).toBe('applied');
  expect(cancel.editState?.canRedo).toBe(false);
  expect(execute(arm, command(arm, 'redo', {})).status).toBe('noop');
  expect(texts(arm)).toEqual(['abc def']);
  expect(timed(arm, 'insertText', { text: 'Z', selection: selection(id, 0) }, 300).status).toBe('applied');
  expect(execute(arm, command(arm, 'undo', {}))).toMatchObject({ status: 'applied', editState: { canRedo: true } });
  expect(texts(arm)).toEqual(['abc def']);
  expect(execute(arm, command(arm, 'redo', {})).status).toBe('applied');
  expect(texts(arm)).toEqual(['Zabc def']);
}, TIMEOUT);

for (const [language, first, converted] of [
  ['Korean', 'ㄱ', undefined],
  ['Japanese', 'かんじ', '漢字'],
  ['Chinese', 'nihao', '你好'],
] as const) {
  test(`redo_of_earlier_typing_cannot_revive_cancelled_${language}_composition`, async () => {
    const arm = await openCommandEngine(['abc def']);
    const id = arm.state.selection!.focus.paraId;
    const selected = selection(id, 5, 8);
    timed(arm, 'insertText', { text: 'Z', selection: selection(id, 0) }, 10);
    expect(texts(arm)).toEqual(['Zabc def']);
    timed(arm, 'replaceSelection', { text: first, selection: selected }, 100);
    expect(texts(arm)).toEqual([`Zabc ${first}`]);
    if (converted) {
      timed(arm, 'insertText', { text: converted, replaceBefore: first }, 100, 150);
      expect(texts(arm)).toEqual([`Zabc ${converted}`]);
    }
    const cancel = timed(arm, 'insertText', { text: '', replaceBefore: converted ?? first }, 100, 200);
    expect(cancel).toMatchObject({ status: 'applied', selection: selected, editState: { canRedo: false } });
    expect(texts(arm)).toEqual(['Zabc def']);
    expect(execute(arm, command(arm, 'undo', {}))).toMatchObject({ status: 'applied', editState: { canRedo: true } });
    expect(texts(arm)).toEqual(['abc def']);
    expect(execute(arm, command(arm, 'redo', {}))).toMatchObject({ status: 'applied', editState: { canRedo: false } });
    expect(texts(arm)).toEqual(['Zabc def']);
    expect(execute(arm, command(arm, 'redo', {})).status).toBe('noop');
    expect(texts(arm)).toEqual(['Zabc def']);
  }, TIMEOUT);
}

test('redo_stops_after_the_committed_composition_before_a_cancellation', async () => {
  const arm = await openCommandEngine(['abc def']);
  const id = arm.state.selection!.focus.paraId;
  timed(arm, 'insertText', { text: 'Z', selection: selection(id, 0) }, 10);
  timed(arm, 'replaceSelection', { text: 'ㄱ', selection: selection(id, 5, 8) }, 100);
  timed(arm, 'insertText', { text: '가', replaceBefore: 'ㄱ' }, 100, 200);
  timed(arm, 'replaceSelection', { text: 'ㄴ', selection: selection(id, 5, 6) }, 300);
  expect(texts(arm)).toEqual(['Zabc ㄴ']);
  expect(timed(arm, 'insertText', { text: '', replaceBefore: 'ㄴ' }, 300, 400).status).toBe('applied');
  expect(execute(arm, command(arm, 'redo', {})).status).toBe('noop');
  expect(texts(arm)).toEqual(['Zabc 가']);
  execute(arm, command(arm, 'undo', {}));
  expect(texts(arm)).toEqual(['Zabc def']);
  execute(arm, command(arm, 'undo', {}));
  expect(texts(arm)).toEqual(['abc def']);
  expect(execute(arm, command(arm, 'redo', {})).editState?.canRedo).toBe(true);
  expect(texts(arm)).toEqual(['Zabc def']);
  expect(execute(arm, command(arm, 'redo', {})).editState?.canRedo).toBe(false);
  expect(texts(arm)).toEqual(['Zabc 가']);
  expect(execute(arm, command(arm, 'redo', {})).status).toBe('noop');
  expect(texts(arm)).toEqual(['Zabc 가']);
}, TIMEOUT);

test('a_composition_over_a_selection_is_one_undo_step_apart_from_the_typing_before_it', async () => {
  const arm = await openCommandEngine(['abc def']);
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  timed(arm, 'insertText', { text: 'Z', selection: selection(id, 0) }, 10);
  timed(arm, 'replaceSelection', { text: 'ㄱ', selection: selection(id, 5, 8) }, 100);
  timed(arm, 'insertText', { text: '가', replaceBefore: 'ㄱ' }, 100, 200);
  expect(texts(arm)).toEqual(['Zabc 가']);
  execute(arm, command(arm, 'undo', {}));
  expect(texts(arm)).toEqual(['Zabc def']);
  execute(arm, command(arm, 'undo', {}));
  expect(texts(arm)).toEqual(['abc def']);
}, TIMEOUT);

test('cancelling_a_composition_over_a_selection_keeps_what_a_collaborator_typed_inside_it_and_elsewhere', async () => {
  const { arm, peer, id, sync } = await collaborators(['abc def']);
  timed(arm, 'replaceSelection', { text: 'x', selection: selection(id, 4, 7) }, 100);
  timed(arm, 'insertText', { text: 'xy', replaceBefore: 'x' }, 100, 200);
  sync(peer, arm);
  expect(execute(peer, command(peer, 'insertText', { text: 'Q', selection: selection(id, 5) })).status).toBe('applied');
  expect(execute(peer, command(peer, 'insertText', { text: 'P', selection: selection(id, 0) })).status).toBe('applied');
  sync(arm, peer);
  expect(texts(arm)).toEqual(['Pabc xQy']);
  expect(timed(arm, 'insertText', { text: '', replaceBefore: 'xy' }, 100, 300).status).toBe('applied');
  sync(peer, arm);
  expect(texts(arm)[0]).toMatch(/^Pabc (Qdef|defQ)$/);
  expect(texts(peer)).toEqual(texts(arm));
}, TIMEOUT);

test('an_empty_step_without_an_input_time_removes_text_typed_over_a_selection_instead_of_undoing', async () => {
  const arm = await openCommandEngine(['abc def']);
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  execute(arm, command(arm, 'replaceSelection', { text: 'ㄱ', selection: selection(id, 4, 7) }));
  expect(step(arm, '', 'ㄱ').status).toBe('applied');
  expect(texts(arm)).toEqual(['abc ']);
}, TIMEOUT);

test('no_character_is_lost_when_a_collaborator_types_inside_the_composed_text_and_the_composition_ends', async () => {
  const { arm, peer, id, sync } = await collaborators(['abc']);
  execute(arm, command(arm, 'select', { selection: selection(id, 3) }));
  expect(step(arm, 'かな').status).toBe('applied');
  sync(peer, arm);
  peer.engine.insertText({ story: 'body', paraId: id, offset: 4 }, 'R');
  sync(arm, peer);
  expect(texts(arm)).toEqual(['abcかRな']);
  step(arm, 'かなじ', 'かな');
  step(arm, '仮名字', 'かなじ');
  sync(peer, arm);
  expect([texts(arm), texts(peer)]).toEqual([['abc仮名字R'], ['abc仮名字R']]);
}, TIMEOUT);

test('no_character_is_lost_when_a_collaborator_deletes_inside_the_composed_text_and_the_composition_ends', async () => {
  const { arm, peer, id, sync } = await collaborators(['abc']);
  execute(arm, command(arm, 'select', { selection: selection(id, 3) }));
  expect(step(arm, 'かな').status).toBe('applied');
  sync(peer, arm);
  peer.engine.deleteRange(storyRange(selection(id, 4, 5)));
  sync(arm, peer);
  expect(texts(arm)).toEqual(['abcか']);
  step(arm, 'かなじ', 'かな');
  step(arm, '仮名字', 'かなじ');
  sync(peer, arm);
  expect([texts(arm), texts(peer)]).toEqual([['abc仮名字'], ['abc仮名字']]);
}, TIMEOUT);

test('a_collaborator_deleting_and_retyping_the_same_character_inside_the_composed_text_keeps_its_character', async () => {
  const { arm, peer, id, sync } = await collaborators(['abc']);
  execute(arm, command(arm, 'select', { selection: selection(id, 3) }));
  expect(step(arm, 'かな').status).toBe('applied');
  sync(peer, arm);
  peer.engine.deleteRange(storyRange(selection(id, 4, 5)));
  expect(texts(peer)).toEqual(['abcか']);
  const retypedAt = { story: 'body', paraId: id, offset: 4 };
  peer.engine.insertText(retypedAt, 'な');
  const retyped = peer.engine.encodeStickyPosition(retypedAt);
  sync(arm, peer);
  expect(texts(arm)).toEqual(['abcかな']);
  step(arm, 'かなじ', 'かな');
  step(arm, '仮名字', 'かなじ');
  sync(peer, arm);
  expect([texts(arm), texts(peer)]).toEqual([['abc仮名字な'], ['abc仮名字な']]);
  const finalPosition = { ...retypedAt, offset: 6 };
  expect(arm.engine.encodeStickyPosition(finalPosition)).toEqual(retyped);
  expect(peer.engine.encodeStickyPosition(finalPosition)).toEqual(retyped);
}, TIMEOUT);

test('a_composition_committed_in_one_step_after_a_collaborator_typed_at_its_caret_keeps_both', async () => {
  const { arm, peer, id, sync } = await collaborators(['abc']);
  const selected = execute(arm, command(arm, 'select', { selection: selection(id, 3) }));
  const caret = expectCaret(selected, { story: 'body', paraId: id, offset: 3 });
  peer.engine.insertText({ story: 'body', paraId: id, offset: 3 }, 'R');
  sync(arm, peer);
  expect(texts(arm)).toEqual(['abcR']);
  execute(arm, command(arm, 'replaceSelection', { text: '仮名字', selection: caret }));
  sync(peer, arm);
  expect([texts(arm), texts(peer)]).toEqual([['abcR仮名字'], ['abcR仮名字']]);
}, TIMEOUT);
