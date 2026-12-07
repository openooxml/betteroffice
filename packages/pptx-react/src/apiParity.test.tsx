import { expect, mock, spyOn, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { act, render, waitFor } from '@testing-library/react';
import type { AsyncCollaborationReplica } from '@betteroffice/pptx';
import { PRESENTATION_COMMAND_MUTATIONS } from '@betteroffice/pptx/worker';
import { deck, open, story } from './worker/peerlessTestHarness';
import { peerlessSessionOpener } from './worker/usePeerlessPresentation';
import { PptxEditor } from './PptxEditor';
import * as publicApi from './index';
import type { PptxAsyncEditorApi } from './worker/createPeerlessEditorApi';
import type { PptxPluginContext } from './plugins/types';

test('selectText results and selection direction match between in-thread and peerless editors',
  () => selectTextParity(false), 30_000);

test('plugin navigation selectText results and selection direction match between in-thread and peerless editors',
  () => selectTextParity(true), 30_000);

async function selectTextParity(viaPlugin: boolean) {
  let context: PptxPluginContext<null> | undefined;
  const plugin = publicApi.definePptxPlugin({
    id: 'select-text-parity',
    createState: () => null,
    initialize(next) { context = next; },
    onEvent(next) { context = next; },
  });
  const direction = () => {
    const target = context?.snapshot.selection?.target;
    return target?.kind === 'text' ? { anchor: target.anchor, focus: target.focus } : null;
  };
  const worker = await open({ plugins: [plugin] });
  const target = await story(worker.api);
  expect(target.text.length).toBeGreaterThanOrEqual(4);
  const insertion = 4;
  const inserted = '😀';
  const text = target.text.slice(0, insertion) + inserted + target.text.slice(insertion);
  const last = text.length;
  const snapshotLength = last + 1;
  const outside = snapshotLength + 1;
  const split = insertion + 1;
  const cases = [
    { start: 1, end: 4, accepted: true },
    { start: 4, end: 1, accepted: true },
    { start: 2, end: 2, accepted: true },
    { start: last, end: last, accepted: true },
    { start: last, end: 1, accepted: true },
    { start: 1, end: last, accepted: true },
    { start: -1, end: 1, accepted: false },
    { start: 1, end: -1, accepted: false },
    { start: snapshotLength, end: 1, accepted: { inThread: true, worker: false },
      difference: 'in-thread accepts the snapshot length' },
    { start: 1, end: snapshotLength, accepted: { inThread: true, worker: false },
      difference: 'in-thread accepts the snapshot length' },
    { start: snapshotLength, end: snapshotLength, accepted: { inThread: true, worker: false },
      difference: 'in-thread accepts the snapshot length' },
    { start: outside, end: 1, accepted: false },
    { start: 1.5, end: 4, accepted: false },
    { start: 1, end: 4.5, accepted: false },
    { start: split, end: 1, accepted: { inThread: true, worker: false },
      difference: 'in-thread accepts an offset inside a surrogate pair' },
    { start: 1, end: split, accepted: { inThread: true, worker: false },
      difference: 'in-thread accepts an offset inside a surrogate pair' },
    { start: split, end: split, accepted: { inThread: true, worker: false },
      difference: 'in-thread accepts an offset inside a surrogate pair' },
  ];
  const exercise = async (api: PptxAsyncEditorApi, engine: 'inThread' | 'worker') => {
    const current = await story(api);
    expect(current.text).toBe(target.text);
    await act(async () => {
      expect(await api.applyEdits({
        expectVersion: await api.version(),
        steps: [{ op: 'insertText', at: 'start', text: inserted, target: {
          kind: 'range', slideId: current.slideId, shapeId: current.shapeId, storyId: current.storyId,
          start: insertion, end: insertion,
        } }],
      })).toMatchObject({ ok: true, applied: true });
    });
    expect((await story(api)).text).toBe(text);
    await waitFor(() => expect(context).toBeDefined());
    const select = async (start: number, end: number): Promise<boolean> => {
      if (!viaPlugin) {
        return api.selectText({ slide: 1, shapeId: current.shapeId, storyId: current.storyId, start, end });
      }
      const result = await context!.navigation.selectText({
        slideId: current.slideId, shapeId: current.shapeId, storyId: current.storyId, anchor: start, focus: end,
      }, { expectVersion: await api.version() });
      return result.ok;
    };
    const offsets = [0];
    for (const character of text) offsets.push(offsets[offsets.length - 1]! + character.length);
    let refused = 0;
    const results = [];
    for (const { start, end, accepted, difference } of cases) {
      const expectedAccepted = typeof accepted === 'boolean' ? accepted : accepted[engine];
      if (accepted !== true) refused++;
      const selection = expectedAccepted
        ? { anchor: start, focus: end }
        : { anchor: 0, focus: offsets[refused]! };
      const expected = {
        slideId: current.slideId, slide: 1,
        target: { kind: 'text' as const, shapeId: current.shapeId, storyId: current.storyId, ...selection },
      };
      if (!expectedAccepted) {
        await act(async () => { expect(await select(selection.anchor, selection.focus)).toBe(true); });
        await waitFor(() => expect(context?.snapshot.selection).toEqual(expected));
      }
      let result!: boolean;
      await act(async () => {
        result = await select(start, end);
      });
      expect(result).toBe(expectedAccepted);
      await waitFor(() => expect(context?.snapshot.selection).toEqual(expected));
      if (!difference) results.push({ accepted: result, selection: direction() });
    }
    return results;
  };

  const workerResults = await exercise(worker.api, 'worker');
  worker.view.unmount();
  context = undefined;
  const font = await readFile(fileURLToPath(new URL('../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
  let api: PptxAsyncEditorApi | undefined;
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const inThread = render(<PptxEditor file={worker.bytes} fonts={[{ family: 'Liberation Sans', bytes: new Uint8Array(font) }]}
    experimentalWorkerOpen={false} plugins={[plugin]} onReady={(ready) => { api = ready; }} />);
  try {
    await waitFor(() => expect(api).toBeDefined(), { timeout: 15_000 });
    expect(await exercise(api!, 'inThread')).toEqual(workerResults);
  } finally { inThread.unmount(); warn.mockRestore(); }
}

for (const inThread of [false, true]) {
  for (const snapshot of [false, true]) {
    test(`API edits notify once per version with inThread=${inThread} snapshot=${snapshot}`, async () => {
      const changed = mock((_change: { version: string }) => {});
      const snapshots = mock(() => {});
      const callbacks = { onDocumentChange: changed, onChange: snapshot ? snapshots : undefined };
      const value = await open(inThread ? {} : callbacks);
      let view: Pick<typeof value.view, 'unmount'> = value.view;
      let api: PptxAsyncEditorApi | undefined = inThread ? undefined : value.api;
      const warn = spyOn(console, 'warn').mockImplementation(() => {});
      try {
        if (inThread) {
          view.unmount();
          const font = await readFile(new URL('../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
          view = render(<PptxEditor fonts={[{ family: 'Liberation Sans', bytes: new Uint8Array(font) }]} file={value.bytes} experimentalWorkerOpen={false}
            {...callbacks} onReady={(ready) => { api = ready; }} />);
          await waitFor(() => expect(api).toBeDefined());
        }
        const access = await api!.handleAsync();
        const slideId = (await access.snapshot()).slides[0]!.id;
        const before = await api!.version();
        expect(changed).not.toHaveBeenCalled();
        expect(snapshots).not.toHaveBeenCalled();
        await act(async () => { await access.setSlideNotes(slideId, 'API speaker notes'); });
        const version = await api!.version();
        expect(version).not.toBe(before);
        await waitFor(() => expect(changed).toHaveBeenCalledTimes(1));
        expect(changed.mock.calls[0]).toEqual([{ version }]);
        expect(snapshots).toHaveBeenCalledTimes(snapshot ? 1 : 0);
        await act(async () => { await api!.refresh(); await api!.goToSlide(1); });
        expect(changed).toHaveBeenCalledTimes(1);
        expect(snapshots).toHaveBeenCalledTimes(snapshot ? 1 : 0);
      } finally { view.unmount(); warn.mockRestore(); }
    });
  }
}

test('the root exports the command admission error and no unavailable error', () => {
  const error = new publicApi.PptxCommandAdmissionError('read-only');
  expect(error).toBeInstanceOf(Error);
  expect(error).toMatchObject({ name: 'PptxCommandAdmissionError', code: 'read-only' });
  expect(publicApi).not.toHaveProperty('PptxAsyncEditorUnavailableError');
});

async function openAsyncEditor(route: 'worker' | 'in-thread', readOnly = false) {
  if (route === 'worker') return open({ readOnly });
  const file = await deck();
  const font = await readFile(new URL('../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
  let api: PptxAsyncEditorApi | undefined;
  const view = render(<PptxEditor file={file} fonts={[{ family: 'Liberation Sans', bytes: new Uint8Array(font) }]}
    experimentalWorkerOpen={false} readOnly={readOnly} onReady={(ready) => { api = ready; }} />);
  await waitFor(() => expect(api).toBeDefined(), { timeout: 15_000 });
  return { api: api!, view };
}

const commentDraft = { author: 'Writer', text: 'Comment', created: '2026-01-01T00:00:00Z' };
const asyncMutationMethods = [...PRESENTATION_COMMAND_MUTATIONS, 'registerFont', 'registerFallbackFont'] as const;

async function expectInvalidArguments(operation: Promise<unknown>) {
  await expect(operation).rejects.toBeInstanceOf(publicApi.PptxCommandAdmissionError);
  await expect(operation).rejects.toMatchObject({ code: 'invalid-arguments' });
}

for (const route of ['worker', 'in-thread'] as const) {
  for (const code of ['invalid-arguments', 'read-only'] as const) {
    test(`${route} handleAsync mutations reject with ${code}`, async () => {
      const { api, view } = await openAsyncEditor(route, code === 'read-only');
      try {
        const access = await api.handleAsync();
        const slide = (await access.snapshot()).slides[0]!;
        const shapeId = slide.shapes[0]!.id;
        const font = { family: 'Invalid Sans', bytes: new Uint8Array() };
        const args: Record<typeof asyncMutationMethods[number], unknown[]> = {
          insertTableRow: [slide.id, shapeId, -1, 'before'],
          deleteTableRow: [slide.id, shapeId, -1],
          insertTableColumn: [slide.id, shapeId, -1, 'before'],
          deleteTableColumn: [slide.id, shapeId, -1],
          setShapeFill: [slide.id, shapeId, '#abcd'],
          setShapeStroke: [slide.id, shapeId, { widthPt: -1 }],
          setShapeAdjust: [slide.id, shapeId, { 'invalid-name': 1 }],
          removeShape: [slide.id, 'missing-shape'],
          bringShapeToFront: [slide.id, 'missing-shape'],
          sendShapeToBack: [slide.id, 'missing-shape'],
          bringShapeForward: [slide.id, 'missing-shape'],
          sendShapeBackward: [slide.id, 'missing-shape'],
          insertSlide: [-1],
          deleteSlide: ['missing-slide'],
          moveSlide: [slide.id, -1],
          duplicateSlide: [slide.id, -1],
          setSlideNotes: [slide.id, '\u0000'],
          addComment: [slide.id, { ...commentDraft, text: '' }],
          replyToComment: ['missing-comment', commentDraft],
          setCommentStatus: ['missing-comment', true],
          setCommentPosition: ['missing-comment', { xEmu: 0, yEmu: 0 }],
          removeComment: ['missing-comment'],
          setCommentFlavor: ['unknown'],
          propose: ['Writer', null, []],
          acceptProposal: ['missing-proposal'],
          rejectProposal: ['missing-proposal'],
          registerFont: [font],
          registerFallbackFont: [font],
        };
        const refusals: { method: typeof asyncMutationMethods[number]; code: unknown }[] = [];
        await act(async () => {
          for (const method of asyncMutationMethods) {
            try {
              await Reflect.apply(access[method], access, args[method]);
              refusals.push({ method, code: 'resolved' });
            } catch (error) {
              refusals.push({ method, code: error instanceof publicApi.PptxCommandAdmissionError ? error.code : error });
            }
          }
        });
        expect(refusals).toEqual(asyncMutationMethods.map((method) => ({ method, code })));
      } finally { view.unmount(); }
    }, 30_000);
  }

  test(`${route} handleAsync refuses a reply to a legacy comment`, async () => {
    const { api, view } = await openAsyncEditor(route);
    try {
      const access = await api.handleAsync();
      const slideId = (await access.snapshot()).slides[0]!.id;
      await act(async () => {
        await access.setCommentFlavor('legacy');
        const { commentId } = await access.addComment(slideId, commentDraft);
        await expectInvalidArguments(access.replyToComment(commentId, commentDraft));
      });
    } finally { view.unmount(); }
  }, 30_000);

  test(`${route} handleAsync refuses comments positioned on only one axis`, async () => {
    const { api, view } = await openAsyncEditor(route);
    try {
      const access = await api.handleAsync();
      const slideId = (await access.snapshot()).slides[0]!.id;
      await act(async () => {
        for (const position of [{ xEmu: 100 }, { yEmu: 100 }]) {
          await expectInvalidArguments(access.addComment(slideId, { ...commentDraft, ...position }));
        }
      });
    } finally { view.unmount(); }
  }, 30_000);

  test(`${route} handleAsync mutations undo one at a time`, async () => {
    const { api, view } = await openAsyncEditor(route);
    try {
      const access = await api.handleAsync();
      const slideIds = async () => (await access.snapshot()).slides.map((slide) => slide.id);
      const before = await slideIds();
      await act(async () => {
        await access.insertSlide(before.length);
        await access.insertSlide(before.length + 1);
      });
      const after = await slideIds();
      expect(after.slice(0, -2)).toEqual(before);
      await act(async () => { expect(await api.commands.execute('undo', null)).toMatchObject({ ok: true }); });
      expect(await slideIds()).toEqual(after.slice(0, -1));
      await act(async () => { expect(await api.commands.execute('undo', null)).toMatchObject({ ok: true }); });
      expect(await slideIds()).toEqual(before);
    } finally { view.unmount(); }
  }, 30_000);
}

test('peer-less collaboration without a clientId generates one for the session and the replica', async () => {
  const initial = await open();
  initial.view.unmount();
  const opener = spyOn(peerlessSessionOpener, 'open');
  opener.mockClear();
  const replicas: (AsyncCollaborationReplica | null)[] = [];
  const onReplica = (replica: AsyncCollaborationReplica | null) => { replicas.push(replica); };
  const view = render(<PptxEditor fonts={[]} file={initial.bytes} collaboration={{ onReplica }} />);
  try {
    await waitFor(() => expect(replicas.some(Boolean)).toBe(true));
    await act(async () => {
      view.rerender(<PptxEditor fonts={[]} file={initial.bytes} collaboration={{ onReplica }} />);
      await new Promise((resolve) => setTimeout(resolve, 20));
    });
    expect(opener).toHaveBeenCalledTimes(1);
    const clientId = replicas[0]!.clientId;
    expect(Number.isSafeInteger(clientId)).toBe(true);
    expect(opener.mock.calls[0]![1]).toMatchObject({ collaboration: { clientId } });
    expect(await replicas[0]!.encodeStateVector()).toBeInstanceOf(Uint8Array);
  } finally { view.unmount(); opener.mockRestore(); }
});

test('in-thread collaboration without a clientId publishes a replica', async () => {
  const { view, bytes } = await open();
  view.unmount();
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const replicas: (AsyncCollaborationReplica | null)[] = [];
  const fallback = render(<PptxEditor fonts={[]} file={bytes} experimentalWorkerOpen={false}
    collaboration={{ onReplica: (replica) => { replicas.push(replica); } }} />);
  try {
    await waitFor(() => expect(replicas.some(Boolean)).toBe(true));
    expect(Number.isSafeInteger(replicas.find(Boolean)!.clientId)).toBe(true);
  } finally { fallback.unmount(); warn.mockRestore(); }
});

test('in-thread collaboration generates a new clientId when the file is replaced', async () => {
  const { view, bytes } = await open();
  view.unmount();
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const replicas: AsyncCollaborationReplica[] = [];
  const onReplica = (replica: AsyncCollaborationReplica | null) => { if (replica) replicas.push(replica); };
  const fallback = render(<PptxEditor fonts={[]} file={bytes} experimentalWorkerOpen={false} collaboration={{ onReplica }} />);
  try {
    await waitFor(() => expect(replicas).toHaveLength(1));
    await act(async () => {
      fallback.rerender(<PptxEditor fonts={[]} file={bytes.slice()} experimentalWorkerOpen={false} collaboration={{ onReplica }} />);
    });
    await waitFor(() => expect(replicas).toHaveLength(2));
    expect(replicas[1]!.clientId).not.toBe(replicas[0]!.clientId);
  } finally { fallback.unmount(); warn.mockRestore(); }
});

test('in-thread collaboration generates a new clientId when fonts reopen the deck', async () => {
  const { view, bytes } = await open();
  view.unmount();
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const font = await readFile(new URL('../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
  const replicas: AsyncCollaborationReplica[] = [];
  const onReplica = (replica: AsyncCollaborationReplica | null) => { if (replica) replicas.push(replica); };
  const fallback = render(<PptxEditor fonts={[]} file={bytes} experimentalWorkerOpen={false} collaboration={{ onReplica }} />);
  try {
    await waitFor(() => expect(replicas).toHaveLength(1));
    await act(async () => {
      fallback.rerender(<PptxEditor fonts={[{ family: 'Liberation Sans', bytes: new Uint8Array(font) }]} file={bytes}
        experimentalWorkerOpen={false} collaboration={{ onReplica }} />);
    });
    await waitFor(() => expect(replicas).toHaveLength(2));
    expect(replicas[1]!.clientId).not.toBe(replicas[0]!.clientId);
  } finally { fallback.unmount(); warn.mockRestore(); }
});

test('the peer-less async API exports structured content and markdown like the handle', async () => {
  const value = await open();
  try {
    const access = await value.api.handleAsync();
    const structured = await value.api.exportStructured();
    expect(structured.ok).toBe(true);
    expect(structured).toEqual(await access.exportStructured());
    const markdown = await value.api.exportMarkdown({ includeNotes: false });
    expect(markdown.ok).toBe(true);
    expect(markdown).toEqual(await access.exportMarkdown({ includeNotes: false }));
  } finally { value.view.unmount(); }
});

test('the in-thread async API exports structured content and markdown like the handle', async () => {
  const { view, bytes } = await open();
  view.unmount();
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  let api: PptxAsyncEditorApi | undefined;
  const font = await readFile(new URL('../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
  const fallback = render(<PptxEditor fonts={[{ family: 'Liberation Sans', bytes: new Uint8Array(font) }]} file={bytes}
    experimentalWorkerOpen={false} onReady={(value) => { api = value; }} />);
  try {
    await waitFor(() => expect(api).toBeDefined());
    const access = await api!.handleAsync();
    const structured = await api!.exportStructured();
    expect(structured.ok).toBe(true);
    expect(structured).toEqual(await access.exportStructured());
    const markdown = await api!.exportMarkdown();
    expect(markdown.ok).toBe(true);
    expect(markdown).toEqual(await access.exportMarkdown());
    expect((await api!.save()).byteLength).toBeGreaterThan(0);
    expect((await api!.saveAsync()).byteLength).toBeGreaterThan(0);
  } finally { fallback.unmount(); warn.mockRestore(); }
});
