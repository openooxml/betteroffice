import { afterEach, beforeEach, expect, mock, spyOn, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import { runInNewContext } from 'node:vm';
import { act, fireEvent, render, waitFor } from '@testing-library/react';
import JSZip from 'jszip';
import { openPresentation, ProposalPictureMediaTooLargeError, StaleProposalError, type AsyncCollaborationReplica, type PresentationHandle } from '@betteroffice/pptx';
import { PRESENTATION_COMMAND_MUTATIONS } from '@betteroffice/pptx/worker';
import { directMutationCases, directMutationError, pictureMutationCases, pictureTransportCases } from '../../pptx/src/session/__fixtures__/directMutations';
import { addSourceLayouts } from '../../pptx/src/session/__fixtures__/sourceLayouts';
import { commandMetafileSvgModule, type MetafileSvgModule } from '../../pptx/src/session/metafileSvg';
import { metafileWasmAssetUrl } from '../../pptx/src/wasm/asset';
import { pngPicturesFixture } from '../../pptx/test/__fixtures__/pngPicturesFixture';
import * as engine from '../../pptx/src/wasm/engine';
import * as pngEngine from '../../pptx/src/wasm/enginePng';
import * as exportFaces from '../../pptx/src/wasm/exportFaces';
import { asyncReadsFixture, emfPart, pngPart, truncatedEmfPart, unrenderedEmfPart } from './__fixtures__/asyncReads';
import { deck, open, replyControl, story, type as typeText } from './worker/peerlessTestHarness';
import { peerlessSessionOpener, peerlessViewStoreFactory } from './worker/usePeerlessPresentation';
import { PptxEditor, type PptxEditorApi } from './PptxEditor';
import * as publicApi from './index';
import type { PptxAsyncEditorAccess, PptxAsyncEditorApi } from './worker/createPeerlessEditorApi';
import type { PptxPluginContext } from './plugins/types';

const { engineKind, PptxDocument } = engine;

let originalImage: typeof Image;
beforeEach(() => {
  originalImage = globalThis.Image;
  class LoadedImage {
    onload: (() => void) | null = null;
    naturalWidth = 1;
    naturalHeight = 1;
    set src(_url: string) { queueMicrotask(() => this.onload?.()); }
  }
  globalThis.Image = LoadedImage as unknown as typeof Image;
});
afterEach(() => { globalThis.Image = originalImage; });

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

const fontPath = new URL('../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url);
const monoFontPath = new URL('../../fonts/assets/LiberationMono-Regular.ttf', import.meta.url);

function stubMetafileWasmLoad() {
  return spyOn(commandMetafileSvgModule, 'load').mockImplementation(async () => {
    const module = await engine.metafileSvgBindings();
    const bytes = new Uint8Array(await readFile(metafileWasmAssetUrl()));
    await module.default({ module_or_path: bytes });
    return module;
  });
}

type EditorRoute = 'worker' | 'in-thread';

async function openAsyncEditor(route: EditorRoute, readOnly = false, file?: Uint8Array, initialUpdate?: Uint8Array, clientId?: number,
  onSave?: (bytes: Uint8Array) => void) {
  const collaboration = initialUpdate && { clientId: 9121, initialUpdate };
  if (route === 'worker') return open({ readOnly, ...(file && { file }), collaboration, clientId, onSave });
  file ??= await deck();
  const font = await readFile(fontPath);
  let api: PptxAsyncEditorApi | undefined;
  const view = render(<PptxEditor file={file} fonts={[{ family: 'Liberation Sans', bytes: new Uint8Array(font) }]}
    experimentalWorkerOpen={false} readOnly={readOnly} collaboration={collaboration} clientId={clientId} onSave={onSave}
    onReady={(ready) => { api = ready; }} />);
  await waitFor(() => expect(api).toBeDefined(), { timeout: 15_000 });
  return { api: api!, view };
}

async function selectStoryStart(api: PptxAsyncEditorApi) {
  const target = await story(api);
  const { shapeId, storyId } = target;
  await act(async () => { expect(await api.selectText({ slide: 1, shapeId, storyId, start: 0, end: 0 })).toBe(true); });
  return target;
}

const missingPart = 'ppt/media/missing.emf';
const asyncReadCases = {
  async renderPng(access, direct, _route, api) {
    const canvas = Object.getOwnPropertyDescriptor(globalThis, 'OffscreenCanvas');
    const encode = spyOn(HTMLCanvasElement.prototype, 'toBlob').mockImplementation((callback) =>
      callback(new Blob([Uint8Array.of(137, 80, 78, 71)])));
    Reflect.deleteProperty(globalThis, 'OffscreenCanvas');
    try {
      const target = { slide: direct.snapshot().slides[0]!.id };
      const options = { scale: 2, background: 'transparent' } as const;
      const expected = await direct.renderPng(target, options);
      expect(await access.renderPng(target, options)).toEqual(expected);
      expect(await api.renderPng(target, options)).toEqual(expected);
      if (engineKind === 'wasm') expect(encode).toHaveBeenCalledTimes(3);
      await expect(access.renderPng({ slide: -1 })).rejects.toThrow('out of range');
    } finally {
      if (canvas) Object.defineProperty(globalThis, 'OffscreenCanvas', canvas);
      encode.mockRestore();
    }
  },
  async isProposalsAvailable(access, direct) {
    expect(await access.isProposalsAvailable()).toBe(direct.isProposalsAvailable());
  },
  async anchorCaret(access, direct) {
    const storyId = direct.snapshot().slides[0]!.shapes[0]!.textStories[0]!.id;
    expect(await access.anchorCaret(storyId, 1)).toEqual(direct.anchorCaret(storyId, 1));
  },
  async resolveCaretAnchor(access, direct) {
    const storyId = direct.snapshot().slides[0]!.shapes[0]!.textStories[0]!.id;
    const anchor = direct.anchorCaret(storyId, 1);
    const expected = direct.resolveCaretAnchor(anchor);
    expect(expected).toBe(1);
    expect(await access.resolveCaretAnchor(anchor)).toBe(expected);
    const missing = { ...anchor, storyId: 'missing-story' };
    expect(await access.resolveCaretAnchor(missing)).toBe(direct.resolveCaretAnchor(missing));
  },
  async readCommandContent(access, direct) {
    const version = await access.version();
    expect(await access.readCommandContent()).toEqual({ ...direct.readCommandContent(), version });
    const request = { slideIds: [direct.snapshot().slides[1]!.id] };
    expect(await access.readCommandContent(request)).toEqual({ ...direct.readCommandContent(request), version });
  },
  async layouts(access, direct) {
    const expected = direct.layouts();
    expect(expected).toHaveLength(2);
    expect(expected[0]).toMatchObject({ name: null, type: null, placeholders: [] });
    expect(expected[1]!.placeholders).toEqual([
      { id: '8', name: 'Heading', type: 'title', idx: 4 },
      { id: '9', name: 'Unspecified', type: null, idx: null },
    ]);
    expect(await access.layouts()).toEqual(expected);
    expect(await access.layouts()).toEqual(expected);
  },
  async mediaBytes(access, direct, _route, api) {
    for (const part of [pngPart, emfPart]) {
      const expected = direct.mediaBytes(part);
      expect(expected.byteLength).toBeGreaterThan(0);
      expect(await access.mediaBytes(part)).toEqual(expected);
      expect(await api.mediaBytes(part)).toEqual(expected);
    }
    expect(() => direct.mediaBytes(missingPart)).toThrow('media part was not found');
    await expect(access.mediaBytes(missingPart)).rejects.toThrow('media part was not found');
    await expect(api.mediaBytes(missingPart)).rejects.toThrow('media part was not found');
  },
  async metafileSvg(access, direct, route) {
    const expected = direct.metafileSvg(emfPart);
    expect(expected).toBeInstanceOf(Uint8Array);
    expect(direct.mediaBytes(truncatedEmfPart)).toHaveLength(44);
    const refused = [pngPart, missingPart, truncatedEmfPart].map((part) => ({ part, svg: direct.metafileSvg(part) }));
    const lean = route === 'worker' && engineKind !== 'native'
      ? spyOn(PptxDocument.prototype, 'metafileSvg').mockReturnValue(undefined) : undefined;
    try {
      const first = await access.metafileSvg(emfPart);
      expect(first).toEqual(expected);
      first!.fill(0);
      expect(await access.metafileSvg(emfPart)).toEqual(expected);
      for (const { part, svg } of refused) {
        expect(svg).toBeUndefined();
        expect(await access.metafileSvg(part)).toBe(svg);
      }
    } finally { lean?.mockRestore(); }
  },
} satisfies Partial<Record<keyof PptxAsyncEditorAccess,
  (access: PptxAsyncEditorAccess, direct: PresentationHandle, route: EditorRoute, api: PptxAsyncEditorApi) => Promise<void>>>;

const commentDraft = { author: 'Writer', text: 'Comment', created: '2026-01-01T00:00:00Z' };
const asyncMutationMethods = [...PRESENTATION_COMMAND_MUTATIONS, 'registerFont', 'registerFallbackFont'] as const;

async function expectAdmissionError(operation: Promise<unknown>, code = 'invalid-arguments') {
  await expect(operation).rejects.toBeInstanceOf(publicApi.PptxCommandAdmissionError);
  await expect(operation).rejects.toMatchObject({ name: 'PptxCommandAdmissionError', message: code, code });
}

async function expectDirectError(operation: Promise<unknown>, expected: Error, message = expected.message) {
  const actual = await operation.catch((error: unknown) => error);
  expect(actual).toBeInstanceOf(Error);
  expect(Object.getPrototypeOf(actual)).toBe(Object.getPrototypeOf(expected));
  expect(actual).toMatchObject({ name: expected.name, message });
}

const directMutationMembers = Object.keys(directMutationCases('', '')) as (keyof ReturnType<typeof directMutationCases>)[];
const engineValidatedMethods: readonly string[] = [...directMutationMembers, 'setSlideLayout', 'groupShapes', 'ungroupShapes'];

type SetSlideLayoutArgs = Parameters<PresentationHandle['setSlideLayout']>;
type SlideLayoutAccess = PptxAsyncEditorAccess & {
  setSlideLayout(...args: SetSlideLayoutArgs): Promise<void>;
};

const originalSlideLayout = 'ppt/slideLayouts/slideLayout1.xml';
const targetSlideLayout = 'ppt/slideLayouts/slideLayout2.xml';

async function slideLayoutDeck(extraShapes = false): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await deck());
  await addSourceLayouts(zip);
  const placeholder = '<p:ph type="title" idx="2"/>';
  const layoutShape = `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr>${placeholder}</p:nvPr></p:nvSpPr><p:spPr/></p:sp>`;
  const layout = await zip.file(originalSlideLayout)!.async('string');
  zip.file(originalSlideLayout, layout.replace('<p:spTree/>', `<p:spTree>${layoutShape}</p:spTree>`));
  const slidePath = 'ppt/slides/slide1.xml';
  let slide = (await zip.file(slidePath)!.async('string')).replace('<p:cNvSpPr txBox="1"/><p:nvPr/>',
    `<p:cNvSpPr txBox="1"/><p:nvPr>${placeholder}</p:nvPr>`);
  if (extraShapes) {
    const body = '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="3"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>';
    const plain = '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Plain"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>';
    slide = slide.replace('</p:spTree>', `${body}${plain}</p:spTree>`);
  }
  zip.file(slidePath, slide);
  return zip.generateAsync({ type: 'uint8array' });
}

test('legacy sync save ignores a click event', async () => {
  const file = await deck();
  const font = await readFile(fontPath);
  let api: PptxEditorApi | undefined;
  const view = render(<PptxEditor legacySyncApi experimentalWorkerOpen={false} file={file}
    fonts={[{ family: 'Liberation Sans', bytes: new Uint8Array(font) }]} onReady={(ready) => { api = ready; }} />);
  try {
    await waitFor(() => expect(api).toBeDefined(), { timeout: 15_000 });
    const plain = api!.save();
    expect(Reflect.apply(api!.save, api, [new MouseEvent('click')])).toEqual(plain);
  } finally { view.unmount(); }
}, 30_000);

for (const route of ['worker', 'in-thread'] as const) {
  for (const member of directMutationMembers) {
    test(`${route} handleAsync ${member} matches the direct mutation receipt and state`, async () => {
      const file = await deck();
      const clientId = 7811;
      const direct = openPresentation(file, { clientId });
      try {
        const { api, view } = await openAsyncEditor(route, false, file, undefined, clientId);
        try {
          const access = await api.handleAsync();
          const { slideId, storyId } = await story(api);
          const { valid } = directMutationCases(slideId, storyId)[member];
          await act(async () => {
            const expected = Reflect.apply(direct[member], direct, valid);
            expect(await Reflect.apply(access[member], access, valid)).toEqual(expected);
            if (member === 'insertText') {
              const plain = direct.insertText(storyId, 0, 'Plain ');
              expect(await access.insertText(storyId, 0, 'Plain ')).toEqual(plain);
            }
          });
          expect(await access.snapshot()).toEqual(direct.snapshot());
          const expected = direct.readContent();
          const actual = await access.readContent();
          expect(expected.ok && actual.ok).toBe(true);
          if (expected.ok && actual.ok) expect(actual.stories).toEqual(expected.stories);
          expect(await access.story(storyId)).toEqual(direct.story(storyId));
        } finally { view.unmount(); }
      } finally { direct.dispose(); }
    }, 30_000);

    test(`${route} handleAsync ${member} rejects invalid arguments without editing`, async () => {
      const file = await deck();
      const opened = await openAsyncEditor(route, false, file);
      const { api, view } = opened;
      const commands = 'commands' in opened ? opened.commands : undefined;
      const direct = openPresentation(file);
      try {
        const access = await api.handleAsync();
        const { slideId, storyId } = await story(api);
        const mutation = directMutationCases(slideId, storyId)[member];
        const invalidCases = 'missingSlide' in mutation ? [mutation.invalid, mutation.missingSlide] : [mutation.invalid];
        const before = await access.version();
        await act(async () => {
          for (const args of invalidCases) {
            const expected = directMutationError(() => Reflect.apply(direct[member], direct, args));
            const start = commands?.length ?? 0;
            await expectDirectError(Reflect.apply(access[member], access, args), expected);
            if (commands) expect(commands.slice(start)).toMatchObject([{ kind: 'invoke', payload: { method: member } }]);
            expect(await access.version()).toBe(before);
          }
        });
      } finally { direct.dispose(); view.unmount(); }
    }, 30_000);
  }

  test(`${route} handleAsync groups and ungroups shapes like the direct handle`, async () => {
    const file = await deck();
    const clientId = 7811;
    const direct = openPresentation(file, { clientId });
    try {
      const { api, view } = await openAsyncEditor(route, false, file, undefined, clientId);
      try {
        const access = await api.handleAsync();
        const { slideId, storyId } = await story(api);
        const [, card] = directMutationCases(slideId, storyId).addShape.valid;
        await act(async () => {
          const added = direct.addShape(slideId, card);
          expect(await access.addShape(slideId, card)).toEqual(added);
          const text = direct.snapshot().slides[0]!.shapes[0]!.id;
          await expectDirectError(access.groupShapes(slideId, [text]),
            directMutationError(() => direct.groupShapes(slideId, [text])));
          const group = direct.groupShapes(slideId, [text, added.shapeId]);
          expect(await access.groupShapes(slideId, [text, added.shapeId])).toEqual(group);
          expect(await access.snapshot()).toEqual(direct.snapshot());
          const ungrouped = direct.ungroupShapes(slideId, group.shapeId);
          expect(ungrouped.shapeIds).toEqual([text, added.shapeId]);
          expect(await access.ungroupShapes(slideId, group.shapeId)).toEqual(ungrouped);
        });
        expect(await access.snapshot()).toEqual(direct.snapshot());
      } finally { view.unmount(); }
    } finally { direct.dispose(); }
  }, 30_000);

  for (const mapped of [false, true]) {
    test(`${route} handleAsync setSlideLayout matches the direct state and save ${mapped ? 'with' : 'without'} mapping`, async () => {
      const file = await slideLayoutDeck();
      const clientId = 7811;
      const font = await readFile(fontPath);
      const direct = openPresentation(file, { clientId, fonts: [{ family: 'Liberation Sans', bytes: new Uint8Array(font) }] });
      try {
        const { api, view } = await openAsyncEditor(route, false, file, undefined, clientId);
        try {
          const access = await api.handleAsync() as SlideLayoutAccess;
          const slide = direct.snapshot().slides[0]!;
          const shape = slide.shapes[0]!;
          const args: SetSlideLayoutArgs = mapped
            ? [slide.id, targetSlideLayout, [[shape.id, '8']]]
            : [slide.id, targetSlideLayout];
          await act(async () => {
            direct.setSlideLayout(...args);
            await expect(access.setSlideLayout(...args)).resolves.toBeUndefined();
          });
          const expected = direct.snapshot();
          expect(expected.slides[0]!.layoutPartPath).toBe(targetSlideLayout);
          expect(expected.slides[0]!.shapes[0]!.placeholder).toMatchObject({ index: mapped ? 4 : 2 });
          expect(await access.snapshot()).toEqual(expected);
          expect(await api.saveAsync()).toEqual(direct.save());
        } finally { view.unmount(); }
      } finally { direct.dispose(); }
    }, 30_000);
  }

  test(`${route} handleAsync setSlideLayout rejects invalid targets without editing`, async () => {
    const file = await slideLayoutDeck(true);
    const { api, view } = await openAsyncEditor(route, false, file);
    const direct = openPresentation(file);
    try {
      const access = await api.handleAsync() as SlideLayoutAccess;
      const before = await access.snapshot();
      const slide = before.slides[0]!;
      const [title, body, plain] = slide.shapes;
      const invalidCases: SetSlideLayoutArgs[] = [
        ['missing-slide', targetSlideLayout],
        [slide.id, 'ppt/slideLayouts/missing.xml'],
        [slide.id, targetSlideLayout, [['missing-shape', '8']]],
        [slide.id, targetSlideLayout, [[title!.id, '99']]],
        [slide.id, targetSlideLayout, [[title!.id, '8'], [body!.id, '8']]],
        [slide.id, targetSlideLayout, [[plain!.id, '8']]],
      ];
      const version = await access.version();
      await act(async () => {
        for (const args of invalidCases) {
          const expected = directMutationError(() => direct.setSlideLayout(...args));
          await expectDirectError(access.setSlideLayout(...args), expected);
          expect(await access.version()).toBe(version);
          expect(await access.snapshot()).toEqual(before);
        }
      });
    } finally { direct.dispose(); view.unmount(); }
  }, 30_000);

  test(`${route} handleAsync addPicture matches direct draft outcomes`, async () => {
    const file = await deck();
    const clientId = 7811;
    const opened = await openAsyncEditor(route, false, file, undefined, clientId);
    const { api, view } = opened;
    const commands = 'commands' in opened ? opened.commands : undefined;
    const direct = openPresentation(file, { clientId });
    try {
      const access = await api.handleAsync();
      const { slideId, storyId } = await story(api);
      const [, draft] = directMutationCases(slideId, storyId).addPicture.valid;
      const columnCase = 'extra key before invalid name';
      const cases = { ...pictureMutationCases(slideId), [columnCase]: [slideId, { extra: true, ...draft, name: 42 }] };
      await act(async () => {
        for (const [label, args] of Object.entries(cases)) {
          const before = await access.version();
          let receipt: ReturnType<PresentationHandle['addPicture']> | undefined;
          let error: Error | undefined;
          try { receipt = Reflect.apply(direct.addPicture, direct, args); }
          catch (caught) {
            if (!(caught instanceof Error)) throw caught;
            error = caught;
          }
          if (label === 'array rect') expect(error?.message).toBe(engineKind === 'native' ? undefined : 'rect must be an object');
          const start = commands?.length ?? 0;
          const operation = Reflect.apply(access.addPicture, access, args);
          if (label === columnCase) {
            if (!error) throw new Error('Expected the direct picture draft to fail parsing');
            const message = error.message.replace(/(\bcolumn )(\d+)$/, (_match, prefix, column) =>
              prefix + (Number(column) - '"extra":true,'.length));
            if (engineKind === 'native') expect(message).not.toBe(error.message);
            else expect(message).toBe('name must be text');
            await expectDirectError(operation, error, message);
          } else if (error) await expectDirectError(operation, error);
          else expect(await operation).toEqual(receipt);
          if (commands) expect(commands.slice(start)).toMatchObject([{ kind: 'invoke', payload: { method: 'addPicture' } }]);
          if (error) expect(await access.version()).toBe(before);
        }
      });
      expect(await access.snapshot()).toEqual(direct.snapshot());
    } finally { direct.dispose(); view.unmount(); }
  }, 30_000);

  test(`${route} handleAsync addPicture refuses unmeasurable or oversized media before posting`, async () => {
    const file = await deck();
    const opened = await openAsyncEditor(route, false, file);
    const { api, view } = opened;
    const commands = 'commands' in opened ? opened.commands : undefined;
    const direct = openPresentation(file);
    try {
      const access = await api.handleAsync();
      const { slideId } = await story(api);
      const before = await access.version();
      await act(async () => {
        for (const { args, message } of Object.values(pictureTransportCases(slideId))) {
          const expected = directMutationError(() => Reflect.apply(direct.addPicture, direct, args));
          if (message !== undefined) expect(expected.message).not.toBe(message);
          const start = commands?.length ?? 0;
          await expectDirectError(Reflect.apply(access.addPicture, access, args),
            message === undefined ? expected : new Error(message));
          expect(await access.version()).toBe(before);
          if (commands) expect(commands).toHaveLength(start);
        }
      });
    } finally { direct.dispose(); view.unmount(); }
  }, 30_000);

  test(`${route} handleAsync addPicture accepts class and cross-realm rectangles`, async () => {
    const file = await deck();
    const clientId = 7811;
    const { api, view } = await openAsyncEditor(route, false, file, undefined, clientId);
    const direct = openPresentation(file, { clientId });
    try {
      const access = await api.handleAsync();
      const { slideId, storyId } = await story(api);
      const [, draft] = directMutationCases(slideId, storyId).addPicture.valid;
      class Rectangle {
        x = 200000;
        y = 200000;
        width = 1500000;
        height = 900000;
      }
      const rects = [new Rectangle(), runInNewContext('({ x: 200000, y: 200000, width: 1500000, height: 900000 })') as Rectangle];
      await act(async () => {
        for (const rect of rects) {
          const input = { ...draft, rect, extra: () => {} };
          const expected = direct.addPicture(slideId, input);
          const operation = access.addPicture(slideId, input);
          input.name = 'Changed name';
          input.rect.x = 0;
          expect(await operation).toEqual(expected);
        }
      });
      expect(await access.snapshot()).toEqual(direct.snapshot());
      direct.dispose();
      expect(() => direct.addPicture(slideId, { ...draft, get rect(): never { throw new Error('rectangle accessed'); } }))
        .toThrow('presentation handle is disposed');
    } finally { direct.dispose(); view.unmount(); }
  }, 30_000);

  test(`${route} handleAsync insertText rejects read-only before copying a circular style`, async () => {
    const { api, view } = await openAsyncEditor(route, true);
    try {
      const access = await api.handleAsync();
      const { storyId } = await story(api);
      const style: { bold: boolean; cycle?: unknown } = { bold: true };
      style.cycle = style;
      await expectAdmissionError(access.insertText(storyId, 0, 'Styled', style), 'read-only');
    } finally { view.unmount(); }
  }, 30_000);

  test(`${route} handleAsync insertText copies the style at call time`, async () => {
    const { api, view } = await openAsyncEditor(route);
    try {
      const access = await api.handleAsync();
      const { storyId } = await story(api);
      const style = { bold: true, fontSizePt: 36 };
      await act(async () => {
        const inserted = access.insertText(storyId, 0, 'Styled', style);
        style.bold = false;
        style.fontSizePt = 16;
        await inserted;
      });
      expect((await access.story(storyId)).paragraphs[0]?.runs[0]).toMatchObject({
        text: 'Styled', style: { bold: true, fontSizePt: 36 },
      });
    } finally { view.unmount(); }
  }, 30_000);

  test(`${route} save snapshots font options and matches the direct handle`, async () => {
    const zip = await JSZip.loadAsync(await deck());
    const path = 'ppt/slides/slide1.xml';
    const family = 'Autofit Test Sans';
    const slide = await zip.file(path)!.async('string');
    zip.file(path, slide.replace('<a:bodyPr/>', '<a:bodyPr wrap="none"><a:normAutofit/></a:bodyPr>')
      .replace('cx="6000000" cy="2400000"', 'cx="2476500" cy="952500"')
      .replace(/Liberation Sans/g, family));
    const file = await zip.generateAsync({ type: 'uint8array' });
    const direct = openPresentation(file, { fonts: [{ family: 'Liberation Sans', bytes: new Uint8Array(await readFile(fontPath)) }] });
    const onSave = mock((_bytes: Uint8Array) => {});
    try {
      const { api, view } = await openAsyncEditor(route, false, file, undefined, undefined, onSave);
      try {
        const { slideId, shapeId, storyId } = await story(api);
        const steps = [{ op: 'insertText', at: 'end', text: 'i'.repeat(42),
          target: { kind: 'range', slideId, shapeId, storyId, start: 5, end: 5 } }] as const;
        expect(direct.applyEdits({ expectVersion: direct.version(), steps })).toMatchObject({ ok: true, applied: true });
        await act(async () => {
          expect(await api.applyEdits({ expectVersion: await api.version(), steps })).toMatchObject({ ok: true, applied: true });
        });
        const mono = await readFile(monoFontPath);
        const font = new Uint8Array(mono);
        const options = { fonts: [{ family, bytes: font }] };
        const fitted = direct.save(options);
        const plain = direct.save();
        expect(fitted).not.toEqual(plain);
        const save = api.save(options);
        font.fill(0);
        expect(await save).toEqual(fitted);
        expect(font.byteLength).toBeGreaterThan(0);
        expect(font[0]).toBe(0);
        expect(onSave).toHaveBeenCalledTimes(1);
        expect(onSave).toHaveBeenCalledWith(fitted);
        expect(await api.save()).toEqual(plain);
      } finally { view.unmount(); }
    } finally { direct.dispose(); }
  }, 30_000);

  test(`${route} save rejects malformed and uncloneable options and can save again`, async () => {
    const { api, view } = await openAsyncEditor(route);
    try {
      const plain = await api.save();
      await expect(api.save({} as never)).rejects.toThrow();
      await expect(api.save({ fonts: [], uncloneable: () => {} } as never)).rejects.toMatchObject({ name: 'DataCloneError' });
      expect(await api.save()).toEqual(plain);
      expect(await api.save(false as never)).toEqual(plain);
      expect(await Reflect.apply(api.saveAsync, api, [{}])).toEqual(plain);
    } finally { view.unmount(); }
  }, 30_000);

  for (const readOnly of [false, true]) {
    test(`${route} replaceExportFace matches the direct handle with readOnly=${readOnly}`, async () => {
      const file = await deck();
      const family = 'Liberation Sans';
      const initial = new Uint8Array(await readFile(fontPath));
      const direct = openPresentation(file, { fonts: [{ family, bytes: initial }] });
      const png = spyOn(pngEngine, 'renderPng').mockImplementation(async (source) =>
        source.fonts().find((face) => face.family === family)!.bytes.slice());
      const replace = spyOn(exportFaces, 'upgradeExportFaces');
      try {
        const { api, view } = await openAsyncEditor(route, readOnly, file);
        try {
          const access = await api.handleAsync();
          const target = { slide: 0 };
          const undo = api.commands.getState('undo');
          expect(undo.enabled).toBe(false);
          expect(await access.renderPng(target)).toEqual(initial);
          const callerBytes = await readFile(monoFontPath);
          const replacement = new Uint8Array(callerBytes);
          direct.replaceExportFace(family, replacement);
          const keep = mock(() => true);
          const replacePending = Reflect.apply(access.replaceExportFace, access, [family, callerBytes, keep]);
          callerBytes.fill(0);
          await expect(replacePending).resolves.toBeUndefined();
          expect(keep).not.toHaveBeenCalled();
          const expected = await direct.renderPng(target);
          expect(await access.renderPng(target)).toEqual(expected);
          expect(expected).toEqual(replacement);
          await expect(access.replaceExportFace('Missing Sans', initial)).resolves.toBeUndefined();
          expect(await access.renderPng(target)).toEqual(expected);
          await api.flushPendingInput();
          expect(api.commands.getState('undo')).toEqual(undo);
          expect(direct.canUndo()).toBe(false);
          replace.mockClear();
          const oversized = { byteLength: 64 * 1024 * 1024 + 1 } as Uint8Array;
          await expectAdmissionError(access.replaceExportFace(family, oversized));
          expect(replace).not.toHaveBeenCalled();
        } finally { view.unmount(); }
      } finally { replace.mockRestore(); png.mockRestore(); direct.dispose(); }
    }, 30_000);
  }

  for (const source of [new Uint8Array(), Uint8Array.of(0xff)]) {
    test(`${route} layouts reports an invalid source of ${source.length} bytes without closing an update-backed editor`, async () => {
      const seed = openPresentation(await deck());
      const update = seed.encodeStateAsUpdate();
      seed.dispose();
      const direct = openPresentation(source, { initialUpdate: update });
      try {
        const expected = await Promise.resolve().then(() => direct.layouts()).catch((error: unknown) => error);
        expect(expected).toBeInstanceOf(Error);
        const { api, view } = await openAsyncEditor(route, false, source, update);
        try {
          const access = await api.handleAsync();
          await expect(access.layouts()).rejects.toMatchObject({
            name: (expected as Error).name, message: (expected as Error).message,
          });
          expect(await access.snapshot()).toEqual(direct.snapshot());
        } finally { view.unmount(); }
      } finally { direct.dispose(); }
    }, 30_000);
  }

  test(route === 'worker' ? 'worker fails on a layout inspection trap without a layout read'
    : 'in-thread layouts propagates the original inspection trap', async () => {
    const trap = new Error('BetterOffice engine memory budget exceeded');
    const inspect = spyOn(engine, 'parsePptxJsonWithoutMedia').mockImplementation(() => { throw trap; });
    try {
      if (route === 'worker') {
        const errors = mock((_error: Error) => {});
        const view = render(<PptxEditor file={await deck()} fonts={[]} onError={errors} />);
        try {
          await waitFor(() => expect(errors).toHaveBeenCalledWith(expect.objectContaining({
            cause: expect.objectContaining({ code: 'trap', message: trap.message }),
          })), { timeout: 15_000 });
        } finally { view.unmount(); }
        return;
      }
      const { api, view } = await openAsyncEditor(route);
      try {
        const access = await api.handleAsync();
        await expect(access.layouts()).rejects.toBe(trap);
      } finally { view.unmount(); }
    } finally { inspect.mockRestore(); }
  }, 30_000);

  test(`${route} snapshot ignores a DOM callback event`, async () => {
    const { api, view } = await openAsyncEditor(route);
    try {
      const access = await api.handleAsync();
      const expected = await access.snapshot();
      const callback = mock(access.snapshot as (event: Event) => ReturnType<typeof access.snapshot>);
      const button = document.createElement('button');
      const event = Object.assign(new Event('click'), { uncloneable: () => {} });
      expect(() => structuredClone(event)).toThrow();
      button.addEventListener('click', callback);
      button.dispatchEvent(event);
      await expect(callback.mock.results[0]!.value).resolves.toEqual(expected);
    } finally { view.unmount(); }
  }, 30_000);

  const oversizedPart = 'ppt/media/oversized.bin';
  for (const part of [pngPart, oversizedPart]) {
    test(`${route} metafileSvg declines ${part} without waiting for the converter`, async () => {
      const fixture = await JSZip.loadAsync(await asyncReadsFixture(await deck()));
      const zip = await JSZip.loadAsync(await deck());
      if (part === pngPart) zip.file(part, await fixture.file(part)!.async('uint8array'));
      else {
        const oversized = new Uint8Array(16 * 1024 * 1024 + 1);
        oversized.set(await fixture.file(emfPart)!.async('uint8array'));
        zip.file(part, oversized);
      }
      const file = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
      let requested!: (value: string) => void;
      const requestedConverter = new Promise<string>((resolve) => { requested = resolve; });
      const load = spyOn(commandMetafileSvgModule, 'load').mockImplementation(() => {
        requested('converter requested');
        return new Promise<MetafileSvgModule>(() => {});
      });
      try {
        const { api, view } = await openAsyncEditor(route, false, file);
        try {
          const access = await api.handleAsync();
          expect((await access.mediaBytes(part)).byteLength).toBeGreaterThan(0);
          expect(await Promise.race([access.metafileSvg(part), requestedConverter])).toBeUndefined();
          expect(load).not.toHaveBeenCalled();
        } finally { view.unmount(); }
      } finally { load.mockRestore(); }
    }, 30_000);
  }

  test.skipIf(route === 'worker' && engineKind === 'native')(`${route} metafileSvg handles a converter 404 without closing the editor`, async () => {
    const file = await asyncReadsFixture(await deck());
    const load = spyOn(commandMetafileSvgModule, 'load').mockRejectedValue(new Error('Converter fetch returned 404'));
    try {
      const { api, view } = await openAsyncEditor(route, false, file);
      try {
        const access = await api.handleAsync();
        if (route === 'worker') await expect(access.metafileSvg(emfPart)).rejects.toThrow('404');
        else expect(await access.metafileSvg(emfPart)).toBeInstanceOf(Uint8Array);
        expect((await access.snapshot()).slides).toHaveLength(2);
      } finally { view.unmount(); }
    } finally { load.mockRestore(); }
  }, 30_000);

  test(`${route} metafileSvg propagates engine traps`, async () => {
    const file = await asyncReadsFixture(await deck());
    const trap = engineKind === 'native'
      ? Object.assign(new Error('metafile engine trapped'), { code: 'GenericFailure' })
      : new WebAssembly.RuntimeError('metafile engine trapped');
    let reading = false;
    const load = spyOn(commandMetafileSvgModule, 'load').mockResolvedValue({
      MetafileConverter: class {
        toSvg() {
          if (reading) throw trap;
          return undefined;
        }
      },
    });
    try {
      const { api, view } = await openAsyncEditor(route, false, file);
      const convert = spyOn(PptxDocument.prototype, 'metafileSvg').mockImplementation(() => { throw trap; });
      try {
        reading = true;
        const access = await api.handleAsync();
        if (route === 'worker') {
          await expect(access.metafileSvg(unrenderedEmfPart)).rejects.toMatchObject({ code: 'trap', message: trap.message });
          await expect(access.snapshot()).rejects.toThrow();
        } else await expect(access.metafileSvg(unrenderedEmfPart)).rejects.toThrow(trap.message);
      } finally { convert.mockRestore(); view.unmount(); }
    } finally { load.mockRestore(); }
  }, 30_000);

  if (route === 'worker') test.skipIf(engineKind === 'native')('worker metafileSvg reuses frame cache hits and refuses fresh parts after the shared budget is exhausted', async () => {
    const file = await asyncReadsFixture(await deck());
    const direct = openPresentation(file);
    try {
      const expected = direct.metafileSvg(unrenderedEmfPart);
      expect(expected).toBeInstanceOf(Uint8Array);
      const frameSourceBytes = direct.mediaBytes(emfPart).byteLength;
      const spentFrameBudget = mock(() => {});
      const load = spyOn(commandMetafileSvgModule, 'load').mockResolvedValue({
        MetafileConverter: class {
          private remainingBytes = frameSourceBytes;
          toSvg(source: Uint8Array) {
            if (source.byteLength > this.remainingBytes) return undefined;
            this.remainingBytes -= source.byteLength;
            if (this.remainingBytes === 0) spentFrameBudget();
            return expected;
          }
        },
      });
      try {
        const { api, view } = await openAsyncEditor(route, false, file);
        try {
          expect(spentFrameBudget).toHaveBeenCalledTimes(1);
          const access = await api.handleAsync();
          expect(await access.metafileSvg(unrenderedEmfPart)).toBeUndefined();
          expect(await access.metafileSvg(emfPart)).toEqual(expected);
          expect(spentFrameBudget).toHaveBeenCalledTimes(1);
        } finally { view.unmount(); }
      } finally { load.mockRestore(); }
    } finally { direct.dispose(); }
  }, 30_000);

  for (const [member, check] of Object.entries(asyncReadCases)) {
    test(`${route} handleAsync ${member} matches the direct handle`, async () => {
      const file = member === 'renderPng' ? await pngPicturesFixture([])
        : member === 'layouts' || member === 'mediaBytes' || member === 'metafileSvg' ? await asyncReadsFixture(await deck()) : await deck();
      const direct = openPresentation(file);
      try {
        const converterLoad = member === 'metafileSvg' && route === 'worker' && engineKind !== 'native'
          ? stubMetafileWasmLoad() : undefined;
        try {
          const { api, view } = await openAsyncEditor(route, false, file);
          try { await check(await api.handleAsync(), direct, route, api); }
          finally { view.unmount(); }
        } finally { converterLoad?.mockRestore(); }
      } finally { direct.dispose(); }
    }, 30_000);
  }

  for (const code of ['invalid-arguments', 'read-only'] as const) {
    test(`${route} handleAsync mutations reject with ${code}`, async () => {
      const { api, view } = await openAsyncEditor(route, code === 'read-only');
      try {
        const access = await api.handleAsync();
        const slide = (await access.snapshot()).slides[0]!;
        const shapeId = slide.shapes[0]!.id;
        const font = route === 'in-thread' && code === 'invalid-arguments'
          ? { family: ' ', bytes: new Uint8Array(await readFile(fontPath)) }
          : { family: 'Invalid Sans', bytes: new Uint8Array() };
        const args: Record<typeof asyncMutationMethods[number] | 'setSlideLayout', unknown[]> = {
          insertTableRow: [slide.id, shapeId, -1, 'before'],
          deleteTableRow: [slide.id, shapeId, -1],
          insertTableColumn: [slide.id, shapeId, -1, 'before'],
          deleteTableColumn: [slide.id, shapeId, -1],
          setShapeFill: [slide.id, shapeId, '#abcd'],
          setShapeStroke: [slide.id, shapeId, { widthPt: -1 }],
          setShapeAdjust: [slide.id, shapeId, { 'invalid-name': 1 }],
          setShapeRotation: [slide.id, shapeId, Number.NaN],
          removeShape: [slide.id, 'missing-shape'],
          groupShapes: [slide.id, [shapeId]],
          ungroupShapes: [slide.id, 'missing-shape'],
          bringShapeToFront: [slide.id, 'missing-shape'],
          sendShapeToBack: [slide.id, 'missing-shape'],
          bringShapeForward: [slide.id, 'missing-shape'],
          sendShapeBackward: [slide.id, 'missing-shape'],
          insertSlide: [-1],
          deleteSlide: ['missing-slide'],
          moveSlide: [slide.id, -1],
          duplicateSlide: [slide.id, -1],
          setSlideNotes: [slide.id, '\u0000'],
          setSlideSize: [914_399, 6_858_000],
          setSlideHidden: [slide.id, 'yes'],
          setSlideLayout: [slide.id, targetSlideLayout],
          addComment: [slide.id, { ...commentDraft, text: '' }],
          replyToComment: ['missing-comment', commentDraft],
          setCommentStatus: ['missing-comment', true],
          setCommentPosition: ['missing-comment', { xEmu: 0, yEmu: 0 }],
          removeComment: ['missing-comment'],
          setCommentFlavor: ['unknown'],
          propose: ['Writer', null, []],
          acceptProposal: ['missing-proposal'],
          rejectProposal: [null],
          ...Object.fromEntries(Object.entries(directMutationCases(slide.id, slide.shapes[0]!.textStories[0]!.id))
            .map(([member, { valid }]) => [member, valid])) as unknown as
            Record<typeof directMutationMembers[number], unknown[]>,
          registerFont: [font],
          registerFallbackFont: [font],
        };
        const methods = code === 'read-only' ? asyncMutationMethods :
          asyncMutationMethods.filter((method) => !engineValidatedMethods.includes(method));
        const before = code === 'read-only' ? await access.version() : undefined;
        const refusals: { method: typeof asyncMutationMethods[number]; code: unknown }[] = [];
        await act(async () => {
          for (const method of methods) {
            try {
              await Reflect.apply(access[method], access, args[method]);
              refusals.push({ method, code: 'resolved' });
            } catch (error) {
              refusals.push({ method, code: error instanceof publicApi.PptxCommandAdmissionError ? error.code : error });
            }
          }
        });
        expect(refusals).toEqual(methods.map((method) => ({ method, code })));
        expect(await api.proposeChanges({ agentId: 'Writer', edits: code === 'read-only' ? [
          { type: 'setSlideNotes', slideId: slide.id, text: 'Proposed' },
        ] : [] })).toMatchObject({ ok: false, failure: { code } });
        expect(await access.listProposals()).toEqual([]);
        if (code === 'read-only') {
          expect(refusals).toContainEqual({ method: 'setSlideLayout', code });
          await act(async () => { await expectAdmissionError(access.setSlideNotes(slide.id, 'Valid notes'), 'read-only'); });
          expect(await access.version()).toBe(before!);
          expect((await access.snapshot()).slides[0]!.notes).toBe(slide.notes);
        }
      } finally { view.unmount(); }
    }, 30_000);
  }

  test(`${route} handleAsync accepts six-digit shape fill and stroke colors with or without #`, async () => {
    const { api, view } = await openAsyncEditor(route);
    try {
      const access = await api.handleAsync();
      const slide = (await access.snapshot()).slides[0]!;
      const shape = slide.shapes[0]!;
      await act(async () => {
        expect(await access.setShapeFill(slide.id, shape.id, 'a1B2c3')).toMatchObject({ after: '#A1B2C3' });
        expect(await access.setShapeStroke(slide.id, shape.id, { color: 'd4E5f6' })).toMatchObject({ after: { color: '#D4E5F6' } });
        expect(await access.setShapeFill(slide.id, shape.id, '#d4E5f6')).toMatchObject({ after: '#D4E5F6' });
        expect(await access.setShapeStroke(slide.id, shape.id, { color: '#a1B2c3' })).toMatchObject({ after: { color: '#A1B2C3' } });
        await expectAdmissionError(access.setShapeFill(slide.id, shape.id, ' #A1B2C3'));
        await expectAdmissionError(access.setShapeStroke(slide.id, shape.id, { color: '#D4E5F6\n' }));
      });
    } finally { view.unmount(); }
  }, 30_000);

  test(`${route} proposes notes and reports stale targets at the current version`, async () => {
    const { api, view } = await openAsyncEditor(route);
    try {
      const access = await api.handleAsync();
      const slideId = (await access.snapshot()).slides[0]!.id;
      await act(async () => {
        const request: publicApi.PptxProposalRequest = {
          agentId: 'Writer', edits: [{ type: 'setSlideNotes', slideId, text: 'Proposed' }],
        };
        const pending = api.proposeChanges(request);
        request.edits.length = 0;
        const result: publicApi.PptxProposalResult = await pending;
        if (!result.ok) throw new Error(result.failure.message);
        const { id } = result.proposal;
        expect(result.proposal).toMatchObject({ agentId: 'Writer', note: null,
          edits: [{ type: 'setSlideNotes', slideId, text: 'Proposed' }] });
        expect(await access.listProposals()).toEqual([result.proposal]);
        expect(await api.readProposals()).toEqual({ ok: true, version: await api.version(),
          proposals: [{ ...result.proposal, stale: false }] });
        await access.setSlideNotes(slideId, 'Updated separately');
        expect(await access.listProposals()).toMatchObject([{ id, staleTargets: [slideId] }]);
        const before = await access.version();
        expect(await api.readProposals()).toMatchObject({ ok: true, version: before,
          proposals: [{ id, stale: true, staleTargets: [slideId] }] });
        const acceptance = access.acceptProposal(id);
        await expect(acceptance).rejects.toBeInstanceOf(StaleProposalError);
        await expect(acceptance).rejects.toMatchObject({ targets: [slideId] });
        expect(await access.version()).toBe(before);
        expect(await access.acceptProposal(id, { force: true })).toMatchObject({ applied: true });
      });
    } finally { view.unmount(); }
  }, 30_000);

  test(`${route} handleAsync returns false for rejected and unknown proposals`, async () => {
    const { api, view } = await openAsyncEditor(route);
    try {
      const access = await api.handleAsync();
      const slideId = (await access.snapshot()).slides[0]!.id;
      await act(async () => {
        const { id } = await access.propose('Writer', null, [{ type: 'setSlideNotes', slideId, text: 'Proposed' }]);
        expect(await access.rejectProposal(id)).toBe(true);
        expect(await access.rejectProposal(id)).toBe(false);
        expect(await access.rejectProposal('missing-proposal')).toBe(false);
      });
    } finally { view.unmount(); }
  }, 30_000);

  test(`${route} handleAsync accepts a reply to a legacy comment`, async () => {
    const { api, view } = await openAsyncEditor(route);
    try {
      const access = await api.handleAsync();
      const slideId = (await access.snapshot()).slides[0]!.id;
      await act(async () => {
        await access.setCommentFlavor('modern');
        expect((await access.snapshot()).commentFlavor).toBe('modern');
        await access.setCommentFlavor('legacy');
        expect((await access.snapshot()).commentFlavor).not.toBe('modern');
        const { commentId } = await access.addComment(slideId, commentDraft);
        const reply = await access.replyToComment(commentId, { ...commentDraft, text: 'Reply' });
        expect(reply).toMatchObject({ slideId, parentId: commentId });
        expect(await access.comments()).toContainEqual(expect.objectContaining({ id: reply.commentId, parentId: commentId }));
      });
      const file = await JSZip.loadAsync(await api.saveAsync());
      const comments = await file.file(/^ppt\/comments\/[^/]+\.xml$/)[0]!.async('string');
      expect(comments).toContain('<p15:threadingInfo');
      expect(comments).toContain('<p15:parentCm');
    } finally { view.unmount(); }
  }, 30_000);

  test(`${route} handleAsync defaults missing comment coordinates and guards invalid dates and deleted slides`, async () => {
    const { api, view } = await openAsyncEditor(route);
    try {
      const access = await api.handleAsync();
      const slideId = (await access.snapshot()).slides[1]!.id;
      await act(async () => {
        const horizontal = await access.addComment(slideId, { ...commentDraft, xEmu: 3175 });
        const vertical = await access.addComment(slideId, { ...commentDraft, yEmu: 6350 });
        const comments = await access.comments();
        expect(comments).toContainEqual(expect.objectContaining({ id: horizontal.commentId, xEmu: 3175, yEmu: 0 }));
        expect(comments).toContainEqual(expect.objectContaining({ id: vertical.commentId, xEmu: 0, yEmu: 6350 }));
        await expectAdmissionError(access.addComment(slideId, { ...commentDraft, created: 'not a timestamp' }));
        await access.deleteSlide(slideId);
        expect(await access.comments()).toHaveLength(0);
        await expectAdmissionError(access.removeComment(horizontal.commentId));
        expect(await api.commands.execute('undo', null)).toMatchObject({ ok: true });
        expect(await access.comments()).toEqual(comments);
      });
    } finally { view.unmount(); }
  }, 30_000);

  test(`${route} handleAsync refuses overlapping proposal edits and replacement newlines`, async () => {
    const { api, view } = await openAsyncEditor(route);
    try {
      const access = await api.handleAsync();
      const target = await story(api);
      const replacement = { type: 'replaceText', storyId: target.storyId, start: 0, end: 5, text: 'First' } as const;
      await act(async () => {
        await expectAdmissionError(access.propose('Writer', null, [
          replacement, { ...replacement, start: 2, end: 4, text: 'Overlap' },
        ]));
        await expectAdmissionError(access.propose('Writer', null, [{ ...replacement, text: 'First\nSecond' }]));
      });
    } finally { view.unmount(); }
  }, 30_000);

  test(`${route} handleAsync accepts signed font bytes and custom typed-array tags`, async () => {
    const { api, view } = await openAsyncEditor(route);
    try {
      const access = await api.handleAsync();
      const bytes = new Uint8Array(await readFile(fontPath));
      const signed = new Int8Array(bytes.buffer, bytes.byteOffset, bytes.byteLength) as unknown as Uint8Array;
      Object.defineProperty(bytes, Symbol.toStringTag, { value: 'FontBytes' });
      await act(async () => {
        expect(await access.registerFont({ family: 'Signed Sans', bytes: signed })).toBeGreaterThanOrEqual(0);
        expect(await access.registerFallbackFont({ family: 'Tagged Sans', bytes })).toBeGreaterThanOrEqual(0);
      });
    } finally { view.unmount(); }
  }, 30_000);

  test(`${route} handleAsync refuses whitespace-only font families and stays writable`, async () => {
    const { api, view } = await openAsyncEditor(route);
    try {
      const access = await api.handleAsync();
      const slide = (await access.snapshot()).slides[0]!;
      const face = { family: ' \t\u0085 ', bytes: new Uint8Array(await readFile(fontPath)) };
      const before = await access.version();
      await act(async () => {
        await expectAdmissionError(access.registerFont(face));
        await expectAdmissionError(access.registerFallbackFont(face));
        expect(await access.version()).toBe(before);
        await access.setSlideNotes(slide.id, 'Still writable');
      });
      expect(await access.version()).not.toBe(before);
      expect((await access.snapshot()).slides[0]!.notes).toBe('Still writable');
    } finally { view.unmount(); }
  }, 30_000);

  test(`${route} handleAsync preserves two separate undo steps`, async () => {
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

for (const route of ['worker', 'in-thread'] as const) {
  test(`${route} handleAsync setSlideLayout undoes and redoes the whole slide separately from typing`, async () => {
    const opened = await openAsyncEditor(route, false, await slideLayoutDeck());
    const { api, view } = opened;
    try {
      const access = await api.handleAsync() as SlideLayoutAccess;
      const readSlide = async () => (await access.snapshot()).slides[0]!;
      const original = await readSlide();
      const { slideId, shapeId, storyId, text } = await selectStoryStart(api);
      const expectCachedLayout = (layout: string) => {
        if ('client' in opened) expect(opened.client.state.slides.find((slide) => slide.id === slideId)?.layoutPartPath).toBe(layout);
      };
      expectCachedLayout(originalSlideLayout);
      await act(async () => {
        if (route === 'worker') typeText(view.getByRole('textbox', { name: 'Slide text' }), 'a');
        else fireEvent.keyDown(view.getByRole('application'), { key: 'a' });
        await api.flushPendingInput();
      });
      expect(await story(api)).toMatchObject({ storyId, text: `a${text}` });
      const typed = await readSlide();

      await act(async () => { await access.setSlideLayout(slideId, targetSlideLayout, [[shapeId, '8']]); });
      expectCachedLayout(targetSlideLayout);
      const changed = await readSlide();
      expect(changed.layoutPartPath).toBe(targetSlideLayout);
      expect(changed.shapes[0]!.placeholder).toMatchObject({ index: 4 });

      const history = (direction: 'undo' | 'redo') => act(async () => {
        expect(await api.commands.execute(direction, null)).toMatchObject({ ok: true });
      });
      await history('undo');
      expectCachedLayout(originalSlideLayout);
      expect(await readSlide()).toEqual(typed);
      await history('redo');
      expectCachedLayout(targetSlideLayout);
      expect(await readSlide()).toEqual(changed);
      await history('undo');
      await history('undo');
      expect(await readSlide()).toEqual(original);
    } finally { view.unmount(); }
  }, 30_000);
}

test('in-thread handleAsync preserves the typed proposal picture media limit', async () => {
  const { api, view } = await openAsyncEditor('in-thread');
  try {
    const access = await api.handleAsync();
    const slideId = (await access.snapshot()).slides[0]!.id;
    const limitBytes = 8 * 1024 * 1024;
    const totalBytes = limitBytes + 1;
    const proposal = access.propose('Writer', null, [{ type: 'addPicture', slideId, draft: {
      name: 'Picture', rect: { x: 0, y: 0, width: 100000, height: 100000 },
      contentType: 'image/png', mediaBase64: Buffer.alloc(totalBytes).toString('base64'),
    } }]);
    await expect(proposal).rejects.toBeInstanceOf(ProposalPictureMediaTooLargeError);
    await expect(proposal).rejects.toMatchObject({ totalBytes, limitBytes });
    expect(await access.listProposals()).toHaveLength(0);
  } finally { view.unmount(); }
}, 30_000);

for (const route of ['worker', 'in-thread'] as const) {
  for (const method of ['addTextBox', 'insertText'] as const) {
    test(`${route} handleAsync ${method} applies once after typing`, async () => {
      const opened = await openAsyncEditor(route);
      const { api, view } = opened;
      try {
        const access = await api.handleAsync();
        const { slideId, storyId, text } = await selectStoryStart(api);
        const args = directMutationCases(slideId, storyId).addTextBox.valid;
        const before = (await access.snapshot()).slides[0]!.shapes;
        const mutate = () => method === 'addTextBox' ? access.addTextBox(...args) : access.insertText(storyId, 1, 'X');

        if ('client' in opened) {
          const { client, commands } = opened;
          const start = commands.length;
          const initialVersion = client.state.version;
          let operation!: ReturnType<typeof mutate>;
          replyControl.hold();
          await act(async () => {
            typeText(view.getByRole('textbox', { name: 'Slide text' }), 'a');
            operation = mutate();
          });
          await waitFor(() => expect(replyControl.count()).toBe(1));
          const typing = commands[start]!;
          expect(commands.slice(start)).toMatchObject([{ kind: 'insertText', payload: { text: 'a' } }]);
          expect(client.state.version).toBe(initialVersion);

          await act(async () => { replyControl.releaseNext(); });
          await waitFor(() => expect(replyControl.count()).toBe(1));
          const typingVersion = client.state.version;
          expect(typingVersion).not.toBe(initialVersion);
          expect(client.state.throughSeq).toBe(typing.seq);
          await act(async () => { replyControl.release(); await operation; });
          expect(commands.slice(start + 1)).toMatchObject([
            { kind: 'invoke', seq: typing.seq + 1, payload: { method }, basis: { version: typingVersion } },
          ]);
        } else {
          await act(async () => {
            fireEvent.keyDown(view.getByRole('application'), { key: 'a' });
            await mutate();
          });
        }

        expect(await story(api)).toMatchObject({ storyId, text: `${method === 'insertText' ? 'aX' : 'a'}${text}` });
        const after = (await access.snapshot()).slides[0]!.shapes;
        const added = after.filter((shape) => !before.some((existing) => existing.id === shape.id));
        expect(after).toHaveLength(before.length + (method === 'addTextBox' ? 1 : 0));
        expect(added).toMatchObject(method === 'addTextBox' ? [{ name: args[1].name }] : []);
        if (route === 'in-thread') {
          await act(async () => { expect(await api.commands.execute('undo', null)).toMatchObject({ ok: true }); });
          expect(await story(api)).toMatchObject({ storyId, text: `a${text}` });
          expect((await access.snapshot()).slides[0]!.shapes.map((shape) => shape.id)).toEqual(before.map((shape) => shape.id));
        }
      } finally { if (route === 'worker') replyControl.release(); view.unmount(); }
    }, 30_000);
  }
}

for (const [route, typingPending] of [['worker', false], ['in-thread', false], ['worker', true]] as const) {
  test(`${route} handleAsync adds a text box before deleting its slide (typing pending: ${typingPending})`, async () => {
    const opened = await openAsyncEditor(route);
    const { api, view } = opened;
    try {
      const access = await api.handleAsync();
      const { slideId, storyId } = await selectStoryStart(api);
      const args = directMutationCases(slideId, storyId).addTextBox.valid;
      const slides = (await access.snapshot()).slides;
      expect(slides.length).toBeGreaterThan(1);
      const commands = 'commands' in opened ? opened.commands : undefined;
      const start = commands?.length ?? 0;
      if (typingPending) {
        replyControl.hold();
        act(() => { typeText(view.getByRole('textbox', { name: 'Slide text' }), 'a'); });
        await waitFor(() => expect(replyControl.count()).toBe(1));
      }
      await act(async () => {
        const added = access.addTextBox(...args);
        const deleted = access.deleteSlide(slideId);
        if (typingPending) replyControl.release();
        const [box, removal] = await Promise.all([added, deleted]);
        expect(box).toMatchObject({ slideId, shapeId: expect.any(String) });
        expect(removal).toMatchObject({ slideId, toIndex: null });
      });
      if (commands) expect(commands.slice(start)).toMatchObject([
        ...(typingPending ? [{ kind: 'insertText', payload: { text: 'a' } }] : []),
        { kind: 'invoke', payload: { method: 'addTextBox' } },
        { kind: 'invoke', payload: { method: 'deleteSlide' } },
      ]);
      expect((await access.snapshot()).slides.map((slide) => slide.id)).toEqual(slides.slice(1).map((slide) => slide.id));
    } finally { if (typingPending) replyControl.release(); view.unmount(); }
  }, 30_000);
}

test('worker handleAsync keeps text typed while a refused addTextBox is in flight', async () => {
  const factory = spyOn(peerlessViewStoreFactory, 'create');
  const { worker: { api, bytes, commands, view }, store } = await open().then((worker) => ({
    worker,
    store: factory.mock.results[factory.mock.results.length - 1]!.value as ReturnType<typeof peerlessViewStoreFactory.create>,
  })).finally(() => factory.mockRestore());
  const direct = openPresentation(bytes);
  try {
    const access = await api.handleAsync();
    const { slideId, storyId, text } = await selectStoryStart(api);
    const [, draft] = directMutationCases(slideId, storyId).addTextBox.valid;
    const expected = directMutationError(() => direct.addTextBox('missing-slide', draft));
    const start = commands.length;
    replyControl.hold();
    const refusal = access.addTextBox('missing-slide', draft);
    await waitFor(() => expect(replyControl.count()).toBe(1));
    act(() => { typeText(view.getByRole('textbox', { name: 'Slide text' }), 'x'); });
    expect(store.getSnapshot().waitingInputCount).toBe(1);
    await act(async () => {
      replyControl.release();
      await expectDirectError(refusal, expected);
    });
    expect(store.getSnapshot().waitingInputCount).toBe(0);
    await act(async () => { await api.flushPendingInput(); });
    expect(commands.slice(start).filter((command) => command.kind === 'insertText')).toMatchObject([{ payload: { text: 'x' } }]);
    expect(await story(api)).toMatchObject({ storyId, text: `x${text}` });
    direct.applyUpdate(await access.encodeStateAsUpdate(direct.encodeStateVector()));
    const peer = direct.readContent();
    expect(peer.ok && peer.stories[0]?.text).toBe(`x${text}`);
  } finally { direct.dispose(); replyControl.release(); view.unmount(); }
}, 30_000);

for (const route of ['worker', 'in-thread'] as const) {
  test(`${route} handleAsync addPicture ignores a slide ID inside the draft`, async () => {
    const file = await deck();
    const { api, view } = await openAsyncEditor(route, false, file);
    const direct = openPresentation(file);
    try {
      const access = await api.handleAsync();
      const { slideId, storyId } = await story(api);
      const [, valid] = directMutationCases(slideId, storyId).addPicture.valid;
      const draft = { ...valid, slideId: 'missing-slide' };
      directMutationError(() => direct.addPicture(slideId, draft));
      const before = (await access.snapshot()).slides[0]!.shapes.length;
      await act(async () => { await access.addPicture(slideId, draft); });
      expect((await access.snapshot()).slides[0]!.shapes).toHaveLength(before + 1);
    } finally { direct.dispose(); view.unmount(); }
  }, 30_000);
}

test('worker handleAsync refuses a picture for a missing slide while text input is pending', async () => {
  const { api, bytes, commands, view } = await open();
  const direct = openPresentation(bytes);
  try {
    const access = await api.handleAsync();
    const { storyId, slideId } = await selectStoryStart(api);
    const [, draft] = directMutationCases(slideId, storyId).addPicture.valid;
    const expected = directMutationError(() => direct.addPicture('missing-slide', draft));
    replyControl.hold();
    act(() => { typeText(view.getByRole('textbox', { name: 'Slide text' }), 'a'); });
    await waitFor(() => expect(replyControl.count()).toBe(1));
    const refusal = access.addPicture('missing-slide', draft);
    await act(async () => {
      replyControl.release();
      await expectDirectError(refusal, expected);
    });
    expect(commands.filter((command) => command.kind === 'invoke')).toMatchObject([{ payload: { method: 'addPicture' } }]);
  } finally { direct.dispose(); replyControl.release(); view.unmount(); }
}, 30_000);

test('worker handleAsync starts browser font installation while registration is pending', async () => {
  const { api, view } = await openAsyncEditor('worker');
  const descriptor = Object.getOwnPropertyDescriptor(globalThis, 'FontFace');
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  const load = mock(async () => { throw new Error('Font load unavailable'); });
  let registration: Promise<number> | undefined;
  try {
    const access = await api.handleAsync();
    const face = { family: 'Pending Sans', bytes: new Uint8Array(await readFile(fontPath)) };
    Object.defineProperty(globalThis, 'FontFace', { configurable: true, value: class { load = load; } });
    replyControl.hold();
    registration = access.registerFont(face);
    await waitFor(() => {
      expect(replyControl.count()).toBeGreaterThan(0);
      expect(load).toHaveBeenCalled();
    });
    await act(async () => {
      replyControl.release();
      expect(await registration).toBeGreaterThanOrEqual(0);
    });
  } finally {
    replyControl.release();
    await registration?.catch(() => {});
    if (descriptor) Object.defineProperty(globalThis, 'FontFace', descriptor);
    else Reflect.deleteProperty(globalThis, 'FontFace');
    warn.mockRestore();
    view.unmount();
  }
}, 30_000);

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
    const markdown = await value.api.exportMarkdown({ includeNotes: false }, { blockMarkers: false });
    expect(markdown).toMatchObject({ ok: true, content: { anchors: [] } });
    expect(markdown).toEqual(await access.exportMarkdown({ includeNotes: false }, { blockMarkers: false }));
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
