import { afterEach, expect, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolveReservations, validReservationsPayload } from './reservations';
import { canvasPageStack } from '../layout/render/canvasPageMetrics';
import * as queryModule from '../layout/render/displayListQueries';
import * as rustQueries from '../layout/render/rustDisplayList';
import type { DisplayPage, TextRunPrimitive } from '../layout/render/displayList';
import { applyFrameDelta, decodeFrameDelta, retainedFramePageById, FRAME_DELTA_VERSION, type RetainedFrame } from '../layout/render/frameDelta';
import { loadRustDisplayListQueryEngine, loadedRustDisplayListQueryEngine } from '../layout/render/rustDisplayList';
import { DisplayPositionIndex } from './displayPositionIndex';
import { displayPositionToYrsLoc } from './inputPositionMap';
import { YrsPositionProjection } from './yrsPositionProjection';
import { readResidentFrameGeometry } from './residentObjectGeometry';
import type { YrsLoc, YrsStoryRange, YrsStorySegment, YrsTableRange } from './index';
import { mintCommandSelection } from './residentCommandAnchors';
import { cellSelectionHeadPosition } from './residentCommandTableSelection';
import { ResidentSessionFonts } from './residentFontEnvironment';
import {
  releaseResidentCaretQueries, releaseResidentDisplayListQueries, residentCaretQueries, residentDisplayListQueries,
} from './residentDisplayListQueries';
import { StagedEchoPages } from './residentStagedEcho';
import { readResidentRangeHighlights } from './residentRangeHighlights';
import type { ResidentEngineSession } from './residentEngineSession';
import { createProposalRegistry, proposalRevisionPreview } from './proposals';
import { applyDocxCommand, createResidentDocxCommandHooks, preflightDocxCommand } from './residentCommandActions';
import { createResidentCommandHost } from './residentCommandHost';
import { isTransferResult } from '@betteroffice/shared/office-session/protocol';
import * as selectionModule from './residentCommandSelection';
import { releaseResidentSelectionReads, resolveDocxSelectionIntent, type DocxSelectionCommandIntent } from './residentCommandSelection';
import type { DocxCommandAck, DocxCommandEnvelope, DocxCommandSelection, DocxNavigationIntent, DocxCommandHooks, DocxCommandHooksFactory, DocxCommandHostOptions, DocxCommandInitRequest, DocxWorkerCommandEngine } from './residentCommandProtocol';
import { TIMEOUT, closeCommandEngines, command, context, execute, openCommandEngine as openEngine, selection, texts, type CommandArm } from './residentCommandTestSupport';

const selectionEngines = new Set<DocxWorkerCommandEngine>();
const releasesAfterTest: (() => void)[] = [];

afterEach(() => {
  for (const release of releasesAfterTest.splice(0)) release();
  for (const engine of selectionEngines) releaseResidentSelectionReads(engine);
  selectionEngines.clear();
  closeCommandEngines();
});

async function openCommandEngine(...args: Parameters<typeof openEngine>): Promise<CommandArm> {
  const arm = await openEngine(...args);
  selectionEngines.add(arm.engine);
  return arm;
}

test('autofit_cell_click_preserves_dependent_tab_navigation_and_typing', async () => {
  await loadRustDisplayListQueryEngine();
  const cell = (text: string) => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
  const arm = await openCommandEngine([], { editState: true, bodyXml:
    '<w:p/><w:tbl><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
    `<w:tr>${cell('A')}${cell('B')}</w:tr></w:tbl>`,
  });
  const readLayout = () => layout(arm, true);
  const initial = readLayout();
  const page = initial.frame.pages[0]!;
  const run = page.page.primitives.find((primitive): primitive is TextRunPrimitive =>
    primitive.kind === 'text' && primitive.cell?.row === 0 && primitive.cell.col === 0
  );
  if (!run) throw new Error('First cell has no rendered text');
  const clip = run.clipGroup?.clip;
  if (clip?.x === undefined || clip.w === undefined) throw new Error('First cell has no clip bounds');
  expect(clip.x + clip.w).toBeLessThan(120);
  const clicked = ordered(arm, command(arm, 'selectPoint', {
    page: { pageId: page.pageId.toString(), pageIndex: 0 }, x: run.x + run.width / 2,
    y: run.baselineY - 5, layoutRevision: initial.layoutRevision, frameEpoch: initial.frame.frameEpoch,
    clickCount: 1, modifiers: { shift: false, alt: false, ctrl: false, meta: false },
  }), null, readLayout);
  expect(clicked.editState?.tableContext).toMatchObject({ rowIndex: 0, columnIndex: 0 });
  if (!clicked.selection) throw new Error('Cell click has no selection');
  const firstCell = clicked.selection.focus.story;
  ordered(arm, command(arm, 'navigate', { unit: 'line', direction: 'backward', extend: false }), clicked.selection ?? null, readLayout);
  const basis = { epoch: 1, version: arm.version };
  const insert = command(arm, 'insertText', { text: 'X' }, { basis });
  const forward = command(arm, 'navigateCell', { direction: 'forward', extend: false, createLastRow: true }, { basis, afterSeq: insert.seq });
  const next = command(arm, 'insertText', { text: 'Y' }, { basis, afterSeq: forward.seq });
  const backward = command(arm, 'navigateCell', { direction: 'backward', extend: false, createLastRow: true }, { basis, afterSeq: next.seq });
  const last = command(arm, 'insertText', { text: 'Z' }, { basis, afterSeq: backward.seq });
  let previous = arm.state.selection;
  for (const intent of [insert, forward, next, backward, last]) {
    const result = execute(arm, intent, previous);
    expect(result.status).not.toBe('refused');
    previous = result.selection ?? null;
  }
  expect(arm.engine.paragraphs(firstCell)[0]?.text).toBe('ZXA');
  expect(arm.engine.paragraphs(firstCell.replace(/:r0c0$/, ':r0c1'))[0]?.text).toBe('YB');
}, TIMEOUT);

function layout(arm: CommandArm, authoritativeShaping = false) {
  arm.engine.layoutDocumentWithRegionsRetained(JSON.stringify({
    bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
    measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' },
      ...(authoritativeShaping ? { authoritativeShaping, fontChains: { 'calibri|0|0': [0], 'liberation sans|0|0': [0] } } : {}) }, renderEnv: {},
  }));
  const frame = applyFrameDelta(null, decodeFrameDelta(arm.engine.buildDisplayListFrame('{}', 0)));
  return { frame, layoutRevision: arm.version };
}

function ordered(arm: CommandArm, intent: DocxCommandEnvelope, predecessor: DocxCommandSelection | null, readSelectionLayout = () => layout(arm)) {
  const ctx = context(arm, intent, predecessor);
  const checked = preflightDocxCommand(arm.engine, arm.state, intent, ctx, { readSelectionLayout });
  if (checked.status === 'refused') return checked;
  const result = applyDocxCommand(arm.engine, arm.state, checked.prepared, ctx);
  if (result.status === 'applied') arm.version++;
  return result;
}

test('real point selections defer frames with End queued and acknowledge cross-paragraph edit state', async () => {
  await loadRustDisplayListQueryEngine();
  const arm = await openCommandEngine(['Alpha beta', 'Second']);
  const current = layout(arm);
  const paragraphs = arm.engine.paragraphs('body');
  const init: DocxCommandInitRequest = {
    session: 'd1-worker', incarnation: 1, epoch: 1, readOnly: false,
    fonts: [], layoutInput: '{}', layoutWithRegions: true, layoutRevision: 0, extras: '{}',
  };
  const hooks = createResidentDocxCommandHooks(arm.engine, init, { readSelectionLayout: () => current });
  const deferredAcks: DocxCommandAck[] = [];
  const rendered: number[] = [];
  let revision = 0;
  const host = createResidentCommandHost({
    init, registry: { handlers: {}, policies: {} },
    selectionAck: { echoContext: () => undefined, deferFrame: ack => { deferredAcks.push(ack); } },
    hooks: {
      ...hooks,
      frame({ coversThroughSeq }) {
        rendered.push(coversThroughSeq);
        return { coversThroughSeq, revision: ++revision, payload: {
          frame: new ArrayBuffer(0), caret: { frameEpoch: revision, caretRect: null }, layoutRevision: 0,
        } };
      },
      snapshot: () => arm.engine.encodeState(),
    },
  });
  const initial = await host.initial();
  const initialState = (isTransferResult(initial) ? initial.value : initial).editState;
  const click = (paraId: string) => {
    const page = current.frame.pages.find(({ page }) => page.primitives.some(primitive =>
      primitive.kind === 'text' && primitive.paraId === paraId));
    const run = page?.page.primitives.find((primitive): primitive is TextRunPrimitive =>
      primitive.kind === 'text' && primitive.paraId === paraId);
    if (!page || !run) throw new Error('Paragraph has no rendered text');
    return command(arm, 'selectPoint', {
      page: { pageId: page.pageId.toString(), pageIndex: page.pageIndex },
      x: run.x + run.width / 2, y: run.baselineY - 2,
      layoutRevision: current.layoutRevision, frameEpoch: current.frame.frameEpoch, clickCount: 1,
      modifiers: { shift: false, alt: false, ctrl: false, meta: false },
    });
  };
  const point = click(paragraphs[0]!.paraId);
  const clicked = host.handler(undefined, point);
  const end = host.handler(undefined, command(arm, 'navigate', {
    unit: 'line', direction: 'forward', extend: false,
  }, { afterSeq: point.seq }));
  const result = await clicked;
  const ack = isTransferResult(result) ? result.value : result;
  expect(ack.outcomes).toEqual([{ seq: point.seq, status: 'noop' }]);
  expect(ack.frame).toBeUndefined();
  expect(ack.selection?.focus.paraId).toBe(paragraphs[0]!.paraId);
  expect(ack.selection?.focus.offset).toBeGreaterThan(0);
  expect(hooks.editState()).toEqual(initialState);
  const ended = await end;
  expect((isTransferResult(ended) ? ended.value : ended).frame).toBeUndefined();
  expect(hooks.selection()?.focus.offset).toBe(paragraphs[0]!.text.length);
  expect(deferredAcks.map(ack => ack.throughSeq)).toEqual([1, 2]);
  expect(rendered).toEqual([0]);
  const changed = await host.handler(undefined, click(paragraphs[1]!.paraId));
  const changedAck = isTransferResult(changed) ? changed.value : changed;
  expect(changedAck.outcomes).toEqual([{ seq: 3, status: 'noop' }]);
  expect(changedAck.selection?.focus.paraId).toBe(paragraphs[1]!.paraId);
  expect(changedAck.editState?.toolbar?.paraId).toBe(paragraphs[1]!.paraId);
  expect(changedAck.editState).toEqual(hooks.editState());
  expect(changedAck.version).toBe(0);
  expect(changedAck.frame).toBeUndefined();
  expect(deferredAcks.map(ack => ack.throughSeq)).toEqual([1, 2, 3]);
  expect(rendered).toEqual([0]);
  const deferredFrame = await host.frame();
  expect((isTransferResult(deferredFrame) ? deferredFrame.value : deferredFrame).coversThroughSeq).toBe(3);
  expect(rendered).toEqual([0, 3]);
}, TIMEOUT);

function fakeArm(stories: Record<string, string[]>): CommandArm {
  const id = (story: string, index: number) => `${story}-${index}`;
  const ordinal = (story: string, paraId: string) => stories[story]!.findIndex((_, index) => id(story, index) === paraId);
  const sticky = new Map<number, YrsLoc>();
  const engine = {
    geometryReader: {
      version: () => '0',
      hasStory: (story: string) => story in stories,
      storyIds: () => Object.keys(stories),
      paragraphSpans: (story: string) => stories[story]!.map((text, index) => ({ paraId: id(story, index), length: text.length })),
      paragraphIdCount: (story: string, paraId: string) => ordinal(story, paraId) < 0 ? 0 : 1,
      locateParagraph: (story: string, paraId: string) => {
        const index = ordinal(story, paraId);
        const start = stories[story]!.slice(0, index).reduce((sum, text) => sum + text.length + 1, 0);
        return { start, end: start + stories[story]![index]!.length };
      },
      storySegments: (story: string): YrsStorySegment[] => stories[story]!.flatMap<YrsStorySegment>((text, index) => [
        { kind: 'text' as const, text, attributes: {} },
        { kind: 'pilcrow' as const, paraId: id(story, index), properties: {}, attributes: {} },
      ]),
    },
    paragraphs: () => { throw new Error('Whole-story text read'); },
    paragraphSegments: (story: string, indices: readonly number[]): YrsStorySegment[][] => indices.map<YrsStorySegment[]>((index) => [
      { kind: 'text', text: stories[story]![index]!, attributes: {} },
      { kind: 'pilcrow', paraId: id(story, index), properties: {}, attributes: {} },
    ]),
    selectionText: (range: YrsStoryRange) => {
      const paragraphText = stories[range.story]![ordinal(range.story, range.start.paraId)]!;
      return {
        paraId: range.start.paraId, paragraphText,
        selectedText: paragraphText.slice(range.start.offset, range.end.offset),
        before: paragraphText.slice(0, range.start.offset), after: paragraphText.slice(range.end.offset),
      };
    },
    encodeStickyPosition: (at: YrsLoc) => {
      const key = sticky.size + 1;
      sticky.set(key, at);
      return { story: at.story, encoded: Uint8Array.of(key) };
    },
    resolveStickyPosition: (at: { encoded: Uint8Array }) => sticky.get(at.encoded[0]!) ?? null,
  } as unknown as DocxWorkerCommandEngine;
  selectionEngines.add(engine);
  return {
    engine, native: {} as CommandArm['native'], version: 0, seq: 0,
    state: { readOnly: false, selection: selection('body-0', 0), storedMarks: null, stickyPositions: new Map() },
  };
}

function fakeFrame(pages: DisplayPage[], frameEpoch = 1): RetainedFrame {
  return {
    protocolVersion: FRAME_DELTA_VERSION, docEpoch: 1, layoutEpoch: 1, frameEpoch,
    pages: pages.map((page) => ({ page, pageIndex: page.pageIndex, pageId: BigInt(page.pageIndex + 1), fingerprint: 0n, primitiveIds: new BigUint64Array() })),
    damagedPageIds: new Set(), removedPageIds: new Set(), displayList: { pages },
  };
}

function runNavigation(arm: CommandArm, frame: RetainedFrame, navigation: DocxNavigationIntent) {
  const intent = command(arm, 'navigate', navigation) as DocxSelectionCommandIntent;
  return resolveDocxSelectionIntent({
    engine: arm.engine, state: arm.state, command: intent, context: context(arm, intent),
    readLayout: () => ({ frame, layoutRevision: 0 }),
  });
}

function fakeLine(from: number, to: number, pageIndex = 0): queryModule.DisplayListVisualLine {
  return { from, to, pageIndex, x: 0, y: 0, width: 60, height: 10, baseline: 8 };
}

function fakeQueries(overrides: Partial<queryModule.DisplayListQueries>): queryModule.DisplayListQueries {
  const unused = () => { throw new Error('Unexpected display-list query'); };
  return {
    displayList: { pages: [] }, isReady: () => true, sourceState: () => ({ status: 'ready' }),
    whenReady: async () => {}, dispose: () => {}, prime: unused,
    pageCount: unused, pageSize: unused, pageBounds: unused, contentBounds: unused, columnBounds: unused,
    paragraphRects: unused, visualLines: unused, visualLinesOnPage: unused,
    visualLineExtent: unused, visualLineAtPosition: unused, imageAtPoint: unused, imageByPos: unused,
    hitTestRegions: unused, verticalMove: unused, rangeRects: unused, hfRangeRects: unused,
    noteRangeRects: unused, hfCaretRects: unused, noteCaretRects: unused, hfAnchorRects: unused,
    caretRect: unused, anchorRect: unused, sidebarAnchorRect: unused,
    ...overrides,
  };
}

test('page_navigation_moves_by_viewport_height_and_preserves_the_selection_anchor', () => {
  const arm = fakeArm({ body: Array<string>(7).fill('abcdef') });
  const frame = fakeFrame([0, 1].map(pageIndex => ({ pageIndex, width: 600, height: 300, primitives: [] })));
  const index = new DisplayPositionIndex({
    ...arm.engine.geometryReader, selectionText: arm.engine.selectionText, resolveComment: arm.engine.resolveComment,
  });
  const lines = Array.from({ length: 7 }, (_, ordinal) => ({
    ...fakeLine(index.positionOf({ story: 'body', paraId: `body-${ordinal}`, offset: 0 }, 'body')!,
      index.positionOf({ story: 'body', paraId: `body-${ordinal}`, offset: 6 }, 'body')!, ordinal < 3 ? 0 : 1),
    x: 20, y: ordinal < 3 ? 20 + ordinal * 80 : 20 + (ordinal - 3) * 80,
  }));
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockReturnValue(fakeQueries({
    displayList: frame.displayList,
    caretRect: position => {
      const line = lines.find(line => line.from <= position && position <= line.to)!;
      return { ...line, x: 20 + (position - line.from) * 10, width: 1 };
    },
    visualLinesOnPage: pageIndex => lines.filter(line => line.pageIndex === pageIndex),
    hitTestRegions: (pageIndex, x, y) => {
      const line = lines.find(line => line.pageIndex === pageIndex && line.y <= y && y <= line.y + line.height)!;
      return { region: 'body', pos: line.from + Math.max(0, Math.min(6, Math.round((x - 20) / 10))), target: 'text' };
    },
  }));
  try {
    arm.state.selection = selection('body-0', 3);
    const down = runNavigation(arm, frame, { unit: 'page', direction: 'down', extend: false, goalX: 50, distance: 160 });
    expect(down.selection).toEqual(selection('body-2', 3));
    arm.state.selection = down.selection;
    const up = runNavigation(arm, frame, { unit: 'page', direction: 'up', extend: false, goalX: 50, distance: 160 });
    expect(up.selection).toEqual(selection('body-0', 3));
    arm.state.selection = up.selection;
    const extended = runNavigation(arm, frame, { unit: 'page', direction: 'down', extend: true, goalX: 50, distance: 316 });
    expect(extended.selection.anchor).toEqual(up.selection.anchor);
    expect(extended.selection.focus).toEqual({ story: 'body', paraId: 'body-3', offset: 3 });
    expect(selectionModule.readDocxSelectionFocus(arm.engine, extended.selection, { frame, layoutRevision: 0 }))
      .toMatchObject({ pageIndex: 1, x: 50, y: 20, height: 10 });
    arm.state.selection = extended.selection;
    const end = runNavigation(arm, frame, { unit: 'page', direction: 'down', extend: true, goalX: 50, distance: 2000 });
    expect(end.selection.anchor).toEqual(up.selection.anchor);
    expect(end.selection.focus).toEqual({ story: 'body', paraId: 'body-6', offset: 6 });
    arm.state.selection = end.selection;
    expect(runNavigation(arm, frame, { unit: 'page', direction: 'down', extend: false, goalX: 50, distance: 160 }).selection)
      .toEqual(selection('body-6', 6));
    expect(runNavigation(arm, frame, { unit: 'page', direction: 'up', extend: false, goalX: 50, distance: 2000 }).selection)
      .toEqual(selection('body-0', 0));
  } finally {
    queries.mockRestore();
  }
});

test('shift_page_navigation_extends_to_the_landing_cell_from_above_and_within_a_table', () => {
  const stories = ['body:t0:r0c0', 'body:t0:r1c0', 'body:t0:r2c0'];
  const arm = fakeArm({ body: ['Before', 'After'], ...Object.fromEntries(stories.map(story => [story, ['Cell']])) });
  const payload = { tblPr: {}, grid: [], rows: stories.map(story => ({ cells: [{ story }] })) };
  const segments = arm.engine.geometryReader.storySegments;
  arm.engine.geometryReader.storySegments = story => story === 'body' ? [
    ...segments(story).slice(0, 2),
    { kind: 'embed', embedKind: 'table', attributes: {}, payload },
    ...segments(story).slice(2),
  ] : segments(story);
  Object.assign(arm.engine, { tablePayload: () => payload, cellSelection: () => null });
  const index = new DisplayPositionIndex({
    ...arm.engine.geometryReader, selectionText: arm.engine.selectionText, resolveComment: arm.engine.resolveComment,
  });
  const locations = [{ story: 'body', paraId: 'body-0', offset: 0 },
    ...stories.map(story => ({ story, paraId: `${story}-0`, offset: 0 }))];
  const lines = locations.map((at, ordinal) => ({ ...fakeLine(index.positionOf(at, 'body')!, index.positionOf(at, 'body')! + 4), y: 20 + ordinal * 60 }));
  const frame = fakeFrame([{ pageIndex: 0, width: 600, height: 800, primitives: [] }]);
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockReturnValue(fakeQueries({
    displayList: frame.displayList,
    caretRect: position => ({ ...lines.find(line => line.from <= position && position <= line.to)!, width: 0 }),
    visualLinesOnPage: () => lines,
    hitTestRegions: (_page, _x, y) => ({ region: 'body', pos: lines.find(line => line.y <= y && y <= line.y + line.height)!.from, target: 'text' }),
  }));
  try {
    for (const [start, direction, distance, anchorRow, headRow] of [
      [locations[0]!, 'down', 180, 0, 2],
      [locations[1]!, 'down', 120, 0, 2],
      [locations[3]!, 'up', 120, 2, 0],
    ] as const) {
      arm.state.selection = { anchor: start, focus: start };
      const result = runNavigation(arm, frame, { unit: 'page', direction, extend: true, goalX: 20, distance });
      expect(result.status).toBe('resolved');
      expect(result.cells).toEqual({
        anchor: { story: 'body', tableIndex: 0, row: anchorRow, column: 0 },
        head: { story: 'body', tableIndex: 0, row: headRow, column: 0 },
      });
      expect(result.selection.anchor.story).toBe(stories[anchorRow]!);
      expect(result.selection.focus).toEqual(result.selection.anchor);
    }
  } finally {
    queries.mockRestore();
  }
});

test('repeated_shift_page_down_grows_the_cell_selection_and_shift_page_up_shrinks_it', () => {
  const stories = Array.from({ length: 7 }, (_, row) => `body:t0:r${row}c0`);
  const arm = fakeArm({ body: ['Before', 'After'], ...Object.fromEntries(stories.map(story => [story, ['Cell']])) });
  const payload = { tblPr: {}, grid: [], rows: stories.map(story => ({ cells: [{ story }] })) };
  const segments = arm.engine.geometryReader.storySegments;
  arm.engine.geometryReader.storySegments = story => story === 'body' ? [
    ...segments(story).slice(0, 2),
    { kind: 'embed', embedKind: 'table', attributes: {}, payload },
    ...segments(story).slice(2),
  ] : segments(story);
  let cells: YrsTableRange | null = null;
  Object.assign(arm.engine, { tablePayload: () => payload, cellSelection: () => cells });
  const index = new DisplayPositionIndex({
    ...arm.engine.geometryReader, selectionText: arm.engine.selectionText, resolveComment: arm.engine.resolveComment,
  });
  const lines = stories.map((story, row) => {
    const from = index.positionOf({ story, paraId: `${story}-0`, offset: 0 }, 'body')!;
    return { ...fakeLine(from, from + 4), y: 20 + row * 60 };
  });
  const frame = fakeFrame([{ pageIndex: 0, width: 600, height: 800, primitives: [] }]);
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockReturnValue(fakeQueries({
    displayList: frame.displayList,
    caretRect: position => ({ ...lines.find(line => line.from <= position && position <= line.to)!, width: 0 }),
    visualLinesOnPage: () => lines,
    hitTestRegions: (_page, _x, y) => ({ region: 'body', pos: lines.find(line => line.y <= y && y <= line.y + line.height)!.from, target: 'text' }),
  }));
  try {
    const anchor = { story: stories[0]!, paraId: `${stories[0]}-0`, offset: 2 };
    arm.state.selection = { anchor, focus: anchor };
    for (const [direction, row] of [['down', 2], ['down', 4], ['up', 2]] as const) {
      const result = runNavigation(arm, frame, { unit: 'page', direction, extend: true, goalX: 20, distance: 120 });
      expect(result.status).toBe('resolved');
      expect(result.cells).toEqual({
        anchor: { story: 'body', tableIndex: 0, row: 0, column: 0 },
        head: { story: 'body', tableIndex: 0, row, column: 0 },
      });
      expect(result.selection).toEqual({ anchor, focus: anchor });
      arm.state.selection = result.selection;
      cells = result.cells ?? null;
    }
  } finally {
    queries.mockRestore();
  }
});

test('page_navigation_lands_on_image_and_empty_paragraph_pages_and_clamps_to_root_bounds', () => {
  const arm = fakeArm({ body: ['\uFFFC', 'Text', '', '\uFFFC', '\uFFFC'] });
  const index = new DisplayPositionIndex({
    ...arm.engine.geometryReader, selectionText: arm.engine.selectionText, resolveComment: arm.engine.resolveComment,
  });
  const position = (ordinal: number, offset = 0) => index.positionOf({ story: 'body', paraId: `body-${ordinal}`, offset }, 'body')!;
  const lines = [0, 1, 2, 3, 4].map(ordinal => ({
    ...fakeLine(position(ordinal), position(ordinal, ordinal === 1 ? 4 : ordinal === 2 ? 0 : 1), ordinal), x: 20, y: 30,
  }));
  const frame = fakeFrame(lines.map<DisplayPage>((line, pageIndex) => ({
    pageIndex, width: 600, height: 300,
    primitives: [1, 2].includes(pageIndex) ? [] : [{
      kind: 'image', relId: 'image', x: line.x, y: line.y, w: 60, h: 10, docStart: line.from, docEnd: line.to,
    }],
  })));
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockReturnValue(fakeQueries({
    displayList: frame.displayList,
    caretRect: at => ({ ...lines.find(line => line.from <= at && at <= line.to)!, width: 0 }),
    visualLinesOnPage: pageIndex => [1, 2].includes(pageIndex) ? [lines[pageIndex]!] : [],
    hitTestRegions: pageIndex => ({ region: 'body', pos: lines[pageIndex]!.from, target: pageIndex === 2 ? 'text' : 'image' }),
  }));
  try {
    arm.state.selection = selection('body-1', 0);
    for (const ordinal of [2, 3, 4]) {
      const moved = runNavigation(arm, frame, { unit: 'page', direction: 'down', extend: false, goalX: 20, distance: 316 });
      expect(moved.selection).toEqual(selection(`body-${ordinal}`, 0));
      arm.state.selection = moved.selection;
    }
    expect(runNavigation(arm, frame, { unit: 'page', direction: 'down', extend: false, goalX: 20, distance: 2000 }).selection)
      .toEqual(selection('body-4', 1));
    expect(runNavigation(arm, frame, { unit: 'page', direction: 'up', extend: false, goalX: 20, distance: 2000 }).selection)
      .toEqual(selection('body-0', 0));
  } finally {
    queries.mockRestore();
  }
});

test('page_navigation_clamps_past_unpainted_empty_root_paragraphs', () => {
  const arm = fakeArm({ body: ['', 'Text', ''] });
  const frame = fakeFrame([{ pageIndex: 0, width: 600, height: 800, primitives: [] }]);
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockReturnValue(fakeQueries({
    displayList: frame.displayList,
    caretRect: () => ({ pageIndex: 0, x: 20, y: 40, width: 0, height: 10 }),
    visualLinesOnPage: () => [{ ...fakeLine(3, 7), y: 40 }],
  }));
  try {
    arm.state.selection = selection('body-1', 2);
    for (const [direction, ordinal] of [['up', 0], ['down', 2]] as const) {
      expect(runNavigation(arm, frame, { unit: 'page', direction, extend: false, goalX: 20, distance: 1000 }).selection)
        .toEqual(selection(`body-${ordinal}`, 0));
    }
  } finally {
    queries.mockRestore();
  }
});

test('d2a_query_fakes_reject_unconfigured_geometry_reads', async () => {
  const queries: queryModule.DisplayListQueries = fakeQueries({
    verticalMove: (position) => ({ position: position + 1, goalX: 20 }),
  });
  expect(queries.sourceState()).toEqual({ status: 'ready' });
  await expect(queries.whenReady()).resolves.toBeUndefined();
  expect(queries.verticalMove(2, 'down', 20)).toEqual({ position: 3, goalX: 20 });
  expect(() => queries.caretRect(2)).toThrow('Unexpected display-list query');
  expect(() => queries.hitTestRegions(0, 20, 40)).toThrow('Unexpected display-list query');
});

test('d2a_worker_test_loader_bundles_selection_dependencies', async () => {
  const { residentWorkerFactory } = await import('./__fixtures__/residentWorker');
  const startWorker = await residentWorkerFactory();
  const worker = startWorker();
  try {
    expect(worker.requests).toEqual([]);
    expect(worker.sessions).toEqual([]);
  } finally {
    worker.terminate();
  }
}, TIMEOUT);

test('d2a_worker_read_only_initial_frame_does_not_load_query_wasm', async () => {
  const { preloadEditWasm } = await import('../wasm/edit');
  const { preloadOpcWasm } = await import('../wasm/opc');
  await preloadEditWasm(new Uint8Array(readFileSync(new URL('../wasm/generated/edit/docx_edit_bg.wasm', import.meta.url))));
  await preloadOpcWasm(new Uint8Array(readFileSync(new URL('../wasm/generated/opc/ooxml_opc_bg.wasm', import.meta.url))));
  const { rezipPartsToArrayBuffer, toBytes } = await import('../docx/rezip/parts');
  const parts = new Map<string, Uint8Array>([
    ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')],
    ['_rels/.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDoc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')],
    ['word/document.xml', toBytes('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p w14:paraId="00000001"><w:r><w:t>Seed</w:t></w:r></w:p><w:sectPr/></w:body></w:document>')],
  ]);
  const { residentWorkerFactory } = await import('./__fixtures__/residentWorker');
  const { ResidentEngineWorkerClient } = await import('./residentEngineWorkerClient');
  const startWorker = await residentWorkerFactory();
  const queryLoad = spyOn(rustQueries, 'loadRustDisplayListQueryEngine').mockImplementation(() => {
    throw new Error('Unexpected query wasm load');
  });
  const worker = startWorker(8103);
  const client = new ResidentEngineWorkerClient(worker);
  try {
    await client.open(new Uint8Array(rezipPartsToArrayBuffer(parts)));
    const init: DocxCommandInitRequest = {
      session: 'd2a-viewer', incarnation: 1, epoch: 1, readOnly: true,
      fonts: [new Uint8Array(readFileSync(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)))],
      layoutInput: JSON.stringify({
        bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
        measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' } }, renderEnv: {},
      }),
      layoutWithRegions: true, layoutRevision: 1, extras: '{}',
    };
    const initial = await client.commandInit(init);
    expect(initial.editState.readOnly).toBe(true);
    expect(initial.frame.coversThroughSeq).toBe(0);
    const frame = applyFrameDelta(null, decodeFrameDelta(initial.frame.payload.frame));
    expect(frame.displayList.pages.flatMap((page) => page.primitives).map((primitive) =>
      primitive.kind === 'text' || primitive.kind === 'glyphRun' ? primitive.text : ''
    ).join('')).toBe('Seed');
    expect(worker.sessions).toHaveLength(1);
    expect(worker.requests).toEqual(['open', 'commandInit']);
    expect(queryLoad).not.toHaveBeenCalled();
  } finally {
    client.destroy();
    queryLoad.mockRestore();
  }
}, TIMEOUT);

function workerSelectionHooks(arm: CommandArm, frame: RetainedFrame, buildPages?: (pages: number[], frameEpoch: number) => RetainedFrame) {
  const index = new DisplayPositionIndex({ ...arm.engine.geometryReader, selectionText: arm.engine.selectionText, resolveComment: arm.engine.resolveComment });
  const factory: DocxCommandHooksFactory = (_engine, _init, environment) => ({
    preflight: (intent, ctx) => preflightDocxCommand(arm.engine, arm.state, intent, ctx, environment),
    apply: (prepared, ctx) => applyDocxCommand(arm.engine, arm.state, prepared, ctx),
    selection: () => arm.state.selection,
    editState: () => { throw new Error('Unused edit-state projection'); },
  });
  const source = readFileSync(new URL('./residentEngineWorker.ts', import.meta.url), 'utf8');
  const reservationStart = source.indexOf('const appliedLayoutReservations =');
  const reservations = source.slice(reservationStart, source.indexOf('\n/**', reservationStart));
  const binding = source.slice(source.indexOf('function bindResidentCommands('), source.indexOf('function replacementCommandInit('));
  const dependencies = {
    resolveReservations, validReservationsPayload, cellSelectionHeadPosition, canvasPageStack, offscreenDpr: 1, offscreenZoom: 1,
    session: {
      ...arm.engine, proposalEngine: { version: () => arm.engine.geometryReader.version() },
      selection: () => ({ anchor: arm.state.selection!.anchor, head: arm.state.selection!.focus }),
      buildDisplayPagesFrame: buildPages ?? (() => { throw new Error('Unexpected page build'); }),
    },
    commandHooksFactory: factory,
    collaboration: null,
    init: { layoutWithRegions: true, layoutInput: '{}', extras: '{}' } as DocxCommandInitRequest,
    retainedFrame: frame, retainedLayoutVersion: null, layoutRevision: 0, commandFrameChanges: null,
    commandInit: null, commandHost: null, releaseCommandHost: null, releaseResidentSelectionReads, fontRequirementsHinted: true,
    readResidentFrameGeometry, proposals: null, createProposalRegistry, proposalRevisionPreview,
    sessionFonts: null, ResidentSessionFonts, scope: { fonts: undefined },
    createResidentCommandHost: (options: DocxCommandHostOptions) => options.hooks,
    displayPositionIndex: () => index, createDisplayListQueries: queryModule.createDisplayListQueries,
    residentDisplayListQueries, releaseResidentDisplayListQueries, residentCaretQueries, releaseResidentCaretQueries,
    StagedEchoPages,
    loadRustDisplayListQueryEngine: async () => {}, loadedRustDisplayListQueryEngine: () => undefined,
    applyFrameDelta: (_frame: RetainedFrame, next: RetainedFrame) => next,
    decodeFrameDelta: (next: RetainedFrame) => next,
    retainedPageByKey: (current: RetainedFrame, pageId: string) => retainedFramePageById(current, BigInt(pageId)),
  };
  const worker = new Function(...Object.keys(dependencies),
    new Bun.Transpiler({ loader: 'ts' }).transformSync(`${reservations}\n${binding}`) +
    '\nreturn { hooks: bindResidentCommands(init), release: () => { releaseCommandHost?.(); releaseCommandHost = null; }, install: (frame, revision) => { retainedFrame = frame; layoutRevision = revision; } };'
  )(...Object.values(dependencies)) as { hooks: DocxCommandHooks; release(): void; install: (frame: RetainedFrame, revision: number) => void };
  releasesAfterTest.push(worker.release);
  return worker;
}

test('d2a_navigation_resolves_from_predecessor_selection', async () => {
  expect(() => resolveDocxSelectionIntent({} as Parameters<typeof resolveDocxSelectionIntent>[0])).not.toThrow('not implemented');
  const arm = await openCommandEngine();
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  const second = arm.engine.paragraphs('body')[1]!.paraId;
  const inserted = execute(arm, command(arm, 'insertText', { text: '!', selection: selection(id, 5) }));
  expect(inserted.status).toBe('applied');
  const predecessor = inserted.selection!;
  execute(arm, command(arm, 'select', { selection: selection(second, 0) }));
  const source = layout(arm);
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockReturnValue(fakeQueries({
    isReady: () => true,
    dispose: () => {},
    verticalMove: (position: number, direction: 'up' | 'down', goalX?: number) => {
      expect(position).toBe(7);
      expect(direction).toBe('down');
      expect(goalX).toBe(20);
      return { position: 17, goalX: 20 };
    },
    caretRect: () => ({ pageIndex: 0, x: 0, y: 0, width: 0, height: 10 }),
    visualLinesOnPage: () => [fakeLine(1, 12)],
  }));
  try {
    const cases: [DocxNavigationIntent, string, number][] = [
      [{ unit: 'character', direction: 'backward', extend: false }, id, 5],
      [{ unit: 'word', direction: 'forward', extend: false }, id, 7],
      [{ unit: 'line', direction: 'backward', extend: false }, id, 0],
      [{ unit: 'line', direction: 'forward', extend: false }, id, 11],
      [{ unit: 'line', direction: 'down', extend: true, goalX: 20 }, second, 3],
      [{ unit: 'document-boundary', direction: 'forward', extend: false }, second, 6],
    ];
    for (const [navigation, paraId, offset] of cases) {
      const intent = command(arm, 'navigate', navigation, { afterSeq: 1, basis: { epoch: 1, version: 0 } });
      const resolved = resolveDocxSelectionIntent({ engine: arm.engine, state: arm.state, command: intent as DocxSelectionCommandIntent, context: context(arm, intent, predecessor), readLayout: () => source });
      expect(resolved.selection.focus).toMatchObject({ story: 'body', paraId, offset });
      if (navigation.extend) expect(resolved.selection.anchor).toEqual(predecessor.anchor);
      const result = ordered(arm, intent, predecessor);
      expect(result.status).toBe('noop');
      expect(result.selection?.focus).toMatchObject({ paraId, offset });
      expect(result.selection?.focus.sticky).toBeInstanceOf(Uint8Array);
    }
  } finally {
    queries.mockRestore();
  }
}, TIMEOUT);

test('d2a_vertical_extension_clamps_at_body_cell_story_boundary', () => {
  const cell = 'body:t0:r0c0';
  const arm = fakeArm({ body: ['Start', 'Before table'], [cell]: ['Cell text'] });
  const segments = arm.engine.geometryReader.storySegments;
  arm.engine.geometryReader.storySegments = (story) => story === 'body' ? [
    ...segments(story),
    { kind: 'embed', embedKind: 'table', attributes: {}, payload: { tblPr: {}, grid: [], rows: [{ cells: [{ story: cell }] }] } },
  ] : segments(story);
  const index = new DisplayPositionIndex({
    ...arm.engine.geometryReader, selectionText: arm.engine.selectionText, resolveComment: arm.engine.resolveComment,
  });
  const frame = fakeFrame([{ pageIndex: 0, width: 600, height: 800, primitives: [] }]);
  let target = 0;
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockReturnValue(fakeQueries({
    isReady: () => true, dispose: () => {}, verticalMove: () => ({ position: target, goalX: 25 }),
  }));
  try {
    for (const [story, paraId, destination, direction] of [
      ['body', 'body-1', { story: cell, paraId: `${cell}-0`, offset: 3 }, 'down'],
      [cell, `${cell}-0`, { story: 'body', paraId: 'body-1', offset: 3 }, 'up'],
    ] as const) {
      const selected = mintCommandSelection(arm.engine, arm.state, selection(paraId, 1, 3, story));
      arm.state.selection = selected;
      target = index.positionOf(destination, 'body')!;
      expect(target).toBeGreaterThan(0);
      const resolved = runNavigation(arm, frame, { unit: 'line', direction, extend: true, goalX: 25 });
      expect(resolved.status).toBe('clamped');
      expect(resolved.selection).toEqual(selected);
      expect(resolved.range).toEqual({ story, start: { paraId, offset: 1 }, end: { paraId, offset: 3 } });
    }
  } finally {
    queries.mockRestore();
  }
});

test('d2a_unbuilt_page_hit_preserves_selection_until_geometry_is_available', () => {
  const arm = fakeArm({ body: ['Start', 'Target'] });
  arm.state.selection = selection('body-1', 2, 4);
  const selected = arm.state.selection;
  const page: DisplayPage = { pageIndex: 0, width: 600, height: 800, primitives: [], unbuilt: true };
  const intent = command(arm, 'selectPoint', {
    page: { pageId: '1', pageIndex: 0 }, x: 50, y: 80, layoutRevision: 0, frameEpoch: 1, clickCount: 2,
    modifiers: { shift: false, alt: false, ctrl: false, meta: false },
  }) as DocxSelectionCommandIntent;
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockImplementation((list) => fakeQueries({
    isReady: () => true, dispose: () => {},
    hitTestRegions: () => list.pages[0]!.unbuilt ? null : { region: 'body', pos: 11, target: 'text' },
    visualLinesOnPage: () => [],
  }));
  try {
    const read = (frame: RetainedFrame) => resolveDocxSelectionIntent({
      engine: arm.engine, state: arm.state, command: intent, context: context(arm, intent),
      readLayout: () => ({ frame, layoutRevision: 0 }),
    });
    const pending = read(fakeFrame([page]));
    expect(pending.status).toBe('clamped');
    expect(pending.selection).toEqual(selected);
    expect(queries).not.toHaveBeenCalled();
    const resolved = read(fakeFrame([{ ...page, unbuilt: false }], 2));
    expect(resolved.status).toBe('resolved');
    expect(resolved.selection).toEqual(selection('body-1', 0, 6));
    expect(queries).toHaveBeenCalledTimes(1);
  } finally {
    queries.mockRestore();
  }
});

test('d2a_region_navigation_uses_header_footer_and_note_geometry', () => {
  const arm = fakeArm({ body: ['Body'], 'hf:head': ['Header'], 'hf:foot': ['Footer'], 'fn:7': ['Note'], 'en:8': ['Endnote'] });
  const run = (paraId: string, text: string, groupId?: string): TextRunPrimitive => ({
    kind: 'text', text, paraId, docStart: 1, docEnd: text.length + 1,
    x: 20, baselineY: 40, width: 60, font: '11px sans-serif', color: '#000000', groupId,
  });
  const body = run('body-0', 'Body');
  const header = run('hf:head-0', 'Header');
  const footer = run('hf:foot-0', 'Footer');
  const note = run('fn:7-0', 'Note', 'footnote-7');
  const endnote = run('en:8-0', 'Endnote', 'endnote-8');
  const otherNote = run('fn:9-0', 'Other', 'footnote-9');
  const frame = fakeFrame([{
    pageIndex: 0, width: 600, height: 800, primitives: [body],
    header: { kind: 'header', rId: 'head', y: 0, height: 50, primitives: [header] },
    footer: { kind: 'footer', rId: 'foot', y: 750, height: 50, primitives: [footer] },
    noteAreas: [
      { kind: 'footnote', noteIds: [7, 9], primitives: [note, otherNote] },
      { kind: 'endnote', noteIds: [8], primitives: [endnote] },
    ],
  }]);
  let active = header;
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockImplementation((list) => {
    expect(list.pages[0]!.primitives).toEqual([active]);
    expect(list.pages[0]!.header).toBeUndefined();
    expect(list.pages[0]!.footer).toBeUndefined();
    expect(list.pages[0]!.noteAreas).toBeUndefined();
    return fakeQueries({
      isReady: () => true, dispose: () => {},
      verticalMove: (position: number) => {
        expect(position).toBe(3);
        return { position: 4, goalX: 20 };
      },
      caretRect: () => ({ pageIndex: 0, x: 0, y: 0, width: 0, height: 10 }),
      visualLinesOnPage: () => [fakeLine(1, active.text.length + 1)],
    });
  });
  try {
    for (const [story, primitive] of [['hf:head', header], ['hf:foot', footer], ['fn:7', note], ['en:8', endnote]] as const) {
      active = primitive;
      arm.state.selection = selection(primitive.paraId!, 2, 2, story);
      const moved = runNavigation(arm, frame, { unit: 'line', direction: 'down', extend: true, goalX: 20 });
      expect(moved.selection).toEqual(selection(primitive.paraId!, 2, 3, story));
      const home = runNavigation(arm, frame, { unit: 'line', direction: 'backward', extend: false });
      expect(home.selection).toEqual(selection(primitive.paraId!, 0, 0, story));
      const end = runNavigation(arm, frame, { unit: 'line', direction: 'forward', extend: false });
      expect(end.selection).toEqual(selection(primitive.paraId!, primitive.text.length, primitive.text.length, story));
    }
  } finally {
    queries.mockRestore();
  }
});

test('a_press_names_the_note_it_hits_and_the_page_it_hits_it_on', () => {
  const arm = fakeArm({ body: ['Body'], 'hf:head': ['Header'], 'fn:7': ['Note'], 'fn:9': ['Other'] });
  const index = new DisplayPositionIndex({
    ...arm.engine.geometryReader, selectionText: arm.engine.selectionText, resolveComment: arm.engine.resolveComment,
  });
  const pos = (story: string) => index.positionOf({ story, paraId: `${story}-0`, offset: 2 }, story)!;
  const hits: Record<string, ReturnType<queryModule.DisplayListQueries['hitTestRegions']>> = {
    body: { region: 'body', pos: pos('body'), target: 'text' },
    header: { region: 'header', rId: 'head', pos: pos('hf:head'), target: 'text' },
    note: { region: 'footnote', noteId: 7, pos: pos('fn:7'), target: 'text' },
    other: { region: 'footnote', noteId: 9, pos: pos('fn:9'), target: 'text' },
    nothing: null,
  };
  const page = (pageIndex: number): DisplayPage => ({ pageIndex, width: 600, height: 800, primitives: [] });
  const frame = fakeFrame([page(0), page(1)]);
  let hit = hits.nothing!;
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockReturnValue(fakeQueries({
    hitTestRegions: () => hit, visualLinesOnPage: () => [],
  }));
  const press = (from: DocxCommandSelection, at: string, pageIndex: number, { shift = false, clickCount = 1, pageId = String(pageIndex + 1) } = {}) => {
    arm.state.selection = from;
    hit = hits[at]!;
    const intent = command(arm, 'selectPoint', {
      page: { pageId, pageIndex }, x: 50, y: 80, layoutRevision: 0, frameEpoch: 1, clickCount,
      modifiers: { shift, alt: false, ctrl: false, meta: false },
    }) as DocxSelectionCommandIntent;
    return resolveDocxSelectionIntent({ engine: arm.engine, state: arm.state, command: intent, context: context(arm, intent),
      readLayout: () => ({ frame, layoutRevision: 0 }) });
  };
  const body = selection('body-0', 1), header = selection('hf:head-0', 0, 0, 'hf:head'), caret = selection('fn:7-0', 2, 2, 'fn:7');
  const shift = { shift: true };
  try {
    expect(press(caret, 'note', 1).selection).toEqual(caret);
    for (const [name, resolved, note] of [
      ['press in a note', press(body, 'note', 0), ['fn:7', 0]],
      ['Shift press from the body into a note', press(body, 'note', 0, shift), null],
      ['press in the body', press(caret, 'body', 1), null],
      ['Shift press in the body', press(caret, 'body', 1, shift), null],
      ['press exactly at the caret', press(caret, 'note', 0), ['fn:7', 0]],
      ['press exactly at the caret on the next page', press(caret, 'note', 1), ['fn:7', 1]],
      ['Shift press on the next page of the note', press(caret, 'note', 1, shift), ['fn:7', 1]],
      ['press in another note', press(caret, 'other', 1), ['fn:9', 1]],
      ['Shift press in another note', press(caret, 'other', 1, shift), null],
      ['press in a note from an open header', press(header, 'note', 1), ['fn:7', 1]],
      ['Shift press in a note from an open header', press(header, 'note', 1, shift), null],
      ['press in a header', press(caret, 'header', 0), null],
      ['press on a page without text', press(caret, 'nothing', 1), null],
      ['press on a page drawn anew', press(caret, 'note', 5, { pageId: 'gone' }), ['fn:7', 1]],
      ['double click in a note', press(body, 'note', 1, { clickCount: 2 }), ['fn:7', 1]],
    ] as const) expect([name, resolved.note ?? null]).toEqual([name, note && { story: note[0], pageIndex: note[1] }]);
  } finally { queries.mockRestore(); }
});

test('d2a_character_and_word_navigation_reads_only_the_active_paragraph', () => {
  const arm = fakeArm({ body: ['Start', 'Alpha 😀 beta', 'Last'] });
  const frame = fakeFrame([]);
  const spans = spyOn(arm.engine.geometryReader, 'paragraphSpans');
  const text = spyOn(arm.engine, 'paragraphSegments');
  const accepted = spyOn(arm.engine, 'selectionText');
  try {
    arm.state.selection = selection('body-1', 6);
    const forward = runNavigation(arm, frame, { unit: 'character', direction: 'forward', extend: false });
    expect(forward.selection).toEqual(selection('body-1', 8));
    arm.state.selection = forward.selection;
    const backward = runNavigation(arm, frame, { unit: 'character', direction: 'backward', extend: false });
    expect(backward.selection).toEqual(selection('body-1', 6));
    arm.state.selection = backward.selection;
    const word = runNavigation(arm, frame, { unit: 'word', direction: 'forward', extend: false });
    expect(word.selection).toEqual(selection('body-1', 9));
    expect(spans).toHaveBeenCalledTimes(1);
    expect(text).toHaveBeenCalledTimes(3);
    expect(text.mock.calls.every(([story, indices]) => story === 'body' && indices.length === 1 && indices[0] === 1)).toBe(true);
    expect(accepted).not.toHaveBeenCalled();
  } finally {
    spans.mockRestore();
    text.mockRestore();
    accepted.mockRestore();
  }
});

test('d2a_line_navigation_reuses_caches_and_reads_lines_only_on_the_caret_page', () => {
  const arm = fakeArm({ body: ['Start', 'Active'] });
  arm.state.selection = selection('body-1', 2);
  const frame = fakeFrame(Array.from({ length: 30 }, (_, pageIndex) => ({ pageIndex, width: 600, height: 800, primitives: [] })));
  const segments = spyOn(arm.engine.geometryReader, 'storySegments');
  let disposed = 0;
  let lineReads = 0;
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockReturnValue(fakeQueries({
    isReady: () => true,
    dispose: () => { disposed++; },
    caretRect: () => ({ pageIndex: 12, x: 0, y: 0, width: 0, height: 10 }),
    visualLinesOnPage: (pageIndex: number) => {
      expect(pageIndex).toBe(12);
      lineReads++;
      return [fakeLine(8, 14, 12)];
    },
    visualLineAtPosition: () => { throw new Error('Document-wide line scan'); },
  }));
  try {
    for (const direction of ['backward', 'forward', 'backward', 'forward'] as const) {
      const resolved = runNavigation(arm, frame, { unit: 'line', direction, extend: false });
      expect(resolved.selection).toEqual(selection('body-1', direction === 'backward' ? 0 : 6));
    }
    expect(queries).toHaveBeenCalledTimes(1);
    expect(segments).toHaveBeenCalledTimes(1);
    expect(lineReads).toBe(4);
    expect(disposed).toBe(0);
    runNavigation(arm, { ...frame, frameEpoch: 2, displayList: { pages: [...frame.displayList.pages] } }, { unit: 'line', direction: 'forward', extend: false });
    expect(queries).toHaveBeenCalledTimes(2);
    expect(segments).toHaveBeenCalledTimes(1);
    expect(disposed).toBe(1);
    arm.engine.geometryReader.version = () => '1';
    runNavigation(arm, frame, { unit: 'line', direction: 'forward', extend: false });
    expect(queries).toHaveBeenCalledTimes(3);
    expect(segments).toHaveBeenCalledTimes(2);
    expect(disposed).toBe(2);
  } finally {
    queries.mockRestore();
    segments.mockRestore();
  }
});

test('d2a_click_on_deleted_page_then_typing_lands_at_clamped_caret', async () => {
  expect(() => resolveDocxSelectionIntent({} as Parameters<typeof resolveDocxSelectionIntent>[0])).not.toThrow('not implemented');
  const arm = await openCommandEngine(['Keep', ...Array.from({ length: 100 }, () => 'Deleted paragraph')]);
  const before = layout(arm);
  expect(before.frame.pages.length).toBeGreaterThan(1);
  const page = before.frame.pages.at(-1)!;
  const paragraphs = arm.engine.paragraphs('body');
  const first = paragraphs[0]!.paraId;
  const last = paragraphs.at(-1)!;
  const deletion = command(arm, 'replaceSelection', { text: '', selection: {
    anchor: { story: 'body', paraId: first, offset: 4 }, focus: { story: 'body', paraId: last.paraId, offset: last.text.length },
  } });
  const click = command(arm, 'selectPoint', {
    page: { pageId: page.pageId.toString(), pageIndex: page.pageIndex }, x: 10000, y: 10000,
    layoutRevision: before.layoutRevision, frameEpoch: before.frame.frameEpoch, clickCount: 1,
    modifiers: { shift: false, alt: false, ctrl: false, meta: false },
  }, { afterSeq: deletion.seq, basis: { epoch: 1, version: 0 } });
  const typing = command(arm, 'insertText', { text: '!' }, { afterSeq: click.seq, basis: { epoch: 1, version: 0 } });
  const deleted = execute(arm, deletion);
  expect(deleted.status).toBe('applied');
  const after = layout(arm);
  expect(after.frame.pages.some((entry) => entry.pageId === page.pageId)).toBe(false);
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockReturnValue(fakeQueries({
    isReady: () => true,
    dispose: () => {},
    hitTestRegions: (pageIndex: number) => {
      expect(pageIndex).toBe(0);
      return { region: 'body', pos: 5, target: 'text' };
    },
  }));
  try {
    const resolved = resolveDocxSelectionIntent({ engine: arm.engine, state: arm.state, command: click as DocxSelectionCommandIntent, context: context(arm, click, deleted.selection), readLayout: () => after });
    expect(resolved.status).toBe('clamped');
    expect(resolved.selection).toMatchObject(selection(first, 4));
    const selected = ordered(arm, click, deleted.selection ?? null);
    expect(selected.status).toBe('noop');
    const typed = execute(arm, typing, selected.selection);
    expect(typed.status).toBe('applied');
    expect(texts(arm)).toEqual(['Keep!']);
    expect(typed.selection).toMatchObject(selection(first, 5));
    expect([deleted, selected, typed].every((result) => result.status !== 'refused')).toBe(true);
  } finally {
    queries.mockRestore();
  }
}, TIMEOUT);

/** A red and a blue text in a table cell with turned text, below a paragraph; by default on one line. */
async function turnedCell(direction: string, [red, blue] = ['HHHH', 'HHHH'], height = 4000) {
  await loadRustDisplayListQueryEngine();
  const run = (color: string, text: string) => `<w:r><w:rPr><w:color w:val="${color}"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const arm = await openCommandEngine([], { bodyXml:
    '<w:p><w:r><w:t>above</w:t></w:r></w:p><w:tbl><w:tblGrid><w:gridCol w:w="1800"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="' + height + '" w:hRule="exact"/></w:trPr>' +
    `<w:tc><w:tcPr><w:textDirection w:val="${direction}"/></w:tcPr><w:p>${run('FF0000', red!)}${run('0000FF', blue!)}</w:p></w:tc></w:tr></w:tbl><w:p/>`,
  });
  const { frame } = layout(arm, true);
  expect(frame.pages[0]!.page.primitives.filter((primitive) => 'rotationDeg' in primitive && primitive.rotationDeg).length).toBeGreaterThan(1);
  const story = arm.engine.geometryReader.storyIds().find((id) => id !== 'body')!;
  const { paraId } = arm.engine.geometryReader.paragraphSpans(story)[0]!;
  const from = (offset: number, navigation: DocxNavigationIntent) => {
    arm.state.selection = { anchor: { story, paraId, offset }, focus: { story, paraId, offset } };
    return runNavigation(arm, frame, navigation).selection.focus;
  };
  return { from, story };
}

for (const direction of ['btLr', 'tbRl']) {
  test(`home and end take the whole turned line from between its runs (${direction})`, async () => {
    const { from } = await turnedCell(direction);
    const reached = (way: 'backward' | 'forward') => [1, 4, 6].map((offset) => from(offset, { unit: 'line', direction: way, extend: false }).offset);
    expect({ home: reached('backward'), end: reached('forward') }).toEqual({ home: [0, 0, 0], end: [8, 8, 8] });
  }, TIMEOUT);

  test(`home and end at a wrap take the turned line the caret stands in (${direction})`, async () => {
    const { from } = await turnedCell(direction, ['HHHH ', 'HHHHHHHH'], 1500);
    const reached = (['backward', 'forward'] as const).map((way) => from(5, { unit: 'line', direction: way, extend: false }).offset);
    expect(reached).toEqual([5, 13]);
  }, TIMEOUT);

  test(`page up leaves a turned line from its lower end (${direction})`, async () => {
    const { from, story } = await turnedCell(direction);
    const focus = from(direction === 'btLr' ? 0 : 8, { unit: 'page', direction: 'up', extend: false, goalX: 100, distance: 40 });
    expect([focus.story, story === 'body']).toEqual(['body', false]);
  }, TIMEOUT);
}

test('d2a_tracked_deleted_prefix_keeps_selection_typing_and_navigation_in_raw_offsets', async () => {
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockReturnValue(fakeQueries({
    isReady: () => true, dispose: () => {},
    hitTestRegions: () => ({ region: 'body', pos: 4, target: 'text' }),
  }));
  try {
    for (const clickCount of [2, 3]) {
      const arm = await openCommandEngine([], { bodyXml:
        '<w:p w14:paraId="00000001"><w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>XX</w:delText></w:r></w:del><w:r><w:t>abc</w:t></w:r></w:p>',
      });
      const paraId = arm.engine.geometryReader.paragraphSpans('body')[0]!.paraId;
      expect(arm.engine.geometryReader.paragraphSpans('body')[0]!.length).toBe(5);
      const frame = fakeFrame([{ pageIndex: 0, width: 600, height: 800, primitives: [] }]);
      arm.state.selection = selection(paraId, 2);
      const backward = runNavigation(arm, frame, { unit: 'character', direction: 'backward', extend: false });
      expect(backward.selection).toEqual(selection(paraId, 1));
      arm.state.selection = backward.selection;
      for (const offset of [2, 3]) {
        const forward = runNavigation(arm, frame, { unit: 'character', direction: 'forward', extend: false });
        expect(forward.selection).toEqual(selection(paraId, offset));
        arm.state.selection = forward.selection;
      }
      expect(runNavigation(arm, frame, { unit: 'word', direction: 'forward', extend: false }).selection).toEqual(selection(paraId, 5));
      const point = command(arm, 'selectPoint', {
        page: { pageId: '1', pageIndex: 0 }, x: 30, y: 30, layoutRevision: 0, frameEpoch: 1, clickCount,
        modifiers: { shift: false, alt: false, ctrl: false, meta: false },
      });
      const checked = preflightDocxCommand(arm.engine, arm.state, point, context(arm, point), {
        readSelectionLayout: () => ({ frame, layoutRevision: 0 }),
      });
      expect(checked.status).toBe('ready');
      if (checked.status !== 'ready') throw new Error('Point selection refused');
      const selected = applyDocxCommand(arm.engine, arm.state, checked.prepared, context(arm, point));
      expect(selected.selection).toMatchObject(selection(paraId, 0, 5));
      const typing = command(arm, 'insertText', { text: '!' }, { afterSeq: point.seq });
      expect(execute(arm, typing, selected.selection).status).toBe('applied');
      expect(texts(arm)).toEqual(['!']);
    }
  } finally {
    queries.mockRestore();
  }
}, TIMEOUT);

test('d2a_worker_vertical_navigation_builds_unbuilt_neighbours_before_chained_typing', async () => {
  const arm = await openCommandEngine(Array.from({ length: 150 }, (_, index) => `Paragraph ${index}`));
  await loadRustDisplayListQueryEngine();
  const complete = layout(arm).frame;
  expect(complete.pages.length).toBeGreaterThan(1);
  const queries = queryModule.createDisplayListQueries(complete.displayList, loadedRustDisplayListQueryEngine()!);
  const line = queries.visualLinesOnPage(0).at(-1)!;
  queries.dispose();
  const index = new DisplayPositionIndex({ ...arm.engine.geometryReader, selectionText: arm.engine.selectionText, resolveComment: arm.engine.resolveComment });
  const at = displayPositionToYrsLoc(index.inputMap('body')!, line.from)!;
  arm.state.selection = selection(at.paraId, at.offset);
  const navigation: DocxNavigationIntent = { unit: 'line', direction: 'down', extend: false, goalX: line.x };
  const expected = runNavigation(arm, complete, navigation).selection;
  expect(expected.focus).not.toEqual(arm.state.selection.focus);
  const released = arm.engine.releaseDisplayPagesFrame(complete.pages.slice(1).map((page) => page.pageIndex), complete.frameEpoch);
  if (!released) throw new Error('Pages were not released');
  const windowed = applyFrameDelta(complete, decodeFrameDelta(released));
  expect(windowed.pages[1]!.page.unbuilt).toBe(true);
  const builds = spyOn(arm.engine, 'buildDisplayPagesFrame');
  const factory: DocxCommandHooksFactory = (_engine, _init, environment) => ({
    preflight: (intent, ctx) => preflightDocxCommand(arm.engine, arm.state, intent, ctx, environment),
    apply: (prepared, ctx) => applyDocxCommand(arm.engine, arm.state, prepared, ctx),
    selection: () => arm.state.selection,
    editState: () => { throw new Error('Unused edit-state projection'); },
  });
  const source = readFileSync(new URL('./residentEngineWorker.ts', import.meta.url), 'utf8');
  const reservationStart = source.indexOf('const appliedLayoutReservations =');
  const reservations = source.slice(reservationStart, source.indexOf('\n/**', reservationStart));
  const binding = source.slice(source.indexOf('function bindResidentCommands('), source.indexOf('function replacementCommandInit('));
  const dependencies = {
    resolveReservations, validReservationsPayload, cellSelectionHeadPosition, canvasPageStack, offscreenDpr: 1, offscreenZoom: 1,
    session: arm.engine, commandHooksFactory: factory, collaboration: null,
    init: { layoutWithRegions: true, layoutInput: '{}', extras: '{}' } as DocxCommandInitRequest,
    retainedFrame: windowed, retainedLayoutVersion: null, layoutRevision: 0, commandFrameChanges: null,
    commandInit: null, commandHost: null, releaseCommandHost: null, releaseResidentSelectionReads, fontRequirementsHinted: true,
    readResidentFrameGeometry, proposals: null, createProposalRegistry, proposalRevisionPreview,
    sessionFonts: null, ResidentSessionFonts, scope: { fonts: undefined },
    createResidentCommandHost: (options: DocxCommandHostOptions) => options.hooks,
    displayPositionIndex: () => index, createDisplayListQueries: queryModule.createDisplayListQueries,
    residentDisplayListQueries, releaseResidentDisplayListQueries, residentCaretQueries, releaseResidentCaretQueries,
    StagedEchoPages,
    loadRustDisplayListQueryEngine, loadedRustDisplayListQueryEngine, applyFrameDelta, decodeFrameDelta,
    retainedPageByKey: (frame: RetainedFrame, pageId: string) => retainedFramePageById(frame, BigInt(pageId)),
  };
  const bind = () => {
    const worker = new Function(...Object.keys(dependencies),
      new Bun.Transpiler({ loader: 'ts' }).transformSync(`${reservations}\n${binding}`) +
      '\nreturn { hooks: bindResidentCommands(init), release: () => { releaseCommandHost?.(); releaseCommandHost = null; } };'
    )(...Object.values(dependencies)) as { hooks: DocxCommandHooks; release(): void };
    releasesAfterTest.push(worker.release);
    return worker.hooks;
  };
  let hooks = bind();
  try {
    for (const [direction, start, destination] of [
      ['down', arm.state.selection, expected], ['up', expected, arm.state.selection],
    ] as const) {
      if (direction === 'up') {
        const current = applyFrameDelta(null, decodeFrameDelta(arm.engine.buildDisplayListFrame('{}', 0)));
        const release = arm.engine.releaseDisplayPagesFrame([0, 1], current.frameEpoch);
        if (!release) throw new Error('Caret and destination pages were not released');
        dependencies.retainedFrame = applyFrameDelta(current, decodeFrameDelta(release));
        expect(dependencies.retainedFrame.pages[0]!.page.unbuilt).toBe(true);
        expect(dependencies.retainedFrame.pages[1]!.page.unbuilt).toBe(true);
        hooks = bind();
      }
      arm.state.selection = start;
      arm.engine.setSelection(start.anchor, start.focus);
      const intent = command(arm, 'navigate', { ...navigation, direction });
      const checked = await hooks.preflight(intent, context(arm, intent));
      expect(checked.status).toBe('ready');
      if (checked.status !== 'ready') throw new Error('Navigation refused');
      expect(checked.prepared.selection?.focus).toEqual(destination.focus);
      const selected = await hooks.apply(checked.prepared, context(arm, intent));
      expect(selected.selection?.focus).toMatchObject(destination.focus);
    }
    expect(builds.mock.calls.some(([pages]) => pages.includes(1))).toBe(true);
    expect(builds.mock.calls.some(([pages]) => pages.includes(0))).toBe(true);
    const down = command(arm, 'navigate', navigation);
    const checked = await hooks.preflight(down, context(arm, down));
    if (checked.status !== 'ready') throw new Error('Navigation refused');
    const selected = await hooks.apply(checked.prepared, context(arm, down));
    const typing = command(arm, 'insertText', { text: '!' }, { afterSeq: down.seq });
    const typed = execute(arm, typing, selected.selection);
    expect(typed.status).toBe('applied');
    expect(typed.selection?.focus).toMatchObject({ ...expected.focus, offset: expected.focus.offset + 1 });
  } finally {
    builds.mockRestore();
  }
}, TIMEOUT);

test('d2a_worker_arrow_down_builds_the_actual_split_row_caret_page_and_neighbour', async () => {
  const cell = 'body:t0:r0c0';
  const arm = fakeArm({ body: ['Before'], [cell]: ['abcdefghijklmnopqrst'] });
  const segments = arm.engine.geometryReader.storySegments;
  arm.engine.geometryReader.storySegments = (story) => story === 'body' ? [
    ...segments(story),
    { kind: 'embed', embedKind: 'table', attributes: {}, payload: { tblPr: {}, grid: [], rows: [{ cells: [{ story: cell }] }] } },
  ] : segments(story);
  arm.state.selection = selection(`${cell}-0`, 10, 10, cell);
  const index = new DisplayPositionIndex({ ...arm.engine.geometryReader, selectionText: arm.engine.selectionText, resolveComment: arm.engine.resolveComment });
  const position = index.positionOf(arm.state.selection.focus, 'body')!;
  let frame = fakeFrame([0, 1, 2].map<DisplayPage>((pageIndex) => ({
    pageIndex, width: 600, height: 800, primitives: [], unbuilt: true,
    positionSpan: pageIndex < 2 ? [position - 10, position + 10] : [position + 1, position + 10],
  })));
  const builds: number[][] = [];
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockImplementation((list) => fakeQueries({
    isReady: () => true, dispose: () => {},
    caretRect: () => list.pages[1]!.unbuilt ? null : { pageIndex: 1, x: 20, y: 40, width: 0, height: 10 },
    verticalMove: (at: number) => ({
      position: list.pages[1]!.unbuilt || list.pages[2]!.unbuilt ? at : at + 1, goalX: 20,
    }),
  }));
  try {
    Object.assign(arm.engine, { releaseDisplayPagesFrame: (pages: number[], frameEpoch: number) => {
      expect(frameEpoch).toBe(frame.frameEpoch);
      frame = fakeFrame(frame.displayList.pages.map((page) => pages.includes(page.pageIndex) ? { ...page, unbuilt: true } : page), frameEpoch + 1);
      return frame;
    } });
    const worker = workerSelectionHooks(arm, frame, (pages, frameEpoch) => {
      expect(frameEpoch).toBe(frame.frameEpoch);
      builds.push([...pages]);
      frame = fakeFrame(frame.displayList.pages.map((page) => pages.includes(page.pageIndex) ? { ...page, unbuilt: false } : page), frameEpoch + 1);
      return frame;
    });
    const intent = command(arm, 'navigate', { unit: 'line', direction: 'down', extend: false, goalX: 20 });
    const checked = await worker.hooks.preflight(intent, context(arm, intent));
    expect(checked.status).toBe('ready');
    if (checked.status !== 'ready') throw new Error('Navigation refused');
    expect(checked.prepared.selection).toEqual(selection(`${cell}-0`, 11, 11, cell));
    expect(frame.pages[1]!.page.unbuilt).toBe(false);
    expect(frame.pages[2]!.page.unbuilt).toBe(false);
    expect(builds).toEqual([[0], [1], [2]]);
  } finally {
    queries.mockRestore();
  }
});

test('d2a_worker_navigation_reuses_queries_within_a_frame_and_refreshes_after_install', async () => {
  const arm = fakeArm({ body: ['Active'] });
  arm.state.selection = selection('body-0', 2);
  const frame = fakeFrame(Array.from({ length: 30 }, (_, pageIndex) => ({ pageIndex, width: 600, height: 800, primitives: [] })));
  let disposed = 0;
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockImplementation(() => fakeQueries({
    isReady: () => true, dispose: () => { disposed++; },
    caretRect: () => ({ pageIndex: 12, x: 20, y: 40, width: 0, height: 10 }),
    verticalMove: (position: number, direction: 'up' | 'down') => ({ position: position + (direction === 'up' ? -1 : 1), goalX: 20 }),
  }));
  try {
    const worker = workerSelectionHooks(arm, frame);
    const navigate = async (direction: 'up' | 'down') => {
      const intent = command(arm, 'navigate', { unit: 'line', direction, extend: false, goalX: 20 });
      const checked = await worker.hooks.preflight(intent, context(arm, intent));
      expect(checked.status).toBe('ready');
      if (checked.status !== 'ready') throw new Error('Navigation refused');
      expect(checked.prepared.selection).toEqual(selection('body-0', direction === 'up' ? 1 : 3));
    };
    for (const direction of ['down', 'up', 'down', 'up'] as const) await navigate(direction);
    expect(queries).toHaveBeenCalledTimes(2);
    expect(disposed).toBe(0);
    const next = { ...frame, displayList: { ...frame.displayList }, frameEpoch: 2 };
    worker.install(next, 1);
    await navigate('down');
    expect(queries).toHaveBeenCalledTimes(4);
    expect(disposed).toBe(2);
    await navigate('up');
    expect(queries).toHaveBeenCalledTimes(4);
    expect(disposed).toBe(2);
    worker.install(next, 2);
    await navigate('down');
    expect(queries, 'the same list is not built again for a layout revision').toHaveBeenCalledTimes(4);
    expect(disposed).toBe(2);
  } finally {
    queries.mockRestore();
  }
});

test('d2a_repeated_multiline_headers_navigate_within_the_active_rendering', async () => {
  await loadRustDisplayListQueryEngine();
  const arm = fakeArm({ body: ['Body'], 'hf:head': ['First', 'Last'] });
  const primitives: TextRunPrimitive[] = ['First', 'Last'].map((text, ordinal) => ({
    kind: 'text', text, paraId: `hf:head-${ordinal}`, docStart: ordinal === 0 ? 1 : 8, docEnd: ordinal === 0 ? 6 : 12,
    x: 20, baselineY: 40 + ordinal * 20, width: 60, font: '11px sans-serif', color: '#000000',
  }));
  const frame = fakeFrame([0, 1, 2].map((pageIndex) => ({
    pageIndex, width: 600, height: 800, primitives: [],
    header: { kind: 'header', rId: 'head', y: 0, height: 80, primitives },
  })));
  const point = command(arm, 'selectPoint', {
    page: { pageId: '3', pageIndex: 2 }, x: 40, y: 57, layoutRevision: 0, frameEpoch: 1, clickCount: 1,
    modifiers: { shift: false, alt: false, ctrl: false, meta: false },
  }) as DocxSelectionCommandIntent;
  arm.state.selection = resolveDocxSelectionIntent({
    engine: arm.engine, state: arm.state, command: point, context: context(arm, point), readLayout: () => ({ frame, layoutRevision: 0 }),
  }).selection;
  expect(arm.state.selection.focus).toMatchObject({ story: 'hf:head', paraId: 'hf:head-1' });
  const create = queryModule.createDisplayListQueries;
  let disposed = 0;
  const scoped = spyOn(queryModule, 'createDisplayListQueries').mockImplementation((list, ...args) => {
    const queries = create(list, ...args);
    const dispose = queries.dispose;
    return Object.assign(queries, { dispose: () => { disposed += 1; dispose(); } });
  });
  try {
    expect(runNavigation(arm, frame, { unit: 'line', direction: 'down', extend: false, goalX: 20 }).selection).toEqual(arm.state.selection);
    expect(runNavigation(arm, frame, { unit: 'line', direction: 'up', extend: false, goalX: 20 }).selection.focus.paraId).toBe('hf:head-0');
    expect(runNavigation(arm, frame, { unit: 'page', direction: 'up', extend: false, goalX: 20, distance: 20 }).selection.focus.paraId).toBe('hf:head-0');
    expect(scoped.mock.calls[0]![0].pages.map((page) => page.pageIndex)).toEqual([2]);
    expect(disposed).toBe(0);
    arm.state.selection = selection('body-0', 1);
    runNavigation(arm, { ...frame, displayList: { ...frame.displayList }, frameEpoch: 2 }, { unit: 'line', direction: 'down', extend: false, goalX: 20 });
    expect(disposed, 'the list of the header is closed once the caret moves in the body').toBe(1);
  } finally {
    scoped.mockRestore();
  }
});

test('repeated header selection focus reports the clicked or opened page', async () => {
  await loadRustDisplayListQueryEngine();
  const arm = fakeArm({ body: ['Body'], 'hf:head': ['Header'] });
  const primitives: TextRunPrimitive[] = [{
    kind: 'text', text: 'Header', paraId: 'hf:head-0', docStart: 1, docEnd: 7,
    x: 20, baselineY: 40, width: 60, font: '11px sans-serif', color: '#000000',
  }];
  const frame = fakeFrame([0, 1, 2].map((pageIndex) => ({
    pageIndex, width: 600, height: 800, primitives: [],
    header: { kind: 'header', rId: 'head', y: 0, height: 80, primitives },
  })));
  const point = command(arm, 'selectPoint', {
    page: { pageId: '2', pageIndex: 1 }, x: 40, y: 37, layoutRevision: 0, frameEpoch: 1, clickCount: 1,
    modifiers: { shift: false, alt: false, ctrl: false, meta: false },
  }) as DocxSelectionCommandIntent;
  arm.state.selection = resolveDocxSelectionIntent({
    engine: arm.engine, state: arm.state, command: point, context: context(arm, point), readLayout: () => ({ frame, layoutRevision: 0 }),
  }).selection;
  expect(arm.state.selection.focus).toMatchObject({ story: 'hf:head', paraId: 'hf:head-0' });
  expect(selectionModule.readDocxSelectionFocus(arm.engine, arm.state.selection, { frame, layoutRevision: 0 }))
    .toMatchObject({ pageIndex: 1 });
  selectionModule.selectResidentPartPage(arm.engine, 'hf:head', 2);
  expect(selectionModule.readDocxSelectionFocus(arm.engine, arm.state.selection, { frame, layoutRevision: 0 }))
    .toMatchObject({ pageIndex: 2 });
  expect(runNavigation(arm, frame, { unit: 'page', direction: 'down', extend: false, goalX: 20, distance: 160 }).selection.focus)
    .toMatchObject({ story: 'hf:head', paraId: 'hf:head-0', offset: 6 });
});

test('d2a_repeated_end_of_document_drag_and_line_results_use_indexed_positions', () => {
  const cells = Object.fromEntries(Array.from({ length: 100 }, (_, ordinal) => [`body:t0:r0c${ordinal}`, ['Cell']]));
  const arm = fakeArm({ body: Array.from({ length: 2000 }, () => 'Paragraph'), ...cells });
  const segments = arm.engine.geometryReader.storySegments;
  arm.engine.geometryReader.storySegments = (story) => story === 'body' ? [
    ...segments(story),
    { kind: 'embed', embedKind: 'table', attributes: {}, payload: { tblPr: {}, grid: [], rows: [{ cells: Object.keys(cells).map((story) => ({ story })) }] } },
  ] : segments(story);
  const cell = 'body:t0:r0c99';
  const index = new DisplayPositionIndex({ ...arm.engine.geometryReader, selectionText: arm.engine.selectionText, resolveComment: arm.engine.resolveComment });
  const position = index.positionOf({ story: cell, paraId: `${cell}-0`, offset: 2 }, 'body')!;
  const retained = fakeFrame(Array.from({ length: 100 }, (_, pageIndex) => ({ pageIndex, width: 600, height: 800, primitives: [] })));
  const frame: RetainedFrame = { ...retained, pages: new Proxy(retained.pages, {
    get: (pages, key, receiver) => {
      if (key === 'find') throw new Error('Linear retained-page lookup');
      return Reflect.get(pages, key, receiver);
    },
  }) };
  const targets = spyOn(YrsPositionProjection.prototype, 'targetAt');
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockReturnValue(fakeQueries({
    isReady: () => true, dispose: () => {},
    hitTestRegions: () => ({ region: 'body', pos: position, target: 'text' }),
    caretRect: () => ({ pageIndex: 99, x: 0, y: 0, width: 0, height: 10 }),
    visualLinesOnPage: () => [fakeLine(position - 2, position + 2, 99)],
  }));
  const point = command(arm, 'selectPoint', {
    page: { pageId: '100', pageIndex: 99 }, x: 20, y: 40, layoutRevision: 0, frameEpoch: 1, clickCount: 1,
    modifiers: { shift: false, alt: false, ctrl: false, meta: false },
  }) as DocxSelectionCommandIntent;
  const drag = () => resolveDocxSelectionIntent({
    engine: arm.engine, state: arm.state, command: point, context: context(arm, point), readLayout: () => ({ frame, layoutRevision: 0 }),
  });
  try {
    expect(drag().selection).toEqual(selection(`${cell}-0`, 2, 2, cell));
    const coldReads = targets.mock.calls.length;
    for (let repeat = 0; repeat < 20; repeat++) {
      arm.state.selection = drag().selection;
      expect(runNavigation(arm, frame, { unit: 'line', direction: 'forward', extend: false }).selection).toEqual(selection(`${cell}-0`, 4, 4, cell));
    }
    expect(targets).toHaveBeenCalledTimes(coldReads);
  } finally {
    targets.mockRestore();
    queries.mockRestore();
  }
});

type ControlPart = string | { control: string } | { embed: YrsStorySegment };

const CHECKBOX = { control: '☐' };

function controlSegments(story: string, index: number, parts: readonly ControlPart[]): YrsStorySegment[] {
  return [
    ...parts.map<YrsStorySegment>((part) => typeof part === 'string'
      ? { kind: 'text', text: part, attributes: {} }
      : 'embed' in part ? part.embed
      : { kind: 'embed', embedKind: 'sdt', attributes: {}, payload: { content: [{ kind: 'text', text: part.control }] } }),
    { kind: 'pilcrow', paraId: `${story}-${index}`, properties: {}, attributes: {} },
  ];
}

function controlArm(stories: Record<string, ControlPart[][]>): CommandArm {
  const arm = fakeArm(Object.fromEntries(Object.entries(stories).map(([story, paragraphs]) =>
    [story, paragraphs.map((parts) => parts.map((part) => typeof part === 'string' ? part : '￼').join(''))])));
  arm.engine.geometryReader.storySegments = (story) =>
    stories[story]!.flatMap((parts, index) => controlSegments(story, index, parts));
  Object.assign(arm.engine, {
    paragraphSegments: (story: string, indices: readonly number[]) =>
      indices.map((index) => controlSegments(story, index, stories[story]![index]!)),
  });
  return arm;
}

function pointer(
  arm: CommandArm, lines: queryModule.DisplayListVisualLine[] = [],
  region: Omit<queryModule.DisplayListRegionHit, 'pos'> = { region: 'body', target: 'text' },
) {
  const frame = fakeFrame([{ pageIndex: 0, width: 600, height: 800, primitives: [] }]);
  let hit: number | null = null;
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockReturnValue(fakeQueries({
    hitTestRegions: () => hit === null ? null : { ...region, pos: hit },
    visualLinesOnPage: () => lines,
  }));
  releasesAfterTest.push(() => queries.mockRestore());
  return (position: number | null, kind: 'selectPoint' | 'extendSelection' = 'selectPoint', shift = false, y = 40, clickCount = 1) => {
    hit = position;
    const intent = command(arm, kind, {
      page: { pageId: '1', pageIndex: 0 }, x: 0, y, layoutRevision: 0, frameEpoch: 1, clickCount,
      modifiers: { shift, alt: false, ctrl: false, meta: false },
    }) as DocxSelectionCommandIntent;
    return resolveDocxSelectionIntent({
      engine: arm.engine, state: arm.state, command: intent, context: context(arm, intent),
      readLayout: () => ({ frame, layoutRevision: 0 }),
    });
  };
}

test('click_before_and_after_a_checkbox_control_lands_at_the_clicked_story_offset', () => {
  const arm = controlArm({ body: [['Intro'], ['ab', CHECKBOX, 'cd']] });
  const click = pointer(arm);
  for (const [content, offset] of [[0, 0], [1, 1], [2, 2], [3, 2], [4, 3], [5, 3], [6, 4], [7, 5]] as const) {
    arm.state.selection = selection('body-0', 2);
    expect(click(8 + content).selection, `content unit ${content}`).toEqual(selection('body-1', offset));
  }
});

test('click_before_and_after_a_plain_text_control_lands_at_the_clicked_story_offset', () => {
  const arm = controlArm({ body: [['Intro'], ['ab', { control: 'Value 1' }, 'cd']] });
  const click = pointer(arm);
  for (const [content, offset] of [[0, 0], [1, 1], [2, 2], [6, 2], [7, 3], [11, 3], [12, 4], [13, 5]] as const) {
    arm.state.selection = selection('body-0', 2);
    expect(click(8 + content).selection, `content unit ${content}`).toEqual(selection('body-1', offset));
  }
});

test('click_between_and_after_two_controls_in_one_paragraph_lands_at_the_clicked_story_offset', () => {
  const arm = controlArm({ body: [['Intro'], ['a', CHECKBOX, 'b', { control: 'Value 2' }, 'c']] });
  const click = pointer(arm);
  for (const [content, offset] of [[0, 0], [1, 1], [4, 2], [5, 3], [14, 4], [15, 5]] as const) {
    arm.state.selection = selection('body-0', 2);
    expect(click(8 + content).selection, `content unit ${content}`).toEqual(selection('body-1', offset));
  }
});

test('click_left_and_right_of_a_trailing_checkbox_control_lands_at_the_clicked_story_offset', () => {
  const arm = controlArm({ body: [['Intro'], ['ab', CHECKBOX]] });
  const click = pointer(arm);
  for (const [content, offset] of [[0, 0], [2, 2], [3, 2], [4, 3], [5, 3]] as const) {
    arm.state.selection = selection('body-0', 2);
    expect(click(8 + content).selection, `content unit ${content}`).toEqual(selection('body-1', offset));
  }
});

test('click_before_between_and_after_two_adjacent_checkbox_controls_lands_at_the_clicked_story_offset', () => {
  const arm = controlArm({ body: [['Intro'], ['a', CHECKBOX, CHECKBOX, 'b']] });
  const click = pointer(arm);
  for (const [content, offset] of [[0, 0], [1, 1], [2, 1], [3, 2], [4, 2], [5, 2], [6, 3], [7, 3], [8, 4]] as const) {
    arm.state.selection = selection('body-0', 2);
    expect(click(8 + content).selection, `content unit ${content}`).toEqual(selection('body-1', offset));
  }
});

test('click_before_and_after_a_control_nesting_another_control_lands_at_the_clicked_story_offset', () => {
  const nested = { embed: { kind: 'embed', embedKind: 'sdt', attributes: {}, payload: { content: [
    { kind: 'sdt', payload: { content: [{ kind: 'text', text: '☐' }] } },
  ] } } satisfies YrsStorySegment };
  const arm = controlArm({ body: [['Intro'], ['ab', nested, 'cd']] });
  const click = pointer(arm);
  for (const [content, offset] of [[0, 0], [2, 2], [3, 2], [4, 2], [5, 3], [6, 3], [7, 3], [9, 5]] as const) {
    arm.state.selection = selection('body-0', 2);
    expect(click(8 + content).selection, `content unit ${content}`).toEqual(selection('body-1', offset));
  }
});

test('click_before_and_after_the_only_control_of_a_paragraph_lands_at_the_clicked_story_offset', () => {
  const arm = controlArm({ body: [['Intro'], [CHECKBOX]] });
  const click = pointer(arm);
  for (const [content, offset] of [[0, 0], [1, 0], [2, 1], [3, 1]] as const) {
    arm.state.selection = selection('body-0', 2);
    expect(click(8 + content).selection, `content unit ${content}`).toEqual(selection('body-1', offset));
  }
});

test('selecting_words_behind_a_table_or_a_block_control_leaves_it_out', () => {
  const block = (embedKind: string, payload: Record<string, unknown>) =>
    ({ embed: { kind: 'embed', embedKind, attributes: {}, payload } satisfies YrsStorySegment });
  const table = (story: string) => block('table', { tblPr: {}, grid: [], rows: [{ cells: [{ story }] }] });
  for (const [name, blocks] of [
    ['one table', [table('body:t0:r0c0')]], ['two tables', [table('body:t0:r0c0'), table('body:t1:r0c0')]],
    ['a block control', [block('blockSdt', { story: 'body:sdt0' })]], ['nothing', []],
  ] as const) for (const text of ['Old words', '']) {
    const arm = controlArm({ body: [['Before'], [...blocks, text]], 'body:t0:r0c0': [['Cell']], 'body:t1:r0c0': [['Cell']], 'body:sdt0': [['Clause']] });
    const index = new DisplayPositionIndex({
      ...arm.engine.geometryReader, selectionText: arm.engine.selectionText, resolveComment: arm.engine.resolveComment,
    });
    const first = blocks.length, word = first + (text ? 3 : 0), end = first + text.length;
    const click = pointer(arm), at = index.positionOf({ story: 'body', paraId: 'body-1', offset: first }, 'body')! + (text ? 1 : 0);
    const move = (unit: 'character' | 'word' | 'paragraph', from: number) => {
      arm.state.selection = selection('body-1', from);
      return runNavigation(arm, fakeFrame([]), { unit, direction: 'backward', extend: true }).selection;
    };
    expect(click(at, 'selectPoint', false, 40, 2).selection, `${name}: double click`).toEqual(selection('body-1', first, word));
    expect(click(at, 'selectPoint', false, 40, 3).selection, `${name}: triple click`).toEqual(selection('body-1', first, end));
    if (text) for (const unit of ['word', 'paragraph'] as const) {
      expect(move(unit, word), `${name}: one ${unit} back`).toEqual(selection('body-1', word, first));
    }
    for (const unit of ['character', 'word'] as const) expect(move(unit, first), `${name}: one ${unit} back from the start`).toEqual({
      anchor: selection('body-1', first).anchor, focus: selection('body-0', 6).focus,
    });
  }
  const arm = controlArm({ body: [[table('body:t0:r0c0'), 'Old']], 'body:t0:r0c0': [['Cell']] });
  arm.state.selection = selection('body-0', 1);
  expect(runNavigation(arm, fakeFrame([]), { unit: 'character', direction: 'backward', extend: true }).selection).toEqual(selection('body-0', 1));
});

test('a step over the end of a line stops in front of the break behind it, and a word step goes back', () => {
  const pause = { embed: { kind: 'embed', embedKind: 'columnBreak', attributes: {}, payload: {} } satisfies YrsStorySegment };
  const arm = controlArm({ body: [['Front'], [pause, 'Old']] });
  const at = (paraId: string, offset: number) => ({ story: 'body', paraId, offset });
  const step = (unit: 'character' | 'word', direction: 'forward' | 'backward') => {
    arm.state.selection = runNavigation(arm, fakeFrame([]), { unit, direction, extend: true }).selection;
    return arm.state.selection;
  };
  for (const unit of ['character', 'word'] as const) {
    arm.state.selection = selection('body-0', 5);
    expect(step('character', 'forward')).toEqual({ anchor: at('body-0', 5), focus: at('body-1', 0) });
    expect(step(unit, 'backward')).toEqual({ anchor: at('body-0', 5), focus: at('body-0', 5) });
  }
});

test('click_around_a_control_in_a_paragraph_led_by_a_table_lands_past_the_leading_block', () => {
  const cell = 'body:t0:r0c0';
  const table = { embed: { kind: 'embed', embedKind: 'table', attributes: {},
    payload: { tblPr: {}, grid: [], rows: [{ cells: [{ story: cell }] }] } } satisfies YrsStorySegment };
  const arm = controlArm({ body: [['Before'], [table, 'ab', CHECKBOX, 'cd']], [cell]: [['Cell']] });
  const click = pointer(arm);
  for (const [content, offset] of [[0, 1], [2, 3], [5, 4], [7, 6]] as const) {
    arm.state.selection = selection('body-0', 2);
    expect(click(21 + content).selection, `content unit ${content}`).toEqual(selection('body-1', offset));
  }
});

test('click_before_and_after_a_checkbox_control_in_a_header_lands_at_the_clicked_story_offset', () => {
  const header = 'hf:rId1';
  const arm = controlArm({ body: [['Intro']], [header]: [['ab', CHECKBOX, 'cd']] });
  const click = pointer(arm, [], { region: 'header', rId: 'rId1', target: 'text' });
  for (const [content, offset] of [[0, 0], [2, 2], [5, 3], [7, 5]] as const) {
    arm.state.selection = selection('body-0', 2);
    expect(click(1 + content).selection, `content unit ${content}`).toEqual(selection(`${header}-0`, offset, offset, header));
  }
});

test('click_on_line_two_of_a_wrapped_paragraph_with_a_control_on_line_one_lands_at_the_clicked_story_offset', () => {
  const arm = controlArm({ body: [['Intro'], ['Check ', CHECKBOX, ' first line second line ', { control: 'Value 4' }, ' tail']] });
  const lines = [{ ...fakeLine(1, 6), y: 0 }, { ...fakeLine(8, 29), y: 20 }, { ...fakeLine(29, 55), y: 40 }];
  const click = pointer(arm, lines);
  for (const [content, offset] of [[21, 19], [33, 31], [47, 37]] as const) {
    arm.state.selection = selection('body-0', 2);
    expect(click(8 + content).selection, `content unit ${content}`).toEqual(selection('body-1', offset));
  }
  arm.state.selection = selection('body-0', 2);
  expect(click(null, 'selectPoint', false, 45).selection).toEqual(selection('body-1', 19));
});

test('click_in_a_table_cell_paragraph_with_a_checkbox_control_lands_at_the_clicked_story_offset', () => {
  const cell = 'body:t0:r0c0';
  const arm = controlArm({ body: [['Before'], ['After']], [cell]: [['ab', CHECKBOX, 'cd']] });
  const segments = arm.engine.geometryReader.storySegments;
  arm.engine.geometryReader.storySegments = (story) => story === 'body' ? [
    ...segments(story).slice(0, 2),
    { kind: 'embed', embedKind: 'table', attributes: {}, payload: { tblPr: {}, grid: [], rows: [{ cells: [{ story: cell }] }] } },
    ...segments(story).slice(2),
  ] : segments(story);
  const index = new DisplayPositionIndex({
    ...arm.engine.geometryReader, selectionText: arm.engine.selectionText, resolveComment: arm.engine.resolveComment,
  });
  const click = pointer(arm);
  for (let offset = 0; offset <= 5; offset++) {
    arm.state.selection = selection('body-0', 2);
    const position = index.positionOf({ story: cell, paraId: `${cell}-0`, offset }, 'body')!;
    expect(click(position).selection, `story offset ${offset}`).toEqual(selection(`${cell}-0`, offset, offset, cell));
  }
});

test('arrow_down_and_up_through_checklist_paragraphs_keep_the_goal_column', () => {
  const arm = controlArm({ body: [['Intro'], [CHECKBOX, 'One'], [CHECKBOX, 'Two'], [CHECKBOX, 'Three']] });
  const frame = fakeFrame([{ pageIndex: 0, width: 600, height: 800, primitives: [] }]);
  const lines = [fakeLine(1, 6), fakeLine(8, 14), fakeLine(16, 22), fakeLine(24, 32)];
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockReturnValue(fakeQueries({
    verticalMove: (position, direction, goalX = 0) => {
      const line = lines.findIndex((line) => line.from <= position && position <= line.to);
      const target = lines[line + (direction === 'down' ? 1 : -1)]!;
      return { position: Math.min(target.from + goalX / 10, target.to), goalX };
    },
  }));
  try {
    for (const [goalX, start, offset] of [[0, 0, 0], [20, 0, 1], [40, 2, 2]] as const) {
      arm.state.selection = selection('body-1', start);
      for (const [direction, paragraph] of [['down', 2], ['down', 3], ['up', 2], ['up', 1]] as const) {
        const moved = runNavigation(arm, frame, { unit: 'line', direction, extend: false, goalX });
        expect(moved.selection, `${direction} to paragraph ${paragraph} at goal ${goalX}`).toEqual(selection(`body-${paragraph}`, offset));
        expect(moved.goalX).toBe(goalX);
        arm.state.selection = moved.selection;
      }
    }
    arm.state.selection = selection('body-1', 2);
    const extended = runNavigation(arm, frame, { unit: 'line', direction: 'down', extend: true, goalX: 0 });
    expect(extended.selection).toEqual({ anchor: { story: 'body', paraId: 'body-1', offset: 2 }, focus: { story: 'body', paraId: 'body-2', offset: 0 } });
  } finally {
    queries.mockRestore();
  }
});

test('home_and_end_on_a_checklist_line_land_before_the_control_and_at_the_line_end', () => {
  const arm = controlArm({ body: [['Intro'], [CHECKBOX, 'One']] });
  const frame = fakeFrame([{ pageIndex: 0, width: 600, height: 800, primitives: [] }]);
  const queries = spyOn(queryModule, 'createDisplayListQueries').mockReturnValue(fakeQueries({
    caretRect: () => ({ pageIndex: 0, x: 0, y: 0, width: 0, height: 10 }),
    visualLinesOnPage: () => [fakeLine(8, 14)],
  }));
  try {
    for (const [direction, extend, expected] of [
      ['backward', false, selection('body-1', 0)],
      ['forward', false, selection('body-1', 4)],
      ['backward', true, selection('body-1', 3, 0)],
    ] as const) {
      arm.state.selection = selection('body-1', 3);
      expect(runNavigation(arm, frame, { unit: 'line', direction, extend }).selection, `${direction} ${extend}`).toEqual(expected);
    }
  } finally {
    queries.mockRestore();
  }
});

test('shift_click_and_drag_extend_put_the_focus_at_the_story_offset_before_a_control', () => {
  const arm = controlArm({ body: [['Intro'], ['ab', CHECKBOX, 'cd']] });
  const click = pointer(arm);
  for (const [kind, shift, content, offset] of [
    ['selectPoint', true, 1, 1],
    ['selectPoint', true, 2, 2],
    ['extendSelection', false, 0, 0],
    ['extendSelection', false, 3, 2],
    ['extendSelection', false, 6, 4],
  ] as const) {
    arm.state.selection = selection('body-1', 5);
    expect(click(8 + content, kind, shift).selection, `${kind} at content unit ${content}`)
      .toEqual(selection('body-1', 5, offset));
  }
});

test('positions_table_build_looks_up_one_node_per_plain_paragraph_and_scans_only_the_control_paragraph', () => {
  const plain = Array.from({ length: 50 }, (): ControlPart[] => ['x'.repeat(40)]);
  const arm = controlArm({ body: [...plain, ['ab', CHECKBOX, 'cd']] });
  const click = pointer(arm);
  const nodes = spyOn(YrsPositionProjection.prototype, 'nodeAt');
  try {
    arm.state.selection = selection('body-0', 2);
    expect(click(50 * 42 + 1 + 4).selection).toEqual(selection('body-50', 3));
    const cold = nodes.mock.calls.length;
    arm.state.selection = selection('body-0', 2);
    expect(click(50 * 42 + 1 + 4).selection).toEqual(selection('body-50', 3));
    const warm = nodes.mock.calls.length - cold;
    expect(cold - warm).toBe(50 + 1 + 5 + 1);
    arm.state.selection = selection('body-0', 2);
    expect(click(10 * 42 + 1 + 7).selection).toEqual(selection('body-10', 7));
  } finally {
    nodes.mockRestore();
  }
});

function malformedSecondPage() {
  const arm = fakeArm({ body: ['Alpha', 'Bravo'] });
  Object.assign(arm.engine, { proposalEngine: { version: () => '0' } });
  const session = arm.engine as unknown as ResidentEngineSession;
  const index = new DisplayPositionIndex({ ...arm.engine.geometryReader, selectionText: arm.engine.selectionText });
  const at = (paraId: string, offset: number) => index.positionOf({ story: 'body', paraId, offset }, 'body')!;
  const page = (pageIndex: number, paraId: string, malformed = false): DisplayPage => ({
    pageIndex, width: 600, height: 800, primitives: [{
      kind: 'text', text: paraId === 'body-0' ? 'Alpha' : 'Bravo', x: 100, baselineY: 100, width: 50, font: '400 16px Arial', color: '#000000',
      docStart: at(paraId, 0), docEnd: at(paraId, 5), paraId, ...(malformed ? { table: { tableId: 't0' } } : {}),
    } as DisplayPage['primitives'][number]],
  });
  const frame = fakeFrame([page(0, 'body-0'), page(1, 'body-1', true)]);
  const range = (paraId: string): YrsStoryRange => ({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 5 } });
  const pagesOf = async (paraId: string) =>
    (await readResidentRangeHighlights(session, frame, [range(paraId)], 0)).rects[0]!.map((rect) => rect.pageIndex);
  const warn = spyOn(console, 'warn').mockImplementation(() => {});
  releasesAfterTest.push(() => {
    warn.mockRestore();
    releaseResidentDisplayListQueries(arm.engine);
  });
  return { arm, frame, pagesOf };
}

test('after a range read fails on a malformed page, a click on a healthy page moves the caret', async () => {
  await loadRustDisplayListQueryEngine();
  const { arm, frame, pagesOf } = malformedSecondPage();
  await expect(pagesOf('body-1')).rejects.toThrow('Range highlight layout is unavailable');
  arm.state.selection = selection('body-1', 2);
  const intent = command(arm, 'selectPoint', {
    page: { pageId: '1', pageIndex: 0 }, x: 125, y: 95, layoutRevision: 0, frameEpoch: 1, clickCount: 1,
    modifiers: { shift: false, alt: false, ctrl: false, meta: false },
  }) as DocxSelectionCommandIntent;
  const clicked = resolveDocxSelectionIntent({
    engine: arm.engine, state: arm.state, command: intent, context: context(arm, intent),
    readLayout: () => ({ frame, layoutRevision: 0 }),
  }).selection;
  expect(clicked.focus.paraId).toBe('body-0');
  expect(clicked.anchor).toEqual(clicked.focus);
}, TIMEOUT);

test('a range read on a malformed page fails again on the next read, and a read on a healthy page after it is answered', async () => {
  await loadRustDisplayListQueryEngine();
  const { pagesOf } = malformedSecondPage();
  await expect(pagesOf('body-1')).rejects.toThrow('Range highlight layout is unavailable');
  await expect(pagesOf('body-1')).rejects.toThrow('Range highlight layout is unavailable');
  await expect(pagesOf('body-0')).resolves.toEqual([0]);
}, TIMEOUT);

test('the document edges are reached from every cell and control, and a selection keeps to its own', async () => {
  const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const table = (content: string) => `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${content}</w:tc></w:tr></w:tbl>`;
  const control = (id: number, content: string) => `<w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
  const arm = await openCommandEngine([], { bodyXml: paragraph('First') + control(9, paragraph('In control')) +
    table(paragraph('In cell') + table(paragraph('Nested')) + control(10, paragraph('Cell control')) + paragraph('Cell end')) + paragraph('Last') });
  const reader = arm.engine.geometryReader;
  const at = (text: string) => {
    const story = reader.storyIds().find((id) => arm.engine.paragraphs(id).some((entry) => entry.text === text))!;
    return { story, paraId: arm.engine.paragraphs(story).find((entry) => entry.text === text)!.paraId };
  };
  for (const text of ['First', 'In control', 'In cell', 'Nested', 'Cell control', 'Last']) for (const direction of ['backward', 'forward'] as const) {
    const { story, paraId } = at(text);
    for (const extend of [false, true]) {
      execute(arm, command(arm, 'select', { selection: selection(paraId, 1, 1, story) }));
      const { focus, anchor } = execute(arm, command(arm, 'navigate', { unit: 'document-boundary', direction, extend })).selection!;
      if (extend) {
        expect([text, focus.story, anchor.story]).toEqual([text, story, story]);
      } else {
        const edge = at(direction === 'backward' ? 'First' : 'Last');
        const offset = direction === 'backward' ? 0 : reader.paragraphSpans('body').at(-1)!.length;
        expect([text, direction, focus]).toEqual([text, direction, expect.objectContaining({ ...edge, offset })]);
        expect(anchor).toMatchObject({ ...edge, offset });
      }
    }
    // What selecting all sends: the whole of the cell or control that holds the caret.
    execute(arm, command(arm, 'select', { selection: selection(paraId, 1, 1, story) }));
    execute(arm, command(arm, 'navigate', { unit: 'story-boundary', direction: 'backward', extend: false }));
    const { anchor, focus } = execute(arm, command(arm, 'navigate', { unit: 'story-boundary', direction: 'forward', extend: true })).selection!;
    const spans = reader.paragraphSpans(story);
    expect([text, anchor, focus]).toEqual([text, expect.objectContaining({ story, paraId: spans[0]!.paraId, offset: 0 }),
      expect.objectContaining({ story, paraId: spans.at(-1)!.paraId, offset: spans.at(-1)!.length })]);
  }
}, TIMEOUT);
