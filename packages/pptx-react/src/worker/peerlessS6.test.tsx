import './peerlessTestCapabilities';
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeEach, expect, mock, spyOn } from 'bun:test';
import { budgetedTest, budgetedWaitFor } from '@betteroffice/shared/office-session/testing/loadBudget';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import type { SlideDisplayList, TextBoxPrimitive } from '@betteroffice/pptx';
import type {
  PptxWorkerSession, PresentationCommandClient, PresentationCommandEnvelope, PresentationCommandEvents,
  PresentationCommandMethods,
} from '@betteroffice/pptx/worker';
import { decodeCommandDisplayList } from '@betteroffice/pptx/worker';
import { createSessionHost } from '@betteroffice/shared/office-session/host';
import { createInProcessPair } from '@betteroffice/shared/office-session/testing/inProcessTransport';
import { createSharedPresentationCommandClient } from '../../../pptx/src/session/commandClient';
import { registerPresentationCommandHandlers } from '../../../pptx/src/session/commandHost';
import * as wasm from '../../../pptx/src/wasm/loader';
import { PptxEditor } from '../PptxEditor';
import { peerlessPainterFactories, peerlessSessionOpener, peerlessViewStoreFactory } from './usePeerlessPresentation';
import * as i18n from '../i18n';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, createEvent, fireEvent, render, waitFor: waitForCondition } = await import('@testing-library/react');
const waitFor = budgetedWaitFor(waitForCondition);
const test = budgetedTest();
const restorers: (() => void)[] = [];
let client: PresentationCommandClient;
let commands: PresentationCommandEnvelope[];
let owner: PptxWorkerSession | undefined;
let paintedThroughSeq = 0;
let holdPaintCommits = false;
let heldPaintCommits: (() => void)[] = [];
let refuseResizeCommit = false;
let selectObjectReplyBarrier: Promise<void> | undefined;
let releaseSelectObjectReply: (() => void) | undefined;

function bounded<T>(promise: Promise<T>): Promise<T> {
  let timer: ReturnType<typeof setTimeout>;
  return Promise.race([promise, new Promise<never>((_, reject) => {
    timer = setTimeout(() => reject(new Error('S6 command timed out')), 5000);
  })]).finally(() => clearTimeout(timer));
}

type Table = boolean | 'empty' | 'mixed' | 'stacked' | { stored: string; shown: number };

async function deck(small = false, table: Table = false): Promise<Uint8Array> {
  const zip = new JSZip();
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const ns = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${rel}"`;
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>');
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`);
  zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/slide" Target="slides/slide1.xml"/></Relationships>`);
  zip.file('ppt/slides/slide1.xml', `<p:sld ${ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="100000" y="100000"/><a:ext cx="6000000" cy="2400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${['alpha beta', 'x', 'alpha beta'].map((text) => `<a:p><a:r><a:rPr sz="2400"><a:latin typeface="Liberation Sans"/></a:rPr><a:t>${text}</a:t></a:r></a:p>`).join('')}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
  if (table) {
    const slide = await zip.file('ppt/slides/slide1.xml')!.async('string');
    const run = (text: string) => text === 'B1' && typeof table === 'object'
      ? `<a:fld id="{11111111-1111-1111-1111-111111111111}" type="slidenum"><a:t>${table.stored}</a:t></a:fld>`
      : `<a:r><a:rPr sz="2400"><a:latin typeface="Liberation Sans"/></a:rPr><a:t>${text}</a:t></a:r>`;
    const rows = [['A1', 'B1'], ['A2', table === 'empty' ? '' : 'B2']].map((row) => `<a:tr h="857250">${row.map((text) =>
      `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="2400"><a:latin typeface="Liberation Sans"/></a:defRPr></a:pPr>${run(text)}</a:p></a:txBody><a:tcPr/></a:tc>`).join('')}</a:tr>`).join('');
    zip.file('ppt/slides/slide1.xml', slide.replace(table === 'mixed' ? /(?=<\/p:spTree>)/ : /<p:sp>.*?<\/p:sp>/,
      `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${table === 'mixed' ? 3 : 2}" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="952500" y="952500"/><a:ext cx="5715000" cy="1714500"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="2857500"/><a:gridCol w="2857500"/></a:tblGrid>${rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`));
  }
  if (typeof table === 'object') {
    const presentation = await zip.file('ppt/presentation.xml')!.async('string');
    zip.file('ppt/presentation.xml', presentation.replace('<p:presentation ', `<p:presentation firstSlideNum="${table.shown}" `));
  }
  if (table === 'stacked') {
    const slide = await zip.file('ppt/slides/slide1.xml')!.async('string');
    zip.file('ppt/slides/slide1.xml', slide.replace(/<a:bodyPr\/>/g, '<a:bodyPr vert="wordArtVert"/>')
      .replace('<a:t>B1</a:t></a:r>', '<a:t>B1</a:t></a:r><a:br/>'));
  }
  if (small) {
    const slide = await zip.file('ppt/slides/slide1.xml')!.async('string');
    zip.file('ppt/slides/slide1.xml', slide.replace('cx="6000000" cy="2400000"', 'cx="40000" cy="40000"'));
  }
  return zip.generateAsync({ type: 'uint8array' });
}

beforeEach(() => {
  commands = [];
  paintedThroughSeq = 0;
  holdPaintCommits = false;
  heldPaintCommits = [];
  refuseResizeCommit = false;
  selectObjectReplyBarrier = undefined;
  releaseSelectObjectReply = undefined;
  const createPainter = peerlessPainterFactories.frame;
  const painter = spyOn(peerlessPainterFactories, 'frame').mockImplementation((canvas, options) =>
    createPainter(canvas, { ...options, onCommit(frame, view) {
      const commit = () => {
        options?.onCommit?.(frame, view);
        paintedThroughSeq = frame.frame.coversThroughSeq;
      };
      if (holdPaintCommits) heldPaintCommits.push(commit); else commit();
    } }));
  restorers.push(() => painter.mockRestore()); owner = undefined;
  const worker = Object.getOwnPropertyDescriptor(globalThis, 'Worker');
  Object.defineProperty(globalThis, 'Worker', { configurable: true, value: class {} });
  restorers.push(() => {
    if (worker) Object.defineProperty(globalThis, 'Worker', worker);
    else Reflect.deleteProperty(globalThis, 'Worker');
  });
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation((function (this: HTMLCanvasElement) {
    return new Proxy({ canvas: this, measureText: (text: string) => ({ width: text.length * 10 }) }, {
      get(target, key) { return key in target ? Reflect.get(target, key) : () => {}; },
    }) as unknown as CanvasRenderingContext2D;
  }) as unknown as HTMLCanvasElement['getContext']);
  restorers.push(() => context.mockRestore());
  for (const [property, extent] of [['clientWidth', 1000], ['clientHeight', 580]] as const) {
    const original = Object.getOwnPropertyDescriptor(HTMLElement.prototype, property);
    Object.defineProperty(HTMLElement.prototype, property, { configurable: true,
      get(this: HTMLElement) { return this.getAttribute('role') === 'application' ? extent : 0; } });
    restorers.push(() => {
      if (original) Object.defineProperty(HTMLElement.prototype, property, original);
      else Reflect.deleteProperty(HTMLElement.prototype, property);
    });
  }
  const opener = spyOn(peerlessSessionOpener, 'open').mockImplementation((bytes, options = {}) => {
    const pair = createInProcessPair();
    const registration = registerPresentationCommandHandlers({ initWasm: async () => {
      await wasm.initWasm(await readFile(new URL('../../../pptx/src/wasm/generated/pptx_wasm_bg.wasm', import.meta.url)));
    } });
    const command = registration.handlers.command;
    const received = spyOn(registration.handlers, 'command').mockImplementation((context, envelope) => {
      commands.push(envelope);
      const result = command(context, refuseResizeCommit && envelope.kind === 'setShapeRect'
        ? { ...envelope, payload: 'target' in envelope.payload
          ? { ...envelope.payload, target: { ...envelope.payload.target, shapeId: 'removed-target' } }
          : { ...envelope.payload, shapeId: 'removed-target' } }
        : envelope);
      return envelope.kind === 'selectObject' && selectObjectReplyBarrier
        ? Promise.resolve(result).then(async (reply) => {
          await selectObjectReplyBarrier;
          return reply;
        })
        : result;
    });
    restorers.push(() => received.mockRestore());
    createSessionHost<PresentationCommandMethods, PresentationCommandEvents, null>(pair.host, {
      handlers: registration.handlers, policies: registration.policies, context: null, onDispose: registration.dispose,
    });
    const ready = bounded(readFile(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url))
      .then((font) => createSharedPresentationCommandClient(bytes, { session: 's6', incarnation: 's6-worker',
        readOnly: options.readOnly, activeSlideIndex: options.activeSlideIndex,
        fonts: [{ family: 'Liberation Sans', bytes: new Uint8Array(font).buffer }] }, pair.client))
      .then((value) => { client = value; return value; }));
    owner = { ready, failure: undefined, subscribeFailure: () => () => {},
      dispose: async () => { try { await bounded(ready.then((value) => value.dispose(), () => {})); }
        finally { registration.dispose(); pair.client.close(); } } };
    return owner;
  });
  restorers.push(() => opener.mockRestore());
});

afterEach(async () => {
  try { cleanup(); await owner?.dispose(); }
  finally { for (const restore of restorers.splice(0).reverse()) restore(); }
});
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

async function open(small = false, table: Table = false) {
  const ready = mock(() => {});
  const view = render(<PptxEditor fonts={[]} file={await bounded(deck(small, table))} onReady={ready} />);
  await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
  const canvas = view.getByTestId('pptx-slide-canvas') as HTMLCanvasElement;
  const list = decodeCommandDisplayList(client.state.frame!);
  const primitives = list.primitives.flatMap((primitive) => primitive.kind === 'table' ? primitive.primitives : [primitive]);
  const box = primitives.find((primitive) => primitive.kind === 'textBox') as TextBoxPrimitive;
  const bounds = spyOn(canvas, 'getBoundingClientRect').mockReturnValue({ x: 0, y: 0, left: 0, top: 0,
    right: list.width, bottom: list.height, width: list.width, height: list.height, toJSON: () => ({}) });
  restorers.push(() => bounds.mockRestore());
  const stage = view.getByRole('application');
  Object.defineProperties(stage, { setPointerCapture: { configurable: true, value: mock(() => {}) },
    releasePointerCapture: { configurable: true, value: mock(() => {}) } });
  const point = (x = box.x + 1, y = box.y + box.h / 2) =>
    ({ clientX: x, clientY: y, pointerId: 7, isPrimary: true, button: 0, detail: 1 });
  const select = async () => {
    act(() => { fireEvent.pointerDown(canvas, point()); fireEvent.pointerUp(stage, point()); });
    await waitFor(() => expect(client.state.selection).toMatchObject({ kind: 'object', shapeId: box.shapeId }));
    await waitFor(() => expect(view.getAllByTestId(/pptx-resize-/)).toHaveLength(8));
  };
  return { view, stage, canvas, box, point, select, list };
}

test('text editing keeps resize handles active', async () => {
  const { view, stage, canvas, box, point, select } = await open();
  await select();
  const line = box.lines[0]!;
  const stop = line.caretStops.find((stop) => stop.position === 2)!;
  act(() => { fireEvent.pointerDown(canvas, point(stop.x, line.y + line.height / 2));
    fireEvent.pointerUp(stage, point(stop.x, line.y + line.height / 2)); });
  await waitFor(() => expect(client.state.selection).toMatchObject({ storyId: box.storyId, focus: 2 }));
  expect(client.state.selection?.kind).not.toBe('object');
  const handle = await waitFor(() => view.getByTestId('pptx-resize-e'));
  const edge = point(box.x + box.w, box.y + box.h / 2);
  act(() => { fireEvent.pointerDown(handle, edge); });
  await waitFor(() => expect(client.state.selection).toMatchObject({ kind: 'object', shapeId: box.shapeId }));
  act(() => {
    fireEvent.pointerMove(stage, { ...edge, clientX: edge.clientX + 10, buttons: 1 });
    fireEvent.pointerUp(stage, { ...edge, clientX: edge.clientX + 30 });
  });
  await waitFor(() => expect(commands.filter((command) => command.kind === 'setShapeRect')).toHaveLength(1));
  await bounded(client.flush());
  expect(client.state.selection).toMatchObject({ kind: 'object', shapeId: box.shapeId });
});

test('text composition hides resize handles and retains input focus', async () => {
  const { view, stage, canvas, box, point } = await open();
  const line = box.lines[0]!;
  const stop = line.caretStops.find((stop) => stop.position === 2)!;
  const at = point(stop.x, line.y + line.height / 2);
  act(() => { fireEvent.pointerDown(canvas, at); fireEvent.pointerUp(stage, at); });
  await waitFor(() => expect(client.state.selection).toMatchObject({ storyId: box.storyId, focus: 2 }));
  const handle = await waitFor(() => view.getByTestId('pptx-resize-e'));
  const input = view.getByRole('textbox', { name: 'Slide text' });
  const edge = point(box.x + box.w, box.y + box.h / 2);
  const since = commands.length;
  let defaultAllowed = true;
  act(() => {
    fireEvent.compositionStart(input);
    fireEvent(input, Object.assign(new Event('compositionupdate', { bubbles: true }), { data: '漢' }));
    defaultAllowed = fireEvent.pointerDown(handle, edge);
    fireEvent.pointerUp(stage, { ...edge, clientX: edge.clientX + 30 });
  });
  await waitFor(() => expect(view.queryAllByTestId(/pptx-resize-/)).toHaveLength(0));
  expect(defaultAllowed).toBe(false);
  expect(document.activeElement).toBe(input);
  act(() => { fireEvent(input, Object.assign(new Event('compositionend', { bubbles: true }), { data: '漢' })); });
  await waitFor(() => expect(commands.slice(since).map((command) => command.kind))
    .toEqual(['compositionStart', 'compositionCommit', 'compositionEnd']));
  await bounded(client.flush());
  await waitFor(() => expect(view.queryAllByTestId(/pptx-resize-/)).toHaveLength(8));
});

for (const kind of ['shape', 'text']) test(`empty_slide_space_clears_${kind}_selection`, async () => {
  const { view, stage, canvas, box, point, select, list } = await open();
  await select();
  if (kind === 'text') {
    const line = box.lines[0]!;
    const stop = line.caretStops.find((stop) => stop.position === 2)!;
    const textPoint = point(stop.x, line.y + line.height / 2);
    act(() => { fireEvent.pointerDown(canvas, textPoint); fireEvent.pointerUp(stage, textPoint); });
    await waitFor(() => expect(client.state.selection).toMatchObject({ storyId: box.storyId, focus: 2 }));
  }
  const since = commands.length;
  const blank = point(list.width - 10, list.height - 10);
  act(() => { fireEvent.pointerDown(canvas, blank); fireEvent.pointerUp(stage, blank); });
  await waitFor(() => expect(client.state.selection).toBeNull());
  expect(commands.slice(since)).toMatchObject([{ kind: 'setSelection', payload: { selection: null } }]);
  await waitFor(() => {
    expect(view.queryByTestId('pptx-shape-selection')).toBeNull();
    expect(view.queryAllByTestId(/pptx-resize-/)).toHaveLength(0);
    expect(view.queryByTestId('pptx-text-edit-outline')).toBeNull();
  });
});

test('outside_slide_and_non_primary_presses_keep_selection', async () => {
  const { stage, point, select, list } = await open();
  await select();
  const selected = client.state.selection;
  const since = commands.length;
  const blank = point(list.width - 10, list.height - 10);
  for (const press of [point(-10, -10), point(list.width + 10, list.height + 10),
    { ...blank, button: 2 }, { ...blank, isPrimary: false }]) {
    act(() => { fireEvent.pointerDown(stage, press); fireEvent.pointerUp(stage, press); });
  }
  await bounded(client.flush());
  expect(client.state.selection).toEqual(selected);
  expect(commands.slice(since)).toEqual([]);
});

test('drag_release', async () => {
  const { view, stage, canvas, point, select, list } = await open();
  await select();
  const version = client.state.version;
  const before = client.state.selection;
  act(() => { fireEvent.pointerDown(canvas, point());
    fireEvent.pointerMove(stage, { ...point(point().clientX + 10), buttons: 1 }); });
  expect(client.state.version).toBe(version);
  expect(commands.filter((command) => command.kind === 'moveShape' || command.kind === 'setShapeRect')).toHaveLength(0);
  act(() => { fireEvent.pointerUp(stage, point(point().clientX + 30, point().clientY + 20)); });
  await waitFor(() => expect(commands.filter((command) => command.kind === 'moveShape')).toHaveLength(1));
  await bounded(client.flush());
  const selected = client.state.selection;
  expect(selected).toMatchObject({ kind: 'object', rect: {
    x: 100000 + Math.round(30 * 9144000 / list.width),
    y: 100000 + Math.round(20 * 5143500 / list.height),
  } });
  const moved = selected;
  await bounded(client.dispatch({ kind: 'undo', payload: { inputTime: 1, undoGroup: 'undo' } }));
  const restored = decodeCommandDisplayList(client.state.frame!).primitives.find((primitive) => primitive.kind === 'textBox')!;
  expect(restored.x).toBeCloseTo(100000 * list.width / 9144000, 3);
  expect(restored.y).toBeCloseTo(100000 * list.height / 5143500, 3);
  expect(client.state.editState.canUndo).toBe(false);
  await bounded(client.dispatch({ kind: 'redo', payload: { inputTime: 2, undoGroup: 'redo' } }));
  expect(client.state.version).not.toBe(version);
  expect(before).not.toEqual(moved);
  await waitFor(() => expect(paintedThroughSeq).toBe(client.state.throughSeq));
  act(() => { fireEvent.pointerDown(canvas, point(point().clientX + 30, point().clientY + 20));
    fireEvent.pointerUp(stage, point(point().clientX + 30, point().clientY + 20)); });
  const handle = await waitFor(() => view.getByTestId('pptx-resize-e'));
  act(() => { fireEvent.pointerDown(handle, point());
    fireEvent.pointerMove(stage, { ...point(point().clientX + 10), buttons: 1 });
    fireEvent.pointerUp(stage, point(point().clientX + 30)); });
  await waitFor(() => expect(commands.filter((command) => command.kind === 'setShapeRect')).toHaveLength(1));
  await bounded(client.flush());
  expect(client.state.selection).toMatchObject({ kind: 'object', rect: {
    x: 100000 + Math.round(30 * 9144000 / list.width),
    width: 6000000 + Math.round(30 * 9144000 / list.width), height: 2400000,
  } });
});

test('resize_minimum', async () => {
  const { view, stage, point, select, box } = await open();
  await select();
  const handle = view.getByTestId('pptx-resize-nw');
  act(() => { fireEvent.pointerDown(handle, point(box.x, box.y));
    fireEvent.pointerMove(stage, { ...point(box.x + box.w + 100, box.y + box.h + 100), buttons: 1 });
    fireEvent.pointerUp(stage, point(box.x + box.w + 200, box.y + box.h + 200)); });
  await waitFor(() => expect(commands.filter((command) => command.kind === 'setShapeRect')).toHaveLength(1));
  await bounded(client.flush());
  expect(client.state.selection).toMatchObject({ kind: 'object',
    rect: { x: 6100000 - 76200, y: 2500000 - 76200, width: 76200, height: 76200 } });
  await bounded(client.dispatch({ kind: 'undo', payload: { inputTime: 1, undoGroup: 'undo' } }));
  expect(client.state.editState.canUndo).toBe(false);
});

test('text_resize_previews_reflow_before_one_release_commit', async () => {
  const { view, stage, point, select, box } = await open();
  await select();
  const original = client.previewShapeRect.bind(client);
  let preview: SlideDisplayList | undefined;
  const previews = spyOn(client, 'previewShapeRect').mockImplementation(async (...args) => {
    preview = await original(...args);
    return preview;
  });
  restorers.push(() => previews.mockRestore());
  const handle = view.getByTestId('pptx-resize-e');
  const narrow = point(box.x + 45);
  act(() => {
    fireEvent.pointerDown(handle, point(box.x + box.w));
    fireEvent.pointerMove(stage, { ...narrow, buttons: 1 });
  });
  await waitFor(() => expect(previews).toHaveBeenCalled());
  await waitFor(() => expect(preview).toBeDefined());
  const previewText = preview!.primitives.find((primitive) => primitive.kind === 'textBox') as TextBoxPrimitive;
  expect(previewText.lines.length).toBeGreaterThan(box.lines.length);
  expect(commands.filter((command) => command.kind === 'setShapeRect')).toHaveLength(0);
  act(() => { fireEvent.pointerUp(stage, narrow); });
  await waitFor(() => expect(commands.filter((command) => command.kind === 'setShapeRect')).toHaveLength(1));
  await bounded(client.flush());
  expect(commands.filter((command) => command.kind === 'setShapeRect')).toHaveLength(1);
});

test('text_resize_preview_stays_visible_until_the_committed_frame_is_painted', async () => {
  const { view, stage, point, select, box } = await open();
  await select();
  const handle = view.getByTestId('pptx-resize-e');
  const narrow = point(box.x + 45);
  act(() => {
    fireEvent.pointerDown(handle, point(box.x + box.w));
    fireEvent.pointerMove(stage, { ...narrow, buttons: 1 });
  });
  await waitFor(() => expect(view.getByTestId('pptx-shape-resize-preview')).toBeDefined());
  holdPaintCommits = true;
  act(() => { fireEvent.pointerUp(stage, narrow); });
  await waitFor(() => expect(commands.filter((command) => command.kind === 'setShapeRect')).toHaveLength(1));
  await bounded(client.flush());
  expect(heldPaintCommits).toHaveLength(1);
  expect(paintedThroughSeq).toBeLessThan(client.state.throughSeq);
  expect(view.getByTestId('pptx-shape-resize-preview')).toBeDefined();
  act(() => {
    holdPaintCommits = false;
    for (const commit of heldPaintCommits.splice(0)) commit();
  });
  await waitFor(() => expect(paintedThroughSeq).toBe(client.state.throughSeq));
  await waitFor(() => expect(view.queryByTestId('pptx-shape-resize-preview')).toBeNull());
});

test('text_resize_preview_clears_when_the_committed_frame_rolls_back', async () => {
  const factory = spyOn(peerlessViewStoreFactory, 'create');
  restorers.push(() => factory.mockRestore());
  const { view, stage, point, select, box } = await open();
  await select();
  const narrow = point(box.x + 45);
  act(() => {
    fireEvent.pointerDown(view.getByTestId('pptx-resize-e'), point(box.x + box.w));
    fireEvent.pointerMove(stage, { ...narrow, buttons: 1 });
  });
  await waitFor(() => expect((view.getByTestId('pptx-shape-resize-preview') as HTMLCanvasElement).width).toBeGreaterThan(0));
  const painter = spyOn(factory.mock.calls[0]![1], 'paintFrame').mockImplementation(() => { throw new Error('Paint failed'); });
  restorers.push(() => painter.mockRestore());
  await act(async () => {
    fireEvent.pointerUp(stage, narrow);
    await bounded(client.flush());
  });
  expect(painter).toHaveBeenCalled();
  expect(commands.filter((command) => command.kind === 'setShapeRect')).toHaveLength(1);
  expect(paintedThroughSeq).toBeLessThan(client.state.throughSeq);
  expect(view.queryByTestId('pptx-shape-resize-preview')).toBeNull();
});

test('text_resize_preview_clears_when_the_commit_is_refused', async () => {
  const { view, stage, point, select, box } = await open();
  await select();
  const handle = view.getByTestId('pptx-resize-e');
  const narrow = point(box.x + 45);
  act(() => {
    fireEvent.pointerDown(handle, point(box.x + box.w));
    fireEvent.pointerMove(stage, { ...narrow, buttons: 1 });
  });
  await waitFor(() => expect(view.getByTestId('pptx-shape-resize-preview')).toBeDefined());
  refuseResizeCommit = true;
  act(() => { fireEvent.pointerUp(stage, narrow); });
  await waitFor(() => expect(commands.filter((command) => command.kind === 'setShapeRect')).toHaveLength(1));
  await waitFor(() => expect(view.queryByTestId('pptx-shape-resize-preview')).toBeNull());
});

test('cancel_gesture', async () => {
  const { stage, canvas, point, select, view } = await open();
  await select();
  const version = client.state.version;
  for (const target of [canvas, view.getByTestId('pptx-resize-se')]) {
    act(() => { fireEvent.pointerDown(target, point());
      fireEvent.pointerMove(stage, { ...point(point().clientX + 40), buttons: 1 }); });
    if (target !== canvas) expect(view.getByTestId('pptx-shape-resize-preview')).toBeDefined();
    act(() => {
      fireEvent.keyDown(stage, { key: 'Escape' });
      fireEvent.pointerUp(stage, point(point().clientX + 50)); });
    expect(view.queryByTestId('pptx-shape-resize-preview')).toBeNull();
    act(() => { fireEvent.pointerDown(target, point());
      fireEvent.pointerMove(stage, { ...point(point().clientX + 40), buttons: 1 });
      fireEvent.pointerCancel(stage, point());
      fireEvent.pointerUp(stage, point(point().clientX + 50)); });
    expect(view.queryByTestId('pptx-shape-resize-preview')).toBeNull();
  }
  await bounded(client.flush());
  expect(client.state.version).toBe(version);
  expect(commands.filter((command) => command.kind === 'moveShape' || command.kind === 'setShapeRect')).toHaveLength(0);
});

test('stale_target', async () => {
  const { select } = await open();
  await select();
  const selected = client.state.selection!;
  const frame = client.state.frame!;
  const version = client.state.version;
  const ack = await bounded(client.dispatch({ kind: 'setShapeRect', payload: {
    inputTime: 1, undoGroup: 'stale', frame,
    target: { slideId: selected.slideId, shapeId: 'removed-target', token: 'replaced' },
    rect: { x: 0, y: 0, width: 76200, height: 76200 },
  } }));
  expect(ack.outcomes[0]).toMatchObject({ status: 'refused', reason: 'bad-target', committed: false });
  expect(client.state.version).toBe(version);
  expect(client.state.selection).toEqual(selected);
});

test('small_shape_handle_click_and_jitter_send_no_transform', async () => {
  const { view, stage, point, select } = await open(true);
  await select();
  const version = client.state.version;
  const before = client.state.selection;
  for (const offsets of [[0], [2], [10, 0]]) {
    await act(async () => {
      fireEvent.pointerDown(view.getByTestId('pptx-resize-se'), point());
      for (const offset of offsets) fireEvent.pointerMove(stage, point(point().clientX + offset));
      fireEvent.pointerUp(stage, point(point().clientX + offsets[offsets.length - 1]!));
    });
  }
  await bounded(client.flush());
  expect(commands.filter((command) => command.kind === 'setShapeRect')).toHaveLength(0);
  expect(client.state.version).toBe(version);
  expect(client.state.selection).toEqual(before);
  expect(client.state.editState.canUndo).toBe(false);
});

test('blur_and_lost_capture_cancel_shape_gestures', async () => {
  const { view, stage, canvas, point, select } = await open();
  await select();
  for (const target of [canvas, view.getByTestId('pptx-resize-se')]) {
    for (const deferred of [false]) {
      await act(async () => {
        fireEvent.pointerDown(target, point());
        fireEvent.pointerMove(stage, point(point().clientX + 40));
        if (deferred) fireEvent.pointerUp(stage, point(point().clientX + 50));
        fireEvent.blur(window);
        fireEvent.pointerUp(stage, point(point().clientX + 50));
      });
    }
    await act(async () => {
      fireEvent.pointerDown(target, point());
      fireEvent.pointerMove(stage, point(point().clientX + 40));
      fireEvent.lostPointerCapture(stage, point());
      fireEvent.pointerUp(stage, point(point().clientX + 50));
    });
  }
  await bounded(client.flush());
  expect(commands.filter((command) => command.kind === 'moveShape' || command.kind === 'setShapeRect')).toHaveLength(0);
  expect(client.state.editState.canUndo).toBe(false);
});

test('peerless_interaction_layers_disable_touch_panning', async () => {
  const { stage, canvas } = await open();
  expect(canvas.style.touchAction).toBe('none');
  expect(stage.style.touchAction).toBe('none');
});

test('drag_burst_does_not_render_slide_strip', async () => {
  let stripRenders = 0;
  const original = i18n.useTranslation;
  const translation = spyOn(i18n, 'useTranslation').mockImplementation(() => {
    const value = original();
    return { ...value, t: (...args: Parameters<typeof value.t>) => {
      if (args[0] === 'slides.panelLabel') stripRenders += 1;
      return value.t(...args);
    } };
  });
  restorers.push(() => translation.mockRestore());
  const { view, stage, point, select } = await open();
  await select();
  await act(async () => { fireEvent.pointerDown(view.getByTestId('pptx-resize-se'), point()); });
  const before = stripRenders;
  const outline = view.getByTestId('pptx-shape-selection');
  const width = outline.style.width;
  for (let offset = 10; offset <= 60; offset += 10) {
    act(() => { fireEvent.pointerMove(stage, point(point().clientX + offset)); });
  }
  expect(outline.style.width).not.toBe(width);
  expect(outline.style.transform).toBe('');
  expect(stripRenders).toBe(before);
  act(() => { fireEvent.pointerCancel(stage, point()); });
});

test('resize_handles_have_accessible_names_and_roles', async () => {
  const { view, select } = await open();
  await select();
  for (const handle of view.getAllByTestId(/pptx-resize-/)) {
    expect(handle.getAttribute('role')).toBe('img');
    expect(handle.getAttribute('aria-label')).toMatch(/^Resize /);
  }
  expect(new Set(view.getAllByTestId(/pptx-resize-/).map((handle) => handle.getAttribute('aria-label'))).size).toBe(8);
});

test('repeated_shape_click_uses_eight_pixel_drag_threshold', async () => {
  const { stage, canvas, point, select } = await open();
  await select();
  const pointer = (kind: 'pointerDown' | 'pointerMove' | 'pointerUp', target: HTMLElement,
    offset: number, time: number) => {
    const event = createEvent[kind](target, point(point().clientX, point().clientY + offset));
    Object.defineProperty(event, 'timeStamp', { value: time });
    fireEvent(target, event);
  };
  await act(async () => {
    pointer('pointerDown', canvas, 0, 10000);
    pointer('pointerUp', stage, 0, 10001);
  });
  await bounded(client.flush());
  await act(async () => {
    pointer('pointerDown', canvas, 0, 10100);
    pointer('pointerMove', stage, 6, 10101);
    pointer('pointerUp', stage, 6, 10102);
  });
  await bounded(client.flush());
  expect(commands.filter((command) => command.kind === 'moveShape')).toHaveLength(0);
  await act(async () => {
    pointer('pointerDown', canvas, 6, 10200);
    pointer('pointerUp', stage, 14, 10201);
  });
  await waitFor(() => expect(commands.filter((command) => command.kind === 'moveShape')).toHaveLength(1));
  await bounded(client.flush());
});

test('released_shape_drag_precedes_immediate_text_click_and_typing', async () => {
  const { stage, canvas, box, point, list, view } = await open();
  const stop = box.lines[0]!.caretStops.find((stop) => stop.position === 2)!;
  const textPoint = point(stop.x, box.lines[0]!.y + box.lines[0]!.height / 2);
  const input = view.getByRole('textbox', { name: 'Slide text' });
  act(() => {
    fireEvent.pointerDown(canvas, point());
    fireEvent.pointerMove(stage, { ...point(point().clientX + 30), buttons: 1 });
    fireEvent.pointerUp(stage, point(point().clientX + 30));
    fireEvent.pointerDown(canvas, textPoint);
    fireEvent.pointerUp(stage, textPoint);
    input.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: '!',
      bubbles: true, cancelable: true }));
  });
  await bounded(client.flush());
  expect(commands.map((command) => command.kind)).toEqual(['selectObject', 'moveShape', 'selectAtPoint', 'insertText']);
  const saved = (await client.read()).result;
  expect(saved.ok).toBe(true);
  if (!saved.ok) throw new Error(saved.failure.message);
  expect(saved.stories[0]!.text).toBe('al!pha beta\nx\nalpha beta');
  expect(saved.slides[0]!.shapes[0]!.x).toBe(100000 + Math.round(30 * 9144000 / list.width));
});

test('released text-edit resize precedes immediate text click and typing while selection is delayed', async () => {
  const { stage, canvas, box, point, list, view } = await open();
  const line = box.lines[0]!;
  const stop = line.caretStops.find((stop) => stop.position === 2)!;
  const textPoint = point(stop.x, line.y + line.height / 2);
  act(() => { fireEvent.pointerDown(canvas, textPoint); fireEvent.pointerUp(stage, textPoint); });
  await waitFor(() => expect(client.state.selection).toMatchObject({ storyId: box.storyId, focus: 2 }));
  const handle = await waitFor(() => view.getByTestId('pptx-resize-e'));
  selectObjectReplyBarrier = new Promise<void>((resolve) => { releaseSelectObjectReply = resolve; });
  const since = commands.length;
  const edge = point(box.x + box.w, box.y + box.h / 2);
  const input = view.getByRole('textbox', { name: 'Slide text' });
  act(() => {
    fireEvent.pointerDown(handle, edge);
    fireEvent.pointerMove(stage, { ...edge, clientX: edge.clientX + 10, buttons: 1 });
    fireEvent.pointerUp(stage, { ...edge, clientX: edge.clientX + 30 });
    fireEvent.pointerDown(canvas, textPoint);
    fireEvent.pointerUp(stage, textPoint);
    input.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: '!',
      bubbles: true, cancelable: true }));
  });
  await waitFor(() => expect(commands.slice(since).map((command) => command.kind)).toEqual(['selectObject']));
  await act(async () => { releaseSelectObjectReply!(); });
  await bounded(client.flush());
  const ordered = commands.slice(since);
  expect(ordered.map((command) => command.kind)).toEqual(['selectObject', 'setShapeRect', 'selectAtPoint', 'insertText']);
  expect(ordered.filter((command) => command.kind === 'setShapeRect')).toHaveLength(1);
  const saved = (await client.read()).result;
  expect(saved.ok).toBe(true);
  if (!saved.ok) throw new Error(saved.failure.message);
  expect(saved.stories[0]!.text).toBe('al!pha beta\nx\nalpha beta');
  expect(saved.slides[0]!.shapes[0]!.width).toBe(6000000 + Math.round(30 * 9144000 / list.width));
});

test('table cell text selection does not report resize capability', async () => {
  const { stage, canvas, point, box } = await open(false, true);
  const line = box.lines[0]!;
  const stop = line.caretStops.find((stop) => stop.position === 1)!;
  const at = point(stop.x, line.y + line.height / 2);
  act(() => { fireEvent.pointerDown(canvas, at); fireEvent.pointerUp(stage, at); });
  await bounded(client.flush());
  expect(client.state.selection).toMatchObject({ shapeId: box.shapeId, storyId: box.storyId, focus: 1, canResize: false });
});

for (const cellIndex of [0, 1, 2, 3]) {
  test(`table cell ${cellIndex} accepts a click at the caret and saves only its story`, async () => {
    const { view, stage, canvas, point, list } = await open(false, true);
    const table = list.primitives.find((primitive) => primitive.kind === 'table')!;
    if (table.kind !== 'table') throw new Error('Expected table');
    const cells = table.primitives.filter((primitive): primitive is TextBoxPrimitive => primitive.kind === 'textBox');
    const cell = cells[cellIndex]!;
    const line = cell.lines[0]!;
    const stop = line.caretStops.find((stop) => stop.position === 1)!;
    const at = point(stop.x, line.y + line.height / 2);
    act(() => { fireEvent.pointerDown(canvas, at); fireEvent.pointerUp(stage, at); });
    await bounded(client.flush());
    expect(client.state.selection).toMatchObject({ shapeId: cell.shapeId, storyId: cell.storyId, anchor: 1, focus: 1 });
    const input = view.getByRole('textbox', { name: 'Slide text' });
    expect(document.activeElement).toBe(input);
    act(() => { input.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: '!',
      bubbles: true, cancelable: true })); });
    await bounded(client.flush());
    const zip = await JSZip.loadAsync(await client.save());
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
    const texts = [...xml.matchAll(/<a:tc>(.*?)<\/a:tc>/gs)].map((match) =>
      [...match[1]!.matchAll(/<a:t>(.*?)<\/a:t>/gs)].map((text) => text[1]).join(''));
    expect(texts).toEqual(['A1', 'B1', 'A2', 'B2'].map((text, index) =>
      index === cellIndex ? `${text[0]}!${text[1]}` : text));
  });
}

for (const empty of [true, false]) {
  test(`table ${empty ? 'empty cell' : 'cell padding'} click places the caret and saves only its story`, async () => {
    const { view, stage, canvas, point, list } = await open(false, empty ? 'empty' : true);
    const table = list.primitives.find((primitive) => primitive.kind === 'table')!;
    if (table.kind !== 'table') throw new Error('Expected table');
    const cells = table.primitives.filter((primitive): primitive is TextBoxPrimitive => primitive.kind === 'textBox');
    const cell = cells[empty ? 3 : 0]!;
    const line = cell.lines[0]!;
    const position = empty ? 0 : 1;
    const stop = line.caretStops.find((stop) => stop.position === position)!;
    const y = cell.y + cell.h - 12;
    expect(y).toBeGreaterThan(line.y + line.height);
    const at = point(stop.x, y);
    act(() => { fireEvent.pointerDown(canvas, at); fireEvent.pointerUp(stage, at); });
    await bounded(client.flush());
    expect(client.state.selection?.kind).not.toBe('object');
    expect(client.state.selection).toMatchObject({ shapeId: cell.shapeId, storyId: cell.storyId,
      anchor: position, focus: position });
    const input = view.getByRole('textbox', { name: 'Slide text' });
    expect(document.activeElement).toBe(input);
    act(() => { input.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: '!',
      bubbles: true, cancelable: true })); });
    await bounded(client.flush());
    const zip = await JSZip.loadAsync(await client.save());
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
    const texts = [...xml.matchAll(/<a:tc>(.*?)<\/a:tc>/gs)].map((match) =>
      [...match[1]!.matchAll(/<a:t>(.*?)<\/a:t>/gs)].map((text) => text[1]).join(''));
    expect(texts).toEqual(empty ? ['A1', 'B1', 'A2', '!'] : ['A!1', 'B1', 'A2', 'B2']);
  });
}

test('table frame border selects the table before a cell click inserts a paragraph', async () => {
  const { view, stage, canvas, box, point, select } = await open(false, true);
  await select();
  const line = box.lines[0]!;
  const stop = line.caretStops.find((stop) => stop.position === 2)!;
  const at = point(stop.x, line.y + line.height / 2);
  act(() => { fireEvent.pointerDown(canvas, at); fireEvent.pointerUp(stage, at); });
  await bounded(client.flush());
  expect(client.state.selection).toMatchObject({ shapeId: box.shapeId, storyId: box.storyId, focus: 2 });
  expect(view.queryByTestId('pptx-resize-nw')).toBeNull();
  const input = view.getByRole('textbox', { name: 'Slide text' });
  act(() => { input.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertParagraph',
    bubbles: true, cancelable: true })); });
  await bounded(client.flush());
  expect(client.state.selection).toMatchObject({ storyId: box.storyId, focus: 3 });
  const zip = await JSZip.loadAsync(await client.save());
  const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
  const paragraphs = [...xml.matchAll(/<a:tc>(.*?)<\/a:tc>/gs)].map((match) =>
    [...match[1]!.matchAll(/<a:p(?:\s[^>]*)?>(.*?)<\/a:p>|<a:p\s*\/>/gs)].map((paragraph) =>
      [...(paragraph[1] ?? '').matchAll(/<a:t>(.*?)<\/a:t>/gs)].map((text) => text[1]).join('')));
  expect(paragraphs).toEqual([['A1', ''], ['B1'], ['A2'], ['B2']]);
});

test('Tab and Shift+Tab move between table cells and stay in the last cell', async () => {
  const { view, stage, canvas, point, list } = await open(false, true);
  const table = list.primitives.find((primitive) => primitive.kind === 'table')!;
  if (table.kind !== 'table') throw new Error('Expected table');
  const cells = table.primitives.filter((primitive): primitive is TextBoxPrimitive => primitive.kind === 'textBox');
  const line = cells[0]!.lines[0]!;
  const at = point(line.caretStops[1]!.x, line.y + line.height / 2);
  act(() => { fireEvent.pointerDown(canvas, at); fireEvent.pointerUp(stage, at); });
  await bounded(client.flush());
  const input = view.getByRole('textbox', { name: 'Slide text' });
  const press = async (shiftKey: boolean) => {
    let handled = false;
    act(() => { handled = !fireEvent.keyDown(input, { key: 'Tab', shiftKey }); });
    await bounded(client.flush());
    return handled;
  };
  for (const [shiftKey, cell] of [[false, 1], [false, 2], [true, 1], [false, 2], [false, 3], [false, 3]] as const) {
    expect(await press(shiftKey)).toBe(true);
    expect(client.state.selection).toMatchObject({ shapeId: cells[cell]!.shapeId, storyId: cells[cell]!.storyId,
      anchor: 0, focus: 2 });
  }
  act(() => { input.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: 'x',
    bubbles: true, cancelable: true })); });
  await bounded(client.flush());
  const zip = await JSZip.loadAsync(await client.save());
  const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
  expect([...xml.matchAll(/<a:tc>(.*?)<\/a:tc>/gs)].map((match) =>
    [...match[1]!.matchAll(/<a:t>(.*?)<\/a:t>/gs)].map((text) => text[1]).join(''))).toEqual(['A1', 'B1', 'A2', 'x']);
});

for (const quick of [false, true]) {
  for (const shiftKey of [false, true]) {
    const number = quick && shiftKey ? { stored: '10', shown: 9 } : { stored: '9', shown: 10 };
    test(`${quick ? 'quick' : 'settled'} ${shiftKey ? 'Shift+Tab' : 'Tab'} replaces the whole slide number in one undo`, async () => {
      const { view, stage, canvas, point, list } = await open(false, number);
      const table = list.primitives.find((primitive) => primitive.kind === 'table');
      if (table?.kind !== 'table') throw new Error('Expected table');
      const cells = table.primitives.filter((primitive): primitive is TextBoxPrimitive => primitive.kind === 'textBox');
      expect(cells[1]!.lines[0]!.runs.map((run) => run.text).join('')).toBe(String(number.shown));
      const line = cells[shiftKey ? 2 : 0]!.lines[0]!;
      const at = point(line.caretStops[1]!.x, line.y + line.height / 2);
      const input = view.getByRole('textbox', { name: 'Slide text' });
      act(() => { fireEvent.pointerDown(canvas, at); fireEvent.pointerUp(stage, at); });
      if (!quick) await bounded(client.flush());
      act(() => { expect(fireEvent.keyDown(input, { key: 'Tab', shiftKey })).toBe(false); });
      if (!quick) await waitFor(() => expect(commands.some((command) => command.kind === 'moveSelection')).toBe(true));
      act(() => { input.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: 'x',
        bubbles: true, cancelable: true })); });
      await bounded(client.flush());
      expect(commands.find((command) => command.kind === 'moveSelection')).toMatchObject({
        payload: { motion: shiftKey ? 'previousCell' : 'nextCell', at: { source: quick ? 'afterSeq' : 'confirmed' } },
      });
      const texts = async () => {
        const { result } = await client.read();
        if (!result.ok) throw new Error(result.failure.message);
        return result.stories.map((story) => story.text);
      };
      expect(await texts()).toEqual(['A1', 'x', 'A2', 'B2']);
      await bounded(client.dispatch({ kind: 'undo', payload: { inputTime: 1, undoGroup: 'undo' } }));
      expect(await texts()).toEqual(['A1', number.stored, 'A2', 'B2']);
    });
  }
}

test('a key behind a settled Tab into a longer slide number is not moved afterwards', async () => {
  const { view, stage, canvas, point, list } = await open(false, { stored: '9', shown: 10 });
  const table = list.primitives.find((primitive) => primitive.kind === 'table');
  if (table?.kind !== 'table') throw new Error('Expected table');
  const cells = table.primitives.filter((primitive): primitive is TextBoxPrimitive => primitive.kind === 'textBox');
  const line = cells[0]!.lines[0]!;
  const at = point(line.caretStops[1]!.x, line.y + line.height / 2);
  const input = view.getByRole('textbox', { name: 'Slide text' });
  act(() => { fireEvent.pointerDown(canvas, at); fireEvent.pointerUp(stage, at); });
  await bounded(client.flush());
  act(() => { fireEvent.keyDown(input, { key: 'Tab' }); fireEvent.keyDown(input, { key: 'Home' }); });
  await bounded(client.flush());
  expect(client.state.selection).toMatchObject({ storyId: cells[1]!.storyId, anchor: 0, focus: 0 });
  expect(commands.some((command) => command.kind === 'moveSelection')).toBe(false);
});

test('Tab outside a table cell is left to the browser', async () => {
  const { view, stage, canvas, box, point } = await open();
  const line = box.lines[0]!;
  const at = point(line.caretStops[1]!.x, line.y + line.height / 2);
  act(() => { fireEvent.pointerDown(canvas, at); fireEvent.pointerUp(stage, at); });
  await bounded(client.flush());
  expect(client.state.selection).toMatchObject({ storyId: box.storyId });
  const input = view.getByRole('textbox', { name: 'Slide text' });
  expect(fireEvent.keyDown(input, { key: 'Tab' })).toBe(true);
});

for (const shiftKey of [false, true]) {
  test(`quick ${shiftKey ? 'Shift+Tab' : 'Tab'} follows a pending click from ordinary text into a cell`, async () => {
    const { view, stage, canvas, box, point, list } = await open(false, 'mixed');
    const line = box.lines[0]!;
    const at = point(line.caretStops[1]!.x, line.y + line.height / 2);
    act(() => { fireEvent.pointerDown(canvas, at); fireEvent.pointerUp(stage, at); });
    await bounded(client.flush());
    expect(client.state.selection).toMatchObject({ storyId: box.storyId });
    const table = list.primitives.find((primitive) => primitive.kind === 'table')!;
    if (table.kind !== 'table') throw new Error('Expected table');
    const cells = table.primitives.filter((primitive): primitive is TextBoxPrimitive => primitive.kind === 'textBox');
    const target = cells[shiftKey ? 1 : 0]!;
    const cellLine = target.lines[0]!;
    const cellPoint = point(cellLine.caretStops[1]!.x, cellLine.y + cellLine.height / 2);
    const input = view.getByRole('textbox', { name: 'Slide text' });
    let handled = false;
    act(() => {
      fireEvent.pointerDown(canvas, cellPoint);
      fireEvent.pointerUp(stage, cellPoint);
      expect(client.state.selection).toMatchObject({ storyId: box.storyId });
      handled = !fireEvent.keyDown(input, { key: 'Tab', shiftKey });
      input.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: '!',
        bubbles: true, cancelable: true }));
    });
    await bounded(client.flush());
    expect(handled).toBe(true);
    expect(document.activeElement).toBe(input);
    expect(client.state.selection).toMatchObject({ storyId: cells[shiftKey ? 0 : 1]!.storyId, focus: 1 });
    const zip = await JSZip.loadAsync(await client.save());
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
    expect([...xml.matchAll(/<a:tc>(.*?)<\/a:tc>/gs)].map((match) =>
      [...match[1]!.matchAll(/<a:t>(.*?)<\/a:t>/gs)].map((text) => text[1]).join('')))
      .toEqual(shiftKey ? ['!', 'B1', 'A2', 'B2'] : ['A1', '!', 'A2', 'B2']);
  });
}

test('Tab replaces a stacked cell including its trailing break', async () => {
  const { view, stage, canvas, point, list } = await open(false, 'stacked');
  const table = list.primitives.find((primitive) => primitive.kind === 'table')!;
  if (table.kind !== 'table') throw new Error('Expected table');
  const cells = table.primitives.filter((primitive): primitive is TextBoxPrimitive => primitive.kind === 'textBox');
  const line = cells[0]!.lines[0]!;
  const at = point(line.caretStops[1]!.x, line.y + line.height / 2);
  act(() => { fireEvent.pointerDown(canvas, at); fireEvent.pointerUp(stage, at); });
  await bounded(client.flush());
  const input = view.getByRole('textbox', { name: 'Slide text' });
  act(() => { fireEvent.keyDown(input, { key: 'Tab' }); });
  await bounded(client.flush());
  expect(client.state.selection).toMatchObject({ storyId: cells[1]!.storyId, anchor: 0, focus: 3 });
  act(() => { input.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: 'x',
    bubbles: true, cancelable: true })); });
  await bounded(client.flush());
  const saved = (await client.read()).result;
  if (!saved.ok) throw new Error(saved.failure.message);
  expect(saved.stories.find((story) => story.storyId === cells[1]!.storyId)?.text).toBe('x');
});

test('quick Tab after clicking out of a table is left to the browser', async () => {
  const { view, stage, canvas, box, point, list } = await open(false, 'mixed');
  const table = list.primitives.find((primitive) => primitive.kind === 'table')!;
  if (table.kind !== 'table') throw new Error('Expected table');
  const cell = table.primitives.find((primitive): primitive is TextBoxPrimitive => primitive.kind === 'textBox')!;
  const cellLine = cell.lines[0]!;
  const cellPoint = point(cellLine.caretStops[1]!.x, cellLine.y + cellLine.height / 2);
  act(() => { fireEvent.pointerDown(canvas, cellPoint); fireEvent.pointerUp(stage, cellPoint); });
  await bounded(client.flush());
  expect(client.state.selection).toMatchObject({ storyId: cell.storyId });
  const line = box.lines[0]!;
  const at = point(line.caretStops[1]!.x, line.y + line.height / 2);
  const input = view.getByRole('textbox', { name: 'Slide text' });
  let handled = true;
  act(() => {
    fireEvent.pointerDown(canvas, at);
    fireEvent.pointerUp(stage, at);
    handled = !fireEvent.keyDown(input, { key: 'Tab' });
  });
  await bounded(client.flush());
  expect(handled).toBe(false);
  expect(client.state.selection).toMatchObject({ storyId: box.storyId });
});
