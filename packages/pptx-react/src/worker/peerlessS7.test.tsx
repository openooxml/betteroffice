import './peerlessTestCapabilities';
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeEach, expect, mock, spyOn, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import type { TextBoxPrimitive } from '@betteroffice/pptx';
import type {
  PptxWorkerSession, PresentationCommandClient, PresentationCommandEnvelope, PresentationCommandEvents,
  PresentationCommandMethods,
} from '@betteroffice/pptx/worker';
import { decodeCommandDisplayList, presentationSharedInputs } from '@betteroffice/pptx/worker';
import { createSessionHost } from '@betteroffice/shared/office-session/host';
import { createInProcessPair } from '@betteroffice/shared/office-session/testing/inProcessTransport';
import { createPresentationCommandClient, createSharedPresentationCommandClient } from '../../../pptx/src/session/commandClient';
import { registerPresentationCommandHandlers } from '../../../pptx/src/session/commandHost';
import * as wasm from '../../../pptx/src/wasm/loader';
import { PptxEditor } from '../PptxEditor';
import { armClipboardGesture } from '@betteroffice/shared/keyboard/nativeGesture';
import { isMacPlatform } from '../commands/descriptors';
import type { PptxAsyncEditorApi } from './createPeerlessEditorApi';
import { peerlessPainterFactories, peerlessSessionOpener } from './usePeerlessPresentation';
import { peerlessImagePreparation } from './usePeerlessInsertion';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, render, waitFor } = await import('@testing-library/react');
const restorers: (() => void)[] = [];
let client: PresentationCommandClient;
let commands: PresentationCommandEnvelope[];
let owner: PptxWorkerSession | undefined;
let createClient: typeof createPresentationCommandClient;
let gate: { kind: PresentationCommandEnvelope['kind']; pending: Promise<void> } | undefined;


function bounded<T>(promise: Promise<T>): Promise<T> {
  let timer: ReturnType<typeof setTimeout>;
  return Promise.race([promise, new Promise<never>((_, reject) => {
    timer = setTimeout(() => reject(new Error('Command timed out')), 5000);
  })]).finally(() => clearTimeout(timer));
}

async function deck(small = false, twoSlides = false, size = { cx: 9144000, cy: 5143500 }): Promise<Uint8Array> {
  const zip = new JSZip();
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const ns = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${rel}"`;
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>${twoSlides ? '<Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' : ''}</Types>`);
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`);
  zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/>${twoSlides ? '<p:sldId id="257" r:id="rId2"/>' : ''}</p:sldIdLst><p:sldSz cx="${size.cx}" cy="${size.cy}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/slide" Target="slides/slide1.xml"/>${twoSlides ? `<Relationship Id="rId2" Type="${rel}/slide" Target="slides/slide2.xml"/>` : ''}</Relationships>`);
  zip.file('ppt/slides/slide1.xml', `<p:sld ${ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="100000" y="100000"/><a:ext cx="6000000" cy="2400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${['alpha beta', 'x', 'alpha beta'].map((text) => `<a:p><a:r><a:rPr sz="2400"><a:latin typeface="Liberation Sans"/></a:rPr><a:t>${text}</a:t></a:r></a:p>`).join('')}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`);
  if (small) {
    const slide = await zip.file('ppt/slides/slide1.xml')!.async('string');
    zip.file('ppt/slides/slide1.xml', slide.replace('cx="6000000" cy="2400000"', 'cx="40000" cy="40000"'));
  }
  if (twoSlides) {
    const slide = await zip.file('ppt/slides/slide1.xml')!.async('string');
    zip.file('ppt/slides/slide2.xml', slide);
  }
  return zip.generateAsync({ type: 'uint8array' });
}

beforeEach(() => {
  const originalRect = HTMLElement.prototype.getBoundingClientRect;
  const toolbarRect = spyOn(HTMLElement.prototype, 'getBoundingClientRect').mockImplementation(function (this: HTMLElement) {
    const rect = originalRect.call(this);
    return this.getAttribute('role') === 'toolbar' ? { ...rect.toJSON(), width: 4000 } as DOMRect : rect;
  });
  restorers.push(() => toolbarRect.mockRestore());
  commands = [];
  createClient = createSharedPresentationCommandClient;
  gate = undefined;

  const createPainter = peerlessPainterFactories.frame;
  const painter = spyOn(peerlessPainterFactories, 'frame').mockImplementation((canvas, options) =>
    createPainter(canvas, { ...options, onCommit(frame, view) {
      options?.onCommit?.(frame, view);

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
      get(this: HTMLElement) { return extent; } });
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
    const received = spyOn(registration.handlers, 'command').mockImplementation(async (context, envelope) => {
      commands.push(envelope);
      if (gate?.kind === envelope.kind) await gate.pending;
      return command(context, envelope);
    });
    restorers.push(() => received.mockRestore());
    createSessionHost<PresentationCommandMethods, PresentationCommandEvents, null>(pair.host, {
      handlers: registration.handlers, policies: registration.policies, context: null, onDispose: registration.dispose,
    });
    const ready = bounded(readFile(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url))
      .then((font) => createClient(bytes, { session: 'insert-session', incarnation: 'insert-worker',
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

async function open(small = false, twoSlides = false, onError?: (error: Error) => void, size?: { cx: number; cy: number }) {
  const ready = mock((_api: PptxAsyncEditorApi) => {});
  const bytes = await bounded(deck(small, twoSlides, size));
  const view = render(<PptxEditor fonts={[]} file={bytes} onReady={ready} onError={onError} />);
  await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
  const canvas = view.getByTestId('pptx-slide-canvas') as HTMLCanvasElement;
  const list = decodeCommandDisplayList(client.state.frame!);
  const box = list.primitives.find((primitive) => primitive.kind === 'textBox') as TextBoxPrimitive;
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
  return { view, stage, canvas, box, point, select, list, bytes, api: ready.mock.calls[0]![0] };
}

test('textbox_focus', async () => {
  const { view, stage, canvas, point } = await open();
  fireEvent.click(view.getByRole('button', { name: 'Text box' }));
  act(() => { fireEvent.pointerDown(canvas, point(200, 150)); fireEvent.pointerUp(stage, point(400, 220)); });
  await waitFor(() => expect(commands.filter((command) => command.kind === 'insertTextBox')).toHaveLength(1));
  await bounded(client.flush());
  const selected = client.state.selection;
  expect(selected).toMatchObject({ anchor: 0, focus: 0 });
  expect(selected?.kind).not.toBe('object');
  const input = view.getByRole('textbox', { name: 'Slide text' });
  expect(document.activeElement === input).toBe(true);
  await act(async () => { input.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: 'hello',
    bubbles: true, cancelable: true })); await bounded(client.flush()); });
  const read = (await bounded(client.read())).result;
  if (!read.ok) throw new Error(read.failure.message);
  expect(read.stories.some((story) => story.text === 'hello')).toBe(true);
});

test('preset_shape', async () => {
  const { view, stage, canvas, point } = await open();
  fireEvent.click(view.getByRole('button', { name: 'Shape' }));
  fireEvent.click(view.getByRole('menuitemradio', { name: 'Rectangle' }));
  act(() => { fireEvent.pointerDown(canvas, point(200, 150)); fireEvent.pointerUp(stage, point(350, 260)); });
  await waitFor(() => expect(commands.filter((command) => command.kind === 'insertShape')).toHaveLength(1));
  await bounded(client.flush());
  expect(client.state.selection?.kind).toBe('object');
  expect(view.getAllByTestId(/pptx-resize-/)).toHaveLength(8);
  await bounded(client.dispatch({ kind: 'undo', payload: { inputTime: 1, undoGroup: 'undo' } }));
  expect(client.state.editState.canUndo).toBe(false);
});

for (const mode of ['replacement', 'readOnly']) test(`late_image_${mode}`, async () => {
  const { view, bytes } = await open();
  let resolve!: (value: Awaited<ReturnType<typeof peerlessImagePreparation.prepare>>) => void;
  const prepare = spyOn(peerlessImagePreparation, 'prepare').mockImplementation(() => new Promise((done) => { resolve = done; }));
  restorers.push(() => prepare.mockRestore());
  fireEvent.click(view.getByRole('button', { name: 'Insert image' }));
  const picker = view.getByLabelText('Insert picture');
  fireEvent.change(picker, { target: { files: [new File(['png'], 'test.png', { type: 'image/png' })] } });
  expect(prepare).toHaveBeenCalledTimes(1);
  view.rerender(<PptxEditor fonts={[]} file={mode === 'replacement' ? await deck(true) : bytes}
    readOnly={mode === 'readOnly'} />);
  await act(async () => { resolve({ bytes: new Uint8Array([1]).buffer, contentType: 'image/png', width: 10, height: 10 }); });
  expect(commands.filter((command) => command.kind === 'insertPicture')).toHaveLength(0);
});

const PNG_BASE64 = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a7N8AAAAASUVORK5CYII=';

function pngFile(name = 'picture.png') {
  const bytes = Uint8Array.from(Buffer.from(PNG_BASE64, 'base64')).buffer;
  return new File([bytes], name, { type: 'image/png' });
}

function stubPrepare() {
  const bytes = Uint8Array.from(Buffer.from(PNG_BASE64, 'base64')).buffer;
  const prepare = spyOn(peerlessImagePreparation, 'prepare')
    .mockResolvedValue({ bytes, contentType: 'image/png', width: 10, height: 10 });
  restorers.push(() => prepare.mockRestore());
  return prepare;
}

function deferredPrepare() {
  let resolve!: (value: Awaited<ReturnType<typeof peerlessImagePreparation.prepare>>) => void;
  const prepare = spyOn(peerlessImagePreparation, 'prepare')
    .mockImplementation(() => new Promise((done) => { resolve = done; }));
  restorers.push(() => prepare.mockRestore());
  const bytes = Uint8Array.from(Buffer.from(PNG_BASE64, 'base64')).buffer;
  return { prepare, resolve: () => resolve({ bytes, contentType: 'image/png', width: 10, height: 10 }) };
}

function paste(target: HTMLElement, files: File[], text = '') {
  if (target.matches('[role="application"], button[data-slide-id]')) act(() => { target.focus(); });
  const clipboardData = { files, getData: (type: string) => (type === 'text/plain' ? text : '') };
  fireEvent.paste(target, { clipboardData });
}

function pasteEventOn(target: Element, files: File[], text = '') {
  const event = new Event('paste', { bubbles: true, cancelable: true });
  Object.defineProperty(event, 'clipboardData', { value: { files,
    getData: (type: string) => (type === 'text/plain' ? text : '') } });
  target.dispatchEvent(event);
  return event;
}

function holdCommand(kind: PresentationCommandEnvelope['kind']) {
  let release!: () => void;
  gate = { kind, pending: new Promise<void>((done) => { release = done; }) };
  return () => { gate = undefined; release(); };
}

const holdSetSelectionAck = () => holdCommand('setSelection');

const pictureCommands = () => commands.filter((command) => command.kind === 'insertPicture');

function typeText(input: Element, text: string) {
  for (const letter of text) input.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: letter, bubbles: true, cancelable: true }));
}

async function storyTexts(): Promise<string[]> {
  const read = (await bounded(client.read())).result;
  if (!read.ok) throw new Error(read.failure.message);
  return read.stories.map((story) => story.text);
}

const imageCount = () => decodeCommandDisplayList(client.state.frame!).primitives
  .filter((primitive) => primitive.kind === 'image').length;

async function editTextBox(view: ReturnType<typeof render>, stage: HTMLElement, canvas: HTMLCanvasElement,
  point: (x?: number, y?: number) => object) {
  fireEvent.click(view.getByRole('button', { name: 'Text box' }));
  act(() => { fireEvent.pointerDown(canvas, point(200, 150)); fireEvent.pointerUp(stage, point(400, 220)); });
  await waitFor(() => expect(commands.filter((command) => command.kind === 'insertTextBox')).toHaveLength(1));
  await bounded(client.flush());
  return view.getByRole('textbox', { name: 'Slide text' });
}

test('paste_picture_in_text_box_inserts_and_skips_filename', async () => {
  const { view, stage, canvas, point } = await open();
  const input = await editTextBox(view, stage, canvas, point);
  stubPrepare();
  paste(input, [pngFile()], 'picture.png');
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await bounded(client.flush());
  expect(client.state.selection?.kind).not.toBe('object');
  expect(client.state.selection).toMatchObject({ anchor: 0, focus: 0 });
  expect(imageCount()).toBe(1);
  expect(await storyTexts()).not.toContain('picture.png');
});

test('paste_picture_in_text_box_keeps_typing_same_turn_and_after_ack', async () => {
  const onError = mock((_error: Error) => {});
  const { view, stage, canvas, point } = await open(false, false, onError);
  const input = await editTextBox(view, stage, canvas, point);
  stubPrepare();
  paste(input, [pngFile()], 'picture.png');
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  act(() => { typeText(input, 'xy'); });
  await bounded(client.flush());
  await act(async () => { typeText(input, 'z'); await bounded(client.flush()); });
  expect(onError).not.toHaveBeenCalled();
  expect(await storyTexts()).toContain('xyz');
  expect(imageCount()).toBe(1);
  expect(client.state.selection?.kind).not.toBe('object');
  expect(client.state.selection).toMatchObject({ anchor: 3, focus: 3 });
});

test('undo_after_text_box_picture_paste_removes_only_picture', async () => {
  const { view, stage, canvas, point } = await open();
  const input = await editTextBox(view, stage, canvas, point);
  stubPrepare();
  paste(input, [pngFile()], 'picture.png');
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await bounded(client.flush());
  expect(imageCount()).toBe(1);
  await bounded(client.dispatch({ kind: 'undo', payload: { inputTime: 1, undoGroup: 'undo' } }));
  expect(imageCount()).toBe(0);
  expect(await storyTexts()).toContain('');
  expect(client.state.selection?.kind).not.toBe('object');
});

test('two_pictures_in_text_box_keep_typing', async () => {
  const onError = mock((_error: Error) => {});
  const { view, stage, canvas, point } = await open(false, false, onError);
  const input = await editTextBox(view, stage, canvas, point);
  stubPrepare();
  act(() => { paste(input, [pngFile('a.png'), pngFile('b.png')], 'a.png\nb.png'); typeText(input, 'x'); });
  await waitFor(() => expect(pictureCommands()).toHaveLength(2));
  await act(async () => { typeText(input, 'yz'); await bounded(client.flush()); });
  expect(onError).not.toHaveBeenCalled();
  expect(await storyTexts()).toContain('xyz');
  expect(imageCount()).toBe(2);
  expect(client.state.selection?.kind).not.toBe('object');
});

test('paste_picture_with_shape_selected', async () => {
  const { stage, select } = await open();
  await select();
  stubPrepare();
  paste(stage, [pngFile()], 'picture.png');
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await bounded(client.flush());
  expect(client.state.selection?.kind).toBe('object');
  expect(imageCount()).toBe(1);
});

test('paste_picture_with_nothing_selected', async () => {
  const { stage, canvas, point } = await open();
  act(() => { fireEvent.pointerDown(canvas, point(900, 500)); fireEvent.pointerUp(stage, point(900, 500)); });
  await waitFor(() => expect(client.state.selection).toBeNull());
  stubPrepare();
  paste(stage, [pngFile()], 'picture.png');
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await bounded(client.flush());
  expect(client.state.selection?.kind).toBe('object');
  expect(imageCount()).toBe(1);
});

test('paste_picture_from_slide_strip_button', async () => {
  const { view } = await open();
  stubPrepare();
  const button = view.container.querySelector<HTMLButtonElement>('button[data-slide-id]')!;
  act(() => { button.focus(); });
  paste(button, [pngFile()], 'picture.png');
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
});

test('paste_picture_command_matches_picker', async () => {
  const { view, stage } = await open();
  const prepare = stubPrepare();
  fireEvent.click(view.getByRole('button', { name: 'Insert image' }));
  fireEvent.change(view.getByLabelText('Insert picture'), { target: { files: [pngFile()] } });
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await bounded(client.flush());
  const pickedCommand = pictureCommands()[0]!;
  if (pickedCommand.kind !== 'insertPicture') throw new Error('Expected a picture command');
  const picked = pickedCommand.payload;
  paste(stage, [pngFile()], 'picture.png');
  await waitFor(() => expect(pictureCommands()).toHaveLength(2));
  const pastedCommand = pictureCommands()[1]!;
  if (pastedCommand.kind !== 'insertPicture') throw new Error('Expected a picture command');
  const pasted = pastedCommand.payload;
  for (const key of ['slideId', 'name', 'rect', 'contentType'] as const) expect(picked[key]).toEqual(pasted[key]);
  expect(prepare).toHaveBeenCalledTimes(2);
  const pickedFile = prepare.mock.calls[0]![0];
  const pastedFile = prepare.mock.calls[1]![0];
  expect(pastedFile.type).toBe(pickedFile.type);
  expect(new Uint8Array(await pastedFile.arrayBuffer())).toEqual(new Uint8Array(await pickedFile.arrayBuffer()));
});

test('text_plus_picture_pastes_only_text', async () => {
  const { view, stage, canvas, point } = await open();
  const input = await editTextBox(view, stage, canvas, point);
  stubPrepare();
  paste(input, [pngFile()], 'hello');
  await waitFor(async () => expect(await storyTexts()).toContain('hello'));
  expect(pictureCommands()).toHaveLength(0);
});

test('paste_picture_into_notes_is_untouched', async () => {
  const { view } = await open();
  stubPrepare();
  const notes = view.getByTestId('pptx-notes-textarea') as HTMLTextAreaElement;
  const event = pasteEventOn(notes, [pngFile()], 'picture.png');
  await act(async () => {});
  expect(pictureCommands()).toHaveLength(0);
  expect(notes.value).toBe('');
  expect(event.defaultPrevented).toBe(false);
});

test('paste_picture_read_only_inserts_nothing', async () => {
  const { view, bytes } = await open();
  stubPrepare();
  view.rerender(<PptxEditor fonts={[]} file={bytes} readOnly />);
  paste(view.getByRole('textbox', { name: 'Slide text' }), [pngFile()], 'picture.png');
  await act(async () => {});
  expect(pictureCommands()).toHaveLength(0);
});

test('paste_picture_during_composition_inserts_nothing', async () => {
  const { view, stage, canvas, point } = await open();
  const input = await editTextBox(view, stage, canvas, point);
  stubPrepare();
  act(() => { fireEvent.compositionStart(input); });
  paste(input, [pngFile()], 'picture.png');
  await act(async () => {});
  expect(pictureCommands()).toHaveLength(0);
  act(() => { fireEvent.compositionEnd(input); });
});

test('paste_picture_gesture_plain_and_ignore_never_insert', async () => {
  const { view, stage, canvas, point } = await open();
  const input = await editTextBox(view, stage, canvas, point) as HTMLTextAreaElement;
  stubPrepare();
  armClipboardGesture(input, 'plain');
  paste(input, [pngFile()], 'picture.png');
  await waitFor(async () => expect(await storyTexts()).toContain('picture.png'));
  expect(pictureCommands()).toHaveLength(0);
  armClipboardGesture(input, 'ignore');
  paste(input, [pngFile()], 'picture.png');
  await act(async () => {});
  expect(pictureCommands()).toHaveLength(0);
});

test('typing_while_picture_is_read_keeps_text_and_reports', async () => {
  const onError = mock((_error: Error) => {});
  const { view, stage, canvas, point } = await open(false, false, onError);
  const input = await editTextBox(view, stage, canvas, point);
  const pending = deferredPrepare();
  paste(input, [pngFile()], 'picture.png');
  await waitFor(() => expect(pending.prepare).toHaveBeenCalledTimes(1));
  await act(async () => { typeText(input, 'xyz'); await bounded(client.flush()); });
  await act(async () => { pending.resolve(); });
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await bounded(client.flush());
  expect(onError).not.toHaveBeenCalled();
  expect(await storyTexts()).toContain('xyz');
  expect(imageCount()).toBe(1);
  expect(client.state.selection?.kind).not.toBe('object');
  expect(client.state.selection).toMatchObject({ anchor: 3, focus: 3 });
});

test('typing_before_during_and_after_picture_read_keeps_order_and_inserts', async () => {
  const onError = mock((_error: Error) => {});
  const { view, stage, canvas, point } = await open(false, false, onError);
  const input = await editTextBox(view, stage, canvas, point);
  await act(async () => { typeText(input, 'a'); await bounded(client.flush()); });
  const pending = deferredPrepare();
  paste(input, [pngFile()], 'picture.png');
  await waitFor(() => expect(pending.prepare).toHaveBeenCalledTimes(1));
  await act(async () => { typeText(input, 'b'); await bounded(client.flush()); });
  await act(async () => { pending.resolve(); });
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await bounded(client.flush());
  await act(async () => { typeText(input, 'c'); await bounded(client.flush()); });
  expect(onError).not.toHaveBeenCalled();
  expect((await storyTexts()).find((text) => /^[abc]+$/.test(text))).toBe('abc');
  expect(imageCount()).toBe(1);
  expect(client.state.selection?.kind).not.toBe('object');
  expect(client.state.selection).toMatchObject({ anchor: 3, focus: 3 });
});

test('clicking_shape_while_picture_is_read_from_text_box_inserts_and_selects_picture', async () => {
  const onError = mock((_error: Error) => {});
  const { view, stage, canvas, point, select } = await open(false, false, onError);
  const input = await editTextBox(view, stage, canvas, point);
  const pending = deferredPrepare();
  paste(input, [pngFile()], 'picture.png');
  await waitFor(() => expect(pending.prepare).toHaveBeenCalledTimes(1));
  await select();
  await act(async () => { pending.resolve(); });
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await bounded(client.flush());
  expect(onError).not.toHaveBeenCalled();
  expect(imageCount()).toBe(1);
  expect(client.state.selection?.kind).toBe('object');
});

test('typing_and_pasting_picture_in_the_same_turn_inserts_both', async () => {
  const onError = mock((_error: Error) => {});
  const { view, stage, canvas, point } = await open(false, false, onError);
  const input = await editTextBox(view, stage, canvas, point);
  stubPrepare();
  act(() => {
    input.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: 'x', bubbles: true, cancelable: true }));
    paste(input, [pngFile()], 'picture.png');
  });
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await bounded(client.flush());
  expect(onError).not.toHaveBeenCalled();
  expect(await storyTexts()).toContain('x');
  expect(imageCount()).toBe(1);
});

test('slide_change_while_picture_is_read_reports_and_inserts_nothing', async () => {
  const onError = mock((_error: Error) => {});
  const { view, stage } = await open(false, true, onError);
  const pending = deferredPrepare();
  paste(stage, [pngFile()], 'picture.png');
  await waitFor(() => expect(pending.prepare).toHaveBeenCalledTimes(1));
  const buttons = view.container.querySelectorAll<HTMLButtonElement>('button[data-slide-id]');
  fireEvent.click(buttons[1]!);
  await waitFor(() => expect(client.state.frame?.slideId).toBe(client.state.slides[1]!.id));
  await act(async () => { pending.resolve(); });
  await waitFor(() => expect(onError).toHaveBeenCalledTimes(1));
  expect(pictureCommands()).toHaveLength(0);
});

test('version_change_while_picture_is_read_still_inserts_it', async () => {
  const onError = mock((_error: Error) => {});
  const { stage } = await open(false, false, onError);
  const pending = deferredPrepare();
  paste(stage, [pngFile()], 'picture.png');
  await waitFor(() => expect(pending.prepare).toHaveBeenCalledTimes(1));
  const version = client.state.version;
  await act(async () => {
    await bounded(client.dispatch({ kind: 'invoke', payload: { method: 'setSlideNotes',
      args: [client.state.slides[0]!.id, 'Speaker notes'], inputTime: 1, undoGroup: 'notes' } }));
    await bounded(client.flush());
  });
  expect(client.state.version).not.toBe(version);
  await act(async () => { pending.resolve(); });
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await bounded(client.flush());
  expect(onError).not.toHaveBeenCalled();
  expect(imageCount()).toBe(1);
});

test('two_pasted_pictures_are_offset_with_two_undo_steps', async () => {
  const { stage } = await open();
  stubPrepare();
  paste(stage, [pngFile('a.png'), pngFile('b.png')], 'a.png\nb.png');
  await waitFor(() => expect(pictureCommands()).toHaveLength(2));
  await bounded(client.flush());
  const [first, second] = pictureCommands().map((command) => (command.payload as { rect: { x: number; y: number } }).rect);
  expect(second!.x - first!.x).toBeGreaterThan(0);
  expect(second!.y - first!.y).toBe(second!.x - first!.x);
  expect(imageCount()).toBe(2);
  await bounded(client.dispatch({ kind: 'undo', payload: { inputTime: 1, undoGroup: 'undo' } }));
  expect(imageCount()).toBe(1);
  await bounded(client.dispatch({ kind: 'undo', payload: { inputTime: 2, undoGroup: 'undo' } }));
  expect(imageCount()).toBe(0);
});

test('refused_pasted_picture_reports_once_without_a_command', async () => {
  const onError = mock((_error: Error) => {});
  const { stage } = await open(false, false, onError);
  paste(stage, [new File(['not a png'], 'bad.png', { type: 'image/png' })], 'bad.png');
  await waitFor(() => expect(onError).toHaveBeenCalledTimes(1));
  expect(onError.mock.calls[0]![0]).toBeInstanceOf(Error);
  expect(pictureCommands()).toHaveLength(0);
});

test('run_ending_while_picture_is_read_stays_silent', async () => {
  const onError = mock((_error: Error) => {});
  const { view, stage } = await open(false, false, onError);
  const pending = deferredPrepare();
  paste(stage, [pngFile()], 'picture.png');
  await waitFor(() => expect(pending.prepare).toHaveBeenCalledTimes(1));
  view.unmount();
  await act(async () => { pending.resolve(); });
  expect(onError).not.toHaveBeenCalled();
  expect(pictureCommands()).toHaveLength(0);
});

test('backspace_between_picture_and_selection_acks_deletes_letter', async () => {
  const onError = mock((_error: Error) => {});
  const { view, stage, canvas, point } = await open(false, false, onError);
  const input = await editTextBox(view, stage, canvas, point);
  await act(async () => { typeText(input, 'ab'); await bounded(client.flush()); });
  stubPrepare();
  const release = holdSetSelectionAck();
  paste(input, [pngFile()], 'picture.png');
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await waitFor(() => expect(client.state.selection?.kind).toBe('object'));
  const allowed = fireEvent.keyDown(input, { key: 'Backspace' });
  if (allowed) input.dispatchEvent(new InputEvent('beforeinput', { inputType: 'deleteContentBackward',
    bubbles: true, cancelable: true }));
  release();
  await bounded(client.flush());
  expect(onError).not.toHaveBeenCalled();
  expect(await storyTexts()).toContain('a');
  expect(imageCount()).toBe(1);
});

test('arrow_and_letter_between_picture_and_selection_acks_land_left', async () => {
  const onError = mock((_error: Error) => {});
  const { view, stage, canvas, point } = await open(false, false, onError);
  const input = await editTextBox(view, stage, canvas, point);
  await act(async () => { typeText(input, 'ab'); await bounded(client.flush()); });
  stubPrepare();
  const release = holdSetSelectionAck();
  paste(input, [pngFile()], 'picture.png');
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await waitFor(() => expect(client.state.selection?.kind).toBe('object'));
  fireEvent.keyDown(input, { key: 'ArrowLeft' });
  act(() => { typeText(input, 'X'); });
  release();
  await bounded(client.flush());
  expect(onError).not.toHaveBeenCalled();
  expect(await storyTexts()).toContain('aXb');
  expect(imageCount()).toBe(1);
});

test('click_thumbnail_and_paste_same_turn_inserts_on_second_slide', async () => {
  const onError = mock((_error: Error) => {});
  const { view } = await open(false, true, onError);
  stubPrepare();
  const buttons = view.container.querySelectorAll<HTMLButtonElement>('button[data-slide-id]');
  act(() => { fireEvent.click(buttons[1]!); paste(buttons[1]!, [pngFile()], 'picture.png'); });
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await bounded(client.flush());
  expect(onError).not.toHaveBeenCalled();
  expect(pictureCommands()[0]!.payload).toMatchObject({ slideId: client.state.slides[1]!.id });
  expect(client.state.frame?.slideId).toBe(client.state.slides[1]!.id);
  expect(imageCount()).toBe(1);
});

test('clearing_selected_object_while_picture_is_read_still_inserts', async () => {
  const onError = mock((_error: Error) => {});
  const { stage, canvas, point, select } = await open(false, false, onError);
  await select();
  const pending = deferredPrepare();
  paste(stage, [pngFile()], 'picture.png');
  await waitFor(() => expect(pending.prepare).toHaveBeenCalledTimes(1));
  act(() => { fireEvent.pointerDown(canvas, point(900, 500)); fireEvent.pointerUp(stage, point(900, 500)); });
  await waitFor(() => expect(client.state.selection).toBeNull());
  await act(async () => { pending.resolve(); });
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await bounded(client.flush());
  expect(onError).not.toHaveBeenCalled();
  expect(imageCount()).toBe(1);
  expect(client.state.selection?.kind).toBe('object');
});

test('first_picture_failing_prepare_does_not_drop_second', async () => {
  const onError = mock((_error: Error) => {});
  const { stage } = await open(false, false, onError);
  const bytes = Uint8Array.from(Buffer.from(PNG_BASE64, 'base64')).buffer;
  const prepare = spyOn(peerlessImagePreparation, 'prepare').mockImplementation((file: File) =>
    file.name === 'a.png' ? Promise.reject(new Error('Could not decode picture'))
      : Promise.resolve({ bytes, contentType: 'image/png', width: 10, height: 10 }));
  restorers.push(() => prepare.mockRestore());
  paste(stage, [pngFile('a.png'), pngFile('b.png')], '');
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await bounded(client.flush());
  expect(onError).toHaveBeenCalledTimes(1);
  expect(imageCount()).toBe(1);
});

async function pasteEight(stage: HTMLElement, width: number, height: number) {
  const bytes = Uint8Array.from(Buffer.from(PNG_BASE64, 'base64')).buffer;
  const prepare = spyOn(peerlessImagePreparation, 'prepare')
    .mockResolvedValue({ bytes, contentType: 'image/png', width, height });
  restorers.push(() => prepare.mockRestore());
  paste(stage, Array.from({ length: 8 }, (_, index) => pngFile(`p${index}.png`)), '');
  await waitFor(() => expect(pictureCommands()).toHaveLength(8));
  return pictureCommands().map((command) =>
    (command.payload as { rect: { x: number; y: number; width: number; height: number } }).rect);
}

test('eight_pictures_on_normal_slide_keep_the_full_step', async () => {
  const { stage } = await open();
  const rects = await pasteEight(stage, 1000, 1000);
  expect(rects).toEqual(Array.from({ length: 8 }, (_, index) => ({ x: 3286125 + index * 228600,
    y: Math.min(1285875 + index * 228600, 2571750), width: 2571750, height: 2571750 })));
});

test('eight_pictures_on_small_slide_stay_inside_and_apart', async () => {
  const { stage } = await open(true, false, undefined, { cx: 3657600, cy: 2743200 });
  const rects = await pasteEight(stage, 1000, 750);
  const size = client.state.size;
  expect(size).toMatchObject({ width: 3657600, height: 2743200 });
  expect(new Set(rects.map((rect) => `${rect.x},${rect.y}`)).size).toBe(8);
  for (const rect of rects) {
    expect(rect.x).toBeGreaterThanOrEqual(0);
    expect(rect.y).toBeGreaterThanOrEqual(0);
    expect(rect.x + rect.width).toBeLessThanOrEqual(size.width);
    expect(rect.y + rect.height).toBeLessThanOrEqual(size.height);
  }
});

test('control_character_picture_name_is_cleaned_and_typing_kept', async () => {
  const onError = mock((_error: Error) => {});
  const { view, stage, canvas, point } = await open(false, false, onError);
  const input = await editTextBox(view, stage, canvas, point);
  stubPrepare();
  paste(input, [pngFile('a\u0001.png')], 'a\u0001.png');
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  expect(pictureCommands()[0]!.payload).toMatchObject({ name: 'a.png' });
  await act(async () => { typeText(input, 'xy'); await bounded(client.flush()); });
  expect(onError).not.toHaveBeenCalled();
  expect(await storyTexts()).toContain('xy');
  expect(imageCount()).toBe(1);
});

test('worker_refusing_picture_reports_exactly_one_error', async () => {
  const onError = mock((_error: Error) => {});
  const { view, stage, canvas, point } = await open(false, false, onError);
  const input = await editTextBox(view, stage, canvas, point);
  stubPrepare();
  const shared = presentationSharedInputs.get(client)!;
  const submit = shared.submit.bind(shared);
  const spy = spyOn(shared, 'submit').mockImplementation((intent, basis, after, waitForAfter) => submit(
    intent.kind === 'insertPicture'
      ? { ...intent, payload: { ...intent.payload, name: 'bad\u0000.png' } } : intent, basis, after, waitForAfter));
  restorers.push(() => spy.mockRestore());
  paste(input, [pngFile()], 'picture.png');
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await bounded(client.flush());
  expect(onError).toHaveBeenCalledTimes(1);
  expect(imageCount()).toBe(0);
});

test('typing follows the moved caret through a stale picture refusal and an accepted retry', async () => {
  createClient = (source, options, transport) => createSharedPresentationCommandClient(source,
    { ...options, clientId: 7811, collaboration: true }, transport);
  const onError = mock((_error: Error, _info?: { recoverable: boolean }) => {});
  const { view, api, box, bytes } = await open(false, false, onError);
  const input = view.getByRole('textbox', { name: 'Slide text' });
  const storyId = box.storyId!;
  const expectTyping = async (letters: string) => {
    const read = await bounded(api.readContent());
    if (!read.ok) throw new Error(read.failure.message);
    expect(read.stories.find((story) => story.storyId === storyId)?.text).toBe(`REMOTEalpha${letters} beta\nx\nalpha beta`);
    const position = 'REMOTEalpha'.length + letters.length;
    expect(client.state.selection).toMatchObject({ storyId, anchor: position, focus: position });
  };
  await act(async () => {
    expect(await api.selectText({ slide: 1, shapeId: box.shapeId!, storyId, start: 5, end: 5 })).toBe(true);
    input.focus();
  });
  const vector = await bounded(client.access!('encodeStateVector'));
  const remote = wasm.openPresentation(bytes, { clientId: 7812 });
  let update: ArrayBuffer;
  try {
    remote.setCollaborative();
    remote.insertText(storyId, 0, 'REMOTE');
    update = remote.encodeStateAsUpdate(vector).slice().buffer;
  } finally { remote.dispose(); }
  stubPrepare();
  const releaseMerge = holdCommand('applyRemoteUpdate');
  const merge = client.dispatch({ kind: 'applyRemoteUpdate', payload: { bytes: update, inputTime: 1, undoGroup: 'remote' } });
  try {
    paste(input, [pngFile()], 'picture.png');
    await waitFor(() => expect(client.pendingIntents!().some(({ intent }) => intent.kind === 'insertPicture')).toBe(true));
    act(() => { typeText(input, 'abcdefghi'); });
  } finally { releaseMerge(); }
  await act(async () => {
    expect((await bounded(merge)).selection).toMatchObject({ storyId, anchor: 11, focus: 11 });
    await expectTyping('abcdefghi');
  });
  expect(pictureCommands()).toHaveLength(1);
  expect(onError).toHaveBeenCalledTimes(1);
  expect(onError.mock.calls[0]).toHaveLength(2);
  expect(onError.mock.calls[0]).toEqual([expect.any(Error), { recoverable: true }]);
  expect(onError.mock.calls[0]![0]).toMatchObject({ operation: 'insertPicture',
    outcome: { status: 'refused', reason: 'stale-basis' } });
  expect(imageCount()).toBe(0);

  const releasePicture = holdCommand('insertPicture');
  try {
    paste(input, [pngFile()], 'picture.png');
    await waitFor(() => expect(pictureCommands()).toHaveLength(2));
    act(() => { typeText(input, 'jkl'); });
  } finally { releasePicture(); }
  await act(async () => { await expectTyping('abcdefghijkl'); });
  expect(onError).toHaveBeenCalledTimes(1);
  expect(imageCount()).toBe(1);
});

test.each([false, true])('a refused edit still cancels an API selection (shared: %p)', async (shared) => {
  if (!shared) createClient = createPresentationCommandClient;
  const { api, box } = await open();
  const target = { slide: 1, shapeId: box.shapeId!, storyId: box.storyId!, start: 5, end: 5 };
  await act(async () => {
    expect(await api.selectText(target)).toBe(true);
    const edit = api.applyEdits({ steps: [] } as never);
    const selection = api.selectText({ ...target, start: 1, end: 1 });
    expect(await bounded(edit)).toMatchObject({ ok: false, failure: { message: 'invalid-payload' } });
    expect(await bounded(selection)).toBe(false);
  });
  expect(commands.filter((command) => command.kind === 'setSelection')).toHaveLength(1);
  expect(client.state.selection).toMatchObject({ storyId: target.storyId, anchor: 5, focus: 5 });
});

test('paste_disabled_by_shortcuts_inserts_nothing_on_stage_or_thumbnail', async () => {
  const { view, stage, bytes } = await open();
  stubPrepare();
  view.rerender(<PptxEditor fonts={[]} file={bytes} shortcuts={{ paste: null }} />);
  fireEvent.keyDown(stage, { key: 'v', ctrlKey: true });
  const stageEvent = pasteEventOn(stage, [pngFile()], 'picture.png');
  await act(async () => {});
  expect(pictureCommands()).toHaveLength(0);
  expect(stageEvent.defaultPrevented).toBe(false);
  const button = view.container.querySelector<HTMLButtonElement>('button[data-slide-id]')!;
  fireEvent.keyDown(button, { key: 'v', ctrlKey: true });
  const stripEvent = pasteEventOn(button, [pngFile()], 'picture.png');
  await act(async () => {});
  expect(pictureCommands()).toHaveLength(0);
  expect(stripEvent.defaultPrevented).toBe(false);
});

test.each(['stage child', 'thumbnail child', 'strip aside'])('paste on the %s follows the focused element’s shortcut', async (surface) => {
  const { view, stage, bytes } = await open();
  const prepare = stubPrepare();
  const focused = surface === 'stage child' ? stage : view.container.querySelector<HTMLButtonElement>('button[data-slide-id]')!;
  const target = surface === 'strip aside' ? focused.closest('aside')!
    : focused.querySelector(focused === stage ? 'span[aria-live="polite"]' : 'span')!;
  const keyPaste = (shiftKey: boolean) => {
    act(() => { focused.focus(); });
    expect(document.activeElement).toBe(focused);
    fireEvent.keyDown(focused, { key: shiftKey ? 'V' : 'v', ctrlKey: !isMacPlatform(), metaKey: isMacPlatform(), shiftKey });
    return pasteEventOn(target, [pngFile()], 'picture.png');
  };
  view.rerender(<PptxEditor fonts={[]} file={bytes} shortcuts={{ paste: null }} />);
  expect(keyPaste(false).defaultPrevented).toBe(false);
  view.rerender(<PptxEditor fonts={[]} file={bytes} />);
  expect(keyPaste(true).defaultPrevented).toBe(false);
  await act(async () => {});
  expect(prepare).not.toHaveBeenCalled();
  expect(pictureCommands()).toHaveLength(0);
  expect(keyPaste(false).defaultPrevented).toBe(true);
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await bounded(client.flush());
  expect(imageCount()).toBe(1);
});

test('menu paste on a stage child requires focus inside the stage', async () => {
  const { stage, canvas } = await open();
  const prepare = stubPrepare();
  const outside = document.body.appendChild(document.createElement('button'));
  try {
    act(() => { outside.focus(); });
    expect(document.activeElement).toBe(outside);
    expect(pasteEventOn(canvas, [pngFile()], 'picture.png').defaultPrevented).toBe(false);
    await act(async () => {});
    expect(prepare).not.toHaveBeenCalled();
    expect(pictureCommands()).toHaveLength(0);
  } finally { outside.remove(); }
  act(() => { stage.focus(); });
  expect(pasteEventOn(canvas, [pngFile()], 'picture.png').defaultPrevented).toBe(true);
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await bounded(client.flush());
  expect(imageCount()).toBe(1);
});

test('a text box paste prevented in capture keeps the text path and skips the picture', async () => {
  const { view, stage, canvas, point, api } = await open();
  const input = await editTextBox(view, stage, canvas, point);
  const prepare = stubPrepare();
  stage.addEventListener('paste', (event) => event.preventDefault(), { capture: true, once: true });
  paste(input, [pngFile()], 'picture.png');
  await bounded(api.flushPendingInput());
  expect(await storyTexts()).toContain('picture.png');
  expect(prepare).not.toHaveBeenCalled();
  expect(pictureCommands()).toHaveLength(0);
});

test('slideshow_opened_while_picture_is_read_inserts_nothing', async () => {
  const onError = mock((_error: Error) => {});
  const { view, stage } = await open(false, false, onError);
  const pending = deferredPrepare();
  paste(stage, [pngFile()], 'picture.png');
  await waitFor(() => expect(pending.prepare).toHaveBeenCalledTimes(1));
  await act(async () => { fireEvent.click(view.getByTestId('pptx-present')); });
  await waitFor(() => expect(view.getByRole('dialog')).toBeDefined());
  await act(async () => { pending.resolve(); });
  await waitFor(() => expect(onError).toHaveBeenCalledTimes(1));
  expect(pictureCommands()).toHaveLength(0);
});

test('composition_started_while_picture_is_read_keeps_text_and_inserts_after', async () => {
  const onError = mock((_error: Error) => {});
  const { view, stage, canvas, point } = await open(false, false, onError);
  const input = await editTextBox(view, stage, canvas, point);
  const pending = deferredPrepare();
  paste(input, [pngFile()], 'picture.png');
  await waitFor(() => expect(pending.prepare).toHaveBeenCalledTimes(1));
  act(() => { fireEvent.compositionStart(input); });
  await act(async () => { pending.resolve(); });
  await new Promise((resolve) => setTimeout(resolve, 500));
  expect(pictureCommands()).toHaveLength(0);
  act(() => { fireEvent(input, Object.assign(new Event('compositionend', { bubbles: true }), { data: 'q' })); });
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await bounded(client.flush());
  expect(onError).not.toHaveBeenCalled();
  expect(await storyTexts()).toContain('q');
  expect(imageCount()).toBe(1);
});

test('composition_then_read_only_while_picture_is_read_reports_once_and_allows_later_paste', async () => {
  const onError = mock((_error: Error) => {});
  const { view, stage, canvas, point, bytes } = await open(false, false, onError);
  const input = await editTextBox(view, stage, canvas, point);
  const pending = deferredPrepare();
  paste(input, [pngFile()], 'picture.png');
  await waitFor(() => expect(pending.prepare).toHaveBeenCalledTimes(1));
  act(() => { fireEvent.compositionStart(input); });
  await act(async () => { pending.resolve(); });
  await new Promise((resolve) => setTimeout(resolve, 40));
  expect(pictureCommands()).toHaveLength(0);
  view.rerender(<PptxEditor fonts={[]} file={bytes} readOnly onError={onError} />);
  await waitFor(() => expect(onError).toHaveBeenCalledTimes(1));
  expect(onError.mock.calls[0]![0].message).toBe('Picture target changed');
  expect(pictureCommands()).toHaveLength(0);
  view.rerender(<PptxEditor fonts={[]} file={bytes} readOnly={false} onError={onError} />);
  await waitFor(() => expect(view.getByTestId('pptx-text-edit-outline')).toBeDefined());
  act(() => { fireEvent.compositionEnd(input); });
  await bounded(client.flush());
  paste(input, [pngFile()], 'picture.png');
  await waitFor(() => expect(pending.prepare).toHaveBeenCalledTimes(2));
  await act(async () => { pending.resolve(); });
  await waitFor(() => expect(pictureCommands()).toHaveLength(1));
  await bounded(client.flush());
  expect(onError).toHaveBeenCalledTimes(1);
  expect(imageCount()).toBe(1);
});

test('shift_paste_in_text_box_pastes_text_not_picture', async () => {
  const { view, stage, canvas, point } = await open();
  const input = await editTextBox(view, stage, canvas, point);
  stubPrepare();
  fireEvent.keyDown(input, { key: 'V', ctrlKey: true, shiftKey: true });
  paste(input, [pngFile()], 'picture.png');
  await waitFor(async () => expect(await storyTexts()).toContain('picture.png'));
  expect(pictureCommands()).toHaveLength(0);
});

test('shift_paste_on_stage_inserts_nothing_and_leaves_event_unprevented', async () => {
  const { stage } = await open();
  const prepare = stubPrepare();
  fireEvent.keyDown(stage, { key: 'V', ctrlKey: true, shiftKey: true });
  const event = pasteEventOn(stage, [pngFile()], 'picture.png');
  await act(async () => {});
  expect(prepare).not.toHaveBeenCalled();
  expect(pictureCommands()).toHaveLength(0);
  expect(event.defaultPrevented).toBe(false);
});

test('accepted_image_picker_selects_picture', async () => {
  const { view } = await open();
  const bytes = Uint8Array.from(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a7N8AAAAASUVORK5CYII=', 'base64')).buffer;
  const prepare = spyOn(peerlessImagePreparation, 'prepare').mockResolvedValue({ bytes, contentType: 'image/png', width: 1, height: 1 });
  restorers.push(() => prepare.mockRestore());
  fireEvent.click(view.getByRole('button', { name: 'Insert image' }));
  fireEvent.change(view.getByLabelText('Insert picture'), { target: { files: [new File([bytes], 'picture.png', { type: 'image/png' })] } });
  await waitFor(() => expect(commands.filter((command) => command.kind === 'insertPicture')).toHaveLength(1));
  await bounded(client.flush());
  expect(client.state.selection?.kind).toBe('object');
  expect(decodeCommandDisplayList(client.state.frame!).primitives.some((primitive) => primitive.kind === 'image')).toBe(true);
});
