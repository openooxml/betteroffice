import { deck, open, replyControl } from './peerlessTestHarness';
import { expect, mock, spyOn, test } from 'bun:test';
import JSZip from 'jszip';
import type { PptxAsyncEditorProps } from '../PptxEditor';
import { definePptxPlugin } from '../plugins/definePptxPlugin';
import type { PptxPluginContext, PptxPluginSelection } from '../plugins/types';
import { peerlessKnownState, peerlessSelectionInTableCell, type PeerlessViewStore } from './peerlessViewStore';
import { peerlessViewStoreFactory } from './usePeerlessPresentation';
const { act, createEvent, fireEvent, waitFor } = await import('@testing-library/react');

async function openWithStore(options: Partial<PptxAsyncEditorProps>) {
  const factory = spyOn(peerlessViewStoreFactory, 'create');
  try {
    const value = await open(options);
    return { ...value, store: factory.mock.results[factory.mock.results.length - 1]!.value as PeerlessViewStore };
  } finally { factory.mockRestore(); }
}

test('readOnlySelection={false} blocks selecting while slide navigation keeps working', async () => {
  const value = await open({ readOnly: true, readOnlySelection: false });
  act(() => {
    fireEvent.pointerDown(value.canvas, value.point());
    fireEvent.pointerUp(value.stage, value.point());
    fireEvent.pointerDown(value.canvas, { ...value.point(), detail: 2 });
    fireEvent.pointerUp(value.stage, value.point());
    const rightClick = { ...value.point(), button: 2, buttons: 2 };
    fireEvent.pointerDown(value.canvas, rightClick);
    fireEvent.contextMenu(value.canvas, rightClick);
    fireEvent.pointerUp(value.stage, { ...rightClick, buttons: 0 });
  });
  await act(async () => { await value.client.flush(); });
  expect(value.client.state.selection).toBeNull();
  expect(value.view.queryAllByTestId(/pptx-resize-/)).toHaveLength(0);
  expect(document.querySelector('[role="menu"]')).toBeNull();
  value.stage.focus();
  fireEvent.keyDown(value.stage, { key: 'PageDown' });
  await waitFor(() => expect(value.client.state.activeSlideId).toBe(value.client.state.slides[1]!.id));
});

for (const readOnly of [true, false]) {
  const mode = readOnly ? 'read-only' : 'editable';

  test(`${mode} text click preserves selection and shows the appropriate cues`, async () => {
    const value = await open({ readOnly });
    const line = value.box.lines[0]!;
    const stop = line.caretStops[1]!;
    const point = value.point(stop.x, line.y + line.height / 2);
    act(() => { fireEvent.pointerMove(value.canvas, { ...point, buttons: 0 }); });
    expect(value.canvas.style.cursor).toBe('text');
    await act(async () => {
      fireEvent.pointerDown(value.canvas, point);
      fireEvent.pointerUp(value.stage, point);
      await value.api.flushPendingInput();
    });
    expect(value.client.state.selection).toMatchObject({ storyId: value.box.storyId, anchor: stop.position, focus: stop.position });
    if (readOnly) {
      expect(value.view.queryByTestId('pptx-caret')).toBeNull();
      expect(value.view.queryByTestId('pptx-text-edit-outline')).toBeNull();
    } else {
      expect(value.view.getByTestId('pptx-caret')).toBeDefined();
      expect(value.view.getByTestId('pptx-text-edit-outline')).toBeDefined();
    }
  });

  test(`${mode} shape click reports selection to plugins and shows the appropriate cues`, async () => {
    const changed = mock((_selection: PptxPluginSelection) => {});
    const plugin = definePptxPlugin({ id: 'shape-selection', createState: () => null, onEvent(_context, event) {
      if (event.type === 'selection-change') changed(event.selection);
    } });
    const value = await open({ readOnly, plugins: [plugin] });
    const point = value.point();
    const cursor = readOnly ? 'default' : 'move';
    act(() => { fireEvent.pointerMove(value.canvas, { ...point, buttons: 0 }); });
    expect(value.canvas.style.cursor).toBe(cursor);
    act(() => { fireEvent.pointerDown(value.canvas, point); });
    expect(value.stage.style.cursor).toBe(cursor);
    expect(value.canvas.style.cursor).toBe(cursor);
    act(() => { fireEvent.pointerUp(value.stage, point); });
    await waitFor(() => expect(changed).toHaveBeenCalledWith(expect.objectContaining({
      target: { kind: 'shape', shapeId: value.box.shapeId },
    })));
    expect(value.client.state.selection).toMatchObject({ kind: 'object', shapeId: value.box.shapeId });
    if (readOnly) expect(value.view.queryByTestId('pptx-shape-selection')).toBeNull();
    else expect(value.view.getByTestId('pptx-shape-selection')).toBeDefined();
  });
}

test('dragging over read-only text preserves the range highlight and copies its text', async () => {
  const value = await openWithStore({ readOnly: true });
  const line = value.box.lines[0]!;
  const point = (index: number) => value.point(line.caretStops[index]!.x, line.y + line.height / 2);
  act(() => { fireEvent.pointerDown(value.canvas, point(1)); });
  await waitFor(() => expect(value.client.state.selection).toMatchObject({ anchor: 1, focus: 1 }));
  await act(async () => {
    fireEvent.pointerMove(value.stage, { ...point(5), buttons: 1 });
    fireEvent.pointerUp(value.stage, point(5));
    await value.api.flushPendingInput();
  });
  expect(value.store.getSnapshot().selection).toMatchObject({ anchor: 1, focus: 5 });
  expect(value.store.getSnapshot().selectionRects.length).toBeGreaterThan(0);

  const original = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
  const write = mock(() => Promise.resolve());
  Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { writeText: write } });
  try {
    const input = value.view.getByLabelText('Slide text');
    await act(async () => { fireEvent.keyDown(input, { key: 'c', ctrlKey: true }); });
    await waitFor(() => expect(write).toHaveBeenCalledWith('lpha'));
  } finally {
    if (original) Object.defineProperty(navigator, 'clipboard', original);
    else Reflect.deleteProperty(navigator, 'clipboard');
  }
  expect(value.view.queryByTestId('pptx-caret')).toBeNull();
  expect(value.view.queryByTestId('pptx-text-edit-outline')).toBeNull();
});

test('readOnlySelection={false} blocks API and plugin selection and leaves Shift+Arrow and Tab unhandled', async () => {
  const zip = await JSZip.loadAsync(await deck());
  const path = 'ppt/slides/slide1.xml';
  const slideXml = await zip.file(path)!.async('string');
  const cells = ['A1', 'B1'].map((text) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r>
    <a:rPr sz="2400"><a:latin typeface="Liberation Sans"/></a:rPr><a:t>${text}</a:t>
    </a:r></a:p></a:txBody><a:tcPr/></a:tc>`).join('');
  zip.file(path, slideXml.replace('</p:spTree>', `<p:graphicFrame>
    <p:nvGraphicFramePr><p:cNvPr id="3" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
    <p:xfrm><a:off x="952500" y="3000000"/><a:ext cx="5715000" cy="857250"/></p:xfrm>
    <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>
    <a:tblGrid><a:gridCol w="2857500"/><a:gridCol w="2857500"/></a:tblGrid><a:tr h="857250">${cells}</a:tr>
    </a:tbl></a:graphicData></a:graphic></p:graphicFrame></p:spTree>`));
  let context: PptxPluginContext<null> | undefined;
  const plugin = definePptxPlugin({ id: 'selection', createState: () => null, onEvent(next) { context = next; } });
  const props: Partial<PptxAsyncEditorProps> = { file: await zip.generateAsync({ type: 'uint8array' }), readOnly: true, plugins: [plugin] };
  const value = await openWithStore(props);
  const table = value.list.primitives.find((primitive) => primitive.kind === 'table')!;
  const cell = table.primitives.find((primitive) => primitive.kind === 'textBox')!;
  const target = { shapeId: cell.shapeId!, storyId: cell.storyId! };
  const input = value.view.getByRole('textbox', { name: 'Slide text' });
  const slideId = value.client.state.slides[0]!.id;
  await act(async () => {
    expect(await value.api.selectText({ ...target, slide: 1, start: 0, end: 0 })).toBe(true);
  });
  await waitFor(() => expect(peerlessKnownState(value.store)).toBe(true));
  expect(value.store.getSnapshot().selection).toMatchObject(target);
  expect(value.client.state.editState.toolbar.table).not.toBeNull();
  expect(peerlessSelectionInTableCell(value.store)).toBe(true);
  const options = { expectVersion: await value.api.version() };
  const before = value.commands.length;
  const keyResults: boolean[] = [];
  let inTableCell: boolean | undefined;
  const setSelection = value.store.setSelection;
  const clear = spyOn(value.store, 'setSelection').mockImplementation((selection) => {
    inTableCell = peerlessSelectionInTableCell(value.store);
    for (const key of [{ key: 'ArrowRight', shiftKey: true }, { key: 'Tab' }, { key: 'End', ctrlKey: true }]) {
      keyResults.push(input.dispatchEvent(createEvent.keyDown(input, key)));
    }
    setSelection(selection);
  });
  try {
    props.readOnlySelection = false;
    act(() => { value.view.rerender(value.ui()); });
  } finally { clear.mockRestore(); }
  expect(inTableCell).toBe(false);
  expect(keyResults).toEqual([true, true, true]);
  await act(async () => { await value.api.flushPendingInput(); });
  await waitFor(() => expect(context?.snapshot.selection?.target.kind).toBe('slide'));
  expect(value.client.state.editState.toolbar.table).toBeNull();
  expect(value.commands).toHaveLength(before + 1);
  expect(value.commands[before]).toMatchObject({ kind: 'setSelection', payload: { selection: null } });

  const afterClear = value.commands.length;
  await act(async () => {
    expect(await value.api.selectText({ ...target, slide: 1, start: 0, end: 0 })).toBe(false);
    expect(fireEvent.keyDown(input, { key: 'ArrowRight', shiftKey: true })).toBe(true);
    expect(fireEvent.keyDown(input, { key: 'Tab' })).toBe(true);
    expect(await context!.navigation.selectText({ ...target, slideId, anchor: 0, focus: 1 }, options))
      .toMatchObject({ ok: false, failure: { code: 'missing-target' } });
    expect(await context!.navigation.selectShape({ slideId, shapeId: value.box.shapeId! }, options))
      .toMatchObject({ ok: false, failure: { code: 'missing-target' } });
  });
  expect(value.client.state.selection).toBeNull();
  expect(value.commands).toHaveLength(afterClear);
});

for (const toggle of ['readOnly', 'readOnlySelection'] as const) {
  test(`quickly toggling ${toggle} still clears the worker's object selection`, async () => {
    const startsReadOnly = toggle === 'readOnlySelection';
    const props: Partial<PptxAsyncEditorProps> = { readOnly: startsReadOnly, readOnlySelection: startsReadOnly };
    const value = await openWithStore(props);
    act(() => {
      fireEvent.pointerDown(value.canvas, value.point());
      fireEvent.pointerUp(value.stage, value.point());
    });
    await waitFor(() => expect(value.store.getSnapshot().selection).toMatchObject({ kind: 'object' }));
    expect(value.client.state.editState.object).not.toBeNull();
    replyControl.hold();
    if (startsReadOnly) {
      const frame = value.store.getSnapshot().confirmed!.frame;
      void value.store.dispatch({ kind: 'selectObject', payload: { frame, shapeId: 'missing',
        inputTime: performance.now(), undoGroup: 'selection' } }, { reportRefusal: false }).catch(() => {});
      await waitFor(() => expect(replyControl.count()).toBe(1));
    }
    props[toggle] = !props[toggle];
    act(() => { value.view.rerender(value.ui()); });
    expect(value.store.getSnapshot().selection).toBeNull();
    if (toggle === 'readOnly') await waitFor(() => expect(replyControl.count()).toBeGreaterThan(0));
    props[toggle] = !props[toggle];
    act(() => { value.view.rerender(value.ui()); });
    await act(async () => {
      replyControl.release();
      await value.api.flushPendingInput();
    });
    expect(value.client.state.selection).toBeNull();
    expect(value.store.getSnapshot()).toMatchObject({ selection: null, editState: { object: null } });
  });
}

test('turning readOnlySelection off releases a shape press before layout work can call the API', async () => {
  const props: Partial<PptxAsyncEditorProps> = { readOnly: true };
  const value = await openWithStore(props);
  const point = value.point();
  act(() => { value.stage.focus(); });
  const currentVersion = await value.api.version();
  replyControl.hold();
  act(() => { fireEvent.pointerDown(value.canvas, point); });
  await waitFor(() => expect(replyControl.count()).toBe(1));
  expect(value.stage.hasPointerCapture(point.pointerId)).toBe(true);
  await expect(value.api.version()).rejects.toMatchObject({ code: 'gesture-active' });

  let capturedAtClear: boolean | undefined;
  let versionAtClear: ReturnType<typeof value.api.version> | undefined;
  const setSelection = value.store.setSelection;
  const clear = spyOn(value.store, 'setSelection').mockImplementation((selection) => {
    capturedAtClear = value.stage.hasPointerCapture(point.pointerId);
    versionAtClear = value.api.version();
    void versionAtClear.catch(() => {});
    setSelection(selection);
  });
  try {
    props.readOnlySelection = false;
    act(() => { value.view.rerender(value.ui()); });
  } finally { clear.mockRestore(); }
  expect(capturedAtClear).toBe(false);
  await act(async () => {
    replyControl.release();
    await expect(versionAtClear).resolves.toBe(currentVersion);
  });
});

test('turning readOnlySelection off clears a held click reply', async () => {
  const options: Partial<PptxAsyncEditorProps> = { readOnly: true };
  const value = await open(options);
  const line = value.box.lines[0]!;
  const point = value.point(line.caretStops[1]!.x, line.y + line.height / 2);
  replyControl.hold();
  act(() => {
    fireEvent.pointerDown(value.canvas, point);
    fireEvent.pointerUp(value.stage, point);
  });
  await waitFor(() => expect(replyControl.count()).toBe(1));
  expect(value.client.state.selection).toBeNull();

  options.readOnlySelection = false;
  act(() => { value.view.rerender(value.ui()); });
  await act(async () => {
    replyControl.release();
    await value.client.flush();
  });
  await waitFor(() => expect(value.client.state.selection).toBeNull());
  expect(value.view.queryByTestId('pptx-text-edit-outline')).toBeNull();
});

test('turning readOnlySelection off drops a queued drag move', async () => {
  const options: Partial<PptxAsyncEditorProps> = { readOnly: true };
  const value = await open(options);
  const line = value.box.lines[0]!;
  const point = (index: number) => value.point(line.caretStops[index]!.x, line.y + line.height / 2);
  act(() => { fireEvent.pointerDown(value.canvas, point(1)); });
  await waitFor(() => expect(value.client.state.selection).toMatchObject({ storyId: value.box.storyId }));
  replyControl.hold();
  act(() => {
    fireEvent.pointerMove(value.stage, { ...point(4), buttons: 1 });
    fireEvent.pointerMove(value.stage, { ...point(8), buttons: 1 });
  });
  await waitFor(() => expect(replyControl.count()).toBe(1));

  options.readOnlySelection = false;
  act(() => { value.view.rerender(value.ui()); });
  await act(async () => {
    replyControl.release();
    await value.client.flush();
  });
  await waitFor(() => expect(value.client.state.selection).toBeNull());
  expect(value.commands.filter((command) => command.kind === 'selectAtPoint')).toHaveLength(2);
});

test('mode changes clear stale shape and text cursors', async () => {
  const options: Partial<PptxAsyncEditorProps> = { readOnly: false };
  const value = await open(options);
  const line = value.box.lines[0]!;
  const textPoint = value.point(line.caretStops[1]!.x, line.y + line.height / 2);
  act(() => { fireEvent.pointerMove(value.stage, { ...value.point(), buttons: 0 }); });
  expect(value.canvas.style.cursor).toBe('move');
  act(() => { value.view.rerender(value.ui(true)); });
  expect(value.canvas.style.cursor).toBe('default');
  act(() => { fireEvent.pointerMove(value.stage, { ...textPoint, buttons: 0 }); });
  expect(value.canvas.style.cursor).toBe('text');
  options.readOnlySelection = false;
  act(() => { value.view.rerender(value.ui(true)); });
  expect(value.canvas.style.cursor).toBe('default');
  act(() => { fireEvent.pointerMove(value.stage, { ...textPoint, buttons: 0 }); });
  expect(value.canvas.style.cursor).toBe('default');
  await act(async () => { await value.api.flushPendingInput(); });
});
