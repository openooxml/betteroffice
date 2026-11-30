import { deck, open, replyControl } from './peerlessTestHarness';
import { expect, test } from 'bun:test';
import JSZip from 'jszip';
import type { PptxAsyncEditorProps } from '../PptxEditor';
import { definePptxPlugin } from '../plugins/definePptxPlugin';
import type { PptxPluginContext } from '../plugins/types';
const { act, fireEvent, waitFor } = await import('@testing-library/react');

test('readOnlySelection={false} blocks selecting while slide navigation keeps working', async () => {
  const value = await open({ readOnly: true, readOnlySelection: false });
  act(() => {
    fireEvent.pointerDown(value.canvas, value.point());
    fireEvent.pointerUp(value.stage, value.point());
    fireEvent.pointerDown(value.canvas, { ...value.point(), detail: 2 });
    fireEvent.pointerUp(value.stage, value.point());
    fireEvent.contextMenu(value.canvas, value.point());
  });
  await act(async () => { await value.client.flush(); });
  expect(value.client.state.selection).toBeNull();
  expect(value.view.queryAllByTestId(/pptx-resize-/)).toHaveLength(0);
  expect(document.querySelector('[role="menu"]')).toBeNull();
  value.stage.focus();
  fireEvent.keyDown(value.stage, { key: 'PageDown' });
  await waitFor(() => expect(value.client.state.activeSlideId).toBe(value.client.state.slides[1]!.id));
});

test('read-only editors keep selection by default', async () => {
  const value = await open({ readOnly: true });
  act(() => {
    fireEvent.pointerDown(value.canvas, value.point());
    fireEvent.pointerUp(value.stage, value.point());
  });
  await waitFor(() => expect(value.client.state.selection).not.toBeNull());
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
  const value = await open({ file: await zip.generateAsync({ type: 'uint8array' }), readOnly: true, readOnlySelection: false, plugins: [plugin] });
  const table = value.list.primitives.find((primitive) => primitive.kind === 'table')!;
  const cell = table.primitives.find((primitive) => primitive.kind === 'textBox')!;
  const target = { shapeId: cell.shapeId!, storyId: cell.storyId! };
  const input = value.view.getByRole('textbox', { name: 'Slide text' });
  await waitFor(() => expect(context?.snapshot.selection?.target.kind).toBe('slide'));
  const slideId = value.client.state.slides[0]!.id;
  const options = { expectVersion: await value.api.version() };
  const before = value.commands.length;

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
  expect(value.commands).toHaveLength(before);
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

test('turning readOnlySelection off resets the hover cursor', async () => {
  const options: Partial<PptxAsyncEditorProps> = { readOnly: true };
  const value = await open(options);
  act(() => { fireEvent.pointerMove(value.stage, value.point()); });
  expect(value.canvas.style.cursor).not.toBe('default');
  options.readOnlySelection = false;
  act(() => { value.view.rerender(value.ui()); });
  await waitFor(() => expect(value.canvas.style.cursor).toBe('default'));
});
