import { deck, open, story } from './peerlessTestHarness';
import { expect, mock, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import { isMacPlatform, PPTX_COMMAND_IDS } from '../commands/descriptors';
import type { PptxCommandId } from '../commands/types';
import { EditorToolbar, PptxCommandProvider } from '../index';
import { PptxEditor } from '../PptxEditor';
import type { PptxAsyncEditorApi } from './createPeerlessEditorApi';

const { act, fireEvent, render, waitFor, within } = await import('@testing-library/react');

test('hiddenToolbarCommands leaves the listed controls out of the default toolbar and keeps the Bold shortcut', async () => {
  const value = await open({ hiddenToolbarCommands: [
    'slideshow', 'proposalsPanel', 'bold', 'undo', 'redo', 'zoom',
    'shapeFill', 'shapeStrokeColor', 'shapeStrokeWidth', 'shapeAdjustment', 'zOrder',
  ] });
  const toolbar = value.view.getByTestId('pptx-formatting-toolbar');
  expect(value.view.queryByTestId('pptx-present')).toBeNull();
  expect(value.view.queryByTestId('pptx-proposals-button')).toBeNull();
  expect(toolbar.querySelector('[aria-label="Bold"]')).toBeNull();
  expect(toolbar.querySelector('[role="group"][aria-label="History"]')).toBeNull();
  expect(toolbar.querySelector('[aria-label="Italic"]')).not.toBeNull();
  expect(toolbar.querySelector('[role="group"][aria-label="Text formatting"]')).not.toBeNull();
  const row = toolbar.querySelector('[data-toolbar-items]')!;
  expect(Array.from(row.children, (unit) => unit.getAttribute('aria-label') ?? unit.getAttribute('role'))).toEqual([
    'File', 'Slides', 'separator', 'Tools', 'separator', 'Font', 'separator', 'Text formatting', 'separator', 'Alignment',
  ]);

  const target = await story(value.api);
  await act(async () => {
    expect(await value.api.selectText({
      slide: 1, shapeId: target.shapeId, storyId: target.storyId, start: 0, end: 0,
    })).toBe(true);
  });
  expect(value.client.state.editState.toolbar.storedMarks?.bold).not.toBe(true);
  const mac = isMacPlatform();
  act(() => value.stage.focus());
  expect(document.activeElement).toBe(value.stage);
  fireEvent.keyDown(value.stage, { key: 'b', ctrlKey: !mac, metaKey: mac });
  await waitFor(() => expect(value.client.state.editState.toolbar.storedMarks?.bold).toBe(true));
});

test('hiddenToolbarCommands updates the in-thread rail and its Present and Proposals buttons', async () => {
  const [file, font] = await Promise.all([
    deck(),
    readFile(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)),
  ]);
  const fonts = [{ family: 'Liberation Sans', bytes: new Uint8Array(font) }];
  const ui = (hiddenToolbarCommands?: readonly PptxCommandId[]) => (
    <PptxEditor file={file} fonts={fonts} experimentalWorkerOpen={false} hiddenToolbarCommands={hiddenToolbarCommands} />
  );
  const view = render(ui());
  await view.findByTestId('pptx-proposals-button');
  const rail = view.getByTestId('pptx-formatting-toolbar');
  expect(rail.querySelector('[aria-label="Bold"]')).not.toBeNull();
  expect(view.getByTestId('pptx-present')).toBeDefined();

  view.rerender(ui(['bold', 'slideshow', 'proposalsPanel']));
  expect(view.getByTestId('pptx-formatting-toolbar')).toBe(rail);
  expect(rail.querySelector('[aria-label="Bold"]')).toBeNull();
  expect(rail.querySelector('[aria-label="Italic"]')).not.toBeNull();
  expect(view.queryByTestId('pptx-present')).toBeNull();
  expect(view.queryByTestId('pptx-proposals-button')).toBeNull();

  view.rerender(ui([]));
  expect(rail.querySelector('[aria-label="Bold"]')).not.toBeNull();
  expect(view.getByTestId('pptx-present')).toBeDefined();
  expect(view.getByTestId('pptx-proposals-button')).toBeDefined();
});

test('the in-thread read-only toolbar shell disappears when Present is hidden', async () => {
  const view = render(<PptxEditor fonts={[]} experimentalWorkerOpen={false} readOnly />);
  const shell = (await view.findByTestId('pptx-present')).parentElement!;
  const editor = shell.parentElement!;
  const imageInput = view.getByTestId('pptx-insert-image-input');

  view.rerender(<PptxEditor fonts={[]} experimentalWorkerOpen={false} readOnly hiddenToolbarCommands={['slideshow']} />);
  expect(shell.isConnected).toBe(false);
  expect(editor.firstElementChild).toBe(imageInput);
});

test.each(['worker', 'in-thread'] as const)('an external toolbar follows hidden commands from the %s editor', async (engine) => {
  const [file, font] = await Promise.all([
    deck(),
    readFile(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)),
  ]);
  const fonts = [{ family: 'Liberation Sans', bytes: new Uint8Array(font) }];
  const ready = mock((_api: PptxAsyncEditorApi) => {});
  const ui = (hiddenToolbarCommands?: readonly PptxCommandId[]) => (
    <PptxEditor file={file} fonts={fonts} defaultFonts={false} experimentalWorkerOpen={engine === 'worker'}
      onReady={ready} toolbar={null} hiddenToolbarCommands={hiddenToolbarCommands} />
  );
  const view = render(ui(['bold']));
  await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), { timeout: 10_000 });
  const api = ready.mock.calls[0]![0];
  const outside = render(
    <PptxCommandProvider commands={api.commands}>
      <EditorToolbar mode="commands" />
    </PptxCommandProvider>
  );
  const toolbar = within(outside.getByTestId('pptx-editor-toolbar'));
  expect(toolbar.queryByTestId('pptx-bold')).toBeNull();
  expect(toolbar.getByTestId('pptx-italic')).toBeDefined();

  view.rerender(ui(['italic']));
  expect(toolbar.getByTestId('pptx-bold')).toBeDefined();
  expect(toolbar.queryByTestId('pptx-italic')).toBeNull();
  expect(ready).toHaveBeenCalledTimes(1);
});

test.each([
  ['worker', 'slideshow', 'pptx-present'],
  ['worker', 'proposalsPanel', 'pptx-proposals-button'],
  ['in-thread', 'slideshow', 'pptx-present'],
  ['in-thread', 'proposalsPanel', 'pptx-proposals-button'],
] as const)('the %s editor restores focus when filtering removes focused %s', async (engine, command, testId) => {
  const [file, font] = await Promise.all([
    deck(),
    readFile(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)),
  ]);
  const fonts = [{ family: 'Liberation Sans', bytes: new Uint8Array(font) }];
  const ready = mock(() => {});
  const readOnly = command === 'slideshow';
  const ui = (hiddenToolbarCommands?: readonly PptxCommandId[]) => (
    <PptxEditor file={file} fonts={fonts} defaultFonts={false} experimentalWorkerOpen={engine === 'worker'}
      readOnly={readOnly} onReady={ready} hiddenToolbarCommands={hiddenToolbarCommands} />
  );
  const view = render(ui());
  await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), { timeout: 10_000 });
  const button = await view.findByTestId(testId);
  const stage = view.getByRole('application');
  const expected = engine === 'worker' ? view.getByLabelText('Slide text') : stage;
  if (readOnly) expect(view.queryByTestId('pptx-formatting-toolbar')).toBeNull();
  act(() => button.focus());
  expect(document.activeElement).toBe(button);

  view.rerender(ui([command]));
  expect(button.isConnected).toBe(false);
  expect(view.queryByTestId(testId)).toBeNull();
  expect(document.activeElement).toBe(expected);
});

test('closing the in-thread Proposals panel focuses the stage when its button is hidden', async () => {
  const [file, font] = await Promise.all([
    deck(),
    readFile(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)),
  ]);
  const fonts = [{ family: 'Liberation Sans', bytes: new Uint8Array(font) }];
  const ui = (hiddenToolbarCommands?: readonly PptxCommandId[]) => (
    <PptxEditor file={file} fonts={fonts} defaultFonts={false} experimentalWorkerOpen={false}
      hiddenToolbarCommands={hiddenToolbarCommands} />
  );
  const view = render(ui());
  fireEvent.click(await view.findByTestId('pptx-proposals-button', {}, { timeout: 10_000 }));
  const panel = await view.findByTestId('pptx-proposals-panel');
  view.rerender(ui(['proposalsPanel']));
  expect(view.queryByTestId('pptx-proposals-button')).toBeNull();
  expect(view.getByTestId('pptx-proposals-panel')).toBe(panel);

  const close = within(panel).getByRole('button', { name: 'Close' });
  act(() => close.focus());
  expect(document.activeElement).toBe(close);
  await act(async () => { fireEvent.click(close); });
  await waitFor(() => expect(view.queryByTestId('pptx-proposals-panel')).toBeNull());
  expect(document.activeElement).toBe(view.getByRole('application'));
});

test.each(['worker', 'in-thread'] as const)('exiting the %s slideshow focuses the stage when Present is hidden', async (engine) => {
  const [file, font] = await Promise.all([
    deck(),
    readFile(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)),
  ]);
  const fonts = [{ family: 'Liberation Sans', bytes: new Uint8Array(font) }];
  const ready = mock(() => {});
  const ui = (hiddenToolbarCommands?: readonly PptxCommandId[]) => (
    <PptxEditor file={file} fonts={fonts} defaultFonts={false} experimentalWorkerOpen={engine === 'in-thread' ? false : undefined}
      onReady={ready} hiddenToolbarCommands={hiddenToolbarCommands} />
  );
  const view = render(ui());
  await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), { timeout: 10_000 });
  if (engine === 'worker') expect(view.getByTestId('pptx-worker-editor')).toBeDefined();
  const present = view.getByTestId('pptx-present');
  act(() => present.focus());
  expect(document.activeElement).toBe(present);
  fireEvent.click(present);
  const dialog = await view.findByRole('dialog', { name: 'Slide presentation' });

  view.rerender(ui(['slideshow']));
  expect(present.isConnected).toBe(false);
  expect(view.getByRole('dialog', { name: 'Slide presentation' })).toBe(dialog);
  fireEvent.keyDown(dialog, { key: 'Escape' });
  expect(view.queryByRole('dialog', { name: 'Slide presentation' })).toBeNull();
  expect(document.activeElement).toBe(view.getByRole('application'));
});

test('the worker stage receives focus when filtering removes More during proposal diff', async () => {
  const file = await deck();
  const ready = mock((_api: PptxAsyncEditorApi) => {});
  const hidden = PPTX_COMMAND_IDS.filter((id) => id !== 'undo' && id !== 'bold');
  const ui = (hiddenToolbarCommands: readonly PptxCommandId[]) => (
    <PptxEditor file={file} fonts={[]} defaultFonts={false} onReady={ready}
      hiddenToolbarCommands={hiddenToolbarCommands} />
  );
  const view = render(ui(hidden));
  await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), { timeout: 10_000 });
  const api = ready.mock.calls[0]![0];
  const target = await story(api);
  const access = await api.handleAsync();
  await act(async () => {
    const proposal = await access.propose('reviewer', 'Update', [
      { type: 'replaceText', storyId: target.storyId, start: 0, end: 5, text: 'Updated' },
    ]);
    expect(await api.commands.execute('proposalSelect', { proposalId: proposal.id })).toMatchObject({ ok: true });
    expect(await api.commands.execute('proposalDiff', { enabled: true })).toMatchObject({ ok: true });
  });
  expect(view.queryByLabelText('Slide text')).toBeNull();

  const rail = view.getByTestId('pptx-formatting-toolbar');
  Object.defineProperty(rail, 'getBoundingClientRect', { value: () => ({ width: 80 }) });
  for (const group of within(rail).getAllByRole('group')) {
    Object.defineProperty(group, 'getBoundingClientRect', { value: () => ({ width: 48 }) });
  }
  act(() => { window.dispatchEvent(new Event('resize')); });
  const more = view.getByTestId('pptx-toolbar-more');
  act(() => more.focus());
  expect(document.activeElement).toBe(more);

  view.rerender(ui([...hidden, 'bold']));
  expect(more.isConnected).toBe(false);
  expect(view.queryByTestId('pptx-toolbar-more')).toBeNull();
  expect(view.queryByLabelText('Slide text')).toBeNull();
  expect(document.activeElement).toBe(view.getByRole('application'));
});

test('the worker read-only editor refits the slide when Present is toggled without ResizeObserver', async () => {
  const observer = globalThis.ResizeObserver;
  globalThis.ResizeObserver = undefined!;
  try {
    const file = await deck();
    const ready = mock(() => {});
    const ui = (hiddenToolbarCommands: readonly PptxCommandId[]) => (
      <PptxEditor file={file} fonts={[]} defaultFonts={false} readOnly onReady={ready}
        hiddenToolbarCommands={hiddenToolbarCommands} />
    );
    const view = render(ui(['slideshow']));
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1), { timeout: 10_000 });
    const stage = view.getByRole('application');
    const canvas = view.getByTestId('pptx-slide-canvas');
    const editor = view.getByTestId('pptx-worker-editor');
    expect(editor.firstElementChild?.contains(stage)).toBe(true);
    expect(canvas.style.height).toBe('540px');

    Object.defineProperty(stage, 'clientHeight', { configurable: true, value: 310 });
    view.rerender(ui([]));
    const present = view.getByTestId('pptx-present');
    expect(editor.firstElementChild?.contains(present)).toBe(true);
    await waitFor(() => expect(canvas.style.height).toBe('270px'));

    Object.defineProperty(stage, 'clientHeight', { configurable: true, value: 580 });
    view.rerender(ui(['slideshow']));
    expect(present.isConnected).toBe(false);
    expect(editor.firstElementChild?.contains(stage)).toBe(true);
    await waitFor(() => expect(canvas.style.height).toBe('540px'));
    expect(ready).toHaveBeenCalledTimes(1);
  } finally {
    globalThis.ResizeObserver = observer;
  }
});
