import { deck, open } from './peerlessTestHarness';
import { expect, mock, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import type { PptxCommandId } from '../commands/types';
import { PptxEditor } from '../PptxEditor';

const { render, waitFor } = await import('@testing-library/react');

test('hiddenToolbarCommands leaves the listed controls out of the default toolbar', async () => {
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
    expect(editor.firstElementChild).toBe(stage.parentElement);
    expect(canvas.style.height).toBe('540px');

    Object.defineProperty(stage, 'clientHeight', { configurable: true, value: 310 });
    view.rerender(ui([]));
    const present = view.getByTestId('pptx-present');
    expect(editor.firstElementChild?.contains(present)).toBe(true);
    await waitFor(() => expect(canvas.style.height).toBe('270px'));

    Object.defineProperty(stage, 'clientHeight', { configurable: true, value: 580 });
    view.rerender(ui(['slideshow']));
    expect(present.isConnected).toBe(false);
    expect(editor.firstElementChild).toBe(stage.parentElement);
    await waitFor(() => expect(canvas.style.height).toBe('540px'));
    expect(ready).toHaveBeenCalledTimes(1);
  } finally {
    globalThis.ResizeObserver = observer;
  }
});
