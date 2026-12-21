import { open } from './peerlessTestHarness';
import { expect, test } from 'bun:test';
import type { PptxAsyncEditorProps } from '../PptxEditor';
const { act, waitFor } = await import('@testing-library/react');

test('showSlidePanel={false} hides the slide panel while navigation keeps working', async () => {
  const options: Partial<PptxAsyncEditorProps> = { readOnly: true, showSlidePanel: false };
  const value = await open(options);
  expect(value.view.queryByRole('complementary', { name: 'Slides' })).toBeNull();
  await act(async () => { expect(await value.api.goToSlide(2)).toBe(true); });

  options.showSlidePanel = true;
  act(() => { value.view.rerender(value.ui(true)); });
  const panel = value.view.getByRole('complementary', { name: 'Slides' });
  expect(panel.querySelector('[aria-current="page"]')?.getAttribute('data-slide-id')).toBe(value.client.state.slides[1]!.id);
});

test('showNotes={false} hides the notes field with and without notes', async () => {
  const options: Partial<PptxAsyncEditorProps> = { readOnly: false, showNotes: false };
  const value = await open(options);
  const notes = () => value.view.queryByTestId('pptx-notes-textarea') as HTMLTextAreaElement | null;
  expect(notes()).toBeNull();
  const access = await value.api.handleAsync();
  await act(async () => { await access.setSlideNotes(value.client.state.slides[0]!.id, 'Kept'); });
  expect(notes()).toBeNull();
  await act(async () => { value.view.rerender(value.ui(true)); await value.api.flushPendingInput(); });
  expect(notes()).toBeNull();

  options.showNotes = true;
  act(() => { value.view.rerender(value.ui(true)); });
  await waitFor(() => expect(notes()?.value).toBe('Kept'));
});
