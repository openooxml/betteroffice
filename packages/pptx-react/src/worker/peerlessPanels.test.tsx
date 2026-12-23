import { deck, fonts, open } from './peerlessTestHarness';
import { expect, mock, test } from 'bun:test';
import JSZip from 'jszip';
import { PptxEditor, type PptxAsyncEditorProps } from '../PptxEditor';
import type { PptxAsyncEditorApi } from './createPeerlessEditorApi';
const { act, fireEvent, render, waitFor } = await import('@testing-library/react');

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

test('the slide panel appears while a proposal is previewed when showSlidePanel is false', async () => {
  const zip = await JSZip.loadAsync(await deck());
  zip.file('ppt/slides/slide3.xml', await zip.file('ppt/slides/slide2.xml')!.async('string'));
  zip.file('[Content_Types].xml', (await zip.file('[Content_Types].xml')!.async('string')).replace('</Types>',
    '<Override PartName="/ppt/slides/slide3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>'));
  zip.file('ppt/presentation.xml', (await zip.file('ppt/presentation.xml')!.async('string')).replace('</p:sldIdLst>',
    '<p:sldId id="258" r:id="rId3"/></p:sldIdLst>'));
  zip.file('ppt/_rels/presentation.xml.rels', (await zip.file('ppt/_rels/presentation.xml.rels')!.async('string')).replace('</Relationships>',
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide3.xml"/></Relationships>'));
  const value = await open({ file: await zip.generateAsync({ type: 'uint8array' }), showSlidePanel: false });
  expect(value.view.queryByRole('complementary', { name: 'Slides' })).toBeNull();
  value.stage.focus();
  fireEvent.keyDown(value.stage, { key: 'PageDown' });
  await waitFor(() => expect(value.client.state.activeSlideId).toBe(value.client.state.slides[1]!.id));
  const access = await value.api.handleAsync();
  const content = await access.readContent();
  if (!content.ok) throw new Error(content.failure.message);
  const first = content.stories.find((item) => item.slideId === value.client.state.slides[0]!.id)!;
  const third = content.stories.find((item) => item.slideId === value.client.state.slides[2]!.id)!;
  await act(async () => {
    await access.propose('reviewer', 'Update two slides', [
      { type: 'replaceText', storyId: first.storyId, start: 0, end: 5, text: 'First' },
      { type: 'replaceText', storyId: third.storyId, start: 0, end: 5, text: 'Third' },
    ]);
    await value.api.commands.execute('proposalsPanel', { open: true });
  });
  act(() => { fireEvent.click(value.view.getByRole('button', { name: 'Preview changes' })); });
  await waitFor(() => expect(value.view.getByTestId('pptx-proposal-diff')).toBeDefined());
  const thirdButton = await waitFor(() => {
    const panel = value.view.getByRole('complementary', { name: 'Slides' });
    const button = panel.querySelector<HTMLButtonElement>(`button[data-slide-id="${third.slideId}"]`);
    expect(button).not.toBeNull();
    return button!;
  });
  act(() => { fireEvent.click(thirdButton); });
  await waitFor(() => expect(value.view.getByTestId('pptx-proposal-diff').getAttribute('data-slide-id')).toBe(third.slideId));
  await act(async () => { await value.api.commands.execute('proposalDiff', { enabled: false }); });
  await waitFor(() => expect(value.view.queryByRole('complementary', { name: 'Slides' })).toBeNull());
});

test('the first slide inserted into an empty deck is painted when both panels are hidden', async () => {
  const zip = await JSZip.loadAsync(await deck());
  zip.file('ppt/presentation.xml', (await zip.file('ppt/presentation.xml')!.async('string'))
    .replace(/<p:sldIdLst>.*?<\/p:sldIdLst>/, '<p:sldIdLst/>'));
  const file = await zip.generateAsync({ type: 'uint8array' });
  const originalObserver = globalThis.ResizeObserver;
  globalThis.ResizeObserver = class { observe() {} unobserve() {} disconnect() {} } as unknown as typeof ResizeObserver;
  try {
    const ready = mock((_api: PptxAsyncEditorApi) => {});
    const view = render(<PptxEditor fonts={fonts} file={file} showSlidePanel={false} showNotes={false} onReady={ready} />);
    await waitFor(() => expect(ready).toHaveBeenCalledTimes(1));
    expect(view.getByTestId('pptx-worker-status').textContent).toBe('No slides');
    const api = ready.mock.calls[0]![0];
    const access = await api.handleAsync();
    await act(async () => { await access.insertSlide(0); });
    expect((await access.snapshot()).slides).toHaveLength(1);
    await waitFor(() => expect(view.queryByTestId('pptx-worker-status')).toBeNull());
    expect(view.queryByRole('complementary', { name: 'Slides' })).toBeNull();
    expect(view.queryByTestId('pptx-notes-textarea')).toBeNull();
    view.unmount();
  } finally { globalThis.ResizeObserver = originalObserver; }
});

test('the emptied, zoomed and refilled deck with both panels hidden is painted at the present zoom', async () => {
  const value = await open({ showSlidePanel: false, showNotes: false });
  const access = await value.api.handleAsync();
  for (const slide of [...value.client.state.slides]) {
    await act(async () => { await access.deleteSlide(slide.id); });
  }
  expect(value.client.state.slides).toHaveLength(0);
  await waitFor(() => expect(value.view.getByTestId('pptx-worker-status').textContent).toBe('No slides'));
  await act(async () => { expect(await value.api.commands.execute('zoom', { scale: 0.5 })).toMatchObject({ ok: true }); });
  await act(async () => { expect(await value.api.commands.execute('insertSlide', {})).toMatchObject({ ok: true }); });
  expect(value.client.state.slides).toHaveLength(1);
  await waitFor(() => expect(value.view.queryByTestId('pptx-worker-status')).toBeNull());
  await waitFor(() => expect(value.canvas.style.width).toBe(`${value.list.width * 0.5}px`));
  expect(value.canvas.style.height).toBe(`${value.list.height * 0.5}px`);
  expect(value.view.queryByRole('complementary', { name: 'Slides' })).toBeNull();
  expect(value.view.queryByTestId('pptx-notes-textarea')).toBeNull();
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
