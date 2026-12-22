import { deck, open } from './peerlessTestHarness';
import { afterEach, beforeEach, expect, mock, spyOn, test } from 'bun:test';
import JSZip from 'jszip';
import type { TextBoxPrimitive } from '@betteroffice/pptx';
import type { PptxAsyncEditorProps, PptxLink } from '../PptxEditor';
import { slideLinkAt } from './slideLinks';
const { act, fireEvent, waitFor } = await import('@testing-library/react');

const href = 'https://example.test/docs';
let opened: ReturnType<typeof spyOn<typeof window, 'open'>>;
beforeEach(() => { opened = spyOn(window, 'open').mockImplementation(() => null); });
afterEach(() => { opened.mockRestore(); });

async function linkedDeck() {
  const zip = await JSZip.loadAsync(await deck());
  const run = (text: string, link = '') =>
    `<a:r><a:rPr sz="2400"><a:latin typeface="Liberation Sans"/>${link}</a:rPr><a:t>${text}</a:t></a:r>`;
  const paragraphs = [
    run('plain'),
    run('go ') + run('there', '<a:hlinkClick r:id="rIdLink"/>') + run(' now'),
    run('next', '<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=nextslide"/>'),
    run('unsafe', '<a:hlinkClick r:id="rIdUnsafe"/>'),
  ].map((runs) => `<a:p>${runs}</a:p>`).join('');
  const path = 'ppt/slides/slide1.xml';
  zip.file(path, (await zip.file(path)!.async('string')).replace(/<a:p>.*<\/a:p>/, paragraphs));
  const type = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
  zip.file('ppt/slides/_rels/slide1.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdLink" Type="${type}" Target="${href}" TargetMode="External"/><Relationship Id="rIdUnsafe" Type="${type}" Target="javascript:alert(1)" TargetMode="External"/></Relationships>`);
  return zip.generateAsync({ type: 'uint8array' });
}

async function openLinks(options: Partial<PptxAsyncEditorProps> = {}) {
  const value = await open({ readOnly: true, file: await linkedDeck(), ...options });
  const at = (line: number, text: string) => {
    const { y, height, start, runs, caretStops } = value.box.lines[line]!;
    const from = start + runs.map((run) => run.text).join('').indexOf(text);
    const x = (position: number) => caretStops.find((stop) => stop.position === position)!.x;
    return value.point((x(from) + x(from + text.length)) / 2, y + height / 2);
  };
  const click = (point: ReturnType<typeof at>, to = point, init = {}) => act(() => {
    fireEvent.pointerDown(value.canvas, { ...point, ...init });
    if (to !== point) fireEvent.pointerMove(value.stage, { ...to, ...init, buttons: 1 });
    fireEvent.pointerUp(value.stage, { ...to, ...init });
    fireEvent.click(value.stage, { ...to, ...init });
  });
  const slideIndex = () => value.client.state.frame!.slideIndex;
  return { ...value, at, click, slideIndex };
}

test.each([true, false])('a read-only click on a link opens it with readOnlySelection=%p', async (readOnlySelection) => {
  const { at, click, canvas } = await openLinks({ readOnlySelection });
  click(at(0, 'plain'));
  click(at(1, 'go'));
  click(at(3, 'unsafe'));
  expect(opened).not.toHaveBeenCalled();
  click(at(1, 'there'));
  expect(opened.mock.calls).toEqual([[href, '_blank', 'noopener,noreferrer']]);
  fireEvent.pointerMove(canvas, { ...at(1, 'there'), buttons: 0 });
  expect(canvas.style.cursor).toBe('pointer');
  fireEvent.pointerMove(canvas, { ...at(3, 'unsafe'), buttons: 0 });
  expect(canvas.style.cursor).toBe(readOnlySelection ? 'text' : 'default');
});

test('a slide link moves the read-only view to its slide and keeps slide keys working', async () => {
  const { at, click, stage, slideIndex } = await openLinks();
  click(at(2, 'next'));
  await waitFor(() => expect(slideIndex()).toBe(1));
  expect(document.activeElement).toBe(stage);
  fireEvent.keyDown(stage, { key: 'PageUp' });
  await waitFor(() => expect(slideIndex()).toBe(0));
  expect(opened).not.toHaveBeenCalled();
});

test('dragging, shift and secondary clicks do not follow a link', async () => {
  const { at, click } = await openLinks();
  const link = at(1, 'there');
  click(link, { ...link, clientX: link.clientX + 6 });
  click(link, link, { shiftKey: true });
  click(link, link, { button: 2 });
  expect(opened).not.toHaveBeenCalled();
});

test('a double click follows a link once', async () => {
  const { at, click } = await openLinks();
  const link = at(1, 'there');
  click(link, link, { detail: 1 });
  click(link, link, { detail: 2 });
  expect(opened).toHaveBeenCalledTimes(1);
});

test('a second touch cancels a link press', async () => {
  const { at, canvas, stage } = await openLinks();
  const touch = { ...at(1, 'there'), pointerType: 'touch' };
  act(() => {
    fireEvent.pointerDown(canvas, touch);
    fireEvent.pointerDown(canvas, { ...touch, clientX: 10, pointerId: 8, isPrimary: false });
    fireEvent.pointerUp(stage, { ...touch, clientX: 10, pointerId: 8, isPrimary: false });
    fireEvent.pointerUp(stage, touch);
    fireEvent.click(stage, touch);
  });
  expect(opened).not.toHaveBeenCalled();
});

test('clicking a link while editing keeps placing the caret', async () => {
  const { at, click, canvas } = await openLinks({ readOnly: false });
  click(at(1, 'there'));
  fireEvent.pointerMove(canvas, { ...at(1, 'there'), buttons: 0 });
  expect(canvas.style.cursor).toBe('text');
  expect(opened).not.toHaveBeenCalled();
});

test('onLinkClick receives pointer and keyboard links and can cancel them', async () => {
  let cancel = true;
  const onLinkClick = mock((_link: PptxLink, event: { preventDefault(): void }) => { if (cancel) event.preventDefault(); });
  const { at, click, view, slideIndex } = await openLinks({ onLinkClick });
  click(at(1, 'there'));
  click(at(2, 'next'));
  fireEvent.click(view.getByRole('link', { name: 'there' }));
  expect(onLinkClick.mock.calls.map(([link]) => link)).toEqual([
    { kind: 'url', href }, { kind: 'slide', slide: 2 }, { kind: 'url', href },
  ]);
  expect(opened).not.toHaveBeenCalled();
  expect(slideIndex()).toBe(0);
  cancel = false;
  click(at(1, 'there'));
  expect(opened).toHaveBeenCalledTimes(1);
});

test('link hits follow rotation, partial runs and covering shapes', () => {
  const box: TextBoxPrimitive = {
    kind: 'textBox', objectId: 1, shapeId: 'a', storyId: 's', x: 100, y: 100, w: 200, h: 40, anchor: 'top',
    transform: { rotationDeg: 90 },
    paragraphs: [{ level: 0, links: [{ start: 2, end: 4, target: { kind: 'url', href } }],
      runs: [{ text: 'abcdef', fontFamily: 'Arial', fontSizePt: 12, color: '#000000' }] }],
    lines: [{ x: 100, y: 100, width: 60, height: 20, baseline: 115, start: 0, end: 6,
      caretStops: [0, 1, 2, 3, 4, 5, 6].map((position) => ({ position, x: 100 + position * 10 })),
      runs: [{ text: 'abcdef', start: 0, end: 6, x: 100, width: 60, fontId: 0, fontFamily: 'Arial', fontSizePx: 16,
        bold: false, italic: false, underline: false, color: '#000000', glyphs: [] }] }],
  };
  const list = { contractVersion: 2, width: 960, height: 540, primitives: [box] } as Parameters<typeof slideLinkAt>[0];
  expect(slideLinkAt(list, { x: 210, y: 50 })).toEqual({ kind: 'url', href });
  expect(slideLinkAt(list, { x: 210, y: 30 })).toBeNull();
  expect(slideLinkAt(list, { x: 130, y: 110 })).toBeNull();
  const cover = { kind: 'image', objectId: 2, shapeId: 'b', name: '', x: 200, y: 20, w: 40, h: 60 } as const;
  expect(slideLinkAt({ ...list, primitives: [box, cover] }, { x: 210, y: 50 })).toBeNull();
});
