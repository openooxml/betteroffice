import { deck, open } from './peerlessTestHarness';
import { afterEach, beforeEach, expect, mock, spyOn, test } from 'bun:test';
import JSZip from 'jszip';
import type { TextBoxPrimitive } from '@betteroffice/pptx';
import type { PptxAsyncEditorProps, PptxLink } from '../PptxEditor';
import * as i18n from '../i18n';
import * as editorApi from './createPeerlessEditorApi';
import * as links from './slideLinks';
const { act, fireEvent, waitFor } = await import('@testing-library/react');

const href = 'https://example.test/docs';
let opened: ReturnType<typeof spyOn<typeof window, 'open'>>;
beforeEach(() => { opened = spyOn(window, 'open').mockImplementation(() => null); });
afterEach(() => { opened.mockRestore(); });

async function linkedDeck(address = href, x = 100000) {
  const zip = await JSZip.loadAsync(await deck());
  const run = (text: string, link = '') =>
    `<a:r><a:rPr sz="2400"><a:latin typeface="Liberation Sans"/>${link}</a:rPr><a:t>${text}</a:t></a:r>`;
  const paragraphs = [
    run('plain'),
    run('go ') + run('there', '<a:hlinkClick r:id="rIdLink"/>') + run(' now'),
    run('next', '<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=nextslide"/>'),
    run('unsafe', '<a:hlinkClick r:id="rIdUnsafe"/>'),
    run('previous', '<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=previousslide"/>'),
  ].map((runs) => `<a:p>${runs}</a:p>`).join('');
  const type = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
  for (const slide of ['slide1.xml', 'slide2.xml']) {
    const path = `ppt/slides/${slide}`;
    zip.file(path, (await zip.file(path)!.async('string')).replace(/<a:p>.*<\/a:p>/, paragraphs).replace('x="100000"', `x="${x}"`));
    zip.file(`ppt/slides/_rels/${slide}.rels`, `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdLink" Type="${type}" Target="${address}" TargetMode="External"/><Relationship Id="rIdUnsafe" Type="${type}" Target="javascript:alert(1)" TargetMode="External"/></Relationships>`);
  }
  return zip.generateAsync({ type: 'uint8array' });
}

async function openLinks(options: Partial<PptxAsyncEditorProps> = {}) {
  const value = await open({ readOnly: true, file: options.file ?? await linkedDeck(), ...options });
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

test.each(['https:logout', 'https:/x', 'mailto:reader@example.test', 'tel:+123', 'https:'])(
  'pointer and keyboard use the parsed URL for %s', async (address) => {
    const onLinkClick = mock((_link: PptxLink) => {});
    const { at, click, view } = await openLinks({ file: await linkedDeck(address), onLinkClick });
    click(at(1, 'there'));
    const anchor = view.queryByRole('link', { name: 'there' });
    if (address === 'https:') {
      expect(anchor).toBeNull();
      expect(onLinkClick).not.toHaveBeenCalled();
      expect(opened).not.toHaveBeenCalled();
      return;
    }
    fireEvent.click(anchor!);
    const absolute = new URL(address).href;
    expect(onLinkClick.mock.calls.map(([link]) => link)).toEqual(Array(2).fill({ kind: 'url', href: absolute }));
    expect(opened.mock.calls).toEqual(Array(2).fill([absolute, '_blank', 'noopener,noreferrer']));
  });

test('off-slide text is inert on the stage', async () => {
  const onLinkClick = mock(() => {});
  const { at, list, canvas, stage } = await openLinks({ file: await linkedDeck(href, 9200000), onLinkClick });
  const point = at(1, 'there');
  expect(point.clientX).toBeGreaterThan(list.width);
  fireEvent.pointerMove(stage, { ...point, buttons: 0 });
  expect(canvas.style.cursor).not.toBe('pointer');
  fireEvent.pointerDown(stage, point);
  fireEvent.pointerUp(stage, point);
  fireEvent.click(stage, point);
  expect(onLinkClick).not.toHaveBeenCalled();
  expect(opened).not.toHaveBeenCalled();
});

test('prior keyboard cancellation depends on onLinkClick', async () => {
  const { view, ui, slideIndex } = await openLinks();
  const activate = (name: string) => {
    const click = new MouseEvent('click', { bubbles: true, cancelable: true });
    click.preventDefault();
    fireEvent(view.getByRole('link', { name }), click);
  };
  const onLinkClick = mock(() => {});
  view.rerender(ui(true, false, { onLinkClick }));
  activate('there');
  activate('next');
  expect(onLinkClick).not.toHaveBeenCalled();
  expect(opened).not.toHaveBeenCalled();
  expect(slideIndex()).toBe(0);
  view.rerender(ui());
  activate('there');
  expect(opened).toHaveBeenCalledTimes(1);
  activate('next');
  await waitFor(() => expect(slideIndex()).toBe(1));
});

test('release must match the pressed link and slide', async () => {
  const onLinkClick = mock(() => {});
  const { api, at, canvas, stage } = await openLinks({ onLinkClick, readOnlySelection: false });
  const press = at(1, 'there');
  fireEvent.pointerDown(canvas, press);
  fireEvent.pointerUp(stage, at(2, 'next'));
  fireEvent.click(stage, at(2, 'next'));
  expect(onLinkClick).not.toHaveBeenCalled();
  fireEvent.pointerDown(canvas, press);
  await act(async () => { expect(await api.goToSlide(2)).toBe(true); });
  fireEvent.pointerUp(stage, press);
  fireEvent.click(stage, press);
  expect(onLinkClick).not.toHaveBeenCalled();
  expect(opened).not.toHaveBeenCalled();
});

test('a prerender blocks pointer links but keeps mirror links active', async () => {
  const createApi = spyOn(editorApi, 'createPeerlessEditorApi');
  try {
    const onLinkClick = mock(() => {});
    const { at, click, view } = await openLinks({ onLinkClick, readOnlySelection: false });
    const run = createApi.mock.calls[0]![0];
    expect(run.getVisualSnapshot()?.view.confirmed).toBeTruthy();
    const visual = spyOn(run, 'pluginVisual').mockReturnValue(null);
    try {
      click(at(1, 'there'));
      expect(onLinkClick).not.toHaveBeenCalled();
      expect(opened).not.toHaveBeenCalled();
      expect(fireEvent.click(view.getByRole('link', { name: 'there' }))).toBe(false);
      expect(onLinkClick).toHaveBeenCalledTimes(1);
      expect(opened).toHaveBeenCalledWith(href, '_blank', 'noopener,noreferrer');
    } finally { visual.mockRestore(); }
  } finally { createApi.mockRestore(); }
});

test('replacing onLinkClick keeps the mirror memoized and calls the latest handler', async () => {
  let renders = 0;
  const original = i18n.useTranslation;
  const translation = spyOn(i18n, 'useTranslation').mockImplementation(() => {
    const value = original();
    return { ...value, t: (...args: Parameters<typeof value.t>) => {
      if (args[0] === 'a11y.chartNoData') renders++;
      return value.t(...args);
    } };
  });
  try {
    const { view, ui } = await openLinks({ onLinkClick: () => {} });
    const before = renders;
    expect(before).toBeGreaterThan(0);
    const latest = mock(() => {});
    view.rerender(ui(true, false, { onLinkClick: () => latest() }));
    expect(renders).toBe(before);
    fireEvent.click(view.getByRole('link', { name: 'there' }));
    expect(latest).toHaveBeenCalledTimes(1);
  } finally { translation.mockRestore(); }
});

test.each(['previous', 'next'])('a blocked %s jump has no hand or callback', async (jump) => {
  const onLinkClick = mock(() => {});
  const { at, click, canvas, view } = await openLinks({ onLinkClick, initialSlide: jump === 'previous' ? 1 : 2 });
  const point = at(jump === 'previous' ? 4 : 2, jump);
  fireEvent.pointerMove(canvas, { ...point, buttons: 0 });
  expect(canvas.style.cursor).not.toBe('pointer');
  click(point);
  fireEvent.click(view.getByRole('link', { name: jump }));
  expect(onLinkClick).not.toHaveBeenCalled();
});

test('linkless hover skips hit testing', async () => {
  const { canvas, point, box } = await open({ readOnly: true, readOnlySelection: false });
  const readLinks = mock(() => []);
  Object.defineProperty(box.paragraphs[0]!, 'links', { get: readLinks });
  const hit = spyOn(links, 'slideLinkAt');
  try {
    fireEvent.pointerMove(canvas, { ...point(), buttons: 0 });
    fireEvent.pointerMove(canvas, { ...point(80, 60), buttons: 0 });
    expect(readLinks).toHaveBeenCalledTimes(1);
    expect(hit).not.toHaveBeenCalled();
  } finally { hit.mockRestore(); }
});

test('shift, alt and leaving the stage cancel a press', async () => {
  const { at, click, canvas, stage } = await openLinks({ readOnlySelection: false });
  const point = at(1, 'there');
  for (const modifier of [{ shiftKey: true }, { altKey: true }]) {
    fireEvent.pointerDown(canvas, { ...point, ...modifier });
    fireEvent.pointerUp(stage, point);
    fireEvent.click(stage, point);
    fireEvent.pointerDown(canvas, point);
    fireEvent.pointerUp(stage, { ...point, ...modifier });
    fireEvent.click(stage, point);
  }
  fireEvent.pointerDown(canvas, point);
  fireEvent.pointerLeave(stage, { ...point, buttons: 1 });
  fireEvent.pointerEnter(stage, { ...point, buttons: 1 });
  fireEvent.pointerUp(stage, point);
  fireEvent.click(stage, point);
  expect(opened).not.toHaveBeenCalled();
  click(point, point, { ctrlKey: true });
  click(point, point, { metaKey: true });
  expect(opened).toHaveBeenCalledTimes(2);
});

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
  const { slideLinkAt } = links;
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
