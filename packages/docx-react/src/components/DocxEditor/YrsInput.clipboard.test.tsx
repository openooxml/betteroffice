import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { createRef } from 'react';
import { toast } from 'sonner';
import { armClipboardGesture } from '../../../../../shared/keyboard/nativeGesture';
import { preloadEditWasm } from '@betteroffice/docx/wasm/edit';
import {
  createYrsInputPositionMap,
  createYrsSession,
  displayPositionToYrsLoc,
  yrsLocToDisplayPosition,
  type DocxClipboardFragment,
  type YrsSession,
} from '@betteroffice/docx/yrs';
import { YrsInput, type YrsInputProps, type YrsInputRef } from './YrsInput';
import { clipboardFragmentHtml, parseClipboardHtml } from './internals/clipboardHtml';
import { pictureSource } from './internals/pictureSize.testing';
import { yrsCellStory } from './yrsCommands';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, render } = await import('@testing-library/react');
const sessions: YrsSession[] = [];

beforeAll(() =>
  preloadEditWasm(
    new Uint8Array(
      readFileSync(
        resolve(import.meta.dir, '../../../../docx/src/wasm/generated/edit/docx_edit_bg.wasm')
      )
    )
  ),
  30_000
);
afterEach(() => {
  cleanup();
  for (const session of sessions.splice(0)) session.destroy();
});
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

async function mount(readOnly: boolean, options: Pick<YrsInputProps,
  'story' | 'shared' | 'holdInput' | 'isSuggesting' | 'onCaretInputDispatched' | 'applyResidentInput'> = {}) {
  const session = await createYrsSession();
  sessions.push(session);
  const root = options.story ?? 'body';
  const { paraId } = session.createStory(root, 'Seed text');
  session.setSelection({ story: root, paraId, offset: 0 }, { story: root, paraId, offset: 4 });
  const map = (story = root) =>
    createYrsInputPositionMap(
      story,
      session.paragraphs(story).map((p) => ({ paraId: p.paraId, length: p.text.length }))
    );
  const input = createRef<YrsInputRef>();
  const view = render(
    <YrsInput
      ref={input}
      enabled
      readOnly={readOnly}
      {...options}
      session={session}
      inputPositionMap={map}
      displayPositionToLoc={(position) => displayPositionToYrsLoc(map(), position)}
      locToDisplayPosition={(loc) => yrsLocToDisplayPosition(map(loc.story), loc)}
      onStateChange={() => {}}
      onDirectInput={() => {}}
    />
  );
  const textarea = view.getByTestId('yrs-input') as HTMLTextAreaElement;
  return { session, paraId, textarea, input, unmount: view.unmount, flush: () => act(() => input.current!.flushPendingInput()) };
}

function copy(textarea: HTMLTextAreaElement) {
  const data = new Map<string, string>();
  const event = fireEvent.copy(textarea, {
    clipboardData: { setData: (type: string, value: string) => data.set(type, value) },
  });
  return { data, prevented: !event };
}

for (const readOnly of [true, false]) {
  test(`Mod+C copies the selection as plain text${readOnly ? ' while read-only' : ''}`, async () => {
    const { textarea } = await mount(readOnly);
    fireEvent.keyDown(textarea, { key: 'c', ctrlKey: true });
    // the shortcut needs a native selection to run over
    expect(textarea.value).toBe('Seed');
    expect([textarea.selectionStart, textarea.selectionEnd]).toEqual([0, 4]);
    const { data, prevented } = copy(textarea);
    expect(prevented).toBe(true);
    expect(data.get('text/plain')).toBe('Seed');
    await act(() => new Promise((resolve) => setTimeout(resolve, 0)));
    expect(textarea.value).toBe('');
  });
}

test('a copy without a selection leaves the clipboard alone', async () => {
  const { session, paraId, textarea } = await mount(true);
  session.setSelection({ story: 'body', paraId, offset: 2 });
  fireEvent.keyDown(textarea, { key: 'c', metaKey: true });
  expect(textarea.value).toBe('');
  const { data, prevented } = copy(textarea);
  expect(prevented).toBe(false);
  expect(data.size).toBe(0);
});

test('read-only keys never write, and Tab stays in its table cell', async () => {
  const { session, paraId, textarea } = await mount(true);
  const { table } = session.insertTable({ story: 'body', paraId, offset: 9 }, 1, 1);
  const cell = yrsCellStory(session, { ...table, row: 0, column: 0 })!;
  session.setSelection({ story: cell, paraId: session.paragraphs(cell)[0].paraId, offset: 0 });
  const before = JSON.stringify(session.storySegments('body'));
  const selection = JSON.stringify(session.selection());
  fireEvent.keyDown(textarea, { key: 'Tab' });
  expect(JSON.stringify(session.selection())).toBe(selection);
  for (const key of ['Enter', 'Backspace', 'Delete']) fireEvent.keyDown(textarea, { key });
  await act(() => new Promise((resolve) => setTimeout(resolve, 0)));
  expect(JSON.stringify(session.storySegments('body'))).toBe(before);
});

test('read-only select all takes the document from inside a table cell', async () => {
  const { session, paraId, textarea } = await mount(true);
  const { table } = session.insertTable({ story: 'body', paraId, offset: 9 }, 1, 1);
  const cell = yrsCellStory(session, { ...table, row: 0, column: 0 })!;
  session.setSelection({ story: cell, paraId: session.paragraphs(cell)[0].paraId, offset: 0 });
  fireEvent.keyDown(textarea, { key: 'a', ctrlKey: true });
  await act(() => new Promise((resolve) => setTimeout(resolve, 0)));
  const selection = session.selection()!;
  expect([selection.anchor.story, selection.head.story]).toEqual(['body', 'body']);
  expect(selection.anchor.offset).toBe(0);
});

function tableFragment(): DocxClipboardFragment {
  return {
    paragraphs: [{
      tables: [{
        tblPr: { width: 9360, widthType: 'dxa' },
        grid: [],
        rows: [{ trPr: {}, cells: [{ tcPr: {}, content: [{ kind: 'pilcrow' }] }] }],
      }],
      text: '',
    }],
  };
}

function pasteWith(textarea: HTMLTextAreaElement, html: string, text: string, files?: File[]) {
  fireEvent.paste(textarea, {
    clipboardData: { files, getData: (type: string) => type === 'text/html' ? html : text },
  });
}

test('plain paste and typing advance the caret by the retained UTF-16 units', async () => {
  const { session, paraId, textarea } = await mount(false);
  pasteWith(textarea, '', 'A\f😀\uFFFF');
  await act(() => new Promise((resolve) => setTimeout(resolve, 0)));
  expect(session.paragraphs('body')[0]!.text).toBe('A😀 text');
  expect(session.selection()?.head).toEqual({ story: 'body', paraId, offset: 3 });
  fireEvent.input(textarea, { target: { value: '\u0001B\uFFFE' } });
  await act(() => new Promise((resolve) => setTimeout(resolve, 0)));
  expect(session.paragraphs('body')[0]!.text).toBe('A😀B text');
  expect(session.selection()?.head.offset).toBe(4);
});

test('invalid bold clipboard text falls back to filtered plain text and places the caret', async () => {
  const { session, paraId, textarea } = await mount(false);
  const boldHtml = (text: string) => clipboardFragmentHtml({
    paragraphs: [{ text, runs: [{ text, format: { other: { bold: true } } }] }],
  });
  const html = boldHtml('Ri\u0001ch');
  expect(new DOMParser().parseFromString(html, 'text/html').body.textContent).toContain('Ri\u0001ch');
  expect(parseClipboardHtml(boldHtml('Rich'))).not.toBeNull();
  expect(parseClipboardHtml(html)).toBeNull();
  pasteWith(textarea, html, 'A\f😀');
  await act(() => new Promise((resolve) => setTimeout(resolve, 0)));
  expect(session.paragraphs('body')[0]!.text).toBe('A😀 text');
  expect(session.selection()?.head).toEqual({ story: 'body', paraId, offset: 3 });
  expect(session.selectionContext({
    story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 3 },
  }).bold).not.toBe(true);
});

test('forbidden-only input at a collapsed caret leaves the painted caret alone', async () => {
  let dispatched = 0;
  const { session, paraId, textarea } = await mount(false, { onCaretInputDispatched: () => { dispatched++; } });
  const at = { story: 'body', paraId, offset: 1 };
  session.setSelection(at);
  pasteWith(textarea, '', '\u0001\f');
  fireEvent.compositionStart(textarea);
  fireEvent.compositionEnd(textarea, { data: '\u0001' });
  await act(() => new Promise((resolve) => setTimeout(resolve, 0)));
  expect(dispatched).toBe(0);
  expect(session.paragraphs('body')[0]!.text).toBe('Seed text');
  expect(session.selection()?.head).toEqual(at);
});

test('plain paste of only forbidden characters deletes the selection', async () => {
  const { session, textarea } = await mount(false);
  pasteWith(textarea, '', '\u0001\f');
  await act(() => new Promise((resolve) => setTimeout(resolve, 0)));
  expect(session.paragraphs('body')[0]!.text).toBe(' text');
  expect(session.selection()?.head.offset).toBe(0);
});

test('copy of a multi-cell selection sets text html containing a table', async () => {
  const { session, paraId, textarea } = await mount(false);
  const { table } = session.insertTable({ story: 'body', paraId, offset: 9 }, 1, 2);
  const firstCell = yrsCellStory(session, { ...table, row: 0, column: 0 })!;
  session.setSelection({ story: firstCell, paraId: session.paragraphs(firstCell)[0].paraId, offset: 0 });
  session.setCellSelection({
    anchor: { ...table, row: 0, column: 0 },
    head: { ...table, row: 0, column: 1 },
  });
  fireEvent.keyDown(textarea, { key: 'c', ctrlKey: true });
  const { data, prevented } = copy(textarea);
  expect(prevented).toBe(true);
  expect(data.get('text/plain')).toContain('\t');
  expect(data.get('text/html')).toContain('<table');
});

test('paste of html with a table inserts inside one undo group', async () => {
  const { session, textarea } = await mount(false);
  const html = clipboardFragmentHtml(tableFragment());
  let boundaries = 0;
  const boundary = session.addUndoBoundary.bind(session);
  session.addUndoBoundary = () => { boundaries += 1; return boundary(); };
  pasteWith(textarea, html, 'fallback');
  await act(() => new Promise((resolve) => setTimeout(resolve, 0)));
  expect(boundaries).toBe(2);
  expect(session.storySegments('body').some((segment) => segment.kind === 'embed')).toBe(true);
  expect(session.undo()).toBe(true);
  expect(session.storySegments('body').some((segment) => segment.kind === 'embed')).toBe(false);
});

test('paste of html with a table lands after text typed in the same tick', async () => {
  const { session, textarea } = await mount(false);
  fireEvent.input(textarea, { target: { value: 'Z' } });
  pasteWith(textarea, clipboardFragmentHtml(tableFragment()), 'fallback');
  await act(() => new Promise((resolve) => setTimeout(resolve, 0)));
  const segments = session.storySegments('body');
  expect(segments.some((segment) => segment.kind === 'embed')).toBe(true);
  expect(session.paragraphs('body').map((p) => p.text).join('\n')).toContain('Z');
  const embedIndex = segments.findIndex((segment) => segment.kind === 'embed');
  const textIndex = segments.findIndex((segment) => segment.kind === 'text' && segment.text.includes('Z'));
  expect(textIndex).toBeGreaterThanOrEqual(0);
  expect(textIndex).toBeLessThan(embedIndex);
});

test('a shared header pastes plain text beside an oversized picture without a refusal', async () => {
  const story = 'hf:rId1';
  const { session, paraId, input } = await mount(false, { story, shared: true });
  session.setSelection({ story, paraId, offset: 4 });
  const before = toast.getHistory().length;
  await act(async () => {
    input.current!.pasteContent!(' plain', { paragraphs: [{ text: 'rich', inlines: [
      { text: 'rich' }, { image: { src: pictureSource(false) } },
    ] }] });
    await input.current!.flushPendingInput();
  });
  expect(session.paragraphs(story)[0]!.text).toBe('Seed plain text');
  expect(toast.getHistory()).toHaveLength(before);
});

test('suggesting mode pastes plain text', async () => {
  const { session, textarea } = await mount(false, { isSuggesting: true });
  pasteWith(textarea, clipboardFragmentHtml(tableFragment()), 'hello');
  await act(() => new Promise((resolve) => setTimeout(resolve, 0)));
  expect(session.storySegments('body').some((segment) => segment.kind === 'embed')).toBe(false);
  expect(session.paragraphs('body').map((p) => p.text).join('\n')).toContain('hello');
});

const pictureSrc = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aD1sAAAAASUVORK5CYII=';
const pictureFile = new File([Uint8Array.from(atob(pictureSrc.split(',')[1]), c => c.charCodeAt(0))], 'picture.png', { type: 'image/png' });
const pictureHtml = `<img src="${pictureSrc}">`;
const internalPicture = clipboardFragmentHtml({ paragraphs: [{ text: '', inlines: [{ image: { src: pictureSrc, width: 1, height: 1 } }] }] });

function mockPictureLoad(fail = false, schedule = queueMicrotask) {
  const original = globalThis.Image;
  globalThis.Image = class {
    naturalWidth = 1;
    naturalHeight = 1;
    onload: (() => void) | null = null;
    onerror: (() => void) | null = null;
    set src(_value: string) { schedule(() => fail ? this.onerror?.() : this.onload?.()); }
  } as never;
  return () => { globalThis.Image = original; };
}

function pictureSequence(session: YrsSession, story = 'body') {
  return session.storySegments(story).map(s => s.kind === 'text' ? s.text : s.kind === 'embed' && s.embedKind === 'image' ? '*' : '').join('');
}

const pasteFailed = 'The paste could not be completed. Nothing was changed.';
const suggestingUnsupported = "This change can't be recorded as a suggestion.";
const gif = new File([], 'a.gif', { type: 'image/gif' });
const oversized = Object.defineProperty(new File([], 'a.png', { type: 'image/png' }), 'size', { value: 48 * 1024 * 1024 });
for (const { name, html = '', text = '', files = [pictureFile], typed = '', expected = 'Seed text', notice,
  fail = false, suggesting = false, readOnly = false, plain = false, story = 'body', holdInput = false } of [
  { name: 'plain text wins over a PNG file', text: 'hello', expected: 'hello text' },
  { name: 'plain text wins over a PNG file with a matching HTML image', html: pictureHtml, text: 'hello', expected: 'hello text' },
  { name: 'a PNG pastes with unformatted HTML and no plain text', html: '<p>Hello</p>', expected: '* text' },
  { name: 'a pasted PNG replaces its matching file name', text: 'picture.png', expected: '* text' },
  { name: 'a PNG pastes instead of its data address', text: pictureSrc, expected: '* text' },
  { name: 'an HTML picture pastes alongside a PDF file', html: pictureHtml, text: 'doc.pdf', expected: '* text',
    files: [new File([], 'doc.pdf', { type: 'application/pdf' })] },
  { name: 'three letters typed before a pasted PNG is read follow it in order', typed: 'abc', expected: '*abc text' },
  { name: 'a broken PNG reports failure', fail: true, notice: pasteFailed },
  { name: 'a decoded PNG in a header reports failure once', story: 'hf:rId1', notice: pasteFailed },
  { name: 'a PNG with an HTML table in a header reports failure once', html: clipboardFragmentHtml(tableFragment()), story: 'hf:rId1', notice: pasteFailed },
  { name: 'a broken HTML picture reports failure', html: pictureHtml, files: [], fail: true, notice: pasteFailed },
  { name: 'a broken picture falls back to text', html: pictureHtml, files: [], fail: true, text: 'hello', expected: 'hello text' },
  { name: 'an SVG reports failure', files: [new File([], 'a.svg', { type: 'image/svg+xml' })], notice: pasteFailed },
  { name: 'a GIF reports failure', files: [gif], notice: pasteFailed },
  { name: 'two PNGs report failure once', files: [pictureFile, pictureFile], notice: pasteFailed },
  { name: 'an oversized PNG reports failure', files: [oversized], notice: pasteFailed },
  { name: 'a picture cannot be suggested', html: pictureHtml, files: [], suggesting: true, notice: suggestingUnsupported },
  { name: 'a PNG with its internal picture fragment cannot be suggested', html: internalPicture, suggesting: true, notice: suggestingUnsupported },
  { name: 'an internally copied picture cannot be suggested', html: internalPicture, files: [], suggesting: true, notice: suggestingUnsupported },
  { name: 'an internally copied picture in a header reports failure', html: internalPicture, files: [], story: 'hf:rId1', notice: pasteFailed },
  { name: 'a header reports general failure even when suggesting', html: internalPicture, files: [], story: 'hf:rId1', suggesting: true, notice: pasteFailed },
  { name: 'a picture pasted while opening reports failure', html: internalPicture, files: [], holdInput: true, notice: pasteFailed },
  { name: 'a broken picture in suggesting mode reports failure', html: pictureHtml, files: [], suggesting: true, fail: true, notice: pasteFailed },
  { name: 'suggesting falls back to text silently', html: pictureHtml, files: [], suggesting: true, text: 'hello', expected: 'Seedhello text' },
  { name: 'an empty clipboard is silent', files: [] },
  { name: 'a PDF alone is silent', files: [new File([], 'doc.pdf', { type: 'application/pdf' })] },
  { name: 'a plain paste ignores pictures silently', files: [gif], plain: true },
  { name: 'a read-only paste ignores pictures silently', files: [gif], readOnly: true },
]) {
  test(name, async () => {
    const { session, textarea, flush } = await mount(readOnly, { isSuggesting: suggesting, story, holdInput });
    const restore = mockPictureLoad(fail);
    const before = toast.getHistory().length;
    const version = session.version();
    try {
      if (plain) armClipboardGesture(textarea, 'plain');
      pasteWith(textarea, html, text, files);
      for (const letter of typed) fireEvent.input(textarea, { target: { value: letter } });
      await flush();
      expect(pictureSequence(session, story)).toBe(expected);
      if (expected === 'Seed text') expect(session.version()).toBe(version);
      expect(toast.getHistory().slice(before)).toEqual(notice ? [expect.objectContaining({ title: notice })] : []);
    } finally {
      restore();
    }
  });
}

for (const action of ['type', 'unmount', 'move'] as const) {
  test(`${action} while a picture paste is decoding`, async () => {
    const { session, textarea, paraId, flush, unmount } = await mount(false, { isSuggesting: action !== 'move' });
    let finish!: () => void;
    const restore = mockPictureLoad(action === 'move', callback => { finish = callback; });
    const before = toast.getHistory().length;
    try {
      pasteWith(textarea, pictureHtml, '');
      if (action === 'type') {
        for (const letter of 'abc') fireEvent.input(textarea, { target: { value: letter } });
        await flush();
        expect(pictureSequence(session)).toBe('Seedabc text');
      } else if (action === 'unmount') unmount();
      else session.setSelection({ story: 'body', paraId, offset: 2 });
      expect(toast.getHistory()).toHaveLength(before);
      await act(async () => finish());
      if (action !== 'unmount') await flush();
      if (action !== 'type') expect(pictureSequence(session)).toBe('Seed text');
      expect(toast.getHistory().slice(before)).toEqual(action === 'type' ? [expect.objectContaining({ title: suggestingUnsupported })] : []);
    } finally {
      restore();
    }
  });
}

test('an ancestor preventing paste skips file and HTML pictures but keeps text and formatting', async () => {
  const { session, textarea, paraId, flush } = await mount(false);
  const restore = mockPictureLoad();
  const host = textarea.parentElement!;
  const before = toast.getHistory().length;
  const prevent = (event: Event) => event.preventDefault();
  host.addEventListener('paste', prevent, true);
  try {
    pasteWith(textarea, '', '', [pictureFile]);
    pasteWith(textarea, pictureHtml, '');
    await flush();
    expect(pictureSequence(session)).toBe('Seed text');
    expect(toast.getHistory()).toHaveLength(before);
    pasteWith(textarea, '', 'hello');
    const html = clipboardFragmentHtml({
      paragraphs: [{ text: 'Bold', runs: [{ text: 'Bold', format: { other: { bold: true } } }] }],
    });
    pasteWith(textarea, html, 'Bold');
    await flush();
    expect(pictureSequence(session)).toBe('helloBold text');
    expect(session.selectionContext({
      story: 'body', start: { paraId, offset: 5 }, end: { paraId, offset: 9 },
    }).bold).toBe(true);
  } finally {
    host.removeEventListener('paste', prevent, true);
    restore();
  }
});

test('image-only HTML pastes once in-thread and ignores a moved selection', async () => {
  let release!: () => void;
  const pending = new Promise<null>(resolve => { release = () => resolve(null); });
  const { session, textarea, paraId } = await mount(false, { applyResidentInput: () => pending });
  const original = globalThis.Image;
  globalThis.Image = class {
    naturalWidth = 1;
    naturalHeight = 1;
    onload: (() => void) | null = null;
    set src(_value: string) { queueMicrotask(() => this.onload?.()); }
  } as never;
  try {
    const html = '<img src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aD1sAAAAASUVORK5CYII=">';
    pasteWith(textarea, html, '');
    session.setSelection({ story: 'body', paraId, offset: 2 });
    await act(() => new Promise(resolve => setTimeout(resolve, 0)));
    const pictures = () => session.storySegments('body').filter(s => s.kind === 'embed' && s.embedKind === 'image');
    expect(pictures()).toHaveLength(0);
    pasteWith(textarea, html, '');
    await act(() => new Promise(resolve => setTimeout(resolve, 0)));
    expect(pictures()).toHaveLength(1);
    expect(session.undo()).toBe(true);
    expect(pictures()).toHaveLength(0);
    session.setSelection({ story: 'body', paraId, offset: 0 });
    fireEvent.input(textarea, { target: { value: 'A' } });
    pasteWith(textarea, html, '');
    fireEvent.input(textarea, { target: { value: 'B' } });
    await act(() => new Promise(resolve => setTimeout(resolve, 0)));
    release();
    await act(() => new Promise(resolve => setTimeout(resolve, 0)));
    const sequence = session.storySegments('body').map(s => s.kind === 'text' ? s.text : s.kind === 'embed' ? '*' : '').join('');
    expect(sequence).toBe('A*BSeed text');
  } finally {
    globalThis.Image = original;
  }
});
