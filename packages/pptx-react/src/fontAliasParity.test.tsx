import { deck } from './worker/peerlessTestHarness';
import { beforeEach, expect, mock, spyOn, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import { act, render, waitFor } from '@testing-library/react';
import * as bundledFonts from '@betteroffice/fonts';
import * as pptxWorker from '@betteroffice/pptx/worker';
import JSZip from 'jszip';
import { PptxEditor, type PptxAsyncEditorProps } from './PptxEditor';
import { peerlessSessionOpener } from './worker/usePeerlessPresentation';
import { MOUNTED } from './__fixtures__/mounted';
import { fontFaceLoader, type FontFaceLoading } from '@betteroffice/shared/pptxDefaultFonts';
import { createInProcessPair } from '@betteroffice/shared/office-session/testing/inProcessTransport';
import { createSharedPresentationCommandClient } from '../../pptx/src/session/commandClient';
import { createPresentationSessionHost } from '../../pptx/src/session/host';
import { commandFontProvider } from '../../pptx/src/session/commandDefaultFonts';

let opened: ReturnType<typeof spyOn<typeof peerlessSessionOpener, 'open'>>;

beforeEach(() => {
  opened = spyOn(peerlessSessionOpener, 'open').mockReturnValue({
    ready: new Promise(() => {}), failure: undefined, subscribeFailure: () => () => {}, dispose: async () => {},
  });
});

async function mount(options: Partial<PptxAsyncEditorProps> = {}) {
  const props: PptxAsyncEditorProps = { file: await deck(), fonts: [], defaultFonts: false, ...options };
  const view = render(<PptxEditor {...props} />);
  await waitFor(() => expect(opened).toHaveBeenCalledTimes(1), MOUNTED);
  return { view, props };
}

function readFont() {
  return readFile(new URL('../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
}

test('changing byte face values reopens and an equal copy keeps the open', async () => {
  const font = { family: 'Liberation Sans', bytes: new Uint8Array(16) };
  const { view, props } = await mount({ fonts: [font] });
  const bytes = font.bytes.slice();
  bytes[bytes.length - 1] = bytes[bytes.length - 1]! ^ 1;
  const changed = { ...font, bytes };
  view.rerender(<PptxEditor {...props} fonts={[changed]} />);
  await waitFor(() => expect(opened).toHaveBeenCalledTimes(2), MOUNTED);
  expect(opened.mock.calls[1]![1]!.fonts![0]!.bytes).toBe(bytes);
  await act(async () => { view.rerender(<PptxEditor {...props} fonts={[{ ...changed, bytes: bytes.slice() }]} />); });
  expect(opened).toHaveBeenCalledTimes(2);
});

test('changing defaultFonts reopens', async () => {
  const { view, props } = await mount();
  view.rerender(<PptxEditor {...props} defaultFonts />);
  await waitFor(() => expect(opened).toHaveBeenCalledTimes(2), MOUNTED);
  expect(opened.mock.calls[1]![1]!.defaultFonts).toBe(true);
});

test('adding or removing loadFontFace reopens and replacement serves the same open', async () => {
  const { view, props } = await mount({ defaultFonts: true });
  const loadFontFace = mock(async () => null);
  view.rerender(<PptxEditor {...props} loadFontFace={loadFontFace} />);
  await waitFor(() => expect(opened).toHaveBeenCalledTimes(2), MOUNTED);
  const load = (opened.mock.calls[1]![1] as FontFaceLoading)[fontFaceLoader]!;
  const bytes = new ArrayBuffer(16);
  const replacement = mock(async () => bytes);
  await act(async () => { view.rerender(<PptxEditor {...props} loadFontFace={replacement} />); });
  expect(opened).toHaveBeenCalledTimes(2);
  const request = { family: 'Host Sans', bold: false, italic: false };
  expect(await load(request)).toBe(bytes);
  expect(replacement).toHaveBeenCalledWith(request);
  expect(loadFontFace).not.toHaveBeenCalled();
  view.rerender(<PptxEditor {...props} />);
  await waitFor(() => expect(opened).toHaveBeenCalledTimes(3), MOUNTED);
  expect((opened.mock.calls[2]![1] as FontFaceLoading)[fontFaceLoader]).toBeUndefined();
});

test('defaultFonts false skips loadFontFace during open', async () => {
  const loadFontFace = mock(async () => null);
  await mount({ loadFontFace });
  const [file, options] = opened.mock.calls[0]!;
  expect(options!.defaultFonts).toBe(false);
  const transport = createInProcessPair();
  createPresentationSessionHost(transport.host, { initWasm: async () => {} });
  try {
    const client = await createSharedPresentationCommandClient(file,
      { ...options, session: 'fonts', incarnation: 'test', collaboration: Boolean(options?.collaboration) }, transport.client);
    try {
      await client.flush();
      expect(loadFontFace).not.toHaveBeenCalled();
    } finally { await client.dispose(); }
  } finally { transport.client.close(); }
});

test('a legacy regular byte face supplies the whole family, including bold text', async () => {
  const zip = await JSZip.loadAsync(await deck());
  for (const index of [1, 2]) {
    const path = `ppt/slides/slide${index}.xml`;
    zip.file(path, (await zip.file(path)!.async('string')).replace(/sz="2400"/g, 'sz="2400" b="1"'));
  }
  const file = await zip.generateAsync({ type: 'uint8array' });
  const bundled = spyOn(commandFontProvider, 'load');
  const transport = createInProcessPair();
  createPresentationSessionHost(transport.host, { initWasm: async () => {} });
  try {
    await mount({ file, defaultFonts: true, fonts: [{ family: 'Liberation Sans', bytes: new Uint8Array(await readFont()) }] });
    const [bytes, options] = opened.mock.calls[0]!;
    const client = await createSharedPresentationCommandClient(bytes,
      { ...options, session: 'fonts', incarnation: 'test', collaboration: false }, transport.client);
    try {
      await client.flush();
      const list = pptxWorker.decodeCommandDisplayList(client.state.frame!);
      expect(list.primitives.some((item) => item.kind === 'textBox' && item.lines.some((line) =>
        line.runs.some((run) => run.fontFamily === 'Liberation Sans' && run.bold)))).toBe(true);
      expect(bundled).not.toHaveBeenCalled();
    } finally { await client.dispose(); }
  } finally { transport.client.close(); bundled.mockRestore(); }
});

test('changing a bundled descriptor reopens', async () => {
  const fontBytes = new Uint8Array(await readFont());
  const face: bundledFonts.BundledFontFace = {
    family: 'Liberation Sans', file: 'LiberationSans-Regular.ttf.zst', weight: 400, style: 'normal', byteLength: fontBytes.length,
  };
  const decoder = async () => ({ font: new ArrayBuffer(0) });
  const prepare = spyOn(pptxWorker, 'preparePresentationFontDecoder').mockReturnValue({
    decoder, release() {}, take: () => ({} as Worker),
  });
  const load = spyOn(bundledFonts, 'loadBundledFontBytes').mockResolvedValue(fontBytes.buffer);
  try {
    const { view, props } = await mount({ defaultFonts: undefined, fonts: [{ face }] });
    expect(prepare.mock.calls[0]![1]?.defaultFonts).toBeUndefined();
    const changed = { ...face, metricCompatWith: 'Arial' };
    view.rerender(<PptxEditor {...props} fonts={[{ face: changed }]} />);
    await waitFor(() => expect(load).toHaveBeenCalledTimes(2), MOUNTED);
    await waitFor(() => expect(opened).toHaveBeenCalledTimes(2), MOUNTED);
    expect(opened.mock.calls[1]![1]!.fonts).toEqual([{ family: 'Arial', bytes: fontBytes, bold: false, italic: false }]);
  } finally { load.mockRestore(); prepare.mockRestore(); }
});
