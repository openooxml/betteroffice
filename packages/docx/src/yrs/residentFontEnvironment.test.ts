import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { decodeFrameDelta } from '../layout/render/frameDelta';
import { preloadEditWasm } from './wasm/index';
import { preloadOpcWasm } from '../wasm/opc';
import { residentWorkerFactory } from './__fixtures__/residentWorker';
import { DocxSourceWorkerClient as ResidentEngineWorkerClient } from './residentSourceWorkerClient';
import { createResidentEngineSession } from './residentEngineSession';
import { setEditWasmHeapLimit } from '../wasm/edit';
import { wasmModuleMemories } from './index';
import { commandMayNeedNewFonts } from './residentFontEnvironment';
import { engineKind, wasm_heap_counted, wasm_live_bytes } from '../wasm/engineEdit';

const TIMEOUT = 20_000;
let startWorker: Awaited<ReturnType<typeof residentWorkerFactory>>;
const font = (extension: string) => new Uint8Array(readFileSync(new URL(`../../../../crates/docx-edit/tests/fonts/LiberationSans-Regular.${extension}`, import.meta.url)));

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
  startWorker = await residentWorkerFactory();
}, 30_000);

test('oversized WOFF table leaves wasm memory and a bounded editing session intact', async () => {
  let engine: Awaited<ReturnType<typeof createResidentEngineSession>> | undefined;
  try {
    setEditWasmHeapLimit(Number.MAX_SAFE_INTEGER);
    const live = wasm_live_bytes();
    const session = await createResidentEngineSession(live + 16 * 1024 * 1024);
    engine = session;
    session.openDocument({ package: { document: { content: [{ type: 'paragraph', content: [
      { type: 'run', content: [{ type: 'text', text: 'Text' }] },
    ] }] } } }, {});
    session.decodeFont(font('woff'));
    const bytes = new Uint8Array(65);
    bytes.set(new TextEncoder().encode('wOFF'));
    const view = new DataView(bytes.buffer);
    view.setUint32(4, 0x10000);
    view.setUint32(8, 65);
    view.setUint16(12, 1);
    view.setUint32(16, 28);
    view.setUint32(48, 64);
    view.setUint32(52, 1);
    view.setUint32(56, 65 * 1024 * 1024);
    const before = wasmModuleMemories().find(entry => entry.label === 'docx-edit');
    expect(() => session.decodeFont(bytes)).toThrow('Invalid resident font size');
    if (engineKind === 'wasm') {
      const after = wasmModuleMemories().find(entry => entry.label === 'docx-edit')!;
      expect(after.bufferBytes).toBe(before!.bufferBytes);
      expect(after.liveBytes! - before!.liveBytes!).toBeLessThan(65536);
      expect(after.failedAllocationBytes).toBe(0);
    }
    session.insertText({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 0 }, 'Still ');
    expect(session.paragraphs('body')[0]!.text).toBe('Still Text');
  } finally { engine?.destroy(); setEditWasmHeapLimit(undefined); }
}, TIMEOUT);

for (const extension of ['woff', 'woff2']) {
  test(`${extension} font environments decode in the worker and publish readiness and presentation`, async () => {
    const worker = startWorker();
    const client = new ResidentEngineWorkerClient(worker);
    const events: unknown[] = [];
    const memory: unknown[] = [];
    const document = { package: { document: { content: [{ type: 'paragraph' as const, content: [{ type: 'run' as const, content: [{ type: 'text' as const, text: 'Font test' }] }] }] } } };
    try {
      await client.openSource({ document });
      const initial = await client.commandInit({
        session: 'font-worker', incarnation: 1, epoch: 1, readOnly: true,
        fonts: [font('ttf')], fontRegistrationSlots: true,
        layoutInput: JSON.stringify({ bodyStory: 'body', regions: { sections: [{ properties: {} }] },
          renderEnv: {}, measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' }, fontChains: { 'liberation sans|0|0': [0] } } }),
        layoutWithRegions: true, layoutRevision: 1, extras: '{}', displayWindow: [0, 1],
      });
      const version = worker.sessions[0]!.proposalEngine.version();
      const unsubscribe = client.onFontEnvironment(event => events.push(event));
      client.onMemory(sample => memory.push(sample));
      const envelope = {
        session: initial.session, incarnation: initial.incarnation, seq: 1,
        basis: { epoch: initial.epoch, version: initial.version }, kind: 'setFontEnvironment',
        payload: { faces: [{ family: 'Liberation Sans', data: font(extension) }],
          chains: { 'liberation sans|0|0': [0] }, families: ['Liberation Sans'] },
      };
      const ack = await client.edit(envelope);
      expect(ack.outcomes[0]?.status).toBe('noop');
      expect(ack.version).toBe(initial.version);
      expect(worker.sessions[0]!.proposalEngine.version()).toBe(version);
      expect(ack.frame?.payload.fontEnvironment).toEqual({ revision: 1, families: ['Liberation Sans'] });
      expect(worker.fontFaces.size).toBe(1);
      expect(events).toMatchObject([{ phase: 'ready', revision: 1 }, { phase: 'presentation', revision: 1, frameEpoch: ack.frame?.revision }]);
      expect(memory.length).toBeGreaterThan(0);
      expect(client.memory()?.some(sample => sample.label === 'docx-edit')).toBe(engineKind === 'wasm' || wasm_heap_counted());
      const duplicate = await client.edit(envelope);
      expect(duplicate.version).toBe(ack.version);
      expect(events).toHaveLength(2);
      const oldFace = [...worker.fontFaces][0];
      const replaced = await client.edit({ ...envelope, seq: 2 });
      expect(replaced.frame?.payload.fontEnvironment?.revision).toBe(2);
      expect(worker.fontFaces.size).toBe(1);
      expect(worker.fontFaces.has(oldFace!)).toBe(false);
      expect(events).toHaveLength(4);
      unsubscribe();
      const refused = await client.edit({ ...envelope, seq: 3, payload: { ...envelope.payload, faces: [{ family: 'Bad', data: new Uint8Array(24) }] } });
      expect(refused.outcomes[0]?.status).toBe('refused');
      expect(refused.frame?.payload.fontEnvironment?.revision).toBe(2);
      expect(events).toHaveLength(4);
    } finally {
      client.destroy();
      expect(worker.fontFaces.size).toBe(0);
    }
  }, TIMEOUT);
}

test('setFontEnvironment shapes and outlines the requested family with the synthetic WOFF2 face', async () => {
  const fixture = (extension: string) => new Uint8Array(readFileSync(new URL(
    `../../../../crates/betteroffice-fonts/tests/fixtures/Synthetic-Regular.${extension}`, import.meta.url,
  )));
  const reference = await createResidentEngineSession();
  const worker = startWorker();
  const client = new ResidentEngineWorkerClient(worker);
  const family = 'Synthetic';
  const chains = { 'synthetic|0|0': [0] };
  try {
    const fontId = reference.registerFont(fixture('ttf'));
    await client.openSource({ document: { package: { document: { content: [{ type: 'paragraph', content: [{
      type: 'run', formatting: { fontFamily: { ascii: family, hAnsi: family } }, content: [{ type: 'text', text: 'AB' }],
    }] }] } } } });
    const initial = await client.commandInit({
      session: 'synthetic-font-worker', incarnation: 1, epoch: 1, readOnly: true,
      fonts: [font('ttf')], fontRegistrationSlots: true, layoutWithRegions: true, layoutRevision: 1, displayWindow: [0, 1],
      layoutInput: JSON.stringify({ bodyStory: 'body', regions: { sections: [{ properties: {} }] }, renderEnv: {},
        measurement: { defaults: { fontSize: 11, fontFamily: family }, fontChains: chains, authoritativeShaping: true } }),
      extras: JSON.stringify({ fontChains: chains }),
    });
    const ack = await client.edit({
      session: initial.session, incarnation: initial.incarnation, seq: 1, basis: { epoch: initial.epoch, version: initial.version },
      kind: 'setFontEnvironment', payload: { faces: [{ family, data: fixture('woff2') }], chains, families: [family] },
    });
    expect(ack.outcomes[0]?.status).toBe('noop');
    const frame = (await client.requestFullFrame()).frame!;
    const runs = [...(frame.payload.pageFrames ?? []), frame.payload.frame]
      .filter(bytes => bytes.byteLength > 0)
      .flatMap(bytes => decodeFrameDelta(bytes).operations)
      .flatMap(operation => operation.kind === 'upsert' ? operation.page.primitives : [])
      .filter(primitive => primitive.kind === 'glyphRun' && primitive.text === 'AB');
    expect(runs.length).toBeGreaterThan(0);
    for (const run of runs) {
      expect(run.glyphs.map(glyph => glyph.id)).toEqual([2, 3]);
      for (const glyph of run.glyphs) {
        expect(glyph.advance).toBeCloseTo(run.size * 0.6, 1);
        expect(worker.sessions[0]!.outlineGlyphJson(run.fontId, glyph.id)).toEqual(reference.outlineGlyphJson(fontId, glyph.id));
      }
    }
  } finally {
    client.destroy();
    reference.destroy();
  }
}, TIMEOUT);

test('decoded worker fonts stay in their owning measurement session', async () => {
  const { createResidentEngineSession } = await import('./residentEngineSession');
  const first = await createResidentEngineSession();
  const second = await createResidentEngineSession();
  try {
    const decoded = first.decodeFont(font('woff2'));
    const id = first.registerFont(decoded);
    expect(first.outlineGlyphJson(id, 1)).toBeDefined();
    expect(() => second.outlineGlyphJson(id, 1)).toThrow();
  } finally {
    first.destroy();
    second.destroy();
  }
}, TIMEOUT);

test('commands that may need new fonts: fallback script text, reformatting and remote merges, never bytes alone', () => {
  expect(commandMayNeedNewFonts('insertText', { text: 'A' })).toBe(false);
  expect(commandMayNeedNewFonts('insertText', { text: 'B' })).toBe(false);
  expect(commandMayNeedNewFonts('applyEdits', { request: { steps: [{ op: 'insertText', text: 'Ω' }] } })).toBe(false);
  expect(commandMayNeedNewFonts('insertImage', { image: { data: Uint8Array.of(65) } })).toBe(false);
  expect(commandMayNeedNewFonts('insertText', { text: 'plain caf\u00e9' })).toBe(false);
  expect(commandMayNeedNewFonts('deleteBackward', {})).toBe(false);
  for (const text of ['\u65e5\u672c', '\u304b', '\ud55c', '\u05d0', '\u0627', '\u{20000}']) {
    expect(commandMayNeedNewFonts('insertText', { text })).toBe(true);
  }
  expect(commandMayNeedNewFonts('applyEdits', { request: { steps: [{ op: 'insertText', text: '\u4e2d' }] } })).toBe(true);
  expect(commandMayNeedNewFonts('applyEdits', { request: { steps: [{ op: 'insertText', text: 'abc' }] } })).toBe(false);
  expect(commandMayNeedNewFonts('applyEdits', { request: { steps: [{ op: 'setParagraphStyle', target: { paraId: 'a' }, styleId: 'Heading1' }] } })).toBe(true);
  expect(commandMayNeedNewFonts('applyEdits', { request: { steps: [{ op: 'insertParagraphs', paragraphs: [{ text: 'a', styleId: 'Title' }] }] } })).toBe(true);
  for (const kind of ['pasteFragment', 'undo', 'redo', 'toggleMark', 'formatRange', 'acceptRevision', 'rejectRevision', 'setProposalStates',
    'applyRemoteUpdate', 'applyRemoteUpdateChunks', 'collabPipe']) {
    expect(commandMayNeedNewFonts(kind, {})).toBe(true);
  }
  const japanese = new TextEncoder().encode('\u65e5\u672c');
  expect(commandMayNeedNewFonts('insertImage', { image: { data: japanese, buffer: japanese.buffer } })).toBe(false);
  expect(commandMayNeedNewFonts('setFontEnvironment', { families: ['\u6e38\u660e\u671d'] })).toBe(false);
  expect(commandMayNeedNewFonts('setRenderEnvironment', { themeColors: { accent1: '\u65e5' }, showHiddenText: true })).toBe(false);
});
