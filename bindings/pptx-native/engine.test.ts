import initPreflight, { font_preflight as wasmFontPreflight } from '../../packages/pptx/src/wasm/generated/preflight/pptx_preflight.js';
import { fontPreflightFixture } from '../../packages/pptx/src/wasm/__fixtures__/fontPreflight';
import { readFileSync } from 'node:fs';
import { beforeAll, describe, expect, test } from 'bun:test';
import JSZip from 'jszip';
import initWasm, * as wasm from '../../packages/pptx/src/wasm/generated/pptx_wasm.js';
import type { SlideDisplayList } from '../../packages/pptx/src/types';
import { expectSavedPartsEqual } from '../native-parity';
import { expectFontFace, fontCases, fontErrorCases } from '../font-fixtures';
import { anchors } from '../engine-parity/pptxAnchors';
import { deckSnapshot, sessionMetadata } from '../engine-parity/pptxDeck';
import { applyUpdate, runCommand } from '../engine-parity/pptxEdits';
import { hitTest, hitTestSlide, layoutSlide, previewShapeRect, requestedFontFaces, snapshotWithLayoutKeys } from '../engine-parity/pptxMessages';

type Engine = Pick<typeof wasm,
  | 'PptxDocument'
  | 'PptxRenderer'
  | 'parsePptxJson'
  | 'parsePptxJsonWithoutMedia'
  | 'exportPptxStructuredJson'
  | 'exportPptxMarkdownJson'
  | 'renderPptxMarkdownJson'
  | 'rendererVersion'
  | 'decodeTiffPng'
  | 'decodeFontFace'
>;

const native = require('./index.js') as Engine & { compileSlideJson(slideJson: string): string; engineVersion(): string };
const fixture = readFileSync(new URL('../../apps/demo/public/betteroffice-demo.pptx', import.meta.url));
const bytes = () => new Uint8Array(fixture);
const normalized = (json: string): unknown => JSON.parse(json.replace(/[0-9a-f]{16}-\d+/g, '<version>'));

type Snapshot = {
  slides: { id: string; shapes: {
    id: string; x: number; y: number; width: number; height: number; textStories: { id: string }[];
  }[] }[];
};

let wasmMemory: WebAssembly.Memory;

beforeAll(async () => {
  await initPreflight({
    module_or_path: readFileSync(new URL('../../packages/pptx/src/wasm/generated/preflight/pptx_preflight_bg.wasm', import.meta.url)),
  });
  ({ memory: wasmMemory } = await initWasm({
    module_or_path: readFileSync(new URL('../../packages/pptx/src/wasm/generated/pptx_wasm_bg.wasm', import.meta.url)),
  }));
});

function storyId(doc: wasm.PptxDocument): string {
  const snapshot = JSON.parse(deckSnapshot(doc)) as Snapshot;
  const story = snapshot.slides.flatMap((slide) => slide.shapes)
    .flatMap((shape) => shape.textStories)[0];
  expect(story).toBeDefined();
  return story.id;
}

function expectPlainBytes(value: Uint8Array) {
  expect(value).toBeInstanceOf(Uint8Array);
  expect(Buffer.isBuffer(value)).toBe(false);
  expect(Object.getPrototypeOf(value)).toBe(Uint8Array.prototype);
  expect(value.byteOffset).toBe(0);
  expect(value.buffer.byteLength).toBe(value.byteLength);
}

function caughtValue(call: () => unknown): unknown {
  try {
    call();
  } catch (error) {
    return error;
  }
  throw new Error('Expected the engine call to throw');
}

function expectThrownParity(wasmCall: () => unknown, nativeCall: () => unknown): unknown {
  const expected = caughtValue(wasmCall);
  const actual = caughtValue(nativeCall);
  expect(typeof actual).toBe(typeof expected);
  expect(actual instanceof Error).toBe(expected instanceof Error);
  if (actual instanceof Error && expected instanceof Error) {
    expect(actual.name).toBe(expected.name);
    expect(actual.message).toBe(expected.message);
    expect((actual as Error & { code?: string }).code)
      .toBe((expected as Error & { code?: string }).code);
  } else {
    expect(actual).toBe(expected);
  }
  return actual;
}

test('linked font decoder returns known answers and matching native and wasm errors', () => {
  expect(typeof wasm.decodeFontFace).toBe('function');
  expect(typeof native.decodeFontFace).toBe('function');
  for (const entry of fontCases()) {
    const expected = wasm.decodeFontFace(entry.bytes, entry.codec, entry.dict, entry.maxOutput);
    const actual = native.decodeFontFace(entry.bytes, entry.codec, entry.dict, entry.maxOutput);
    expectFontFace(expected, entry);
    expectFontFace(actual, entry);
    expectPlainBytes(expected.font);
    expectPlainBytes(actual.font);
    expect(actual.font).toEqual(expected.font);
    expect(actual.payload).toEqual(expected.payload);
    expect('payload' in expected).toBe(entry.payload !== undefined);
    if (expected.payload && actual.payload) {
      expectPlainBytes(expected.payload);
      expectPlainBytes(actual.payload);
    }
  }
  for (const entry of fontErrorCases()) {
    const expected = caughtValue(() => wasm.decodeFontFace(entry.bytes, entry.codec, entry.dict, entry.maxOutput));
    const actual = caughtValue(() => native.decodeFontFace(entry.bytes, entry.codec, entry.dict, entry.maxOutput));
    expect(expected).toBeInstanceOf(Error);
    expect(actual).toBeInstanceOf(Error);
    expect(expected).toMatchObject({ name: 'Error', message: entry.message });
    expect(actual).toMatchObject({ name: 'Error', message: entry.message });
    expect('code' in (actual as Error)).toBe('code' in (expected as Error));
  }
});

function runScript(engine: Engine) {
  const doc = engine.PptxDocument.openCollaborative(bytes(), 7);
  const other = engine.PptxDocument.openCollaborative(bytes(), 8);
  const renderer = new engine.PptxRenderer();
  try {
    expect(doc.clientId).toBe(7);
    const snapshot = deckSnapshot(doc);
    const metadata = sessionMetadata(doc);
    const content = doc.readContentJson('{}');
    const id = storyId(doc);
    const story = runCommand(doc, 'story', { storyId: id });
    const withKeys = snapshotWithLayoutKeys(renderer, doc);
    const slides = (JSON.parse(snapshot) as Snapshot).slides;
    const shape = slides[0]!.shapes[0]!;
    const preview = previewShapeRect(renderer, doc, {
      slideId: slides[0]!.id, shapeId: shape.id,
      x: shape.x + 1000, y: shape.y + 2000, width: shape.width + 3000, height: shape.height + 4000,
    });
    expect(normalized(deckSnapshot(doc))).toEqual(normalized(snapshot));
    const layouts = slides.map((slide, index) => {
      const layout = layoutSlide(renderer, doc, index);
      const hit = hitTest(renderer, 40.5, 40.25);
      const key = renderer.slideLayoutKey(doc, index);
      const active = renderer.setActiveSlide(doc, slide.id, key);
      expect(active).toBe(true);
      const slideHit = hitTestSlide(renderer, doc, slide.id, 40.5, 40.25);
      return { layout: normalized(layout), hit: normalized(hit), key, active, slideHit: normalized(slideHit) };
    });
    const { anchorCaret, resolveCaret } = anchors(doc);
    const anchor = anchorCaret(doc as never, id, 0);
    const resolved = resolveCaret(doc as never, anchor);
    expect(resolved).toBe(0);
    doc.startUpdateObservation();
    const edited = runCommand(doc, 'insertText', { storyId: id, index: 0, text: 'Parity ' });
    const movedAnchor = resolveCaret(doc as never, anchor);
    const drained = doc.drainUpdateEvent();
    expect(drained.byteLength).toBeGreaterThan(1);
    expect(drained[0]).toBe(0);
    expect(doc.drainUpdateEvent().byteLength).toBe(0);
    const stateVector = doc.encodeStateVector();
    const update = doc.encodeStateAsUpdate();
    const diff = doc.encodeDiff(new Uint8Array([0]));
    const applied = applyUpdate(other, update);
    expect(normalized(deckSnapshot(other))).toEqual(normalized(deckSnapshot(doc)));
    const structured = doc.exportStructuredJson('{}');
    const markdown = doc.exportMarkdownJson('{}');
    const saved = renderer.saveBytes(doc);
    const undone = runCommand(doc, 'undo', {});
    const restoredAnchor = resolveCaret(doc as never, anchor);
    expect(restoredAnchor).toBe(0);
    const undoVector = doc.encodeStateVector();
    const undoUpdate = doc.encodeStateAsUpdate();
    return {
      json: {
        snapshot: normalized(snapshot), metadata: normalized(metadata), content: normalized(content),
        story: normalized(story), withKeys: normalized(withKeys), preview: normalized(preview), layouts,
        anchor, resolved, movedAnchor,
        edited: normalized(edited), applied: normalized(applied),
        structured: normalized(structured), markdown: normalized(markdown), undone: normalized(undone),
        restoredAnchor,
      },
      drained, stateVector, update, diff, undoVector, undoUpdate, saved,
    };
  } finally {
    renderer.free();
    other.free();
    doc.free();
  }
}

function runOpens(engine: Engine) {
  const source = bytes();
  const baseline = engine.PptxDocument.openReplayBaseline(source, 7);
  const documents = [baseline];
  try {
    const update = baseline.encodeStateAsUpdate();
    const identity = baseline.peerHydrationJson('[]');
    const peer = engine.PptxDocument.openPeerDeckJson(source, identity);
    documents.push(peer);
    peer.registerPeerFontsJson('[]');
    peer.adoptPeerIdentity();
    expect(peer.documentVersion()).toBe(baseline.documentVersion());
    const updatedPeer = engine.PptxDocument.openPeerDeckJson(source, identity, update);
    documents.push(updatedPeer);
    updatedPeer.registerPeerFontsJson('[]');
    updatedPeer.adoptPeerIdentity();
    const joined = engine.PptxDocument.openCollaborativeFromUpdate(update, 8, source);
    documents.push(joined);
    const bare = engine.PptxDocument.openCollaborativeFromUpdate(update, 9);
    documents.push(bare);
    const replay = engine.PptxDocument.openReplayBaseline(source, 10, update);
    documents.push(replay);
    const defaultReplay = engine.PptxDocument.openReplayBaseline(source);
    documents.push(defaultReplay);
    const nullReplay = engine.PptxDocument.openReplayBaseline(source, null, null);
    documents.push(nullReplay);
    return documents.map((doc) => ({
      snapshot: normalized(deckSnapshot(doc)), clientId: doc.clientId,
      mode: doc.undoCaptureMode(), version: normalized(JSON.stringify(doc.documentVersion())),
    }));
  } finally {
    for (const doc of documents) doc.free();
  }
}

describe('pptx native engine parity', () => {
  test('wasm and native run the same synchronous script', async () => {
    const expected = runScript(wasm);
    const actual = runScript(native);
    expect(actual.json).toEqual(expected.json);
    for (const key of ['drained', 'stateVector', 'update', 'diff', 'undoVector', 'undoUpdate'] as const) {
      expectPlainBytes(actual[key]);
      expect(actual[key]).toEqual(expected[key]);
    }
    expectPlainBytes(actual.saved);
    await expectSavedPartsEqual(actual.saved, expected.saved);
  });

  test('static opens preserve arguments, optional inputs and peer identity', () => {
    expect(runOpens(native)).toEqual(runOpens(wasm));
  });

  test('free functions return identical results', () => {
    const run = (engine: Engine) => {
      const parsed = engine.parsePptxJson(bytes());
      const metadata = engine.parsePptxJsonWithoutMedia(bytes());
      const structured = engine.exportPptxStructuredJson(bytes(), '{}');
      const markdown = engine.exportPptxMarkdownJson(bytes(), '{}');
      const rendered = engine.renderPptxMarkdownJson(JSON.stringify(JSON.parse(structured).content), '{}');
      return [parsed, metadata, structured, markdown, rendered].map(normalized);
    };
    expect(run(native)).toEqual(run(wasm));
    const failure = expectThrownParity(
      () => wasm.decodeTiffPng(new Uint8Array([1, 2, 3])),
      () => native.decodeTiffPng(new Uint8Array([1, 2, 3])),
    );
    expect(typeof failure).toBe('string');
  });

  test('compiles a slide given as JSON', () => {
    const compiled = JSON.parse(native.compileSlideJson(JSON.stringify({ widthPx: 960, heightPx: 540, shapes: [] })));
    expect(compiled).toMatchObject({ width: 960, height: 540, background: { color: '#ffffff' }, primitives: [] });
  });

  test('requested font faces match for the deck, each slide and an unknown slide', () => {
    const run = (engine: Engine) => {
      const doc = engine.PptxDocument.openCollaborative(bytes(), 7);
      const renderer = new engine.PptxRenderer();
      try {
        const slides = (JSON.parse(deckSnapshot(doc)) as Snapshot).slides;
        const deck = requestedFontFaces(renderer, doc);
        expect(JSON.parse(deck).length).toBeGreaterThan(0);
        const perSlide = slides.map((slide) => requestedFontFaces(renderer, doc, slide.id));
        return { deck, perSlide };
      } finally {
        renderer.free();
        doc.free();
      }
    };
    expect(run(native)).toEqual(run(wasm));
    const wasmDoc = wasm.PptxDocument.openCollaborative(bytes(), 7);
    const nativeDoc = native.PptxDocument.openCollaborative(bytes(), 7);
    const wasmRenderer = new wasm.PptxRenderer();
    const nativeRenderer = new native.PptxRenderer();
    try {
      expectThrownParity(
        () => requestedFontFaces(wasmRenderer, wasmDoc, 'missing-slide'),
        () => requestedFontFaces(nativeRenderer, nativeDoc, 'missing-slide'),
      );
    } finally {
      wasmRenderer.free();
      nativeRenderer.free();
      wasmDoc.free();
      nativeDoc.free();
    }
  });

  test('requested script coverage fields match native and wasm for a synthetic deck', async () => {
    const zip = new JSZip();
    const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const ns = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${rel}"`;
    zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>');
    zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`);
    zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>`);
    zip.file('ppt/_rels/presentation.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/slide" Target="slides/slide1.xml"/></Relationships>`);
    const faces = [
      { family: 'BIZ UD明朝', bold: true, italic: true, text: '日本語かな', scripts: ['cjk-jp'] },
      { family: 'Unknown Indic', bold: true, italic: false, text: 'नमस्ते', scripts: ['devanagari'] },
      { family: 'Calibri', bold: false, italic: false, text: 'Latin 日本語かな', scripts: ['cjk-jp'] },
    ];
    const shapes = faces.map((face, index) => `<p:sp><p:nvSpPr><p:cNvPr id="${index + 2}" name="Text ${index}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="${index * 1200000}"/><a:ext cx="6000000" cy="1200000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr b="${Number(face.bold)}" i="${Number(face.italic)}"><a:latin typeface="${face.family}"/></a:rPr><a:t>${face.text}</a:t></a:r></a:p></p:txBody></p:sp>`).join('');
    zip.file('ppt/slides/slide1.xml', `<p:sld ${ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes}</p:spTree></p:cSld></p:sld>`);
    const input = await zip.generateAsync({ type: 'uint8array' });
    const run = (engine: Engine) => {
      const doc = engine.PptxDocument.openCollaborative(input.slice(), 7);
      const renderer = new engine.PptxRenderer();
      try {
        const slide = (JSON.parse(deckSnapshot(doc)) as Snapshot).slides[0];
        const deck = JSON.parse(requestedFontFaces(renderer, doc));
        expect(deck).toEqual(faces.map(({ text: _text, ...face }) => face));
        expect(JSON.parse(requestedFontFaces(renderer, doc, slide.id))).toEqual(deck);
        return deck;
      } finally {
        renderer.free();
        doc.free();
      }
    };
    expect(run(native)).toEqual(run(wasm));
  });

  test('text typed at the end of a run with explicit default formatting stays in that run on native and wasm', async () => {
    const zip = new JSZip();
    const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const ns = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${rel}"`;
    zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>');
    zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`);
    zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>`);
    zip.file('ppt/_rels/presentation.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/slide" Target="slides/slide1.xml"/></Relationships>`);
    const paragraph = '<a:p><a:r><a:rPr lang="en-US" sz="1800" b="0" i="0" u="none" strike="noStrike" baseline="0" dirty="0"><a:latin typeface="Arial"/></a:rPr><a:t>Hello</a:t></a:r><a:endParaRPr lang="en-GB" dirty="0"/></a:p>';
    const slide = `<p:sld ${ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="6000000" cy="1200000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${paragraph}</p:txBody></p:sp></p:spTree></p:cSld></p:sld>`;
    zip.file('ppt/slides/slide1.xml', slide);
    const input = await zip.generateAsync({ type: 'uint8array' });
    type Story = { id: string; paragraphs: { runs: { text: string; style: unknown }[] }[] };
    const run = (engine: Engine) => {
      const doc = engine.PptxDocument.openCollaborative(input.slice(), 7);
      try {
        const snapshot = JSON.parse(deckSnapshot(doc)) as { slides: { shapes: { textStories: Story[] }[] }[] };
        const story = snapshot.slides[0]!.shapes.flatMap((shape) => shape.textStories)[0]!;
        expect(story.paragraphs.map((entry) => entry.runs.map((item) => item.text))).toEqual([['Hello']]);
        runCommand(doc, 'insertText', { storyId: story.id, index: 5, text: '_X_', style: story.paragraphs[0]!.runs[0]!.style });
        return doc.saveBytes();
      } finally {
        doc.free();
      }
    };
    const savedSlide = async (zipped: Uint8Array) => (await JSZip.loadAsync(zipped)).file('ppt/slides/slide1.xml')!.async('string');
    const expected = slide.replace('<a:t>Hello</a:t>', '<a:t>Hello_X_</a:t>');
    expect(await savedSlide(run(wasm))).toBe(expected);
    expect(await savedSlide(run(native))).toBe(expected);
  });

  test('browser coverage fallback is opt-in and toggles equally in native and wasm', () => {
    const font = readFileSync(new URL('../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
    const run = (engine: Engine) => {
      const doc = engine.PptxDocument.openCollaborative(bytes(), 7);
      const renderer = new engine.PptxRenderer();
      try {
        const slideId = (JSON.parse(deckSnapshot(doc)) as Snapshot).slides[0].id;
        const { shapeId } = JSON.parse(runCommand(doc, 'addTextBox', { slideId, draft: {
          name: 'Coverage', rect: { x: 100000, y: 100000, width: 3000000, height: 1000000 },
          text: 'A👩‍💻हB', style: { fontFamily: 'Arial', fontSizePt: 18, color: '#000000' },
        } })) as { shapeId: string };
        const fontId = renderer.registerFont('Arial', false, false, new Uint8Array(font));
        const layout = () => {
          const list = JSON.parse(layoutSlide(renderer, doc, 0)) as SlideDisplayList;
          return list.primitives.filter((primitive) => primitive.kind === 'textBox' && primitive.shapeId === shapeId)
            .flatMap((box) => box.kind === 'textBox' ? box.lines.flatMap((line) => line.runs) : []);
        };
        const initial = layout();
        expect(initial.map((piece) => piece.text).join('')).toBe('A👩‍💻हB');
        expect(initial.every((piece) => piece.fontId === fontId)).toBe(true);
        const originalKey = renderer.slideLayoutKey(doc, 0);
        renderer.setBrowserCoverageFallback(false);
        expect(renderer.slideLayoutKey(doc, 0)).toBe(originalKey);
        renderer.setBrowserCoverageFallback(true);
        const enabledKey = renderer.slideLayoutKey(doc, 0);
        expect(enabledKey).not.toBe(originalKey);
        expect(renderer.setActiveSlide(doc, slideId, originalKey)).toBe(false);
        const enabled = layout();
        expect(enabled.some((piece) => piece.fontId === 0xffffffff)).toBe(true);
        expect(enabled.map((piece) => piece.text).join('')).toBe('A👩‍💻हB');
        renderer.setBrowserCoverageFallback(true);
        expect(renderer.slideLayoutKey(doc, 0)).toBe(enabledKey);
        renderer.setBrowserCoverageFallback(false);
        expect(renderer.slideLayoutKey(doc, 0)).not.toBe(enabledKey);
        expect(layout()).toEqual(initial);
        return [initial, enabled].map((pieces) => pieces.map(({ text, start, end, fontId }) => ({ text, start, end, fontId })));
      } finally {
        renderer.free();
        doc.free();
      }
    };
    expect(run(native)).toEqual(run(wasm));
  });

  test('paragraph language spans match native and wasm with utf16 offsets across coalesced runs', async () => {
    const zip = new JSZip();
    const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const ns = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${rel}"`;
    zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>');
    zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`);
    zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>`);
    zip.file('ppt/_rels/presentation.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/slide" Target="slides/slide1.xml"/></Relationships>`);
    const runs = [['A😀 ', 'en-US'], ['hello ', 'en-US'], ['salut', 'fr-FR']]
      .map(([text, lang]) => `<a:r><a:rPr lang="${lang}"/><a:t>${text}</a:t></a:r>`).join('');
    zip.file('ppt/slides/slide1.xml', `<p:sld ${ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Languages"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="8000000" cy="1200000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p>${runs}</a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`);
    const input = await zip.generateAsync({ type: 'uint8array' });
    const font = new Uint8Array(readFileSync(new URL('../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
    const run = (engine: Engine) => {
      const doc = engine.PptxDocument.openCollaborative(input.slice(), 7);
      const renderer = new engine.PptxRenderer();
      try {
        renderer.registerFont('Arial', false, false, font);
        const list = JSON.parse(layoutSlide(renderer, doc, 0)) as SlideDisplayList;
        const paragraphs = list.primitives.flatMap((primitive) => primitive.kind === 'textBox' ? primitive.paragraphs : []);
        expect(paragraphs).toHaveLength(1);
        expect(paragraphs[0]!.runs.map((run) => run.text).join('')).toBe('A😀 hello salut');
        expect(paragraphs[0]!.languages).toEqual([
          { start: 0, end: 10, lang: 'en-US' }, { start: 10, end: 15, lang: 'fr-FR' },
        ]);
        return paragraphs.map((paragraph) => paragraph.languages);
      } finally {
        renderer.free();
        doc.free();
      }
    };
    expect(run(native)).toEqual(run(wasm));
  });

  test('paragraph links match native and wasm for external and slide targets', async () => {
    const zip = new JSZip();
    const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const ns = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${rel}"`;
    zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/><Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/><Override PartName="/ppt/slides/slide3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>');
    zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`);
    zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/><p:sldId id="258" r:id="rId3"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>`);
    zip.file('ppt/_rels/presentation.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/slide" Target="slides/slide1.xml"/><Relationship Id="rId2" Type="${rel}/slide" Target="slides/slide2.xml"/><Relationship Id="rId3" Type="${rel}/slide" Target="slides/slide3.xml"/></Relationships>`);
    const runs = '<a:r><a:rPr><a:hlinkClick r:id="url"/></a:rPr><a:t>Read</a:t></a:r><a:r><a:t> </a:t></a:r><a:r><a:rPr><a:hlinkClick r:id="third" action="ppaction://hlinksldjump"/></a:rPr><a:t>third</a:t></a:r>';
    zip.file('ppt/slides/_rels/slide1.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="url" Type="${rel}/hyperlink" Target="https://example.test/docs" TargetMode="External"/><Relationship Id="third" Type="${rel}/slide" Target="slide3.xml"/></Relationships>`);
    for (const index of [2, 3]) zip.file(`ppt/slides/slide${index}.xml`, `<p:sld ${ns}><p:cSld><p:spTree/></p:cSld></p:sld>`);
    zip.file('ppt/slides/slide1.xml', `<p:sld ${ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Links"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="8000000" cy="1200000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p>${runs}</a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`);
    const input = await zip.generateAsync({ type: 'uint8array' });
    const font = new Uint8Array(readFileSync(new URL('../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
    const run = (engine: Engine) => {
      const doc = engine.PptxDocument.openCollaborative(input.slice(), 7);
      const renderer = new engine.PptxRenderer();
      try {
        renderer.registerFont('Arial', false, false, font);
        const list = JSON.parse(layoutSlide(renderer, doc, 0)) as SlideDisplayList;
        const paragraphs = list.primitives.flatMap((primitive) => primitive.kind === 'textBox' ? primitive.paragraphs : []);
        expect(paragraphs).toHaveLength(1);
        expect(paragraphs[0]!.runs.map((run) => run.text).join('')).toBe('Read third');
        expect(paragraphs[0]!.links).toEqual([
          { start: 0, end: 4, target: { kind: 'url', href: 'https://example.test/docs' } },
          { start: 5, end: 10, target: { kind: 'slide', index: 2 } },
        ]);
        return paragraphs.map((paragraph) => paragraph.links);
      } finally {
        renderer.free();
        doc.free();
      }
    };
    expect(run(native)).toEqual(run(wasm));
  });

  test('link span budgets keep 1024 links identically in native and wasm', async () => {
    const zip = new JSZip();
    const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const ns = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${rel}"`;
    zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>');
    zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`);
    zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>`);
    zip.file('ppt/_rels/presentation.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/slide" Target="slides/slide1.xml"/></Relationships>`);
    const ids = Array.from({ length: 1_025 }, (_, index) => `link${index}`);
    const runs = ids.map((id) => `<a:r><a:rPr><a:hlinkClick r:id="${id}"/></a:rPr><a:t>x</a:t></a:r>`).join('');
    zip.file('ppt/slides/_rels/slide1.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${ids.map((id) => `<Relationship Id="${id}" Type="${rel}/hyperlink" Target="https://example.test/${id}" TargetMode="External"/>`).join('')}</Relationships>`);
    zip.file('ppt/slides/slide1.xml', `<p:sld ${ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Links"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="8000000" cy="1200000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p>${runs}</a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`);
    const input = await zip.generateAsync({ type: 'uint8array' });
    const font = new Uint8Array(readFileSync(new URL('../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
    const run = (engine: Engine) => {
      const doc = engine.PptxDocument.openCollaborative(input.slice(), 7);
      const renderer = new engine.PptxRenderer();
      try {
        renderer.registerFont('Arial', false, false, font);
        const list = JSON.parse(layoutSlide(renderer, doc, 0)) as SlideDisplayList;
        const paragraphs = list.primitives.flatMap((primitive) => primitive.kind === 'textBox' ? primitive.paragraphs : []);
        expect(paragraphs).toHaveLength(1);
        expect(paragraphs[0]!.runs.map((run) => run.text).join('')).toBe('x'.repeat(1_025));
        const links = paragraphs.flatMap((paragraph) => paragraph.links ?? []);
        expect(links).toHaveLength(1_024);
        expect(links[0]).toEqual({ start: 0, end: 1, target: { kind: 'url', href: 'https://example.test/link0' } });
        expect(links[1_023]).toEqual({ start: 1_023, end: 1_024, target: { kind: 'url', href: 'https://example.test/link1023' } });
        return links;
      } finally {
        renderer.free();
        doc.free();
      }
    };
    expect(run(native)).toEqual(run(wasm));
  });

  test('table grids match native and wasm with spans, headers and cell ranges', async () => {
    const zip = new JSZip();
    const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const ns = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${rel}"`;
    zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>');
    zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="ppt/presentation.xml"/></Relationships>`);
    zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>`);
    zip.file('ppt/_rels/presentation.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/slide" Target="slides/slide1.xml"/></Relationships>`);
    const cell = (attributes: string, text: string) => `<a:tc${attributes}><a:txBody><a:bodyPr/><a:lstStyle/>${text ? `<a:p><a:r><a:t>${text}</a:t></a:r></a:p>` : '<a:p/>'}</a:txBody><a:tcPr/></a:tc>`;
    const rows = [
      [cell(' gridSpan="2"', 'Region'), cell(' hMerge="1"', ''), cell('', 'Total')],
      [cell(' rowSpan="2"', 'North'), cell('', 'Q1'), cell('', '')],
      [cell(' vMerge="1"', ''), cell('', 'Q2'), cell('', '9')],
    ].map((cells) => `<a:tr h="400000">${cells.join('')}</a:tr>`).join('');
    const table = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="6000000" cy="1200000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" firstCol="1"/><a:tblGrid>${'<a:gridCol w="2000000"/>'.repeat(3)}</a:tblGrid>${rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
    zip.file('ppt/slides/slide1.xml', `<p:sld ${ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${table}</p:spTree></p:cSld></p:sld>`);
    const input = await zip.generateAsync({ type: 'uint8array' });
    const font = new Uint8Array(readFileSync(new URL('../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
    const run = (engine: Engine) => {
      const doc = engine.PptxDocument.openCollaborative(input.slice(), 7);
      const renderer = new engine.PptxRenderer();
      try {
        renderer.registerFont('Arial', false, false, font);
        const list = JSON.parse(layoutSlide(renderer, doc, 0)) as SlideDisplayList;
        const tables = list.primitives.flatMap((primitive) => primitive.kind === 'table' ? [primitive] : []);
        expect(tables).toHaveLength(1);
        const grid = tables[0]!.grid;
        expect(grid).toBeDefined();
        expect({ rows: grid!.rows, columns: grid!.columns }).toEqual({ rows: 3, columns: 3 });
        expect(grid!.cells.map(({ primitives: _range, ...cell }) => cell)).toEqual([
          { row: 0, column: 0, rowSpan: 1, columnSpan: 2, header: 'column' },
          { row: 0, column: 2, rowSpan: 1, columnSpan: 1, header: 'column' },
          { row: 1, column: 0, rowSpan: 2, columnSpan: 1, header: 'row' },
          { row: 1, column: 1, rowSpan: 1, columnSpan: 1 },
          { row: 1, column: 2, rowSpan: 1, columnSpan: 1 },
          { row: 2, column: 1, rowSpan: 1, columnSpan: 1 },
          { row: 2, column: 2, rowSpan: 1, columnSpan: 1 },
        ]);
        return grid;
      } finally {
        renderer.free();
        doc.free();
      }
    };
    expect(run(native)).toEqual(run(wasm));
  });

  test('chart data matches native and wasm for a chart with two series', () => {
    const input = new Uint8Array(readFileSync(new URL('../../crates/pptx-render/tests/fixtures/data-labels.pptx', import.meta.url)));
    const font = new Uint8Array(readFileSync(new URL('../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url)));
    const run = (engine: Engine) => {
      const doc = engine.PptxDocument.openCollaborative(input.slice(), 7);
      const renderer = new engine.PptxRenderer();
      try {
        renderer.registerFont('Arial', false, false, font);
        const list = JSON.parse(layoutSlide(renderer, doc, 0)) as SlideDisplayList;
        const charts = list.primitives.flatMap((primitive) => primitive.kind === 'chart' ? [primitive] : []);
        expect(charts).toHaveLength(1);
        expect(charts[0]!.data).toEqual({
          categories: ['Q1', 'Q2', 'Q3'],
          series: [{ name: 'North', values: ['12', '19', '7'] }, { name: 'South', values: ['8', '14', '21'] }],
        });
        return charts[0]!.data;
      } finally {
        renderer.free();
        doc.free();
      }
    };
    expect(run(native)).toEqual(run(wasm));
  });

  test('native versions differ between sessions opened from the same bytes and client id', () => {
    const first = native.PptxDocument.openCollaborative(bytes(), 7);
    const second = native.PptxDocument.openCollaborative(bytes(), 7);
    try {
      expect(first.documentVersion()).toMatch(/^[0-9a-f]{16}-\d+$/);
      expect(second.documentVersion()).toMatch(/^[0-9a-f]{16}-\d+$/);
      expect(first.documentVersion()).not.toBe(second.documentVersion());
    } finally {
      first.free();
      second.free();
    }
  });

  test('message, decode and peer errors throw the same values', () => {
    const wasmDoc = wasm.PptxDocument.openCollaborative(bytes(), 7);
    const nativeDoc = native.PptxDocument.openCollaborative(bytes(), 7);
    try {
      expect(typeof expectThrownParity(
        () => runCommand(wasmDoc, 'setSlideNotes', { slideId: 'missing', text: 'x' }),
        () => runCommand(nativeDoc, 'setSlideNotes', { slideId: 'missing', text: 'x' }),
      )).toBe('string');
      const decode = expectThrownParity(
        () => wasmDoc.validateEditsJson('{'),
        () => nativeDoc.validateEditsJson('{'),
      );
      expect(decode).toBeInstanceOf(Error);
      expect((decode as Error).name).toBe('PptxEditDecodeError');
      const peer = expectThrownParity(
        () => wasm.PptxDocument.openReplayBaseline(bytes(), 0.5),
        () => native.PptxDocument.openReplayBaseline(bytes(), 0.5),
      );
      expect(peer).toBeInstanceOf(Error);
      expect((peer as Error).name).toBe('PresentationPeerError');
      expect((peer as Error & { code: string }).code).toBe('clientId');
      expect(typeof expectThrownParity(
        () => wasm.PptxDocument.openCollaborative(bytes(), 0),
        () => native.PptxDocument.openCollaborative(bytes(), 0),
      )).toBe('string');
    } finally {
      wasmDoc.free();
      nativeDoc.free();
    }
  });

  test('one face under many names is held once and a face past the budget throws the same typed error', () => {
    const large = new Uint8Array(readFileSync(new URL('../../packages/fonts/assets/Carlito-BoldItalic.ttf', import.meta.url)));
    const small = readFileSync(new URL('../../crates/docx-edit/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
    const face = (index: number) => {
      const bytes = new Uint8Array(small.byteLength + 4);
      bytes.set(small);
      new DataView(bytes.buffer).setUint32(small.byteLength, index, true);
      return bytes;
    };
    const renderers = [new wasm.PptxRenderer(), new native.PptxRenderer()];
    try {
      const ids = renderers.map((renderer) => renderer.registerFont('Carlito', true, true, large));
      const before = wasmMemory.buffer.byteLength;
      for (let index = 0; index < 300; index++) {
        ids.push(...renderers.map((renderer) => renderer.registerFont(`Alias ${index}`, index % 2 === 1, false, large)));
      }
      expect(wasmMemory.buffer.byteLength - before).toBeLessThan(2 * large.byteLength);
      for (let index = 0; index < ids.length; index += 2) expect(ids[index + 1]).toBe(ids[index]);
      for (let index = 1; index < 256; index++) {
        for (const renderer of renderers) renderer.registerFont(`Face ${index}`, false, false, face(index));
      }
      const failure = expectThrownParity(
        () => renderers[0].registerFont('Overflow', false, false, face(256)),
        () => renderers[1].registerFont('Overflow', false, false, face(256)),
      );
      expect(failure).toBeInstanceOf(Error);
      expect((failure as Error).name).toBe('PptxResourceLimitError');
      expect((failure as Error).message).toBe('render resource limit exceeded: more than 256 font faces');
      expectThrownParity(
        () => renderers[0].registerFallbackFont('Overflow', false, false, face(256)),
        () => renderers[1].registerFallbackFont('Overflow', false, false, face(256)),
      );
      for (const renderer of renderers) renderer.registerFallbackFont('Overflow', false, false, face(7));
    } finally {
      for (const renderer of renderers) renderer.free();
    }
  });

  test('structural proposal strip and by-ID layout match wasm', () => {
    const docs = [wasm.PptxDocument.openCollaborative(bytes(), 7), native.PptxDocument.openCollaborative(bytes(), 7)];
    const renderers = [new wasm.PptxRenderer(), new native.PptxRenderer()];
    try {
      const request = JSON.stringify({ agentId: 'parity', edits: [
        { type: 'insertSlide', ref: 'draft', afterSlideId: null },
        { type: 'setSlideNotes', slideId: '@draft', text: 'Review notes' },
      ] });
      expect(normalized(docs[0].validateProposalJson(request))).toEqual(normalized(docs[1].validateProposalJson(request)));
      const proposals = docs.map(doc => JSON.parse(doc.proposeJson(request)));
      const strips = docs.map((doc, index) => JSON.parse(doc.proposalSlideStripJson(proposals[index].id)));
      expect(strips[0]).toEqual(strips[1]);
      expect(strips[0][0]).toMatchObject({ status: 'inserted', liveIndex: null, previewIndex: 0 });
      const diffs = renderers.map((renderer, index) => normalized(renderer.layoutProposalDiffSlideByIdJson(docs[index], proposals[index].id, strips[index][0].slideId)));
      expect(diffs[0]).toEqual(diffs[1]);
    } finally {
      for (const renderer of renderers) renderer.free();
      for (const doc of docs) doc.free();
    }
  });

  test('stale proposal acceptance throws the same string', () => {
    const docs = [wasm.PptxDocument.openCollaborative(bytes(), 7), native.PptxDocument.openCollaborative(bytes(), 7)];
    try {
      const proposals = docs.map((doc) => {
        const id = storyId(doc);
        const proposal = JSON.parse(doc.proposeJson(JSON.stringify({
          agentId: 'parity', edits: [{ type: 'replaceText', storyId: id, start: 0, end: 1, text: 'P' }],
        })));
        runCommand(doc, 'insertText', { storyId: id, index: 0, text: 'Changed ' });
        return proposal.id as string;
      });
      const failure = expectThrownParity(
        () => docs[0].acceptProposalJson(JSON.stringify({ id: proposals[0] })),
        () => docs[1].acceptProposalJson(JSON.stringify({ id: proposals[1] })),
      );
      expect(typeof failure).toBe('string');
      expect(JSON.parse(failure as string).code).toBe('staleProposal');
    } finally {
      for (const doc of docs) doc.free();
    }
  });

  test('metafile SVG display copies match wasm, including a missing part', () => {
    const deck = readFileSync(new URL('../../crates/pptx-render/tests/fixtures/metafile-svg-pictures.pptx', import.meta.url));
    const docs = [wasm.PptxDocument.openCollaborative(new Uint8Array(deck), 7), native.PptxDocument.openCollaborative(new Uint8Array(deck), 7)];
    try {
      const metadata = JSON.parse(native.parsePptxJsonWithoutMedia(new Uint8Array(deck))) as {
        media: { partPath: string }[];
      };
      const parts = [...metadata.media.map((part) => part.partPath), 'missing'];
      const [expected, actual] = docs.map((doc) => parts.map((part) => doc.metafileSvg(part)));
      expect(expected.filter((svg) => svg !== undefined).length).toBeGreaterThan(0);
      expect(actual).toEqual(expected);
      expect(actual.at(-1)).toBeUndefined();
      for (const svg of actual) if (svg) expectPlainBytes(svg);
    } finally {
      for (const doc of docs) doc.free();
    }
  });

  test('native byte results have transferable ArrayBuffers and independent copies', () => {
    const doc = native.PptxDocument.openCollaborative(bytes(), 7);
    const renderer = new native.PptxRenderer();
    try {
      doc.startUpdateObservation();
      runCommand(doc, 'insertText', { storyId: storyId(doc), index: 0, text: 'Bytes ' });
      const drained = doc.drainUpdateEvent();
      const copied = drained.slice();
      const first = drained[0];
      copied[0] ^= 0xff;
      expect(drained[0]).toBe(first);
      const metadata = JSON.parse(native.parsePptxJsonWithoutMedia(bytes())) as {
        media: { partPath: string }[];
      };
      const media = metadata.media.map((part) => doc.mediaBytes(part.partPath));
      for (const value of [
        drained, doc.drainUpdateEvent(), doc.encodeStateVector(), doc.encodeStateAsUpdate(),
        doc.encodeDiff(new Uint8Array([0])), doc.saveBytes(), renderer.saveBytes(doc), ...media,
      ]) {
        expectPlainBytes(value);
        const expected = value.slice();
        const transferred = structuredClone(value, { transfer: [value.buffer as ArrayBuffer] });
        expect(value.byteLength).toBe(0);
        expect(transferred).toEqual(expected);
        expectPlainBytes(transferred);
      }
      expectPlainBytes(doc.encodeStateAsUpdate());
    } finally {
      renderer.free();
      doc.free();
    }
  });

  test('native free drops state and later calls throw Errors', () => {
    const doc = native.PptxDocument.openCollaborative(bytes(), 7);
    const renderer = new native.PptxRenderer();
    doc.free();
    for (const call of [
      () => deckSnapshot(doc), () => doc.clientId, () => doc.documentVersion(),
      () => doc.canUndo(), () => doc.encodeStateVector(), () => runCommand(doc, 'insertText', { storyId: '', index: 0, text: '' }),
      () => doc.clearUpdateObservation(), () => doc.saveBytes(),
      () => layoutSlide(renderer, doc, 0), () => renderer.saveBytes(doc),
      () => renderer.setActiveSlide(doc, 'slide', 'key'),
    ]) {
      const failure = caughtValue(call);
      expect(failure).toBeInstanceOf(Error);
      expect((failure as Error).message).toBe('PptxDocument was freed');
    }
    renderer.free();
    for (const call of [
      () => hitTest(renderer, 0, 0), () => layoutSlide(renderer, doc, 0),
      () => renderer.saveBytes(doc), () => renderer.setActiveSlide(doc, 'slide', 'key'),
      () => renderer.registerFont('Arial', false, false, new Uint8Array()),
      () => renderer.setBrowserCoverageFallback(true),
    ]) {
      const failure = caughtValue(call);
      expect(failure).toBeInstanceOf(Error);
      expect((failure as Error).message).toBe('PptxRenderer was freed');
    }
    doc.free();
    renderer.free();
  });

  test('shared versions match wasm and the binding reports its package version', () => {
    expect(native.PptxDocument.version()).toBe(wasm.PptxDocument.version());
    expect(native.rendererVersion()).toBe(wasm.rendererVersion());
    expect(native.engineVersion()).toBe(require('./package.json').version);
  });
});

test('shape proposal refs, deleted frames, and picture cap match wasm', () => {
  const fixture = new Uint8Array(readFileSync(new URL('../../crates/pptx-edit/tests/fixtures/proposal-shapes.pptx', import.meta.url)));
  const docs = [wasm.PptxDocument.openCollaborative(fixture, 8), native.PptxDocument.openCollaborative(fixture, 8)];
  const renderers = [new wasm.PptxRenderer(), new native.PptxRenderer()];
  try {
    const slide = JSON.parse(deckSnapshot(docs[0])).slides[0];
    const rect = { x: 0, y: 0, width: 1000000, height: 500000 };
    const request = JSON.stringify({ agentId: 'parity', edits: [
      { type: 'addTextBox', ref: 'box', slideId: slide.id, draft: { name: 'Box', rect, text: '', style: {} } },
      { type: 'replaceText', storyId: '@box', start: 0, end: 0, text: 'Filled' },
      { type: 'addShape', slideId: slide.id, draft: { name: 'Shape', rect, geometry: 'rect' } },
      { type: 'addPicture', slideId: slide.id, draft: { name: 'Image', rect, contentType: 'image/png', mediaBase64: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=' } },
      { type: 'removeShape', slideId: slide.id, shapeId: slide.shapes[0].id },
    ] });
    expect(normalized(docs[0].validateProposalJson(request))).toEqual(normalized(docs[1].validateProposalJson(request)));
    const proposals = docs.map(doc => JSON.parse(doc.proposeJson(request)));
    const diffs = renderers.map((renderer, i) => JSON.parse(renderer.layoutProposalDiffSlideByIdJson(docs[i], proposals[i].id, slide.id)));
    expect(diffs[0]).toEqual(diffs[1]);
    expect(diffs[0].shapeChanges).toContainEqual({ shapeId: slide.shapes[0].id, kind: 'deleted' });
    for (const doc of docs) doc.rejectProposalJson(JSON.stringify({ id: proposals[0].id }));
    const large = JSON.stringify({ agentId: 'parity', edits: [{ type: 'addPicture', slideId: slide.id, draft: {
      name: 'Oversize', rect, contentType: 'image/png', mediaBase64: Buffer.alloc(8 * 1024 * 1024 + 1).toString('base64'),
    } }] });
    const failure = expectThrownParity(() => docs[0].proposeJson(large), () => docs[1].proposeJson(large));
    expect(JSON.parse(failure as string).code).toBe('proposalPictureMediaTooLarge');
  } finally {
    for (const renderer of renderers) renderer.free();
    for (const doc of docs) doc.free();
  }
});

test('paragraph proposal JSON, preview, acceptance and undo match wasm', async () => {
  const fixture = new Uint8Array(readFileSync(new URL('../../crates/pptx-edit/tests/fixtures/proposal-shapes.pptx', import.meta.url)));
  const docs = [wasm.PptxDocument.openCollaborative(fixture, 9), native.PptxDocument.openCollaborative(fixture, 9)];
  const renderers = [new wasm.PptxRenderer(), new native.PptxRenderer()];
  try {
    const before = docs.map(doc => JSON.parse(deckSnapshot(doc)));
    const slide = before[0].slides[0];
    const request = JSON.stringify({ agentId: 'parity', edits: [
      { type: 'setStoryParagraphs', storyId: slide.shapes[0].textStories[0].id, paragraphs: [
        { alignment: 'ctr', bullet: true, runs: [{ text: 'First', style: { bold: true } }] },
        { alignment: 'r', bullet: false, runs: [{ text: 'Second', style: {} }] },
      ] },
      { type: 'addTextBox', ref: 'box', slideId: slide.id, draft: { name: 'Box', rect: { x: 0, y: 0, width: 1000000, height: 500000 }, text: '', style: {} } },
      { type: 'setStoryParagraphs', storyId: '@box', paragraphs: [{ bullet: true, runs: [{ text: 'From ref', style: {} }] }] },
    ] });
    expect(normalized(docs[0].validateProposalJson(request))).toEqual(normalized(docs[1].validateProposalJson(request)));
    const proposals = docs.map(doc => JSON.parse(doc.proposeJson(request)));
    expect(proposals[0]).toEqual(proposals[1]);
    const diffs = renderers.map((renderer, index) => JSON.parse(renderer.layoutProposalDiffSlideJson(docs[index], proposals[index].id, 0)));
    expect(diffs[0]).toEqual(diffs[1]);
    expect(diffs[0].textChanges.some((change: { kind: string }) => change.kind === 'deletion')).toBe(true);
    expect(diffs[0].shapeChanges).toContainEqual({ shapeId: slide.shapes[0].id, kind: 'changed' });
    for (const [index, doc] of docs.entries()) {
      expect(JSON.parse(deckSnapshot(doc))).toEqual(before[index]);
      doc.acceptProposalJson(JSON.stringify({ id: proposals[index].id }));
    }
    expect(JSON.parse(deckSnapshot(docs[0]))).toEqual(JSON.parse(deckSnapshot(docs[1])));
    await expectSavedPartsEqual(docs[0].saveBytes(), docs[1].saveBytes());
    for (const [index, doc] of docs.entries()) {
      runCommand(doc, 'undo', {});
      expect(JSON.parse(deckSnapshot(doc))).toEqual(before[index]);
    }
    const invalid = JSON.stringify({ agentId: 'parity', edits: [{ type: 'setStoryParagraphs', storyId: slide.shapes[0].textStories[0].id, paragraphs: [] }] });
    expectThrownParity(() => docs[0].proposeJson(invalid), () => docs[1].proposeJson(invalid));
  } finally {
    for (const renderer of renderers) renderer.free();
    for (const doc of docs) doc.free();
  }
});

test.each(['setSlideLayout', 'setSlideBackground'] as const)('%s proposal JSON, preview and undo match wasm', async type => {
  const fixture = new Uint8Array(readFileSync(new URL('../../crates/pptx-edit/tests/fixtures/proposal-slide-props.pptx', import.meta.url)));
  const docs = [wasm.PptxDocument.openCollaborative(fixture, 10), native.PptxDocument.openCollaborative(fixture, 10)];
  const renderers = [new wasm.PptxRenderer(), new native.PptxRenderer()];
  try {
    const before = docs.map(doc => JSON.parse(deckSnapshot(doc)));
    const slide = before[0].slides[0];
    const edit = type === 'setSlideLayout'
      ? { type, slideId: slide.id, layoutPartPath: 'ppt/slideLayouts/slideLayout2.xml', mapping: [[slide.shapes[0].id, 8]] }
      : { type, slideId: slide.id, background: { type: 'solid', color: { rgb: '123456' } } };
    const request = JSON.stringify({ agentId: 'parity', edits: [edit] });
    expect(normalized(docs[0].validateProposalJson(request))).toEqual(normalized(docs[1].validateProposalJson(request)));
    const proposals = docs.map(doc => JSON.parse(doc.proposeJson(request)));
    expect(proposals[0]).toEqual(proposals[1]);
    const diffs = renderers.map((renderer, index) => JSON.parse(renderer.layoutProposalDiffSlideJson(docs[index], proposals[index].id, 0)));
    expect(diffs[0]).toEqual(diffs[1]);
    expect(JSON.stringify(diffs[0].frame)).toContain('#123456');
    for (const [index, doc] of docs.entries()) {
      expect(JSON.parse(deckSnapshot(doc))).toEqual(before[index]);
      expect(JSON.parse(doc.proposalSlideStripJson(proposals[index].id))[0].status).toBe('changed');
      const byId = JSON.parse(renderers[index].layoutProposalDiffSlideByIdJson(doc, proposals[index].id, slide.id));
      expect(byId.frame).toEqual(diffs[index].frame);
      doc.acceptProposalJson(JSON.stringify({ id: proposals[index].id }));
    }
    await expectSavedPartsEqual(docs[0].saveBytes(), docs[1].saveBytes());
    for (const [index, doc] of docs.entries()) {
      runCommand(doc, 'undo', {});
      expect(JSON.parse(deckSnapshot(doc))).toEqual(before[index]);
    }
  } finally {
    for (const renderer of renderers) renderer.free();
    for (const doc of docs) doc.free();
  }
});

test('standalone font preflight has native and wasm parity on synthetic bytes', async () => {
  const nativePreflight = (native as unknown as { font_preflight: typeof wasmFontPreflight }).font_preflight;
  const bytes = await fontPreflightFixture();
  const expected = JSON.parse(wasmFontPreflight(bytes, 0));
  expect(expected.complete).toBe(true);
  expect(expected.faces.length).toBeGreaterThan(0);
  expect(JSON.parse(nativePreflight(bytes, 0))).toEqual(expected);
  const invalid = new Uint8Array([1, 2, 3]);
  expectThrownParity(() => wasmFontPreflight(invalid, 0), () => nativePreflight(invalid, 0));
});

test('native and wasm decode standard WOFF2 to the reference font', () => {
  const bytes = new Uint8Array(readFileSync(new URL('../../crates/betteroffice-fonts/tests/fixtures/Synthetic-Regular.woff2', import.meta.url)));
  for (const engine of [wasm, native]) {
    const { font, payload } = engine.decodeFontFace(bytes, 'woff2');
    expect(new Bun.CryptoHasher('sha256').update(font).digest('hex')).toBe('82f68c00d05d85acb6393df3a6ced1b89cd44bb879b505b69eff507236209cd0');
    expect(payload).toBeUndefined();
  }
});

describe('host WOFF2 faces', () => {
  const face = (name: string) => new Uint8Array(readFileSync(new URL(
    `../../crates/betteroffice-fonts/tests/fixtures/${name}`, import.meta.url,
  )));

  test('oversized WOFF2 is rejected with a resource limit error', () => {
    const renderer = new native.PptxRenderer();
    try {
      const oversized = new Uint8Array(64 * 1024 * 1024 + 1);
      oversized.set(new TextEncoder().encode('wOF2'));
      for (const register of ['registerFont', 'registerFallbackFont'] as const) {
        const failure = caughtValue(() => renderer[register]('Synthetic Host', false, false, oversized));
        expect(failure).toBeInstanceOf(Error);
        expect((failure as Error).name).toBe('PptxResourceLimitError');
        expect((failure as Error).message).toBe('render resource limit exceeded: font exceeds 67108864 bytes');
      }
    } finally {
      renderer.free();
    }
  });

  test('corrupt WOFF2 is rejected and the renderer can still register a TTF', () => {
    const renderer = new native.PptxRenderer();
    try {
      const corrupt = face('Synthetic-Regular.woff2').subarray(0, 64);
      for (const register of ['registerFont', 'registerFallbackFont'] as const) {
        const error = caughtValue(() => renderer[register]('Synthetic Host', false, false, corrupt));
        expect(error).toBe('font error: font parse error: Invalid sfnt version 0x774F4632');
      }
      const ttf = face('Synthetic-Regular.ttf');
      expect(renderer.registerFont('Synthetic Host', false, false, ttf)).toBeGreaterThanOrEqual(0);
    } finally {
      renderer.free();
    }
  });

  function overExpandingWoff2(bytes: Uint8Array): Uint8Array {
    const header = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    expect(header.getUint32(28)).toBe(0);
    expect(header.getUint32(40)).toBe(0);
    let offset = 48;
    for (let table = 0; table < header.getUint16(12); table++) {
      const flags = bytes[offset++]!;
      const tag = flags & 0x3f;
      const version = flags >>> 6;
      if (tag === 63) offset += 4;
      const start = offset;
      while ((bytes[offset++]! & 0x80) !== 0) {}
      if (tag === 10 && version === 0) {
        const origLength64MiBPlusOne = [0xa0, 0x80, 0x80, 0x01];
        const patched = new Uint8Array(bytes.length + origLength64MiBPlusOne.length - (offset - start));
        patched.set(bytes.subarray(0, start));
        patched.set(origLength64MiBPlusOne, start);
        patched.set(bytes.subarray(offset), start + origLength64MiBPlusOne.length);
        new DataView(patched.buffer).setUint32(8, patched.length);
        return patched;
      }
      if ((tag === 11 && version === 0) || (tag === 3 && version === 1)) {
        while ((bytes[offset++]! & 0x80) !== 0) {}
      }
    }
    throw new Error('Expected transformed glyf in the synthetic WOFF2 fixture');
  }

  test('over-expanding WOFF2 is rejected and the renderer can still register a TTF', () => {
    const overExpanding = overExpandingWoff2(face('Synthetic-Regular.woff2'));
    expect(overExpanding.length).toBeLessThan(64 * 1024 * 1024);
    expect(() => native.decodeFontFace(overExpanding, 'woff2'))
      .toThrow(/^font face WOFF2 reconstruction failed$/);
    const renderer = new native.PptxRenderer();
    try {
      const ttf = face('Synthetic-Regular.ttf');
      for (const register of ['registerFont', 'registerFallbackFont'] as const) {
        const error = caughtValue(() => renderer[register]('Synthetic Host', false, false, overExpanding));
        expect(error).toBe('font error: font parse error: Invalid sfnt version 0x774F4632');
        expect(renderer[register]('Synthetic Host', false, false, ttf)).toBeGreaterThanOrEqual(0);
      }
    } finally {
      renderer.free();
    }
  });

  const layoutWith = (engine: Engine, register: 'registerFont' | 'registerFallbackFont', font: Uint8Array) => {
    const doc = engine.PptxDocument.openCollaborative(bytes(), 7);
    const renderer = new engine.PptxRenderer();
    try {
      const slideId = (JSON.parse(deckSnapshot(doc)) as Snapshot).slides[0].id;
      const { shapeId } = JSON.parse(runCommand(doc, 'addTextBox', { slideId, draft: {
        name: 'Host face', rect: { x: 100000, y: 100000, width: 3000000, height: 1000000 },
        text: 'ABC CBA', style: { fontFamily: 'Synthetic Host', fontSizePt: 18, color: '#000000' },
      } })) as { shapeId: string };
      const fontId = renderer[register]('Synthetic Host', false, false, font);
      const list = JSON.parse(layoutSlide(renderer, doc, 0)) as SlideDisplayList;
      const runs = list.primitives.filter((primitive) => primitive.kind === 'textBox' && primitive.shapeId === shapeId)
        .flatMap((box) => box.kind === 'textBox' ? box.lines.flatMap((line) => line.runs) : []);
      return { fontId, runs };
    } finally {
      renderer.free();
      doc.free();
    }
  };

  for (const register of ['registerFont', 'registerFallbackFont'] as const) {
    test(`${register} takes a WOFF2 face and lays it out like the decoded face in wasm`, () => {
      const reference = layoutWith(wasm, register, face('Synthetic-Regular.ttf'));
      const nativeWoff2 = layoutWith(native, register, face('Synthetic-Regular.woff2'));
      expect(reference.runs.length).toBeGreaterThan(0);
      expect(reference.runs.every((run) => run.fontId === reference.fontId)).toBe(true);
      expect(nativeWoff2.runs).toEqual(reference.runs);
    });
  }
});
