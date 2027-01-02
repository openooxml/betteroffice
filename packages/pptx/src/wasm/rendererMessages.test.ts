import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { fontPreflightFixture } from './__fixtures__/fontPreflight';
import initWasm, { hitTest, hitTestSlide, PptxDocument, PptxRenderer, requestedFontFaces } from './engine';

interface Slide { id: string; shapes: { id: string; textStories: { id: string }[] }[] }

const font = readFileSync(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
const slideOf = (doc: PptxDocument) => (JSON.parse(doc.snapshotJson()) as { slides: Slide[] }).slides[0]!;
let deck: Uint8Array;

beforeAll(async () => {
  await initWasm({ module_or_path: readFileSync(new URL('./generated/pptx_wasm_bg.wasm', import.meta.url)) });
  deck = await fontPreflightFixture();
}, 30_000);

function withDeck(run: (doc: PptxDocument, renderer: PptxRenderer, slide: Slide) => void): void {
  const doc = PptxDocument.openCollaborative(deck, 7);
  const renderer = new PptxRenderer();
  try {
    renderer.registerFont('Body', true, false, font);
    run(doc, renderer, slideOf(doc));
  } finally {
    renderer.free();
    doc.free();
  }
}

test('a hit names the shape and the place in its text, and a point beside them is null', () => withDeck((doc, renderer, slide) => {
  const shape = slide.shapes[0]!;
  const at = (position: number) => `{"kind":"text","shapeId":"${shape.id}","storyId":"${shape.textStories[0]!.id}","position":${position}}`;
  expect(hitTest(renderer, 10, 20)).toBeNull();
  expect(JSON.stringify(hitTestSlide(renderer, doc, slide.id, 10, 20))).toBe(at(0));
  expect(JSON.stringify(hitTest(renderer, 10, 20))).toBe(at(0));
  expect(JSON.stringify(hitTestSlide(renderer, doc, slide.id, 300, 20))).toBe(at(3));
  expect(hitTest(renderer, 900, 700)).toBeNull();
  expect(hitTestSlide(renderer, doc, 'missing', 10, 20)).toBeNull();

  doc.addLineJson(JSON.stringify({ slideId: slide.id, draft: { from: { x: 4_000_000, y: 3_000_000 }, to: { x: 5_000_000, y: 4_000_000 } } }));
  const line = slideOf(doc).shapes[1]!;
  expect(JSON.stringify(hitTestSlide(renderer, doc, slide.id, 470, 367))).toBe(`{"kind":"shape","shapeId":"${line.id}"}`);
}));

test('the faces a slide asks for leave out scripts it has none of', () => withDeck((doc, renderer, slide) => {
  const faces = '[{"family":"Body","bold":true,"italic":false,"scripts":["cjk-jp"]}]';
  expect(JSON.stringify(requestedFontFaces(renderer, doc))).toBe(faces);
  expect(JSON.stringify(requestedFontFaces(renderer, doc, slide.id))).toBe(faces);
  const storyId = slide.shapes[0]!.textStories[0]!.id;
  doc.deleteTextJson(JSON.stringify({ storyId, start: 0, end: 3 }));
  doc.insertTextJson(JSON.stringify({ storyId, index: 0, text: 'Latin', style: { fontFamily: 'Other' } }));
  expect(requestedFontFaces(renderer, doc).map((face) => Object.keys(face).join())).toEqual(['family,bold,italic']);
}));

test('faces of a slide that is not there are refused by its name', () => withDeck((doc, renderer) => {
  let refusal: unknown;
  try { requestedFontFaces(renderer, doc, 'slide:missing'); } catch (error) { refusal = error; }
  expect(String(refusal)).toContain('slide:missing');
}));
