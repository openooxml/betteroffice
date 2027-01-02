import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { frameAssetIds } from '../session/frame';
import { fontPreflightFixture } from './__fixtures__/fontPreflight';
import initWasm, {
  anchorRange, deckSnapshot, engineKind, exportSlide, hitTest, hitTestSlide, layoutSlide, layoutSlideProfiled, layoutSlideToSend, PptxDocument, PptxRenderer, previewShapeRect, requestedFontFaces, runCommand,
} from './engine';
import { readSentSlide } from './rendererMessages';

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';

interface Slide { id: string; shapes: { id: string; textStories: { id: string }[] }[] }

const font = readFileSync(new URL('../../../../crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf', import.meta.url));
const slideOf = (doc: PptxDocument) => deckSnapshot(doc).slides[0]!;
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

  runCommand(doc, 'addLine', { slideId: slide.id, draft: { from: { x: 4_000_000, y: 3_000_000 }, to: { x: 5_000_000, y: 4_000_000 } } });
  const line = slideOf(doc).shapes[1]!;
  expect(JSON.stringify(hitTestSlide(renderer, doc, slide.id, 470, 367))).toBe(`{"kind":"shape","shapeId":"${line.id}"}`);
}));

test('the faces a slide asks for leave out scripts it has none of', () => withDeck((doc, renderer, slide) => {
  const faces = '[{"family":"Body","bold":true,"italic":false,"scripts":["cjk-jp"]}]';
  expect(JSON.stringify(requestedFontFaces(renderer, doc))).toBe(faces);
  expect(JSON.stringify(requestedFontFaces(renderer, doc, slide.id))).toBe(faces);
  const storyId = slide.shapes[0]!.textStories[0]!.id;
  runCommand(doc, 'deleteText', { storyId, start: 0, end: 3 });
  runCommand(doc, 'insertText', { storyId, index: 0, text: 'Latin', style: { fontFamily: 'Other' } });
  expect(requestedFontFaces(renderer, doc).map((face) => Object.keys(face).join())).toEqual(['family,bold,italic']);
}));

test('faces of a slide that is not there are refused by its name', () => withDeck((doc, renderer) => {
  let refusal: unknown;
  try { requestedFontFaces(renderer, doc, 'slide:missing'); } catch (error) { refusal = error; }
  expect(String(refusal)).toContain('slide:missing');
}));

test('a slide has the digits and the order of its JSON text', () => withDeck((doc, renderer, slide) => {
  const drawn = layoutSlide(renderer, doc, 0);
  expect(Object.keys(drawn)).toEqual(['contractVersion', 'width', 'height', 'background', 'primitives']);
  const box = drawn.primitives.find((primitive) => primitive.kind === 'textBox');
  expect(box).toMatchObject({ shapeId: slide.shapes[0]!.id, x: 0, y: 0, w: 314.96063, h: 104.98687 });
  expect(JSON.stringify(exportSlide(renderer, doc, 0))).toBe(JSON.stringify(drawn));
  const { layout, profile } = layoutSlideProfiled(renderer, doc, 0);
  expect(JSON.stringify(layout)).toBe(JSON.stringify(drawn));
  expect(Object.keys(profile)).toEqual(['layoutMs', 'scopeMs', 'serializeMs']);
}));

test('another thread reads a slide from its own bytes alone, of either engine', () => withDeck((doc, renderer) => {
  const drawn = JSON.stringify(layoutSlide(renderer, doc, 0));
  const { sent } = layoutSlideToSend(renderer, doc, 0);
  expect(sent.byteLength).toBe(sent.buffer.byteLength);
  const arrived = structuredClone(sent.buffer, { transfer: [sent.buffer] });
  layoutSlideToSend(renderer, doc, 0);
  expect(JSON.stringify(readSentSlide(arrived))).toBe(drawn);
  expect(JSON.stringify(readSentSlide(new TextEncoder().encode(drawn).buffer))).toBe(drawn);
  expect(() => readSentSlide(arrived.slice(0, -1))).toThrow();
}));

test('a range between places that no text has is refused before it is anchored', () => withDeck((doc, _, slide) => {
  const storyId = slide.shapes[0]!.textStories[0]!.id;
  expect(anchorRange(doc, storyId, 0, 1).storyId).toBe(storyId);
  // The JSON text of the native engine has no NaN.
  for (const [from, to] of [[2 ** 32, 2 ** 32 + 1], [-1, 1], [0, 1.5], ...(engineKind === 'native' ? [] : [[0, Number.NaN]])]) {
    let refusal: unknown;
    try { anchorRange(doc, storyId, from!, to!); } catch (error) { refusal = error; }
    expect(refusal).toBeDefined();
  }
}));

test('a slide that is sent names its pictures', () => withDeck((doc, renderer, slide) => {
  expect(layoutSlideToSend(renderer, doc, 0).pictures).toEqual([]);
  const picture = { mediaBase64: PNG, contentType: 'image/png', rect: { x: 0, y: 0, width: 914_400, height: 914_400 } };
  for (const name of ['One', 'Two']) runCommand(doc, 'addPicture', { slideId: slide.id, name, ...picture });
  const { sent, pictures } = layoutSlideToSend(renderer, doc, 0);
  expect(pictures).toHaveLength(2);
  expect(pictures).toEqual([...frameAssetIds(readSentSlide(sent.buffer))]);
}));

test('a drag shows the shape where it is dragged and leaves the slide as it was', () => withDeck((doc, renderer, slide) => {
  const before = JSON.stringify(layoutSlide(renderer, doc, 0));
  const shapeId = slide.shapes[0]!.id;
  const dragged = previewShapeRect(renderer, doc, { slideId: slide.id, shapeId, x: 952_500, y: 9_525, width: 3_000_000, height: 1_000_000 });
  expect(dragged.primitives.find((primitive) => primitive.kind === 'textBox')).toMatchObject({ shapeId, x: 100, y: 0.99999994 });
  expect(JSON.stringify(layoutSlide(renderer, doc, 0))).toBe(before);
}));

test('a path with a number past every limit leaves the rest of its slide', async () => {
  const zip = await JSZip.loadAsync(deck);
  const xml = await zip.file('ppt/slides/one.xml')!.async('string');
  const path = '<a:custGeom><a:pathLst><a:path w="1" h="1"><a:moveTo><a:pt x="1e308" y="0"/></a:moveTo><a:lnTo><a:pt x="1" y="1"/></a:lnTo></a:path></a:pathLst></a:custGeom>';
  const background = '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="336699"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>';
  zip.file('ppt/slides/one.xml', xml.replace('<p:cSld>', `<p:cSld>${background}`).replace('<p:sp>', '<p:sp useBgFill="1">')
    .replace('<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>', path));
  const doc = PptxDocument.openCollaborative(await zip.generateAsync({ type: 'uint8array' }), 7);
  const renderer = new PptxRenderer();
  try {
    const drawn = layoutSlide(renderer, doc, 0);
    expect(drawn.primitives.some((primitive) => primitive.kind === 'textBox')).toBe(true);
    const filled = drawn.primitives.find((primitive) => primitive.kind === 'shape');
    expect(filled?.path[0] as object).toStrictEqual({ type: 'move', x: engineKind === 'native' ? null : 0, y: 0 });
  } finally {
    renderer.free();
    doc.free();
  }
});
