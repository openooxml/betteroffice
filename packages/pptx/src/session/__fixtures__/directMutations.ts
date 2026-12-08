import JSZip from 'jszip';
import type { PresentationCommandMutationMethods } from '../commandProtocol';
import { addSourceLayouts } from './sourceLayouts';

const rect = { x: 200000, y: 200000, width: 1500000, height: 900000 };
const layoutPath = 'ppt/slideLayouts/slideLayout2.xml';
const picture = {
  name: 'Picture', rect, contentType: 'image/png',
  mediaBase64: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
};

export async function directMutationDeck(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes);
  await addSourceLayouts(zip);
  const path = 'ppt/slides/slide1.xml';
  zip.file(path, (await zip.file(path)!.async('string')).replace(
    '<p:cNvSpPr txBox="1"/><p:nvPr/>', '<p:cNvSpPr txBox="1"/><p:nvPr><p:ph type="title"/></p:nvPr>',
  ));
  return zip.generateAsync({ type: 'uint8array' });
}

export function directMutationCases(slideId: string, shapeId: string, storyId: string) {
  const from = { x: 200000, y: 200000 };
  const line = { from, to: { x: 1700000, y: 1100000 }, stroke: { color: '#123456', widthPt: 2 } };
  const textBox = { name: 'Text box', rect, text: 'New text', style: { italic: true } };
  return {
    setStoryParagraphs: {
      valid: [storyId, [{ runs: [{ text: 'First', style: { bold: true } }] }, { bullet: true, runs: [{ text: 'Second' }] }]],
      invalid: [storyId, []],
    },
    insertParagraphBreak: { valid: [storyId, 2], invalid: [storyId, 1000000] },
    setSlideLayout: {
      valid: [slideId, layoutPath, [[shapeId, '8']]],
      invalid: [slideId, 'ppt/slideLayouts/missing.xml'],
    },
    addTextBox: { valid: [slideId, textBox], invalid: [slideId, { ...textBox, rect: { ...rect, width: 0 } }] },
    addShape: {
      valid: [slideId, { name: 'Ellipse', rect, geometry: 'ellipse', fill: '#123456' }],
      invalid: [slideId, { name: 'Invalid shape', rect, geometry: 'not-a-geometry' }],
    },
    addLine: { valid: [slideId, line], invalid: [slideId, { ...line, to: from }] },
    addPicture: { valid: [slideId, picture], invalid: ['missing-slide', picture] },
    insertText: {
      valid: [storyId, 1, 'Inserted', { bold: true, italic: true, color: '#123456' }],
      invalid: [storyId, 1, 'Invalid style', { fontSizePt: -1 }],
    },
  } satisfies { [K in keyof PresentationCommandMutationMethods]?: {
    valid: Parameters<PresentationCommandMutationMethods[K]>;
    invalid: unknown[];
  } };
}

export function invalidPictureDrafts() {
  return {
    'over-limit': { ...picture, mediaBase64: 'A'.repeat(4 * Math.ceil(8 * 1024 * 1024 / 3)) },
    'malformed base64': { ...picture, mediaBase64: 'AA?=' },
    'non-canonical base64': { ...picture, mediaBase64: 'AB==' },
    'non-string media': { ...picture, mediaBase64: Uint8Array.of(0) },
    'unsupported MIME type': { ...picture, contentType: 'image/unknown' },
    'zero width': { ...picture, rect: { ...rect, width: 0 } },
    'out-of-range coordinate': { ...picture, rect: { ...rect, x: -1_000_000_000_000_001 } },
    'XML-invalid name': { ...picture, name: 'Picture\u0000' },
    'array rect': { ...picture, rect: [rect.x, rect.y, rect.width, rect.height] },
  };
}

export function directMutationError(operation: () => unknown): Error {
  try { operation(); }
  catch (error) {
    if (error instanceof Error) return error;
    throw error;
  }
  throw new Error('Expected the direct mutation to throw');
}
