import JSZip from 'jszip';
import type { PresentationCommandMutationMethods } from '../commandProtocol';
import { addSourceLayouts } from './sourceLayouts';

const rect = { x: 200000, y: 200000, width: 1500000, height: 900000 };
const layoutPath = 'ppt/slideLayouts/slideLayout2.xml';
const picture = {
  name: 'Picture', rect, contentType: 'image/png',
  mediaBase64: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
};
const mediaAtLimit = 'A'.repeat(4 * Math.ceil(8 * 1024 * 1024 / 3) - 1);
const pictureOverLimit = { ...picture, mediaBase64: mediaAtLimit + 'A' };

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
      missingSlide: ['missing-slide', layoutPath],
    },
    addTextBox: {
      valid: [slideId, textBox],
      invalid: [slideId, { ...textBox, rect: { ...rect, width: 0 } }],
      missingSlide: ['missing-slide', textBox],
    },
    addShape: {
      valid: [slideId, { name: 'Ellipse', rect, geometry: 'ellipse', fill: '#123456' }],
      invalid: [slideId, { name: 'Invalid shape', rect, geometry: 'not-a-geometry' }],
      missingSlide: ['missing-slide', { name: 'Ellipse', rect, geometry: 'ellipse' }],
    },
    addLine: {
      valid: [slideId, line], invalid: [slideId, { ...line, to: from }], missingSlide: ['missing-slide', line],
    },
    addPicture: { valid: [slideId, picture], invalid: ['missing-slide', picture] },
    insertText: {
      valid: [storyId, 1, 'Inserted', { bold: true, italic: true, color: '#123456' }],
      invalid: [storyId, 1, 'Invalid style', { fontSizePt: -1 }],
    },
  } satisfies { [K in keyof PresentationCommandMutationMethods]?: {
    valid: Parameters<PresentationCommandMutationMethods[K]>;
    invalid: unknown[];
    missingSlide?: unknown[];
  } };
}

export function pictureMutationCases(slideId: string): Record<string, unknown[]> {
  const { name, contentType, mediaBase64 } = picture;
  return {
    'non-string slide ID': [42, picture],
    'null draft': [slideId, null],
    'missing name': [slideId, { rect, contentType, mediaBase64 }],
    'non-string name': [slideId, { mediaBase64, rect, contentType, name: 42 }],
    'missing content type': [slideId, { name, rect, mediaBase64 }],
    'non-string content type': [slideId, { ...picture, contentType: 42 }],
    'missing media': [slideId, { name, rect, contentType }],
    'missing rect': [slideId, { name, contentType, mediaBase64 }],
    'null rect': [slideId, { ...picture, rect: null }],
    'missing coordinate': [slideId, { ...picture, rect: { ...rect, x: undefined } }],
    'string coordinate': [slideId, { ...picture, rect: { ...rect, x: '200000' } }],
    'NaN coordinate': [slideId, { ...picture, rect: { ...rect, x: NaN } }],
    'infinite coordinate': [slideId, { ...picture, rect: { ...rect, x: Infinity } }],
    'fractional coordinate': [slideId, { ...picture, rect: { ...rect, x: 1.5 } }],
    'too large positive coordinate': [slideId, { ...picture, rect: { ...rect, x: 1_000_000_000_000_001 } }],
    'too large negative coordinate': [slideId, { ...picture, rect: { ...rect, x: -1_000_000_000_000_001 } }],
    'zero width': [slideId, { ...picture, rect: { ...rect, width: 0 } }],
    'negative width': [slideId, { ...picture, rect: { ...rect, width: -1 } }],
    'zero height': [slideId, { ...picture, rect: { ...rect, height: 0 } }],
    'negative height': [slideId, { ...picture, rect: { ...rect, height: -1 } }],
    'name with U+0000': [slideId, { ...picture, name: 'Picture\u0000' }],
    'name with lone surrogate': [slideId, { ...picture, name: 'Picture\ud800' }],
    'name with U+FFFF': [slideId, { ...picture, name: 'Picture\uffff' }],
    'empty media': [slideId, { ...picture, mediaBase64: '' }],
    'invalid base64 symbol at start': [slideId, { ...picture, mediaBase64: '?AAA' }],
    'invalid base64 symbol in middle': [slideId, { ...picture, mediaBase64: 'A?AA' }],
    'invalid base64 symbol at end': [slideId, { ...picture, mediaBase64: 'AAAA?' }],
    'non-ASCII base64': [slideId, { ...picture, mediaBase64: 'AéA=' }],
    'invalid base64 length': [slideId, { ...picture, mediaBase64: 'A' }],
    'missing base64 padding': [slideId, { ...picture, mediaBase64: 'AA' }],
    'misplaced base64 padding': [slideId, { ...picture, mediaBase64: 'AA=A' }],
    'invalid base64 last symbol': [slideId, { ...picture, mediaBase64: 'AB==' }],
    'unsupported MIME type': [slideId, { ...picture, contentType: 'image/unknown' }],
    'MIME type with a quote': [slideId, { ...picture, contentType: "image/'" }],
    'array rect': [slideId, { ...picture, rect: [rect.x, rect.y, rect.width, rect.height] }],
    'rect with toJSON': [slideId, { ...picture, rect: { ...rect, toJSON: () => ({ ...rect, x: rect.x + 50000 }) } }],
    'exactly 8 MiB on a missing slide': ['missing-slide', { ...picture, mediaBase64: mediaAtLimit + '=' }],
  };
}

export function pictureTransportCases(slideId: string) {
  const mediaTypeError = 'a picture needs a base64 string';
  const limitError = 'invalid deck state: image is 8388609 bytes, exceeds the 8388608-byte limit';
  return {
    'one byte over the limit': { args: [slideId, pictureOverLimit], message: undefined },
    'non-string media': { args: [slideId, { ...picture, mediaBase64: Uint8Array.of(0) }], message: mediaTypeError },
    'null media': { args: [slideId, { ...picture, mediaBase64: null }], message: mediaTypeError },
    'oversized media with invalid geometry': {
      args: [slideId, { ...pictureOverLimit, rect: { ...rect, width: 0 } }], message: limitError,
    },
    'oversized invalid base64': {
      args: [slideId, { ...pictureOverLimit, mediaBase64: '?' + mediaAtLimit }], message: limitError,
    },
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
