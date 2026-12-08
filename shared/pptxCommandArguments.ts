import type { PresentationCommandMutation } from '../packages/pptx/src/session/commandProtocol';
import type { PictureDraft } from '../packages/pptx/src/types';

const MAX_PICTURE_BYTES = 8 * 1024 * 1024;
const MAX_COORDINATE = 1_000_000_000_000_000;
const BASE64_ALPHABET = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
const pictureTypes = new Set(['image/png', 'image/jpeg', 'image/jpg', 'image/gif', 'image/bmp', 'image/tiff', 'image/webp', 'image/svg+xml']);
const directArgCounts = {
  setStoryParagraphs: 2, insertParagraphBreak: 2, setSlideLayout: 3, addTextBox: 2,
  addShape: 2, addLine: 2, addPicture: 2, insertText: 4,
};

export type DirectMutationMethod = keyof typeof directArgCounts;

export function isDirectMutation(method: string): method is DirectMutationMethod {
  return Object.prototype.hasOwnProperty.call(directArgCounts, method);
}

function pictureMediaLength(value: string): number {
  const invalid = /[^A-Za-z0-9+/=]/u.exec(value);
  const bytes = invalid && /[^\x00-\x7f]/.test(value) ? new TextEncoder().encode(value) : undefined;
  const length = bytes ? bytes.length : value.length;
  const last = bytes?.[length - 1] ?? value.charCodeAt(length - 1);
  const invalidSymbol = (offset: number) => new Error(
    `invalid image data: Invalid symbol ${bytes ? bytes[offset] : value.charCodeAt(offset)}, offset ${offset}.`);
  if (invalid && length % 4 === 1 && last !== 61 && !BASE64_ALPHABET.includes(String.fromCharCode(last))) {
    throw invalidSymbol(length - 1);
  }
  const equals = value.indexOf('=');
  const terminal = Math.max(0, Math.ceil(length / 4) * 4 - 4);
  const badPadding = equals !== -1 && (equals < terminal + 2 || /[^=]/.test(value.slice(equals)));
  if (invalid || badPadding) throw invalidSymbol(Math.min(invalid?.index ?? length, badPadding ? equals : length));
  const padding = value.endsWith('==') ? 2 : value.endsWith('=') ? 1 : 0;
  const end = length - padding;
  if (end % 4 === 1) throw new Error(`invalid image data: Invalid input length: ${length}`);
  if (length % 4 !== 0) throw new Error('invalid image data: Invalid padding');
  const trailingBits = padding === 2 ? 15 : padding === 1 ? 3 : 0;
  if (BASE64_ALPHABET.indexOf(value[end - 1] ?? '') & trailingBits) {
    throw new Error(`invalid image data: Invalid last symbol ${value.charCodeAt(end - 1)}, offset ${end - 1}.`);
  }
  return length / 4 * 3 - padding;
}

function preparePictureDraft(slideId: string, draft: PictureDraft): PictureDraft {
  if (typeof slideId !== 'string') throw new Error('a picture needs a slide ID string');
  if (!draft || typeof draft !== 'object') throw new Error('a picture needs a draft');
  const { name, rect, contentType, mediaBase64 } = draft;
  if (typeof name !== 'string') throw new Error('a picture needs a name string');
  if (typeof contentType !== 'string') throw new Error('a picture needs an image type string');
  if (typeof mediaBase64 !== 'string') throw new Error('a picture needs a base64 string');
  if (!rect || typeof rect !== 'object') throw new Error('a picture needs a rectangle object');
  const { x, y, width, height } = rect;
  if (![x, y, width, height].every(Number.isFinite)) throw new Error('picture rectangle coordinates must be finite numbers');
  const length = pictureMediaLength(mediaBase64);
  const coordinate = [x, y].find((value) => Math.abs(value) > MAX_COORDINATE) ??
    (width > 0 && height > 0 ? [width, height].find((value) => value > MAX_COORDINATE) : undefined);
  if (coordinate !== undefined) throw new Error(`invalid shape geometry: coordinate ${coordinate} exceeds the safe range`);
  if (width <= 0 || height <= 0) throw new Error('invalid shape geometry: shape width and height must be positive');
  const invalidName = /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/u.exec(name);
  if (invalidName) {
    const code = invalidName[0].charCodeAt(0).toString(16).toUpperCase().padStart(4, '0');
    throw new Error(`invalid text: character U+${code} cannot be stored in a PPTX file`);
  }
  if (length === 0) throw new Error('invalid deck state: a picture needs image data');
  if (length > MAX_PICTURE_BYTES) throw new Error(`invalid deck state: image is ${length} bytes, exceeds the ${MAX_PICTURE_BYTES}-byte limit`);
  if (!pictureTypes.has(contentType)) throw new Error(`invalid deck state: unsupported image type ${JSON.stringify(contentType)}`);
  return { name, rect: { x, y, width, height }, contentType, mediaBase64 };
}

export function prepareDirectMutation(mutation: PresentationCommandMutation): PresentationCommandMutation | undefined {
  const { method, args } = mutation;
  if (!isDirectMutation(method)) return;
  if (method === 'addPicture') return { method, args: [args[0], preparePictureDraft(args[0], args[1])] };
  if (method === 'setSlideLayout') {
    const [slide, layout, mapping] = args;
    if (typeof slide !== 'string' || typeof layout !== 'string') throw new TypeError('Expected slide and layout IDs');
    if (mapping === undefined) return { method, args: [slide, layout] };
    if (!Array.isArray(mapping)) throw new TypeError('Expected an array of layout placeholder mappings');
    const pairs = Array.from(mapping, ([shape, target]) => {
      if (typeof shape !== 'string' || typeof target !== 'string') {
        throw new TypeError('Expected a pair of shape and layout placeholder IDs');
      }
      return [shape, target] as [string, string];
    });
    return { method, args: [slide, layout, pairs] };
  }
  const prepared = args.slice(0, directArgCounts[method]).map((value) => {
    const json = JSON.stringify(value);
    return json === undefined ? undefined : JSON.parse(json);
  });
  return { method, args: prepared } as PresentationCommandMutation;
}
