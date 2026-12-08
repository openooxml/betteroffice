import type { PresentationCommandMutation } from '../packages/pptx/src/session/commandProtocol';

const MAX_PICTURE_BYTES = 8 * 1024 * 1024;
const BASE64_ALPHABET = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
const pictureTypes = new Set(['image/png', 'image/jpeg', 'image/jpg', 'image/gif', 'image/bmp', 'image/tiff', 'image/webp', 'image/svg+xml']);

function validPictureMedia(value: unknown): value is string {
  if (typeof value !== 'string' || value.length === 0 || value.length % 4 !== 0 ||
      value.length > 4 * Math.ceil(MAX_PICTURE_BYTES / 3)) return false;
  const padding = value.endsWith('==') ? 2 : value.endsWith('=') ? 1 : 0;
  const end = value.length - padding;
  const trailingBits = padding === 2 ? 15 : padding === 1 ? 3 : 0;
  return value.length / 4 * 3 - padding <= MAX_PICTURE_BYTES &&
    value.indexOf('=') === (padding ? end : -1) && !/[^A-Za-z0-9+/=]/.test(value) &&
    (BASE64_ALPHABET.indexOf(value[end - 1]!) & trailingBits) === 0;
}

/** @internal */
export function prepareDirectMutation(mutation: PresentationCommandMutation): PresentationCommandMutation | null | undefined {
  const { method, args } = mutation;
  try {
    switch (method) {
      case 'addPicture': {
        const [slideId, draft] = args;
        if (typeof slideId !== 'string' || !draft || typeof draft !== 'object') return null;
        const { name, rect, contentType, mediaBase64 } = draft;
        if (typeof name !== 'string' || !rect || typeof rect !== 'object' ||
            !pictureTypes.has(contentType) || !validPictureMedia(mediaBase64)) return null;
        const { x, y, width, height } = rect;
        if (![x, y, width, height].every(Number.isSafeInteger)) return null;
        return { method, args: [slideId, { name, rect: { x, y, width, height }, contentType, mediaBase64 }] };
      }
      case 'setStoryParagraphs':
      case 'insertParagraphBreak':
      case 'setSlideLayout':
      case 'addTextBox':
      case 'addShape':
      case 'addLine':
      case 'insertText':
        break;
      default:
        return undefined;
    }
    const count = method === 'insertText' ? 4 : method === 'setSlideLayout' ? 3 : 2;
    const prepared = args.slice(0, count).map((value) => value === undefined ? undefined : JSON.parse(JSON.stringify(value)));
    if (method === 'setSlideLayout' && prepared[2] !== undefined &&
        (!Array.isArray(prepared[2]) || !prepared[2].every((entry: unknown) =>
          Array.isArray(entry) && entry.length === 2 && typeof entry[0] === 'string' &&
          typeof entry[1] === 'string' && /^\d+$/.test(entry[1]) && Number(entry[1]) <= 0xffffffff))) return null;
    return { method, args: prepared } as PresentationCommandMutation;
  } catch {
    return null;
  }
}
