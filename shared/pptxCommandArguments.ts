import type { PresentationCommandMutation } from '../packages/pptx/src/session/commandProtocol';
import type { PictureDraft } from '../packages/pptx/src/types';

const MAX_PICTURE_BYTES = 8 * 1024 * 1024;
const directArgCounts = {
  setStoryParagraphs: 2, insertParagraphBreak: 2, addTextBox: 2,
  addShape: 2, addLine: 2, addPicture: 2, insertText: 4, setSlideLayout: 3,
};

export type DirectMutationMethod = keyof typeof directArgCounts;

export function isDirectMutation(method: string): method is DirectMutationMethod {
  return typeof method === 'string' && Object.prototype.hasOwnProperty.call(directArgCounts, method);
}

function preparePictureArguments(slideId: string, draft: PictureDraft): [string, PictureDraft] {
  const keys = Object.keys(draft ?? {});
  const hasMedia = keys.includes('mediaBase64');
  const mediaBase64 = hasMedia ? draft.mediaBase64 : undefined;
  if (hasMedia) {
    if (typeof mediaBase64 !== 'string') throw new Error('a picture needs a base64 string');
    const padding = mediaBase64.endsWith('==') ? 2 : mediaBase64.endsWith('=') ? 1 : 0;
    const length = Math.floor(mediaBase64.length * 3 / 4) - padding;
    if (length > MAX_PICTURE_BYTES) throw new Error(`invalid deck state: image is ${length} bytes, exceeds the ${MAX_PICTURE_BYTES}-byte limit`);
  }
  const fields: Record<string, unknown> = { slideId };
  for (const key of keys) {
    if (key === 'mediaBase64') fields[key] = '';
    else if (key === 'name' || key === 'rect' || key === 'contentType') fields[key] = draft[key];
  }
  const { slideId: copySlideId, ...copyDraft }: PictureDraft & { slideId: string } = JSON.parse(JSON.stringify(fields));
  if (mediaBase64 !== undefined) copyDraft.mediaBase64 = mediaBase64;
  return [copySlideId, copyDraft];
}

export function hasValidLineDraftNumbers(draft: unknown): boolean {
  if (!draft || typeof draft !== 'object' || Array.isArray(draft)) return true;
  const record = draft as Record<string, unknown>;
  if ('detour' in record && typeof record.detour === 'number' && !Number.isFinite(record.detour)) {
    return false;
  }
  if (
    'adjustValues' in record &&
    record.adjustValues !== null &&
    typeof record.adjustValues === 'object' &&
    !Array.isArray(record.adjustValues)
  ) {
    for (const value of Object.values(record.adjustValues as Record<string, unknown>)) {
      if (typeof value === 'number' && !Number.isFinite(value)) return false;
    }
  }
  return true;
}

export function prepareDirectMutation(mutation: PresentationCommandMutation): PresentationCommandMutation | undefined {
  const { method, args } = mutation;
  if (!isDirectMutation(method)) return;
  if (method === 'addPicture') return { method, args: preparePictureArguments(args[0], args[1]) };
  if (method === 'addLine' && !hasValidLineDraftNumbers(args[1])) {
    throw new Error('connector detour and adjustValues must be finite numbers');
  }
  const prepared = args.slice(0, directArgCounts[method]).map((value) => {
    const json = JSON.stringify(value);
    return json === undefined ? undefined : JSON.parse(json);
  });
  return { method, args: prepared } as PresentationCommandMutation;
}
