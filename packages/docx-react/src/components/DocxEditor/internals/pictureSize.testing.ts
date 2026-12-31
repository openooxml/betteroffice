import { MAX_COLLABORATION_FRAME_BYTES, PICTURE_FRAME_RESERVE_BYTES } from '../../../../../../shared/collaboration-limits';

export const pictureCases = [
  { shared: true, fits: false },
  { shared: false, fits: false },
  { shared: true, fits: true },
];

const prefix = 'data:image/png;base64,';
export const smallPicture = prefix + 'A'.repeat(PICTURE_FRAME_RESERVE_BYTES);

export function pictureSource(fits: boolean) {
  const budget = MAX_COLLABORATION_FRAME_BYTES - PICTURE_FRAME_RESERVE_BYTES;
  const groups = Math.floor((budget - prefix.length) / 4);
  return prefix + 'AAAA'.repeat(fits ? groups : groups + 1);
}

export function pickPicture(src: string, change: (file: File) => void) {
  const { FileReader, Image } = globalThis;
  globalThis.FileReader = class {
    result = src;
    onload: (() => void) | null = null;
    readAsDataURL() { this.onload?.(); }
  } as never;
  globalThis.Image = class {
    naturalWidth = 1;
    naturalHeight = 1;
    onload: (() => void) | null = null;
    set src(_value: string) { this.onload?.(); }
  } as never;
  try {
    change(new File(['x'], 'picture.png', { type: 'image/png' }));
  } finally {
    globalThis.FileReader = FileReader;
    globalThis.Image = Image;
  }
}
